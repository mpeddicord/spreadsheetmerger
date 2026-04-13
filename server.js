const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.static(path.join(__dirname, 'public')));

app.post('/merge', upload.fields([
  { name: 'master', maxCount: 1 },
  { name: 'translation', maxCount: 1 }
]), async (req, res) => {
  try {
    const highlightColor = (req.body.highlightColor || '#FFA500').replace('#', '');
    const argbHighlight = 'FF' + highlightColor.toUpperCase();

    const masterBuf = req.files.master[0].buffer;
    const transBuf = req.files.translation[0].buffer;

    const masterWb = new ExcelJS.Workbook();
    try {
      await masterWb.xlsx.load(masterBuf);
    } catch (e) {
      throw new Error(`Master file could not be read as an Excel (.xlsx) workbook. Make sure it is a valid .xlsx file and not a .xls, .csv, or other format.`);
    }

    const transWb = new ExcelJS.Workbook();
    try {
      await transWb.xlsx.load(transBuf);
    } catch (e) {
      throw new Error(`Translation file could not be read as an Excel (.xlsx) workbook. Make sure it is a valid .xlsx file and not a .xls, .csv, or other format.`);
    }

    if (masterWb.worksheets.length === 0) {
      throw new Error('Master file contains no worksheets.');
    }
    if (transWb.worksheets.length === 0) {
      throw new Error('Translation file contains no worksheets.');
    }

    const report = {
      sheets: [],
      totalKeysProcessed: 0,
      totalChanged: 0,
      totalNew: 0,
      totalRemoved: 0,
      totalLanguages: 0,
    };

    const transSheetMap = {};
    for (const ws of transWb.worksheets) {
      transSheetMap[ws.name] = ws;
    }

    for (const masterWs of masterWb.worksheets) {
      const transWs = transSheetMap[masterWs.name];
      if (!transWs) continue;

      const sheetReport = mergeSheet(masterWs, transWs, argbHighlight);
      report.sheets.push(sheetReport);
      report.totalKeysProcessed += sheetReport.totalKeys;
      report.totalChanged += sheetReport.changedKeys.length;
      report.totalNew += sheetReport.newKeys.length;
      report.totalRemoved += sheetReport.removedKeys.length;
    }

    if (report.sheets.length === 0) {
      const masterNames = masterWb.worksheets.map(ws => ws.name);
      const transNames = transWb.worksheets.map(ws => ws.name);
      throw new Error(
        `No matching sheet names found between master and translation files.\n` +
        `Master sheets: ${masterNames.join(', ')}\n` +
        `Translation sheets: ${transNames.join(', ')}`
      );
    }

    // Collect unique language count
    const allLangs = new Set();
    for (const sr of report.sheets) {
      for (const lang of sr.languages) allLangs.add(lang);
    }
    report.totalLanguages = allLangs.size;

    // Generate fun stats
    report.funStats = generateFunStats(report);

    // Enforce Arial 10pt on every cell across all sheets
    for (const ws of masterWb.worksheets) {
      ws.eachRow(row => {
        row.eachCell(cell => {
          cell.font = { ...(cell.font || {}), name: 'Arial', size: 10 };
        });
      });
    }

    const outBuf = await masterWb.xlsx.writeBuffer();

    // Send both the file and report as multipart
    // We'll send report as JSON header and file as body
    res.setHeader('X-Merge-Report', Buffer.from(JSON.stringify(report)).toString('base64'));
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="merged_localization.xlsx"');
    res.send(Buffer.from(outBuf));

  } catch (err) {
    console.error('Merge error:', err);
    res.status(500).json({ error: err.message, stack: err.stack });
  }
});

function mergeSheet(masterWs, transWs, argbHighlight) {
  const sheetName = masterWs.name;

  // Parse headers from row 1
  const masterHeaders = parseHeaderRow(masterWs);
  const transHeaders = parseHeaderRow(transWs);

  const masterKeyCol = masterHeaders.keyCol;
  const masterEngCol = masterHeaders.engCol;
  const transKeyCol = transHeaders.keyCol;
  const transEngCol = transHeaders.engCol;

  if (!masterKeyCol || !masterEngCol) {
    throw new Error(
      `Sheet "${sheetName}" in master file is missing required headers. ` +
      `Expected a "Key" (or "Keys") column and an "English" column in row 1.`
    );
  }
  if (!transKeyCol || !transEngCol) {
    throw new Error(
      `Sheet "${sheetName}" in translation file is missing required headers. ` +
      `Expected a "Key" (or "Keys") column and an "English" column in row 1.`
    );
  }

  // Identify language columns in translation
  const transLangCols = transHeaders.langCols; // {name: colIndex}
  const masterLangCols = masterHeaders.langCols;

  // Determine which translation languages are missing from master and add them
  const addedLangs = [];
  let nextMasterCol = masterWs.columnCount + 1;
  const masterLangNames = new Set(Object.keys(masterLangCols));

  for (const [langName, _transColIdx] of Object.entries(transLangCols)) {
    if (!masterLangNames.has(langName)) {
      // Add this language header to master
      const headerCell = masterWs.getRow(1).getCell(nextMasterCol);
      headerCell.value = langName;
      // Copy header style from an existing language header if available
      const existingLangCols = Object.values(masterLangCols);
      if (existingLangCols.length > 0) {
        const refCell = masterWs.getRow(1).getCell(existingLangCols[0]);
        copyStyle(refCell, headerCell);
      }
      masterLangCols[langName] = nextMasterCol;
      addedLangs.push(langName);
      nextMasterCol++;
    }
  }

  // Build translation key map: key -> { english, langs: {langName: value}, rowNum }
  const transMap = {};
  for (let r = 2; r <= transWs.rowCount; r++) {
    const row = transWs.getRow(r);
    const key = getCellText(row.getCell(transKeyCol));
    if (!key) continue;

    const entry = {
      english: getCellText(row.getCell(transEngCol)),
      langs: {},
      rowNum: r,
    };
    for (const [langName, colIdx] of Object.entries(transLangCols)) {
      entry.langs[langName] = getCellText(row.getCell(colIdx));
    }
    transMap[key] = entry;
  }
  // Walk master rows and merge
  const changedKeys = [];
  const newKeys = [];
  const masterKeySet = new Set();
  let totalKeys = 0;
  const coverageCount = {}; // langName -> count of non-empty translations

  for (const langName of Object.keys(masterLangCols)) {
    coverageCount[langName] = 0;
  }

  for (let r = 2; r <= masterWs.rowCount; r++) {
    const masterRow = masterWs.getRow(r);
    const key = getCellText(masterRow.getCell(masterKeyCol));
    if (!key) continue;

    masterKeySet.add(key);
    totalKeys++;

    const transEntry = transMap[key];

    if (!transEntry) {
      // New key in master — leave language cells blank
      newKeys.push({ key, row: r });
      continue;
    }

    // Check if English changed
    const masterEng = getCellText(masterRow.getCell(masterEngCol));
    const transEng = transEntry.english;
    const englishChanged = masterEng !== transEng;

    if (englishChanged) {
      changedKeys.push({
        key,
        row: r,
        masterEnglish: masterEng,
        translationEnglish: transEng,
      });

      // Highlight the English cell in the output
      const engCell = masterRow.getCell(masterEngCol);
      setCellFillSafe(engCell, argbHighlight);
    }

    // Copy language values from translation into master
    for (const [langName, masterColIdx] of Object.entries(masterLangCols)) {
      const transValue = transEntry.langs[langName];
      if (transValue !== undefined && transValue !== null) {
        const cell = masterRow.getCell(masterColIdx);
        cell.value = transValue;

        if (transValue && transValue.toString().trim() !== '') {
          coverageCount[langName] = (coverageCount[langName] || 0) + 1;
        }

        // If english changed, also highlight the translation cells
        if (englishChanged && transValue && transValue.toString().trim() !== '') {
          setCellFillSafe(cell, argbHighlight);
        }
      }
    }
  }

  // Find removed keys (in translation but not in master)
  const removedKeys = [];
  for (const key of Object.keys(transMap)) {
    if (!masterKeySet.has(key)) {
      removedKeys.push({ key, translationRow: transMap[key].rowNum });
    }
  }

  // Calculate coverage
  const coverage = {};
  for (const [langName, count] of Object.entries(coverageCount)) {
    coverage[langName] = totalKeys > 0 ? Math.round((count / totalKeys) * 100) : 0;
  }

  return {
    sheetName,
    totalKeys,
    changedKeys,
    newKeys,
    removedKeys,
    addedLangs,
    languages: Object.keys(masterLangCols),
    coverage,
  };
}

function parseHeaderRow(ws) {
  const row = ws.getRow(1);
  let keyCol = null;
  let engCol = null;
  const langCols = {};
  const nonLangHeaders = new Set(['keys', 'type', 'english', 'comments']);

  for (let c = 1; c <= ws.columnCount; c++) {
    const val = getCellText(row.getCell(c));
    if (!val) continue;
    const lower = val.toLowerCase().trim();

    if (lower === 'keys' || lower === 'key') {
      keyCol = c;
    } else if (lower === 'english') {
      engCol = c;
    } else if (!nonLangHeaders.has(lower)) {
      langCols[val] = c;
    }
  }

  return { keyCol, engCol, langCols };
}

function getCellText(cell) {
  if (!cell || cell.value === null || cell.value === undefined) return '';
  if (typeof cell.value === 'object' && cell.value.richText) {
    return cell.value.richText.map(rt => rt.text).join('');
  }
  return String(cell.value);
}

// ExcelJS shares internal style objects between cells. Directly setting
// cell.fill mutates the shared object, corrupting every cell that references
// the same style. The fix: deep-clone all style props into a new object,
// set the fill on the clone, then assign the full style back.
function setCellFillSafe(cell, argb) {
  const s = JSON.parse(JSON.stringify({
    font: cell.font || {},
    fill: cell.fill || {},
    border: cell.border || {},
    alignment: cell.alignment || {},
    numFmt: cell.numFmt,
    protection: cell.protection || {},
  }));
  s.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb },
    bgColor: { argb },
  };
  cell.style = s;
}

function copyStyle(src, dst) {
  if (src.font) dst.font = { ...src.font };
  if (src.fill) dst.fill = JSON.parse(JSON.stringify(src.fill));
  if (src.border) dst.border = { ...src.border };
  if (src.alignment) dst.alignment = { ...src.alignment };
}

function generateFunStats(report) {
  const stats = [];

  // Most volatile sheet
  if (report.sheets.length > 1) {
    const mostChanged = report.sheets.reduce((a, b) =>
      a.changedKeys.length > b.changedKeys.length ? a : b
    );
    if (mostChanged.changedKeys.length > 0) {
      stats.push({
        icon: 'fire',
        label: 'Most Volatile Sheet',
        value: `"${mostChanged.sheetName}" with ${mostChanged.changedKeys.length} English changes`,
      });
    }
  }

  // Total translation coverage (average across all languages)
  const allCoverages = [];
  for (const sr of report.sheets) {
    for (const pct of Object.values(sr.coverage)) {
      allCoverages.push(pct);
    }
  }
  if (allCoverages.length > 0) {
    const avg = Math.round(allCoverages.reduce((a, b) => a + b, 0) / allCoverages.length);
    stats.push({
      icon: 'globe',
      label: 'Average Translation Coverage',
      value: `${avg}% across all languages and sheets`,
    });
  }

  // Language with best/worst coverage
  const langTotals = {};
  const langCounts = {};
  for (const sr of report.sheets) {
    for (const [lang, pct] of Object.entries(sr.coverage)) {
      langTotals[lang] = (langTotals[lang] || 0) + pct;
      langCounts[lang] = (langCounts[lang] || 0) + 1;
    }
  }
  const langAvgs = {};
  for (const lang of Object.keys(langTotals)) {
    langAvgs[lang] = Math.round(langTotals[lang] / langCounts[lang]);
  }
  const langEntries = Object.entries(langAvgs);
  if (langEntries.length > 0) {
    const best = langEntries.reduce((a, b) => a[1] > b[1] ? a : b);
    const worst = langEntries.reduce((a, b) => a[1] < b[1] ? a : b);
    stats.push({
      icon: 'trophy',
      label: 'Best Covered Language',
      value: `${best[0]} at ${best[1]}%`,
    });
    if (worst[0] !== best[0]) {
      stats.push({
        icon: 'warning',
        label: 'Least Covered Language',
        value: `${worst[0]} at ${worst[1]}%`,
      });
    }
  }

  // Change rate
  if (report.totalKeysProcessed > 0) {
    const changeRate = ((report.totalChanged / report.totalKeysProcessed) * 100).toFixed(1);
    stats.push({
      icon: 'pencil',
      label: 'English Change Rate',
      value: `${changeRate}% of keys had English text modified`,
    });
  }

  // New content ratio
  if (report.totalNew > 0) {
    stats.push({
      icon: 'sparkles',
      label: 'Fresh Content',
      value: `${report.totalNew} brand new keys need translation across ${report.totalLanguages} languages — that's ${report.totalNew * report.totalLanguages} new cells to fill!`,
    });
  }

  // Deprecation toll
  if (report.totalRemoved > 0) {
    stats.push({
      icon: 'tombstone',
      label: 'Deprecation Toll',
      value: `${report.totalRemoved} keys were retired, taking ${report.totalRemoved * report.totalLanguages} translations with them into the void`,
    });
  }

  return stats;
}

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Localization Merger running at http://localhost:${PORT}`);
});
