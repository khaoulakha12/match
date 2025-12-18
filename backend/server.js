const express = require('express');
const cors = require('cors');
const multer = require('multer');
const ExcelJS = require('exceljs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json());

app.use(express.static(path.join(__dirname, '..', 'frontend')));

const storage = multer.memoryStorage();
const upload = multer({
  storage,
  fileFilter: (req, file, cb) => {
    const allowed =
      file.mimetype ===
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
      file.mimetype === 'application/vnd.ms-excel';
    if (!allowed) {
      return cb(new Error('Only Excel files are allowed (.xlsx, .xls)'));
    }
    cb(null, true);
  }
}).fields([
  { name: 'sourceExcel', maxCount: 1 },
  { name: 'targetExcel', maxCount: 1 }
]);

function normalizeName(raw) {
  if (!raw) return '';
  let s = String(raw)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');

  s = s.replace(/\bkg\b/g, ' ');

  s = s.replace(/[^a-z0-9\s]/g, ' ');

  return s.trim().replace(/\s+/g, ' ');
}

function normalizeProductKey(raw) {
  let base = normalizeName(raw);
  if (!base) return '';

  if (base.includes('oignon')) {
    base = base.replace(/\boignons\b/g, 'oignon');
    base = base.replace(/\bfrais\b/g, 'sec');
  }

  const stopWords = new Set([
    'import',
    'locale',
    'local',
    'hass',
    'filiere',
    'filiere',
    'au'
  ]);

  const parts = base
    .split(' ')
    .filter((p) => p && !stopWords.has(p));

  return parts.join(' ');
}

async function buildSourceLookup(buffer) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error('Source Excel has no sheets');

  const headerRow = sheet.getRow(1);
  const colIndexes = { name: null, pa: null, pv: null, date: null };
  let bestPaScore = 0;

  headerRow.eachCell((cell, colNumber) => {
    const header = normalizeName(cell.text ?? cell.value);

    if (
      header.includes('libelle') ||
      header.includes('designation') ||
      header.includes('desigation') || // just in case of typo
      header.includes('article') ||
      header.includes('produit') ||
      header.includes('fruits') ||
      header.includes('legumes')
    ) {
      colIndexes.name = colNumber;
      return;
    }

    if (
      header.includes('date mouv') ||
      (header.includes('date') && header.includes('mouv'))
    ) {
      colIndexes.date = colNumber;
      return;
    }

    let paScore = 0;
    if (
      header.includes('prix dachat') ||
      header.includes("prix d'achat") ||
      header.includes('prix achat') ||
      header.includes('prix d achat') ||
      (header.includes('prix') && header.includes("d'achat"))
    ) {
      paScore += 1;
    }
    if (header.includes('unita')) {
    }
    if (header === 'pa') {
      paScore += 1;
    }

    if (paScore > bestPaScore) {
      bestPaScore = paScore;
      if (paScore > 0) {
        colIndexes.pa = colNumber;
      }
    }

    // PV (Prix de vente)
    const isPvLike =
      header.includes('prix de vente') ||
      (header.includes('prix') && header.includes('vente')) ||
      header === 'pv';

    if (isPvLike) {
      colIndexes.pv = colNumber;
    }
  });

  if (!colIndexes.name || !colIndexes.pa || !colIndexes.pv) {
    throw new Error(
      'Could not detect expected columns in source file (libellé, PA, PV)'
    );
  }

  const map = new Map();

  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const nameCell = row.getCell(colIndexes.name);
    const rawName = nameCell.text ?? nameCell.value;
    const key = normalizeProductKey(rawName);
    if (!key) return;

    const paCell = row.getCell(colIndexes.pa);
    const pvCell = row.getCell(colIndexes.pv);
    const pa = (paCell.text ?? paCell.value) || '';
    const pv = (pvCell.text ?? pvCell.value) || '';

    let date = null;
    if (colIndexes.date) {
      const dateCell = row.getCell(colIndexes.date);
      const dv = dateCell.value;
      if (dv instanceof Date) {
        date = dv;
      } else if (typeof dv === 'string' && dv.trim()) {
        const parsed = new Date(dv);
        if (!isNaN(parsed.getTime())) {
          date = parsed;
        }
      }
    }

    if (key.includes('tomate')) {
      console.log('[SOURCE] key=', key, 'PA=', pa, 'PV=', pv, 'date=', date);
    }
    const rawNameNorm = normalizeName(rawName);
    let qualityScore = 0;
    const isHass = rawNameNorm.includes('hass');

    if (rawNameNorm.includes('locale') || rawNameNorm.includes('local')) {
      qualityScore += 3;
    }
    if (isHass) {
      qualityScore += 2;
    }
    if (rawNameNorm.includes('import')) {
      qualityScore -= 2;
    }

    const existing = map.get(key);

    if (!existing) {
      map.set(key, { pa, pv, date, qualityScore, isHass });
      return;
    }

    const existingScore = existing.qualityScore ?? 0;
    const existingIsHass = !!existing.isHass;

    if (isHass && !existingIsHass) {
      map.set(key, { pa, pv, date, qualityScore, isHass });
      return;
    }

    if (!isHass && existingIsHass) {
      return;
    }

    if (date && existing.date instanceof Date) {
      if (date > existing.date) {
        map.set(key, { pa, pv, date, qualityScore, isHass });
      } else if (date.getTime() === existing.date.getTime()) {
        if (qualityScore > existingScore) {
          map.set(key, { pa, pv, date, qualityScore, isHass });
        }
      }
    } else if (date && !existing.date) {
      map.set(key, { pa, pv, date, qualityScore, isHass });
    } else if (!date && !existing.date && qualityScore > existingScore) {
      map.set(key, { pa, pv, date, qualityScore, isHass });
    }
  });

  return map;
}

async function processTarget(buffer, lookup) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error('Target Excel has no sheets');

   function findColumnByHeaderPattern(matcher, maxRows = 20) {
     const limit = Math.min(maxRows, sheet.rowCount);
     for (let r = 1; r <= limit; r++) {
       const row = sheet.getRow(r);
       let foundCol = null;
       row.eachCell((cell, colNumber) => {
         const txt = cell.text ?? cell.value;
         const h = normalizeName(txt);
         if (!h) return;
         if (matcher(h) && foundCol == null) {
           foundCol = colNumber;
         }
       });
       if (foundCol != null) return foundCol;
     }
     return null;
   }

  let headerRowIndex = 1;
  let foundStrict = false;
  for (let i = 1; i <= sheet.rowCount; i++) {
    const row = sheet.getRow(i);
    let hasEan = false;
    let hasCodeInterne = false;
    let hasAnyHeaderToken = false;

    row.eachCell((cell) => {
      const h = normalizeName(cell.value);
      if (!h) return;
      if (h.includes('ean')) hasEan = true;
      if (h.includes('code interne')) hasCodeInterne = true;
      if (
        h.includes('ean') ||
        h.includes('code interne') ||
        h.includes('libelle') ||
        h.includes('fruits') ||
        h.includes('legumes')
      ) {
        hasAnyHeaderToken = true;
      }
    });

    if (hasEan && hasCodeInterne) {
      headerRowIndex = i;
      foundStrict = true;
      break;
    }

    if (!foundStrict && hasAnyHeaderToken) {
      headerRowIndex = i;
    }
  }

  const headerRow = sheet.getRow(headerRowIndex);
  const colIndexes = {
    nameCols: [],
    paCarrefour: null,
    pvCarrefourOujda: null,
    codeInterne: null
  };

  function combinedHeaderForCol(colNumber) {
    const parts = [];

    const rowsToCheck = [
      Math.max(1, headerRowIndex - 1),
      headerRowIndex,
      headerRowIndex + 1,
      headerRowIndex + 2
    ];

    for (const r of rowsToCheck) {
      if (r < 1 || r > sheet.rowCount) continue;
      const cell = sheet.getRow(r).getCell(colNumber);
      const txt = cell.text ?? cell.value;
      if (txt) parts.push(String(txt));
    }

    return normalizeName(parts.join(' '));
  }

  headerRow.eachCell((cell, colNumber) => {
    const header = combinedHeaderForCol(colNumber);

    if (header.includes('code interne')) {
      colIndexes.codeInterne = colNumber;
      return;
    }

    if (
      header.includes('libelle') ||
      header.includes('designation') ||
      header.includes('desigation') ||
      header.includes('article') ||
      header.includes('produit') ||
      header.includes('fruits') ||
      header.includes('legumes')
    ) {
      colIndexes.nameCols.push(colNumber);
      return;
    }

    if (
      header.includes('pa carrefour') ||
      header.includes('pa_carrefour') ||
      (header.includes('pa') && header.includes('carrefour') && header.includes('oujda')) ||
      (header.includes('pa') && header.includes('carrefour'))
    ) {
      colIndexes.paCarrefour = colNumber;
      return;
    }

    if (
      header.includes('pv carrefour oujda') ||
      header.includes('pv_carrefour_oujda') ||
      (header.includes('pv') && header.includes('carrefour') && header.includes('oujda')) ||
      (header.includes('pv') && header.includes('carrefour'))
    ) {
      colIndexes.pvCarrefourOujda = colNumber;
    }
  });

  if (!colIndexes.paCarrefour) {
    colIndexes.paCarrefour = findColumnByHeaderPattern((h) => {
      return (
        h.includes('pa carrefour') ||
        (h.includes('pa') && h.includes('carrefour') && h.includes('oujda')) ||
        (h.includes('pa') && h.includes('carrefour'))
      );
    });
  }

  if (!colIndexes.pvCarrefourOujda) {
    colIndexes.pvCarrefourOujda = findColumnByHeaderPattern((h) => {
      return (
        h.includes('pv carrefour oujda') ||
        (h.includes('pv') && h.includes('carrefour') && h.includes('oujda')) ||
        (h.includes('pv') && h.includes('carrefour'))
      );
    });
  }

  if (!colIndexes.nameCols.length && colIndexes.codeInterne) {
    const upperBound =
      colIndexes.paCarrefour || colIndexes.pvCarrefourOujda || headerRow.cellCount;
    for (let c = colIndexes.codeInterne + 1; c < upperBound; c++) {
      colIndexes.nameCols.push(c);
    }
  }

  if (!colIndexes.nameCols.length) {
    throw new Error(
      'Could not detect product name column in target file (Libellé / FRUITS / LEGUMES / etc.)'
    );
  }

  const nextCol = headerRow.cellCount + 1;
  if (!colIndexes.paCarrefour) {
    colIndexes.paCarrefour = nextCol;
    headerRow.getCell(colIndexes.paCarrefour).value = 'PA Carrefour';
  }
  if (!colIndexes.pvCarrefourOujda) {
    colIndexes.pvCarrefourOujda = colIndexes.paCarrefour + 1;
    headerRow.getCell(colIndexes.pvCarrefourOujda).value = 'PV Carrefour Oujda';
  }
  headerRow.commit();

  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === headerRowIndex) return;

    let rawName = null;
    for (const col of colIndexes.nameCols) {
      const cell = row.getCell(col);
      const v = cell.text ?? cell.value;
      if (v != null && v !== '') {
        rawName = v;
        break;
      }
    }

    const key = normalizeProductKey(rawName);
    if (!key) return;

    const entry = lookup.get(key);

    if (key.includes('tomate')) {
      console.log(
        '[TARGET] key=',
        key,
        'matched=',
        !!entry,
        'row=',
        rowNumber,
        'paCol=',
        colIndexes.paCarrefour,
        'pvCol=',
        colIndexes.pvCarrefourOujda,
        'entry=',
        entry
      );
    }

    const paCell = row.getCell(colIndexes.paCarrefour);
    const pvCell = row.getCell(colIndexes.pvCarrefourOujda);

    if (entry) {
      paCell.value = entry.pa;
      pvCell.value = entry.pv;
    } else {
      const paEmpty =
        paCell.value == null ||
        paCell.value === '' ||
        String(paCell.value).trim() === '0';
      const pvEmpty =
        pvCell.value == null ||
        pvCell.value === '' ||
        String(pvCell.value).trim() === '0';

      if (paEmpty) paCell.value = 'ND';
      if (pvEmpty) pvCell.value = 'ND';
    }

    row.commit();
  });

  const bufferOut = await workbook.xlsx.writeBuffer();
  return Buffer.from(bufferOut);
}

async function buildPreview(buffer, maxRows = 50) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error('Excel file has no sheets');

  let headerRowIndex = 1;
  let foundStrict = false;
  for (let i = 1; i <= sheet.rowCount; i++) {
    const row = sheet.getRow(i);
    let hasEan = false;
    let hasCodeInterne = false;
    let hasAnyHeaderToken = false;

    row.eachCell((cell) => {
      const h = normalizeName(cell.value);
      if (!h) return;
      if (h.includes('ean')) hasEan = true;
      if (h.includes('code interne')) hasCodeInterne = true;
      if (
        h.includes('ean') ||
        h.includes('code interne') ||
        h.includes('libelle') ||
        h.includes('fruits') ||
        h.includes('legumes')
      ) {
        hasAnyHeaderToken = true;
      }
    });

    if (hasEan && hasCodeInterne) {
      headerRowIndex = i;
      foundStrict = true;
      break;
    }

    if (!foundStrict && hasAnyHeaderToken) {
      headerRowIndex = i;
    }
  }

  const headerRow = sheet.getRow(headerRowIndex);
  const headers = [];
  const maxCol = headerRow.cellCount;

  function isHeaderLike(text) {
    if (!text) return false;
    const h = normalizeName(text);
    if (!h) return false;
    return (
      h.includes('ean') ||
      h.includes('code interne') ||
      h.includes('libelle') ||
      h.includes('designation') ||
      h.includes('article') ||
      h.includes('produit') ||
      h.includes('fruits') ||
      h.includes('legumes') ||
      h.includes('pa carrefour') ||
      h.includes('pv carrefour') ||
      h === 'pa' ||
      h === 'pv'
    );
  }

  if (headerRowIndex === 1) {
    for (let colNumber = 1; colNumber <= maxCol; colNumber++) {
      headers[colNumber - 1] = headerRow.getCell(colNumber).text;
    }
  } else {
    for (let colNumber = 1; colNumber <= maxCol; colNumber++) {
      const parts = [];

      const above = sheet
        .getRow(Math.max(1, headerRowIndex - 1))
        .getCell(colNumber).text;
      const main = headerRow.getCell(colNumber).text;
      const below =
        headerRowIndex + 1 <= sheet.rowCount
          ? sheet.getRow(headerRowIndex + 1).getCell(colNumber).text
          : '';

      // Prefer real header labels only:
      // - Always include "above" / "main" when they look like headers.
      // - Only include "below" when it also looks like a header.
      if (isHeaderLike(above)) parts.push(above);
      if (isHeaderLike(main) && main !== above) parts.push(main);
      if (isHeaderLike(below) && below !== main) parts.push(below);

      // Fallback: if nothing looked like a header, keep the original main text
      // (this preserves simple layouts).
      if (!parts.length) {
        parts.push(main || above || below || '');
      }

      headers[colNumber - 1] = parts.join(' ').trim();
    }
  }

  const rows = [];
  sheet.eachRow((row, rowNumber) => {
    if (rowNumber <= headerRowIndex) return;
    if (rows.length >= maxRows) return;
    const values = [];
    row.eachCell((cell, colNumber) => {
      values[colNumber - 1] = cell.text;
    });
    rows.push(values);
  });

  return { headers, rows };
}

app.post('/preview', (req, res) => {
  upload(req, res, async (err) => {
    if (err) {
      return res.status(400).json({ error: err.message || 'Upload error' });
    }

    try {
      const sourceFile = req.files?.sourceExcel?.[0];
      const targetFile = req.files?.targetExcel?.[0];

      if (!sourceFile || !targetFile) {
        return res
          .status(400)
          .json({ error: 'Both sourceExcel and targetExcel files are required' });
      }

      const [sourcePreview, targetPreview] = await Promise.all([
        buildPreview(sourceFile.buffer),
        buildPreview(targetFile.buffer)
      ]);

      return res.json({
        source: sourcePreview,
        target: targetPreview
      });
    } catch (e) {
      console.error(e);
      return res
        .status(500)
        .json({ error: 'Error generating preview', details: e.message });
    }
  });
});

app.post('/upload', (req, res) => {
  upload(req, res, async (err) => {
    if (err) {
      return res.status(400).json({ error: err.message || 'Upload error' });
    }

    try {
      const sourceFile = req.files?.sourceExcel?.[0];
      const targetFile = req.files?.targetExcel?.[0];

      if (!sourceFile || !targetFile) {
        return res
          .status(400)
          .json({ error: 'Both sourceExcel and targetExcel files are required' });
      }

      const lookup = await buildSourceLookup(sourceFile.buffer);
      const processedBuffer = await processTarget(targetFile.buffer, lookup);

      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        'attachment; filename="processed-target.xlsx"'
      );
      return res.send(processedBuffer);
    } catch (e) {
      console.error(e);
      return res
        .status(500)
        .json({ error: 'Error processing Excel files', details: e.message });
    }
  });
});

app.listen(PORT, () => {
  console.log(`Server listening on http://localhost:${PORT}`);
});


