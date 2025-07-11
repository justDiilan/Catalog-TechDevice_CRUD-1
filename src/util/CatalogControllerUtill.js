function highlightValidationErrors_cat(sheet, invalidIndices) {
  const checkRow = sheet.getRange(6, 10, 1, sheet.getLastColumn() - 9).getValues()[0];
  checkRow.forEach((checked, colIdx) => {
    if (checked === true) {
      invalidIndices.forEach(idx => {
        const cell = sheet.getRange(idx, colIdx + 10);
        if (cell.getValue() === '') cell.setBackground('#FFCCCC');
      });
    }
  });
}

function highlightHeaderPairErrors_cat(sheet, row) {
  const headerRow = 5;
  const startCol = 10;
  const endCol = sheet.getLastColumn();
  const headers = sheet.getRange(headerRow, startCol, 1, endCol - startCol + 1).getValues()[0];
  const rowValues = sheet.getRange(row, startCol, 1, endCol - startCol + 1).getValues()[0];

  for (let col = 0; col < headers.length - 1; col++) {
    if (
      headers[col] === "Заповнити при наслідуванні" &&
      headers[col + 1] === "Не можна перевизначити при наслідуванні"
    ) {
      if (rowValues[col] === rowValues[col + 1]) {
        sheet.getRange(row, col + startCol).setBackground('#FFCCCC');
        sheet.getRange(row, col + startCol + 1).setBackground('#FFCCCC');
      }
    }
  }
}

/* --- тепер фарбуємо tech-стовпець + 2 наступних (DN, DO …) --- */
function highlightValidationErrors_cat(sheet, rows) {
  const checkRow = sheet.getRange(6, 6, 1, sheet.getLastColumn() - 5).getValues()[0];

  rows.forEach(r => {
    checkRow.forEach((ok, i) => {
      if (ok === true) {
        const baseCol = i + 6;              // фактичний номер стовпця
        const val = sheet.getRange(r, baseCol).getValue();
        if (val === '' || val === null) {
          /* фарбуємо DM + DN + DO (або DP + DQ + DR …) */
          for (let shift = 0; shift < 3; shift++) {
            const c = baseCol + shift;
            if (c <= sheet.getLastColumn())
              sheet.getRange(r, c).setBackground('#FFCCCC');
          }
        }
      }
    });
  });
}

function highlightHeaderPairErrors_cat(sheet, row) {
  const hdr    = sheet.getRange(5, 6, 1, sheet.getLastColumn() - 5).getValues()[0];
  const values = sheet.getRange(row, 6, 1, sheet.getLastColumn() - 5).getValues()[0];

  for (let c = 0; c < hdr.length - 1; c++) {
    if (
      hdr[c] === 'Заповнити при наслідуванні' &&
      hdr[c + 1] === 'Не можна перевизначити при наслідуванні' &&
      values[c] === values[c + 1]
    ) {
      sheet.getRange(row, c + 6).setBackground('#FFCCCC');
      sheet.getRange(row, c + 7).setBackground('#FFCCCC');
    }
  }
}

/*********************  Глобальні константи  *********************/
const KEEP_HEADERS_CAT = [
  'Валідація',
  'Валідація 2',
  'Валідація + Зона створення'
];

/**
 * Очищає клітинки рядка, крім тих,
 * заголовок яких міститься в KEEP_HEADERS
 */
function safeClearRowCat(sheet, row, startCol, headerRow) {
  const hdr = sheet
    .getRange(headerRow, startCol, 1, sheet.getLastColumn() - startCol + 1)
    .getValues()[0]
    .map(h => h.toString().trim());

  const rng  = sheet.getRange(row, startCol, 1, hdr.length);
  const vals = rng.getValues()[0];

  hdr.forEach((h, i) => {
    if (!KEEP_HEADERS_CAT.includes(h)) vals[i] = '';
  });
  rng.setValues([vals]);
}

/**
 * Очищає CRUD-рядок після копіювання, лишаючи колонку А,
 * DL та колонки з KEEP_HEADERS
 */
function safeClearCrudCat(sheet, row, crudHdr, dlCol) {
  crudHdr.forEach((h, idx) => {
    const col = idx + 1;
    if (col === 1 || col === dlCol) return;           // лишаємо A та DL
    if (KEEP_HEADERS_CAT.includes(h)) return;             // лишаємо валід. колонки
    sheet.getRange(row, col).clearContent();
  });
}

/**
 * Для ADD: из ввода "1,3:4" и параметров baseRow,maxOffset
 * возвращает абсолютные номера строк CRUD (1000…1004).
 * @param {string} txt
 * @param {number} baseRow
 * @param {number} maxOffset
 * @returns {number[]}
 */
function parseRowRangeInputAbsolute(txt, baseRow, maxOffset) {
  return txt
      .split(/[,;\s]+/)
      .flatMap(tok => {
        if (!tok) return [];
        if (tok.includes(':')) {
          const [a,b] = tok.split(':').map(Number);
          if (!Number.isInteger(a) || !Number.isInteger(b)) return [];
          return Array.from({length: b-a+1}, (_,i) => a + i);
        }
        const n = Number(tok);
        return Number.isInteger(n) ? [n] : [];
      })
      .filter(n => n >= 1 && n <= maxOffset)
      .map(rel => baseRow + rel - 1);
}

/**
 * Для EDIT: из ввода "1,3:4" и maxOffset возвращает относительные [1…5].
 * @param {string} txt
 * @param {number} maxOffset
 * @returns {number[]}
 */
function parseRowRangeInputRelative(txt, maxOffset) {
  return txt
      .split(/[,;\s]+/)
      .flatMap(tok => {
        if (!tok) return [];
        if (tok.includes(':')) {
          const [a,b] = tok.split(':').map(Number);
          if (!Number.isInteger(a) || !Number.isInteger(b)) return [];
          return Array.from({length: b-a+1}, (_,i) => a + i);
        }
        const n = Number(tok);
        return Number.isInteger(n) ? [n] : [];
      })
      .filter(n => n >= 1 && n <= maxOffset);
}