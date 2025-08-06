function clearPreviousFormatting_cat(sheet, rowIndices) {
  rowIndices.forEach(row => {
    sheet.getRange(row, 10, 1, sheet.getLastColumn() - 9).setBackground(null);
  });
}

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

function parseInputToIndices_cat(input, baseRow) {
  input = input.replace(/і/g, ",").replace(/ /g, "");
  const parts = input.split(",");
  const indices = new Set();

  parts.forEach(part => {
    if (/^\d+$/.test(part)) {
      indices.add(baseRow + parseInt(part) - 1);
    } else if (/^(\d+):(\d+)$/.test(part)) {
      const [, start, end] = part.match(/(\d+):(\d+)/);
      for (let i = parseInt(start); i <= parseInt(end); i++) {
        indices.add(baseRow + i - 1);
      }
    }
  });

  return Array.from(indices).sort((a, b) => a - b);
}


function clearPreviousFormatting_cat(sheet, rows) {
  rows.forEach(r =>
      sheet.getRange(r, 6, 1, sheet.getLastColumn() - 5).setBackground(null)
  );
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

/* --- парсер інпуту «1,3:5…» --- */
function edit_parseInputToIndices_cat(input, base, maxOff) {
  input = input.replace(/і/g, ',').replace(/ /g, '');
  const parts   = input.split(',');
  const indices = new Set();

  parts.forEach(p => {
    if (/^\d+$/.test(p)) {
      const n = +p;
      if (n >= 1 && n <= maxOff) indices.add(base + n - 1);
    } else if (/^(\d+):(\d+)$/.test(p)) {
      const [_, s, e] = p.match(/(\d+):(\d+)/);
      for (let i = +s; i <= +e; i++) if (i >= 1 && i <= maxOff) indices.add(base + i - 1);
    }
  });

  return [...indices].sort((a, b) => a - b);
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