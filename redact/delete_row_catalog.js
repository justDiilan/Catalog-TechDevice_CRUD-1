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

/**  ===== 1. АВТО-ПІДТЯГАННЯ ДАНИХ З «КАТАЛОГУ» У CRUD =====  */
function onedit_getDataCat(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(0)) return;

  try {
    const sheetName     = 'CRUD КАТАЛОГ';
    const srcSheetName  = 'КАТАЛОГ';
    const targetRows    = [1005, 1006, 1007, 1008, 1009];
    const triggerCol    = 6;         // F
    const chkCell       = 'D1005';   // чек-бокс

    /* межі блоків — без змін */
    const BLOCK1_START       = 6,   BLOCK1_END       = 14;
    const BLOCK2_START       = 91,  BLOCK2_END       = 113;
    const DUP_BLOCK_START    = 117, DUP_BLOCK_END    = 188;
    const BLOCK3_START       = 190, BLOCK3_END       = 205;
    const IGNORE_COL         = 112; // DH

    const range = e.range;
    const sh    = range.getSheet();
    if (sh.getName() !== sheetName) return;

    /* ✔ клік на чек-бокс */
    if (range.getA1Notation() === chkCell && range.isChecked()) {
      if (
        SpreadsheetApp.getUi()
          .alert('Редагування', 'Ви хочете перенести зміни до «КАТАЛОГ»?', SpreadsheetApp.getUi().ButtonSet.YES_NO)
        === SpreadsheetApp.getUi().Button.YES
      ) {
        editFromCrudToResult_cat();
      }
      range.uncheck();
      return;
    }

    /* ✔ спрацьовуємо лише на F-стовпці потрібних рядків */
    const row = range.getRow(), col = range.getColumn();
    if (!targetRows.includes(row) || col !== triggerCol) return;

    const id = (e.value || '').toString().trim();
    if (!id) return;

    /* === знайти запис у «КАТАЛОЗІ» === */
    const ss     = SpreadsheetApp.getActiveSpreadsheet();
    const src    = ss.getSheetByName(srcSheetName);
    const srcHdr = src.getRange(5, 1, 1, src.getLastColumn()).getValues()[0];
    const idCol  = srcHdr.indexOf('Артикул');
    if (idCol === -1) {
      SpreadsheetApp.getUi().alert('У «КАТАЛОГ» не знайдено «Артикул».');
      return;
    }

    const ids    = src.getRange(1, idCol + 1, src.getLastRow()).getValues();
    let   srcRow = ids.findIndex(r => (r[0] || '').toString().trim() === id);
    if (srcRow === -1) {                     // нічого не знайдено
      safeClearRowCat(sh, row, 6, 5);        // *** NEW
      return;
    }
    srcRow += 1;

    /* === мапінг заголовків === */
    const tgtHdr  = sh.getRange(5, 6, 1, sh.getLastColumn() - 5).getValues()[0];
    const srcVals = src.getRange(srcRow, 1, 1, src.getLastColumn()).getValues()[0];

    const hdrCounter = {};
    const out = tgtHdr.map((h, i) => {
      const realCol = 6 + i;
      const allow =
        (
          (realCol >= BLOCK1_START && realCol <= BLOCK1_END) ||
          (realCol >= BLOCK2_START && realCol <= BLOCK2_END) ||
          (realCol >= DUP_BLOCK_START && realCol <= DUP_BLOCK_END) ||
          (realCol >= BLOCK3_START && realCol <= BLOCK3_END)
        ) && realCol !== IGNORE_COL;

      if (!allow || !h) return '';

      hdrCounter[h] = (hdrCounter[h] || 0) + 1;
      let found = 0;
      for (let j = 0; j < srcHdr.length; j++) {
        if (srcHdr[j] === h) {
          found++;
          if (found === hdrCounter[h]) return srcVals[j];
        }
      }
      return '';
    });

    sh.getRange(row, 6, 1, out.length).setValues([out]);

  } finally {
    lock.releaseLock();
  }
}


/**  ===== 2. ПЕРЕНЕСЕННЯ З CRUD → «КАТАЛОГ» =====  */
function editFromCrudToResult_cat() {
  const ui   = SpreadsheetApp.getUi();
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const crud = ss.getSheetByName('CRUD КАТАЛОГ');
  const res  = ss.getSheetByName('КАТАЛОГ');

  const HDR_ROW = 5;
  const BASE    = 1005;
  const MAX_OFF = 5;

  const BLOCK1_START = 6,   BLOCK1_END = 14;
  const BLOCK2_START = 91,  BLOCK2_END = 113;
  const DUP_BLOCK_START = 117, DUP_BLOCK_END = 188;
  const BLOCK3_START = 190, BLOCK3_END = 205;
  const DL_COL = 116;

  const choice = ui.prompt('Які пристрої редагувати?', 'Введіть номери (1,3:4…)', ui.ButtonSet.OK_CANCEL);
  if (choice.getSelectedButton() !== ui.Button.OK) return;

  const rows = edit_parseInputToIndices_cat(choice.getResponseText(), BASE, MAX_OFF);
  if (!rows.length) { ui.alert('Некоректний вибір (дозволено 1–5).'); return; }

  /* валідація C та DL */
  const valC  = crud.getRange(`C${BASE}:C${BASE + MAX_OFF - 1}`).getValues().flat();
  const valDL = crud.getRange(`DL${BASE}:DL${BASE + MAX_OFF - 1}`).getValues().flat();
  const bad   = rows.filter(r => valC[r - BASE] === false || valDL[r - BASE] === false);

  if (bad.length) {
    highlightValidationErrors_cat(crud, bad);
    bad.forEach(r => highlightHeaderPairErrors_cat(crud, r));
    ui.alert('❌ Помилка валідації! Виправте та спробуйте знову.');
    return;
  } else clearPreviousFormatting_cat(crud, rows);

  /* заголовки */
  const crudHdr = crud.getRange(HDR_ROW, 1, 1, crud.getLastColumn())
                      .getValues()[0].map(h => (h || '').toString().trim());
  const resHdr  = res .getRange(HDR_ROW, 1, 1, res .getLastColumn())
                      .getValues()[0].map(h => (h || '').toString().trim());

  const idCrud = crudHdr.indexOf('Артикул');
  const idRes  = resHdr .indexOf('Артикул');
  if (idCrud === -1 || idRes === -1) { ui.alert('Не знайдено колонку «Артикул».'); return; }

  const ALLOWED_BLOCKS = [
    { start: BLOCK1_START,    end: BLOCK1_END     },
    { start: BLOCK2_START,    end: BLOCK2_END     },
    { start: DUP_BLOCK_START, end: DUP_BLOCK_END  },
    { start: BLOCK3_START,    end: BLOCK3_END     }
  ];

  let updated = 0;

  rows.forEach(r => {
    const cVals = crud.getRange(r, 1, 1, crudHdr.length).getValues()[0];
    const id    = (cVals[idCrud] || '').toString().trim();
    if (!id) return;

    /* шукаємо в «Каталозі» */
    const resIDs = res.getRange(HDR_ROW + 1, idRes + 1, res.getLastRow() - HDR_ROW)
                      .getValues().flat();
    const iRes   = resIDs.indexOf(id);
    if (iRes === -1) return;

    const rVals = res.getRange(HDR_ROW + 1 + iRes, 1, 1, resHdr.length).getValues()[0];

    const occ = {};
    resHdr.forEach((h, i) => {
      if (!h) return;
      const matches = crudHdr
        .map((ch, idx) => ({ ch, idx }))
        .filter(o =>
          o.ch === h &&
          ALLOWED_BLOCKS.some(b => (o.idx + 1) >= b.start && (o.idx + 1) <= b.end)
        );

      const n = occ[h] || 0;
      if (matches[n]) {
        rVals[i] = cVals[matches[n].idx];
        occ[h]   = n + 1;
      }
    });

    res.getRange(HDR_ROW + 1 + iRes, 1, 1, rVals.length).setValues([rVals]);
    updated++;

    /* безпечне очищення в CRUD */
    safeClearCrudCat(crud, r, crudHdr, DL_COL);       // *** NEW
  });

  ui.alert(updated ? `✅ Оновлено: ${updated}` : '⚠️ Нічого не оновлено.');
}


/* ===== 3. ДОПОМІЖНІ ФУНКЦІЇ (зсув на F-колонку) ===== */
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






function onedit_delete_cat(e) {
  const sheet = e.range.getSheet();
  const sheetName = "CRUD КАТАЛОГ";

  if (sheet.getName() !== sheetName) return;

  const checkBoxCellDelete = 'D1010';

  if (e.range.getA1Notation() === checkBoxCellDelete && e.range.isChecked()) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      "Видалення",
      "Ви справді хочете видалити пристрій із 'КАТАЛОГ'?",
      ui.ButtonSet.YES_NO
    );

    if (response === ui.Button.YES) {
      deleteFromCrud_cat();
    }

    e.range.uncheck();
  }
}

function deleteFromCrud_cat() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crudSheet = ss.getSheetByName("CRUD КАТАЛОГ");
  const resultSheet = ss.getSheetByName("КАТАЛОГ");
  const headerRow = 5;
  const baseRow = 1005;
  const maxRowOffset = 5;
  const idColName = "Артикул";

  const response = ui.prompt("Видалення пристрою", "Введіть номер рядка для видалення (1–5)", ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;

  const selectedRowNum = parseInt(response.getResponseText().trim());
  if (isNaN(selectedRowNum) || selectedRowNum < 1 || selectedRowNum > maxRowOffset) {
    ui.alert("Введено некоректний номер. Дозволено 1–5.");
    return;
  }

  const crudRow = baseRow + selectedRowNum - 1;

  const crudHeaders = crudSheet.getRange(headerRow, 1, 1, crudSheet.getLastColumn()).getValues()[0];
  const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0];

  const idColCrud = crudHeaders.indexOf(idColName);
  const idColResult = resultHeaders.indexOf(idColName);

  if (idColCrud === -1 || idColResult === -1) {
    ui.alert("Колонка 'Артикул' не знайдена.");
    return;
  }

  const idValue = crudSheet.getRange(crudRow, idColCrud + 1).getValue().toString().trim();
  if (!idValue) {
    ui.alert("У вибраному рядку немає значення 'Артикул'.");
    return;
  }

  const resultIds = resultSheet.getRange(headerRow + 1, idColResult + 1, resultSheet.getLastRow() - headerRow).getValues().flat();
  const rowIndexInResult = resultIds.findIndex(v => (v || "").toString().trim() === idValue);

  if (rowIndexInResult === -1) {
    ui.alert(`Пристрій \"${idValue}\" не знайдено у \"КАТАЛОГ\".`);
    return;
  }

  resultSheet.deleteRow(headerRow + 1 + rowIndexInResult);

  // Очищаємо CRUD-рядок після видалення, окрім колонки A
  crudSheet.getRange(crudRow, 2, 1, crudHeaders.length - 1).clearContent();

  ui.alert(`✅ Пристрій \"${idValue}\" видалено успішно.`);
}
