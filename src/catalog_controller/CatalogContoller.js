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
