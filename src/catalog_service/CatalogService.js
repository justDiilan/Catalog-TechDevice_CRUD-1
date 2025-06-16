// Helo test /
function addMultipleRowsByPrompt_cat() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crudSheet   = ss.getSheetByName('CRUD КАТАЛОГ');
  const resultSheet = ss.getSheetByName('КАТАЛОГ');

  const HEADER_ROW  = 5;
  const BASE_ROW    = 1000;
  const MAX_INPUT   = 5;

  const SIMPLE_BLOCKS = [
    { start: 6,  end: 14  },
    { start: 91, end: 113 },
    { start: 190,end: 205 }
  ];

  const VALIDATION_COLS = ['C', 'DL'];

  const DUPLICATE_CHECK_START = 117; // DM
  const DUPLICATE_CHECK_END   = 188; // GF

  /* ---------- мапа заголовків P:CJ → колонка ------------------ */
  const PCJ_START = 16;                      // P
  const PCJ_END   = 86;                      // CJ
  const pcjHeaders = crudSheet
    .getRange(HEADER_ROW, PCJ_START, 1, PCJ_END - PCJ_START + 1)
    .getValues()[0]
    .map(h => h.toString().trim());
  const headerToPcjCol = {};
  pcjHeaders.forEach((h, idx) => headerToPcjCol[h] = PCJ_START + idx);

  /* ---------- повний рядок заголовків ------------------------- */
  const allHeaders = crudSheet
    .getRange(HEADER_ROW, 1, 1, crudSheet.getLastColumn())
    .getValues()[0]
    .map(h => h.toString().trim());

  /* ---------- вибір рядків користувачем ----------------------- */
  const res = ui.prompt('Які рядки додати?', 'Введіть номери (1, 3:4 …)', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const raw  = parseInputToIndices_cat(res.getResponseText(), BASE_ROW);
  const rows = raw.filter(r => {
    const rel = r - BASE_ROW + 1;
    return rel >= 1 && rel <= MAX_INPUT;
  });
  if (!rows.length) {
    ui.alert('Усі введені номери поза діапазоном 1–5.');
    return;
  }

  /* ---------- зчитуємо чек-бокси C та DL ----------------------- */
  const valCheckRanges = VALIDATION_COLS
    .map(col => crudSheet.getRange(`${col}${BASE_ROW}:${col}${BASE_ROW + MAX_INPUT - 1}`).getValues().flat());

  /* ---------- попередня помилка, якщо хоч одна з C/DL = FALSE -- */
  const bad = rows.filter(r => !valCheckRanges.every(val => val[r - BASE_ROW]));

  /* ---------- додаткові перевірки DM:GF ----------------------- */
  const additionalBad = [];

  rows.forEach(row => {
    const rowIdx = row - BASE_ROW;                       // 0-based
    const cOK    = valCheckRanges[0][rowIdx];            // C
    const dlOK   = valCheckRanges[1][rowIdx];            // DL

    /* --- 1. якщо обидва TRUE — пропускаємо всі перевірки ------- */
    if (cOK && dlOK) {                                   // *** NEW
      // знімаємо можливе попереднє підсвічування DM:GF
      crudSheet
        .getRange(row, DUPLICATE_CHECK_START, 1, DUPLICATE_CHECK_END - DUPLICATE_CHECK_START + 1)
        .setBackground(null);
      return;                                            // ← до наступного row
    }

    /* --- 2. виконуємо старі + нову перевірку ------------------- */
    for (let col = DUPLICATE_CHECK_START; col <= DUPLICATE_CHECK_END; col += 3) {
      const techCell = crudSheet.getRange(row, col);       // DM, DP, …
      const dhCell   = crudSheet.getRange(row, col + 1);   // DN, DQ, …
      const diCell   = crudSheet.getRange(row, col + 2);   // DO, DR, …

      const isFormula = techCell.getFormula() !== '';
      const techVal   = techCell.getValue();
      const dh        = dhCell.getValue();
      const di        = diCell.getValue();

      let hasError = false;

      /* --- нова умова DO == TRUE → звіряємо з «дзеркалом» -------- */
      if (!isFormula && (di === true || di === 'TRUE')) {
        const header      = allHeaders[col - 1];           // заголовок DM-колонки
        const counterpart = headerToPcjCol[header];        // P:CJ
        const mirrorVal   = counterpart ? crudSheet.getRange(row, counterpart).getValue() : '';

        if (techVal.toString().trim() !== mirrorVal.toString().trim()) {
          hasError = true;
        }
      }

      /* --- попередні правила ----------------------------------- */
      if (!isFormula && ((!dh && di) || (dh === di))) {
        hasError = true;
      }

      /* --- результати перевірок -------------------------------- */
      if (hasError) {
        techCell.setBackground('#FFCCCC');
        additionalBad.push(row);
      } else {
        techCell.setBackground(null);
      }
    }
  });

  /* ---------- фінальна агрегація помилок ----------------------- */
  const totalBad = Array.from(new Set(bad.concat(additionalBad)));

  if (totalBad.length) {
    highlightValidationErrors_cat(crudSheet, totalBad);
    totalBad.forEach(r => highlightHeaderPairErrors_cat(crudSheet, r));
    ui.alert('❌ Помилка валідації!', 'Перевірте C, DL та поля DM–GF / P–CJ.', ui.ButtonSet.OK);
    return;
  } else {
    clearPreviousFormatting_cat(crudSheet, rows);
  }

  /* ---------- подальший код додавання у «КАТАЛОГ» — без змін --- */
  const crudHdr = crudSheet.getRange(HEADER_ROW, 1, 1, crudSheet.getLastColumn()).getValues()[0].map(h => h.trim());
  const resHdr  = resultSheet.getRange(HEADER_ROW, 1, 1, resultSheet.getLastColumn()).getValues()[0].map(h => h.trim());
  const idColCrud = crudHdr.indexOf('Артикул');
  const idColRes  = resHdr.indexOf('Артикул');

  if (idColCrud === -1 || idColRes === -1) {
    ui.alert('Не знайдено колонку «Артикул».');
    return;
  }

  const existingIds = new Set(
    resultSheet
      .getRange(HEADER_ROW + 1, idColRes + 1, resultSheet.getLastRow() - HEADER_ROW)
      .getValues()
      .flat()
      .filter(Boolean)
  );

  const rowsToAdd = [];
  let skipped = 0;

  rows.forEach(r => {
    const srcRow = crudSheet.getRange(r, 1, 1, crudHdr.length).getValues()[0];
    const art    = srcRow[idColCrud];
    if (!art || existingIds.has(art)) {
      skipped++;
      return;
    }

    const out = new Array(resHdr.length).fill('');

    resHdr.forEach((h, i) => {
      const allowedCols = [...SIMPLE_BLOCKS, { start: DUPLICATE_CHECK_START, end: DUPLICATE_CHECK_END }];
      const matches = crudHdr
        .map((ch, idx) => ({ ch, idx }))
        .filter(item => item.ch === h && allowedCols.some(b => item.idx + 1 >= b.start && item.idx + 1 <= b.end));

      const occurrence = resHdr.slice(0, i).filter(item => item === h).length;
      if (matches[occurrence]) {
        out[i] = srcRow[matches[occurrence].idx];
      }
    });

    rowsToAdd.push(out);
  });

  if (!rowsToAdd.length) {
    ui.alert('Нема що додавати: усі рядки вже існують або поза діапазоном.');
    return;
  }

  const start = resultSheet.getLastRow() + 1;
  resultSheet.getRange(start, 1, rowsToAdd.length, resHdr.length).setValues(rowsToAdd);
  ui.alert(`✅ Додано: ${rowsToAdd.length}. Пропущено: ${skipped}.`);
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
