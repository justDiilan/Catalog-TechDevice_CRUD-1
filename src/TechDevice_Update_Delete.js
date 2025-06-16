/****************************
 *  Глобальні константи
 ****************************/
const KEEP_HEADERS = [
  "Валідація",
  "Заголовки",
  "Знак перед"
];

/**
 * Очищає клітинки в рядку, крім тих,
 * що мають заголовки з KEEP_HEADERS
 * (startCol — перша «права» колонка, яку обробляємо)
 */
function safeClearRowContent(sheet, row, startCol, headerRow, keepList) {
  const headers = sheet
    .getRange(headerRow, startCol, 1, sheet.getLastColumn() - startCol + 1)
    .getValues()[0]
    .map(h => h.toString().trim());

  for (let i = 0; i < headers.length; i++) {
    if (!keepList.includes(headers[i])) {
      sheet.getRange(row, startCol + i).clearContent();
    }
  }
}

/**
 * Те саме, але для CRUD-аркуша, де останню колонку не очищаємо
 * (потрібна для формули/примітки)
 */
function safeClearCrudContent(sheet, row, headers, keepList) {
  for (let i = 0; i < headers.length - 1; i++) {      // останню лишаємо
    if (!keepList.includes(headers[i])) {
      sheet.getRange(row, i + 1).clearContent();
    }
  }
}

/******************************************************************
 *  onEdit_UpdateOrKey
 ******************************************************************/
function onEdit_UpdateOrKey(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(0)) return;

  try {
    const sheetName       = "CRUD Д пристроїв";
    const sourceSheetName = "Д пристроїв";
    const targetRows      = [279, 280, 281, 282, 283];
    const targetColumn    = 10;            // колонка J
    const checkBoxCell    = "D279";

    const range = e.range;
    const sheet = range.getSheet();
    if (sheet.getName() !== sheetName) return;

    const editedRow = range.getRow();
    const editedCol = range.getColumn();

    /* --- 1. Клік по чек-боксу → копіювання CRUD → Д пристроїв ----------- */
    if (range.getA1Notation() === checkBoxCell && range.isChecked()) {
      const ui   = SpreadsheetApp.getUi();
      const resp = ui.alert(
        "Редагування пристроїв",
        "Ви хочете перенести зміни до 'Д пристроїв'?",
        ui.ButtonSet.YES_NO
      );
      if (resp === ui.Button.YES) editFromCrudToResult_prist();
      range.uncheck();
      return;
    }

    /* --- 2. Підтягування даних із 'Д пристроїв' у CRUD ------------------ */
    if (!targetRows.includes(editedRow) || editedCol !== targetColumn) return;
    const inputValue = (e.value || "").toString().trim();
    if (!inputValue) return;

    const ss             = SpreadsheetApp.getActiveSpreadsheet();
    const sourceSheet    = ss.getSheetByName(sourceSheetName);
    const sourceHeaders  = sourceSheet.getRange(5, 1, 1, sourceSheet.getLastColumn()).getValues()[0];
    const idColInSource  = sourceHeaders.indexOf("Чернетка назва тех пристрій");
    if (idColInSource === -1) {
      SpreadsheetApp.getUi()
        .alert("Колонку 'Чернетка назва тех пристрій' не знайдено в 'Д пристроїв'.");
      return;
    }

    const sourceData = sourceSheet
      .getRange(1, idColInSource + 1, sourceSheet.getLastRow())
      .getValues();
    let rowNumber = sourceData.findIndex(r => (r[0] || "").toString().trim() === inputValue);
    if (rowNumber === -1) {  // нічого не знайдено — чистимо праву частину CRUD
      safeClearRowContent(sheet, editedRow, 9, 5, KEEP_HEADERS);
      return;
    }
    rowNumber += 1;          // shift до 1-го рядка

    /* --- 3. Підготовка індекс-карт для дублікатів ----------------------- */
    const dupHeaders = [
      "Маска",
      "Заповнити при наслідуванні",
      "Не можна перевизначити при наслідуванні"
    ];
    const collectIdx = (headers, header) =>
      headers.map((h, i) => h === header ? i : -1).filter(i => i !== -1);

    const targetHeaders = sheet
      .getRange(5, 9, 1, sheet.getLastColumn() - 8)
      .getValues()[0];

    const idxMap = {};
    dupHeaders.forEach(h => {
      idxMap[`t_${h}`] = collectIdx(targetHeaders, h);
      idxMap[`s_${h}`] = collectIdx(sourceHeaders, h);
    });

    /* --- 4. Формування масиву updatedValues ---------------------------- */
    const excludeHeaders = [
      "Всі сенсори Тести+валідація",
      "ТЕХ Результат Всі сенсори",
      "Дискретний",
      "Що вимірюємо",
      "Формула речовинин яку вимірюємо",
      "спрощена назва",
      "Міжнаролдне позначення одиниці виміру",
      "Міжнародна назва одиинці виміру українськаою"
    ];

    const matchedRow   = sourceSheet.getRange(rowNumber, 1, 1,
                         sourceSheet.getLastColumn()).getValues()[0];
    const updatedValues = [];

    for (let i = 0; i < targetHeaders.length; i++) {
      const header = targetHeaders[i];

      if (excludeHeaders.includes(header)) {        // 4.1 сенсор-залежні
        updatedValues[i] = "";
        continue;
      }

      /* 4.2 позиційна копія для дублікатів */
      if (dupHeaders.includes(header)) {
        const pos    = idxMap[`t_${header}`].indexOf(i);
        const srcIdx = idxMap[`s_${header}`][pos];
        updatedValues[i] = srcIdx !== undefined ? matchedRow[srcIdx] : "";
        continue;
      }

      /* 4.3 звичайні (унікальні) колонки */
      const srcCol = sourceHeaders.indexOf(header);
      updatedValues[i] = srcCol !== -1 ? matchedRow[srcCol] : "";
    }

    /* --- 5. Запис результатів у CRUD ----------------------------------- */
    sheet.getRange(editedRow, 9, 1, updatedValues.length).setValues([updatedValues]);

  } finally {
    lock.releaseLock();
  }
}

/******************************************************************
 *  editFromCrudToResult_prist
 ******************************************************************/
function editFromCrudToResult_prist() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crudSheet   = ss.getSheetByName("CRUD Д пристроїв");
  const resultSheet = ss.getSheetByName("Д пристроїв");
  const headerRow   = 5;
  const baseRow     = 279;
  const maxRowOffset = 5;

  /* ---------- вибір рядків у CRUD ------------------------------- */
  const resp = ui.prompt("Які пристрої редагувати?", "Введіть номери (наприклад: 1,3:4)", ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const inputRows = edit_parseInputToIndices_prist(resp.getResponseText(), baseRow, maxRowOffset);
  if (!inputRows.length) {
    ui.alert("Невірний вибір або поза межами 1–5."); return;
  }

  /* ---------- швидка валідація ---------------------------------- */
  const validation = crudSheet
    .getRange(`C${baseRow}:C${baseRow + maxRowOffset - 1}`) // ← колонка C
    .getValues()
    .flat();
  const badRows = inputRows.filter(r => validation[r - baseRow] === false);
  if (badRows.length) {
    highlightValidationErrors_prist(crudSheet, badRows);
    badRows.forEach(r => highlightHeaderPairErrors_prist(crudSheet, r));
    ui.alert("❌ Помилка валідації!", "Одна або декілька колонок містять помилки. Виправте та спробуйте ще раз.", ui.ButtonSet.OK);
    return;
  } else clearPreviousFormatting_prist(crudSheet, inputRows);

  /* ---------- підготовка заголовків ----------------------------- */
  const crudHeaders   = crudSheet  .getRange(headerRow, 1, 1, crudSheet  .getLastColumn()).getValues()[0].map(h => h.trim());
  const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0].map(h => h.trim());

  const idCrud    = crudHeaders  .indexOf("Чернетка назва тех пристрій");
  const idResult  = resultHeaders.indexOf("Чернетка назва тех пристрій");
  const autoName  = crudHeaders  .indexOf("Назва автоматична");
  if (idCrud === -1 || idResult === -1 || autoName === -1) {
    ui.alert("Не знайдено необхідні колонки."); return;
  }

  /* ---------- позиційні дублікати ------------------------------- */
  const dupHeaders = ["Маска", "Заповнити при наслідуванні", "Не можна перевизначити при наслідуванні"];
  const idxCrud  = {}, idxRes = {};
  const collect  = (hdrs, h) => hdrs.map((c,i)=>c===h?i:-1).filter(i=>i!==-1);
  dupHeaders.forEach(h => {
    idxCrud[h] = collect(crudHeaders,   h);
    idxRes [h] = collect(resultHeaders, h);
  });

  /* ---------- сенсор-залежні ----------------------------------- */
  const sensorHeaders = [
    "Дискретний","Що вимірюємо","Формула речовинин яку вимірюємо",
    "спрощена назва","Міжнаролдне позначення одиниці виміру",
    "Міжнародна назва одиинці виміру українськаою"
  ];
  const mapIdx = (hdrs, keys) => {
    const m={}; keys.forEach(k=>m[k]=collect(hdrs,k)); return m;
  };
  const crudSensIdx   = mapIdx(crudHeaders,   sensorHeaders);
  const resultSensIdx = mapIdx(resultHeaders, sensorHeaders);

  /* ---------- основний цикл ------------------------------------ */
  let updated = 0;

  inputRows.forEach(row => {
    const crudRow = crudSheet .getRange(row, 1, 1, crudHeaders.length)  .getValues()[0];
    const idVal   = (crudRow[idCrud] || "").toString().trim();
    if (!idVal) return;

    const resData = resultSheet.getRange(headerRow+1, idResult+1, resultSheet.getLastRow()-headerRow).getValues();
    const resIdx  = resData.findIndex(r => (r[0]||"").toString().trim() === idVal);
    if (resIdx === -1) return;

    const resRow = resultSheet.getRange(headerRow+1+resIdx, 1, 1, resultHeaders.length).getValues()[0];

    /* ---- 1. звичайні колонки (без дублік. та сенсор-залежних) ----------- */
    for (let i = 0; i < resultHeaders.length; i++) {
      const h = resultHeaders[i];
      if (sensorHeaders.includes(h) || dupHeaders.includes(h)) continue;
      const src = crudHeaders.indexOf(h);
      if (src !== -1) resRow[i] = crudRow[src];
    }

    /* ---- 2. позиційні дублікати --------------------------------------- */
    dupHeaders.forEach(h => {
      idxRes[h].forEach((ri, pos) => {
        const ci = idxCrud[h][pos];
        resRow[ri] = ci !== undefined ? crudRow[ci] : "";
      });
    });

    /* ---- 3. сенсор-залежні ------------------------------------------- */
    for (let s = 0; s < 6; s++) {
      const sensorCol = `Сенсор (тип) ${s+1}`;
      const sIdx = crudHeaders.indexOf(sensorCol);
      if (sIdx === -1 || !crudRow[sIdx]) continue;

      sensorHeaders.forEach(h => {
        const c = crudSensIdx  [h][s];
        const r = resultSensIdx[h][s];
        if (c !== undefined && r !== undefined) resRow[r] = crudRow[c];
      });
    }

    /* ---- 4. завершення ----------------------------------------------- */
    resRow[idResult] = crudRow[autoName];  // авто-назва
    resultSheet.getRange(headerRow+1+resIdx, 1, 1, resRow.length).setValues([resRow]);
    updated++;

    /* ---- 5. безпечне очищення CRUD-рядка ------------------------------ */
    safeClearCrudContent(crudSheet, row, crudHeaders, KEEP_HEADERS);
  });

  ui.alert(updated ? `✅ Успішно оновлено: ${updated}` : "⚠️ Жодного пристрою не оновлено.");
}

/******************************************************************
 *  Сервісні функції (без змін, окрім безпеч. очищення та парсера)
 ******************************************************************/
function clearPreviousFormatting_prist(sheet, rowIndices) {
  rowIndices.forEach(row => {
    sheet.getRange(row, 9, 1, sheet.getLastColumn() - 8).setBackground(null);
  });
}

function highlightValidationErrors_prist(sheet, invalidIndices) {
  const checkRow = sheet.getRange(6, 9, 1, sheet.getLastColumn() - 8).getValues()[0];
  checkRow.forEach((checked, colIdx) => {
    if (checked === true) {
      invalidIndices.forEach(idx => {
        const cell = sheet.getRange(idx, colIdx + 9);
        if (!cell.getValue()) cell.setBackground('#FFCCCC');
      });
    }
  });
}

function highlightHeaderPairErrors_prist(sheet, row) {
  const headers = sheet.getRange(5, 9, 1, sheet.getLastColumn() - 8).getValues()[0];
  const rowValues = sheet.getRange(row, 9, 1, sheet.getLastColumn() - 8).getValues()[0];
  for (let col = 0; col < headers.length - 1; col++) {
    if (headers[col] === "Заповнити при наслідуванні" && headers[col + 1] === "Не можна перевизначити при наслідуванні") {
      if (rowValues[col] === rowValues[col + 1]) {
        sheet.getRange(row, col + 9).setBackground('#FFCCCC');
        sheet.getRange(row, col + 10).setBackground('#FFCCCC');
      }
    }
  }
}

/**
 * Парсинг введення номерів рядків (дублює логіку з addMultipleRowsByPrompt,
 * але з урахуванням меж 1–5)
 */
function edit_parseInputToIndices_prist(input, baseRow, maxRowOffset) {
  input = input.replace(/і/g, ",").replace(/ /g, "");
  const parts = input.split(",");
  const indices = new Set();
  for (let part of parts) {
    if (/^\d+$/.test(part)) {
      const num = parseInt(part, 10);
      if (num >= 1 && num <= maxRowOffset) indices.add(baseRow + num - 1);
    } else if (/^(\d+)[\:-](\d+)$/.test(part)) {
      const [, start, end] = part.match(/(\d+)[\:-](\d+)/);
      let s = parseInt(start, 10), e = parseInt(end, 10);
      if (s > e) [s, e] = [e, s];
      for (let i = s; i <= e; i++) {
        if (i >= 1 && i <= maxRowOffset) indices.add(baseRow + i - 1);
      }
    }
  }
  return Array.from(indices).sort((a, b) => a - b);
}

/******************************************************************
 *  Видалення
 ******************************************************************/
function onedit_delete_prist(e) {
  const sheet = e.range.getSheet();
  if (sheet.getName() !== "CRUD Д пристроїв") return;

  const checkBoxCellDelete = 'D284';
  if (e.range.getA1Notation() === checkBoxCellDelete && e.range.isChecked()) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      "Видалення пристрою",
      "Ви справді хочете видалити пристрій із 'Д пристроїв'?",
      ui.ButtonSet.YES_NO
    );
    if (response === ui.Button.YES) deleteFromCrud();
    e.range.uncheck();
  }
}

function deleteFromCrud() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crudSheet   = ss.getSheetByName("CRUD Д пристроїв");
  const resultSheet = ss.getSheetByName("Д пристроїв");
  const headerRow   = 5;
  const baseRow     = 279;
  const maxRowOffset = 5;
  const idColName   = "Чернетка назва тех пристрій";

  // Запитуємо номер рядка, який хочемо видалити
  const response = ui.prompt("Видалення пристрою", "Введіть номер рядка для видалення (1–5)", ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;

  const selectedRowNum = parseInt(response.getResponseText().trim());
  if (isNaN(selectedRowNum) || selectedRowNum < 1 || selectedRowNum > maxRowOffset) {
    ui.alert("Введено некоректний номер. Дозволено 1–5.");
    return;
  }

  const crudRow = baseRow + selectedRowNum - 1;

  const crudHeaders   = crudSheet.getRange(headerRow, 1, 1, crudSheet.getLastColumn()).getValues()[0];
  const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0];

  const idColCrud   = crudHeaders.indexOf(idColName);
  const idColResult = resultHeaders.indexOf(idColName);
  if (idColCrud === -1 || idColResult === -1) {
    ui.alert("Колонку 'Чернетка назва тех пристрій' не знайдено.");
    return;
  }

  const idValue = crudSheet.getRange(crudRow, idColCrud + 1).getValue().toString().trim();
  if (!idValue) {
    ui.alert("У вибраному рядку немає назви пристрою.");
    return;
  }

  const resultIds = resultSheet.getRange(headerRow + 1, idColResult + 1, resultSheet.getLastRow() - headerRow).getValues().flat();
  const rowIndexInResult = resultIds.findIndex(v => (v || "").toString().trim() === idValue);
  if (rowIndexInResult === -1) {
    ui.alert(`Пристрій "${idValue}" не знайдено у "Д пристроїв".`);
    return;
  }

  // Видаляємо рядок у результуючому аркуші
  resultSheet.deleteRow(headerRow + 1 + rowIndexInResult);

  // Безпечне очищення CRUD-рядка (залишаємо колонку C та інші KEEP_HEADERS)
  safeClearCrudContent(crudSheet, crudRow, crudHeaders, KEEP_HEADERS);

  ui.alert(`✅ Пристрій "${idValue}" видалено успішно.`);
}