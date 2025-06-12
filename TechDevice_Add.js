/** Додає рядки з "CRUD Д пристроїв" до "Д пристроїв"
 *  – перевіряє валідацію у колонці C (TRUE/FALSE)
 *  – очищує старе форматування та підсвічує помилки в O:IM
 */
function addMultipleRowsByPrompt() {
  const ui         = SpreadsheetApp.getUi();
  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const calcSheet  = ss.getSheetByName("CRUD Д пристроїв");
  const resultSheet= ss.getSheetByName("Д пристроїв");

  const headerRow  = 5;     // рядок із заголовками
  const baseRow    = 274;   // перший «користувацький» рядок
  const maxInputRow= 5;     // дозволяємо вводити 1…5

  // --- Запит користувача, які рядки копіювати
  const response = ui.prompt(
    "Які рядки додати?",
    "Введіть номери рядків (наприклад: 1, 3:4 і 5)",
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;

  // --- Обробка введення
  const input            = response.getResponseText();
  const rawIndices       = parseInputToIndices_prist(input, baseRow);
  const filteredIndices  = rawIndices.filter(idx => {
    const relative = idx - baseRow + 1;
    return relative >= 1 && relative <= maxInputRow;
  });

  if (!filteredIndices.length) {
    ui.alert("Усі введені номери поза дозволеним діапазоном (1–5).");
    return;
  }

  // --- НОВЕ: читаємо валідацію з колонки C
  const validationValues = calcSheet
    .getRange(`C${baseRow}:C${baseRow + maxInputRow - 1}`)
    .getValues()
    .flat();
  const invalidIndices = filteredIndices.filter(
    idx => validationValues[idx - baseRow] === false
  );

  if (invalidIndices.length) {
    highlightValidationErrors(calcSheet, invalidIndices);   // підсвічує O:IM
    invalidIndices.forEach(idx => highlightHeaderPairErrors(calcSheet, idx));
    ui.alert(
      "❌ Помилка валідації!",
      "Одна або декілька колонок у вибраних рядках містять помилки. Перевірте значення та повторіть спробу.",
      ui.ButtonSet.OK
    );
    return;
  } else {
    clearPreviousFormatting(calcSheet, filteredIndices);     // очищує O:IM
  }

  // --- Копіюємо дані (без змін)
  const calcHeaders   = calcSheet.getRange(headerRow, 1, 1, calcSheet.getLastColumn())
                                 .getValues()[0].map(h => h.trim());
  const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn())
                                   .getValues()[0].map(h => h.trim());

  const existingNames = new Set(
    resultSheet
      .getRange(
        headerRow + 1,
        resultHeaders.indexOf("Чернетка назва тех пристрій") + 1,
        resultSheet.getLastRow()
      )
      .getValues()
      .flat()
      .filter(Boolean)
  );

  const rowsToAdd   = [];
  let   skippedCount= 0;

  for (let row of filteredIndices) {
    const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
    const newRow  = new Array(resultHeaders.length).fill("");

    const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];
    if (existingNames.has(deviceName)) {
      skippedCount++;
      continue;
    }

    resultHeaders.forEach((header, i) => {
      const sourceIndexes  = calcHeaders.reduce(
        (arr, h, idx) => (h === header ? arr.concat(idx) : arr), []);
      const targetIndexes  = resultHeaders.reduce(
        (arr, h, idx) => (h === header ? arr.concat(idx) : arr), []);
      const currentOccur   = targetIndexes.indexOf(i);

      if (sourceIndexes[currentOccur] !== undefined) {
        newRow[i] = rowData[sourceIndexes[currentOccur]];
      }
    });

    rowsToAdd.push(newRow);
  }

  if (!rowsToAdd.length) {
    ui.alert("Усі рядки були пропущені: або поза діапазоном, або вже існують у 'Д пристроїв'.");
    return;
  }

  const insertStartRow = resultSheet.getLastRow() + 1;
  resultSheet.getRange(insertStartRow, 1, rowsToAdd.length, resultHeaders.length)
             .setValues(rowsToAdd);

  ui.alert(`Додано ${rowsToAdd.length} рядків до 'Д пристроїв'. Пропущено ${skippedCount}.`);
}


/** Очищення попереднього форматування тільки у вибраних рядках (O:IM) */
function clearPreviousFormatting(sheet, rowIndices) {
  const startCol = 15;                                      // O
  rowIndices.forEach(row => {
    sheet
      .getRange(row, startCol, 1, sheet.getLastColumn() - startCol + 1)
      .setBackground(null);
  });
}


/** Підсвічування порожніх клітинок (якщо галочка TRUE у рядку 6) у діапазоні O:IM */
function highlightValidationErrors(sheet, invalidIndices) {
  const startCol = 15;                                      // O
  const checkRow = sheet
    .getRange(6, startCol, 1, sheet.getLastColumn() - startCol + 1)
    .getValues()[0];

  checkRow.forEach((checked, colIdx) => {
    if (checked === true) {
      invalidIndices.forEach(idx => {
        const cell = sheet.getRange(idx, colIdx + startCol);
        if (cell.getValue() === "") cell.setBackground('#FFCCCC');
      });
    }
  });
}


/** Підсвічує однакові значення у парі заголовків ("Заповнити …", "Не можна перевизначити …") */
function highlightHeaderPairErrors(sheet, row) {
  const headerRow = 5;
  const startCol  = 15;                                     // O
  const endCol    = sheet.getLastColumn();

  const headers   = sheet
    .getRange(headerRow, startCol, 1, endCol - startCol + 1)
    .getValues()[0];
  const rowValues = sheet
    .getRange(row,       startCol, 1, endCol - startCol + 1)
    .getValues()[0];

  for (let col = 0; col < headers.length - 1; col++) {
    if (headers[col]     === "Заповнити при наслідуванні" &&
        headers[col + 1] === "Не можна перевизначити при наслідуванні" &&
        rowValues[col]   === rowValues[col + 1]) {
      sheet.getRange(row, col + startCol).setBackground('#FFCCCC');
      sheet.getRange(row, col + startCol + 1).setBackground('#FFCCCC');
    }
  }
}


// Парсинг введення номерів рядків
function parseInputToIndices_prist(input, baseRow) {
  input = input.replace(/і/g, ",").replace(/ /g, "");
  const parts = input.split(",");
  const indices = new Set();

  parts.forEach(part => {
    if (/^\d+$/.test(part)) indices.add(baseRow + parseInt(part) - 1);
    else if (/^(\d+):(\d+)$/.test(part)) {
      const [, start, end] = part.match(/(\d+):(\d+)/);
      for (let i = parseInt(start); i <= parseInt(end); i++) indices.add(baseRow + i - 1);
    }
  });

  return Array.from(indices).sort((a, b) => a - b);
}

function onedit_addrow_prist(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const cell = 'D274';

  if (sheet.getName() === "CRUD Д пристроїв" && range.getA1Notation() === cell && range.isChecked()) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      "Додавання рядків",
      "Ви хочете додати рядки до 'Д пристроїв'?",
      ui.ButtonSet.YES_NO
    );

    if (response === ui.Button.YES) {
      addMultipleRowsByPrompt(); // існуюча функція
    }

    // Повертаємо чекбокс у початковий стан (пустий)
    range.uncheck();
  }
}