/**hello ihor */
function onEdit2(e) {
  const sheet = e.source.getActiveSheet();
  const editedCell = e.range;
  const col = editedCell.getColumn();
  const row = editedCell.getRow();

  // Працюємо лише з рядками 2–5 (тип і параметри)
  if (row < 2 || row > 5) return;

  const type = sheet
    .getRange(2, col)
    .getValue()
    .toString()
    .trim()
    .toLowerCase();

  // Очистити всі дані нижче (рядки 6+)
  sheet
    .getRange(6, col, sheet.getMaxRows() - 5)
    .clearContent()
    .clearFormat();

  // Очистити всі параметри, крім поточного
  for (let r = row + 1; r <= 5; r++) {
    const cell = sheet.getRange(r, col);
    cell.clearContent();
    cell.clearDataValidations();
    cell.setBackground("white");
    cell.setNote("");
  }

  // === Тип: Маска ===
  if (type === "маска") {
    const paramCell = sheet.getRange(3, col);

    if (row === 2) {
      // Дропдаун: Загальна / Сенсорна
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(["Загальна", "Сенсорна"], true)
        .build();
      paramCell.setDataValidation(rule);
    }

    if (row === 3) {
      const value = editedCell.getValue().toString().trim().toLowerCase();
      const leftType = sheet
        .getRange(2, col - 1)
        .getValue()
        .toString()
        .trim()
        .toLowerCase(); // Перевірка зліва
      const outputCell = sheet.getRange(6, col);

      if (leftType === "маска") {
        outputCell.setValue("Дві маски підряд").setFontColor("red");
      } else {
        const label =
          value === "загальна" ? "Загальна маска" : "Сенсорна маска";
        outputCell.setValue(label).setFontColor("black");
      }
    }
  }

  // === Тип: Список ===
  if (type === "список") {
    const param1Cell = sheet.getRange(3, col); // Лист
    const param2Cell = sheet.getRange(4, col); // Колонка
    const param3Cell = sheet.getRange(5, col); // Діапазон

    if (row === 2) {
      const sheetNames = e.source
        .getSheets()
        .map((s) => s.getName())
        .filter((name) => name !== sheet.getName());
      const rule1 = SpreadsheetApp.newDataValidation()
        .requireValueInList(sheetNames, true)
        .build();
      param1Cell.setDataValidation(rule1);
    }

    if (row === 3) {
      const targetSheet = e.source.getSheetByName(
        editedCell.getValue().toString().trim()
      );
      if (!targetSheet) return;

      const headers = targetSheet
        .getRange(1, 1, 1, targetSheet.getLastColumn())
        .getValues()[0];
      const columnLabels = headers.map((name, i) => {
        const letter = String.fromCharCode(65 + i);
        return `${letter} — ${name || "Колонка " + letter}`;
      });

      const rule2 = SpreadsheetApp.newDataValidation()
        .requireValueInList(columnLabels, true)
        .build();
      param2Cell.setDataValidation(rule2);
    }

    if (row === 4) {
      // Очистити і підсвітити діапазон
      param3Cell.clearContent();
      param3Cell.clearDataValidations();
      param3Cell.setBackground("#d9ead3");
    }

    if (row === 5) {
      const targetSheetName = sheet
        .getRange(3, col)
        .getValue()
        .toString()
        .trim();
      const columnLabel = sheet.getRange(4, col).getValue().toString().trim();
      const rangeInput = editedCell.getValue().toString().trim();

      if (!targetSheetName || !columnLabel || !rangeInput) return;

      const targetSheet = e.source.getSheetByName(targetSheetName);
      if (!targetSheet) return;

      const columnLetter = columnLabel.split(" — ")[0].trim();
      const columnIndex = columnLetter.charCodeAt(0) - 65 + 1;

      let startRow = 1;
      let endRow = targetSheet.getLastRow();

      if (rangeInput.includes(":")) {
        const parts = rangeInput.split(":").map((p) => parseInt(p));
        if (parts.length === 2 && !isNaN(parts[0]) && !isNaN(parts[1])) {
          startRow = parts[0];
          endRow = parts[1];
        }
      } else {
        const val = parseInt(rangeInput);
        if (!isNaN(val)) startRow = val;
      }

      const numRows = endRow - startRow + 1;
      if (numRows < 1) return;

      const values = targetSheet
        .getRange(startRow, columnIndex, numRows)
        .getValues();
      sheet.getRange(6, col, values.length).setValues(values);
    }
  }

  // === Тип: Склейка ===
  if (type === "склейка") {
    const param1Cell = sheet.getRange(3, col); // Розділювач
    const param2Cell = sheet.getRange(4, col); // Колонки для склеювання

    if (row === 2) {
      const outputCell = sheet.getRange(6, col);
      outputCell.setValue(""); // Очищуємо попереднє значення

      // Підсвітити параметр 1 (Розділювач)
      param1Cell.setBackground("#d9ead3");
      param1Cell.setNote("Розділювачі");
    }

    if (row === 3) {
      // Підсвітити параметр 2 (Колонки)
      const outputCell = sheet.getRange(6, col);
      outputCell.setValue(""); // Очищуємо попереднє значення

      param2Cell.setBackground("#d9ead3");
      param2Cell.setNote("Список колонок");
    }

    if (row === 4) {
      // Склеювання колонок
      const delimiter = sheet.getRange(3, col).getValue().toString().trim();
      const columnsInput = editedCell.getValue().toString().trim();
      const columns = columnsInput
        .split(",")
        .map((c) => c.trim())
        .filter((c) => c);

      if (delimiter && columns.length > 0) {
        const numRows = sheet.getMaxRows() - 5;
        const values = [];

        for (let i = 6; i <= 5 + numRows; i++) {
          let concatenatedValue = columns
            .map((c) => {
              const columnIndex = c.charCodeAt(0) - 65 + 1;
              return sheet.getRange(i, columnIndex).getValue();
            })
            .join(delimiter);

          values.push([concatenatedValue]);
        }

        sheet.getRange(6, col, values.length, 1).setValues(values);
      }
    }
  }
}
