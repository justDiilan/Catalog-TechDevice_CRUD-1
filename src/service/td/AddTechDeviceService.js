const AddTechDeviceService = {
  addTechDevices(selectedRows, config) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ui = SpreadsheetApp.getUi();

    const calcSheet = ss.getSheetByName(config.calcSheetName);
    const resultSheet = ss.getSheetByName(config.resultSheetName);

    const calcHeaders = calcSheet
      .getRange(config.headerRow, 1, 1, calcSheet.getLastColumn())
      .getValues()[0]
      .map(h => h.trim());

    const resultHeaders = resultSheet
      .getRange(config.headerRow, 1, 1, resultSheet.getLastColumn())
      .getValues()[0]
      .map(h => h.trim());

    const idColResult = resultHeaders.indexOf("Пристрій технічний");
    const existingNames = new Set(
      resultSheet
        .getRange(config.headerRow + 1, idColResult + 1, resultSheet.getLastRow() - config.headerRow)
        .getValues()
        .flat()
        .filter(Boolean)
    );

    Logger.log("📥 Обрані рядки для додавання: " + selectedRows);
    Logger.log("📑 Колонки заголовків (Calc): " + calcHeaders.join(", "));
    Logger.log("📑 Колонки заголовків (Result): " + resultHeaders.join(", "));
    Logger.log("📋 Вже існуючі назви пристроїв (result sheet): " + JSON.stringify([...existingNames]));

    // ✅ Validation on column C
    Logger.log("🔍 Початок валідації на колонці C");
    const validationValues = calcSheet
      .getRange(`C${config.baseRow}:C${config.baseRow + config.maxOffset - 1}`)
      .getValues()
      .flat();
    Logger.log("✅ Отримано значення для валідації: " + JSON.stringify(validationValues));

    const invalidIndices = selectedRows.filter(row => {
      const rel = row - config.baseRow;
      return validationValues[rel] === false;
    });

    Logger.log("❗️ Невалідні індекси: " + invalidIndices);

    if (invalidIndices.length) {
      Logger.log("⛔️ Валідація не пройдена. Підсвічуємо помилки.");
      highlightValidationErrors(calcSheet, invalidIndices);
      invalidIndices.forEach(idx => highlightHeaderPairErrors(calcSheet, idx));
      ui.alert(
        "❌ Validation error!",
        "Some of the selected rows contain invalid data. Please fix and retry.",
        ui.ButtonSet.OK
      );
      return;
    } else {
      Logger.log("✅ Усі рядки пройшли валідацію. Очищуємо попереднє форматування.");
      const startCol = SpreadsheetUtil.columnLetterToNumber('O');
      Logger.log(`📌 Колонка 'O' має індекс: ${startCol}`);
      ClearUtil.clearPreviousFormatting(calcSheet, selectedRows, startCol);
    }

    // ✅ Adding data
    const rowsToAdd = [];
    const added = [];
    const skipped = [];
    const skippedDetails = [];

    selectedRows.forEach(row => {
      Logger.log(`🔽 Перевірка CRUD рядка: ${row}`);
      const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
      const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

      Logger.log(`📛 Назва пристрою: "${deviceName}"`);

      if (!ValidationUtil.areCheckboxesValid(calcSheet, row)) {
        Logger.log(`⚠️ Невалідні чекбокси у рядку ${row}`);
        ValidationUtil.highlightInvalidCheckboxes(calcSheet, row);
        skipped.push(`(невалідний чекбокс) рядок ${row}`);
        skippedDetails.push(`❌ Row ${row}: invalid checkboxes`);
        return;
      }

      if (!deviceName || typeof deviceName !== 'string') {
        Logger.log(`⚠️ Відсутня або некоректна назва пристрою в рядку ${row}`);
        skipped.push(`(немає назви) рядок ${row}`);
        skippedDetails.push(`❌ Row ${row}: missing or invalid device name`);
        return;
      }

      if (existingNames.has(deviceName)) {
        Logger.log(`🔁 Назва '${deviceName}' вже існує. Пропуск.`);
        skipped.push(deviceName);
        skippedDetails.push(`⚠️ '${deviceName}' вже є у 'Д пристроїв'`);
        return;
      }

      Logger.log(`✅ Додаємо до черги: '${deviceName}'`);
      rowsToAdd.push({ rowData, deviceName, crudRow: row });
    });

    if (!rowsToAdd.length) {
      Logger.log("⚠️ Усі рядки були пропущені (дублі або невалідні).");
      ui.alert("Усі рядки були пропущені: або поза діапазоном, або вже існують у 'Д пристроїв'.");
      return;
    }

    let nextInsertRow = resultSheet.getLastRow() + 1;

    try {
      rowsToAdd.forEach(({ rowData, deviceName, crudRow }) => {
        const orderedPairs = DataFetchUtil.getFilteredHeaderValuePairsByRow(
          calcSheet,
          crudRow,
          config.ignoredHeaders,
          config.headerRow
        );

        Logger.log(`➕ Додаємо пристрій '${deviceName}' з CRUD рядка ${crudRow} → результатний рядок ${nextInsertRow}`);
        Logger.log("📄 Пара ключ-значення:\n" + orderedPairs.map(([h, v]) => `  ${h}: ${v}`).join("\n"));

        DataFetchUtil.updateCrudRowByPairs({
          sheet: resultSheet,
          targetRow: nextInsertRow,
          headerRowIndex: config.headerRow,
          startCol: config.startCol,
          orderedPairs
        });

        added.push(deviceName);
        nextInsertRow++;
      });

      Logger.log(`🏁 Завершено додавання: додано ${added.length}, пропущено ${skipped.length}`);
      Logger.log(`📦 Додано: ${added.join(", ")}`);
      Logger.log(`🚫 Пропущено: ${skippedDetails.join(", ")}`);

      TechDeviceLog(OperationType.ADD, StatusType.SUCCESS, `Added ${added.length} rows: ${added.join(", ")}`);
      if (skipped.length > 0) {
        TechDeviceLog(OperationType.ADD, StatusType.SKIPPED, `Skipped ${skipped.length} devices: ${skipped.join(", ")}`);
      }

      return { added, skipped };
    } catch (e) {
      Logger.log(`❌ Помилка при додаванні пристроїв: ${e.message}`);
      TechDeviceLog(OperationType.ADD, StatusType.ERROR, `Error: ${e.message}`);
      throw e;
    }
  }
};
