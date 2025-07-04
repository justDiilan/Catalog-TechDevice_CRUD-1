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

    // ✅ Validation on column C
    Logger.log("🔍 Початок валідації на колонці C");
    const validationValues = calcSheet
      .getRange(`C${config.baseRow}:C${config.baseRow + config.maxOffset - 1}`)
      .getValues()
      .flat();

    Logger.log("✅ Отримано значення для валідації: " + JSON.stringify(validationValues));
    Logger.log("🔢 Обрані рядки: " + selectedRows);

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
      // 🔍 Автоматична перевірка ВСІХ чекбоксів у цьому рядку
      if (!ValidationUtil.areCheckboxesValid(calcSheet, row)) {
        ValidationUtil.highlightInvalidCheckboxes(calcSheet, row);
        skipped.push(`(невалідний чекбокс) рядок ${row}`);
        skippedDetails.push(`Row ${row} skipped due to invalid checkboxes`);
        return;
      }

      const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
      const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

      if (existingNames.has(deviceName)) {
        skipped.push(deviceName);
        skippedDetails.push(`Device '${deviceName}' already exists in 'Д пристроїв'`);
        return;
      }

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

      Logger.log(`🏁 Завершено додавання пристроїв: додано ${added.length}, пропущено ${skipped.length}`);
      TechDeviceLog(
        OperationType.ADD,
        StatusType.SUCCESS,
        `Added ${added.length} rows: ${added.join(", ")}`
      );
      if (skipped.length > 0) {
        TechDeviceLog(
          OperationType.ADD,
          StatusType.SKIPPED,
          `Skipped ${skipped.length} devices: ${skipped.join(", ")}`
        );
        Logger.log(`❕ Пропущені пристрої: ${skippedDetails.join(", ")}`);
      }

      return { added, skipped };
    } catch (e) {
      Logger.log(`❌ Помилка при додаванні пристроїв: ${e.message}`);
      TechDeviceLog(
        OperationType.ADD,
        StatusType.ERROR,
        `Error: ${e.message}`
      );
      throw e;
    }
  }
};
