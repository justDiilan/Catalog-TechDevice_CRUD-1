const AddTechDeviceService = {
  /**
   * Adds rows from CRUD into result sheet, skipping duplicates by key.
   * @param {number[]} selectedRows
   * @param {object} config
   * @returns {{added: string[], skipped: string[]}}
   */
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
    const validationValues = calcSheet
      .getRange(`C${config.baseRow}:C${config.baseRow + config.maxOffset - 1}`)
      .getValues()
      .flat();

    const invalidIndices = selectedRows.filter(row => {
      const rel = row - config.baseRow;
      return validationValues[rel] === false;
    });

    // ✅ Додаткова перевірка: всі чекбокси у колонках з "заповнити" мають бути true або false
    const checkboxColIndices = calcHeaders
      .map((h, i) => h.toLowerCase().includes("заповнити") ? i : -1)
      .filter(i => i >= 0);

    const missingCheckboxes = [];

    selectedRows.forEach(row => {
      const values = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
      const invalidCols = checkboxColIndices.filter(i => values[i] !== true && values[i] !== false);
      if (invalidCols.length > 0) {
        invalidCols.forEach(i => {
          calcSheet.getRange(row, i + 1).setBackground("#ffcccc");
        });
        missingCheckboxes.push(row);
      }
    });

    if (invalidIndices.length || missingCheckboxes.length) {
      if (invalidIndices.length) {
        highlightValidationErrors(calcSheet, invalidIndices);
        invalidIndices.forEach(idx => highlightHeaderPairErrors(calcSheet, idx));
      }

      ui.alert(
        "❌ Validation error!",
        "Деякі вибрані рядки містять неактивні або порожні чекбокси. Будь ласка, перевірте заповненість усіх обов’язкових полів.",
        ui.ButtonSet.OK
      );
      return;
    } else {
      const startCol = SpreadsheetUtil.columnLetterToNumber('O');
      ClearUtil.clearPreviousFormatting(calcSheet, selectedRows, startCol);
    }

    // ✅ Adding data
    const rowsToAdd = [];
    const added = [];
    const skipped = [];

    selectedRows.forEach(row => {
      const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
      const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

      if (existingNames.has(deviceName)) {
        skipped.push(deviceName);
        return;
      }

      rowsToAdd.push({ rowData, deviceName, crudRow: row });
    });

    if (!rowsToAdd.length) {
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

        Logger.log(`➕ Adding device '${deviceName}' from CRUD row ${crudRow} → result row ${nextInsertRow}`);
        Logger.log("📄 Key-Value Pairs:\n" + orderedPairs.map(([h, v]) => `  ${h}: ${v}`).join("\n"));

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

      Logger.log(`🏁 Finished addTechDevices: Added ${added.length}, Skipped ${skipped.length}`);
      TechDeviceLog(OperationType.ADD, StatusType.SUCCESS, `Added ${added.length} rows`);
      if (skipped.length > 0) {
        TechDeviceLog(OperationType.ADD, StatusType.SKIPPED, `Skipped ${skipped.length} existing devices`);
      }
      return { added, skipped };
    } catch (e) {
      TechDeviceLog(OperationType.ADD, StatusType.ERROR, `Error: ${e.message}`);
      throw e;
    }
  }
};
