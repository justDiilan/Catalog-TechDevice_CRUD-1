const AddTechDeviceService = {
  /**
   * @param {number[]} selectedRows — абсолютные номера CRUD-строк
   * @param {object} cfg           — из getAddTechDeviceConfig()
   * @returns {{added:string[], skipped:string[], logs:string[]}}
   */
  addTechDevices(selectedRows, cfg) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ui = SpreadsheetApp.getUi();
    const calc   = ss.getSheetByName(cfg.triggerSheetName);
    const result = ss.getSheetByName(cfg.resultSheetName);

    const calcHdrs = calc
        .getRange(cfg.headerRow, 1, 1, calc.getLastColumn())
        .getValues()[0].map(h => (h||"").toString().trim());

    const resultHdrs = result
        .getRange(cfg.headerRow, 1, 1, result.getLastColumn())
        .getValues()[0].map(h => (h||"").toString().trim());

    // существующие по ключу
    const idIdx = resultHdrs.indexOf("Чернетка назва тех пристрій");
    const existing = new Set(
        result
            .getRange(cfg.headerRow+1, idIdx+1, result.getLastRow()-cfg.headerRow)
            .getValues().flat().filter(Boolean)
    );

    // валидация C (пример)
    const vals = calc
        .getRange(`C${cfg.baseRow}:C${cfg.baseRow+cfg.maxOffset-1}`)
        .getValues().flat();

    const invalid = selectedRows.filter(r => !vals[r - cfg.baseRow]);
    if (invalid.length) {
      invalid.forEach(r => highlightHeaderPairErrors(calc, r));
      ui.alert("❌ Validation error!", "Fix and retry.", ui.ButtonSet.OK);
      return { added: [], skipped: [], logs: [] };
    }

    const rowsToAdd = [], added = [], skipped = [], logs = [];
    selectedRows.forEach(row => {
      const rowData = calc.getRange(row, 1, 1, calcHdrs.length).getValues()[0];
      const name    = rowData[calcHdrs.indexOf("Чернетка назва тех пристрій")];
      if (existing.has(name)) {
        skipped.push(name);
        logs.push(`• Skipped existing ${name}`);
      } else {
        rowsToAdd.push({ row, name });
      }
    });

    if (!rowsToAdd.length) {
      ui.alert("Усі рядки були пропущені.", ui.ButtonSet.OK);
      return { added: [], skipped, logs };
    }

    let nextRow = result.getLastRow()+1;
    try {
      rowsToAdd.forEach(({row, name}) => {
        const pairs = DataFetchUtil.getFilteredHeaderValuePairsByRow(
            calc, row, cfg.ignoredHeaders, cfg.headerRow
        );
        DataFetchUtil.updateCrudRowByPairs({
          sheet: result,
          targetRow: nextRow,
          headerRowIndex: cfg.headerRow,
          startCol: cfg.startCol,
          orderedPairs: pairs
        });
        added.push(name);
        logs.push(`+ Added ${name} at row ${nextRow}`);
        nextRow++;
      });
      TechDeviceLog(OperationType.ADD, StatusType.SUCCESS, `Added ${added.length}`);
      if (skipped.length)
        TechDeviceLog(OperationType.ADD, StatusType.SKIPPED, `Skipped ${skipped.length}`);
      return { added, skipped, logs };

    } catch (e) {
      TechDeviceLog(OperationType.ADD, StatusType.ERROR, e.message);
      throw e;
    }
  }
};