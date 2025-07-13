const DeleteCatalogService = {
  /**
   * @param {{triggerSheetName:string, triggerCellA1:string}} cfg
   */
  deleteRow(cfg) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ui = SpreadsheetApp.getUi();
    const crud   = ss.getSheetByName(cfg.triggerSheetName);
    const result = ss.getSheetByName(cfg.resultSheetName);

    const msgMissing = `CRUD="${cfg.triggerSheetName}", RESULT="${cfg.resultSheetName}"`;
    if (!crud || !result) {
      ui.alert(`❌ Один з листів не знайдено: ${msgMissing}`);
      Logger.log(`❌ Один з листів не знайдено: ${msgMissing}`);
      CatalogLog(OperationType.DELETE, StatusType.ERROR, msgMissing);
      if (crud) crud.getRange(cfg.triggerCellA1).uncheck();
      return;
    }

    const row = crud.getRange(cfg.triggerCellA1).getRow();
    const key = crud.getRange(row, crud.getRange(cfg.triggerCellA1).getColumn()-1).getValue().toString().trim();
    if (!key) {
      ui.alert('⚠️ Порожній ключ.');
      crud.getRange(cfg.triggerCellA1).uncheck();
      Logger.log('⚠️ Порожній ключ.');
      CatalogLog(OperationType.DELETE, StatusType.ERROR, 'Empty key');
      return;
    }

    // поиск
    const data = result.getDataRange().getValues();
    let found = false;
    for (let i=0; i<data.length; i++) {
      if (data[i].includes(key)) {
        result.deleteRow(i+1);
        ui.alert(`✅ Видалено "${key}".`);
        Logger.log(`✅ Видалено "${key}".`);
        CatalogLog(OperationType.DELETE, StatusType.SUCCESS, `Deleted ${key}`);
        found = true;
        break;
      }
    }
    if (!found) {
      const msg = `Не знайдено "${key}"`;
      ui.alert(`⚠️ ${msg}`);
      Logger.log(`⚠️ ${msg}`);
      CatalogLog(OperationType.DELETE, StatusType.ERROR, msg);
    }

    crud.getRange(cfg.triggerCellA1).uncheck();
  }
};
