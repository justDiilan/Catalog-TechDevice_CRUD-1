const DeleteCatalogService = {
  deleteRow(cfg) {
    const ss     = SpreadsheetApp.getActiveSpreadsheet();
    const ui     = SpreadsheetApp.getUi();
    const crud   = ss.getSheetByName(cfg.triggerSheetName);
    const result = ss.getSheetByName(cfg.resultSheetName);

    if (!crud || !result) {
      const msg = `CRUD="${cfg.triggerSheetName}", RESULT="${cfg.resultSheetName}"`;
      ui.alert(`❌ Один з листів не знайдено: ${msg}`);
      CatalogLog(OperationType.DELETE, StatusType.ERROR, msg);
      if (crud) crud.getRange(cfg.triggerCellA1).uncheck();
      return;
    }

    const row    = crud.getRange(cfg.triggerCellA1).getRow();
    const key    = crud.getRange(row, cfg.keyCol).getValue().toString().trim();

    if (!key) {
      ui.alert('⚠️ Порожній Артикул у CRUD.');
      crud.getRange(cfg.triggerCellA1).uncheck();
      CatalogLog(OperationType.DELETE, StatusType.ERROR, 'Empty key');
      return;
    }

    const data = result.getDataRange().getValues();
    let found  = false;
    for (let i = 0; i < data.length; i++) {
      if (data[i].includes(key)) {
        result.deleteRow(i + 1);
        ui.alert(`✅ Видалено "${key}" з каталогу.`);
        CatalogLog(OperationType.DELETE, StatusType.SUCCESS, `Deleted ${key}`);
        found = true;
        break;
      }
    }
    if (!found) {
      ui.alert(`⚠️ Артикул "${key}" не знайдено в "${cfg.resultSheetName}".`);
      CatalogLog(OperationType.DELETE, StatusType.ERROR, `Not found ${key}`);
    }

    crud.getRange(cfg.triggerCellA1).uncheck();
  }
};