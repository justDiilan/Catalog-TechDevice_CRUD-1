function onEdit_addRowCatalog(e) {
  const cfg = getAddRowCatalogConfig();
  const sh  = e.range.getSheet(), a1 = e.range.getA1Notation();
  if (
      !(cfg.triggerRangeA1.includes(':')
          ? sh.getName()+'!'+a1 >= cfg.triggerRangeA1.split(':')[0]
          : sh.getName()+'!'+a1 === cfg.triggerRangeA1) ||
      !e.range.isChecked()
  ) return;
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Додавання','Додати рядки?','YES_NO')!==ui.Button.YES) {
    e.range.uncheck(); return;
  }
  const rows = parseRowRangeInput(ui.prompt('Вкажіть','1,3:4','OK_CANCEL').getResponseText(),
      cfg.baseRow, cfg.maxOffset);
  AddCatalogService.addRows(rows, cfg);
  e.range.uncheck();
}

function onEdit_checkBoxCatalog(e) {
  const cfg = getEditCatalogConfig();
  const sh  = e.range.getSheet(), a1 = e.range.getA1Notation();
  if (sh.getName()!==cfg.triggerSheetName||a1!==cfg.triggerCellA1||!e.range.isChecked())
    return;
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Редагування','Оновити?','YES_NO')!==ui.Button.YES) {
    e.range.uncheck(); return;
  }
  const rows = parseRowRangeInput(ui.prompt('Рядки','1,3:5','OK_CANCEL').getResponseText(),
      Number(cfg.keyRows.split(':')[0]),
      cfg.keyRows.split(':').length);
  UpdateCatalogService.updateRows(rows, cfg);
  e.range.uncheck();
}

function onEdit_inputIdCatalog(e) {
  const cfg = getInputIdCatalogConfig();
  const sh  = e.range.getSheet(), a1 = e.range.getA1Notation();
  if (sh.getName()!==cfg.sourceSheetName||a1!==cfg.targetRowsRange.split(':')[0]||!e.range.isChecked())
    return;
  InputIdCatalogService.handle(e, cfg);
  e.range.uncheck();
}

function onEdit_deleteCatalogRow(e) {
  const cfg = getDeleteCatalogConfig();
  const sh  = e.range.getSheet(), a1 = e.range.getA1Notation();
  if (sh.getName()!==cfg.triggerSheetName||a1!==cfg.triggerCellA1||!e.range.isChecked())
    return;
  DeleteCatalogService.deleteRow(cfg);
  e.range.uncheck();
}
