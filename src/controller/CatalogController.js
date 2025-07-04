// Утилита: проверяет, что e.range лежит в одномерном A1-диапазоне типа "D3:H3"
function _isInRange1D(range, rangeA1) {
  const [startA1, endA1] = rangeA1.split(':');
  const sheet = range.getSheet();
  const start = sheet.getRange(startA1);
  const end   = sheet.getRange(endA1);
  const r = range.getRow(), c = range.getColumn();
  return (
      r === start.getRow() &&
      c >= start.getColumn() &&
      c <= end.getColumn()
  );
}

// ===== ADD ROW =====
function onEdit_addRowCatalog(e) {
  const cfg = getAddRowCatalogConfig();
  const sh  = e.range.getSheet();

  if (
      sh.getName() !== cfg.triggerSheetName ||
      !_isInRange1D(e.range, cfg.triggerRangeA1) ||
      !e.range.isChecked()
  ) return;

  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Додавання','Додати рядки?','YES_NO') !== ui.Button.YES) {
    e.range.uncheck();
    return;
  }

  const input = ui.prompt(
      'Які рядки додати?',
      `Введіть номери в діапазон ${cfg.baseRow}:${cfg.baseRow + cfg.maxOffset - 1}`,
      ui.ButtonSet.OK_CANCEL
  );
  if (input.getSelectedButton() !== ui.Button.OK) {
    e.range.uncheck();
    return;
  }

  const rows = parseRowRangeInput(input.getResponseText(), cfg.baseRow, cfg.maxOffset);
  if (!rows.length) {
    ui.alert('❌ Неправильний вибір рядків.');
    e.range.uncheck();
    return;
  }

  try {
    AddCatalogService.addRows(rows, cfg);
  } finally {
    e.range.uncheck();
  }
}

// ===== EDIT ROWS =====
function onEdit_checkBoxCatalog(e) {
  const cfg = getEditCatalogConfig();
  const sh  = e.range.getSheet();

  if (
      sh.getName() !== cfg.triggerSheetName ||
      e.range.getA1Notation() !== cfg.triggerCellA1 ||
      !e.range.isChecked()
  ) return;

  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Редагування','Перенести зміни?','YES_NO') !== ui.Button.YES) {
    e.range.uncheck();
    return;
  }

  const prompt = ui.prompt(
      'Які рядки редагувати?',
      `Введіть номери в діапазон ${cfg.keyRows}`,
      ui.ButtonSet.OK_CANCEL
  );
  if (prompt.getSelectedButton() !== ui.Button.OK) {
    e.range.uncheck();
    return;
  }

  // cfg.keyRows — строка "1005:1009"
  const [start, end] = cfg.keyRows.split(':').map(Number);
  const rows = parseRowRangeInput(prompt.getResponseText(), start, end - start + 1);
  if (!rows.length) {
    ui.alert('❌ Неправильний вибір рядків.');
    e.range.uncheck();
    return;
  }

  try {
    UpdateCatalogService.updateRows(rows, cfg);
  } finally {
    e.range.uncheck();
  }
}

// ===== INPUT ID =====
function onEdit_inputIdCatalog(e) {
  const cfg = getInputIdCatalogConfig();
  const sh  = e.range.getSheet();
  const r   = e.range.getRow();
  const c   = e.range.getColumn();

  // cfg.sourceSheetName, cfg.targetRowsRange = "1005:1009", cfg.triggerCol
  const validRows = cfg.targetRowsRange.split(':').map(Number);
  if (
      sh.getName() !== cfg.sourceSheetName ||
      !validRows.includes(r) ||
      c !== cfg.triggerCol ||
      !e.range.isChecked()
  ) return;

  try {
    InputIdCatalogService.handle(e, cfg);
  } finally {
    e.range.uncheck();
  }
}

// ===== DELETE ROW =====
function onEdit_deleteCatalogRow(e) {
  const cfg = getDeleteCatalogConfig();
  const sh  = e.range.getSheet();

  if (
      sh.getName() !== cfg.triggerSheetName ||
      e.range.getA1Notation() !== cfg.triggerCellA1 ||
      !e.range.isChecked()
  ) return;

  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Видалити рядок?','Ви впевнені?','YES_NO') !== ui.Button.YES) {
    e.range.uncheck();
    return;
  }

  try {
    DeleteCatalogService.deleteRow(cfg);
  } finally {
    // сбрасываем чек-бокс внутри сервиса, но на всякий случай:
    e.range.uncheck();
  }
}
