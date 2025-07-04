/**
 * Проверяет, лежит ли e.range в triggerRangeA1,
 * где triggerRangeA1 может быть "D3:H3" или просто "D1000".
 */
function _isInRange1D(range, rangeA1) {
  const sheet = range.getSheet();
  const parts = rangeA1.split(':');
  // если одиночная ячейка — делаем её же и start и end
  const startA1 = parts[0].trim();
  const endA1   = (parts.length === 2 ? parts[1].trim() : startA1);

  const start = sheet.getRange(startA1);
  const end   = sheet.getRange(endA1);
  const r = range.getRow();
  const c = range.getColumn();

  return (
      r === start.getRow() &&
      c >= start.getColumn() &&
      c <= end.getColumn()
  );
}

/**
 * Берёт строку вида "1,3:4" и возвращает массив абсолютных номеров строк:
 *   baseRow=1000, maxOffset=5
 * "1,3:4" → [1000,1002,1003]
 */
function parseRowRangeInput(input, baseRow, maxOffset) {
  const parts = input.split(',').map(s => s.trim());
  const out = [];
  for (let part of parts) {
    if (part.includes(':')) {
      let [a,b] = part.split(':').map(Number);
      for (let i = a; i <= b; i++) {
        if (i >= 1 && i <= maxOffset) out.push(baseRow + i - 1);
      }
    } else {
      const n = Number(part);
      if (n >= 1 && n <= maxOffset) out.push(baseRow + n - 1);
    }
  }
  return Array.from(new Set(out));  // убираем дубли
}

// ===== ADD ROW =====
function onEdit_addRowCatalog(e) {
  const cfg = getAddRowCatalogConfig();
  Logger.log('onEdit_addRowCatalog ▶ cfg=%s', JSON.stringify(cfg));
  const sh  = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();
  const a1  = e.range.getA1Notation();
  Logger.log('onEdit_addRowCatalog ▶ sheet=%s, a1=%s, checked=%s',
      sh.getName(), a1, e.range.isChecked());

  if (sh.getName() !== cfg.triggerSheetName) {
    Logger.log('SKIP add ▶ wrong sheet');
    return;
  }
  if (!_isInRange1D(e.range, cfg.triggerRangeA1)) {
    Logger.log('SKIP add ▶ out of trigger range ↪ a1=%s, range=%s',
        a1, cfg.triggerRangeA1);
    return;
  }
  if (!e.range.isChecked()) {
    Logger.log('SKIP add ▶ not a checked box');
    return;
  }

  Logger.log('PASS add ▶ launching ADD logic');
  const ui = SpreadsheetApp.getUi();
  // правильный вызов alert с ButtonSet
  const resp = ui.alert(
      'Додавання',
      'Додати рядки?',
      ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    Logger.log('CANCEL add ▶ user declined');
    e.range.uncheck();
    return;
  }

  const promptRes = ui.prompt(
      'Які рядки додати?',
      `Введіть номери в діапазон ${cfg.baseRow}:${cfg.baseRow + cfg.maxOffset - 1}`,
      ui.ButtonSet.OK_CANCEL
  );
  if (promptRes.getSelectedButton() !== ui.Button.OK) {
    Logger.log('CANCEL add ▶ user canceled prompt');
    e.range.uncheck();
    return;
  }

  const rows = parseRowRangeInput(promptRes.getResponseText(), cfg.baseRow, cfg.maxOffset);
  if (!rows.length) {
    Logger.log('ERROR add ▶ invalid row selection');
    ui.alert(
        'Помилка',
        'Неправильний вибір рядків.',
        ui.ButtonSet.OK
    );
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
