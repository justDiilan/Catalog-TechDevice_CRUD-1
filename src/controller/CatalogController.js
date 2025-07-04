/**
 * @param {string} raw "'Sheet'!A1"
 * @returns {{sheetName:string, cellA1:string}}
 */
function _parseTriggerCell(raw) {
  const [s, c] = raw.split('!');
  return {
    sheetName: s.replace(/^['"]+|['"]+$/g,'').trim(),
    cellA1:    c.replace(/^['"]+|['"]+$/g,'').trim()
  };
}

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
  Logger.log('onEdit_checkBoxCatalog ▶ cfg=%s', JSON.stringify(cfg));

  const sh   = e.range.getSheet();
  const a1   = e.range.getA1Notation();
  const ok   = e.range.isChecked();
  Logger.log('onEdit_checkBoxCatalog ▶ sheet=%s, a1=%s, checked=%s',
      sh.getName(), a1, ok);

  // 1) Лист
  if (sh.getName() !== cfg.triggerSheetName) {
    Logger.log('SKIP edit ▶ wrong sheet ↪ got="%s", need="%s"',
        sh.getName(), cfg.triggerSheetName);
    return;
  }
  // 2) Ячейка-триггер
  if (a1 !== cfg.triggerCellA1) {
    Logger.log('SKIP edit ▶ wrong cell ↪ got="%s", need="%s"',
        a1, cfg.triggerCellA1);
    return;
  }
  // 3) Галочка
  if (!ok) {
    Logger.log('SKIP edit ▶ not a checked box');
    return;
  }

  Logger.log('PASS edit ▶ launching EDIT logic');
  const ui = SpreadsheetApp.getUi();

  const resp = ui.alert(
      'Редагування',
      `Перенести зміни до '${cfg.resultSheetName}'?`,
      ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    Logger.log('CANCEL edit ▶ user declined');
    e.range.uncheck();
    return;
  }

  const promptRes = ui.prompt(
      'Які рядки редагувати?',
      `Введіть номери в діапазон ${cfg.keyRows}`,
      ui.ButtonSet.OK_CANCEL
  );
  if (promptRes.getSelectedButton() !== ui.Button.OK) {
    Logger.log('CANCEL edit ▶ user canceled prompt');
    e.range.uncheck();
    return;
  }

  // Преобразуем ввод в массив строк
  const [start, end] = cfg.keyRows.split(':').map(Number);
  const rows = parseRowRangeInput(promptRes.getResponseText(), start, end - start + 1);
  Logger.log('onEdit_checkBoxCatalog ▶ parsed rows=%s', rows);

  if (!rows.length) {
    Logger.log('ERROR edit ▶ invalid row selection');
    ui.alert('Помилка', 'Неправильний вибір рядків.', ui.ButtonSet.OK);
    e.range.uncheck();
    return;
  }

  try {
    UpdateCatalogService.updateRows(rows, cfg);
    Logger.log('SUCCESS edit ▶ updateRows completed');
  } catch (err) {
    Logger.log('ERROR edit ▶ %s', err.message);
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
  Logger.log('onEdit_deleteCatalogRow ▶ cfg=%s', JSON.stringify(cfg));

  const sh   = e.range.getSheet();
  const a1   = e.range.getA1Notation();
  const ok   = e.range.isChecked();
  Logger.log('onEdit_deleteCatalogRow ▶ sheet=%s, a1=%s, checked=%s',
      sh.getName(), a1, ok);

  // 1) Лист
  if (sh.getName() !== cfg.triggerSheetName) {
    Logger.log('SKIP delete ▶ wrong sheet ↪ got="%s", need="%s"',
        sh.getName(), cfg.triggerSheetName);
    return;
  }
  // 2) Ячейка-триггер
  if (a1 !== cfg.triggerCellA1) {
    Logger.log('SKIP delete ▶ wrong cell ↪ got="%s", need="%s"',
        a1, cfg.triggerCellA1);
    return;
  }
  // 3) Галочка
  if (!ok) {
    Logger.log('SKIP delete ▶ not a checked box');
    return;
  }

  Logger.log('PASS delete ▶ launching DELETE logic');
  const ui = SpreadsheetApp.getUi();

  const resp = ui.alert(
      'Видалити рядок?',
      `Пристрій буде видалено з '${cfg.resultSheetName}'. Продовжити?`,
      ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    Logger.log('CANCEL delete ▶ user declined');
    e.range.uncheck();
    return;
  }

  try {
    DeleteCatalogService.deleteRow(cfg);
    Logger.log('SUCCESS delete ▶ deleteRow completed');
  } catch (err) {
    Logger.log('ERROR delete ▶ %s', err.message);
  } finally {
    e.range.uncheck();
  }
}