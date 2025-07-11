/**
 * @param {string} raw "'Sheet'!A1"
 * @returns {{sheetName:string, cellA1:string}}
 */
function _parseTriggerCell(raw) {
    const [s, c] = raw.split('!');
    return {
        sheetName: s.replace(/^['"]+|['"]+$/g, '').trim(),
        cellA1: c.replace(/^['"]+|['"]+$/g, '').trim()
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
    const endA1 = (parts.length === 2 ? parts[1].trim() : startA1);

    const start = sheet.getRange(startA1);
    const end = sheet.getRange(endA1);
    const r = range.getRow();
    const c = range.getColumn();

    return (
        r === start.getRow() &&
        c >= start.getColumn() &&
        c <= end.getColumn()
    );
}

/**
 * Универсальный парсер:
 * - если передан baseRow, -- выдаёт абсолютные строки
 * - если нет, — относительные (1…maxOffset)
 *
 * @param {string}  txt
 * @param {number}  a
 * @param {number?} b
 * @returns {number[]}
 */
function parseRowRangeInput(txt, a, b) {
    const toks = txt.split(/[,;\s]+/).filter(Boolean);
    const maxOffset = (b == null ? a : b);
    const rels = toks.flatMap(tok => {
        if (tok.includes(':')) {
            const [x, y] = tok.split(':').map(Number);
            if (!Number.isInteger(x) || !Number.isInteger(y)) return [];
            return Array.from({length: y - x + 1}, (_, i) => x + i);
        }
        const n = Number(tok);
        return Number.isInteger(n) ? [n] : [];
    }).filter(n => n >= 1 && n <= maxOffset);

    // если есть второй аргумент b — возвращаем абсолютные
    if (b != null) {
        return rels.map(rel => a + rel - 1);
    }
    // иначе — относительные
    return rels;
}

// ===== ADD ROW =====
function onEdit_addRowCatalog(e) {
    const cfg = getAddRowCatalogConfig();
    Logger.log('onEdit_addRowCatalog ▶ cfg=%s', JSON.stringify(cfg));
    const sh = e.range.getSheet();
    const row = e.range.getRow();
    const col = e.range.getColumn();
    const a1 = e.range.getA1Notation();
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
    const ui  = SpreadsheetApp.getUi();
    const cfg = getEditCatalogConfig();
    const sh  = e.range.getSheet();
    const a1  = e.range.getA1Notation();

    if (
        sh.getName() !== cfg.triggerSheetName ||
        a1           !== cfg.triggerCellA1 ||
        !e.range.isChecked()
    ) return;

    // Подтверждение
    if (ui.alert(
        'Редагування каталогу',
        `Перенести зміни до «${cfg.resultSheetName}»?`,
        ui.ButtonSet.YES_NO
    ) !== ui.Button.YES) {
        e.range.uncheck();
        return;
    }

    // Prompt: какие относительные строки (1…maxOffset)
    const prompt = ui.prompt(
        'Які рядки редагувати?',
        `Введіть від 1 до ${cfg.maxOffset}`,
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) {
        e.range.uncheck();
        return;
    }

    // Парсим относительные номера
    const rels = parseRowRangeInput(
        prompt.getResponseText(),
        cfg.maxOffset
    );
    Logger.log('PARSED rels = %s', JSON.stringify(rels));
    if (!rels.length) {
        ui.alert('❌ Неправильний вибір рядків.');
        e.range.uncheck();
        return;
    }

    try {
        UpdateCatalogService.updateRows(rels, cfg);
    } finally {
        e.range.uncheck();
    }
}

// ===== INPUT ID =====
function onEdit_inputIdCatalog(e) {
    const cfg = getInputIdCatalogConfig();
    const sh = e.range.getSheet();
    const r = e.range.getRow();
    const c = e.range.getColumn();
    const ui = SpreadsheetApp.getUi();

    // Проверяем лист, строку, колонку и чек
    const [startRow, endRow] = cfg.targetRowsRange.split(':').map(Number);
    if (
        sh.getName() !== cfg.sourceSheetName ||
        r < startRow || r > endRow ||
        c !== cfg.triggerCol ||
        !e.range.isChecked()
    ) return;

    try {
        // Берём ключ (например, Артикул) из того же ряда, соседняя колонка:
        const key = sh.getRange(r, cfg.triggerCol - 1).getValue().toString().trim();
        if (!key) {
            ui.alert('⚠️ У цій рядку немає ключа для підстановки.');
            return;
        }

        // Ищем этот ключ на листе-результате:
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const destSheet = ss.getSheetByName(cfg.resultSheetName);
        const data = destSheet
            .getRange(cfg.headerRow + 1, cfg.sourceKeyCol, destSheet.getLastRow() - cfg.headerRow)
            .getValues()
            .flat();
        const idx = data.indexOf(key);
        if (idx === -1) {
            ui.alert(`⚠️ Ключ "${key}" не знайдено на аркуші "${cfg.resultSheetName}".`);
            return;
        }

        // Подставляем найденный ID в ячейку, где у вас должна быть формула:
        // допустим, это cfg.outputCellA1, или же фиксированная ячейка H3
        const outputCell = ss.getRange(cfg.outputSheetName + '!' + cfg.outputCellA1);
        outputCell.setValue(key);

        CatalogLog(OperationType.INPUT, StatusType.SUCCESS, `Input ID for key "${key}"`);
    } catch (err) {
        ui.alert(`❌ Помилка підстановки ID: ${err.message}`);
        CatalogLog(OperationType.INPUT, StatusType.ERROR, err.message);
    } finally {
        // Сбросим чек-бокс, чтобы можно было повторить
        e.range.uncheck();
    }
}

// ===== DELETE ROW =====
function onEdit_deleteCatalogRow(e) {
    const cfg = getDeleteCatalogConfig();
    const sh = e.range.getSheet();
    const a1 = e.range.getA1Notation();
    const ui = SpreadsheetApp.getUi();

    if (
        sh.getName() !== cfg.triggerSheetName ||
        a1 !== cfg.triggerCellA1 ||
        !e.range.isChecked()
    ) return;

    if (ui.alert('Видалення', 'Видалити запис з каталогу?', 'YES_NO') !== ui.Button.YES) {
        e.range.uncheck();
        return;
    }

    DeleteCatalogService.deleteRow(cfg);
    e.range.uncheck();
}