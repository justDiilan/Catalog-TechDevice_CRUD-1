/**
 * Контроллер «Пристроїв» — все действует на основе конфигов из TechDeviceConfig.js
 */

// ===== ADD =====
function onEdit_AddTechDeviceBtn(e) {
    const cfg = getAddTechDeviceConfig();
    const sh = e.range.getSheet();
    const a1 = e.range.getA1Notation();

    if (
        sh.getName() !== cfg.triggerSheetName ||
        a1 !== cfg.triggerCellA1 ||
        !e.range.isChecked()
    ) return;

    const ui = SpreadsheetApp.getUi();
    if (ui.alert(
        'Додавання пристроїв',
        `Додати рядки до '${cfg.resultSheetName}'?`,
        ui.ButtonSet.YES_NO
    ) !== ui.Button.YES) {
        e.range.uncheck();
        return;
    }

    const prompt = ui.prompt(
        'Які рядки додати?',
        `Введіть в діапазон ${cfg.baseRow}:${cfg.baseRow + cfg.maxOffset - 1}`,
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) {
        e.range.uncheck();
        return;
    }

    const rows = InputParser.parseRowRangeInput(prompt.getResponseText(), cfg.baseRow, cfg.maxOffset);
    if (!rows.length) {
        ui.alert('❌ Неправильний вибір рядків.');
        e.range.uncheck();
        return;
    }
    Logger.log(`📥 Обрані рядки для додавання: ${rows.join(", ")}`);

    try {
        const result = AddTechDeviceService.addTechDevices(rows, cfg);
        const added = result.added || [];
        const skipped = result.skipped || [];
        const logs = result.logs || [];

        const summary = `✅ Додано: ${added.length}, Пропущено: ${skipped.length}`;
        const logText = logs.length ? logs.join('\n') : '(без логів)';

        Logger.log("📋 Повний лог:\n" + logText);
        ui.alert(summary, logText.slice(0, 1000), ui.ButtonSet.OK);
    } catch (err) {
        ui.alert(`❌ Помилка: ${err.message}`);
        Logger.log("❌ Помилка в додаванні: " + err.stack);
    } finally {
        e.range.uncheck();
    }
}


// ===== FETCH BY KEY =====
function onEdit_UpdateKeyZoneTechDevice(e) {
    const cfg = getUpdateKeyTechDeviceConfig();
    const sh = e.range.getSheet();
    const r = e.range.getRow();
    const c = e.range.getColumn();

    if (
        sh.getName() !== cfg.triggerSheetName ||
        !cfg.keyRows.includes(r) ||
        c !== cfg.triggerCol
    ) return;

    const val = (e.value || '').toString().trim();
    if (!val) return;

    try {
        UpdateTechDeviceService.fetchTechDeviceDataByKey({
            inputValue: val,
            sheet: sh,
            targetRow: r,
            config: cfg,
            ignoredHeaders: cfg.ignoredHeaders
        });
    } catch (err) {
        Logger.log('Fetch error: ' + err.message);
    }
}

// ===== UPDATE BTN =====
function onEdit_UpdateTechDeviceBtn(e) {
    const cfg = getEditTechDeviceConfig();
    const sh = e.range.getSheet();
    const a1 = e.range.getA1Notation();

    // 1) Лист должен совпасть
    // 2) Ячейка-триггер (A1notation)
    // 3) Чек-бокс
    if (
        sh.getName() !== cfg.triggerSheetName ||
        a1 !== cfg.triggerCellA1 ||
        !e.range.isChecked()
    ) return;

    const ui = SpreadsheetApp.getUi();
    if (ui.alert(
        'Оновлення пристроїв',
        `Перенести зміни до '${cfg.sourceSheetName}'?`,
        ui.ButtonSet.YES_NO
    ) !== ui.Button.YES) {
        e.range.uncheck();
        return;
    }

    // Запрашиваем номера CRUD-строк (1..n или абсолютные, можно доработать)
    const prompt = ui.prompt(
        'Які рядки оновити?',
        `Введіть номери (відносно ${cfg.keyRows.join(', ')})`,
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) {
        e.range.uncheck();
        return;
    }

    // Преобразуем ввод в массив абсолютных rowIndex
    let raw = InputParser.parseRowRangeInput(prompt.getResponseText(), cfg.keyRows[0], cfg.keyRows.length);
    // Если пользователь ввёл абсолютные номера
    let rows = raw.every(r => r >= cfg.keyRows[0] && r <= cfg.keyRows[cfg.keyRows.length - 1])
        ? raw
        : raw.map(r => cfg.keyRows[0] + r - 1);

    if (!rows.length) {
        ui.alert('❌ Неправильний вибір рядків.');
        e.range.uncheck();
        return;
    }

    try {
        UpdateTechDeviceService.updateTechDevices(rows, cfg);
        ui.alert(`✅ Оновлено ${rows.length} рядків.`);
    } catch (err) {
        ui.alert(`❌ Помилка: ${err.message}`);
    } finally {
        e.range.uncheck();
    }
}

// ===== DELETE =====
function onEdit_deleteTechDevice(e) {
    const cfg = getDeleteTechDeviceConfig();
    const sh = e.range.getSheet();
    const a1 = e.range.getA1Notation();
    const ui = SpreadsheetApp.getUi();

    if (
        sh.getName() !== cfg.triggerSheetName ||
        a1 !== cfg.triggerCellA1 ||
        !e.range.isChecked()
    ) return;

    if (ui.alert(
        'Видалити пристрій?',
        `Ви дійсно хочете видалити пристрій з '${cfg.resultSheetName}'?`,
        ui.ButtonSet.YES_NO
    ) !== ui.Button.YES) {
        e.range.uncheck();
        return;
    }

    try {
        DeleteTechDeviceService.deleteDeviceFromResultSheet(cfg);
        ui.alert('✅ Пристрій видалено.');
    } catch (err) {
        ui.alert(`❌ Помилка: ${err.message}`);
    } finally {
        e.range.uncheck();
    }
}