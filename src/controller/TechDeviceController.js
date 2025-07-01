/**
 * Контроллер «Пристроїв» — все действует на основе конфигов из TechDeviceConfig.js
 */

// ===== ADD =====
function onEdit_AddTechDeviceBtn(e) {
    const cfg = getAddTechDeviceConfig();
    const sh  = e.range.getSheet();

    // Проверка: правильный лист + ячейка + чек-бокс
    if (
        sh.getName() + '!' + e.range.getA1Notation() !== cfg.triggerCellA1 ||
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

    const input = ui.prompt(
        'Які рядки додати?',
        `Введіть в діапазон ${cfg.baseRow}:${cfg.baseRow + cfg.maxOffset - 1}`,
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
        const { added, skipped } = AddTechDeviceService.addTechDevices(rows, cfg);
        ui.alert(`✅ Додано ${added.length}, пропущено ${skipped.length}.`);
    } catch (err) {
        ui.alert(`❌ Помилка: ${err.message}`);
    } finally {
        e.range.uncheck();
    }
}

// ===== UPDATE KEY (fetch by key) =====
function onEdit_UpdateKeyZoneTechDevice(e) {
    const cfg = getUpdateKeyTechDeviceConfig();
    const sh  = e.range.getSheet();
    const r   = e.range.getRow();
    const c   = e.range.getColumn();

    // Проверка листа, row ∈ keyRows, column
    if (
        sh.getName()          !== cfg.keyRangeA1.split('!')[0] ||
        !cfg.keyRows.includes(r) ||
        c !== cfg.triggerCol
    ) return;

    const val = (e.value || '').toString().trim();
    if (!val) return;

    try {
        UpdateTechDeviceService.fetchTechDeviceDataByKey({
            inputValue:    val,
            sheet:         sh,
            targetRow:     r,
            config:        cfg,
            ignoredHeaders: cfg.ignoredHeaders
        });
    } catch (err) {
        Logger.log('Fetch error: ' + err.message);
    }
}

// ===== UPDATE BTN (apply edits) =====
function onEdit_UpdateTechDeviceBtn(e) {
    const cfg = getEditTechDeviceConfig();
    const sh  = e.range.getSheet();

    // Проверка: правильная ячейка-триггер, и чек
    if (
        sh.getName() + '!' + e.range.getA1Notation() !== cfg.triggerCellA1 ||
        !e.range.isChecked()
    ) return;

    const ui = SpreadsheetApp.getUi();
    if (ui.alert(
        'Оновлення пристроїв',
        `Перенести зміни до '${cfg.resultSheetName}'?`,
        ui.ButtonSet.YES_NO
    ) !== ui.Button.YES) {
        e.range.uncheck();
        return;
    }

    const input = ui.prompt(
        'Які рядки оновити?',
        `Введіть в діапазон ${cfg.keyRows.join(', ')}`,
        ui.ButtonSet.OK_CANCEL
    );
    if (input.getSelectedButton() !== ui.Button.OK) {
        e.range.uncheck();
        return;
    }

    const rows = parseRowRangeInput(input.getResponseText(), cfg.keyRows[0], cfg.keyRows.length);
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
    const sh  = e.range.getSheet();

    // Проверка: правильная ячейка-триггер, и чек
    if (
        sh.getName() + '!' + e.range.getA1Notation() !== cfg.triggerCellA1 ||
        !e.range.isChecked()
    ) return;

    const ui = SpreadsheetApp.getUi();
    if (ui.alert(
        'Видалити пристрій?',
        `Ви дійсно хочете видалити пристрій з '${cfg.resultSheetName}'?`,
        ui.ButtonSet.YES_NO
    ) !== ui.Button.YES) {
        e.range.uncheck();
        return;
    }

    try {
        const ss        = SpreadsheetApp.getActive();
        const crud      = ss.getSheetByName('CRUD Д пристроїв');
        const deviceSh  = ss.getSheetByName(cfg.resultSheetName);
        const hdrRow    = cfg.headerRow;
        // читаем ключ из keyCellA1
        const key = crud.getRange(cfg.keyCellA1).getValue().toString().trim();
        if (!key) throw new Error(`Порожній ключ у ${cfg.keyCellA1}`);

        // ищем и удаляем
        const ids = deviceSh.getRange(hdrRow+1, cfg.keyOffset, deviceSh.getLastRow()-hdrRow).getValues().flat();
        const idx = ids.indexOf(key);
        if (idx < 0) throw new Error(`Ключ "${key}" не знайдено`);
        deviceSh.deleteRow(hdrRow + 1 + idx);
        // чистим CRUD
        crud.getRange(cfg.keyCellA1).clearContent();

        ui.alert(`✅ Видалено "${key}".`);
    } catch (err) {
        ui.alert(`❌ Помилка при видаленні: ${err.message}`);
    } finally {
        e.range.uncheck();
    }
}

function onEdit_deleteTechDevice(e) {
    const sheet = e.range.getSheet();
    const cell = e.range;

    if (
        sheet.getName() !== "CRUD Д пристроїв" ||
        cell.getA1Notation() !== "D284" ||
        !cell.isChecked()
    ) {
        Logger.log("🎯 Неправильна клітинка або лист, виходимо.");
        return;
    }

    Logger.log("🟥 Чекбокс активований, запускаємо DeleteTechDeviceService...");
    DeleteTechDeviceService.deleteDeviceFromResultSheet();
}
