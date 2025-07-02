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
function onEdit_deleteTechDevice(e) {
    const sheet = e.range.getSheet();
    const cell = e.range;

    const config = {
        TRIGGER_CELL: "D284",
        NAME_CELL: "J284",
        CRUD_SHEET: "CRUD Д пристроїв",
        RESULT_SHEET: "Д пристроїв"
    };

    if (
        sheet.getName() !== config.CRUD_SHEET ||
        cell.getA1Notation() !== config.TRIGGER_CELL ||
        !cell.isChecked()
    ) {
        Logger.log("🎯 Неправильна клітинка або лист, виходимо.");
        return;
    }

    Logger.log("🟥 Чекбокс активований, запускаємо DeleteTechDeviceService...");
    DeleteTechDeviceService.deleteDeviceFromResultSheet(config); // передаємо конфіг
}



/////////////////////////////////////////////////////////////////////////////
function onEdit_TESTAddTechDeviceBtn(e) {
    const range = e.range;
    const sheet = range.getSheet();

    const TRIGGER_CELL = "D275";

    const config = {
        baseRow: 274,
        headerRow: 5,
        startCol: 1,
        maxOffset: 5,
        editCol: 11,            // колонка K — ключ у CRUD
        sourceKeyCol: 5,        // колонка E — ключ у 'Д пристроїв'
        calcSheetName: "CRUD Д пристроїв",
        resultSheetName: "Д пристроїв",
        ignoredHeaders: [
            "Результати\nта перевірка",
            "Функція технічна Чернетка",
            "Хар-ки\nпристроїв",
            "Хар-ки\nСенсорів",
            "Готова назва об'єднаних сенсорів (всі роздільники між ними, знаки, A/d в назві)",
            "Всі сенсори Тести+валідація",
            "ТЕХ Результат Всі сенсори"
        ]
    };

    if (sheet.getName() !== config.calcSheetName || range.getA1Notation() !== TRIGGER_CELL || !range.isChecked()) {
        Logger.log("Event ignored — not correct trigger cell or sheet.");
        return;
    }

    const ui = SpreadsheetApp.getUi();
    Logger.log("🟩 Trigger cell clicked: %s", TRIGGER_CELL);

    const confirm = ui.alert(
        "Додавання пристроїв",
        "Ви хочете додати пристрої до аркуша 'Д пристроїв'?",
        ui.ButtonSet.YES_NO
    );
    if (confirm !== ui.Button.YES) {
        Logger.log("User canceled operation.");
        range.uncheck();
        return;
    }

    const prompt = ui.prompt(
        "Які рядки додати?",
        "Введіть номери рядків (наприклад: 1,3:4 і 5)",
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) {
        Logger.log("User canceled row input prompt.");
        range.uncheck();
        return;
    }

    const input = prompt.getResponseText();
    const selectedRows = parseRowRangeInput(input, config.baseRow, config.maxOffset);
    if (!selectedRows.length) {
        Logger.log("❌ Invalid row selection.");
        ui.alert("Усі введені номери поза дозволеним діапазоном (1–5).");
        range.uncheck();
        return;
    }

    Logger.log("Selected rows for addition: %s", selectedRows.join(", "));

    const { added, skipped } = AddTechDeviceService.addTechDevices(selectedRows, config);

    const summary = [
        `✅ Added: ${added.length}`,
        added.length ? added.map(v => `  • ${v}`).join("\n") : "",
        `\n❌ Skipped (already exist): ${skipped.length}`,
        skipped.length ? skipped.map(v => `  • ${v}`).join("\n") : ""
    ].join("\n");

    ui.alert("📊 Device Add Summary", summary, ui.ButtonSet.OK);

    range.uncheck();
    Logger.log("✅ AddTechDevice completed. Checkbox unchecked.");
}