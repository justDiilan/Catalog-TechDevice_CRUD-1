/**
 * Контроллер «Пристроїв» — все действует на основе конфигов из TechDeviceConfig.js
 */

// ===== ADD =====
function onEdit_AddTechDeviceBtn(e) {
    const cfg = getAddTechDeviceConfig();
    const sh = e.range.getSheet();
    const a1 = e.range.getA1Notation();

    // Проверка: лист, ячейка и чек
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

    try {
        const {added, skipped} = AddTechDeviceService.addTechDevices(rows, cfg);
        ui.alert(`✅ Додано ${added.length}, пропущено ${skipped.length}.`);
    } catch (err) {
        ui.alert(`❌ Помилка: ${err.message}`);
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
        DeleteTechDeviceService.deleteDeviceFromResultSheet({
            triggerSheetName: cfg.triggerSheetName,
            resultSheetName: cfg.resultSheetName,
            keyCellA1: cfg.keyCellA1,
            headerRow: cfg.headerRow
        });
        ui.alert('✅ Пристрій видалено.');
    } catch (err) {
        ui.alert(`❌ Помилка: ${err.message}`);
    } finally {
        e.range.uncheck();
    }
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
        TechDeviceLog(OperationType.ADD, StatusType.SKIPPED)
        range.uncheck();
        return;
    }

    const prompt = ui.prompt(
        "Які рядки додати?",
        "Введіть номери рядків (наприклад: 1,3:4 і 5)",
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) {
        msg = "User canceled row input prompt.";
        Logger.log(msg);
        TechDeviceLog(OperationType.ADD, StatusType.SKIPPED)
        range.uncheck();
        return;
    }

    const input = prompt.getResponseText();
    const selectedRows = InputParser.parseRowRangeInput(input, config.baseRow, config.maxOffset);
    if (!selectedRows.length) {
        Logger.log("❌ Invalid row selection.");
        ui.alert("Усі введені номери поза дозволеним діапазоном (1–5).");
        range.uncheck();
        return;
    }

    Logger.log("Selected rows for addition: %s", selectedRows.join(", "));

    const {added, skipped} = AddTechDeviceService.addTechDevices(selectedRows, config);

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