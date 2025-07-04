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