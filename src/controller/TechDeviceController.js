/**
 * ADD
 */
function onEdit_AddTechDeviceBtn(e) {
    const range = e.range;
    const sheet = range.getSheet();

    const TRIGGER_CELL = "D274";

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

/**
 * UPDATE
 */
function onEdit_UpdateKeyZoneTechDevice(e) {
    const range = e.range;
    const sheet = range.getSheet();

    const config = {
        keyRows: [279, 280, 281, 282, 283],
        editCol: 10,            // колонка J на листі CRUD Д пристроїв — де вводиться ключ
        sourceKeyCol: 5,        // колонка A на листі "Д пристроїв" — де шукати ключ
        headerRow: 5,
        startCol: 9,
        calcSheetName: "CRUD Д пристроїв",
        sourceSheetName: "Д пристроїв"
    };

    const ignoredHeaders = [
        "Пристрій технічний",
        "Результати\nта перевірка",
        "Функція технічна Чернетка",
        "Хар-ки\nпристроїв",
        "Хар-ки\nСенсорів",
        "Готова назва об'єднаних сенсорів (всі роздільники між ними, знаки, A/d в назві)",
        "Всі сенсори Тести+валідація",
        "ТЕХ Результат Всі сенсори",
        "Дискретний",
        "Що вимірюємо",
        "Формула речовинин яку вимірюємо",
        "спрощена назва",
        "Міжнаролдне позначення одиниці виміру",
        "Міжнародна назва одиинці виміру українськаою"
    ];

    const editedRow = range.getRow();
    const editedCol = range.getColumn();

    Logger.log(`[onEdit_UpdateKeyZoneTechDevice] Triggered on edit. Sheet: ${sheet.getName()}, Cell: R${editedRow}C${editedCol}`);

    // Перевірка, чи працюємо на потрібному листі та потрібному діапазоні
    if (
        sheet.getName() !== config.calcSheetName ||
        !config.keyRows.includes(editedRow) ||
        editedCol !== config.editCol
    ) {
        Logger.log("Edit not in target range or wrong sheet — exiting.");
        return;
    }

    const inputValue = (e.value || "").toString().trim();
    Logger.log(`Edited value: "${inputValue}"`);

    if (!inputValue) {
        Logger.log("Empty input — clearing skipped.");
        return;
    }

    Logger.log("Calling UpdateTechDeviceService.updateCrudRowByKey with parameters:");
    Logger.log(`inputValue: "${inputValue}"`);
    Logger.log(`targetRow: ${editedRow}`);
    Logger.log(`ignoredHeaders count: ${ignoredHeaders.length}`);
    Logger.log(`ignoredHeaders: [\n  ${ignoredHeaders.join(',\n  ')}\n]`);

    try {
        UpdateTechDeviceService.fetchTechDeviceDataByKey({
            inputValue,
            sheet,
            targetRow: editedRow,
            config,
            ignoredHeaders
        });
        Logger.log("UpdateTechDeviceService completed successfully.");
    } catch (error) {
        Logger.log("Error while executing UpdateTechDeviceService: " + error.message);
    }
}

function onEdit_UpdateTechDeviceBtn(e) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(0)) return;

    try {
        const range = e.range;
        const sheet = range.getSheet();

        const config = {
            keyRows: [279, 280, 281, 282, 283],
            editCol: 10,  // колонка J на листі CRUD Д пристроїв — де вводиться ключ
            sourceKeyCol: 5,  // колонка на листі "Д пристроїв" — де шукати ключ
            headerRow: 5,
            startCol: 1,
            calcSheetName: "CRUD Д пристроїв",
            sourceSheetName: "Д пристроїв"
        };

        const ignoredHeaders = [
            "Пристрій технічний",
            "Результати\nта перевірка",
            "Функція технічна Чернетка",
            "Хар-ки\nпристроїв",
            "Хар-ки\nСенсорів",
            "Готова назва об'єднаних сенсорів (всі роздільники між ними, знаки, A/d в назві)",
            "Всі сенсори Тести+валідація",
            "ТЕХ Результат Всі сенсори",
            "Дискретний",
            "Що вимірюємо",
            "Формула речовинин яку вимірюємо",
            "спрощена назва",
            "Міжнаролдне позначення одиниці виміру",
            "Міжнародна назва одиинці виміру українськаою"
        ];

        if (sheet.getName() !== config.calcSheetName || range.getA1Notation() !== "D279" || !range.isChecked()) {
            Logger.log("Edit not in target range or wrong sheet — exiting.");
            return;
        }

        const ui = SpreadsheetApp.getUi();
        const resp = ui.alert(
            "Редагування пристроїв",
            "Ви хочете перенести зміни до 'Д пристроїв'?",
            ui.ButtonSet.YES_NO
        );
        if (resp !== ui.Button.YES) {
            Logger.log("User declined update.");
            range.uncheck();
            return;
        }

        // Prompt: which rows to update
        const prompt = ui.prompt(
            "Які рядки оновити?",
            "Введіть номери рядків (наприклад: 1,3:4 і 5)",
            ui.ButtonSet.OK_CANCEL
        );
        if (prompt.getSelectedButton() !== ui.Button.OK) {
            Logger.log("User canceled the input prompt.");
            range.uncheck();
            return;
        }

        const selectedRows = parseRowRangeInput(prompt.getResponseText(), config.keyRows[0], 5);
        if (!selectedRows.length) {
            Logger.log("Invalid row selection! No valid rows selected.");
            ui.alert("❌ Невірний вибір рядків!", "Спробуйте ще раз.", ui.ButtonSet.OK);
            range.uncheck();
            return;
        }

        Logger.log(`User selected rows to update: ${selectedRows.join(", ")}`);

        // Validate only selected rows
        const validation = sheet.getRange(`C279:C283`).getValues().flat();
        const badRows = selectedRows.filter(r => validation[r - config.keyRows[0]] === false);

        if (badRows.length) {
            Logger.log(`Validation failed for selected rows: ${badRows.join(", ")}`);
            highlightValidationErrors(sheet, badRows);
            badRows.forEach(r => highlightHeaderPairErrors(sheet, r));
            ui.alert("❌ Validation error!", "There are errors in the selected rows. Please fix them and try again.", ui.ButtonSet.OK);
            range.uncheck();
            return;
        }

        Logger.log(`Validation passed. Updating rows: ${selectedRows.join(", ")}`);
        UpdateTechDeviceService.updateTechDevices(selectedRows, config);
        Logger.log("Update completed.");

        range.uncheck();

    } catch (error) {
        Logger.log("Error in onEdit_UpdateTechDeviceBtn: " + error.message);
    } finally {
        lock.releaseLock();
    }
}

/************************************************************************************************************/
/**
 * @param {string}        resultSheetName  назва аркушу куди вставляємо
 * @param {Range|any[][]} headerCell       номер рядка де заголовки поточного листа
 * @param {Range|any[][]} workingBlock     робоча зона update
 *
 * @return {string}                        "OK" (статус-маркер)
 * @customfunction
 */
function UpdateKey_CFG(sourceSheetName, targetRowsAsRange, targetColumn) {
    return "OK";
}

function getParamsFromUpdateKey_CFG(e) {
    const rng = e.range;
    const sheet = rng.getSheet();

    // реагуємо лише на зміну A2 аркуша «Аркуш11»
    if (sheet.getName() !== 'Аркуш11' || rng.getA1Notation() !== 'A2') return;

    // === читаємо саме формулу з B2 =========================
    const cellB2 = sheet.getRange('B2');
    const formulaB2 = cellB2.getFormula();        // якщо формула є → текст, інакше пусто
    const shownValue = cellB2.getDisplayValue();   // те, що бачить користувач

    const msg = formulaB2
        ? `Формула в B2:  ${formulaB2}`
        : `У B2 немає формули, показане значення:  ${shownValue}`;

    // toast + лог
    sheet.getParent().toast(msg, 'Аркуш11!B2', 7);
    Logger.log(msg);
}

function onEdit_deleteTechDevice(e) {
    const sheet = e.range.getSheet();
    const cell = e.range;

    if (
        sheet.getName() !== "CRUD Д пристроїв" ||
        cell.getA1Notation() !== "D284" ||
        !cell.isChecked()
    ) {
        return;
    }

    DeleteTechDeviceService.deleteDeviceFromResultSheet();
}
