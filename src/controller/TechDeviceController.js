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
        calcSheetName: "CRUD Д пристроїв",
        resultSheetName: "Д пристроїв",
        maxOffset: 5
    };

    if (sheet.getName() !== config.calcSheetName || range.getA1Notation() !== TRIGGER_CELL || !range.isChecked()) {
        Logger.log("Edit event ignored: not the correct sheet or cell.");
        return;
    }

    const ui = SpreadsheetApp.getUi();
    Logger.log("Trigger activated: user clicked checkbox in cell %s", TRIGGER_CELL);

    const confirm = ui.alert(
        "Додавання рядків",
        "Ви хочете додати рядки до 'Д пристроїв'?",
        ui.ButtonSet.YES_NO
    );
    if (confirm !== ui.Button.YES) {
        Logger.log("User canceled row addition.");
        return range.uncheck();
    }

    const prompt = ui.prompt(
        "Які рядки додати?",
        "Введіть номери рядків (наприклад: 1, 3:4 і 5)",
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) {
        Logger.log("User canceled input prompt.");
        return range.uncheck();
    }

    const input = prompt.getResponseText();
    Logger.log("User input: %s", input);

    const selectedRows = parseRowRangeInput(input, config.baseRow, config.maxOffset);
    Logger.log("Parsed rows: %s", selectedRows.join(", "));

    if (!selectedRows.length) {
        Logger.log("Invalid row selection: all values out of range.");
        ui.alert("Усі введені номери поза дозволеним діапазоном (1–5).");
        return range.uncheck();
    }

    Logger.log("Calling addTechDevices for rows: %s", selectedRows.join(", "));
    AddTechDeviceService.addTechDevices(selectedRows, config);

    range.uncheck();
    Logger.log("Checkbox unchecked. onEdit_AddTechDeviceBtn finished.");
}

/**
 * UPDATE
 */
function onEdit_UpdateKeyZoneTechDevice(e) {
    const range = e.range;
    const sheet = range.getSheet();

    const config = {
        keyRows: [279, 280, 281, 282, 283],
        keyCol: 10, // J
        headerRow: 5,
        startCol: 9,
        calcSheetName: "CRUD Д пристроїв",
        sourceSheetName: "Д пристроїв"
    };

    const editedRow = range.getRow();
    const editedCol = range.getColumn();

    Logger.log(`Edit detected on sheet: '${sheet.getName()}', row: ${editedRow}, column: ${editedCol}`);

    if (sheet.getName() !== config.calcSheetName) {
        Logger.log(`Edit ignored: Sheet '${sheet.getName()}' !== expected '${config.calcSheetName}'`);
        return;
    }
    if (!config.keyRows.includes(editedRow)) {
        Logger.log(`Edit ignored: Row ${editedRow} not in keyRows [${config.keyRows.join(", ")}]`);
        return;
    }
    if (editedCol !== config.keyCol) {
        Logger.log(`Edit ignored: Column ${editedCol} !== keyCol ${config.keyCol}`);
        return;
    }

    const inputValue = (e.value || "").toString().trim();
    Logger.log(`Input value: '${inputValue}'`);

    if (!inputValue) {
        Logger.log("Input is empty — skipping update.");
        return;
    }

    Logger.log(`Key changed at row ${editedRow} with value '${inputValue}'`);

    const sourceRow = TechDeviceService.getSourceDataByKey({inputValue, config});

    if (!sourceRow) {
        Logger.log(`No matching source row found for key '${inputValue}'. Clearing target row.`);
        const clearRange = sheet.getRange(editedRow, config.startCol, 1, sheet.getLastColumn() - config.startCol + 1);
        clearRange.clearContent();
        return;
    }

    Logger.log(`Source row found for key '${inputValue}', updating target row ${editedRow}.`);
    TechDeviceService.updateCrudRowFromSourceRow({sourceRow, sheet, row: editedRow, config});
    Logger.log(`Update completed for row ${editedRow}.`);
}

function onEdit_UpdateTechDevice(e) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(0)) return;

    try {
        const config = {
            baseRow: 279,
            headerRow: 5,
            maxOffset: 5,
            calcSheetName: "CRUD Д пристроїв",
            resultSheetName: "Д пристроїв",
            triggerCell: "D279"
        };

        const range = e.range;
        const sheet = range.getSheet();
        if (sheet.getName() !== config.calcSheetName || range.getA1Notation() !== config.triggerCell || !range.isChecked()) {
            return;
        }

        const ui = SpreadsheetApp.getUi();

        const resp = ui.alert(
            "Редагування пристроїв",
            "Ви хочете перенести зміни до 'Д пристроїв'?",
            ui.ButtonSet.YES_NO
        );
        if (resp !== ui.Button.YES) return range.uncheck();

        const prompt = ui.prompt(
            "Які пристрої редагувати?",
            "Введіть номери (наприклад: 1,3:4)",
            ui.ButtonSet.OK_CANCEL
        );
        if (prompt.getSelectedButton() !== ui.Button.OK) return range.uncheck();

        const selectedRows = parseRowRangeInput(prompt.getResponseText(), config.baseRow, config.maxOffset);
        if (!selectedRows.length) {
            ui.alert("Невірний вибір або поза межами 1–5.");
            return range.uncheck();
        }

        const result = TechDeviceService.updateTechDevices(selectedRows, config);
        if (result.successCount) {
            ui.alert(`✅ Успішно оновлено: ${result.successCount}`);
        } else {
            ui.alert("⚠️ Жодного пристрою не оновлено.");
        }

        range.uncheck();
    } finally {
        lock.releaseLock();
    }
}

/**
 * DELETE
 */
// todo: update cells and sheet names, update logic if needed and change service func
function handleEditDeleteKeySearchBtn() {
    /* перевіряємо чи дійсно була зміна у діапазоні в якому ми обираємо пристрій який треба видалити F284 і так далі */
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