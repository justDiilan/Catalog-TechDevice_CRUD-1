const DeleteTechDeviceService = {
    deleteDeviceFromResultSheet(config) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        const crudSheet = ss.getSheetByName(config.CRUD_SHEET);
        const resultSheet = ss.getSheetByName(config.RESULT_SHEET);

        Logger.log("🟢 Функція видалення стартувала");

        if (!crudSheet || !resultSheet) {
            Logger.log("❌ Один з аркушів не знайдено");
            return;
        }

        const rawName = crudSheet.getRange(config.NAME_CELL).getValue();
        const nameToDelete = rawName.toString().trim().replace(/\s+/g, ' ');
        Logger.log(`🔍 Назва для видалення: "${nameToDelete}"`);

        if (!nameToDelete) {
            ui.alert("⚠️ Не вказано назву пристрою у клітинці " + config.NAME_CELL + ".");
            crudSheet.getRange(config.TRIGGER_CELL).uncheck();
            return;
        }

        const dataRange = resultSheet.getDataRange();
        const data = dataRange.getValues();
        let deleted = false;

        for (let i = 0; i < data.length; i++) {
            const row = data[i].map(cell => cell.toString().trim().replace(/\s+/g, ' '));
            if (row.some(cell => cell === nameToDelete)) {
                resultSheet.deleteRow(i + 1);
                Logger.log(`✅ Видалено рядок №${i + 1}`);
                ui.alert(`✅  "${nameToDelete}" видалено.`);
                deleted = true;
                break;
            }
        }

        if (!deleted) {
            const msg =
                `⚠️ Пристрій "${nameToDelete}" не знайдено.\n\n` +
                "Можливі причини:\n" +
                "– Назва складається з кількох рядків (Alt+Enter).\n" +
                "– Назва містить зайві пробіли або символи.\n" +
                "– Назва не повністю збігається.";
            ui.alert(msg);
            Logger.log("⚠️ Нічого не знайдено для видалення.");
        }

        crudSheet.getRange(config.TRIGGER_CELL).uncheck();
        crudSheet.getRange(config.NAME_CELL).clearContent();
        Logger.log("☑️ Чекбокс знято та назву очищено");
    }
};
