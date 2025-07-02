const DeleteTechDeviceService = {
    deleteDeviceFromResultSheet(config) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        const crudSheet = ss.getSheetByName(config.CRUD_SHEET);
        const resultSheet = ss.getSheetByName(config.RESULT_SHEET);

        Logger.log("🟢 Функція видалення стартувала");

        if (!crudSheet || !resultSheet) {
            const msg = "❌ Один з аркушів не знайдено";
            Logger.log(msg);
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
            return;
        }

        const rawName = crudSheet.getRange(config.NAME_CELL).getValue();
        const nameToDelete = rawName.toString().trim().replace(/\s+/g, ' ');
        Logger.log(`🔍 Назва для видалення: "${nameToDelete}"`);

        if (!nameToDelete) {
            const msg = "⚠️ Не вказано назву пристрою у клітинці " + config.NAME_CELL + ".";
            ui.alert(msg);
            crudSheet.getRange(config.TRIGGER_CELL).uncheck();
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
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
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
        }

        crudSheet.getRange(config.TRIGGER_CELL).uncheck();
        crudSheet.getRange(config.NAME_CELL).clearContent();
        TechDeviceLog(OperationType.DELETE, StatusType.SUCCESS, "Success");
    }
};
