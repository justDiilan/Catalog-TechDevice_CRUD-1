const DeleteTechDeviceService = {
    deleteDeviceFromResultSheet() {
        const TRIGGER_CELL = "D284";
        const NAME_CELL = "J284";
        const CRUD_SHEET = "CRUD Д пристроїв";
        const RESULT_SHEET = "Д пристроїв";

        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        const crudSheet = ss.getSheetByName(CRUD_SHEET);
        const resultSheet = ss.getSheetByName(RESULT_SHEET);

        Logger.log("🟢 Функція видалення стартувала");

        if (!crudSheet || !resultSheet) {
            Logger.log("❌ Один з аркушів не знайдено");
            return;
        }

        const rawName = crudSheet.getRange(NAME_CELL).getValue();
        const nameToDelete = rawName.toString().trim().replace(/\s+/g, ' ');
        Logger.log("🔍 Назва для видалення: \"" + nameToDelete + "\"");

        if (!nameToDelete) {
            ui.alert("⚠️ Не вказано назву пристрою у клітинці J284.");
            crudSheet.getRange(TRIGGER_CELL).uncheck();
            return;
        }

        const dataRange = resultSheet.getDataRange();
        const data = dataRange.getValues();
        let deleted = false;

        for (let i = 0; i < data.length; i++) {
            const row = data[i].map(function(cell) {
                return cell.toString().trim().replace(/\s+/g, ' ');
            });
            if (row.some(function(cell) { return cell === nameToDelete; })) {
                resultSheet.deleteRow(i + 1);
                Logger.log("✅ Видалено рядок №" + (i + 1));
                ui.alert("✅ Рядок з \"" + nameToDelete + "\" видалено.");
                deleted = true;
                break;
            }
        }

        if (!deleted) {
            var msg =
                "⚠️ Пристрій \"" + nameToDelete + "\" не знайдено.\n\n" +
                "Можливі причини:\n" +
                "– Назва складається з кількох рядків (Alt+Enter).\n" +
                "– Назва містить зайві пробіли або символи.\n" +
                "– Назва не повністю збігається.";
            ui.alert(msg);
            Logger.log("⚠️ Нічого не знайдено для видалення.");
        }

        crudSheet.getRange(TRIGGER_CELL).uncheck();
        crudSheet.getRange(NAME_CELL).clearContent(); // 🆕 очищаємо клітинку J284
        Logger.log("☑️ Чекбокс знято та назву очищено");
    }
};
