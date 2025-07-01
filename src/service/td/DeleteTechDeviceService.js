const DeleteTechDeviceService = {
    deleteDeviceFromResultSheet() {
        const TRIGGER_CELL = "D284";
        const NAME_CELL = "J284";
        const CRUD_SHEET = "CRUD Д пристроїв";
        const RESULT_SHEET = "Д пристроїв";
        const RESULT_COL_LETTER = "E";

        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        const crudSheet = ss.getSheetByName(CRUD_SHEET);
        const resultSheet = ss.getSheetByName(RESULT_SHEET);

        Logger.log("🟢 Функція видалення стартувала");

        if (!crudSheet || !resultSheet) {
            Logger.log("❌ Один із аркушів не знайдено");
            return;
        }

        const nameToDelete = crudSheet.getRange(NAME_CELL).getDisplayValue().toString().trim();
        Logger.log(`🔍 Назва для видалення: "${nameToDelete}"`);

        if (!nameToDelete) {
            ui.alert("⚠️ Не вказано назву пристрою у клітинці J284.");
            crudSheet.getRange(TRIGGER_CELL).uncheck();
            return;
        }

        const lastRow = resultSheet.getLastRow();
        if (lastRow < 2) {
            Logger.log("⚠️ У таблиці 'Д пристроїв' немає даних.");
            ui.alert("⚠️ Таблиця 'Д пристроїв' порожня або не заповнена.");
            crudSheet.getRange(TRIGGER_CELL).uncheck();
            return;
        }

        const nameRange = resultSheet.getRange(`${RESULT_COL_LETTER}1:${RESULT_COL_LETTER}${lastRow}`);
        const nameValues = nameRange.getValues();

        let found = false;

        for (let i = 0; i < nameValues.length; i++) {
            const currentName = (nameValues[i][0] || "").toString().trim();
            Logger.log(`🔎 Порівняння R${i + 1}: "${currentName}" === "${nameToDelete}"`);

            if (currentName === nameToDelete) {
                resultSheet.deleteRow(i + 1);
                Logger.log(`✅ Видалено рядок ${i + 1} з назвою "${currentName}"`);
                ui.alert(`✅ Пристрій "${nameToDelete}" успішно видалено.`);
                found = true;
                break;
            }
        }

        if (!found) {
            Logger.log("⚠️ Не знайдено рядок для видалення.");
            ui.alert(`⚠️ Пристрій "${nameToDelete}" не знайдено у таблиці 'Д пристроїв'.`);
        }

        crudSheet.getRange(TRIGGER_CELL).uncheck();
        Logger.log("☑️ Чекбокс знято");
    }
};
