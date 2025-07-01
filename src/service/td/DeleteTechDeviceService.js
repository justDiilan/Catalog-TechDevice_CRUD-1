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

        const nameToDelete = crudSheet.getRange(NAME_CELL).getValue().toString().trim();
        const cleanedToDelete = nameToDelete.replace(/\s+/g, ' ');
        Logger.log(`🔍 Назва для видалення: "${cleanedToDelete}"`);

        if (!cleanedToDelete) {
            ui.alert("⚠️ Не вказано назву пристрою у клітинці J284.");
            crudSheet.getRange(TRIGGER_CELL).uncheck();
            return;
        }

        const lastRow = resultSheet.getLastRow();
        const nameRange = resultSheet.getRange(`${RESULT_COL_LETTER}1:${RESULT_COL_LETTER}${lastRow}`);
        const nameValues = nameRange.getValues();

        let found = false;

        for (let i = 0; i < nameValues.length; i++) {
            const currentName = nameValues[i][0].toString().trim().replace(/\s+/g, ' ');
            Logger.log(`🔎 R${i + 1}: "${currentName}" === "${cleanedToDelete}"`);

            if (currentName === cleanedToDelete) {
                resultSheet.deleteRow(i + 1);
                found = true;
                Logger.log(`✅ Видалено рядок ${i + 1}`);
                break;
            }
        }

        if (!found) {
            Logger.log("⚠️ Не знайдено рядок для видалення.");
            ui.alert(
                `⚠️ Пристрій "${cleanedToDelete}" не знайдено у таблиці '${RESULT_SHEET}'.\n\n` +
                `🔍 Можливі причини:\n` +
                `— назва містить зайві пробіли або переноси\n` +
                `— в таблиці значення з випадаючого списку (багаторядкове)\n` +
                `— назва не повністю збігається`
            );
        } else {
            ui.alert(`✅ Пристрій "${cleanedToDelete}" успішно видалено.`);
        }

        crudSheet.getRange(TRIGGER_CELL).uncheck();
        Logger.log("☑️ Чекбокс знято");
    }
};
