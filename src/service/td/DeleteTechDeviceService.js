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
        let debugMatches = [];

        for (let i = 0; i < nameValues.length; i++) {
            const cellValue = nameValues[i][0].toString().trim();
            const lines = cellValue.split('\n').map(s => s.trim().replace(/\s+/g, ' '));

            const match = lines.includes(cleanedToDelete);
            debugMatches.push(`R${i + 1}: "${cellValue}" ➜ [${lines.join(' | ')}] ➜ ${match ? '✅ Збіг' : '❌'}`);

            if (match) {
                resultSheet.deleteRow(i + 1);
                found = true;
                Logger.log(`✅ Видалено рядок ${i + 1}`);
                break;
            }
        }

        if (!found) {
            Logger.log("⚠️ Не знайдено рядок для видалення.");
            Logger.log("📋 Звіт по порівнянню:\n" + debugMatches.join("\n"));

            ui.alert(
                `⚠️ Пристрій "${cleanedToDelete}" не знайдено.\n\nМожливі причини:\n` +
                `— назва в таблиці має кілька рядків у клітинці;\n` +
                `— назва містить зайві пробіли або символи;\n` +
                `— назва не повністю збігається.\n\n` +
                `Дивись лог для детального звіту (View → Logs)`
            );
        } else {
            ui.alert(`✅ Пристрій "${cleanedToDelete}" успішно видалено.`);
        }

        crudSheet.getRange(TRIGGER_CELL).uncheck();
        Logger.log("☑️ Чекбокс знято");
    }
};
