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
        const cleanedToDelete = nameToDelete.replace(/\s+/g, ' ').toLowerCase();
        Logger.log(`🔍 Шукаємо назву, що містить: "${cleanedToDelete}"`);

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
            const currentName = nameValues[i][0].toString().trim().replace(/\s+/g, ' ').toLowerCase();
            Logger.log(`🔎 R${i + 1}: чи містить "${currentName}" -> "${cleanedToDelete}"`);

            if (currentName.includes(cleanedToDelete)) {
                resultSheet.deleteRow(i + 1);
                found = true;
                Logger.log(`✅ Видалено рядок ${i + 1}`);
                ui.alert(`✅ Пристрій із назвою, що містить "${nameToDelete}", успішно видалено (рядок ${i + 1}).`);
                break;
            }
        }

        if (!found) {
            const msg = `⚠️ Пристрій "${nameToDelete}" не знайдено в таблиці 'Д пристроїв'.\n\nМожливі причини:\n— Назва має декілька рядків або приховані символи\n— Вона не міститься ні в од
