const DeleteTechDeviceService = {
    /**
     * @param {{
     *   triggerSheetName: string,  // CRUD-лист, напр. "CRUD Д пристроїв"
     *   triggerCellA1:    string,  // ячейка-чекбокс, напр. "D284"
     *   resultSheetName:  string,  // лист-результат, напр. "Д пристроїв"
     *   keyCellA1:        string,  // ячейка с ключом, напр. "J284"
     *   headerRow:        number   // строка заголовков (если понадобится)
     * }} config
     */
    deleteDeviceFromResultSheet(config) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        // Получаем листы по тем же именам, что в конфигах
        const crudSheet   = ss.getSheetByName(config.triggerSheetName);
        const resultSheet = ss.getSheetByName(config.resultSheetName);
        Logger.log("🟢 Начинаем удаление");

        if (!crudSheet || !resultSheet) {
            const msg = "❌ Один из листов не найден: " +
                `CRUD="${config.triggerSheetName}", RESULT="${config.resultSheetName}"`;
            Logger.log(msg);
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
            // Сбрасываем чек-бокс, чтобы пользователь мог попробовать ещё раз
            if (crudSheet) crudSheet.getRange(config.triggerCellA1).uncheck();
            return;
        }

        // Читаем ключ/имя устройства из ячейки keyCellA1
        const rawName = crudSheet.getRange(config.keyCellA1).getValue();
        const nameToDelete = rawName
            .toString()
            .trim()
            .replace(/\s+/g, ' ');
        Logger.log(`🔍 Имя для удаления: "${nameToDelete}"`);

        if (!nameToDelete) {
            const msg = `⚠️ В ячейке ${config.keyCellA1} нет названия устройства.`;
            ui.alert(msg);
            crudSheet.getRange(config.triggerCellA1).uncheck();
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
            return;
        }

        // Перебираем данные листа-результата, ищем точное совпадение
        const data = resultSheet.getDataRange().getValues();
        let deleted = false;
        for (let i = 0; i < data.length; i++) {
            const row = data[i]
                .map(cell => cell.toString().trim().replace(/\s+/g, ' '));
            if (row.includes(nameToDelete)) {
                resultSheet.deleteRow(i + 1);
                Logger.log(`✅ Удалено в строке ${i + 1} листа "${config.resultSheetName}"`);
                ui.alert(`✅ "${nameToDelete}" удалено.`);
                deleted = true;
                break;
            }
        }

        if (!deleted) {
            const msg = `⚠️ Устройство "${nameToDelete}" не найдено на листе "${config.resultSheetName}".`;
            ui.alert(msg);
            Logger.log("⚠️ Ничего не удалено");
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
        } else {
            TechDeviceLog(OperationType.DELETE, StatusType.SUCCESS, `Deleted "${nameToDelete}"`);
        }

        // Сбрасываем чек-бокс и очищаем поле с ключом
        crudSheet.getRange(config.triggerCellA1).uncheck();
        crudSheet.getRange(config.keyCellA1).clearContent();
    }
};
