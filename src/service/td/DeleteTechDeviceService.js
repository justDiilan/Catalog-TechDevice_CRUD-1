const DeleteTechDeviceService = {
    /**
     * @param {object} config
     * @param {string} config.triggerSheetName
     * @param {string} config.triggerCellA1
     * @param {string} config.resultSheetName
     * @param {string} config.keyCellA1
     * @param {number} config.headerRow
     */
    deleteDeviceFromResultSheet(config) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        const crudSheet   = ss.getSheetByName(config.triggerSheetName);
        const resultSheet = ss.getSheetByName(config.resultSheetName);
        Logger.log("🟢 Начинаем Delete");

        if (!crudSheet || !resultSheet) {
            const msg = `❌ Один из листов не найден: CRUD="${config.triggerSheetName}", RESULT="${config.resultSheetName}"`;
            Logger.log(msg);
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
            // сбросим чек, чтобы не застрял
            if (crudSheet) crudSheet.getRange(config.triggerCellA1).uncheck();
            return;
        }

        const rawName = crudSheet.getRange(config.keyCellA1).getValue();
        const nameToDelete = rawName.toString().trim().replace(/\s+/g,' ');
        Logger.log(`🔍 Имя для удаления: '${nameToDelete}'`);

        if (!nameToDelete) {
            const msg = `⚠️ Ячейка ${config.keyCellA1} пуста.`;
            ui.alert(msg);
            crudSheet.getRange(config.triggerCellA1).uncheck();
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
            return;
        }

        const data = resultSheet.getDataRange().getValues();
        let deleted = false;
        for (let i = 0; i < data.length; i++) {
            if (data[i].map(c=>c.toString().trim().replace(/\s+/g,' ')).includes(nameToDelete)) {
                resultSheet.deleteRow(i+1);
                Logger.log(`✅ Удалена строка ${i+1}`);
                deleted = true;
                break;
            }
        }

        if (!deleted) {
            const msg = `⚠️ '${nameToDelete}' не найдено в '${config.resultSheetName}'.`;
            ui.alert(msg);
            TechDeviceLog(OperationType.DELETE, StatusType.ERROR, msg);
        } else {
            TechDeviceLog(OperationType.DELETE, StatusType.SUCCESS, `Deleted '${nameToDelete}'`);
        }

        // очистка
        crudSheet.getRange(config.triggerCellA1).uncheck();
        crudSheet.getRange(config.keyCellA1).clearContent();
    }
};