const UpdateTechDeviceService = {

    fetchTechDeviceDataByKey({inputValue, sheet, targetRow, config, ignoredHeaders = []}) {
        Logger.log(`Starting updateCrudRowByKey with inputValue='${inputValue}', targetRow=${targetRow}`);

        const sourceSheet = SpreadsheetApp.getActive().getSheetByName(config.sourceSheetName);
        if (!sourceSheet) {
            Logger.log(`Source sheet '${config.sourceSheetName}' not found.`);
            return;
        }
        Logger.log(`Source sheet '${config.sourceSheetName}' found.`);

        const sourceRow = DataSearchUtil.findRowByValueInColumn(sourceSheet, inputValue, config.sourceKeyCol);
        if (!sourceRow) {
            Logger.log(`No row found in source sheet '${config.sourceSheetName}' 
            for key '${inputValue}'. Clearing target row ${targetRow}.`);

            const clearRange = sheet.getRange(targetRow, config.startCol, 1, sheet.getLastColumn() - config.startCol + 1);
            clearRange.clearContent();
            Logger.log(`Cleared range from column ${config.startCol} to ${sheet.getLastColumn()} at row ${targetRow}.`);
            return;
        }
        Logger.log(`Found source row ${sourceRow} for key '${inputValue}'.`);

        const orderedPairs = DataFetchUtil.getFilteredHeaderValuePairsByRow(sourceSheet, sourceRow, ignoredHeaders);
        Logger.log(`Retrieved ${orderedPairs.length} key-value pairs from source row.`);

        DataFetchUtil.updateCrudRowByPairs({
            sheet,
            targetRow,
            headerRowIndex: config.headerRow,
            startCol: config.startCol,
            orderedPairs
        });

        Logger.log(`Updated target row ${targetRow} in sheet '${sheet.getName()}'.`);
    },

    updateTechDevices(selectedRows, config) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const calcSheet = ss.getSheetByName(config.calcSheetName);
        const sourceSheet = ss.getSheetByName(config.sourceSheetName);

        selectedRows.forEach(crudRow => {
            const key = calcSheet.getRange(crudRow, config.editCol).getValue().toString().trim();
            if (!key) {
                Logger.log(`⚠️ Empty key in row ${crudRow} — skipping.`);
                return;
            }

            const destRow = DataSearchUtil.findRowByValueInColumn(sourceSheet, key, config.sourceKeyCol);
            if (!destRow) {
                Logger.log(`❌ Key '${key}' not found in column ${config.sourceKeyCol} of ${config.sourceSheetName}. Skipping row ${crudRow}.`);
                return;
            }

            Logger.log(`🔍 Found match for key '${key}': CRUD row ${crudRow} → destination row ${destRow}`);

            selectedRows.forEach(rowNum => {
                try {
                    // 1. Очищення рядка у "базі" щоб переписати на свіжі дані
                    ClearUtil.clearRowContent(sourceSheet, destRow);
                    Logger.log(`Cleared destination row ${destRow}`);

                    // 2. Підготовка даних
                    const orderedPairs = DataFetchUtil.getFilteredHeaderValuePairsByRow(calcSheet, crudRow, config.ignoredHeaders, config.headerRow);

                    // 3. Запис
                    DataFetchUtil.updateCrudRowByPairs({
                        sheet: sourceSheet,
                        targetRow: destRow,
                        headerRowIndex: config.headerRow,
                        startCol: config.startCol,
                        orderedPairs
                    });
                    TechDeviceLog(
                        OperationType.UPDATE,
                        StatusType.SUCCESS,
                        `Update device on key: ${key}`
                    );
                } catch (e) {
                    TechDeviceLog(
                        OperationType.UPDATE,
                        StatusType.ERROR,
                        `Key ${key}: ${e.message}`
                    );
                }
            });
        });
    }
};