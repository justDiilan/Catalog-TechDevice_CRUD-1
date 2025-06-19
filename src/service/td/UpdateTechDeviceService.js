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
    }
};