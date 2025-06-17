const UpdateTechDeviceService = {

    updateCrudRowByKey({inputValue, sheet, targetRow, config, ignoredHeaders = []}) {
        Logger.log(`Starting updateCrudRowByKey with inputValue='${inputValue}', targetRow=${targetRow}`);

        const sourceSheet = SpreadsheetApp.getActive().getSheetByName(config.sourceSheetName);
        if (!sourceSheet) {
            Logger.log(`Source sheet '${config.sourceSheetName}' not found.`);
            return;
        }
        Logger.log(`Source sheet '${config.sourceSheetName}' found.`);

        const sourceRow = this.findRowByValueInColumn(sourceSheet, inputValue, config.sourceKeyCol);
        if (!sourceRow) {
            Logger.log(`No row found in source sheet '${config.sourceSheetName}' for key '${inputValue}'. Clearing target row ${targetRow}.`);
            const clearRange = sheet.getRange(targetRow, config.startCol, 1, sheet.getLastColumn() - config.startCol + 1);
            clearRange.clearContent();
            Logger.log(`Cleared range from column ${config.startCol} to ${sheet.getLastColumn()} at row ${targetRow}.`);
            return;
        }
        Logger.log(`Found source row ${sourceRow} for key '${inputValue}'.`);

        const values = this.getOrderedValuesToCopy(sourceSheet, sourceRow, ignoredHeaders);
        Logger.log(`Retrieved ${values.length} values to copy from source row.`);

        const valuesMap = Object.fromEntries(values);
        Logger.log(`Constructed valuesMap with keys: [${Object.keys(valuesMap).join(", ")}].`);

        this.updateCrudRowByMap({
            sheet,
            targetRow,
            headerRowIndex: config.headerRow,
            startCol: config.startCol,
            valuesMap
        });
        Logger.log(`Updated target row ${targetRow} in sheet '${sheet.getName()}'.`);
    },

    findRowByValueInColumn(sheet, value, columnIndex) {
        const lastRow = sheet.getLastRow();
        const values = sheet.getRange(1, columnIndex, lastRow, 1).getValues();

        for (let i = 0; i < values.length; i++) {
            const currentValue = (values[i][0] || "").toString().trim();
            if (currentValue === value) {
                return i + 1;
            }
        }

        return null;
    },

    getOrderedValuesToCopy(sheet, deviceRow, ignoredHeaders = []) {
        const lastColumn = sheet.getLastColumn();
        const headerRow = sheet.getRange(5, 1, 1, lastColumn).getValues()[0];
        const referenceRow = sheet.getRange(deviceRow, 1, 1, lastColumn).getValues()[0];

        const orderedValues = [];

        for (let i = 0; i < headerRow.length; i++) {
            const header = headerRow[i];
            if (!ignoredHeaders.includes(header)) {
                orderedValues.push([header, referenceRow[i]]);
            }
        }

        return orderedValues;
    },

    updateCrudRowByMap({sheet, targetRow, headerRowIndex = 5, startCol = 6, valuesMap}) {
        const lastColumn = sheet.getLastColumn();
        const headers = sheet.getRange(headerRowIndex, startCol, 1, lastColumn - startCol + 1).getValues()[0];

        for (const [key, value] of Object.entries(valuesMap)) {
            const relativeIndex = headers.indexOf(key);
            if (relativeIndex === -1) {
                Logger.log(`Header '${key}' not found in target sheet – skipping.`);
                continue;
            }

            const absoluteCol = startCol + relativeIndex;
            sheet.getRange(targetRow, absoluteCol).setValue(value);
        }
    }
};