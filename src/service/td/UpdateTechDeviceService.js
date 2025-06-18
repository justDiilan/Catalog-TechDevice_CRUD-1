const UpdateTechDeviceService = {

    updateCrudRowByKey({inputValue, sheet, targetRow, config, ignoredHeaders = []}) {
        Logger.log(`Starting updateCrudRowByKey with inputValue='${inputValue}', targetRow=${targetRow}`);

        const sourceSheet = SpreadsheetApp.getActive().getSheetByName(config.sourceSheetName);
        if (!sourceSheet) {
            Logger.log(`Source sheet '${config.sourceSheetName}' not found.`);
            return;
        }
        Logger.log(`Source sheet '${config.sourceSheetName}' found.`);

        const sourceRow = this._findRowByValueInColumn(sourceSheet, inputValue, config.sourceKeyCol);
        if (!sourceRow) {
            Logger.log(`No row found in source sheet '${config.sourceSheetName}' for key '${inputValue}'. Clearing target row ${targetRow}.`);
            const clearRange = sheet.getRange(targetRow, config.startCol, 1, sheet.getLastColumn() - config.startCol + 1);
            clearRange.clearContent();
            Logger.log(`Cleared range from column ${config.startCol} to ${sheet.getLastColumn()} at row ${targetRow}.`);
            return;
        }
        Logger.log(`Found source row ${sourceRow} for key '${inputValue}'.`);

        const orderedPairs = this._getOrderedValuesToCopy(sourceSheet, sourceRow, ignoredHeaders);
        Logger.log(`Retrieved ${orderedPairs.length} key-value pairs from source row.`);

        this._updateCrudRowByPairs({
            sheet,
            targetRow,
            headerRowIndex: config.headerRow,
            startCol: config.startCol,
            orderedPairs
        });

        Logger.log(`Updated target row ${targetRow} in sheet '${sheet.getName()}'.`);
    },

    _findRowByValueInColumn(sheet, value, columnIndex) {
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

    _getOrderedValuesToCopy(sheet, deviceRow, ignoredHeaders = []) {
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

    _updateCrudRowByPairs({ sheet, targetRow, headerRowIndex, startCol, orderedPairs }) {
        const lastColumn = sheet.getLastColumn();
        const headers = sheet.getRange(headerRowIndex, startCol, 1, lastColumn - startCol + 1).getValues()[0];

        Logger.log(`🔁 Starting updateCrudRowByPairs for row ${targetRow}`);
        Logger.log(`📥 Headers in CRUD sheet (from col ${startCol}): [\n  ${headers.join(',\n  ')}\n]`);
        Logger.log(`📦 Ordered pairs to write: ${orderedPairs.length}`);

        const preview = orderedPairs.map(([h, v]) => `  ${h}: ${v}`).join('\n');
        Logger.log(`📄 Key-Value Pairs:\n${preview}`);

        let currentSearchIndex = 0;
        let writtenCount = 0;

        for (const [header, value] of orderedPairs) {
            // Шукаємо заголовок ПОСЛІДОВНО від currentSearchIndex
            let foundIndex = -1;
            for (let i = currentSearchIndex; i < headers.length; i++) {
                if (headers[i] === header) {
                    foundIndex = i;
                    break;
                }
            }

            if (foundIndex === -1) {
                Logger.log(`❌ Header '${header}' not found (after index ${currentSearchIndex}) — skipping.`);
                continue;
            }

            const col = startCol + foundIndex;
            sheet.getRange(targetRow, col).setValue(value);
            writtenCount++;

            currentSearchIndex = foundIndex + 1; // Переходимо далі по CRUD
        }

        Logger.log(`✅ Finished writing. Total written: ${writtenCount}/${orderedPairs.length}`);
    }
};