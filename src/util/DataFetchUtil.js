const DataFetchUtil = {
    updateCrudRowByPairs({sheet, targetRow, headerRowIndex, startCol, orderedPairs}) {
        const lastColumn = sheet.getLastColumn();
        const headers = sheet.getRange(headerRowIndex, startCol, 1, lastColumn - startCol + 1).getValues()[0];

        Logger.log(`🔁 Starting updateCrudRowByPairs for row ${targetRow}`);
        Logger.log(`📥 Headers in CRUD sheet (from col ${startCol}): [\n  ${headers.join(',\n  ')}\n]`);
        Logger.log(`📦 Ordered pairs to write: ${orderedPairs.length}`);

        const preview = orderedPairs.map(([h, v]) => `  ${h}: ${v}`).join('\n');
        Logger.log(`📄 Key-Value Pairs:\n${preview}`);

        let currentSearchIndex = 0;
        let writtenCount = 0;

        const sensorKeys = [
                "Сенсор (тип)", "Маска", "Результат",
                "Що вимірюємо", "Формула речовин", "спрощена назва",
                "Міжнаролдне позначення одиниці виміру", "Міжнародна назва одиниці виміру"
            ];

        for (const [header, value] of orderedPairs) {
            let foundIndex = -1;

            // Якщо це сенсорне значення, шукаємо від поточного індексу
            if (sensorKeys.includes(header)) {
                // Для сенсорів шукаємо послідовно, починаючи від поточного індексу
                for (let i = currentSearchIndex; i < headers.length; i++) {
                    if (headers[i].trim() === header.trim()) {
                        foundIndex = i;
                        break;
                    }
                }
            } else {
                // Якщо не сенсорне значення, шукаємо через загальний пошук
                foundIndex = headers.findIndex(h => h.trim() === header.trim());
            }

            // Якщо заголовок не знайдений
            if (foundIndex === -1) {
                Logger.log(`❌ Header '${header}' not found — skipping.`);
                continue;
            }

            const col = startCol + foundIndex;
            sheet.getRange(targetRow, col).setValue(value);
            writtenCount++;

            // Переходимо до наступного індексу
            currentSearchIndex = foundIndex + 1;
        }


        Logger.log(`✅ Finished writing. Total written: ${writtenCount}/${orderedPairs.length}`);
    },

    /**
     * Retrieves filtered key-value pairs from {@link targetRow} by matching the headers from a given {@link headersRowNumber},
     * excluding the headers provided in the {@link ignoredHeaders} array.
     *
     * The function reads the header row from left to right, and for each header, it maps the corresponding
     * value from the target row. Any headers listed in ignoredHeaders are skipped.
     *
     * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet The active sheet from which the data is being retrieved.
     * @param {number} targetRow The row number containing the values to be retrieved.
     * @param {Array<string>} ignoredHeaders An array of header names to be excluded from the result.
     * @param {number} [headersRowNumber=5] The row index of the headers (default is 5, but can be set to any row).
     * @returns {Array<Array<string>>} An array of key-value pairs where each pair consists of a header and its corresponding value.
     */
    getFilteredHeaderValuePairsByRow(sheet, targetRow, ignoredHeaders = [],
                                     headersRowNumber = 5) {
        const lastColumn = sheet.getLastColumn();
        const headerRow = sheet.getRange(headersRowNumber, 1, 1, lastColumn).getValues()[0];
        const referenceRow = sheet.getRange(targetRow, 1, 1, lastColumn).getValues()[0];

        const orderedValues = [];

        for (let i = 0; i < headerRow.length; i++) {
            const header = headerRow[i];
            if (!ignoredHeaders.includes(header)) {
                orderedValues.push([header, referenceRow[i]]);
            }
        }

        return orderedValues;
    }
};