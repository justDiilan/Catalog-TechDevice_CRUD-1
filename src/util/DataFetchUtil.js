const DataFetchUtil = {
    /**
     * Автоматично додає індекси до повторюваних заголовків для підтримки CRUD-структури з блоками.
     * Наприклад, "Сенсор (тип)" → "Сенсор (тип) 1", "Сенсор (тип) 2", ...
     * @param {Array<Array<string>>} orderedPairs
     * @returns {Array<Array<string>>}
     */
    normalizeSensorHeaders(orderedPairs) {
        const counterMap = {};
        const result = [];

        Logger.log("🔧 Running normalizeSensorHeaders...");

        for (const [header, value] of orderedPairs) {
            const needsIndexing = [
                "Сенсор (тип)", "Маска", "Результат", "Заповнити при наслідуванні",
                "Не можна перевизначити при наслідуванні", "Дискретний", "Знак перед",
                "A / D в назві", "Маска технічна", "ТЕХ Знак перед", "Що вимірюємо",
                "Формула речовинин яку вимірюємо", "спрощена назва",
                "Міжнаролдне позначення одиниці виміру", "Міжнародна назва одиинці виміру українськаою"
            ];

            if (needsIndexing.includes(header)) {
                counterMap[header] = (counterMap[header] || 0) + 1;
                const indexedHeader = `${header} ${counterMap[header]}`;
                Logger.log(`🔁 Renaming header '${header}' → '${indexedHeader}'`);
                result.push([indexedHeader, value]);
            } else {
                result.push([header, value]);
            }
        }

        Logger.log("✅ Finished normalizeSensorHeaders.");
        return result;
    },

    updateCrudRowByPairs({sheet, targetRow, headerRowIndex, startCol, orderedPairs}) {
        const lastColumn = sheet.getLastColumn();
        const headers = sheet.getRange(headerRowIndex, startCol, 1, lastColumn - startCol + 1).getValues()[0];

        Logger.log(`🔁 Starting updateCrudRowByPairs for row ${targetRow}`);
        Logger.log(`📥 Headers in CRUD sheet (from col ${startCol}): [\n  ${headers.join(',\n  ')}\n]`);
        Logger.log(`📦 Ordered pairs to write: ${orderedPairs.length}`);

        const normalizedPairs = this.normalizeSensorHeaders(orderedPairs);

        const preview = normalizedPairs.map(([h, v]) => `  ${h}: ${v}`).join('\n');
        Logger.log(`📄 Normalized Key-Value Pairs:\n${preview}`);

        let writtenCount = 0;

        for (const [header, value] of normalizedPairs) {
            const foundIndex = headers.findIndex(h => h.trim() === header.trim());

            if (foundIndex === -1) {
                Logger.log(`❌ Header '${header}' not found — skipping.`);
                continue;
            }

            const col = startCol + foundIndex;
            Logger.log(`➡️ Writing '${value}' to row ${targetRow}, col ${col} (header: '${header}')`);
            sheet.getRange(targetRow, col).setValue(value);
            writtenCount++;
        }

        Logger.log(`✅ Finished writing. Total written: ${writtenCount}/${normalizedPairs.length}`);
    },

    /**
     * Retrieves filtered key-value pairs from {@link targetRow} by matching the headers from a given {@link headersRowNumber},
     * excluding the headers provided in the {@link ignoredHeaders} array.
     *
     * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet The active sheet from which the data is being retrieved.
     * @param {number} targetRow The row number containing the values to be retrieved.
     * @param {Array<string>} ignoredHeaders An array of header names to be excluded from the result.
     * @param {number} [headersRowNumber=5] The row index of the headers (default is 5, but can be set to any row).
     * @returns {Array<Array<string>>} An array of key-value pairs where each pair consists of a header and its corresponding value.
     */
    getFilteredHeaderValuePairsByRow(sheet, targetRow, ignoredHeaders = [], headersRowNumber = 5) {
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
