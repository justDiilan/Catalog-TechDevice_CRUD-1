const DataFetchUtil = {
    updateCrudRowByPairs({sheet, targetRow, headerRowIndex, startCol, orderedPairs}) {
        const lastColumn = sheet.getLastColumn();
        const headers = sheet.getRange(headerRowIndex, startCol, 1, lastColumn - startCol + 1).getValues()[0];

        const headerIndexes = headers.map((header, index) => ({ header: header.trim(), index }));

        let writtenCount = 0;
        let currentSearchIndex = 0;

        const headerOccurrences = {};

        // Проходимо по orderedPairs (ключ-значення)
        for (const [key, value] of orderedPairs) {
            let foundIndex = -1;

            // Шукаємо всі повтори заголовка у таблиці
            let matchingIndexes = [];
            for (let i = currentSearchIndex; i < headerIndexes.length; i++) {
                const { header, index } = headerIndexes[i];
                if (header === key.trim()) {
                    matchingIndexes.push(index);
                }
            }

            // Якщо знайшли повторювані заголовки
            if (matchingIndexes.length > 0) {
                for (const index of matchingIndexes) {
                    // Якщо для цього заголовка вже було записано значення
                    if (!headerOccurrences[key]) {
                        headerOccurrences[key] = 0;
                    }

                    // Якщо це перше значення для цього заголовка, записуємо його
                    if (headerOccurrences[key] < matchingIndexes.length) {
                        sheet.getRange(targetRow, startCol + index).setValue(value);
                        writtenCount++;

                        // Збільшуємо лічильник для цього заголовка
                        headerOccurrences[key]++;
                    }
                }

                // Оновлюємо currentSearchIndex після запису всіх значень
                currentSearchIndex = matchingIndexes[matchingIndexes.length - 1] + 1;
            }
        }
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