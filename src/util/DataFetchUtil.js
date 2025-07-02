const DataFetchUtil = {
    updateCrudRowByPairs({sheet, targetRow, headerRowIndex, startCol, orderedPairs}) {
        const lastColumn = sheet.getLastColumn();
        const headers = sheet.getRange(headerRowIndex, startCol, 1, lastColumn - startCol + 1).getValues()[0];

        let currentSearchIndex = 0;
        let writtenCount = 0;

        // Масив для сенсора та його деталей
        const sensorDetailKeys = [
            "Що вимірюємо", "Формула речовини, яку вимірюємо", "спрощена назва",
            "Міжнаролдне позначення одиниці виміру", "Міжнародна назва одиниці виміру українською"
        ];

        for (const [header, value] of orderedPairs) {
            let foundIndex = -1;

            // Спочатку шукаємо заголовок у залишкових значеннях після currentSearchIndex
            for (let i = currentSearchIndex; i < headers.length; i++) {
                if (headers[i].trim() === header.trim()) {
                    foundIndex = i;
                    break;
                }
            }

            // Якщо не знайдено в залишкових значеннях, шукаємо з самого початку до вже знайденого індексу
            if (foundIndex === -1) {
                // Якщо не знайдено в залишку, шукаємо з самого початку до поточного індексу
                for (let i = 0; i < currentSearchIndex; i++) {
                    if (headers[i].trim() === header.trim()) {
                        foundIndex = i;
                        break;
                    }
                }
            }

            // Якщо заголовок не знайдений, пропускаємо
            if (foundIndex === -1) {
                continue; // Пропускаємо цей заголовок і переходимо до наступного
            }

            // Якщо це сенсор, то записуємо додаткові значення для сенсора
            const col = startCol + foundIndex;
            sheet.getRange(targetRow, col).setValue(value);
            writtenCount++;

            // Якщо сенсор, то додаткові значення записуються в наступні стовпці
            if (sensorDetailKeys.includes(header)) {
                let sensorDetailIndex = foundIndex + 1; // Додаємо +1 для наступної колонки
                for (const sensorDetailKey of sensorDetailKeys) {
                    // Знаходимо значення для кожного сенсора
                    const sensorDetailValue = orderedPairs.find(pair => pair[0] === sensorDetailKey)?.[1];
                    if (sensorDetailValue) {
                        const detailCol = startCol + sensorDetailIndex;
                        sheet.getRange(targetRow, detailCol).setValue(sensorDetailValue);
                        sensorDetailIndex++;
                    }
                }
            }

            // Оновлюємо currentSearchIndex після того, як знайдений заголовок
            currentSearchIndex = foundIndex + 1; // Переходимо до наступного індексу для наступного пошуку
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