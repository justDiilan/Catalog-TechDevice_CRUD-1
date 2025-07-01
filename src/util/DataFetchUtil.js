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

        // Масив сенсорних заголовків
        const sensorKeys = [
            "Сенсор (тип)", "Маска", "Результат",
            "Що вимірюємо", "Формула речовин", "спрощена назва",
            "Міжнаролдне позначення одиниці виміру", "Міжнародна назва одиниці виміру"
        ];

        // Поля, що йдуть безпосередньо після сенсора
        const sensorDetailKeys = [
            "Що вимірюємо", "Формула речовин", "спрощена назва",
            "Міжнаролдне позначення одиниці виміру", "Міжнародна назва одиниці виміру українською"
        ];

        for (const [header, value] of orderedPairs) {
            let foundIndex = -1;
            let searchStart = currentSearchIndex;

            // Спочатку шукаємо заголовок у залишкових значеннях
            for (let i = searchStart; i < headers.length; i++) {
                if (headers[i].trim() === header.trim()) {
                    foundIndex = i;
                    break;
                }
            }

            // Якщо не знайдено в залишкових значеннях, шукаємо з початку до вже знайденого індексу
            if (foundIndex === -1) {
                Logger.log(`❌ Header '${header}' not found after index ${currentSearchIndex} — searching from the start.`);
                // Пошук з початку таблиці до поточного індексу
                for (let i = 0; i < currentSearchIndex; i++) {
                    if (headers[i].trim() === header.trim()) {
                        foundIndex = i;
                        break;
                    }
                }
            }

            // Якщо заголовок не знайдений, пропускаємо
            if (foundIndex === -1) {
                Logger.log(`❌ Header '${header}' still not found — skipping.`);
                continue;
            }

            // Якщо це сенсори, то додаємо додаткову перевірку для інших характеристик сенсора
            if (sensorKeys.includes(header)) {
                const col = startCol + foundIndex;
                sheet.getRange(targetRow, col).setValue(value);
                writtenCount++;

                // Записуємо додаткові значення сенсора (після основного сенсора)
                let sensorDetailIndex = foundIndex + 1; // Інкрементуємо на 1, щоб записати в наступні колонки
                for (const detailKey of sensorDetailKeys) {
                    const detailValue = orderedPairs.find(pair => pair[0] === detailKey)?.[1];
                    if (detailValue) {
                        const colDetail = startCol + sensorDetailIndex;
                        sheet.getRange(targetRow, colDetail).setValue(detailValue);
                        sensorDetailIndex++;
                    }
                }

                currentSearchIndex = foundIndex + 1; // Переходимо до наступного індексу для наступного пошуку
            } else {
                // Для інших значень використовуємо стандартний пошук
                const col = startCol + foundIndex;
                sheet.getRange(targetRow, col).setValue(value);
                writtenCount++;
                currentSearchIndex = foundIndex + 1; // Переходимо до наступного індексу для наступного пошуку
            }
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