const TechDeviceService = {
        /**
         * Adds tech devices from CRUD to result sheet.
         * @param {number[]} selectedRows — абсолютні індекси рядків, напр. [274, 275]
         * @param {{
         *   baseRow: number,
         *   headerRow: number,
         *   calcSheetName: string,
         *   resultSheetName: string,
         *   maxOffset: number
         * }} config — параметри, передані з контролера
         */
        addTechDevices(selectedRows, config) {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            const ui = SpreadsheetApp.getUi();

            const calcSheet = ss.getSheetByName(config.calcSheetName);
            const resultSheet = ss.getSheetByName(config.resultSheetName);

            const calcHeaders = calcSheet
                .getRange(config.headerRow, 1, 1, calcSheet.getLastColumn())
                .getValues()[0].map(h => h.trim());
            const resultHeaders = resultSheet
                .getRange(config.headerRow, 1, 1, resultSheet.getLastColumn())
                .getValues()[0].map(h => h.trim());

            const idColResult = resultHeaders.indexOf("Чернетка назва тех пристрій");
            const existingNames = new Set(
                resultSheet
                    .getRange(config.headerRow + 1, idColResult + 1, resultSheet.getLastRow() - config.headerRow)
                    .getValues()
                    .flat()
                    .filter(Boolean)
            );

            // ✅ Валідація по колонці C
            const validationValues = calcSheet
                .getRange(`C${config.baseRow}:C${config.baseRow + config.maxOffset - 1}`)
                .getValues()
                .flat();

            const invalidIndices = selectedRows.filter(row => {
                const rel = row - config.baseRow;
                return validationValues[rel] === false;
            });

            if (invalidIndices.length) {
                highlightValidationErrors(calcSheet, invalidIndices);
                invalidIndices.forEach(idx => highlightHeaderPairErrors(calcSheet, idx));
                ui.alert(
                    "❌ Validation error!",
                    "Some of the selected rows contain invalid data. Please fix and retry.",
                    ui.ButtonSet.OK
                );
                return;
            } else {
                clearPreviousFormatting(calcSheet, selectedRows); // очищення O:IM
            }

            // ✅ Додавання даних
            const rowsToAdd = [];
            let skippedCount = 0;

            for (const row of selectedRows) {
                const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
                const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

                if (existingNames.has(deviceName)) {
                    skippedCount++;
                    continue;
                }

                const newRow = buildMappedRow(rowData, calcHeaders, resultHeaders);
                rowsToAdd.push(newRow);
            }

            if (!rowsToAdd.length) {
                ui.alert("Усі рядки були пропущені: або поза діапазоном, або вже існують у 'Д пристроїв'.");
                return;
            }

            const insertStartRow = resultSheet.getLastRow() + 1;
            resultSheet.getRange(insertStartRow, 1, rowsToAdd.length, resultHeaders.length).setValues(rowsToAdd);

            ui.alert(`✅ Додано ${rowsToAdd.length} рядків. Пропущено ${skippedCount}.`);
        },

        getSourceDataByKey({inputValue, config}) {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            const sourceSheet = ss.getSheetByName(config.resultSheetName);

            const sourceHeaders = sourceSheet.getRange(config.headerRow, 1, 1, sourceSheet.getLastColumn()).getValues()[0];
            const idColIndex = sourceHeaders.indexOf("Чернетка назва тех пристрій");
            if (idColIndex === -1) {
                SpreadsheetApp.getUi().alert("Колонку 'Чернетка назва тех пристрій' не знайдено в '" + config.resultSheetName + "'.");
                return null;
            }

            const sourceData = sourceSheet.getRange(1, idColIndex + 1, sourceSheet.getLastRow()).getValues();

            const foundRowIndex = sourceData.findIndex(row => (row[0] || "").toString().trim() === inputValue);

            if (foundRowIndex === -1) return null;

            // повертаємо повний рядок із джерела
            return sourceSheet.getRange(foundRowIndex + 1, 1, 1, sourceSheet.getLastColumn()).getValues()[0];
        },

        updateCrudRowFromSourceRow({sourceRow, sheet, row, config}) {
            const targetHeaders = sheet
                .getRange(config.headerRow, config.startCol, 1, sheet.getLastColumn() - config.startCol + 1)
                .getValues()[0];

            const sourceSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.sourceSheetName);
            const sourceHeaders = sourceSheet.getRange(config.headerRow, 1, 1, sourceSheet.getLastColumn()).getValues()[0];

            const updatedValues = targetHeaders.map(h => {
                const idx = sourceHeaders.indexOf(h);
                return idx !== -1 ? sourceRow[idx] : "";
            });

            sheet.getRange(row, config.startCol, 1, updatedValues.length).setValues([updatedValues]);
        },

        updateTechDevices(selectedRows, config) {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            const calcSheet = ss.getSheetByName(config.calcSheetName);
            const resultSheet = ss.getSheetByName(config.resultSheetName);

            const headerRow = config.headerRow;
            const baseRow = config.baseRow;

            const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0];
            const calcHeaders = calcSheet.getRange(headerRow, 9, 1, calcSheet.getLastColumn() - 8).getValues()[0];

            const idColInResult = resultHeaders.indexOf("Чернетка назва тех пристрій");
            if (idColInResult === -1) {
                throw new Error("Колонку 'Чернетка назва тех пристрій' не знайдено в аркуші 'Д пристроїв'");
            }

            const resultData = resultSheet.getRange(headerRow + 1, 1, resultSheet.getLastRow() - headerRow, resultHeaders.length).getValues();

            const excludeHeaders = [
                "Всі сенсори Тести+валідація",
                "ТЕХ Результат Всі сенсори",
                "Дискретний",
                "Що вимірюємо",
                "Формула речовинин яку вимірюємо",
                "спрощена назва",
                "Міжнаролдне позначення одиниці виміру",
                "Міжнародна назва одиинці виміру українськаою"
            ];

            const dupHeaders = [
                "Маска",
                "Заповнити при наслідуванні",
                "Не можна перевизначити при наслідуванні"
            ];

            const collectIdx = (headers, header) =>
                headers.map((h, i) => h === header ? i : -1).filter(i => i !== -1);

            const idxMap = {};
            dupHeaders.forEach(h => {
                idxMap[`r_${h}`] = collectIdx(resultHeaders, h);
                idxMap[`c_${h}`] = collectIdx(calcHeaders, h);
            });

            let successCount = 0;

            for (const rowOffset of selectedRows) {
                const rowNum = baseRow + rowOffset - 1;
                const rowData = calcSheet.getRange(rowNum, 9, 1, calcHeaders.length).getValues()[0];
                const techId = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

                if (!techId) continue;

                const matchIdx = resultData.findIndex(r => (r[idColInResult] || "").toString().trim() === techId.toString().trim());
                if (matchIdx === -1) continue;

                const updateRow = new Array(resultHeaders.length).fill("");

                for (let i = 0; i < resultHeaders.length; i++) {
                    const header = resultHeaders[i];

                    if (excludeHeaders.includes(header)) {
                        updateRow[i] = "";
                        continue;
                    }

                    if (dupHeaders.includes(header)) {
                        const pos = idxMap[`r_${header}`].indexOf(i);
                        const srcIdx = idxMap[`c_${header}`][pos];
                        updateRow[i] = srcIdx !== undefined ? rowData[srcIdx] : "";
                        continue;
                    }

                    const srcIdx = calcHeaders.indexOf(header);
                    updateRow[i] = srcIdx !== -1 ? rowData[srcIdx] : "";
                }

                resultSheet.getRange(headerRow + 1 + matchIdx, 1, 1, updateRow.length).setValues([updateRow]);
                successCount++;
            }

            return {successCount};
        }
    }
;