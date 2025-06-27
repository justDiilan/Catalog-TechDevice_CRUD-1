const AddTechDeviceService = {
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
                const startCol = columnLetterToNumber('O');
                Logger.log(`Column 'O' number is: ${startCol}`);
                console.log("Before clearPreviousFormatting, startCol = " + startCol);
                clearPreviousFormatting(calcSheet, selectedRows, startCol);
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
        }
    }
;