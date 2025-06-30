const AddTechDeviceService = {
    /**
     * Adds rows from CRUD into result sheet, skipping duplicates by key.
     * @param {number[]} selectedRows
     * @param {{
     *   baseRow: number,
     *   headerRow: number,
     *   startCol: number,
     *   maxOffset: number,
     *   calcSheetName: string,
     *   resultSheetName: string,
     *   ignoredHeaders: string[],
     *   editCol: number,         // K in CRUD (where key lives)
     *   sourceKeyCol: number     // E in Д пристроїв (where keys are stored)
     * }} config
     * @returns {{added: string[], skipped: string[]}}
     */
    addTechDevices(selectedRows, config) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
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

            const orderedPairs = DataFetchUtil.getFilteredHeaderValuePairsByRow(
                calcSheet,
                crudRow,
                config.ignoredHeaders,
                config.headerRow
            );

            Logger.log(`➕ Adding device with key '${key}' from CRUD row ${crudRow} → result row ${nextInsertRow}`);
            Logger.log("📄 Key-Value Pairs:\n" + orderedPairs.map(([h, v]) => `  ${h}: ${v}`).join("\n"));

            DataFetchUtil.updateCrudRowByPairs({
                sheet: resultSheet,
                targetRow: nextInsertRow,
                headerRowIndex: config.headerRow,
                startCol: config.startCol,
                orderedPairs
            });

            added.push(key);
            nextInsertRow++;
        });

        Logger.log(`🏁 Finished addTechDevices: Added ${added.length}, Skipped ${skipped.length}`);
        return {added, skipped};
    }
};