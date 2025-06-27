const AddTechDeviceService = {
    /**
     * Adds tech devices from CRUD to result sheet.
     * @param {number[]} selectedRows — absolute row indices, e.g. [274, 275]
     * @param {{
     *   baseRow: number,
     *   headerRow: number,
     *   calcSheetName: string,
     *   resultSheetName: string,
     *   maxOffset: number
     * }} config — parameters from the controller
     */
    addTechDevices(selectedRows, config) {
        const TECH_DEVICE_COL_NAME = "Пристрій технічний";

        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        const calcSheet = ss.getSheetByName(config.calcSheetName);
        const resultSheet = ss.getSheetByName(config.resultSheetName);

        if (!calcSheet || !resultSheet) {
            Logger.log("❌ Sheet not found: calcSheet = %s, resultSheet = %s", !!calcSheet, !!resultSheet);
            ui.alert("Error: One or more sheets were not found.");
            return;
        }

        const calcLastCol = calcSheet.getLastColumn();
        const resultLastCol = resultSheet.getLastColumn();
        Logger.log("calcSheet.getLastColumn() = %s, resultSheet.getLastColumn() = %s", calcLastCol, resultLastCol);

        if (resultLastCol < 1) {
            Logger.log("❌ resultSheet has no headers.");
            ui.alert("The result sheet 'Д пристроїв' has no headers.");
            return;
        }

        const calcHeaders = calcSheet.getRange(config.headerRow, 1, 1, calcLastCol).getValues()[0].map(h => h.trim());
        const resultHeaders = resultSheet.getRange(config.headerRow, 1, 1, resultLastCol).getValues()[0].map(h => h.trim());

        Logger.log("✅ calcHeaders: %s", calcHeaders.join(", "));
        Logger.log("✅ resultHeaders: %s", resultHeaders.join(", "));


        const idColResult = resultHeaders.indexOf(TECH_DEVICE_COL_NAME);
        if (idColResult === -1) {
            Logger.log("❌ Column '%s' not found in resultHeaders.", TECH_DEVICE_COL_NAME);
            ui.alert(`Column '${TECH_DEVICE_COL_NAME}' was not found in result sheet.`);
            return;
        }

        const existingNames = new Set(
            resultSheet
                .getRange(config.headerRow + 1, idColResult + 1, resultSheet.getLastRow() - config.headerRow)
                .getValues()
                .flat()
                .filter(Boolean)
        );
        Logger.log("Existing device names in resultSheet: %s", existingNames.size);

        // ✅ Validation based on column C
        const validationRange = `C${config.baseRow}:C${config.baseRow + config.maxOffset - 1}`;
        const validationValues = calcSheet.getRange(validationRange).getValues().flat();
        Logger.log("Validation values from %s: %s", validationRange, validationValues.join(", "));

        const invalidIndices = selectedRows.filter(row => {
            const rel = row - config.baseRow;
            return validationValues[rel] === false;
        });

        if (invalidIndices.length) {
            Logger.log("❌ Found %s invalid rows: %s", invalidIndices.length, invalidIndices.join(", "));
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
            Logger.log("🧹 Clearing formatting from column 'O' (index %s) for rows: %s", startCol, selectedRows.join(", "));
            clearPreviousFormatting(calcSheet, selectedRows, startCol);
        }

        // ✅ Data processing
        const rowsToAdd = [];
        let skippedCount = 0;

        for (const row of selectedRows) {
            const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
            const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

            Logger.log("Processing row %s: deviceName = '%s'", row, deviceName);

            if (existingNames.has(deviceName)) {
                Logger.log("⏭️ Skipped (already exists): %s", deviceName);
                skippedCount++;
                continue;
            }

            const newRow = buildMappedRow(rowData, calcHeaders, resultHeaders);
            rowsToAdd.push(newRow);
        }

        if (!rowsToAdd.length) {
            Logger.log("⚠️ All rows were skipped. No new devices to add.");
            ui.alert("All rows were skipped: already exist or out of allowed range.");
            return;
        }

        const insertStartRow = resultSheet.getLastRow() + 1;
        Logger.log("✅ Adding %s row(s) to resultSheet starting at row %s", rowsToAdd.length, insertStartRow);
        resultSheet.getRange(insertStartRow, 1, rowsToAdd.length, resultHeaders.length).setValues(rowsToAdd);

        Logger.log("✅ Successfully added %s row(s). Skipped: %s", rowsToAdd.length, skippedCount);
        ui.alert(`✅ Added ${rowsToAdd.length} row(s). Skipped ${skippedCount}.`);
    }
};