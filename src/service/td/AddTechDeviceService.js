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

        const added = [];
        const skipped = [];

        let nextInsertRow = resultSheet.getLastRow() + 1;

        selectedRows.forEach(crudRow => {
            const key = calcSheet.getRange(crudRow, config.editCol).getValue().toString().trim();

            if (!key) {
                Logger.log(`⚠️ Empty key in CRUD row ${crudRow} — skipping.`);
                skipped.push(`(empty key at row ${crudRow})`);
                return;
            }

            const existingRow = DataSearchUtil.findRowByValueInColumn(resultSheet, key, config.sourceKeyCol);
            if (existingRow !== null) {
                Logger.log(`⏭️ Duplicate key '${key}' already exists at row ${existingRow} — skipping.`);
                skipped.push(key);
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