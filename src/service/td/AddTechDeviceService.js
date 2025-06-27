const AddTechDeviceService = {
    /**
     * Inserts rows from CRUD into result sheet using filtered header-value pairs.
     * @param {number[]} selectedRows
     * @param {{
     *   baseRow: number,
     *   headerRow: number,
     *   startCol: number,
     *   maxOffset: number,
     *   calcSheetName: string,
     *   resultSheetName: string,
     *   ignoredHeaders: string[]
     * }} config
     */
    addTechDevices(selectedRows, config) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const calcSheet = ss.getSheetByName(config.calcSheetName);
        const resultSheet = ss.getSheetByName(config.resultSheetName);

        let nextInsertRow = resultSheet.getLastRow() + 1;

        selectedRows.forEach(crudRow => {
            Logger.log(`🔄 Processing CRUD row ${crudRow} → target insert row ${nextInsertRow}`);

            // 1. Get key-value pairs
            const orderedPairs = DataFetchUtil.getFilteredHeaderValuePairsByRow(
                calcSheet,
                crudRow,
                config.ignoredHeaders,
                config.headerRow
            );

            Logger.log(`📄 Extracted pairs from CRUD row ${crudRow}:\n` +
                orderedPairs.map(([k, v]) => `  ${k}: ${v}`).join('\n'));

            // 2. Write to result sheet
            DataFetchUtil.updateCrudRowByPairs({
                sheet: resultSheet,
                targetRow: nextInsertRow,
                headerRowIndex: config.headerRow,
                startCol: config.startCol,
                orderedPairs
            });

            Logger.log(`✅ Inserted into result sheet at row ${nextInsertRow}`);
            nextInsertRow++;
        });

        Logger.log(`🏁 addTechDevices finished. Total rows inserted: ${selectedRows.length}`);
    }
};