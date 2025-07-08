const UpdateCatalogService = {
    updateRows(rowsAbs, cfg) {
        const ss     = SpreadsheetApp.getActiveSpreadsheet();
        const ui     = SpreadsheetApp.getUi();
        const crud   = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        Logger.log('⚙️ UPDATE rowsAbs=%s cfg=%s', rowsAbs, JSON.stringify(cfg));

        let updated = 0;
        Logger.log('DEBUG rowsAbs contents: %s', JSON.stringify(rowsAbs));
        rowsAbs.forEach(crudRow => {
            if (!Number.isInteger(crudRow) || crudRow < 1) {
                Logger.log(`❌ Invalid crudRow=${crudRow}, skipping`);
                return;
            }
            const rawKey = crud
                .getRange(crudRow, cfg.editCol)
                .getValue();
            const key = (rawKey != null ? rawKey.toString().trim() : '');
            Logger.log('➡️ CRUD row %d, editCol %d → key="%s"', crudRow, cfg.editCol, key);
            if (!key) return;

            // Сканируем всю колонку ключей RESULT (C)
            const lastRow = result.getLastRow();
            const allKeys = result
                .getRange(cfg.headerRow + 1, cfg.sourceKeyCol, lastRow - cfg.headerRow, 1)
                .getValues().flat()
                .map(v => (v != null ? v.toString().trim() : ''));
            Logger.log('🔍 RESULT keys: %s', allKeys);

            const idx = allKeys.indexOf(key);
            Logger.log('🔎 Found idx=%s', idx);
            if (idx < 0) {
                Logger.log(`   ❌ Key "${key}" not found.`);
                return;
            }

            const destRow = cfg.headerRow + 1 + idx;
            Logger.log('   ✏️ Updating RESULT row %d', destRow);

            // Делаем копию столбцов F…последний
            const firstCol = cfg.editCol;
            const lastCol  = crud.getLastColumn();
            const width    = lastCol - firstCol + 1;
            const vals     = crud.getRange(crudRow, firstCol, 1, width).getValues();

            result
                .getRange(destRow, firstCol, 1, width)
                .setValues(vals);

            updated++;
            Logger.log('   ✔️ Updated %d', destRow);
        });

        ui.alert(`✅ Оновлено ${updated} рядків.`, ui.ButtonSet.OK);
        CatalogLog(
            OperationType.UPDATE,
            updated ? StatusType.SUCCESS : StatusType.SKIPPED,
            `Updated ${updated}`
        );
    }
};