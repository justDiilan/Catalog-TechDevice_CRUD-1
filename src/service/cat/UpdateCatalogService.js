const UpdateCatalogService = {
    /**
     * @param {number[]} selectedRows
     * @param {object} cfg
     */
    updateRows(selectedRows, cfg) {
        const ss     = SpreadsheetApp.getActiveSpreadsheet();
        const ui     = SpreadsheetApp.getUi();
        const crud   = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        const [startRow] = cfg.keyRows.split(':').map(Number);
        const rows       = selectedRows.map(r =>
            r < startRow ? startRow + r - 1 : r
        );

        const crudHdrs = crud
            .getRange(cfg.headerRow, 1, 1, crud.getLastColumn())
            .getValues()[0].map(h => h.toString().trim());
        const resultHdrs = result
            .getRange(cfg.headerRow, 1, 1, result.getLastColumn())
            .getValues()[0].map(h => h.toString().trim());

        const keyHeader     = crudHdrs[cfg.editCol - 1];
        const keyColInResult= resultHdrs.indexOf(keyHeader) + 1;
        if (keyColInResult === 0) {
            throw new Error(
                `Не найден заголовок "${keyHeader}" в листе "${cfg.resultSheetName}".`
            );
        }

        let updated = 0;

        try {
            rows.forEach(r => {
                const rawKey = crud.getRange(r, cfg.editCol).getValue();
                const key    = rawKey != null ? rawKey.toString().trim() : '';
                if (!key) return;

                const allKeys = result
                    .getRange(cfg.headerRow + 1, keyColInResult, result.getLastRow() - cfg.headerRow, 1)
                    .getValues()
                    .flat()
                    .map(v => (v != null ? v.toString().trim() : ''));

                const idx = allKeys.indexOf(key);
                if (idx < 0) return;
                const destRow = cfg.headerRow + 1 + idx;

                const srcValues = crud
                    .getRange(r, 1, 1, crud.getLastColumn())
                    .getValues();

                result
                    .getRange(destRow, 1, 1, result.getLastColumn())
                    .clearContent();
                result
                    .getRange(destRow, 1, 1, srcValues[0].length)
                    .setValues(srcValues);

                updated++;
            });

            ui.alert(`✅ Оновлено ${updated} рядків.`);
            CatalogLog(
                OperationType.UPDATE,
                updated ? StatusType.SUCCESS : StatusType.SKIPPED,
                `Updated ${updated}`
            );
        } catch (e) {
            ui.alert(`❌ Помилка: ${e.message}`);
            CatalogLog(
                OperationType.UPDATE,
                StatusType.ERROR,
                `Error: ${e.message}`
            );
            throw e;
        }
    }
};