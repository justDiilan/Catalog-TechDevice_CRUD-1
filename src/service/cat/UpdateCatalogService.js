const UpdateCatalogService = {
    updateRows(selectedRows, cfg) {
        const ss     = SpreadsheetApp.getActiveSpreadsheet();
        const ui     = SpreadsheetApp.getUi();
        const crud   = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        Logger.log('⚙️ UPDATE rows %s with cfg=%s', selectedRows, JSON.stringify(cfg));

        // Преобразуем keyRows "1005:1009" → [1005,1009]
        const [startRow] = cfg.keyRows.split(':').map(Number);
        const rows = selectedRows.map(r => r < startRow ? startRow + r - 1 : r);
        Logger.log('🔢 Absolute rows: %s', rows);

        let updated = 0;
        try {
            rows.forEach(r => {
                const rawKey = crud.getRange(r, cfg.editCol).getValue();
                const key = rawKey != null ? rawKey.toString().trim() : '';
                Logger.log('➡️ CRUD row %d, editCol %d → key="%s"', r, cfg.editCol, key);
                if (!key) return;

                // Прямой поиск по колонке sourceKeyCol в result
                const allKeys = result
                    .getRange(cfg.headerRow+1, cfg.sourceKeyCol,
                        result.getLastRow()-cfg.headerRow, 1)
                    .getValues().flat()
                    .map(v => v != null ? v.toString().trim() : '');
                Logger.log('🔍 RESULT keys in col %d: %s', cfg.sourceKeyCol, allKeys);

                const idx = allKeys.indexOf(key);
                Logger.log('🔎 Found index = %s', idx);
                if (idx < 0) return;

                const destRow = cfg.headerRow + 1 + idx;
                Logger.log('✏️ Updating RESULT row %d', destRow);

                const src = crud.getRange(r, 1, 1, crud.getLastColumn()).getValues();
                result.getRange(destRow, 1, 1, result.getLastColumn()).clearContent();
                result.getRange(destRow, 1, 1, src[0].length).setValues(src);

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
            CatalogLog(OperationType.UPDATE,
                StatusType.ERROR,
                `Error: ${e.message}`);
            throw e;
        }
    }
};