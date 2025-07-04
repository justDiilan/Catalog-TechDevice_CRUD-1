const UpdateCatalogService = {
    /**
     * @param {number[]} selectedRows
     * @param {object} cfg
     */
    updateRows(selectedRows, cfg) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();
        const crud   = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        // вычисляем абсолютные строки
        const [startRow,endRow] = cfg.keyRows.split(':').map(Number);
        const rows = selectedRows.map(r => r<startRow? startRow+r-1: r);

        let updated = 0;
        try {
            rows.forEach(r => {
                const key = crud.getRange(r, cfg.editCol).getValue().toString().trim();
                if (!key) return;
                // находим строку в result
                const vals = result.getRange(cfg.headerRow+1, 1, result.getLastRow()-cfg.headerRow,1).getValues().flat();
                const idx = vals.indexOf(key);
                if (idx<0) return;
                const dest = cfg.headerRow+1+idx;
                // очищаем
                result.getRange(dest, 1,1,result.getLastColumn()).clearContent();
                // готовим пары
                const hdrs = crud.getRange(cfg.headerRow,1,1,crud.getLastColumn()).getValues()[0].map(h=>h.trim());
                const data = crud.getRange(r,1,1,crud.getLastColumn()).getValues()[0];
                hdrs.forEach((h,i)=>{
                    if (cfg.ignoredHeaders.includes(h)) return;
                    const j = result.getRange(cfg.headerRow,1,1,result.getLastColumn()).getValues()[0].map(x=>x.trim()).indexOf(h);
                    if (j>-1) result.getRange(dest,j+1).setValue(data[i]);
                });
                updated++;
            });

            const msg = `Updated ${updated}`;
            ui.alert(`✅ Оновлено ${updated} рядків.`);
            CatalogLog(OperationType.UPDATE,
                updated?StatusType.SUCCESS:StatusType.SKIPPED,
                msg);
        } catch (e) {
            const msg = `Error: ${e.message}`;
            ui.alert(`❌ Помилка: ${e.message}`);
            CatalogLog(OperationType.UPDATE, StatusType.ERROR, msg);
            throw e;
        }
    }
};
