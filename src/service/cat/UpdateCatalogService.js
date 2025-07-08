const UpdateCatalogService = {
    /**
     * @param {number[]} selectedRows
     * @param {object} cfg
     */
    updateRows(selectedRows, cfg) {
        const ss   = SpreadsheetApp.getActiveSpreadsheet();
        const ui   = SpreadsheetApp.getUi();
        const crud = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        // вычисляем абсолютные номера строк из cfg.keyRows, например "1005:1009"
        const [startRow, endRow] = cfg.keyRows.split(':').map(Number);
        const rows = selectedRows.map(r => r < startRow ? startRow + r - 1 : r);

        // один раз читаем заголовки и данные
        const crudHdrs = crud
            .getRange(cfg.headerRow, 1, 1, crud.getLastColumn())
            .getValues()[0]
            .map(h => h.toString().trim());
        const resultHdrs = result
            .getRange(cfg.headerRow, 1, 1, result.getLastColumn())
            .getValues()[0]
            .map(h => h.toString().trim());

        let updated = 0;

        try {
            rows.forEach(r => {
                const key = crud.getRange(r, cfg.editCol).getValue().toString().trim();
                if (!key) return;

                // ищем строку с этим ключом в result (под шапкой)
                const allKeys = result
                    .getRange(cfg.headerRow + 1, cfg.editCol, result.getLastRow() - cfg.headerRow, 1)
                    .getValues()
                    .flat()
                    .map(v => v.toString().trim());
                const idx = allKeys.indexOf(key);
                if (idx < 0) return;

                const destRow = cfg.headerRow + 1 + idx;

                // очищаем строку целиком
                result.getRange(destRow, 1, 1, result.getLastColumn()).clearContent();

                // пробегаем по каждому заголовку и копируем только нужные колонки
                crudHdrs.forEach((hdr, i) => {
                    if (cfg.ignoredHeaders.includes(hdr)) return;
                    const j = resultHdrs.indexOf(hdr);
                    if (j > -1) {
                        const value = crud.getRange(r, i + 1).getValue();
                        result.getRange(destRow, j + 1).setValue(value);
                    }
                });

                updated++;
            });

            ui.alert(`✅ Оновлено ${updated} рядків.`);
            CatalogLog(OperationType.UPDATE,
                updated ? StatusType.SUCCESS : StatusType.SKIPPED,
                `Updated ${updated}`);
        } catch (e) {
            ui.alert(`❌ Помилка: ${e.message}`);
            CatalogLog(OperationType.UPDATE, StatusType.ERROR, `Error: ${e.message}`);
            throw e;
        }
    }
};