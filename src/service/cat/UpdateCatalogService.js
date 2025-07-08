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

        // 1) вычисляем absolute rows
        const [startRow] = cfg.keyRows.split(':').map(Number);
        const rows = selectedRows.map(r => r < startRow ? startRow + r - 1 : r);

        // 2) читаем сырые заголовки
        const crudHdrsRaw = crud
            .getRange(cfg.headerRow, 1, 1, crud.getLastColumn())
            .getValues()[0];
        const resultHdrsRaw = result
            .getRange(cfg.headerRow, 1, 1, result.getLastColumn())
            .getValues()[0];

        // 3) нормализуем (trim + toLowerCase)
        const crudHdrs = crudHdrsRaw.map(h => h.toString().trim());
        const crudHdrsLower = crudHdrs.map(h => h.toLowerCase());
        const resultHdrs = resultHdrsRaw.map(h => h.toString().trim());
        const resultHdrsLower = resultHdrs.map(h => h.toLowerCase());

        // 4) находим имя ключевого заголовка и его колонку в result
        const keyHeader = crudHdrs[cfg.editCol - 1];
        const keyHeaderLower = keyHeader.toLowerCase();
        const keyColInResult = resultHdrsLower.indexOf(keyHeaderLower) + 1;
        if (keyColInResult === 0) {
            throw new Error(
                `Не нашёл заголовок "${keyHeader}" (норм: "${keyHeaderLower}") ` +
                `в строке ${cfg.headerRow} листа "${cfg.resultSheetName}". ` +
                `Доступные: ${JSON.stringify(resultHdrs)}`
            );
        }

        let updated = 0;
        try {
            rows.forEach(r => {
                // 5) читаем ключ из CRUD-листа и нормализуем
                const rawKey = crud.getRange(r, cfg.editCol).getValue();
                const key = rawKey != null ? rawKey.toString().trim() : '';
                if (!key) return;

                // 6) берём все ключи из листа result
                const allKeys = result
                    .getRange(cfg.headerRow + 1, keyColInResult,
                        result.getLastRow() - cfg.headerRow, 1)
                    .getValues()
                    .flat()
                    .map(v => v != null ? v.toString().trim() : '');

                const idx = allKeys.indexOf(key);
                if (idx < 0) return;
                const destRow = cfg.headerRow + 1 + idx;

                // 7) очищаем строку
                result.getRange(destRow, 1, 1, result.getLastColumn()).clearContent();

                // 8) копируем колонки по заголовкам
                crudHdrsLower.forEach((hdrLower, i) => {
                    if (cfg.ignoredHeaders
                        .map(h=>h.toLowerCase())
                        .includes(hdrLower)) return;
                    const destCol = resultHdrsLower.indexOf(hdrLower) + 1;
                    if (destCol > 0) {
                        const value = crud.getRange(r, i + 1).getValue();
                        result.getRange(destRow, destCol).setValue(value);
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
