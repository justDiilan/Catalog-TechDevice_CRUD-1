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

        Logger.log('▶▶ updateRows START, cfg=%s', JSON.stringify(cfg));

        // вычисляем абсолютные номера строк из cfg.keyRows, например "1005:1009"
        const [startRow] = cfg.keyRows.split(':').map(Number);
        const rows = selectedRows.map(r => r < startRow ? startRow + r - 1 : r);

        // читаем и логируем заголовки
        const crudHdrsRaw   = crud.getRange(cfg.headerRow, 1, 1, crud.getLastColumn()).getValues()[0];
        const resultHdrsRaw = result.getRange(cfg.headerRow, 1, 1, result.getLastColumn()).getValues()[0];
        Logger.log('▶▶ CRUD headers: %s', crudHdrsRaw.map(h=>h.toString().trim()).join(' | '));
        Logger.log('▶▶ RESULT headers: %s', resultHdrsRaw.map(h=>h.toString().trim()).join(' | '));

        // нормализуем заголовки
        const crudHdrsLower   = crudHdrsRaw.map(h => h.toString().trim().toLowerCase());
        const resultHdrsLower = resultHdrsRaw.map(h => h.toString().trim().toLowerCase());

        // ищем «Артикул» динамически по cfg.editCol
        const keyHeader       = crudHdrsRaw[cfg.editCol - 1].toString().trim();
        const keyHeaderLower  = keyHeader.toLowerCase();
        const keyColInResult  = resultHdrsLower.indexOf(keyHeaderLower) + 1;
        if (keyColInResult === 0) {
            throw new Error(
                `Не найден заголовок "${keyHeader}" в листе "${cfg.resultSheetName}". ` +
                `Доступные: ${JSON.stringify(resultHdrsRaw.map(h=>h.toString().trim()))}`
            );
        }

        let updated = 0;
        try {
            rows.forEach(r => {
                // читаем и нормализуем ключ
                const rawKey = crud.getRange(r, cfg.editCol).getValue();
                const key    = rawKey != null ? rawKey.toString().trim() : '';
                Logger.log('▶▶ row=%s, rawKey="%s", normalized key="%s"', r, rawKey, key);
                if (!key) return;

                // собираем все ключи из result
                const allKeys = result
                    .getRange(cfg.headerRow + 1, keyColInResult,
                        result.getLastRow() - cfg.headerRow, 1)
                    .getValues()
                    .flat()
                    .map(v => v != null ? v.toString().trim() : '');
                Logger.log('▶▶ first RESULT keys: %s…', allKeys.slice(0,5).join(', '));

                const idx = allKeys.indexOf(key);
                if (idx < 0) return;
                const destRow = cfg.headerRow + 1 + idx;
                Logger.log('▶▶ matched key at RESULT row=%s', destRow);

                // очищаем строку
                result.getRange(destRow, 1, 1, result.getLastColumn()).clearContent();

                // копируем все колонки по заголовкам
                crudHdrsLower.forEach((hdrLower, i) => {
                    if (cfg.ignoredHeaders.map(h => h.toLowerCase()).includes(hdrLower)) return;
                    const destCol = resultHdrsLower.indexOf(hdrLower) + 1;
                    if (destCol > 0) {
                        const value = crud.getRange(r, i + 1).getValue();
                        result.getRange(destRow, destCol).setValue(value);
                    }
                });

                updated++;
            });

            Logger.log('▶▶ total updated=%s', updated);
            ui.alert(`✅ Оновлено ${updated} рядків.`);
            CatalogLog(
                OperationType.UPDATE,
                updated ? StatusType.SUCCESS : StatusType.SKIPPED,
                `Updated ${updated}`
            );
        } catch (e) {
            ui.alert(`❌ Помилка: ${e.message}`);
            CatalogLog(OperationType.UPDATE, StatusType.ERROR, `Error: ${e.message}`);
            throw e;
        }
    }
};