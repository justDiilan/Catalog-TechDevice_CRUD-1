const UpdateCatalogService = {
    /**
     * Обновляет блок столбцов [startCol…end] из CRUD→КАТАЛОГ по ключу.
     * @param {number[]} selectedRows — относительные номера строк (1…N) в вашем CRUD-блоке
     * @param {object} cfg — конфиг из getEditCatalogConfig()
     */
    updateRows(selectedRows, cfg) {
        const ss     = SpreadsheetApp.getActiveSpreadsheet();
        const ui     = SpreadsheetApp.getUi();
        const crud   = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        Logger.log('⚙️ UPDATE rows %s with cfg=%s', selectedRows, JSON.stringify(cfg));

        // 1) Диапазон строк, где ищем ключ в RESULT: e.g. "1005:1009"
        const [startRow, endRow] = cfg.keyRows.split(':').map(Number);
        const numRows = endRow - startRow + 1;

        let updated = 0;
        try {
            selectedRows.forEach(rel => {
                // абсолютная строка CRUD:
                const crudRow = rel < startRow ? startRow + rel - 1 : rel;
                // читаем ключ из CRUD (колонка editCol, F=6)
                const rawKey = crud.getRange(crudRow, cfg.editCol).getValue();
                const key    = rawKey != null ? rawKey.toString().trim() : '';
                Logger.log('➡️ CRUD row %d col %d → key="%s"', crudRow, cfg.editCol, key);
                if (!key) return;

                // 2) Читаем те же key-ячейки в RESULT (колонка sourceKeyCol, C=3)
                const allKeys = result
                    .getRange(startRow, cfg.sourceKeyCol, numRows, 1)
                    .getValues().flat().map(v => String(v||'').trim());
                const idx = allKeys.indexOf(key);
                Logger.log('   🔎 keyIndex in RESULT block = %s', idx);
                if (idx < 0) {
                    Logger.log(`   ❌ Key "${key}" not found in RESULT rows ${startRow}–${endRow}`);
                    return;
                }
                const destRow = startRow + idx;
                Logger.log('   ✏️ Will update RESULT row %d', destRow);

                // 3) Определяем, сколько столбцов копировать: от cfg.startCol до конца CRUD
                const lastColCRUD = crud.getLastColumn();
                const width       = lastColCRUD - cfg.startCol + 1;
                Logger.log('   📐 Copying columns %d…%d (width=%d)', cfg.startCol, lastColCRUD, width);

                // 4) Копируем данные из этого блока
                const blockValues = crud
                    .getRange(crudRow, cfg.startCol, 1, width)
                    .getValues();
                result
                    .getRange(destRow, cfg.startCol, 1, width)
                    .setValues(blockValues);

                updated++;
                Logger.log('   ✔️ Updated RESULT row %d', destRow);
            });

            ui.alert(`✅ Оновлено ${updated} рядків.`, ui.ButtonSet.OK);
            CatalogLog(
                OperationType.UPDATE,
                updated ? StatusType.SUCCESS : StatusType.SKIPPED,
                `Updated ${updated}`
            );
        } catch (e) {
            ui.alert(`❌ Помилка: ${e.message}`, ui.ButtonSet.OK);
            CatalogLog(
                OperationType.UPDATE,
                StatusType.ERROR,
                `Error: ${e.message}`
            );
            throw e;
        }
    }
};