const UpdateCatalogService = {
    /**
     * @param {number[]} rowsRel  — относительные номера строк CRUD (1…5)
     * @param {object}   cfg      — из getEditCatalogConfig()
     */
    updateRows(rowsRel, cfg) {
        const ss     = SpreadsheetApp.getActiveSpreadsheet();
        const ui     = SpreadsheetApp.getUi();
        const crud   = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        Logger.log('⚙️ UPDATE rowsRel=%s cfg=%s', rowsRel, JSON.stringify(cfg));

        let updated = 0;

        rowsRel.forEach(rel => {
            // вычисляем абсолютную CRUD-строку
            const crudRow = cfg.baseRow + rel - 1;         // 1005 + rel–1
            const rawKey  = crud.getRange(crudRow, cfg.editCol).getValue();
            const key     = (rawKey != null ? rawKey.toString().trim() : '');
            Logger.log('➡️ CRUD row %d, editCol %d → key="%s"', crudRow, cfg.editCol, key);
            if (!key) return;

            // читаем всю колонку ключей в RESULT
            const lastRow = result.getLastRow();
            const allKeys = result
                .getRange(cfg.headerRow + 1, cfg.sourceKeyCol, lastRow - cfg.headerRow, 1)
                .getValues().flat()
                .map(v => (v != null ? v.toString().trim() : ''));
            Logger.log('🔍 RESULT keys (%d … %d): %s',
                cfg.headerRow+1, lastRow, allKeys);

            // ищем абсолютный индекс
            const idx = allKeys.indexOf(key);
            Logger.log('🔎 Found keyIndex=%s', idx);
            if (idx < 0) {
                Logger.log(`   ❌ Key "${key}" не знайдено в «${cfg.resultSheetName}».`);
                return;
            }

            // высчитываем RESULT-строку назначения
            const destRow = cfg.headerRow + 1 + idx;
            Logger.log('   ✏️ Обновляем RESULT row %d', destRow);

            // копируем пачку столбцов — от editCol до конца CRUD-таблицы
            const firstCol = cfg.editCol;                  // F=6
            const lastCol  = crud.getLastColumn();
            const width    = lastCol - firstCol + 1;
            Logger.log('   📐 Копируем cols %d…%d (width=%d)', firstCol, lastCol, width);

            const vals = crud.getRange(crudRow, firstCol, 1, width).getValues();
            result
                .getRange(destRow, firstCol, 1, width)
                .setValues(vals);

            updated++;
            Logger.log('   ✔️ Updated RESULT row %d', destRow);
        });

        ui.alert(`✅ Оновлено ${updated} рядків.`, ui.ButtonSet.OK);
        CatalogLog(
            OperationType.UPDATE,
            updated ? StatusType.SUCCESS : StatusType.SKIPPED,
            `Updated ${updated}`
        );
    }
};