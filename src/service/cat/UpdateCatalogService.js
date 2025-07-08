const UpdateCatalogService = {
    /**
     * @param {number[]} rels — относительные номера от 1 до maxOffset
     * @param {object} cfg    — конфиг getEditCatalogConfig()
     */
    updateRows(rels, cfg) {
        const ss     = SpreadsheetApp.getActiveSpreadsheet();
        const ui     = SpreadsheetApp.getUi();
        const crud   = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);

        Logger.log('⚙️ UPDATE rels=%s cfg=%s', rels, JSON.stringify(cfg));

        // парсим ключевые строки из keyRowsRange
        const [startRow, endRow] = cfg.keyRows.split(':').map(Number);
        // и общее число строк — cfg.maxOffset

        let updated = 0;
        rels.forEach(rel => {
            // реальная CRUD-строка = startRow + rel - 1
            const crudRow = startRow + rel - 1;
            const rawKey  = crud.getRange(crudRow, cfg.editCol).getValue();
            const key     = (rawKey != null ? rawKey.toString().trim() : '');
            Logger.log('➡️ CRUD row %d col %d → key="%s"', crudRow, cfg.editCol, key);
            if (!key) return;

            // читаем всю колонку ключей RESULT
            const lastRow = result.getLastRow();
            const allKeys = result
                .getRange(cfg.headerRow + 1, cfg.sourceKeyCol, lastRow - cfg.headerRow, 1)
                .getValues().flat()
                .map(v => (v != null ? v.toString().trim() : ''));

            const idx = allKeys.indexOf(key);
            Logger.log('🔎 keyIndex in RESULT = %s', idx);
            if (idx < 0) {
                Logger.log(`   ❌ Key "${key}" not found.`);
                return;
            }

            const destRow = cfg.headerRow + 1 + idx;
            Logger.log('   ✏️ Updating RESULT row %d', destRow);

            // копируем столбцы от startCol до конца из CRUD
            const firstCol = cfg.startCol;      // обычно 6, если хотите F
            const lastCol  = crud.getLastColumn();
            const width       = crud.getLastColumn() - cfg.startCol + 1;
            const values      = crud.getRange(crudRow, cfg.startCol, 1, width).getValues();

            result
                .getRange(destRow, cfg.destStartCol, 1, width)
                .setValues(values);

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