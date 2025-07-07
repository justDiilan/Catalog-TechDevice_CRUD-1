const InputIdCatalogService = {
    /**
     * e.range — ячейка-чекбокс
     * cfg.idCol — номер колонки с «Артикулом»
     */
    handle(e, cfg) {
        const ss      = SpreadsheetApp.getActive();
        const crud    = ss.getSheetByName(cfg.sourceSheetName);
        const catalog = ss.getSheetByName(cfg.resultSheetName);
        const ui      = SpreadsheetApp.getUi();

        if (!crud || !catalog) {
            ui.alert(`❌ Один из листов не найден: ${cfg.sourceSheetName}, ${cfg.resultSheetName}`);
            return;
        }

        const row = e.range.getRow();
        const key = crud.getRange(row, cfg.idColSource).getValue().toString().trim();
        if (!key) {
            ui.alert('❌ Порожній артикул у вибраному рядку.');
            return;
        }
        Logger.log(`InputIdCatalog ▶ ключ="${key}" з рядка ${row}, колонка ${cfg.idColSource}`);

        // ищем в Каталоге по правильной колонке
        const dest = DataSearchUtil.findRowByValueInColumn(
            catalog, key, cfg.idColResult
        );
        Logger.log(`InputIdCatalog ▶ знайдений рядок в каталозі: ${dest}`);

        if (!dest) {
            ui.alert(`❌ Артикул "${key}" не знайдено у '${cfg.resultSheetName}' (col ${cfg.idColResult}).`);
            return;
        }

        // записываем артикул туда же
        catalog.getRange(dest, cfg.idColResult).setValue(key);
        ui.alert(`✅ Артикул підставлений у рядок ${destRow}.`);
        CatalogLog(OperationType.UPDATE, StatusType.SUCCESS, `Key ${key} → row ${destRow}`);
    }
};