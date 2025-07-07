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
        const key = crud.getRange(row, cfg.idCol).getValue().toString().trim();
        if (!key) {
            ui.alert('❌ Порожній артикул у вибраному рядку.');
            return;
        }
        Logger.log(`InputIdCatalog ▶ ключ="${key}" з рядка ${row}, колонка ${cfg.idCol}`);

        // ищем эту строку в каталоге
        const destRow = DataSearchUtil.findRowByValueInColumn(
            catalog, key, cfg.idCol
        );
        Logger.log(`InputIdCatalog ▶ знайдений рядок в каталозі: ${destRow}`);

        if (!destRow) {
            ui.alert(`❌ Артикул "${key}" не знайдено в листі "${cfg.resultSheetName}".`);
            return;
        }

        // записываем артикул туда же
        catalog.getRange(destRow, cfg.idCol).setValue(key);
        ui.alert(`✅ Артикул підставлений у рядок ${destRow}.`);
        CatalogLog(OperationType.UPDATE, StatusType.SUCCESS, `Key ${key} → row ${destRow}`);
    }
};