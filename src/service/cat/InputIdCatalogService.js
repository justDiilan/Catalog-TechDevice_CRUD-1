const InputIdCatalogService = {
    /**
     * e.range — это ячейка-чекбокс,
     * cfg — объект из getInputIdCatalogConfig()
     */
    handle(e, cfg) {
        const ss       = SpreadsheetApp.getActive();
        const crud     = ss.getSheetByName(cfg.sourceSheetName);
        const catalog  = ss.getSheetByName(cfg.resultSheetName);
        const row      = e.range.getRow();
        const key      = crud.getRange(row, cfg.startCol).getValue().toString().trim();
        // Ищем эту строку-ключ в каталоге
        const destRow  = DataSearchUtil.findRowByValueInColumn(
            catalog, key, /*колонка-ключ*/ cfg.startCol);
        if (!destRow) {
            SpreadsheetApp.getUi().alert(`❌ Ключ "${key}" не знайдено в каталозі.`);
            return;
        }
        // Вставляем куда нужно (например, в ту же колонку или рядом)
        catalog.getRange(destRow, cfg.triggerCol).setValue(key);
        SpreadsheetApp.getUi().alert(`✅ ID підставлено в рядок ${destRow}.`);
    }
};
