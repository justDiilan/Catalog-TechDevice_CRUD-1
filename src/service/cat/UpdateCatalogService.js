const UpdateCatalogService = {
    /**
     * @param {number[]} selectedRows
     * @param {{ triggerSheetName, resultSheetName,
     *    keyRows, editCol, sourceKeyCol,
     *    blockRanges /* строка */, ignoredHeaders } cfg
* }
*/
updateRows(selectedRows, cfg) {
    const ss     = SpreadsheetApp.getActiveSpreadsheet();
    const ui     = SpreadsheetApp.getUi();
    const crud   = ss.getSheetByName(cfg.triggerSheetName);
    const result = ss.getSheetByName(cfg.resultSheetName);

    // Парсим диапазон строк в результате
    const [startRow, endRow] = cfg.keyRows.split(':').map(Number);
    const numRows = endRow - startRow + 1;

    // Парсим из cfg.blockRanges массив [ [F,N], [CM,DI], … ]
    // Предполагается, что где-то у вас лежит функция parseBlockRanges:
    // e.g. parseBlockRanges("[F:N;CM:DI]") → [ [6,14], [89,107] ]
    const blocks = parseBlockRanges(cfg.blockRanges);

    let updated = 0;
    try {
        selectedRows.forEach(rel => {
            // находим реальный CRUD–ряд
            const crudRow = rel < startRow ? startRow + rel - 1 : rel;
            const key     = String(crud.getRange(crudRow, cfg.editCol).getValue() || '').trim();
            if (!key) return;

            // читаем ВСЕ ключи RESULT в колонке sourceKeyCol, но только в пределах startRow…endRow
            const allKeys = result
                .getRange(startRow, cfg.sourceKeyCol, numRows, 1)
                .getValues().flat()
                .map(v => String(v||'').trim());
            const idx = allKeys.indexOf(key);
            if (idx < 0) return;
            const destRow = startRow + idx;

            // пробегаем по всем блокам столбцов и копируем каждый по-отдельности
            blocks.forEach(([sc, ec]) => {
                const width = ec - sc + 1;
                const vals  = crud.getRange(crudRow, sc, 1, width).getValues();
                result.getRange(destRow, sc, 1, width).setValues(vals);
            });

            updated++;
        });

        ui.alert(`✅ Оновлено ${updated} рядків.`, ui.ButtonSet.OK);
        CatalogLog(OperationType.UPDATE,
            updated ? StatusType.SUCCESS : StatusType.SKIPPED,
            `Updated ${updated}`);
    } catch (e) {
        ui.alert(`❌ Помилка: ${e.message}`, ui.ButtonSet.OK);
        CatalogLog(OperationType.UPDATE,
            StatusType.ERROR,
            `Error: ${e.message}`);
        throw e;
    }
}
};