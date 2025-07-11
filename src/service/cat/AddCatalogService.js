const AddCatalogService = {
    addRows(rowsAbs, cfg) {
        const ss = SpreadsheetApp.getActive();
        const crud = ss.getSheetByName(cfg.triggerSheetName);
        const result = ss.getSheetByName(cfg.resultSheetName);
        const added = [], skipped = [];

        rowsAbs.forEach(crudRow => {
            // 1) Читаем артикул из cfg.keyOffset
            const art = crud
                .getRange(crudRow, cfg.keyOffset)
                .getValue()
                .toString().trim();
            if (!art) return;

            // 2) Смотрим, есть ли уже в result:
            const keys = result
                .getRange(cfg.headerRow+1, cfg.keyOffset, result.getLastRow()-cfg.headerRow, 1)
                .getValues().flat()
                .map(v => v.toString().trim());
            if (keys.includes(art)) {
                skipped.push(art);
                return;
            }

            // 3) Собираем values из crudRow: столбцы cfg.startCol…последний
            const lastCol = crud.getLastColumn();
            const width = lastCol - cfg.startCol + 1;
            const vals = crud.getRange(crudRow, cfg.startCol, 1, width).getValues();

            // 4) Вставляем в result, начиная с cfg.destInsertCol
            const insertRow = result.getLastRow() + 1;
            try {
                result
                    .getRange(insertRow, cfg.destInsertCol, 1, width)
                    .setValues(vals);
                added.push(art);
            } catch (e) {
                // если ошибка связана с валидацией — просто логируем и пропускаем
                Logger.log(`⚠️ Row ${insertRow}: failed to setValues — ${e.message}`);
                skipped.push(art);
            }
        });

        SpreadsheetApp.getUi().alert(`✅ Додано: ${added.length}. Пропущено: ${skipped.length}.`);
        // логирование и возвращаем
        return {added, skipped};
    }
};