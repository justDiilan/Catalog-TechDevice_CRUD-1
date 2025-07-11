const AddCatalogService = {
    /**
     * @param {number[]} rowsAbs
     * @param {object} cfg
     * @returns {{added: string[], skipped: string[]}}
     */
    addRows(rowsAbs, cfg) {
        const ss     = SpreadsheetApp.getActive();
        const result = ss.getSheetByName(cfg.resultSheetName);
        const crud   = ss.getSheetByName(cfg.triggerSheetName);

        // соберём уже существующие артикулы из RESULT по колонке destInsertCol
        const existingKeys = new Set(
            result
                .getRange(cfg.headerRow + 1, cfg.destInsertCol, result.getLastRow() - cfg.headerRow, 1)
                .getValues()
                .flat()
                .map(v => v.toString().trim())
                .filter(Boolean)
        );

        const added = [], skipped = [];

        rowsAbs.forEach(crudRow => {
            const art = crud
                .getRange(crudRow, cfg.keyOffset)
                .getValue()
                .toString()
                .trim();
            if (!art) {
                skipped.push(`(пусто в рядку ${crudRow})`);
                return;
            }
            if (existingKeys.has(art)) {
                skipped.push(art);
                return;
            }

            // копируем блок данных
            const width = crud.getLastColumn() - cfg.startCol + 1;
            const vals  = crud.getRange(crudRow, cfg.startCol, 1, width).getValues();

            const insertRow = result.getLastRow() + 1;
            try {
                result
                    .getRange(insertRow, cfg.destInsertCol, 1, width)
                    .setValues(vals);
                added.push(art);
                existingKeys.add(art);
            } catch (e) {
                Logger.log(`⚠️ Рядок ${insertRow}, артикул "${art}": не удалось записать → ${e.message}`);
                skipped.push(art);
            }
        });

        return { added, skipped };
    }
};