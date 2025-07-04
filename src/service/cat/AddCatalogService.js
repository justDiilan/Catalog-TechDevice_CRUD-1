const AddCatalogService = {
    /**
     * @param {number[]} selectedRows
     * @param {{triggerSheetName:string, triggerRangeA1:string, resultSheetName:string, resultRangeA1:string,
     *          headerRow:number, baseRow:number, maxOffset:number, startCol:number, triggerCol:number,
     *          blockRanges:string, ignoredHeaders:string[]}} cfg
     */
    addRows(selectedRows, cfg) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        // 1) CRUD-лист
        const crudSheet = ss.getSheetByName(cfg.triggerSheetName);
        if (!crudSheet) {
            ui.alert(`❌ Лист "${cfg.triggerSheetName}" не знайдено.`);
            return;
        }

        // 2) Лист-результат
        const resultSheet = ss.getSheetByName(cfg.resultSheetName);
        if (!resultSheet) {
            ui.alert(`❌ Лист "${cfg.resultSheetName}" не знайдено.`);
            return;
        }

        // 3) Заголовки CRUD и Result (приводим всё к строкам)
        const crudHdr = crudSheet
            .getRange(cfg.headerRow, 1, 1, crudSheet.getLastColumn())
            .getValues()[0]
            .map(h => (h === null || h === undefined) ? '' : h.toString().trim());

        const resHdr = resultSheet
            .getRange(cfg.headerRow, 1, 1, resultSheet.getLastColumn())
            .getValues()[0]
            .map(h => (h === null || h === undefined) ? '' : h.toString().trim());

        // 4) Колонка "Артикул"
        const idColCrud = crudHdr.indexOf('Артикул');
        const idColRes  = resHdr.indexOf('Артикул');
        if (idColCrud < 0 || idColRes < 0) {
            ui.alert('❌ Не знайдено колонку «Артикул» в одному из листов.');
            return;
        }

        // 5) Существующие артикулы
        const existing = new Set(
            resultSheet
                .getRange(cfg.headerRow + 1, idColRes + 1, resultSheet.getLastRow() - cfg.headerRow)
                .getValues()
                .flat()
                .filter(v => v)
                .map(v => v.toString().trim())
        );

        // 6) Фильтрация строк для добавления
        const rowsToAdd = [];
        const skipped   = [];
        selectedRows.forEach(r => {
            const rowData = crudSheet.getRange(r, 1, 1, crudHdr.length).getValues()[0];
            const key     = (rowData[idColCrud] || '').toString().trim();
            if (!key || existing.has(key)) {
                skipped.push(key);
            } else {
                rowsToAdd.push({ rowData, key, crudRow: r });
            }
        });

        if (!rowsToAdd.length) {
            ui.alert(`⚠️ Нема що додавати: пропущено ${skipped.length}.`);
            CatalogLog(OperationType.ADD,
                skipped.length ? StatusType.SKIPPED : StatusType.SUCCESS,
                `Added 0, Skipped ${skipped.length}`);
            return;
        }

        // 7) Парсим блоки вида "[F:N;CM:DI;...]"
        const blocks = cfg.blockRanges
            .replace(/[\[\]]/g, '')
            .split(';')
            .map(pair => {
                const [l, r] = pair.split(':');
                return [colLetterToNumber(l), colLetterToNumber(r)];
            });

        // 8) Добавляем строки
        let nextRow = resultSheet.getLastRow() + 1;
        try {
            rowsToAdd.forEach(({ rowData, key, crudRow }) => {
                // собираем пары заголовок→значение, пропуская ignoredHeaders
                const pairs = [];
                crudHdr.forEach((h, idx) => {
                    if (!h || cfg.ignoredHeaders.includes(h)) return;
                    const colIndex = idx + 1;
                    // проверяем, попадает ли колонка в один из блоков
                    if (!blocks.some(([start, end]) => colIndex >= start && colIndex <= end)) return;
                    pairs.push([h, rowData[idx]]);
                });

                // записываем пары в resultSheet
                pairs.forEach(([h, v]) => {
                    const j = resHdr.indexOf(h);
                    if (j !== -1) {
                        resultSheet.getRange(nextRow, j + 1).setValue(v);
                    }
                });

                nextRow++;
            });

            ui.alert(`✅ Додано: ${rowsToAdd.length}. Пропущено: ${skipped.length}.`);
            CatalogLog(OperationType.ADD,
                skipped.length ? StatusType.SKIPPED : StatusType.SUCCESS,
                `Added ${rowsToAdd.length}, Skipped ${skipped.length}`);
        } catch (err) {
            ui.alert(`❌ Помилка при додаванні: ${err.message}`);
            CatalogLog(OperationType.ADD, StatusType.ERROR, `Error: ${err.message}`);
            throw err;
        }
    }
};

/** Преобразование буквы колонки (или буквосочетания) в номер */
function colLetterToNumber(letter) {
    return letter
        .toString()
        .toUpperCase()
        .split('')
        .reduce((res, ch) => res * 26 + (ch.charCodeAt(0) - 64), 0);
}