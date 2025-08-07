/**
 * Добавление новых строк
 */
function onEdit_addRowCatalog(e) {
    const { triggerSheetName, triggerRangeA1 } = getAddRowCatalogConfig();
    const rng = e.range, sh = rng.getSheet();
    if (sh.getName() === triggerSheetName &&
        rng.getA1Notation() === triggerRangeA1 &&
        rng.isChecked()) {
        const ui  = SpreadsheetApp.getUi();
        const res = ui.alert(
            'Додавання рядків',
            "Ви хочете додати рядки до 'КАТАЛОГ'?",
            ui.ButtonSet.YES_NO
        );
        if (res === ui.Button.YES) addMultipleRowsByPrompt_cat();
        rng.uncheck();
    }
}

/**
 * Обработчик «Редагування»: переносим изменения из CRUD-формы в основной лист.
 */
function onEdit_checkBoxCatalog(e) {
    const cfg = getEditCatalogConfig();
    const sh  = e.range.getSheet();
    if (sh.getName() !== cfg.triggerSheetName) return;

    const rng    = e.range;
    const vals   = rng.getValues();
    const numR   = rng.getNumRows();
    const numC   = rng.getNumColumns();
    const ss     = SpreadsheetApp.getActiveSpreadsheet();
    const ui     = SpreadsheetApp.getUi();

    // Проход по всем отредактированным ячейкам
    for (let i = 0; i < numR; i++) {
        for (let j = 0; j < numC; j++) {
            const row = rng.getRow() + i;
            const col = rng.getColumn() + j;
            // Нас интересуют только ключевые чек-боксы
            if (col !== cfg.triggerCellA1.match(/[^!]+$/)[0].replace(/\D/g,'') ||
                !cfg.keyRows.includes(row) ||
                !vals[i][j]) continue;

            // Спрашиваем подтверждение только при первой из группы
            if (i === 0 && j === 0) {
                const res = ui.alert(
                    'Редагування',
                    'Ви хочете перенести зміни до «КАТАЛОГ»?',
                    ui.ButtonSet.YES_NO
                );
                if (res !== ui.Button.YES) {
                    rng.uncheck();
                    return;
                }
            }

            // Вызываем сервис, который переносит данные для этой строки
            editFromCrudToResult_cat(row);

            // Снимаем галочку
            sh.getRange(row, Number(cfg.triggerCellA1.replace(/.*!([A-Z]+)/,'$1').match(/[A-Z]+/)[0].split('').reduce((n,c)=>(n*26 + (c.charCodeAt(0)-64))), 1,1)).uncheck();
        }
    }
}

/**
 * Подтягивание данных по введённому Артикулу
 * — теперь умеет обрабатывать сразу несколько строк и очищать их при удалении артикуля.
 */
function onEdit_inputIdCatalog(e) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(0)) return;
    try {
        const cfg = getInputIdCatalogConfig();
        const sh  = e.range.getSheet();
        if (sh.getName() !== cfg.triggerSheetName) return;

        const rng    = e.range;
        const values = rng.getValues();
        const numRows = rng.getNumRows();
        const numCols = rng.getNumColumns();

        // Проходим по всем отредактированным ячейкам
        for (let i = 0; i < numRows; i++) {
            for (let j = 0; j < numCols; j++) {
                const row = rng.getRow() + i;
                const col = rng.getColumn() + j;

                // Нас интересуют только столбцы с артикулом и нужные строки
                if (!cfg.targetRows.includes(row) || col !== cfg.triggerCol) continue;

                const id = (values[i][j] || '').toString().trim();

                // Если очистили артикул — очищаем и все связанные ячейки
                if (!id) {
                    safeClearRowCat(sh, row, cfg.sourceKeyCol + 1, cfg.headerRow);
                    continue;
                }

                // Иначе — подтягиваем данные по ID
                const ss     = SpreadsheetApp.getActiveSpreadsheet();
                const src    = ss.getSheetByName(cfg.srcSheetName);
                const srcHdr = src.getRange(cfg.headerRow, 1, 1, src.getLastColumn()).getValues()[0];
                const idCol  = srcHdr.indexOf('Артикул');
                if (idCol === -1) {
                    SpreadsheetApp.getUi().alert(`У «${cfg.srcSheetName}» не знайдено колонку «Артикул».`);
                    return;
                }

                const data = src
                    .getRange(cfg.headerRow + 1, 1, src.getLastRow() - cfg.headerRow, src.getLastColumn())
                    .getValues();
                const srcIdx = data.findIndex(r => (r[idCol] || '').toString().trim() === id);

                // Если ID не найден — очищаем строку
                if (srcIdx < 0) {
                    safeClearRowCat(sh, row, cfg.sourceKeyCol + 1, cfg.headerRow);
                    continue;
                }

                const srcVals = data[srcIdx];
                const tgtHdr  = sh
                    .getRange(cfg.headerRow, cfg.sourceKeyCol + 1, 1, sh.getLastColumn() - cfg.sourceKeyCol)
                    .getValues()[0];

                // Собираем выходной массив по блокам и игнор-колонкам
                const occ = {};
                const out = tgtHdr.map((h, idx) => {
                    const realCol = cfg.sourceKeyCol + 1 + idx;
                    const inBlock = cfg.blocks.some(([s, e]) => realCol >= s && realCol <= e);
                    const ignored= cfg.ignoreCols.includes(realCol);
                    if (!h || !inBlock || ignored) return '';

                    occ[h] = (occ[h] || 0) + 1;
                    let count = 0;
                    for (let k = 0; k < srcHdr.length; k++) {
                        if (srcHdr[k] === h) {
                            count++;
                            if (count === occ[h]) return srcVals[k];
                        }
                    }
                    return '';
                });

                // Записываем всё сразу
                sh.getRange(row, cfg.sourceKeyCol + 1, 1, out.length).setValues([out]);
            }
        }

    } finally {
        lock.releaseLock();
    }
}

/**
 * Удаление строки
 */
function onEdit_deleteCatalogRow(e) {
    const { triggerSheetName, triggerCellA1 } = getDeleteCatalogConfig();
    const rng   = e.range, sh = rng.getSheet();
    if (sh.getName() !== triggerSheetName) return;
    if (rng.getA1Notation() === triggerCellA1 && rng.isChecked()) {
        const ui  = SpreadsheetApp.getUi();
        const res = ui.alert(
            'Видалення',
            "Ви справді хочете видалити рядок із 'КАТАЛОГ'?",
            ui.ButtonSet.YES_NO
        );
        if (res === ui.Button.YES) deleteFromCrud_cat();
        rng.uncheck();
    }
}