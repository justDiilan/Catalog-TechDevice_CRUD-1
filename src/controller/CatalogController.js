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
 * Редагування: по чек-боксу переносим изменения из CRUD в «КАТАЛОГ»
 */
function onEdit_checkBoxCatalog(e) {
    // 1) читаем из конфига, на каком листе и в какой ячейке чек-бокс
    const { triggerSheetName, triggerCellA1 } = getEditCatalogConfig();
    const rng = e.range, sh = rng.getSheet();

    // 2) убеждаемся, что это нужный лист, нужная ячейка и чек-бокс стоит в true
    if (sh.getName() === triggerSheetName &&
        rng.getA1Notation() === triggerCellA1 &&
        rng.isChecked()) {

        // 3) спрашиваем пользователя, точно ли делать редагування
        const ui = SpreadsheetApp.getUi();
        const res = ui.alert(
            'Редагування',
            'Ви хочете перенести зміни до «КАТАЛОГ»?',
            ui.ButtonSet.YES_NO
        );

        // 4) если подтвердил — вызываем сервис
        if (res === ui.Button.YES) {
            editFromCrudToResult_cat();
        }

        // 5) снимаем галочку
        rng.uncheck();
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
 * Удаление: по клику на чек-бокс сразу удаляем запись по артикулу из той же строки.
 */
function onEdit_deleteCatalogRow(e) {
    const { triggerSheetName, triggerCellA1 } = getDeleteCatalogConfig();
    const rng = e.range, sh = rng.getSheet();

    if (
        sh.getName() === triggerSheetName &&
        rng.getA1Notation() === triggerCellA1 &&
        rng.isChecked()
    ) {
        const ui = SpreadsheetApp.getUi();
        const res = ui.alert(
            'Видалення',
            'Ви справді хочете видалити цей пристрій з «КАТАЛОГ»?',
            ui.ButtonSet.YES_NO
        );
        if (res === ui.Button.YES) {
            const row = rng.getRow();
            deleteByRow_cat(row);
        }
        rng.uncheck();
    }
}