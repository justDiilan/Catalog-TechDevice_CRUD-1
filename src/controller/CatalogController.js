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

function onEdit_checkBoxCatalog(e) {
    const { sheetName, chkCellA1 } = getEditCatalogCfg_();  // читаємо конфіґ

    const rng = e.range;
    const sh  = rng.getSheet();

    if (sh.getName() !== sheetName) return;

    if (rng.getA1Notation() === chkCellA1 && rng.isChecked()) {
        const ui  = SpreadsheetApp.getUi();
        const res = ui.alert(
            'Редагування',
            'Ви хочете перенести зміни до «КАТАЛОГ»?',
            ui.ButtonSet.YES_NO
        );

        if (res === ui.Button.YES) editFromCrudToResult_cat();
        rng.uncheck();
    }
}

/**
 * Новая реализация для Input-ID
 */
function onEdit_inputIdCatalog(e) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(0)) return;

    try {
        // читаем параметры из Config
        const cfg = getInputIdCatalogConfig();

        const rng = e.range, sh = rng.getSheet();
        // проверяем лист и ячейку
        if (sh.getName() !== cfg.triggerSheetName) return;
        if (!cfg.targetRows.includes(rng.getRow()) || rng.getColumn() !== cfg.triggerCol) return;

        const id = (e.value || '').toString().trim();
        if (!id) return;

        const ss  = SpreadsheetApp.getActiveSpreadsheet();
        const src = ss.getSheetByName(cfg.srcSheetName);
        // заголовки в исходном листе
        const srcHdr = src.getRange(cfg.headerRow, 1, 1, src.getLastColumn()).getValues()[0];
        const idCol = srcHdr.indexOf('Артикул');
        if (idCol === -1) {
            SpreadsheetApp.getUi().alert(`У «${cfg.srcSheetName}» не знайдено колонку «Артикул».`);
            return;
        }
        // находим строку по значению ID
        const ids    = src.getRange(cfg.headerRow + 1, idCol + 1, src.getLastRow() - cfg.headerRow).getValues();
        let srcIdx   = ids.findIndex(r => (r[0]||'').toString().trim() === id);
        if (srcIdx === -1) {
            // если не найдено — очищаем целевую строку
            safeClearRowCat(sh, rng.getRow(), cfg.sourceKeyCol + cfg.headerRow - 1, cfg.headerRow);
            return;
        }
        const srcRow = cfg.headerRow + 1 + srcIdx;
        // готовим массив результатов по указанным блокам
        const tgtHdr = sh.getRange(cfg.headerRow, cfg.sourceKeyCol + 1, 1, sh.getLastColumn() - cfg.sourceKeyCol).getValues()[0];
        const srcVals = src.getRange(srcRow, 1, 1, src.getLastColumn()).getValues()[0];
        const occ = {};
        const out = tgtHdr.map((h, i) => {
            const realCol = cfg.sourceKeyCol + 1 + i;
            const inBlock = cfg.blocks.some(([s,e]) => realCol >= s && realCol <= e);
            const ignored = cfg.ignoreCols.includes(realCol);
            if (!h || !inBlock || ignored) return '';
            occ[h] = (occ[h]||0) + 1;
            let found = 0;
            for (let j = 0; j < srcHdr.length; j++) {
                if (srcHdr[j] === h) {
                    found++;
                    if (found === occ[h]) return srcVals[j];
                }
            }
            return '';
        });
        // затираем и вставляем
        sh.getRange(rng.getRow(), cfg.sourceKeyCol + 1, 1, out.length).setValues([out]);

    } finally {
        lock.releaseLock();
    }
}

function onEdit_deleteCatalogRow(e) {
    const { sheetName, chkCellA1 } = getDeleteCatalogCfg_();  // читаємо конфіг

    const sheet = e.range.getSheet();
    if (sheet.getName() !== sheetName) return;

    if (e.range.getA1Notation() === chkCellA1 && e.range.isChecked()) {
        const ui = SpreadsheetApp.getUi();
        const res = ui.alert(
            'Видалення',
            "Ви справді хочете видалити пристрій із 'КАТАЛОГ'?",
            ui.ButtonSet.YES_NO
        );

        if (res === ui.Button.YES) deleteFromCrud_cat();

        e.range.uncheck();
    }
}