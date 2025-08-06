function onEdit_addRowCatalog(e) {
    const { sheetName, triggerCellA1 } = getAddRowCatalogCfg_();  // читаємо конфіґ

    const rng = e.range;
    const sh  = rng.getSheet();

    if (sh.getName() === sheetName &&
        rng.getA1Notation() === triggerCellA1 &&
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



function onEdit_inputIdCatalog(e) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(0)) return;

    try {
        /* ---- читаємо конфіг ---- */
        const cfg = getInputIdCatalogCfg_();

        const rng = e.range;
        const sh  = rng.getSheet();
        if (sh.getName() !== cfg.sheetName) return;

        const row = rng.getRow(), col = rng.getColumn();
        if (!cfg.targetRows.includes(row) || col !== cfg.triggerCol) return;

        const id = (e.value || '').toString().trim();
        if (!id) return;

        const ss       = SpreadsheetApp.getActiveSpreadsheet();
        const src      = ss.getSheetByName(cfg.srcSheetName);
        const srcHdr   = src.getRange(5, 1, 1, src.getLastColumn()).getValues()[0];
        const idCol    = srcHdr.indexOf('Артикул');
        if (idCol === -1) {
            SpreadsheetApp.getUi().alert(`У «${cfg.srcSheetName}» не знайдено «Артикул».`);
            return;
        }

        const ids   = src.getRange(1, idCol + 1, src.getLastRow()).getValues();
        let srcRow  = ids.findIndex(r => (r[0] || '').toString().trim() === id);
        if (srcRow === -1) {
            safeClearRowCat(sh, row, 6, 5);
            return;
        }
        srcRow += 1;

        const tgtHdr  = sh.getRange(5, 6, 1, sh.getLastColumn() - 5).getValues()[0];
        const srcVals = src.getRange(srcRow, 1, 1, src.getLastColumn()).getValues()[0];

        const hdrCounter = {};
        const out = tgtHdr.map((h, i) => {
            const realCol = 6 + i;                               // фактичний № колонки
            const inBlock = cfg.blocks.some(([s, e]) => realCol >= s && realCol <= e);
            const ignored = cfg.ignoreCols.includes(realCol);

            if (!inBlock || ignored || !h) return '';

            hdrCounter[h] = (hdrCounter[h] || 0) + 1;
            let found = 0;
            for (let j = 0; j < srcHdr.length; j++) {
                if (srcHdr[j] === h) {
                    found++;
                    if (found === hdrCounter[h]) return srcVals[j];
                }
            }
            return '';
        });

        sh.getRange(row, 6, 1, out.length).setValues([out]);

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