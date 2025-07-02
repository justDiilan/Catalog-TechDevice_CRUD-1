/**
 * Утилиты (импортируйте из ConfigUtil.js или объявите здесь):
 *   function parseRowRange(txt) { … }
 *   function parseBlockRanges(txt) { … }
 */

function _parseTrigger(triggerArg) {
    // triggerArg вида "'Sheet Name'!D274" или "Sheet Name!D274"
    const [sh, a1] = triggerArg.split('!').map(s => s.replace(/^['"]+|['"]+$/g, '').trim());
    return { sheetName: sh, cellA1: a1 };
}

/**
 * CFG_AddTechDevice(trigger; resultSheet; baseRow; maxOffset; startCol;
 *                   triggerCol; keyOffset; blockRanges; ignoredRangeName)
 */
function getAddTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const fmla = ss.getRange('Config!A1').getFormula();
    if (!fmla.includes('CFG_AddTechDevice(')) throw new Error('В Config!A1 нет CFG_AddTechDevice');
    const args = fmla.slice(fmla.indexOf('(')+1, fmla.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 9) throw new Error(`Ожидал 9 аргументов, получил ${args.length}`);
    const trg    = _parseTrigger(args[0]);
    const result = args[1].replace(/^"+|"+$/g,'');
    return {
        triggerSheetName: trg.sheetName,
        triggerCellA1:    trg.cellA1,
        resultSheetName:  result,
        baseRow:          Number(args[2]),
        maxOffset:        Number(args[3]),
        startCol:         Number(args[4]),
        triggerCol:       Number(args[5]),
        keyOffset:        Number(args[6]),
        readBlocks:       parseBlockRanges(args[7].replace(/^"+|"+$/g,'')),
        ignoredHeaders:   ss.getRangeByName(args[8]).getValues().flat()
    };
}

/**
 * CFG_UpdateKeyTechDevice(triggerRange; sourceSheet; rowsRange; triggerCol;
 *                         sourceKeyCol; headerRow; ignoredRangeName)
 */
function getUpdateKeyTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const fmla = ss.getRange('Config!A2').getFormula();
    if (!fmla.includes('CFG_UpdateKeyTechDevice(')) throw new Error('В Config!A2 нет CFG_UpdateKeyTechDevice');
    const args = fmla.slice(fmla.indexOf('(')+1, fmla.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 7) throw new Error(`Ожидал 7 аргументов, получил ${args.length}`);
    const trgRange = _parseTrigger(args[0]); // sheet!J279:J283
    return {
        triggerSheetName: trgRange.sheetName,
        keyRangeA1:       trgRange.cellA1,
        sourceSheetName:  args[1].replace(/^"+|"+$/g,''),
        keyRows:          parseRowRange(args[2].replace(/^"+|"+$/g,'')),
        triggerCol:       Number(args[3]),
        sourceKeyCol:     Number(args[4]),
        headerRow:        Number(args[5]),
        ignoredHeaders:   ss.getRangeByName(args[6]).getValues().flat()
    };
}

/**
 * CFG_EditTechDevice(trigger; resultSheet; rowsRange; triggerCol;
 *                    headerRow; ignoredRangeName)
 */
function getEditTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const fmla = ss.getRange('Config!A3').getFormula();
    if (!fmla.includes('CFG_EditTechDevice(')) throw new Error('В Config!A3 нет CFG_EditTechDevice');
    const args = fmla.slice(fmla.indexOf('(')+1, fmla.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 6) throw new Error(`Ожидал 6 аргументов, получил ${args.length}`);
    const trg    = _parseTrigger(args[0]);
    const result = args[1].replace(/^"+|"+$/g,'');
    return {
        triggerSheetName: trg.sheetName,
        triggerCellA1:    trg.cellA1,
        resultSheetName:  result,
        keyRows:          parseRowRange(args[2].replace(/^"+|"+$/g,'')),
        triggerCol:       Number(args[3]),
        headerRow:        Number(args[4]),
        ignoredHeaders:   ss.getRangeByName(args[5]).getValues().flat()
    };
}

/**
 * CFG_DeleteTechDevice(trigger; resultSheet; keyCell; headerRow)
 */
function getDeleteTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const fmla = ss.getRange('Config!A4').getFormula();
    if (!fmla.includes('CFG_DeleteTechDevice(')) throw new Error('В Config!A4 нет CFG_DeleteTechDevice');
    const args = fmla.slice(fmla.indexOf('(')+1, fmla.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 4) throw new Error(`Ожидал 4 аргумента, получил ${args.length}`);
    const trg    = _parseTrigger(args[0]);
    const result = args[1].replace(/^"+|"+$/g,'');
    const keyc   = _parseTrigger(args[2]);  // 'CRUD Д пристроїв'!J284
    return {
        triggerSheetName: trg.sheetName,
        triggerCellA1:    trg.cellA1,
        resultSheetName:  result,
        keyCellA1:        keyc.cellA1,
        headerRow:        Number(args[3])
    };
}
