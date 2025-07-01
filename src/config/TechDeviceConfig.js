/**
 * Утилиты (из ConfigUtil.js):
 *   parseRowRange(txt) → [start..end]
 *   parseBlockRanges(txt) → [[startCol,endCol],…]
 */

/**
 * CFG_AddTechDevice → config object
 */
function getAddTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const cell = ss.getRange('Config!A1');
    const fmla = cell.getFormula();
    if (!fmla) throw new Error('В Config!A1 нет CFG_AddTechDevice');
    const re = /CFG_AddTechDevice\(\s*'[^']+'!([A-Za-z]+\d+)\s*;\s*"([^"]+)"\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*"([^"]+)"\s*;\s*([A-Za-z0-9_]+)\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error('Не удалось разобрать CFG_AddTechDevice');
    return {
        triggerCellA1:   m[1],
        resultSheetName: m[2],
        baseRow:         Number(m[3]),
        maxOffset:       Number(m[4]),
        startCol:        Number(m[5]),
        triggerCol:      Number(m[6]),
        keyOffset:       Number(m[7]),
        readBlocks:      parseBlockRanges(m[8]),
        ignoredHeaders:  ss.getRangeByName(m[9]).getValues().flat()
    };
}

/**
 * CFG_UpdateKeyTechDevice → config object
 */
function getUpdateKeyTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const cell = ss.getRange('Config!A2');
    const fmla = cell.getFormula();
    if (!fmla) throw new Error('В Config!A2 нет CFG_UpdateKeyTechDevice');
    const re = /CFG_UpdateKeyTechDevice\(\s*([A-Za-z]+\d+:[A-Za-z]+\d+)\s*;\s*"([^"]+)"\s*;\s*"([^"]+)"\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([A-Za-z0-9_]+)\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error('Не удалось разобрать CFG_UpdateKeyTechDevice');
    return {
        keyRangeA1:      m[1],
        sourceSheetName: m[2],
        keyRows:         parseRowRange(m[3]),
        triggerCol:      Number(m[4]),
        sourceKeyCol:    Number(m[5]),
        headerRow:       Number(m[6]),
        ignoredHeaders:  ss.getRangeByName(m[7]).getValues().flat()
    };
}

/**
 * CFG_EditTechDevice → config object
 */
function getEditTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const cell = ss.getRange('Config!A3');
    const fmla = cell.getFormula();
    if (!fmla) throw new Error('В Config!A3 нет CFG_EditTechDevice');
    const re = /CFG_EditTechDevice\(\s*'[^']+'!([A-Za-z]+\d+)\s*;\s*"([^"]+)"\s*;\s*"([^"]+)"\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([A-Za-z0-9_]+)\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error('Не удалось разобрать CFG_EditTechDevice');
    return {
        triggerCellA1:   m[1],
        resultSheetName: m[2],
        keyRows:         parseRowRange(m[3]),
        triggerCol:      Number(m[4]),
        headerRow:       Number(m[5]),
        ignoredHeaders:  ss.getRangeByName(m[6]).getValues().flat()
    };
}

/**
 * CFG_DeleteTechDevice → config object
 */
function getDeleteTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const cell = ss.getRange('Config!A4');
    const fmla = cell.getFormula();
    if (!fmla) throw new Error('В Config!A4 нет CFG_DeleteTechDevice');
    const re = /CFG_DeleteTechDevice\(\s*'[^']+'!([A-Za-z]+\d+)\s*;\s*"([^"]+)"\s*;\s*([A-Za-z]+\d+)\s*;\s*([0-9]+)\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error('Не удалось разобрать CFG_DeleteTechDevice');
    return {
        triggerCellA1:   m[1],
        resultSheetName: m[2],
        keyCellA1:       m[3],
        headerRow:       Number(m[4])
    };
}
