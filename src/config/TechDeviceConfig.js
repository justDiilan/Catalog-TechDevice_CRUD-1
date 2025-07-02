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
    if (!fmla || !fmla.includes('CFG_UpdateKeyTechDevice(')) {
        throw new Error('В Config!A2 нет CFG_UpdateKeyTechDevice');
    }

    // Извлекаем всё, что между скобок:
    const argsText = fmla
        .slice(fmla.indexOf('(') + 1, fmla.lastIndexOf(')'));

    // Разбиваем по точке-запятой
    const parts = argsText.split(';').map(s => s.trim());
    if (parts.length < 7) {
        throw new Error(`Ожидал 7 аргументов, нашёл ${parts.length}: ${parts}`);
    }

    // Очищаем кавычки вокруг первых трёх аргументов:
    const keyRangeA1      = parts[0].replace(/^'+|'+$/g, '');
    const sourceSheetName = parts[1].replace(/^"+|"+$/g, '');
    const keyRowsRange    = parts[2].replace(/^"+|"+$/g, '');

    const triggerCol      = Number(parts[3]);
    const sourceKeyCol    = Number(parts[4]);
    const headerRow       = Number(parts[5]);

    // Последний: именованный диапазон (без кавычек)
    const namedRange      = parts[6].replace(/^'+|'+$|^"+|"+$/g, '');
    const ignoredHeaders  = ss.getRangeByName(namedRange)
        .getValues()
        .flat();

    return {
        keyRangeA1,
        sourceSheetName,
        keyRows: parseRowRange(keyRowsRange),
        triggerCol,
        sourceKeyCol,
        headerRow,
        ignoredHeaders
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
    if (!fmla || !fmla.includes('CFG_DeleteTechDevice(')) {
        throw new Error('В Config!A4 нет CFG_DeleteTechDevice');
    }

    // Всё, что между скобками
    const argsText = fmla
        .slice(fmla.indexOf('(') + 1, fmla.lastIndexOf(')'));

    const parts = argsText.split(';').map(s => s.trim());
    // Ожидаем 4 аргумента
    if (parts.length < 4) {
        throw new Error(`Ожидал 4 аргумента, нашёл ${parts.length}: ${parts}`);
    }

    // 1) triggerCell — убираем кавычки вокруг (в том числе одинарные)
    const triggerCellA1 = parts[0].replace(/^'+|'+$/g, '');
    // 2) resultSheetName — в двойных кавычках
    const resultSheetName = parts[1].replace(/^"+|"+$/g, '');
    // 3) keyCellA1 — может быть указан как 'Sheet'!A1 или просто A1
    const keyCellA1 = parts[2]
        .replace(/^'+|'+$/g, '')
        .replace(/^"+|"+$/g, '');
    // 4) headerRow — число
    const headerRow = Number(parts[3]);

    return {
        triggerCellA1,
        resultSheetName,
        keyCellA1,
        headerRow
    };
}
