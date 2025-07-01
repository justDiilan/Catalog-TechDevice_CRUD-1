/**
 * Утилиты для разбора строк и блоков (импортируются из ConfigUtil.js)
 *   parseRowRange, parseBlockRanges, parseIgnoredHeaders
 */

/**
 * Читает конфиг для AddTechDevice из ячейки Config!A1
 */
function getAddTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const CELL = 'Config!A1';
    const fmla = ss.getRange(CELL).getFormula();
    if (!fmla) throw new Error(`В ${CELL} нет формулы CFG_AddTechDevice`);

    // Регулярка парсит 9 аргументов:
    // 1: triggerCellA1, 2: resultSheetName,
    // 3: baseRow, 4: maxOffset, 5: startCol,
    // 6: triggerCol, 7: keyOffset,
    // 8: readBlocks, 9: ignoredHeadersJson
    const re = /CFG_AddTechDevice\(\s*'[^']+'!([A-Za-z]+\d+)\s*;\s*'([^']+)'\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*"([^"]+)"\s*;\s*"(.*)"\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error(`Не удалось разобрать CFG_AddTechDevice в ${CELL}`);

    return {
        triggerCellA1:  m[1],
        resultSheetName: m[2],
        baseRow:         Number(m[3]),
        maxOffset:       Number(m[4]),
        startCol:        Number(m[5]),
        triggerCol:      Number(m[6]),
        keyOffset:       Number(m[7]),
        readBlocks:      parseBlockRanges(m[8]),
        ignoredHeaders:  parseIgnoredHeaders(m[9])
    };
}

/**
 * Читает конфиг для UpdateKeyTechDevice из ячейки Config!A2
 */
function getUpdateKeyTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const CELL = 'Config!A2';
    const fmla = ss.getRange(CELL).getFormula();
    if (!fmla) throw new Error(`В ${CELL} нет формулы CFG_UpdateKeyTechDevice`);

    // 7 аргументов:
    // 1: keyRangeA1, 2: sourceSheetName,
    // 3: keyRowsRange, 4: triggerCol,
    // 5: sourceKeyCol, 6: headerRow,
    // 7: ignoredHeadersJson
    const re = /CFG_UpdateKeyTechDevice\(\s*([A-Za-z]+\d+:[A-Za-z]+\d+)\s*;\s*'([^']+)'\s*;\s*"([^"]+)"\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*"(.*)"\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error(`Не удалось разобрать CFG_UpdateKeyTechDevice в ${CELL}`);

    return {
        keyRangeA1:      m[1],
        sourceSheetName: m[2],
        keyRows:         parseRowRange(m[3]),
        triggerCol:      Number(m[4]),
        sourceKeyCol:    Number(m[5]),
        headerRow:       Number(m[6]),
        ignoredHeaders:  parseIgnoredHeaders(m[7])
    };
}

/**
 * Читает конфиг для EditTechDevice из ячейки Config!A3
 */
function getEditTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const CELL = 'Config!A3';
    const fmla = ss.getRange(CELL).getFormula();
    if (!fmla) throw new Error(`В ${CELL} нет формулы CFG_EditTechDevice`);

    // 6 аргументов:
    // 1: triggerCellA1, 2: resultSheetName,
    // 3: keyRowsRange, 4: triggerCol,
    // 5: headerRow, 6: ignoredHeadersJson
    const re = /CFG_EditTechDevice\(\s*'[^']+'!([A-Za-z]+\d+)\s*;\s*'([^']+)'\s*;\s*"([^"]+)"\s*;\s*([0-9]+)\s*;\s*([0-9]+)\s*;\s*"(.*)"\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error(`Не удалось разобрать CFG_EditTechDevice в ${CELL}`);

    return {
        triggerCellA1:  m[1],
        resultSheetName: m[2],
        keyRows:         parseRowRange(m[3]),
        triggerCol:      Number(m[4]),
        headerRow:       Number(m[5]),
        ignoredHeaders:  parseIgnoredHeaders(m[6])
    };
}

/**
 * Читает конфиг для DeleteTechDevice из ячейки Config!A4
 */
function getDeleteTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const CELL = 'Config!A4';
    const fmla = ss.getRange(CELL).getFormula();
    if (!fmla) throw new Error(`В ${CELL} нет формулы CFG_DeleteTechDevice`);

    // 4 аргумента:
    // 1: triggerCellA1, 2: resultSheetName,
    // 3: keyCellA1, 4: headerRow
    const re = /CFG_DeleteTechDevice\(\s*'[^']+'!([A-Za-z]+\d+)\s*;\s*'([^']+)'\s*;\s*'[^']+'!([A-Za-z]+\d+)\s*;\s*([0-9]+)\s*\)/i;
    const m  = fmla.match(re);
    if (!m) throw new Error(`Не удалось разобрать CFG_DeleteTechDevice в ${CELL}`);

    return {
        triggerCellA1:    m[1],
        resultSheetName:  m[2],
        keyCellA1:        m[3],
        headerRow:        Number(m[4])
    };
}
