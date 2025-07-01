/**
 * @customfunction
 * =CFG_AddTechDevice('CRUD Д пристроїв'!D274; 'Д пристроїв'; 274;5;1;11;5;
 *                    "[E:G;J:L;P:R]";
 *                    "[\"Результати\nта перевірка\",\"Функція технічна Чернетка\",…]")
 */
function CFG_AddTechDevice(triggerCell, resultSheetName,
                           baseRow, maxOffset, startCol, triggerCol, keyOffset,
                           readBlocks, ignoredHeadersJson) {
    return "OK";
}

/**
 * @customfunction
 * =CFG_UpdateKeyTechDevice('CRUD Д пристроїв'!J279:J283; 'Д пристроїв';
 *                          "279:283";10;5;5;
 *                          "[\"Результати\nта перевірка\",…]")
 */
function CFG_UpdateKeyTechDevice(keyRange, sourceSheetName,
                                 keyRows, triggerCol, sourceKeyCol, headerRow,
                                 ignoredHeadersJson) {
    return "OK";
}

/**
 * @customfunction
 * =CFG_EditTechDevice('CRUD Д пристроїв'!D279; 'Д пристроїв';
 *                     "279:283";11;5;
 *                     "[\"Результати\nта перевірка\",…]")
 */
function CFG_EditTechDevice(triggerCell, resultSheetName,
                            keyRows, triggerCol, headerRow,
                            ignoredHeadersJson) {
    return "OK";
}

/**
 * @customfunction
 * =CFG_DeleteTechDevice('CRUD Д пристроїв'!D284; 'Д пристроїв';
 *                       'J284';5)
 */
function CFG_DeleteTechDevice(triggerCell, resultSheetName,
                              keyCell, headerRow) {
    return "OK";
}