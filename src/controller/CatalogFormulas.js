/**
 * @customfunction
 * =CFG_AddRowCatalog(
 *   'CRUD КАТАЛОГ'!D3:H3;
 *   'КАТАЛОГ'!D1000;
 *   1000;
 *   1000;
 *   5;
 *   1;
 *   4;
 *   "[F:N;CM:DI;DM:GF;GH:GW]";
 *   '["Результати та перевірка","Функція технічна Чернетка","Хар-ки пристроїв","Хар-ки Сенсорів"]'
 * )
 */
function CFG_AddRowCatalog(triggerRangeA1,
                           resultTriggerCellA1,
                           headerRow,
                           baseRow,
                           maxOffset,
                           startCol,
                           triggerCol,
                           blockRanges,
                           ignoredHeadersJson) {
  return "OK";
}

/**
 * @customfunction
 * @param {A1Notation} triggerCellA1       'CRUD КАТАЛОГ'!D1005
 * @param {string}     resultSheetName     "КАТАЛОГ"
 * @param {string}     keyRowsRange        "1005:1009"
 * @param {number}     editCol             6
 * @param {number}     sourceKeyCol        3
 * @param {number}     headerRow           5
 * @param {number}     startCol            6
 * @param {number}     maxOffset           5
 * @param {number}     destStartCol        3
 * @param {string}     ignoredHeadersJson  "[\"Результати та перевірка\",\"Хар-ки пристроїв\"]"
 * @return {string}                        "OK"
 */
function CFG_EditCatalog(triggerCellA1,
                         resultSheetName,
                         keyRowsRange,
                         editCol,
                         sourceKeyCol,
                         headerRow,
                         startCol,
                         maxOffset,
                         destStartCol,
                         ignoredHeadersJson) {
  return "OK";
}

/**
 * @customfunction
 * =CFG_InputIdCatalog(
 *   "CRUD КАТАЛОГ";
 *   "КАТАЛОГ";
 *   "1005:1009";
 *   6;
 *   "[F:N;CM:DI;DM:GF;GH:GW]";
 *   "[DH]";
 *   '["Результати та перевірка","Хар-ки пристроїв"]'
 * )
 */
function CFG_InputIdCatalog(sourceSheetName,
                            resultSheetName,
                            targetRowsRange,
                            triggerCol,
                            blockRanges,
                            ignoreColsRanges,
                            ignoredHeadersJson) {
  return "OK";
}

/**
 * @customfunction
 * =CFG_DeleteCatalogRow(
 *   'CRUD КАТАЛОГ'!C3;
 *   'CRUD КАТАЛОГ'!D1010
 * )
 */
function CFG_DeleteCatalogRow(triggerSheetAnyCell, triggerCheckBoxA1) {
  return "OK";
}
