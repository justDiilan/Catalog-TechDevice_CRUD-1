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
 * =CFG_EditCatalog(
 *   'CRUD КАТАЛОГ'!D4;
 *   "КАТАЛОГ";
 *   "1005:1009";
 *   11;
 *   5;
 *   1;
 *   '["Результати та перевірка","Хар-ки пристроїв"]'
 * )
 */
function CFG_EditCatalog(triggerCellA1,
                         resultSheetName,
                         keyRowsRange,
                         editCol,
                         headerRow,
                         startCol,
                         maxOffset,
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
