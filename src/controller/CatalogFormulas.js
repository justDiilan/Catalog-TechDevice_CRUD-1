/**
 * @customfunction
 * @param {A1Notation} triggerRangeA1     'CRUD КАТАЛОГ'!D1000
 * @param {A1Notation} resultTriggerCellA1 'КАТАЛОГ'!D1001
 * @param {number}     headerRow
 * @param {number}     baseRow
 * @param {number}     maxOffset
 * @param {number}     startCol
 * @param {number}     triggerCol
 * @param {number}     keyOffset
 * @param {number}     destInsertCol
 * @param {string}     blockRanges
 * @param {string}     ignoredHeadersJson
 * @return {string}   "OK"
 */
function CFG_AddRowCatalog(
    triggerRangeA1,
    resultTriggerCellA1,
    headerRow,
    baseRow,
    maxOffset,
    startCol,
    triggerCol,
    keyOffset,
    destInsertCol,
    blockRanges,
    ignoredHeadersJson
) {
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

// /**
//  * @customfunction
//  * @param {A1Notation} triggerRangeA1     'CRUD КАТАЛОГ'!D1000
//  * @param {string}     resultSheetName    "КАТАЛОГ"
//  * @param {string}     targetRowsRange    "1000:1004"
//  * @param {number}     triggerCol         4
//  * @param {number}     headerRow          5
//  * @param {number}     sourceKeyCol       3
//  * @param {string}     outputCellA1       "H3"
//  * @param {string}     ignoredHeadersJson JSON-массив
//  * @return {string}                      "OK"
//  */
// function CFG_InputIdCatalog(
//     triggerRangeA1,
//     resultSheetName,
//     targetRowsRange,
//     triggerCol,
//     headerRow,
//     sourceKeyCol,
//     outputCellA1,
//     ignoredHeadersJson
// ) {
//   return "OK";
// }

/**
 * @customfunction
 * @param {A1Notation} triggerAnyCell    Любая клетка на CRUD-листе
 * @param {A1Notation} triggerCheckA1   Чек-бокс-ячейка
 * @param {string}     resultSheetName  Имя листа «КАТАЛОГ»
 * @param {number}     keyCol           Колонка в CRUD, где Артикул (F→6)
 * @return {string}                     Всегда "OK"
 */
function CFG_DeleteCatalogRow(triggerAnyCell, triggerCheckA1, resultSheetName, keyCol) {
  return "OK";
}