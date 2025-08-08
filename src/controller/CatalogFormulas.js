/**
 * @customfunction
 * =CFG_AddRowCatalog(
 *     triggerSheetAnyCell;  // 0) 'CRUD КАТАЛОГ'!D1000
 *     triggerCheckBoxCell;  // 1) 'КАТАЛОГ'!D1001
 *     headerRow;            // 2) номер строки заголовков на «КАТАЛОГ»
 *     baseRow;              // 3) первая строка для вставки новых
 *     startCol;             // 4) первый столбец блока на CRUD-листе
 *     triggerCol;           // 5) столбец чек-боксов на CRUD-листе
 *     destInsertCol;        // 6) куда вставлять новые строки (число столбца)
 *     blockRanges          // 7) строка вида "[F:N;CM:DI;…]" с диапазонами колонок
 * )
 */
function CFG_AddRowCatalog(
    triggerSheetAnyCell,
    triggerCheckBoxCell,
    headerRow,
    baseRow,
    startCol,
    triggerCol,
    destInsertCol,
    blockRanges
) {
  return "OK";
}

/**
 * @customfunction
 * =CFG_EditCatalog(
 *     triggerSheetAnyCell;  // 0) 'CRUD КАТАЛОГ'!D1005
 *     sourceSheet;          // 1) "КАТАЛОГ"
 *     keyRows;              // 2) "1005:1009"
 *     editCol;              // 3) 6
 *     sourceKeyCol;         // 4) 3
 *     headerRow;            // 5) 5
 *     startCol;             // 6) 6
 *     ignoreCols            // 7) строка вида "[BV]" или "[C:E;H:H]"
 * )
 */
function CFG_EditCatalog(
    triggerSheetAnyCell,
    sourceSheet,
    keyRows,
    editCol,
    sourceKeyCol,
    headerRow,
    startCol,
    ignoreCols
) {
  return "OK";
}


/**
 * @customfunction
 * =CFG_InputIdCatalog(
 *    triggerSheetAnyCell;  // 'CRUD КАТАЛОГ'!F1005
 *    sourceSheet;          // "КАТАЛОГ"
 *    targetRows;           // "1005:1009"
 *    triggerCol;           // 6
 *    headerRow;            // 5
 *    sourceKeyCol;         // 3
 *    blockRanges;          // "[F:N;O:O;P:CJ;CK:DK;DM:HC]"
 *    ignoreCols            // "[DH]"
 * )
 */
function CFG_InputIdCatalog(
    triggerSheetAnyCell,
    sourceSheet,
    targetRows,
    triggerCol,
    headerRow,
    sourceKeyCol,
    blockRanges,
    ignoreCols
) {
  return "OK";
}

/**
 * @customfunction
 * =CFG_DeleteCatalogRow(
 *     triggerCheckBoxCell   // 'CRUD КАТАЛОГ'!D1005
 * )
 */
function CFG_DeleteCatalogRow(triggerCheckBoxCell) {
  return "OK";
}