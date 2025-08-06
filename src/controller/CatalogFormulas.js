/**
 * @customfunction
 * =CFG_AddRowCatalog(triggerSheetAnyCell; triggerCheckBox)
 */
function CFG_AddRowCatalog(triggerSheetAnyCell, triggerCheckBox) {
  return "OK";
}

/**
 * @customfunction
 * =CFG_EditCatalog(triggerSheetAnyCell; triggerCheckBox)
 */
function CFG_EditCatalog(triggerSheetAnyCell, triggerCheckBox) {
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
 * =CFG_DeleteCatalogRow(triggerSheetAnyCell; triggerCheckBox)
 */
function CFG_DeleteCatalogRow(triggerSheetAnyCell, triggerCheckBox) {
  return "OK";
}