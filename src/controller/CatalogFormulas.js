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
 *    triggerSheetAnyCell;      // e.g. 'CRUD КАТАЛОГ'!F1005
 *    sourceSheet;              // e.g. "КАТАЛОГ"
 *    targetRows;               // e.g. "1005:1009"
 *    triggerCol;               // e.g. 6
 *    headerRow;                // e.g. 5
 *    sourceKeyCol;             // e.g. 3
 *    blockRanges;              // e.g. "[F:N;O:O;P:CJ;CK:DK;DM:HC]"
 *    ignoreCols;               // e.g. "[DH]"
 *    sheetsList               // e.g. ["Результати та перевірка","Хар-ки пристроїв"]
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
    ignoreCols,
    sheetsList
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