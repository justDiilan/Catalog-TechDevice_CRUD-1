/**
 * Удаляет из «КАТАЛОГ» строку, в которой указан артикул CRUD-формы,
 * и очищает эту CRUD-строку целиком.
 */
function deleteByRow_cat(crudRow) {
  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const crudSheet   = ss.getSheetByName('CRUD КАТАЛОГ');
  const resultSheet = ss.getSheetByName('КАТАЛОГ');
  const HDR_ROW     = 5;      // строка заголовков
  const ID_COL_CRUD = 6;      // F → колонка с «Артикулом» на CRUD-листe
  const ID_NAME     = 'Артикул';

  // 1) Читаем артикул из CRUD-формы
  const id = crudSheet
      .getRange(crudRow, ID_COL_CRUD)
      .getValue()
      .toString()
      .trim();
  if (!id) {
    SpreadsheetApp.getUi().alert('У цій строкі немає Артикулу для видалення.');
    return;
  }

  // 2) Находим этот артикул в листе «КАТАЛОГ»
  const resHdr = resultSheet
      .getRange(HDR_ROW, 1, 1, resultSheet.getLastColumn())
      .getValues()[0];
  const idColRes = resHdr.indexOf(ID_NAME);
  if (idColRes === -1) {
    SpreadsheetApp.getUi().alert('Не знайдено колонку «Артикул» в «КАТАЛОГ».');
    return;
  }
  const ids = resultSheet
      .getRange(HDR_ROW + 1, idColRes + 1, resultSheet.getLastRow() - HDR_ROW)
      .getValues()
      .flat()
      .map(v => v.toString().trim());
  const resIdx = ids.indexOf(id);
  if (resIdx < 0) {
    SpreadsheetApp.getUi().alert(`Артикул «${id}» не знайдений у «КАТАЛОГ».`);
    return;
  }

  // 3) Удаляем строку в «КАТАЛОГ»
  resultSheet.deleteRow(HDR_ROW + 1 + resIdx);

  // 4) Очищаем всю CRUD-строку (все столбцы)
  const lastCol = crudSheet.getLastColumn();
  crudSheet.getRange(crudRow, 1, 1, lastCol).clearContent();

  // 5) Логируем операцию
  CatalogLog(
      OperationType.DELETE,
      StatusType.SUCCESS,
      `Deleted Артикул «${id}» from row ${HDR_ROW + 1 + resIdx}`
  );
}