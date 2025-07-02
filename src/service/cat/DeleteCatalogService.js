function deleteFromCrud_cat() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crudSheet = ss.getSheetByName("CRUD КАТАЛОГ");
  const resultSheet = ss.getSheetByName("КАТАЛОГ");
  const headerRow = 5;
  const baseRow = 1005;
  const maxRowOffset = 5;
  const idColName = "Артикул";

  const response = ui.prompt("Видалення пристрою", "Введіть номер рядка для видалення (1–5)", ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;

  const selectedRowNum = parseInt(response.getResponseText().trim());
  if (isNaN(selectedRowNum) || selectedRowNum < 1 || selectedRowNum > maxRowOffset) {
    ui.alert("Введено некоректний номер. Дозволено 1–5.");
    return;
  }

  const crudRow = baseRow + selectedRowNum - 1;

  const crudHeaders = crudSheet.getRange(headerRow, 1, 1, crudSheet.getLastColumn()).getValues()[0];
  const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0];

  const idColCrud = crudHeaders.indexOf(idColName);
  const idColResult = resultHeaders.indexOf(idColName);

  if (idColCrud === -1 || idColResult === -1) {
    ui.alert("Колонка 'Артикул' не знайдена.");
    return;
  }

  const idValue = crudSheet.getRange(crudRow, idColCrud + 1).getValue().toString().trim();
  if (!idValue) {
    ui.alert("У вибраному рядку немає значення 'Артикул'.");
    return;
  }

  const resultIds = resultSheet.getRange(headerRow + 1, idColResult + 1, resultSheet.getLastRow() - headerRow).getValues().flat();
  const rowIndexInResult = resultIds.findIndex(v => (v || "").toString().trim() === idValue);

  if (rowIndexInResult === -1) {
    ui.alert(`Пристрій \"${idValue}\" не знайдено у \"КАТАЛОГ\".`);
    return;
  }

  try {
    resultSheet.deleteRow(headerRow + 1 + rowIndexInResult);

    // Очищаємо CRUD-рядок після видалення, окрім колонки A
    crudSheet.getRange(crudRow, 2, 1, crudHeaders.length - 1).clearContent();

    ui.alert(`✅ Пристрій \"${idValue}\" видалено успішно.`);
    CatalogLog(
        OperationType.DELETE,
        StatusType.SUCCESS,
        `Deleted device with Артикул ${idValue}`
        );
  } catch (e) {
    CatalogLog(
        perationType.DELETE,
        StatusType.ERROR,
        `Error deleting Артикул ${idValue}: ${e.message}`
        );
    throw e;
  }
}
