const ValidationUtil = {
  /**
   * Підсвічує всі клітинки у вказаному рядку, які виглядають як чекбокси,
   * але не мають значень true або false.
   */
  highlightInvalidCheckboxes(sheet, rowIndex, headerRowIndex) {
    const bgColor = "#d33682";
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRowIndex, 1, 1, lastCol).getValues()[0];

    for (let col = 1; col <= lastCol; col++) {
      const header = headers[col - 1].toString().toLowerCase();
      const cell = sheet.getRange(rowIndex, col);
      const val = cell.getValue();

      const isLikelyCheckbox =
        typeof val === "boolean" ||
        header.includes("checkbox") ||
        header.includes("чек") ||
        header.includes("прапорець") ||
        header.includes("галочка");

      if (isLikelyCheckbox && val !== true && val !== false) {
        cell.setBackground(bgColor);
      }
    }
  },

  /**
   * Перевіряє, чи всі клітинки, що виглядають як чекбокси у вказаному рядку,
   * мають значення true або false.
   */
  areCheckboxesValid(sheet, rowIndex, headerRowIndex) {
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRowIndex, 1, 1, lastCol).getValues()[0];

    for (let col = 1; col <= lastCol; col++) {
      const header = headers[col - 1].toString().toLowerCase();
      const val = sheet.getRange(rowIndex, col).getValue();

      const isLikelyCheckbox =
        typeof val === "boolean" ||
        header.includes("checkbox") ||
        header.includes("чек") ||
        header.includes("прапорець") ||
        header.includes("галочка");

      if (isLikelyCheckbox && val !== true && val !== false) {
        return false;
      }
    }
    return true;
  }
};
