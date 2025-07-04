const ValidationUtil = {
  highlightInvalidCheckboxes(sheet, rowIndex, headerRowIndex) {
    const bgColor = "#d33682";
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRowIndex, 1, 1, lastCol).getValues()[0];

    // 🟢 Список колонок, які точно є чекбоксами
    const forceCheckboxCols = [20, 21, 22, 23, 24, 25, 26, 27, 28, 29];

    for (let col = 1; col <= lastCol; col++) {
      const cell = sheet.getRange(rowIndex, col);
      const val = cell.getValue();

      const isLikelyCheckbox =
        typeof val === "boolean" ||
        forceCheckboxCols.includes(col); // ручне визначення

      if (isLikelyCheckbox && val !== true && val !== false) {
        cell.setBackground(bgColor);
      }
    }
  },

  areCheckboxesValid(sheet, rowIndex, headerRowIndex) {
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRowIndex, 1, 1, lastCol).getValues()[0];

    const forceCheckboxCols = [20, 21, 22, 23, 24, 25, 26, 27, 28, 29];

    for (let col = 1; col <= lastCol; col++) {
      const val = sheet.getRange(rowIndex, col).getValue();

      const isLikelyCheckbox =
        typeof val === "boolean" ||
        forceCheckboxCols.includes(col);

      if (isLikelyCheckbox && val !== true && val !== false) {
        return false;
      }
    }
    return true;
  }
};
