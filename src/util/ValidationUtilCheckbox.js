const ValidationUtil = {
  highlightInvalidCheckboxes(sheet, rowIndex) {
    const bgColor = "#fff475"; // 🟡 Жовтий
    const lastCol = sheet.getLastColumn();

    for (let col = 1; col <= lastCol; col++) {
      const cell = sheet.getRange(rowIndex, col);
      const val = cell.getValue();
      const validation = cell.getDataValidation();

      const isCheckbox = validation &&
        validation.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;

      if (isCheckbox && val !== true && val !== false) {
        cell.setBackground(bgColor);
      }
    }
  },

  areCheckboxesValid(sheet, rowIndex) {
    const lastCol = sheet.getLastColumn();

    for (let col = 1; col <= lastCol; col++) {
      const cell = sheet.getRange(rowIndex, col);
      const val = cell.getValue();
      const validation = cell.getDataValidation();

      const isCheckbox = validation &&
        validation.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;

      if (isCheckbox && val !== true && val !== false) {
        return false;
      }
    }

    return true;
  }
};
