const ValidationUtil = {
  /**
   * Підсвічує всі клітинки, де чекбокс має невалідне значення (не TRUE і не FALSE).
   * Це включає пусті, текстові, числові чи інші типи значень.
   */
  highlightInvalidCheckboxes(sheet, rowIndex, checkboxCols) {
    const bgColor = "#fdd"; // світло-рожевий для помилок

    checkboxCols.forEach(col => {
      const cell = sheet.getRange(rowIndex, col);
      const val = cell.getValue();
      if (val !== true && val !== false) {
        cell.setBackground(bgColor);
      }
    });
  },

  /**
   * Перевіряє, чи всі чекбокси вказаних колонок мають значення true або false.
   * Повертає false, якщо хоча б одне значення інше (наприклад, текст, число, порожнє).
   */
  areCheckboxesValid(sheet, rowIndex, checkboxCols) {
    return checkboxCols.every(col => {
      const val = sheet.getRange(rowIndex, col).getValue();
      return val === true || val === false;
    });
  }
};
