/**
 * Highlights cells that should not be empty according to the moderator's settings (based on checkboxes).
 * @param {Sheet} sheet - The sheet to check.
 * @param {Array} rowsToCheck - List of row indices to check.
 * @param {number} startCol - The column where the validation starts.
 * @param {number} checkRowNum - The row number where the checkboxes are located (default is 6).
 */
function highlightFieldsWithRequiredValues(sheet, rowsToCheck, startCol, checkRowNum = 6) {
    // Отримуємо значення з рядка, де знаходяться галочки (за замовчуванням 6-й рядок)
    const checkRow = sheet.getRange(checkRowNum, startCol, 1, sheet.getLastColumn() - startCol + 1).getValues()[0];

    // Перебираємо всі значення в checkRow (галочки)
    checkRow.forEach((checked, colIdx) => {
        // Якщо галочка встановлена на true (модератор вказав, що поле повинно бути заповнене)
        if (checked === true) {
            // Перевіряємо індекси рядків, де повинні бути значення
            rowsToCheck.forEach(idx => {
                const cell = sheet.getRange(idx, colIdx + startCol);

                // Якщо клітинка порожня
                if (cell.getValue() === "") {
                    // Підсвічуємо клітинку червоним
                    cell.setBackground('#FFCCCC');
                }
            });
        }
    });
}