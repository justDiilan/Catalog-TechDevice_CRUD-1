/**
 * ClearUtil <p>
 * Utility functions for clearing rows, columns, and formatting in Google Sheets.
 */
const ClearUtil = {
    /**
     * Очищає весь рядок від початку до кінця у вказаному листі
     */
    clearRowContent(sheet, row) {
        const lastColumn = sheet.getLastColumn();
        sheet.getRange(row, 1, 1, lastColumn).clearContent();
    },

    clearPreviousFormatting(sheet, rowIndices, startCol = 9) {
        const totalCols = sheet.getLastColumn() - startCol + 1;
        rowIndices.forEach(row => {
            sheet.getRange(row, startCol, 1, totalCols).setBackground(null);
        });
    }
}