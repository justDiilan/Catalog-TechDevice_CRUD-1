function highlightValidationErrors(sheet, invalidIndices) {
    const startCol = 15; // O
    const checkRow = sheet.getRange(6, startCol, 1, sheet.getLastColumn() - startCol + 1).getValues()[0];

    checkRow.forEach((checked, colIdx) => {
        if (checked === true) {
            invalidIndices.forEach(idx => {
                const cell = sheet.getRange(idx, colIdx + startCol);
                if (cell.getValue() === "") {
                    cell.setBackground('#FFCCCC');
                }
            });
        }
    });
}

function highlightHeaderPairErrors(sheet, row) {
    const headerRow = 5;
    const startCol = 15;
    const endCol = sheet.getLastColumn();

    const headers = sheet.getRange(headerRow, startCol, 1, endCol - startCol + 1).getValues()[0];
    const rowValues = sheet.getRange(row, startCol, 1, endCol - startCol + 1).getValues()[0];

    for (let col = 0; col < headers.length - 1; col++) {
        if (
            headers[col] === "Заповнити при наслідуванні" &&
            headers[col + 1] === "Не можна перевизначити при наслідуванні" &&
            rowValues[col] === rowValues[col + 1]
        ) {
            sheet.getRange(row, col + startCol).setBackground('#FFCCCC');
            sheet.getRange(row, col + startCol + 1).setBackground('#FFCCCC');
        }
    }
}