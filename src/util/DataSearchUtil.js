const DataSearchUtil = {
    findRowByValueInColumn(sheet, value, columnIndex) {
        const lastRow = sheet.getLastRow();
        const values = sheet.getRange(1, columnIndex, lastRow, 1).getValues();

        for (let i = 0; i < values.length; i++) {
            const currentValue = (values[i][0] || "").toString().trim();
            if (currentValue === value) {
                return i + 1;
            }
        }

        return null;
    }
};