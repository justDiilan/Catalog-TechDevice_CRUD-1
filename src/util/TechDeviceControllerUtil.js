function buildMappedRow(rowData, calcHeaders, resultHeaders) {
    const newRow = new Array(resultHeaders.length).fill("");

    const pairTracker = {};
    const repeatHeaderTracker = {};

    for (let i = 0; i < resultHeaders.length; i++) {
        const header = resultHeaders[i];

        if (header === "Заповнити при наслідуванні" && resultHeaders[i + 1] === "Не можна перевизначити при наслідуванні") {
            pairTracker[header] = pairTracker[header] || 0;
            const occ = pairTracker[header];
            let idx = -1;

            for (let j = 0, found = 0; j < calcHeaders.length - 1; j++) {
                if (
                    calcHeaders[j] === header &&
                    calcHeaders[j + 1] === "Не можна перевизначити при наслідуванні"
                ) {
                    if (found === occ) {
                        idx = j;
                        break;
                    }
                    found++;
                }
            }

            if (idx !== -1) {
                newRow[i] = rowData[idx];
                newRow[i + 1] = rowData[idx + 1];
            }

            pairTracker[header]++;
            i++;
        } else {
            repeatHeaderTracker[header] = repeatHeaderTracker[header] || 0;
            const occ = repeatHeaderTracker[header];
            let idx = -1;

            for (let j = 0, found = 0; j < calcHeaders.length; j++) {
                if (calcHeaders[j] === header) {
                    if (found === occ) {
                        idx = j;
                        break;
                    }
                    found++;
                }
            }

            if (idx !== -1) newRow[i] = rowData[idx];
            repeatHeaderTracker[header]++;
        }
    }

    return newRow;
}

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

function clearPreviousFormatting(sheet, rowIndices, startCol = 9) {
    const totalCols = sheet.getLastColumn() - startCol + 1;
    rowIndices.forEach(row => {
        sheet.getRange(row, startCol, 1, totalCols).setBackground(null);
    });
}

/**
 * Парсинг введення номерів рядків (дублює логіку з addMultipleRowsByPrompt,
 * але з урахуванням меж 1–5)
 */
function parseRowRangeInput(input, baseRow, maxRowOffset) {
    input = input.replace(/і/g, ",").replace(/ /g, "");
    const parts = input.split(",");
    const indices = new Set();
    for (let part of parts) {
        if (/^\d+$/.test(part)) {
            const num = parseInt(part, 10);
            if (num >= 1 && num <= maxRowOffset) indices.add(baseRow + num - 1);
        } else if (/^(\d+)[\:-](\d+)$/.test(part)) {
            const [, start, end] = part.match(/(\d+)[\:-](\d+)/);
            let s = parseInt(start, 10), e = parseInt(end, 10);
            if (s > e) [s, e] = [e, s];
            for (let i = s; i <= e; i++) {
                if (i >= 1 && i <= maxRowOffset) indices.add(baseRow + i - 1);
            }
        }
    }
    return Array.from(indices).sort((a, b) => a - b);
}

function columnLetterToNumber(letter) {
    let col = 0;
    letter = letter.toUpperCase();
    for (let i = 0; i < letter.length; i++) {
        col = col * 26 + (letter.charCodeAt(i) - 'A'.charCodeAt(0) + 1);
    }
    return col;
}