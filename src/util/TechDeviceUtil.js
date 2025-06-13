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