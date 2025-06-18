const TechDeviceService = {
        updateTechDevices(selectedRows, config) {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            const calcSheet = ss.getSheetByName(config.calcSheetName);
            const resultSheet = ss.getSheetByName(config.resultSheetName);

            const headerRow = config.headerRow;
            const baseRow = config.baseRow;

            const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0];
            const calcHeaders = calcSheet.getRange(headerRow, 9, 1, calcSheet.getLastColumn() - 8).getValues()[0];

            const idColInResult = resultHeaders.indexOf("Чернетка назва тех пристрій");
            if (idColInResult === -1) {
                throw new Error("Колонку 'Чернетка назва тех пристрій' не знайдено в аркуші 'Д пристроїв'");
            }

            const resultData = resultSheet.getRange(headerRow + 1, 1, resultSheet.getLastRow() - headerRow, resultHeaders.length).getValues();

            const excludeHeaders = [
                "Всі сенсори Тести+валідація",
                "ТЕХ Результат Всі сенсори",
                "Дискретний",
                "Що вимірюємо",
                "Формула речовинин яку вимірюємо",
                "спрощена назва",
                "Міжнаролдне позначення одиниці виміру",
                "Міжнародна назва одиинці виміру українськаою"
            ];

            const dupHeaders = [
                "Маска",
                "Заповнити при наслідуванні",
                "Не можна перевизначити при наслідуванні"
            ];

            const collectIdx = (headers, header) =>
                headers.map((h, i) => h === header ? i : -1).filter(i => i !== -1);

            const idxMap = {};
            dupHeaders.forEach(h => {
                idxMap[`r_${h}`] = collectIdx(resultHeaders, h);
                idxMap[`c_${h}`] = collectIdx(calcHeaders, h);
            });

            let successCount = 0;

            for (const rowOffset of selectedRows) {
                const rowNum = baseRow + rowOffset - 1;
                const rowData = calcSheet.getRange(rowNum, 9, 1, calcHeaders.length).getValues()[0];
                const techId = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

                if (!techId) continue;

                const matchIdx = resultData.findIndex(r => (r[idColInResult] || "").toString().trim() === techId.toString().trim());
                if (matchIdx === -1) continue;

                const updateRow = new Array(resultHeaders.length).fill("");

                for (let i = 0; i < resultHeaders.length; i++) {
                    const header = resultHeaders[i];

                    if (excludeHeaders.includes(header)) {
                        updateRow[i] = "";
                        continue;
                    }

                    if (dupHeaders.includes(header)) {
                        const pos = idxMap[`r_${header}`].indexOf(i);
                        const srcIdx = idxMap[`c_${header}`][pos];
                        updateRow[i] = srcIdx !== undefined ? rowData[srcIdx] : "";
                        continue;
                    }

                    const srcIdx = calcHeaders.indexOf(header);
                    updateRow[i] = srcIdx !== -1 ? rowData[srcIdx] : "";
                }

                resultSheet.getRange(headerRow + 1 + matchIdx, 1, 1, updateRow.length).setValues([updateRow]);
                successCount++;
            }

            return {successCount};
        }
    }
;