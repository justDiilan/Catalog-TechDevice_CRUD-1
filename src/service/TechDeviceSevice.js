const TechDeviceService = {
        /**
         * Adds tech devices from CRUD to result sheet.
         * @param {number[]} selectedRows — абсолютні індекси рядків, напр. [274, 275]
         * @param {{
         *   baseRow: number,
         *   headerRow: number,
         *   calcSheetName: string,
         *   resultSheetName: string,
         *   maxOffset: number
         * }} config — параметри, передані з контролера
         */
        addTechDevices(selectedRows, config) {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            const ui = SpreadsheetApp.getUi();

            const calcSheet = ss.getSheetByName(config.calcSheetName);
            const resultSheet = ss.getSheetByName(config.resultSheetName);

            const calcHeaders = calcSheet
                .getRange(config.headerRow, 1, 1, calcSheet.getLastColumn())
                .getValues()[0].map(h => h.trim());
            const resultHeaders = resultSheet
                .getRange(config.headerRow, 1, 1, resultSheet.getLastColumn())
                .getValues()[0].map(h => h.trim());

            const idColResult = resultHeaders.indexOf("Чернетка назва тех пристрій");
            const existingNames = new Set(
                resultSheet
                    .getRange(config.headerRow + 1, idColResult + 1, resultSheet.getLastRow() - config.headerRow)
                    .getValues()
                    .flat()
                    .filter(Boolean)
            );

            // ✅ Валідація по колонці C
            const validationValues = calcSheet
                .getRange(`C${config.baseRow}:C${config.baseRow + config.maxOffset - 1}`)
                .getValues()
                .flat();

            const invalidIndices = selectedRows.filter(row => {
                const rel = row - config.baseRow;
                return validationValues[rel] === false;
            });

            if (invalidIndices.length) {
                highlightValidationErrors(calcSheet, invalidIndices);
                invalidIndices.forEach(idx => highlightHeaderPairErrors(calcSheet, idx));
                ui.alert(
                    "❌ Validation error!",
                    "Some of the selected rows contain invalid data. Please fix and retry.",
                    ui.ButtonSet.OK
                );
                return;
            } else {
                clearPreviousFormatting(calcSheet, selectedRows); // очищення O:IM
            }

            // ✅ Додавання даних
            const rowsToAdd = [];
            let skippedCount = 0;

            for (const row of selectedRows) {
                const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
                const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

                if (existingNames.has(deviceName)) {
                    skippedCount++;
                    continue;
                }

                const newRow = buildMappedRow(rowData, calcHeaders, resultHeaders);
                rowsToAdd.push(newRow);
            }

            if (!rowsToAdd.length) {
                ui.alert("Усі рядки були пропущені: або поза діапазоном, або вже існують у 'Д пристроїв'.");
                return;
            }

            const insertStartRow = resultSheet.getLastRow() + 1;
            resultSheet.getRange(insertStartRow, 1, rowsToAdd.length, resultHeaders.length).setValues(rowsToAdd);

            ui.alert(`✅ Додано ${rowsToAdd.length} рядків. Пропущено ${skippedCount}.`);
        },


        getSourceDataByKey({inputValue, config}) {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            const sourceSheet = ss.getSheetByName(config.resultSheetName);

            const sourceHeaders = sourceSheet.getRange(config.headerRow, 1, 1, sourceSheet.getLastColumn()).getValues()[0];
            const idColIndex = sourceHeaders.indexOf("Чернетка назва тех пристрій");
            if (idColIndex === -1) {
                SpreadsheetApp.getUi().alert("Колонку 'Чернетка назва тех пристрій' не знайдено в '" + config.resultSheetName + "'.");
                return null;
            }

            const sourceData = sourceSheet.getRange(1, idColIndex + 1, sourceSheet.getLastRow()).getValues();

            const foundRowIndex = sourceData.findIndex(row => (row[0] || "").toString().trim() === inputValue);

            if (foundRowIndex === -1) return null;

            // повертаємо повний рядок із джерела
            return sourceSheet.getRange(foundRowIndex + 1, 1, 1, sourceSheet.getLastColumn()).getValues()[0];
        }
    }
;

function updateTechDevices() {
    const ss = SpreadsheetApp.getActive();
    const crudSheet = ss.getSheetByName('CRUD Д пристроїв');
    const resultSheet = ss.getSheetByName('Д пристроїв');

    const HEADER_ROW = 5;
    const BASE_ROW = 279;    // де починаються 5 «чернеткових» рядків
    const MAX_ROW_OFFSET = 5;      // 1…5
    const SENSOR_HEADERS = [
        'Дискретний', 'Що вимірюємо', 'Формула речовинин яку вимірюємо',
        'спрощена назва', 'Міжнаролдне позначення одиниці виміру',
        'Міжнародна назва одиинці виміру українськаою'
    ];

    /* ➊ Дізнаємося, які саме рядки обрав користувач у контролері.
          Тут приклад: беремо всі 5. За потреби передайте список
          рядків як аргумент updateTechDevices(selectedRows). */
    const selectedRows = Array.from({length: MAX_ROW_OFFSET},
        (_, i) => BASE_ROW + i);         // 279…283

    /* ➋ Підготовка індексних мап */
    const crudHeaders = crudSheet.getRange(HEADER_ROW, 1, 1, crudSheet.getLastColumn()).getValues()[0].map(h => h.trim());
    const resultHeaders = resultSheet.getRange(HEADER_ROW, 1, 1, resultSheet.getLastColumn()).getValues()[0].map(h => h.trim());

    const idCrud = crudHeaders.indexOf('Чернетка назва тех пристрій');
    const autoCrud = crudHeaders.indexOf('Назва автоматична');
    const idResult = resultHeaders.indexOf('Чернетка назва тех пристрій');

    if (idCrud === -1 || idResult === -1 || autoCrud === -1) {
        throw new Error('Не знайдено ключові колонки в заголовках.');
    }

    /* сенсор-залежні та «Маска» позиційно */
    const mapIdx = (headers, key) => headers.map((h, i) => h === key ? i : -1).filter(i => i !== -1);
    const crudMaskIdx = mapIdx(crudHeaders, 'Маска');
    const resultMaskIdx = mapIdx(resultHeaders, 'Маска');

    const crudSensorMap = SENSOR_HEADERS.reduce((m, h) => ({...m, [h]: mapIdx(crudHeaders, h)}), {});
    const resultSensorMap = SENSOR_HEADERS.reduce((m, h) => ({...m, [h]: mapIdx(resultHeaders, h)}), {});

    /* ➌ Проходимо вибрані рядки */
    let updated = 0;
    selectedRows.forEach(rowNum => {
        const crudRow = crudSheet.getRange(rowNum, 1, 1, crudHeaders.length).getValues()[0];
        const key = crudRow[idCrud]?.toString().trim();
        if (!key) return;                                      // порожня чернетка – пропускаємо

        /* знайти відповідний рядок у «Д пристроїв» */
        const ids = resultSheet.getRange(HEADER_ROW + 1, idResult + 1, resultSheet.getLastRow() - HEADER_ROW).getValues();
        const idx = ids.findIndex(r => r[0]?.toString().trim() === key);
        if (idx === -1) return;

        const resRowA1 = HEADER_ROW + 1 + idx;
        const resRow = resultSheet.getRange(resRowA1, 1, 1, resultHeaders.length).getValues()[0];

        /* копіюємо прості колонки (крім сенсор-залежних і "Маска") */
        resultHeaders.forEach((h, i) => {
            if (h === 'Маска' || SENSOR_HEADERS.includes(h)) return;
            const srcIdx = crudHeaders.indexOf(h);
            if (srcIdx !== -1) resRow[i] = crudRow[srcIdx];
        });
        resRow[idResult] = crudRow[autoCrud];                  // оновлюємо auto-name

        /* "Маска" – позиційно */
        resultMaskIdx.forEach((resIdx, pos) => {
            const srcIdx = crudMaskIdx[pos];
            if (srcIdx !== undefined) resRow[resIdx] = crudRow[srcIdx];
        });

        /* сенсор-залежні */
        for (let s = 0; s < 6; s++) {
            const sensorCol = `Сенсор (тип) ${s + 1}`;
            if (!crudRow[crudHeaders.indexOf(sensorCol)]) continue;

            SENSOR_HEADERS.forEach(h => {
                const srcIdx = crudSensorMap[h][s];
                const resIdx = resultSensorMap[h][s];
                if (srcIdx !== undefined && resIdx !== undefined)
                    resRow[resIdx] = crudRow[srcIdx];
            });
        }

        resultSheet.getRange(resRowA1, 1, 1, resRow.length).setValues([resRow]);
        updated++;
        /* за бажанням: crudSheet.getRange(rowNum,1,1,crudHeaders.length-1).clearContent(); */
    });

    SpreadsheetApp.getUi().alert(
        updated ? `✅ Оновлено: ${updated}` : '⚠️ Жодного пристрою не оновлено.'
    );
}