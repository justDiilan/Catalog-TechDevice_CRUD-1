function addMultipleRowsByPrompt2() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const calcSheet = ss.getSheetByName("CRUD Д пристроїв");
  const resultSheet = ss.getSheetByName("Д пристроїв");
  const headerRow = 5;
  const baseRow = 274;
  const maxInputRow = 5;

/** ВИНЕСТИ У КОНТРОЛЕР ЛОІГКУ ЗБОРУ ЯКІ РЯДКИ ДОДАТИ */
  const response = ui.prompt("Які рядки додати?", "Введіть номери рядків (наприклад: 1, 3:4 і 5)", ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;

  const input = response.getResponseText();
  const rawIndices = parseInputToIndices_prist2(input, baseRow);
  const filteredIndices = rawIndices.filter(idx => {
    const relative = idx - baseRow + 1;
    return relative >= 1 && relative <= maxInputRow;
  });

  if (!filteredIndices.length) {
    ui.alert("Усі введені номери поза дозволеним діапазоном (1–5).");
    return;
  }

  const calcHeaders = calcSheet.getRange(headerRow, 1, 1, calcSheet.getLastColumn()).getValues()[0].map(h => h.trim());
  const resultHeaders = resultSheet.getRange(headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0].map(h => h.trim());

  const existingNames = new Set(
    resultSheet.getRange(headerRow + 1, resultHeaders.indexOf("Чернетка назва тех пристрій") + 1, resultSheet.getLastRow())
      .getValues().flat().filter(Boolean)
  );

  const rowsToAdd = [];
  let skippedCount = 0;

  for (let row of filteredIndices) {
    const rowData = calcSheet.getRange(row, 1, 1, calcHeaders.length).getValues()[0];
    const newRow = new Array(resultHeaders.length).fill("");

    const deviceName = rowData[calcHeaders.indexOf("Чернетка назва тех пристрій")];

    if (existingNames.has(deviceName)) {
      skippedCount++;
      continue;
    }

    const pairTracker = {};
    const repeatHeaderTracker = {};

    for (let i = 0; i < resultHeaders.length; i++) {
      const header = resultHeaders[i];

      if (header === "Заповнити при наслідуванні" && resultHeaders[i + 1] === "Не можна перевизначити при наслідуванні") {
        pairTracker[header] = pairTracker[header] || 0;

        let pairOccurrence = pairTracker[header];
        let calcPairIndex = -1;

        for (let j = 0, occurrence = 0; j < calcHeaders.length - 1; j++) {
          if (calcHeaders[j] === header && calcHeaders[j + 1] === "Не можна перевизначити при наслідуванні") {
            if (occurrence === pairOccurrence) {
              calcPairIndex = j;
              break;
            }
            occurrence++;
          }
        }

        if (calcPairIndex !== -1) {
          newRow[i] = rowData[calcPairIndex];
          newRow[i + 1] = rowData[calcPairIndex + 1];
        }

        pairTracker[header]++;
        i++;
      } else {
        repeatHeaderTracker[header] = repeatHeaderTracker[header] || 0;
        const headerOccurrence = repeatHeaderTracker[header];

        let calcHeaderIndex = -1;

        for (let j = 0, occurrence = 0; j < calcHeaders.length; j++) {
          if (calcHeaders[j] === header) {
            if (occurrence === headerOccurrence) {
              calcHeaderIndex = j;
              break;
            }
            occurrence++;
          }
        }

        if (calcHeaderIndex !== -1) newRow[i] = rowData[calcHeaderIndex];

        repeatHeaderTracker[header]++;
      }
    }

    rowsToAdd.push(newRow);
  }

  if (!rowsToAdd.length) {
    ui.alert("Усі рядки були пропущені: або поза діапазоном, або вже існують у 'Д пристроїв'.");
    return;
  }

  const insertStartRow = resultSheet.getLastRow() + 1;
  resultSheet.getRange(insertStartRow, 1, rowsToAdd.length, resultHeaders.length).setValues(rowsToAdd);

  ui.alert(`Додано ${rowsToAdd.length} рядків до 'Д пристроїв'. Пропущено ${skippedCount}.`);
}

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
  const selectedRows = Array.from({ length: MAX_ROW_OFFSET },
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

  const crudSensorMap = SENSOR_HEADERS.reduce((m, h) => ({ ...m, [h]: mapIdx(crudHeaders, h) }), {});
  const resultSensorMap = SENSOR_HEADERS.reduce((m, h) => ({ ...m, [h]: mapIdx(resultHeaders, h) }), {});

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
