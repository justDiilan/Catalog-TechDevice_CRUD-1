function addMultipleRowsByPrompt_cat() {
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const crudSheet   = ss.getSheetByName('CRUD КАТАЛОГ');
    const resultSheet = ss.getSheetByName('КАТАЛОГ');

    const HEADER_ROW  = 5;
    const BASE_ROW    = 1000;
    const MAX_INPUT   = 5;

    const SIMPLE_BLOCKS = [
        { start: 6,  end: 14  },
        { start: 91, end: 113 },
        { start: 190,end: 205 }
    ];

    const VALIDATION_COLS = ['C', 'DL'];

    const DUPLICATE_CHECK_START = 117; // DM
    const DUPLICATE_CHECK_END   = 188; // GF

    /* ---------- мапа заголовків P:CJ → колонка ------------------ */
    const PCJ_START = 16;                      // P
    const PCJ_END   = 86;                      // CJ
    const pcjHeaders = crudSheet
        .getRange(HEADER_ROW, PCJ_START, 1, PCJ_END - PCJ_START + 1)
        .getValues()[0]
        .map(h => h.toString().trim());
    const headerToPcjCol = {};
    pcjHeaders.forEach((h, idx) => headerToPcjCol[h] = PCJ_START + idx);

    /* ---------- повний рядок заголовків ------------------------- */
    const allHeaders = crudSheet
        .getRange(HEADER_ROW, 1, 1, crudSheet.getLastColumn())
        .getValues()[0]
        .map(h => h.toString().trim());

    /* ---------- вибір рядків користувачем ----------------------- */
    const res = ui.prompt('Які рядки додати?', 'Введіть номери (1, 3:4 …)', ui.ButtonSet.OK_CANCEL);
    if (res.getSelectedButton() !== ui.Button.OK) return;

    const raw  = parseInputToIndices_cat(res.getResponseText(), BASE_ROW);
    const rows = raw.filter(r => {
        const rel = r - BASE_ROW + 1;
        return rel >= 1 && rel <= MAX_INPUT;
    });
    if (!rows.length) {
        ui.alert('Усі введені номери поза діапазоном 1–5.');
        return;
    }

    /* ---------- зчитуємо чек-бокси C та DL ----------------------- */
    const valCheckRanges = VALIDATION_COLS
        .map(col => crudSheet.getRange(`${col}${BASE_ROW}:${col}${BASE_ROW + MAX_INPUT - 1}`).getValues().flat());

    /* ---------- попередня помилка, якщо хоч одна з C/DL = FALSE -- */
    const bad = rows.filter(r => !valCheckRanges.every(val => val[r - BASE_ROW]));

    /* ---------- додаткові перевірки DM:GF ----------------------- */
    const additionalBad = [];

    rows.forEach(row => {
        const rowIdx = row - BASE_ROW;                       // 0-based
        const cOK    = valCheckRanges[0][rowIdx];            // C
        const dlOK   = valCheckRanges[1][rowIdx];            // DL

        /* --- 1. якщо обидва TRUE — пропускаємо всі перевірки ------- */
        if (cOK && dlOK) {                                   // *** NEW
            // знімаємо можливе попереднє підсвічування DM:GF
            crudSheet
                .getRange(row, DUPLICATE_CHECK_START, 1, DUPLICATE_CHECK_END - DUPLICATE_CHECK_START + 1)
                .setBackground(null);
            return;                                            // ← до наступного row
        }

        /* --- 2. виконуємо старі + нову перевірку ------------------- */
        for (let col = DUPLICATE_CHECK_START; col <= DUPLICATE_CHECK_END; col += 3) {
            const techCell = crudSheet.getRange(row, col);       // DM, DP, …
            const dhCell   = crudSheet.getRange(row, col + 1);   // DN, DQ, …
            const diCell   = crudSheet.getRange(row, col + 2);   // DO, DR, …

            const isFormula = techCell.getFormula() !== '';
            const techVal   = techCell.getValue();
            const dh        = dhCell.getValue();
            const di        = diCell.getValue();

            let hasError = false;

            /* --- нова умова DO == TRUE → звіряємо з «дзеркалом» -------- */
            if (!isFormula && (di === true || di === 'TRUE')) {
                const header      = allHeaders[col - 1];           // заголовок DM-колонки
                const counterpart = headerToPcjCol[header];        // P:CJ
                const mirrorVal   = counterpart ? crudSheet.getRange(row, counterpart).getValue() : '';

                if (techVal.toString().trim() !== mirrorVal.toString().trim()) {
                    hasError = true;
                }
            }

            /* --- попередні правила ----------------------------------- */
            if (!isFormula && ((!dh && di) || (dh === di))) {
                hasError = true;
            }

            /* --- результати перевірок -------------------------------- */
            if (hasError) {
                techCell.setBackground('#FFCCCC');
                additionalBad.push(row);
            } else {
                techCell.setBackground(null);
            }
        }
    });

    /* ---------- фінальна агрегація помилок ----------------------- */
    const totalBad = Array.from(new Set(bad.concat(additionalBad)));

    try {
        if (totalBad.length) {
            highlightValidationErrors_cat(crudSheet, totalBad);
            totalBad.forEach(r => highlightHeaderPairErrors_cat(crudSheet, r));
            ui.alert('❌ Помилка валідації!', 'Перевірте C, DL та поля DM–GF / P–CJ.', ui.ButtonSet.OK);
            CatalogLog(
                OperationType.ADD,
                StatusType.ERROR,
                `Validation failed on rows: ${totalBad.join(', ')}`
            );
            return;
        } else {
            clearPreviousFormatting_cat(crudSheet, rows);
        }

        /* ---------- подальший код додавання у «КАТАЛОГ» — без змін --- */
        const crudHdr = crudSheet.getRange(HEADER_ROW, 1, 1, crudSheet.getLastColumn()).getValues()[0].map(h => h.trim());
        const resHdr  = resultSheet.getRange(HEADER_ROW, 1, 1, resultSheet.getLastColumn()).getValues()[0].map(h => h.trim());
        const idColCrud = crudHdr.indexOf('Артикул');
        const idColRes  = resHdr.indexOf('Артикул');

        if (idColCrud === -1 || idColRes === -1) {
            ui.alert('Не знайдено колонку «Артикул».');
            return;
        }

        const existingIds = new Set(
            resultSheet
                .getRange(HEADER_ROW + 1, idColRes + 1, resultSheet.getLastRow() - HEADER_ROW)
                .getValues()
                .flat()
                .filter(Boolean)
        );

        const rowsToAdd = [];
        let skipped = 0;

        rows.forEach(r => {
            const srcRow = crudSheet.getRange(r, 1, 1, crudHdr.length).getValues()[0];
            const art    = srcRow[idColCrud];
            if (!art || existingIds.has(art)) {
                skipped++;
                return;
            }

            const out = new Array(resHdr.length).fill('');

            resHdr.forEach((h, i) => {
                const allowedCols = [...SIMPLE_BLOCKS, { start: DUPLICATE_CHECK_START, end: DUPLICATE_CHECK_END }];
                const matches = crudHdr
                    .map((ch, idx) => ({ ch, idx }))
                    .filter(item => item.ch === h && allowedCols.some(b => item.idx + 1 >= b.start && item.idx + 1 <= b.end));

                const occurrence = resHdr.slice(0, i).filter(item => item === h).length;
                if (matches[occurrence]) {
                    out[i] = srcRow[matches[occurrence].idx];
                }
            });

            rowsToAdd.push(out);
        });

        if (!rowsToAdd.length) {
            ui.alert('Нема що додавати: усі рядки вже існують або поза діапазоном.');
            CatalogLog(
                OperationType.ADD,
                StatusType.SKIPPED,
                `Nothing added, all ${skipped} skipped`
            );
            return;
        }

        const start = resultSheet.getLastRow() + 1;
        resultSheet.getRange(start, 1, rowsToAdd.length, resHdr.length).setValues(rowsToAdd);
        ui.alert(`✅ Додано: ${rowsToAdd.length}. Пропущено: ${skipped}.`);
        CatalogLog(
            OperationType.ADD,
            skipped.length > 0 ? StatusType.SKIPPED : StatusType.SUCCESS,
            `Added ${rowsToAdd.length}, Skipped ${skipped}`
        );
    } catch (e) {
        CatalogLog(
            OperationType.ADD,
            StatusType.ERROR,
            `Error adding rows: ${e.message}`
        );
        throw e;
    }
}