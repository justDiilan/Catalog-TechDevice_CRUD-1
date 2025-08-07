/**  ===== 2. ПЕРЕНЕСЕННЯ З CRUD → «КАТАЛОГ» =====  */
function editFromCrudToResult_cat() {
    const ui   = SpreadsheetApp.getUi();
    const ss   = SpreadsheetApp.getActiveSpreadsheet();
    const crud = ss.getSheetByName('CRUD КАТАЛОГ');
    const res  = ss.getSheetByName('КАТАЛОГ');

    const { ignoreCols } = getEditCatalogConfig();

    const HDR_ROW = 5;
    const BASE    = 1005;
    const MAX_OFF = 5;

    const BLOCK1_START = 6,   BLOCK1_END = 14;
    const BLOCK2_START = 91,  BLOCK2_END = 113;
    const DUP_BLOCK_START = 117, DUP_BLOCK_END = 188;
    const BLOCK3_START = 190, BLOCK3_END = 205;
    const DL_COL = 116;

    const choice = ui.prompt('Які пристрої редагувати?', 'Введіть номери (1,3:4…)', ui.ButtonSet.OK_CANCEL);
    if (choice.getSelectedButton() !== ui.Button.OK) return;

    const rows = edit_parseInputToIndices_cat(choice.getResponseText(), BASE, MAX_OFF);
    if (!rows.length) { ui.alert('Некоректний вибір (дозволено 1–5).'); return; }

    /* валідація C та DL */
    const valC  = crud.getRange(`C${BASE}:C${BASE + MAX_OFF - 1}`).getValues().flat();
    const valDL = crud.getRange(`DL${BASE}:DL${BASE + MAX_OFF - 1}`).getValues().flat();
    const bad   = rows.filter(r => valC[r - BASE] === false || valDL[r - BASE] === false);

    if (bad.length) {
        highlightValidationErrors_cat(crud, bad);
        bad.forEach(r => highlightHeaderPairErrors_cat(crud, r));
        ui.alert('❌ Помилка валідації! Виправте та спробуйте знову.');
        CatalogLog(
            OperationType.UPDATE,
            StatusType.FAILURE,
            `Validation failed on rows: ${bad.join(', ')}`
        );
        return;
    } else clearPreviousFormatting_cat(crud, rows);

    try {
        /* заголовки */
        const crudHdr = crud.getRange(HDR_ROW, 1, 1, crud.getLastColumn())
            .getValues()[0].map(h => (h || '').toString().trim());
        const resHdr  = res .getRange(HDR_ROW, 1, 1, res .getLastColumn())
            .getValues()[0].map(h => (h || '').toString().trim());

        const idCrud = crudHdr.indexOf('Артикул');
        const idRes  = resHdr .indexOf('Артикул');
        if (idCrud === -1 || idRes === -1) { ui.alert('Не знайдено колонку «Артикул».'); return; }

        const ALLOWED_BLOCKS = [
            { start: BLOCK1_START,    end: BLOCK1_END     },
            { start: BLOCK2_START,    end: BLOCK2_END     },
            { start: DUP_BLOCK_START, end: DUP_BLOCK_END  },
            { start: BLOCK3_START,    end: BLOCK3_END     }
        ];

        let updated = 0;

        rows.forEach(r => {
            const cVals = crud.getRange(r, 1, 1, crudHdr.length).getValues()[0];
            const id    = (cVals[idCrud] || '').toString().trim();
            if (!id) return;

            /* шукаємо в «Каталозі» */
            const resIDs = res.getRange(HDR_ROW + 1, idRes + 1, res.getLastRow() - HDR_ROW)
                .getValues().flat();
            const iRes   = resIDs.indexOf(id);
            if (iRes === -1) return;

            const rVals = res.getRange(HDR_ROW + 1 + iRes, 1, 1, resHdr.length).getValues()[0];

            const occ = {};
            resHdr.forEach((h, i) => {
                if (!h) return;
                const matches = crudHdr
                    .map((ch, idx) => ({ ch, idx }))
                    .filter(o =>
                        o.ch === h &&
                        ALLOWED_BLOCKS.some(b => (o.idx + 1) >= b.start && (o.idx + 1) <= b.end)
                        && !ignoreCols.includes(o.idx + 1)    // ← не трогаем эти колонки
                    );

                const n = occ[h] || 0;
                if (matches[n]) {
                    rVals[i] = cVals[matches[n].idx];
                    occ[h]   = n + 1;
                }
            });

            res.getRange(HDR_ROW + 1 + iRes, 1, 1, rVals.length).setValues([rVals]);
            updated++;

            /* безпечне очищення в CRUD */
            safeClearCrudCat(crud, r, crudHdr, DL_COL);       // *** NEW
        });

        ui.alert(updated ? `✅ Оновлено: ${updated}` : '⚠️ Нічого не оновлено.');

        if (updated > 0) {
            CatalogLog(
                OperationType.UPDATE,
                StatusType.SUCCESS,
                `Updated ${updated} rows`
            );
        } else {
            CatalogLog(
                OperationType.UPDATE,
                StatusType.SKIPPED,
                'No rows updated'
            );
        }
    } catch (e) {
        CatalogLog(
            OperationType.UPDATE,
            StatusType.ERROR,
            `Error: ${e.message}`
        );
        throw e;
    }
}