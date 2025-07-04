const AddCatalogService = {
    /**
     * @param {number[]} selectedRows
     * @param {object} cfg
     */
    addRows(selectedRows, cfg) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const ui = SpreadsheetApp.getUi();

        const [crudSheetName] = cfg.triggerRangeA1.split('!');
        const crudSheet       = ss.getSheetByName(crudSheetName);
        const [resSheetName]  = cfg.resultTriggerCellA1.split('!');
        const resultSheet     = ss.getSheetByName(resSheetName);

        // подготовка заголовков
        const crudHdr  = crudSheet.getRange(cfg.headerRow, 1, 1, crudSheet.getLastColumn()).getValues()[0].map(h=>h.trim());
        const resHdr   = resultSheet.getRange(cfg.headerRow, 1, 1, resultSheet.getLastColumn()).getValues()[0].map(h=>h.trim());

        const idColCrud = crudHdr.indexOf('Артикул');
        const idColRes  = resHdr.indexOf('Артикул');
        if (idColCrud<0||idColRes<0) {
            const msg = '❌ Не знайдено колонку «Артикул».';
            ui.alert(msg);
            CatalogLog(OperationType.ADD, StatusType.ERROR, msg);
            return;
        }

        const existing = new Set(
            resultSheet
                .getRange(cfg.headerRow+1, idColRes+1, resultSheet.getLastRow()-cfg.headerRow)
                .getValues().flat().filter(Boolean)
        );

        const rowsToAdd = [];
        const skipped   = [];
        selectedRows.forEach(r => {
            const rowData = crudSheet.getRange(r, 1,1,crudHdr.length).getValues()[0];
            const key     = rowData[idColCrud];
            if (!key || existing.has(key)) {
                skipped.push(key);
            } else {
                rowsToAdd.push({ rowData, key, crudRow: r });
            }
        });

        if (!rowsToAdd.length) {
            const msg = `Added 0, Skipped ${skipped.length}`;
            ui.alert(`⚠️ Нема що додавати.`);
            CatalogLog(OperationType.ADD, skipped.length?StatusType.SKIPPED:StatusType.SUCCESS, msg);
            return;
        }

        // парсим блоки
        const blocks = cfg.blockRanges.replace(/[\[\]]/g,'').split(';').map(p=>{
            const [l,r]=p.split(':'); return [colLetterToNumber(l),colLetterToNumber(r)];
        });

        try {
            let nextRow = resultSheet.getLastRow()+1;
            rowsToAdd.forEach(({rowData, key, crudRow}) => {
                // собираем пары
                const pairs = [];
                crudHdr.forEach((h,i)=>{
                    if (cfg.ignoredHeaders.includes(h)) return;
                    const col = i+1;
                    if (!blocks.some(b=>col>=b[0]&&col<=b[1])) return;
                    pairs.push([h, rowData[i]]);
                });
                // вставляем
                pairs.forEach(([h,v])=>{
                    const idx = resHdr.indexOf(h);
                    if (idx>-1) resultSheet.getRange(nextRow, idx+1).setValue(v);
                });
                nextRow++;
            });

            const msg = `Added ${rowsToAdd.length}, Skipped ${skipped.length}`;
            ui.alert(`✅ Додано: ${rowsToAdd.length}. Пропущено: ${skipped.length}.`);
            CatalogLog(OperationType.ADD,
                skipped.length?StatusType.SKIPPED:StatusType.SUCCESS,
                msg);
        } catch (e) {
            const msg = `Error: ${e.message}`;
            ui.alert(`❌ Помилка: ${e.message}`);
            CatalogLog(OperationType.ADD, StatusType.ERROR, msg);
            throw e;
        }
    }
};

function colLetterToNumber(letter) {
    let num=0; for(let c of letter) num=num*26+(c.charCodeAt(0)-64); return num;
}
