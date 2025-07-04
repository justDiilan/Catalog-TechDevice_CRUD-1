/**
 * Утилита: разбирает "'Sheet'!A1" → { sheetName, cellA1 }
 */
function _parseTrigger(arg) {
    const [sh, cell] = arg.split('!');
    return {
        sheetName: sh.replace(/^['"]+|['"]+$/g,'').trim(),
        cellA1:    cell.replace(/^['"]+|['"]+$/g,'').trim()
    };
}

// Парсеры для каждой операции:

function getAddRowCatalogConfig() {
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A1').getFormula();
    const args = f.slice(f.indexOf('(')+1, f.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 9) throw new Error('Ожидал 9 аргументов в A1');
    return {
        triggerRangeA1:   args[0].replace(/^'+|'+$/g,''),      // 'CRUD КАТАЛОГ'!D3:H3
        resultTriggerCellA1: args[1].replace(/^'+|'+$/g,''),  // 'КАТАЛОГ'!D1000
        headerRow:        Number(args[2]),
        baseRow:          Number(args[3]),
        maxOffset:        Number(args[4]),
        startCol:         Number(args[5]),
        triggerCol:       Number(args[6]),
        blockRanges:      args[7].replace(/^"+|"+$/g,''),      // "[F:N;…]"
        ignoredHeaders:   JSON.parse(args[8])                  // JSON-массив
    };
}

function getEditCatalogConfig() {
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A2').getFormula();
    const args = f.slice(f.indexOf('(')+1, f.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 7) throw new Error('Ожидал 7 аргументов в A2');
    const trg = _parseTrigger(args[0]);
    return {
        triggerSheetName: trg.sheetName,
        triggerCellA1:    trg.cellA1,
        resultSheetName:  args[1].replace(/^"+|"+$/g,''),
        keyRows:          args[2].replace(/^"+|"+$/g,''),
        editCol:          Number(args[3]),
        headerRow:        Number(args[4]),
        startCol:         Number(args[5]),
        ignoredHeaders:   JSON.parse(args[6])
    };
}

function getInputIdCatalogConfig() {
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A3').getFormula();
    const args = f.slice(f.indexOf('(')+1, f.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 7) throw new Error('Ожидал 7 аргументов в A3');
    return {
        sourceSheetName: args[0].replace(/^"+|"+$/g,''),
        resultSheetName: args[1].replace(/^"+|"+$/g,''),
        targetRowsRange: args[2].replace(/^"+|"+$/g,''),
        triggerCol:      Number(args[3]),
        blockRanges:     args[4].replace(/^"+|"+$/g,''),
        ignoreColsRanges: args[5].replace(/^"+|"+$/g,''),
        ignoredHeaders:  JSON.parse(args[6])
    };
}

function getDeleteCatalogConfig() {
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A4').getFormula();
    const args = f.slice(f.indexOf('(')+1, f.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 2) throw new Error('Ожидал 2 аргумента в A4');
    const trg = _parseTrigger(args[0]);
    return {
        triggerSheetName: trg.sheetName,
        triggerCellA1:    trg.cellA1
    };
}
