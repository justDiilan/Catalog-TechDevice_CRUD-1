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

/**
 * Разбивает строку аргументов по top-level `;`, игнорируя `;` внутри кавычек
 */
function splitArgsTopLevel(str) {
    const args = [];
    let cur = '', inSingle = false, inDouble = false;
    for (let c of str) {
        if (c === "'" && !inDouble) {
            inSingle = !inSingle; cur += c;
        } else if (c === '"' && !inSingle) {
            inDouble = !inDouble; cur += c;
        } else if (c === ';' && !inSingle && !inDouble) {
            args.push(cur.trim()); cur = '';
        } else {
            cur += c;
        }
    }
    if (cur) args.push(cur.trim());
    return args;
}

// Парсеры для каждой операции:

function getAddRowCatalogConfig() {
    const ss = SpreadsheetApp.getActive();
    const f  = ss.getRange('ConfigCat!A1').getFormula();
    if (!f.includes('CFG_AddRowCatalog(')) throw new Error('В ConfigCat!A1 нет CFG_AddRowCatalog');

    // 1) вырезаем всё между скобок и режем на args по ";"
    const body = f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'));
    // Топ-левел сплит, сохраняющий целостность строковых аргументов
    const args = splitArgsTopLevel(body).map(s => s.trim());

    if (args.length < 11) throw new Error(`Ожидал 11 аргументов, получил ${args.length}`);

    // 2) Первый аргумент: 'CRUD КАТАЛОГ'!D1000
    const [crudRaw, crudRangeA1] = args[0].split('!');
    // 3) Второй: 'КАТАЛОГ'!D1001
    const [resRaw, resRangeA1]   = args[1].split('!');

    // 4–8) числовые параметры
    const headerRow     = Number(args[2]);
    const baseRow       = Number(args[3]);
    const maxOffset     = Number(args[4]);
    const startCol      = Number(args[5]);
    const triggerCol    = Number(args[6]);
    const keyOffset     = Number(args[7]);
    const destInsertCol = Number(args[8]);

    // 9) blockRanges — просто строка, без JSON.parse
    const blockRanges = args[9].replace(/^"+|"+$/g, '');

    // 10) ignoredHeadersJson — JSON-массив, разбираем его
    let rawIgnored = args[10].trim();
    // удаляем внешние кавычки, если они есть
    if ((rawIgnored.startsWith('"') && rawIgnored.endsWith('"')) ||
        (rawIgnored.startsWith("'") && rawIgnored.endsWith("'"))) {
        rawIgnored = rawIgnored.slice(1, -1);
    }
    // двойные кавычки "" → "
    rawIgnored = rawIgnored.replace(/""/g, '"');
    const ignoredHeaders = JSON.parse(rawIgnored);

    return {
        triggerSheetName: crudRaw.replace(/^['"]+|['"]+$/g, ''),
        triggerRangeA1:   crudRangeA1.replace(/^['"]+|['"]+$/g, ''),
        resultSheetName:  resRaw.replace(/^['"]+|['"]+$/g, ''),
        resultRangeA1:    resRangeA1.replace(/^['"]+|['"]+$/g, ''),
        headerRow,
        baseRow,
        maxOffset,
        startCol,
        triggerCol,
        keyOffset,
        destInsertCol,
        blockRanges,      // строка вида "F:N;CM:DI;…"
        ignoredHeaders    // чистый массив строк
    };
}

function getEditCatalogConfig() {
    const ss = SpreadsheetApp.getActive();
    const f  = ss.getRange('ConfigCat!A2').getFormula();
    if (!f.includes('CFG_EditCatalog(')) {
        throw new Error('В ConfigCat!A2 нет CFG_EditCatalog');
    }
    const body = f.slice(f.indexOf('(')+1, f.lastIndexOf(')'));
    const args = splitArgsTopLevel(body);
    if (args.length < 8) {
        throw new Error(`Ожидал 8 аргументов в A2, получил ${args.length}`);
    }

    const trg             = _parseTrigger(args[0]);             // 'CRUD КАТАЛОГ'!D4
    const resultSheetName = args[1].replace(/^"+|"+$/g,'');     // "КАТАЛОГ"
    const keyRowsRange    = args[2].replace(/^"+|"+$/g,'');     // "1005:1009"
    const editCol         = Number(args[3]);                    // 6
    const sourceKeyCol    = Number(args[4]);                    // 3
    const headerRow       = Number(args[5]);                    // 5
    const startCol        = Number(args[6]);                    // 1
    const maxOffset       = Number(args[7]);                    // 5
    const destStartCol   = Number(args[8]);                     // 3

    // Парсим ignoredHeaders
    let raw = args[9].trim();
    if ((raw.startsWith('"') && raw.endsWith('"')) ||
        (raw.startsWith("'") && raw.endsWith("'"))) {
        raw = raw.slice(1,-1);
    }
    raw = raw.replace(/""/g,'"');
    const ignoredHeaders = JSON.parse(raw);

    return {
        triggerSheetName: trg.sheetName,      // "CRUD КАТАЛОГ"
        triggerCellA1:    trg.cellA1,         // "D4"
        resultSheetName,
        keyRows:          keyRowsRange,       // "1005:1009"
        editCol,                              // 6
        sourceKeyCol,                         // 3
        headerRow,                            // 5
        startCol,                             // 1
        maxOffset,                            // 5
        destStartCol,                         // 3
        ignoredHeaders                        // [...]
    };
}

function getInputIdCatalogConfig() {
    const ss = SpreadsheetApp.getActive();
    const f  = ss.getRange('ConfigCat!A3').getFormula();
    if (!f.includes('CFG_InputIdCatalog(')) {
        throw new Error('В ConfigCat!A3 нет CFG_InputIdCatalog');
    }

    const body = f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'));
    const args = splitArgsTopLevel(body).map(s => s.trim());
    if (args.length < 8) {
        throw new Error(`Ожидал 8 аргументов в A3, получил ${args.length}`);
    }

    // 1) triggerRangeA1
    const triggerRangeA1 = args[0].replace(/^['"]+|['"]+$/g, '');
    const [sheetRaw, cellA1] = args[0].split('!');
    const sourceSheetName = sheetRaw.replace(/^['"]+|['"]+$/g, '');

    // 2) resultSheetName
    const resultSheetName = args[1].replace(/^['"]+|['"]+$/g, '');

    // 3) targetRowsRange
    const targetRowsRange = args[2].replace(/^['"]+|['"]+$/g, '');

    // 4–6) числовые
    const triggerCol   = Number(args[3]);
    const headerRow    = Number(args[4]);
    const sourceKeyCol = Number(args[5]);

    // 7) outputCellA1
    const outputCellA1 = args[6].replace(/^['"]+|['"]+$/g, '');

    // 8) ignoredHeadersJson → массив
    let rawIgnored = args[7];
    if ((rawIgnored.startsWith('"') && rawIgnored.endsWith('"')) ||
        (rawIgnored.startsWith("'") && rawIgnored.endsWith("'"))) {
        rawIgnored = rawIgnored.slice(1, -1);
    }
    rawIgnored = rawIgnored.replace(/""/g, '"');
    const ignoredHeaders = JSON.parse(rawIgnored);

    return {
        sourceSheetName,   // 'CRUD КАТАЛОГ'
        triggerRangeA1,    // 'D1000'
        resultSheetName,   // 'КАТАЛОГ'
        targetRowsRange,   // '1000:1004'
        triggerCol,        // 4
        headerRow,         // 5
        sourceKeyCol,      // 3
        outputCellA1,      // 'H3'
        ignoredHeaders     // [...]
    };
}

function getDeleteCatalogConfig() {
    const ss = SpreadsheetApp.getActive();
    const f  = ss.getRange('ConfigCat!A4').getFormula();
    if (!f.includes('CFG_DeleteCatalogRow(')) {
        throw new Error('В ConfigCat!A4 нет CFG_DeleteCatalogRow');
    }
    // топ-левел сплит, чтобы не разбить по ; внутри кавычек
    const args = splitArgsTopLevel(
        f.slice(f.indexOf('(')+1, f.lastIndexOf(')'))
    ).map(s => s.trim());
    if (args.length < 3) {
        throw new Error(`Ожидал 3 аргумента, получил ${args.length}`);
    }
    // 1) любая ячейка для имени листа
    const trgAny = _parseTrigger(args[0]);
    // 2) чек-бокс
    const trgChk = _parseTrigger(args[1]);
    // 3) имя листа-результата
    const resultSheetName = args[2].replace(/^['"]+|['"]+$/g, '');

    return {
        triggerSheetName: trgAny.sheetName,
        triggerCellA1:    trgChk.cellA1,
        resultSheetName
    };
}