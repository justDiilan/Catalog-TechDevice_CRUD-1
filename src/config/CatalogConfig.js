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
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A1').getFormula();
    if (!f.includes('CFG_AddRowCatalog(')) {
        throw new Error('В ConfigCat!A1 нет CFG_AddRowCatalog');
    }

    // Вырезаем всё между скобок
    const body = f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'));
    const args = splitArgsTopLevel(body);
    if (args.length < 9) {
        throw new Error(`Ожидал 9 аргументов, получил ${args.length}`);
    }

    // 1) Разбор первого аргумента: 'Sheet'!A1 or 'Sheet'!A1:B2
    const [crudRaw, crudRangeRaw] = args[0].split('!');
    const triggerSheetName = crudRaw.replace(/^['"]+|['"]+$/g,'').trim();
    const triggerRangeA1   = crudRangeRaw.replace(/^['"]+|['"]+$/g,'').trim();

    // 2) Разбор второго аргумента: 'Result'!C1
    const [resRaw, resCellRaw] = args[1].split('!');
    const resultSheetName = resRaw.replace(/^['"]+|['"]+$/g,'').trim();
    const resultRangeA1   = resCellRaw.replace(/^['"]+|['"]+$/g,'').trim();

    // 3-7) Числовые параметры
    const headerRow  = Number(args[2]);
    const baseRow    = Number(args[3]);
    const maxOffset  = Number(args[4]);
    const startCol   = Number(args[5]);
    const triggerCol = Number(args[6]);

    // 8) Блоки диапазонов "[F:N;CM:DI;...]"
    const blockRanges = args[7].replace(/^"+|"+$/g,'');

    // 9) Игнор-заголовки: JSON-массив со дублированными кавычками внутри
    let rawIgnored = args[8].trim();
    // убираем внешние кавычки
    if ((rawIgnored.startsWith('"') && rawIgnored.endsWith('"')) ||
        (rawIgnored.startsWith("'") && rawIgnored.endsWith("'"))) {
        rawIgnored = rawIgnored.slice(1, -1);
    }
    // заменяем двойные кавычки "" → одиночная "
    rawIgnored = rawIgnored.replace(/""/g, '"');
    const ignoredHeaders = JSON.parse(rawIgnored);

    return {
        triggerSheetName,   // "CRUD КАТАЛОГ"
        triggerRangeA1,     // e.g. "D3:H3" or "D1000"
        resultSheetName,    // "КАТАЛОГ"
        resultRangeA1,      // e.g. "D1001"
        headerRow,          // 1000
        baseRow,            // 1000
        maxOffset,          // 5
        startCol,           // 1
        triggerCol,         // 4
        blockRanges,        // "[F:N;CM:DI;...]"
        ignoredHeaders      // ["Результати та перевірка", ...]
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
    const args = splitArgsTopLevel(body);
    if (args.length < 7) {
        throw new Error(`Ожидал 7 аргументов в A3, получил ${args.length}`);
    }

    const sourceSheetName  = args[0].replace(/^"+|"+$/g,'');
    const resultSheetName  = args[1].replace(/^"+|"+$/g,'');
    const targetRowsRange  = args[2].replace(/^"+|"+$/g,'');
    const triggerCol       = Number(args[3]);
    const blockRanges      = args[4].replace(/^"+|"+$/g,'');
    const ignoreColsRanges = args[5].replace(/^"+|"+$/g,'');

    let rawIgnored = args[6].trim();
    if ((rawIgnored.startsWith('"') && rawIgnored.endsWith('"')) ||
        (rawIgnored.startsWith("'") && rawIgnored.endsWith("'"))) {
        rawIgnored = rawIgnored.slice(1, -1);
    }
    rawIgnored = rawIgnored.replace(/""/g, '"');
    const ignoredHeaders = JSON.parse(rawIgnored);

    return {
        sourceSheetName,
        resultSheetName,
        targetRowsRange,
        triggerCol,
        blockRanges,
        ignoreColsRanges,
        ignoredHeaders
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