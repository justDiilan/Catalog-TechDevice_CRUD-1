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
    const args = splitArgsTopLevel(
        f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'))
    );
    if (args.length < 9) throw new Error('Ожидал 9 аргументов в A1');

    // Разбираем первый аргумент на sheet и range
    const first = args[0];
    const [sheetPart, rangePart] = first.split('!');
    const triggerSheetName  = sheetPart.replace(/^'+|'+$/g,'').trim();
    const triggerRangeA1    = rangePart.replace(/^'+|'+$/g,'').trim();

    // Парсим JSON-массив игнор-заголовков
    let rawIgnored = args[8].trim();
    if ((rawIgnored.startsWith('"') && rawIgnored.endsWith('"')) ||
        (rawIgnored.startsWith("'") && rawIgnored.endsWith("'"))) {
        rawIgnored = rawIgnored.slice(1, -1);
    }
    rawIgnored = rawIgnored.replace(/""/g, '"');
    const ignoredHeaders = JSON.parse(rawIgnored);

    return {
        triggerSheetName,          // например, "CRUD КАТАЛОГ"
        triggerRangeA1,            // например, "D3:H3"
        resultTriggerCellA1: args[1].replace(/^'+|'+$/g,''),
        headerRow:           Number(args[2]),
        baseRow:             Number(args[3]),
        maxOffset:           Number(args[4]),
        startCol:            Number(args[5]),
        triggerCol:          Number(args[6]),
        blockRanges:         args[7].replace(/^"+|"+$/g,''),
        ignoredHeaders
    };
}

function getEditCatalogConfig() {
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A2').getFormula();
    if (!f.includes('CFG_EditCatalog(')) {
        throw new Error('В ConfigCat!A2 нет CFG_EditCatalog');
    }

    // Берём всё между скобок
    const body = f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'));
    // Распиливаем на топ-левел аргументы
    const args = splitArgsTopLevel(body);
    if (args.length < 7) {
        throw new Error(`Ожидал 7 аргументов в A2, получил ${args.length}`);
    }

    // 1) триггер
    const trg = _parseTrigger(args[0]);
    // 2) лист результата
    const resultSheetName = args[1].replace(/^"+|"+$/g,'');
    // 3) диапазон ключевых строк (не обрабатываем его JSON.parse)
    const keyRowsRange = args[2].replace(/^"+|"+$/g,'');
    // 4–6) числовые параметры
    const editCol  = Number(args[3]);
    const headerRow = Number(args[4]);
    const startCol = Number(args[5]);

    // 7) последний аргумент — JSON-массив игнор-заголовков, но в Sheets он приходит с дублированными кавычками
    let rawIgnored = args[6].trim();
    // убираем внешние кавычки
    if ((rawIgnored.startsWith('"') && rawIgnored.endsWith('"')) ||
        (rawIgnored.startsWith("'") && rawIgnored.endsWith("'"))) {
        rawIgnored = rawIgnored.slice(1, -1);
    }
    // заменяем двойные кавычки "" → единичные "
    rawIgnored = rawIgnored.replace(/""/g, '"');
    // парсим JSON
    const ignoredHeaders = JSON.parse(rawIgnored);

    return {
        triggerSheetName:  trg.sheetName,     // 'CRUD КАТАЛОГ'
        triggerCellA1:     trg.cellA1,        // e.g. 'D4'
        resultSheetName,                      // "КАТАЛОГ"
        keyRows:           keyRowsRange,      // строка "1005:1009"
        editCol,                              // 11
        headerRow,                            // 5
        startCol,                             // 1
        ignoredHeaders                        // чистый массив строк
    };
}

function getInputIdCatalogConfig() {
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A3').getFormula();
    if (!f.includes('CFG_InputIdCatalog(')) {
        throw new Error('В ConfigCat!A3 нет CFG_InputIdCatalog');
    }

    // Извлекаем всё между скобок и разбиваем на аргументы
    const body = f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'));
    const args = splitArgsTopLevel(body);
    if (args.length < 7) {
        throw new Error(`Ожидал 7 аргументов в A3, получил ${args.length}`);
    }

    // 1) sheetName
    const sourceSheetName = args[0].replace(/^"+|"+$/g,'');
    // 2) resultSheetName
    const resultSheetName = args[1].replace(/^"+|"+$/g,'');
    // 3) targetRowsRange (строка вида "1005:1009")
    const targetRowsRange = args[2].replace(/^"+|"+$/g,'');
    // 4) triggerCol
    const triggerCol = Number(args[3]);
    // 5) blockRanges (оставляем строкой)
    const blockRanges = args[4].replace(/^"+|"+$/g,'');
    // 6) ignoreColsRanges (оставляем строкой)
    const ignoreColsRanges = args[5].replace(/^"+|"+$/g,'');
    // 7) ignoredHeaders — JSON-массив, но с дублированными кавычками внутри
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
