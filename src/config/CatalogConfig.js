/**
 * Утилита: разбирает "'Sheet'!A1" → { sheetName, cellA1 }
 */
function _parseTrigger(arg) {
    const [sh, cell] = arg.split('!');
    return {
        sheetName: sh.replace(/^['"]+|['"]+$/g, '').trim(),
        cellA1:    cell.replace(/^['"]+|['"]+$/g, '').trim()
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

/**
 * "[F:N;CM:DI;DM:GF;GH:GW]" → [[6,14],[91,113],[129,157],[195,215]]
 */
function parseBlockRanges_(txt) {
    return txt
        .replace(/[\[\]]/g, '')
        .split(';')
        .map(s => s.trim())
        .filter(Boolean)
        .map(pair => {
            const [l, r] = pair.split(':').map(t => t.trim());
            return [colLetterToNumber_(l), colLetterToNumber_(r)];
        });
}

/**
 * "[DH]" → [112]
 */
function parseIgnoreCols_(txt) {
    return txt
        .replace(/[\[\]]/g, '')
        .split(/[,]+/)
        .map(s => s.trim())
        .filter(Boolean)
        .map(colLetterToNumber_);
}

// Функции для поддержки colLetterToNumber_
const A_CODE = 'A'.charCodeAt(0);
function colLetterToNumber_(letters) {
    let n = 0;
    letters = letters.toUpperCase().trim();
    for (let i = 0; i < letters.length; i++) {
        n = n * 26 + (letters.charCodeAt(i) - A_CODE + 1);
    }
    return n;
}

// Парсеры для каждой операции:

/**
 * Разбирает новую упрощённую формулу =CFG_AddRowCatalog(...)
 * Ожидает ровно 8 аргументов:
 *  0) 'CRUD КАТАЛОГ'!D1000       — триггер-ячейка на листе CRUD
 *  1) 'КАТАЛОГ'!D1001            — чек-бокс-триггер на листе «КАТАЛОГ»
 *  2) headerRow                  — номер строки заголовков на «КАТАЛОГ»
 *  3) baseRow                    — первая строка для вставки новых
 *  4) startCol                   — первый столбец блока на CRUD-листе
 *  5) triggerCol                 — столбец чек-боксов на CRUD-листе
 *  6) destInsertCol              — столбец, куда вставлять новые строки
 *  7) blockRanges                — строка вида "[F:N;CM:DI;…]" (диапазоны колонок)
 */
function getAddRowCatalogConfig() {
    const ss   = SpreadsheetApp.getActive();
    const f    = ss.getRange('ConfigCat!A1').getFormula();
    if (!f.includes('CFG_AddRowCatalog(')) throw new Error('В ConfigCat!A1 нет CFG_AddRowCatalog');
    const body = f.slice(f.indexOf('(')+1, f.lastIndexOf(')'));
    const args = splitArgsTopLevel(body).map(s=>s.trim());
    if (args.length !== 8) throw new Error(`Ожидал 8 аргументов, получил ${args.length}`);

    // 0) Триггер: 'CRUD КАТАЛОГ'!D1000
    const [crudRaw, crudCell]   = args[0].split('!');
    // 1) Чек-бокс в результате: 'КАТАЛОГ'!D1001
    const [resRaw,  resCell ]   = args[1].split('!');

    // 2–6) Числовые параметры
    const headerRow    = Number(args[2]);
    const baseRow      = Number(args[3]);
    const startCol     = Number(args[4]);
    const triggerCol   = Number(args[5]);
    const destInsertCol= Number(args[6]);

    // 7) Разбираем блоки вида "[F:N;CM:DI;…]"
    const blockRanges = parseBlockRanges_( args[7].replace(/^['"]+|['"]+$/g,'') );

    return {
        triggerSheetName: crudRaw.replace(/^['"]+|['"]+$/g,''),
        triggerRangeA1:   crudCell.replace(/^['"]+|['"]+$/g,''),
        resultSheetName:  resRaw.replace(/^['"]+|['"]+$/g,''),
        resultRangeA1:    resCell.replace(/^['"]+|['"]+$/g,''),
        headerRow,
        baseRow,
        startCol,
        triggerCol,
        destInsertCol,
        blockRanges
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

/**
 * Читает формулу =CFG_InputIdCatalog(...) из ConfigCat!A3 и возвращает полноценный конфиг для onEdit_inputIdCatalog.
 */
function getInputIdCatalogConfig() {
    const ss  = SpreadsheetApp.getActive();
    const f   = ss.getRange('ConfigCat!A3').getFormula();
    if (!f.includes('CFG_InputIdCatalog(')) {
        throw new Error('В ConfigCat!A3 нет CFG_InputIdCatalog');
    }
    // вырезаем аргументы между скобками и разбиваем
    const body = f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'));
    const args = splitArgsTopLevel(body).map(s => s.trim());
    if (args.length < 8) {
        throw new Error(`Ожидал 8 аргументов в A3, получил ${args.length}`);
    }

    // 1) триггер: 'CRUD КАТАЛОГ'!D1005 или "CRM!J10"
    const trg = _parseTrigger(args[0]);
    // 2) лист-источник данных
    const srcSheetName = args[1].replace(/^['"]+|['"]+$/g, '');
    // 3) диапазон строк триггера "1000:1004" → [1000,1001,1002,1003,1004]
    const [startRow, endRow] = args[2].replace(/^['"]+|['"]+$/g, '').split(':').map(Number);
    const targetRows = [];
    for (let r = startRow; r <= endRow; r++) targetRows.push(r);
    // 4–6) числовые параметры
    const triggerCol   = Number(args[3]);
    const headerRow    = Number(args[4]);
    const sourceKeyCol = Number(args[5]);
    // 7) блоки колонок для копирования
    const blocks       = parseBlockRanges_(args[6].replace(/^['"]+|['"]+$/g, ''));
    // 8) игнорируемые колонки
    const ignoreCols   = parseIgnoreCols_(args[7].replace(/^['"]+|['"]+$/g, ''));

    return {
        triggerSheetName: trg.sheetName,
        triggerRangeA1:   trg.cellA1,
        srcSheetName,
        targetRows,
        triggerCol,
        headerRow,
        sourceKeyCol,
        blocks,
        ignoreCols
    };
}

function getDeleteCatalogConfig() {
    const ss  = SpreadsheetApp.getActive();
    const f   = ss.getRange('ConfigCat!A4').getFormula();
    const args = splitArgsTopLevel(
        f.slice(f.indexOf('(')+1, f.lastIndexOf(')'))
    ).map(s=>s.trim());
    if (args.length !== 4) throw new Error(`Ожидал 4 аргумента, получил ${args.length}`);

    const trgAny  = _parseTrigger(args[0]);
    const trgChk  = _parseTrigger(args[1]);
    const result  = args[2].replace(/^['"]+|['"]+$/g,'');
    const keyCol  = Number(args[3]);

    return {
        triggerSheetName: trgAny.sheetName,
        triggerCellA1:    trgChk.cellA1,
        resultSheetName:  result,
        keyCol
    };
}