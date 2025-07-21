/**
 * Утилиты (импортируйте из ConfigUtil.js или объявите здесь):
 *   function parseRowRange(txt) { … }
 *   function parseBlockRanges(txt) { … }
 */

function _parseTrigger(arg) {
    const [sh, cell] = arg.split('!');
    return {
        sheetName: sh.replace(/^['"]+|['"]+$/g,'').trim(),
        cellA1:    cell.replace(/^['"]+|['"]+$/g,'').trim()
    };
}

/**
 * Утилиты (импортируйте из ConfigUtil.js или объявите здесь):
 *   // возвращает массив [startRow, endRow]
 *   function parseRowRange(txt) { … }
 *   // возвращает массив блоков, каждый — {startCol, endCol}
 *   function parseBlockRanges(txt) { … }
 */

/**
 * Разбивает строку аргументов на части по «;», но игнорирует «;» внутри кавычек.
 * @param {string} raw — строка вида "arg1;arg2;\"foo;bar\";arg4"
 * @return {string[]}
 */
function splitArgsOutsideQuotes(raw) {
    const args = [];
    let cur = '';
    let inSingle = false, inDouble = false;
    for (let ch of raw) {
        if (ch === '"' && !inSingle) {
            inDouble = !inDouble;
            cur += ch;
        } else if (ch === "'" && !inDouble) {
            inSingle = !inSingle;
            cur += ch;
        } else if (ch === ';' && !inSingle && !inDouble) {
            args.push(cur.trim());
            cur = '';
        } else {
            cur += ch;
        }
    }
    if (cur.trim() !== '') args.push(cur.trim());
    return args;
}

function getAddTechDeviceConfig() {
    const ss  = SpreadsheetApp.getActive();
    const f   = ss.getRange('Config!A1').getFormula();
    const raw = f.slice(f.indexOf('(') + 1, f.lastIndexOf(')'));
    const args = splitArgsOutsideQuotes(raw);

    if (args.length !== 10) {
        throw new Error(`Ожидал 10 аргументів, отримав ${args.length}`);
    }

    // 0. Где стоит чек‑бокс
    const trg = _parseTrigger(args[0]);

    // 1. Лист, куда добавляем
    const resultSheetName = args[1].replace(/^['"]+|['"]+$/g, '');

    // 2–8. Цифровые параметры
    const headerRow  = Number(args[2]);
    const baseRow    = Number(args[3]);
    const maxOffset  = Number(args[4]);
    const startCol   = Number(args[5]);
    const triggerCol = Number(args[6]);
    const keyOffset  = Number(args[7]);

    // 9. Диапазоны блоков вида "[E:G;J:L;P:R]"
    const blockRangesRaw = args[8].replace(/^['"]+|['"]+$/g, '');
    const blockRanges    = parseBlockRanges(blockRangesRaw);

    // 10. Игнор‑заголовки: либо JSON‑массив, либо Named Range
    const rawIgnored = args[9].replace(/^['"]+|['"]+$/g, '').trim();
    let ignoredHeaders;
    if (rawIgnored.startsWith('[')) {
        // если пользователь напрямую прописал ["A","B","C"]
        ignoredHeaders = JSON.parse(rawIgnored);
    } else {
        // иначе — это имя Named Range
        const nr = ss.getRangeByName(rawIgnored);
        ignoredHeaders = nr.getValues().flat().filter(v => v != null && v !== '');
    }

    return {
        triggerSheetName: trg.sheetName,
        triggerCellA1:    trg.cellA1,
        resultSheetName,
        headerRow,
        baseRow,
        maxOffset,
        startCol,
        triggerCol,
        keyOffset,
        blockRanges,
        ignoredHeaders
    };
}

/**
 * CFG_UpdateKeyTechDevice(triggerRange; sourceSheet; rowsRange; triggerCol;
 *                         sourceKeyCol; headerRow; ignoredRangeName)
 */
function getUpdateKeyTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const fmla = ss.getRange('Config!A2').getFormula();
    if (!fmla.includes('CFG_UpdateKeyTechDevice(')) throw new Error('В Config!A2 нет CFG_UpdateKeyTechDevice');
    const args = fmla.slice(fmla.indexOf('(')+1, fmla.lastIndexOf(')'))
        .split(';').map(s=>s.trim());
    if (args.length < 7) throw new Error(`Ожидал 7 аргументов, получил ${args.length}`);
    const trgRange = _parseTrigger(args[0]); // sheet!J279:J283
    return {
        triggerSheetName: trgRange.sheetName,
        keyRangeA1:       trgRange.cellA1,
        sourceSheetName:  args[1].replace(/^"+|"+$/g,''),
        keyRows:          parseRowRange(args[2].replace(/^"+|"+$/g,'')),
        triggerCol:       Number(args[3]),
        sourceKeyCol:     Number(args[4]),
        headerRow:        Number(args[5]),
        ignoredHeaders:   ss.getRangeByName(args[6]).getValues().flat()
    };
}

/**
 * CFG_EditTechDevice → config object
 */
function getEditTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const fmla = ss.getRange('Config!A3').getFormula();
    if (!fmla.includes('CFG_EditTechDevice(')) {
        throw new Error('В Config!A3 нет CFG_EditTechDevice');
    }

    // Получаем текст аргументов между скобками и сплитим по ;
    const args = fmla
        .slice(fmla.indexOf('(') + 1, fmla.lastIndexOf(')'))
        .split(';')
        .map(s => s.trim());

    if (args.length < 9) {
        throw new Error(`Ожидал 9 аргументов в CFG_EditTechDevice, получил ${args.length}`);
    }

    // 1) triggerCell
    const trg        = _parseTrigger(args[0]);
    // 2) sourceSheetName
    const sourceSh   = args[1].replace(/^"+|"+$/g,'');
    // 3) keyRowsRange → [279,280…]
    const keyRows    = parseRowRange(args[2].replace(/^"+|"+$/g,''));
    // 4) editCol
    const editCol    = Number(args[3]);
    // 5) sourceKeyCol
    const sourceKeyCol = Number(args[4]);
    // 6) triggerCol
    const triggerCol = Number(args[5]);
    // 7) headerRow
    const headerRow  = Number(args[6]);
    // 8) startCol
    const startCol   = Number(args[7]);
    // 9) ignoredHeaders
    const ignored    = ss.getRangeByName(args[8]).getValues().flat();

    return {
        // для сервиса
        calcSheetName:    trg.sheetName,
        sourceSheetName:  sourceSh,
        editCol,
        sourceKeyCol,
        triggerCol,
        headerRow,
        startCol,
        keyRows,
        ignoredHeaders:   ignored,
        // для контроллера
        triggerSheetName: trg.sheetName,
        triggerCellA1:    trg.cellA1
    };
}

/**
 * CFG_DeleteTechDevice(trigger; resultSheet; keyCell; headerRow)
 */
function getDeleteTechDeviceConfig() {
    const ss   = SpreadsheetApp.getActive();
    const fmla = ss.getRange('Config!A4').getFormula();
    if (!fmla.includes('CFG_DeleteTechDevice(')) {
        throw new Error('В Config!A4 нет CFG_DeleteTechDevice');
    }

    const args = fmla
        .slice(fmla.indexOf('(') + 1, fmla.lastIndexOf(')'))
        .split(';')
        .map(s => s.trim());
    if (args.length < 4) {
        throw new Error(`Ожидал 4 аргумента, получил ${args.length}`);
    }

    const trg          = _parseTrigger(args[0]);               // {sheetName,cellA1}
    const resultSheet  = args[1].replace(/^"+|"+$/g,'');       // без кавычек
    const keyTrigger   = _parseTrigger(args[2]);
    const headerRow    = Number(args[3]);

    return {
        // для контроллера и сервиса — ЕДИНЫЕ имена
        triggerSheetName: trg.sheetName,  // e.g. "CRUD Д пристроїв"
        triggerCellA1:    trg.cellA1,     // e.g. "D284"
        resultSheetName:  resultSheet,    // e.g. "Д пристроїв"
        keyCellA1:        keyTrigger.cellA1,  // e.g. "J284"
        headerRow                        // e.g. 5
    };
}