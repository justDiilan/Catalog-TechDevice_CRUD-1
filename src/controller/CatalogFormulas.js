/**
 * Конфіґ для onEdit_addRowCatalog.
 * Приклад: =CFG_AddRowCatalog('CRUD КАТАЛОГ'!D3 ; 'CRUD КАТАЛОГ'!D1000)
 *
 * @param {string} triggerSheetName  аркуш із чекбоксом
 * @param {string} triggerCellA1     A1-нотація чекбокс-комірки
 * @return {string}                  "OK" (маркер успіху)
 * @customfunction
 */
function CFG_AddRowCatalog(triggerSheetName, triggerCellA1) {
  return "OK";
}




/**
 * Зчитує формулу з Аркуш9!C1 та повертає
 *   { sheetName: 'CRUD КАТАЛОГ', triggerCellA1: 'D1000' }.
 */
function getAddRowCatalogCfg_() {
  const CELL = 'Аркуш9!C1';
  const formula = SpreadsheetApp.getActive().getRange(CELL).getFormula();

  if (!formula) throw new Error(`У ${CELL} немає формули CFG_AddRowCatalog`);

  // Використовуємо правильний регулярний вираз для аналізу формули
  const re = /CFG_AddRowCatalog\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*\)/i;
  const m  = formula.match(re);
  if (!m)  throw new Error(`Не можу розібрати формулу в ${CELL}`);

  return {
    sheetName:     m[1],       // 'CRUD КАТАЛОГ'
    triggerCellA1: m[4],       // 'D1000'
  };
}




// #2

/**
 * Конфіґ для onEdit_checkBoxCatalog.
 * Приклад у D1: =CFG_EditCatalog('CRUD КАТАЛОГ'!D3 ; 'CRUD КАТАЛОГ'!D1005)
 *
 * @param {string} triggerSheetName  аркуш із чекбоксом
 * @param {string} triggerCellA1     A1-нотація чекбокс-комірки
 * @return {string}                  "OK" (маркер успіху)
 * @customfunction
 */
function CFG_EditCatalog(triggerSheetName, triggerCellA1) {
  return "OK";
}




/**
 * Зчитує формулу в Аркуш9!D1 та повертає
 *   { sheetName: 'CRUD КАТАЛОГ', chkCellA1: 'D1005' }.
 */
function getEditCatalogCfg_() {
  const CELL = 'Аркуш9!D1';
  const formula = SpreadsheetApp.getActive().getRange(CELL).getFormula();

  if (!formula) throw new Error(`У ${CELL} немає формули CFG_EditCatalog`);

  // Використовуємо правильний регулярний вираз для аналізу формули
  const re = /CFG_EditCatalog\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*\)/i;
  const m  = formula.match(re);
  if (!m)  throw new Error(`Не можу розібрати формулу в ${CELL}`);

  return {
    sheetName:     m[1],       // 'CRUD КАТАЛОГ'
    chkCellA1:     m[4],       // 'D1005'
  };
}






// #3

/**
 * Конфіґ для onEdit_inputIdCatalog.
 * Приклад: =CFG_InputIdCatalog('CRUD КАТАЛОГ'!C3 ; 'КАТАЛОГ'!C3 ; B1 ; B2 ; B3 ; H2 ; H3)
 *
 * @param {string} triggerSheetCell    посилання на клітинку на аркуші-тригері
 * @param {string} sourceIdCell        посилання на клітинку на аркуші-джерелі
 * @param {string} sourceSheetName     клітинка з назвою аркуша-джерела
 * @param {string} targetRowsRange     клітинка з текстом діапазону (наприклад, "1005:1009")
 * @param {number} triggerCol          номер колонки
 * @param {string} blockRangesRef      клітинка з текстовим описом блоків (наприклад, 'F:N;CM:DI')
 * @param {string} ignoreColsRef       клітинка з текстовим описом ігнорованих колонок (наприклад, 'DH;M')
 * @return {string} "OK"
 * @customfunction
 */
function CFG_InputIdCatalog(triggerSheetCell, sourceIdCell, sourceSheetName, targetRowsRange, triggerCol, blockRangesRef, ignoreColsRef) {
  return "OK";
}

/**
 * Зчитує формулу з Аркуш9!E1 та повертає
 *   { triggerSheetName: 'CRUD КАТАЛОГ', triggerCellA1: 'C3', sourceSheetName: 'КАТАЛОГ', targetRows: [1005, 1006, 1007, 1008, 1009], triggerCol: 6, blockRanges: [...], ignoreCols: [...] }
 */
/**
 * Зчитує формулу з Аркуш9!E1 та повертає
 *   { triggerSheetName: 'CRUD КАТАЛОГ', triggerCellA1: 'C3', sourceSheetName: 'КАТАЛОГ', targetRows: [1005, 1006, 1007, 1008, 1009], triggerCol: 6, blockRanges: [...], ignoreCols: [...] }
 */
function getInputIdCatalogCfg_() {
  const CELL = 'Аркуш9!E1';
  const sheet = SpreadsheetApp.getActive();
  const range = sheet.getRange(CELL);
  const formula = range.getFormula();

  Logger.log(`📥 Читаємо формулу з ${CELL}: ${formula}`);

  if (!formula) throw new Error(`❌ У ${CELL} немає формули CFG_InputIdCatalog`);

  // Парсимо формулу — підтримка як лапок, так і посилань
  const re = /CFG_InputIdCatalog\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*([A-Za-z]+\d+|".+?")\s*;\s*([A-Za-z]+\d+|".+?")\s*;\s*([A-Za-z]+\d+|".+?")\s*;\s*([A-Za-z]+\d+|".+?")\s*;\s*([A-Za-z]+\d+|".+?")\s*\)/i;
  const m = formula.match(re);

  if (!m) throw new Error(`❌ Не можу розібрати формулу в ${CELL}`);
  Logger.log(`🔍 Розібрана формула: ${JSON.stringify(m)}`);

  const triggerSheetName = m[1];
  const triggerCellA1 = m[2];
  const sourceSheetNameCell = m[5].replace(/^"|"$/g, '');
  const targetRowsRangeCell = m[6].replace(/^"|"$/g, '');
  const triggerColCell = m[7].replace(/^"|"$/g, '');
  const blockRangesRefCell = m[8].replace(/^"|"$/g, '');
  const ignoreColsRefCell = m[9].replace(/^"|"$/g, '');

  const getVal = a1 => sheet.getRange(a1).getValue().toString().trim();

  const sourceSheetName = getVal(sourceSheetNameCell);
  const targetRowsText = getVal(targetRowsRangeCell);
  const triggerCol = parseInt(getVal(triggerColCell), 10);

  const rawBlockRanges = getVal(blockRangesRefCell);
  const rawIgnoreCols = getVal(ignoreColsRefCell);

  // Видаляємо частини типу 'Лист'!F:N
  const blockRangesRaw = rawBlockRanges.replace(/'?[^']+'?!/g, '');
  const ignoreColsRaw = rawIgnoreCols.replace(/'?[^']+'?!/g, '');

  // Логування зчитаних параметрів
  Logger.log('📌 Параметри з клітинок:');
  Logger.log(`🔹 ${sourceSheetNameCell} (sourceSheetName): "${sourceSheetName}"`);
  Logger.log(`🔹 ${targetRowsRangeCell} (targetRowsRange): "${targetRowsText}"`);
  Logger.log(`🔹 ${triggerColCell} (triggerCol): ${triggerCol}`);
  Logger.log(`🔹 ${blockRangesRefCell} (blockRanges очищені): "${blockRangesRaw}"`);
  Logger.log(`🔹 ${ignoreColsRefCell} (ignoreCols очищені): "${ignoreColsRaw}"`);

  return {
    triggerSheetName,
    triggerCellA1,
    sourceSheetName,
    targetRows: parseRowRange_(targetRowsText),
    triggerCol: triggerCol,
    blockRanges: parseBlockRanges(blockRangesRaw),
    ignoreCols: parseIgnoreCols(ignoreColsRaw)
  };
}



function parseRowRange_(txt) {
  const [a, b] = txt.split(':').map(t => parseInt(t.trim(), 10));
  const out = [];
  for (let i = a; i <= b; i++) out.push(i);
  return out;
}

function parseBlockRanges(txt) {
  return txt
    .replace(/[\[\]]/g, '')
    .split(';')
    .map(range => range.trim())
    .filter(Boolean)
    .map(colRange => {
      const [start, end] = colRange.split(':');
      return [colToNum_(start), colToNum_(end)];
    });
}

function parseIgnoreCols(txt) {
  return txt
    .replace(/[\[\]]/g, '')
    .split(';')
    .map(col => col.trim())
    .filter(Boolean)
    .map(colToNum_);
}

function colToNum_(col) {
  let num = 0;
  for (let i = 0; i < col.length; i++) {
    num = num * 26 + (col.charCodeAt(i) - 64);
  }
  return num;
}

function onEdit_inputIdCatalog(e) {
  const cfg = getInputIdCatalogCfg_();  // читаємо конфіґ

  const rng = e.range;
  const sh  = rng.getSheet();
  if (sh.getName() !== cfg.triggerSheetName) return;

  const row = rng.getRow(), col = rng.getColumn();
  if (!cfg.targetRows.includes(row) || col !== cfg.triggerCol) return;

  const id = (e.value || '').toString().trim();
  if (!id) return;

  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const src      = ss.getSheetByName(cfg.sourceSheetName);
  const srcHdr   = src.getRange(5, 1, 1, src.getLastColumn()).getValues()[0];
  const idCol    = srcHdr.indexOf('Артикул');
  if (idCol === -1) {
    SpreadsheetApp.getUi().alert(`У «${cfg.sourceSheetName}» не знайдено «Артикул».`);
    return;
  }

  const ids   = src.getRange(1, idCol + 1, src.getLastRow()).getValues();
  let srcRow  = ids.findIndex(r => (r[0] || '').toString().trim() === id);
  if (srcRow === -1) {
    safeClearRowCat(sh, row, 6, 5);
    return;
  }
  srcRow += 1;

  const tgtHdr  = sh.getRange(5, 6, 1, sh.getLastColumn() - 5).getValues()[0];
  const srcVals = src.getRange(srcRow, 1, 1, src.getLastColumn()).getValues()[0];

  const hdrCounter = {};
  const out = tgtHdr.map((h, i) => {
    const realCol = 6 + i;                               // фактичний № колонки
    const inBlock = cfg.blockRanges.some(([s, e]) => realCol >= s && realCol <= e);
    const ignored = cfg.ignoreCols.includes(realCol);

    if (!inBlock || ignored || !h) return '';

    hdrCounter[h] = (hdrCounter[h] || 0) + 1;
    let found = 0;
    for (let j = 0; j < srcHdr.length; j++) {
      if (srcHdr[j] === h) {
        found++;
        if (found === hdrCounter[h]) return srcVals[j];
      }
    }
    return '';
  });

  sh.getRange(row, 6, 1, out.length).setValues([out]);
}




// 4


/**
 * =CFG_DeleteCatalogRow( 'CRUD КАТАЛОГ'!C3 ; 'CRUD КАТАЛОГ'!D1010 )
 * Повертає "OK", щоб конфіг був видимий Apps Script-у.
 *
 * @param {Range} triggerSheetAnyCell   будь-яка клітинка триґер-аркуша
 * @param {Range} triggerCheckBox       сам чекбокс
 * @return {string}                     "OK"
 * @customfunction
 */
function CFG_DeleteCatalogRow(triggerSheetAnyCell, triggerCheckBox) {
  return "OK";
}


/**
 * Зчитує формулу з Аркуш9!F1 та повертає
 *   { sheetName: 'CRUD КАТАЛОГ', chkCellA1: 'D1010' }.
 */
function getDeleteCatalogCfg_() {
  const CELL = 'Аркуш9!F1';
  const formula = SpreadsheetApp.getActive().getRange(CELL).getFormula();

  if (!formula) throw new Error(`У ${CELL} немає формули CFG_DeleteCatalogRow`);

  /* очікуємо: =CFG_DeleteCatalogRow('Sheet'!C3 ; 'Sheet'!D1010) */
  const re = /CFG_DeleteCatalogRow\(\s*'([^']+)'\s*!\s*[A-Za-z]+\d+\s*;\s*'([^']+)'\s*!\s*([A-Za-z]+\d+)\s*\)/i;
  const m  = formula.match(re);
  if (!m)  throw new Error(`Не можу розібрати формулу в ${CELL}`);

  const sheetName1 = m[1];
  const sheetName2 = m[2];
  const chkA1      = m[3];

  if (sheetName1 !== sheetName2) {
    throw new Error('Обидва аргументи мають посилатись на один і той самий аркуш-триґер.');
  }

  return { sheetName: sheetName1, chkCellA1: chkA1 };
}


