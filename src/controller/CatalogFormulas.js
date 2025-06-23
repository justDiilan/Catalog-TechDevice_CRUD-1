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
function getInputIdCatalogCfg_() {
  const CELL = 'Аркуш9!E1';
  const range = SpreadsheetApp.getActive().getRange(CELL);
  const formula = range.getFormula();
  Logger.log(`Читаємо формулу з ${CELL}: ${formula}`);

  if (!formula) throw new Error(`У ${CELL} немає формули CFG_InputIdCatalog`);

  // Оновлений регулярний вираз для правильної обробки формули
  const re = /CFG_InputIdCatalog\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*([A-Za-z0-9]+)\s*;\s*([0-9]+)\s*;\s*"([^"]+)"\s*;\s*"([^"]+)"\s*\)/i;
  const m = formula.match(re);

  // Логування: перевіряємо, чи правильно зчитано регулярним виразом
  Logger.log(`Розібрана формула: ${JSON.stringify(m)}`);

  if (!m) throw new Error(`Не можу розібрати формулу в ${CELL}`);

  // Обробка отриманих аргументів
  const triggerSheetName = m[1];  // 'CRUD КАТАЛОГ'
  const triggerCellA1 = m[2];     // 'C3'
  const sourceSheetName = m[3];   // 'КАТАЛОГ'
  const targetRowsText = m[4];    // '1005:1009'
  const triggerCol = m[5];        // 6
  const blockRangesRaw = m[6];    // 'F:N;CM:DI'
  const ignoreColsRaw = m[7];     // 'DH;M'

  Logger.log(`triggerSheetName: ${triggerSheetName}`);
  Logger.log(`triggerCellA1: ${triggerCellA1}`);
  Logger.log(`sourceSheetName: ${sourceSheetName}`);
  Logger.log(`targetRows: ${targetRowsText}`);
  Logger.log(`triggerCol: ${triggerCol}`);
  Logger.log(`blockRangesRaw: ${blockRangesRaw}`);
  Logger.log(`ignoreColsRaw: ${ignoreColsRaw}`);

  return {
    triggerSheetName,
    triggerCellA1,
    sourceSheetName,
    targetRows: parseRowRange_(targetRowsText),
    triggerCol: Number(triggerCol),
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


