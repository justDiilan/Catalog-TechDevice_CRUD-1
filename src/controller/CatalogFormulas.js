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
 * Приклад: =CFG_InputIdCatalog('CRUD КАТАЛОГ'!C3 ; 'CRUD КАТАЛОГ'!D1005 ; 'КАТАЛОГ' ; '1005:1009' ; 6 ; "[F:N;CM:DI;DM:GF;GH:GW]" ; "[DH;M]")
 *
 * @param {string} triggerSheetName   аркуш для триґера
 * @param {string} triggerCellA1      клітинка для триґера
 * @param {string} sourceSheetName    аркуш джерела
 * @param {string} targetRows         діапазон рядків
 * @param {number} triggerCol         триґерний стовпець
 * @param {string} blockRanges        блоки діапазонів
 * @param {string} ignoreCols         ігноровані стовпці
 * @return {string}                   "OK"
 * @customfunction
 */
function CFG_InputIdCatalog(triggerSheetName, triggerCellA1, sourceSheetName, targetRows, triggerCol, blockRanges, ignoreCols) {
  return "OK";
}




/**
 * Зчитує формулу з Аркуш9!E1 та повертає
 *   { sheetName: 'CRUD КАТАЛОГ', triggerCellA1: 'C3', sourceSheetName: 'КАТАЛОГ', targetRows: [1005, 1006, 1007, 1008, 1009], triggerCol: 6, blockRanges: [...], ignoreCols: [...] }
 */
function getInputIdCatalogCfg_() {
  const CELL = 'Аркуш9!E1';
  const formula = SpreadsheetApp.getActive().getRange(CELL).getFormula();

  // Логування: виводимо формулу
  Logger.log(`Читаємо формулу з ${CELL}: ${formula}`);

  if (!formula) throw new Error(`У ${CELL} немає формули CFG_InputIdCatalog`);

  // Оновлений регулярний вираз для правильного парсингу
  const re = /CFG_InputIdCatalog\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*([0-9]+)\s*;\s*"([^"]+)"\s*;\s*"([^"]+)"\s*\)/i;
  const m = formula.match(re);

  // Логування: перевіряємо, чи правильно зчитано регулярним виразом
  Logger.log(`Розібрана формула: ${JSON.stringify(m)}`);

  if (!m) throw new Error(`Не можу розібрати формулу в ${CELL}`);

  // Читаємо значення з H2 та H3
  const blockRanges = SpreadsheetApp.getActive().getRange('H2').getValue();
  const ignoreCols = SpreadsheetApp.getActive().getRange('H3').getValue();

  // Логування: виводимо значення з H2 та H3
  Logger.log(`Значення з H2 (блоки): ${blockRanges}`);
  Logger.log(`Значення з H3 (ігноровані стовпці): ${ignoreCols}`);

  // Розбір масивів
  return {
    triggerSheetName: m[1],               // 'CRUD КАТАЛОГ'
    triggerCellA1: m[2],                  // 'C3'
    sourceSheetName: m[3],                // 'КАТАЛОГ'
    targetRows: parseRowRange_(m[4]),     // '1005:1009'
    triggerCol: parseInt(m[5], 10),      // 6
    blockRanges: parseBlockRanges(blockRanges),   // Розбір блоку
    ignoreCols: parseIgnoreCols(ignoreCols)      // Розбір ігнорованих стовпців
  };
}

/** "1005:1009" → [1005,1006,1007,1008,1009] */
function parseRowRange_(txt) {
  const [a, b] = txt.split(':').map(t => parseInt(t.trim(), 10));
  const out = [];
  for (let i = a; i <= b; i++) out.push(i);
  return out;
}

/** Розбирає блоки діапазонів (наприклад, F:N, CM:DI тощо) */
function parseBlockRanges(txt) {
  return txt
    .replace(/[\[\]]/g, '')  // Видаляємо квадратні дужки
    .split(';')              // Розбиваємо на блоки
    .map(range => range.trim());
}

/** Розбирає ігноровані колонки (наприклад, DH, M) */
function parseIgnoreCols(txt) {
  return txt
    .replace(/[\[\]]/g, '')  // Видаляємо квадратні дужки
    .split(';')              // Розбиваємо на окремі стовпці
    .map(col => col.trim());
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


