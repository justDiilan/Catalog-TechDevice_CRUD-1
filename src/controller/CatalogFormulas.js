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
 * Зчитує формулу в Аркуш9!D1 і повертає
 *   { sheetName: 'CRUD КАТАЛОГ', chkCellA1: 'D1005' }.
 */
function getEditCatalogCfg_() {
  const CELL = 'Аркуш9!D1';
  const formula = SpreadsheetApp.getActive().getRange(CELL).getFormula();

  if (!formula) throw new Error(`У ${CELL} немає формули CFG_EditCatalog`);

  /* очікуємо: =CFG_EditCatalog('CRUD КАТАЛОГ'!D3 ; 'CRUD КАТАЛОГ'!D1005) */
  const re = /CFG_EditCatalog\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*\)/i;
  const m  = formula.match(re);
  if (!m)  throw new Error(`Не можу розібрати формулу в ${CELL}`);

  return {
    sheetName:     m[1],        // 'CRUD КАТАЛОГ'
    chkCellA1:     m[4],        // 'D1005'
  };
}





// #3


/**
 * Конфіґ для onEdit_inputIdCatalog.
 * Приклад: =UpdateKey_CFG('CRUD КАТАЛОГ'!C3 ; 'CRUD КАТАЛОГ'!G2:M2 ; 1 ; "{H5:P5;E13:I14}" ; 'CRUD КАТАЛОГ'!F5 ; 'CRUD КАТАЛОГ'!C3:V7)
 *
 * @param {Range} triggerSheetAnyCell    будь-яка клітинка триґер-аркуша
 * @param {Range} triggerRangeBlock      діапазон стовпців для блоків
 * @param {Number} triggerRow            номер рядка для перевірки
 * @param {String} blockRanges           діапазони блоків (в текстовому вигляді)
 * @param {Range} triggerIgnoreCol       стовпці, які потрібно ігнорувати
 * @param {Range} triggerRowRange        діапазон рядків
 * @return {string}                      "OK"
 * @customfunction
 */
function UpdateKey_CFG(triggerSheetAnyCell, triggerRangeBlock, triggerRow, blockRanges, triggerIgnoreCol, triggerRowRange) {
  return "OK";
}


/**
 * Зчитує формулу з Аркуш9!E1 і повертає
 *   { sheetName: 'CRUD КАТАЛОГ', triggerRangeBlock: 'G2:M2', triggerRow: 1, blockRanges: ['H5:P5', 'E13:I14'], triggerIgnoreCol: 'F5', triggerRowRange: 'C3:V7' }
 */
function getInputIdCatalogCfg_() {
  const CELL = 'Аркуш9!E1';
  const formula = SpreadsheetApp.getActive().getRange(CELL).getFormula();

  if (!formula) throw new Error(`У ${CELL} немає формули UpdateKey_CFG`);

  /* очікуємо: =UpdateKey_CFG('CRUD КАТАЛОГ'!C3 ; 'CRUD КАТАЛОГ'!G2:M2 ; 1 ; "{H5:P5;E13:I14}" ; 'CRUD КАТАЛОГ'!F5 ; 'CRUD КАТАЛОГ'!C3:V7) */
  const re = /UpdateKey_CFG\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+:\w+\d+)\s*;\s*([0-9]+)\s*;\s*"(.*?)"\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+:\w+\d+)\s*\)/i;
  const m  = formula.match(re);
  if (!m)  throw new Error(`Не можу розібрати формулу в ${CELL}`);

  return {
    sheetName:     m[1],
    triggerRangeBlock:  m[2],
    triggerRow:    parseInt(m[5], 10),
    blockRanges:   m[6].split(';').map(x => x.trim()),   // розбиваємо діапазони блоків
    triggerIgnoreCol:  m[7],
    triggerRowRange:   m[8]
  };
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


