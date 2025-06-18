/**
 * Конфіґ для onEdit_addRowCatalog.
 * Приклад використання в комірці: =CFG_AddRowCatalog("CRUD КАТАЛОГ";"D1000")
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
 * Розбирає формулу в Аркуш9!C1 і повертає параметри.
 * @return {{sheetName:string, cellA1:string}}
 */
function getAddRowCatalogCfg_() {
  const CONFIG_CELL = 'Аркуш9!C1';
  const cfgRange   = SpreadsheetApp.getActive().getRange(CONFIG_CELL);
  const formula    = cfgRange.getFormula();                  // текст формули

  if (!formula) throw new Error(`У ${CONFIG_CELL} немає формули CFG_AddRowCatalog`);

  // виловлюємо два аргументи у лапках, розділені ;
  const re = /CFG_AddRowCatalog\(\s*"([^"]+)"\s*;\s*"([^"]+)"\s*\)/i;
  const m  = formula.match(re);
  if (!m)  throw new Error(`Не можу розібрати формулу в ${CONFIG_CELL}`);

  return { sheetName: m[1], cellA1: m[2] };
}


// #2

/**
 * Конфіґ для onEdit_checkBoxCatalog.
 * Приклад у D1:  =CFG_EditCatalog("CRUD КАТАЛОГ";"D1005")
 *
 * @param {string} triggerSheetName аркуш із чекбоксом
 * @param {string} triggerCellA1    A1-адреса чекбокс-комірки
 * @return {string}                 "OK" (маркер успіху)
 * @customfunction
 */
function CFG_EditCatalog(triggerSheetName, triggerCellA1) {
  return "OK";
}


/**
 * Зчитує та розбирає формулу в Аркуш9!D1.
 * Повертає {sheetName, cellA1}.
 *
 * @throws {Error} якщо формулу не знайдено або не вдалось розпарсити.
 */
function getEditCatalogCfg_() {
  const CONFIG_CELL = 'Аркуш9!D1';
  const cfgRange    = SpreadsheetApp.getActive().getRange(CONFIG_CELL);
  const formula     = cfgRange.getFormula();

  if (!formula) {
    throw new Error(`У ${CONFIG_CELL} немає формули CFG_EditCatalog`);
  }

  // Виловлюємо два рядкові аргументи, розділені крапкою-з комою
  const re = /CFG_EditCatalog\(\s*"([^"]+)"\s*;\s*"([^"]+)"\s*\)/i;
  const m  = formula.match(re);

  if (!m) {
    throw new Error(`Не можу розібрати формулу в ${CONFIG_CELL}`);
  }

  return { sheetName: m[1], cellA1: m[2] };
}
