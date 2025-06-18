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



// #3


/**
 * @customfunction
 * =CFG_InputIdCatalog("CRUD КАТАЛОГ";"КАТАЛОГ";"1005:1009";6;"[F:N;CM:DI;DM:GF;GH:GW]";"[DH]")
 * Просто повертає "OK" — потрібна, щоб конфіг був видимий Apps Script-у.
 */
function CFG_InputIdCatalog(triggerSheet, sourceSheet, targetRows,
                            triggerCol, blockRanges, ignoreCols) {
  return "OK";
}


/* ===== util ===== */
const A_CODE = 'A'.charCodeAt(0);

/** A->1, Z->26, AA->27 … */
function colLetterToNumber_(letters) {
  let n = 0;
  letters = letters.toUpperCase().trim();
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - A_CODE + 1);
  }
  return n;
}

/** "1005:1009" → [1005,1006,1007,1008,1009] */
function parseRowRange_(txt) {
  const [a, b] = txt.split(':').map(t => parseInt(t.trim(), 10));
  const out = [];
  for (let i = a; i <= b; i++) out.push(i);
  return out;
}

/** "[F:N;CM:DI]" → [[6,14],[91,113]] */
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

/** "[DH;ZZ]" → [112,702] */
function parseIgnoreCols_(txt) {
  return txt
    .replace(/[\[\]]/g, '')
    .split(/[,;]+/)
    .map(s => s.trim())
    .filter(Boolean)
    .map(colLetterToNumber_);
}

/** Читає формулу з Аркуш9!E1 і повертає обʼєкт-конфіг. */
function getInputIdCatalogCfg_() {
  const CELL = 'Аркуш9!E1';
  const fmla = SpreadsheetApp.getActive().getRange(CELL).getFormula();
  if (!fmla) throw new Error(`У ${CELL} немає формули CFG_InputIdCatalog`);

  const re = /CFG_InputIdCatalog\(\s*"([^"]+)"\s*;\s*"([^"]+)"\s*;\s*"([^"]+)"\s*;\s*([0-9]+)\s*;\s*"([^"]+)"\s*;\s*"([^"]+)"\s*\)/i;
  const m  = fmla.match(re);
  if (!m)  throw new Error(`Не можу розібрати формулу в ${CELL}`);

  return {
    sheetName:     m[1],
    srcSheetName:  m[2],
    targetRows:    parseRowRange_(m[3]),
    triggerCol:    parseInt(m[4], 10),
    blocks:        parseBlockRanges_(m[5]),
    ignoreCols:    parseIgnoreCols_(m[6]),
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


