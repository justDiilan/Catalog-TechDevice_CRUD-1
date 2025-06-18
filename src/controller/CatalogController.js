function onEdit_addRowCatalog(e) {
  const { sheetName, cellA1 } = getAddRowCatalogCfg_(); // читаємо конфіґ

  const rng  = e.range;
  const sh   = rng.getSheet();

  if (sh.getName() === sheetName &&
      rng.getA1Notation() === cellA1 &&
      rng.isChecked()) {

    const ui  = SpreadsheetApp.getUi();
    const res = ui.alert(
      'Додавання рядків',
      "Ви хочете додати рядки до 'КАТАЛОГ'?",
      ui.ButtonSet.YES_NO
    );

    if (res === ui.Button.YES) addMultipleRowsByPrompt_cat();
    rng.uncheck();
  }
}

function onEdit_checkBoxCatalog(e) {
  const sheetName = 'CRUD КАТАЛОГ';
  const chkCell   = 'D1005';

  const range = e.range;
  const sh = range.getSheet();
  if (sh.getName() !== sheetName) return;

  if (range.getA1Notation() === chkCell && range.isChecked()) {
    const ui = SpreadsheetApp.getUi();
    const res = ui.alert('Редагування', 'Ви хочете перенести зміни до «КАТАЛОГ»?', ui.ButtonSet.YES_NO);
    if (res === ui.Button.YES) {
      editFromCrudToResult_cat();
    }
    range.uncheck();
  }
}

function onEdit_inputIdCatalog(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(0)) return;

  try {
    const sheetName    = 'CRUD КАТАЛОГ';
    const srcSheetName = 'КАТАЛОГ';
    const targetRows   = [1005, 1006, 1007, 1008, 1009];
    const triggerCol   = 6;         // F

    const BLOCK1_START    = 6,   BLOCK1_END    = 14;
    const BLOCK2_START    = 91,  BLOCK2_END    = 113;
    const DUP_BLOCK_START = 117, DUP_BLOCK_END = 188;
    const BLOCK3_START    = 190, BLOCK3_END    = 205;
    const IGNORE_COL      = 112;

    const range = e.range;
    const sh    = range.getSheet();
    if (sh.getName() !== sheetName) return;

    const row = range.getRow(), col = range.getColumn();
    if (!targetRows.includes(row) || col !== triggerCol) return;

    const id = (e.value || '').toString().trim();
    if (!id) return;

    const ss     = SpreadsheetApp.getActiveSpreadsheet();
    const src    = ss.getSheetByName(srcSheetName);
    const srcHdr = src.getRange(5, 1, 1, src.getLastColumn()).getValues()[0];
    const idCol  = srcHdr.indexOf('Артикул');
    if (idCol === -1) {
      SpreadsheetApp.getUi().alert('У «КАТАЛОГ» не знайдено «Артикул».');
      return;
    }

    const ids = src.getRange(1, idCol + 1, src.getLastRow()).getValues();
    let srcRow = ids.findIndex(r => (r[0] || '').toString().trim() === id);
    if (srcRow === -1) {
      safeClearRowCat(sh, row, 6, 5);
      return;
    }
    srcRow += 1;

    const tgtHdr  = sh.getRange(5, 6, 1, sh.getLastColumn() - 5).getValues()[0];
    const srcVals = src.getRange(srcRow, 1, 1, src.getLastColumn()).getValues()[0];

    const hdrCounter = {};
    const out = tgtHdr.map((h, i) => {
      const realCol = 6 + i;
      const allow =
        (
          (realCol >= BLOCK1_START && realCol <= BLOCK1_END) ||
          (realCol >= BLOCK2_START && realCol <= BLOCK2_END) ||
          (realCol >= DUP_BLOCK_START && realCol <= DUP_BLOCK_END) ||
          (realCol >= BLOCK3_START && realCol <= BLOCK3_END)
        ) && realCol !== IGNORE_COL;

      if (!allow || !h) return '';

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
  } finally {
    lock.releaseLock();
  }
}

function onEdit_deleteCatalogRow(e) {
  const sheet = e.range.getSheet();
  const sheetName = "CRUD КАТАЛОГ";

  if (sheet.getName() !== sheetName) return;

  const checkBoxCellDelete = 'D1010';

  if (e.range.getA1Notation() === checkBoxCellDelete && e.range.isChecked()) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      "Видалення",
      "Ви справді хочете видалити пристрій із 'КАТАЛОГ'?",
      ui.ButtonSet.YES_NO
    );

    if (response === ui.Button.YES) {
      deleteFromCrud_cat();
    }

    e.range.uncheck();
  }
}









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
