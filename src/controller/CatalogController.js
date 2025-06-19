function onEdit_addRowCatalog(e) {
  const { sheetName, triggerCellA1 } = getAddRowCatalogCfg_();  // читаємо конфіґ

  const rng = e.range;
  const sh  = rng.getSheet();

  if (sh.getName() === sheetName &&
      rng.getA1Notation() === triggerCellA1 &&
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
  const { sheetName, chkCellA1 } = getEditCatalogCfg_();  // читаємо конфіґ

  const rng = e.range;
  const sh  = rng.getSheet();

  if (sh.getName() !== sheetName) return;

  if (rng.getA1Notation() === chkCellA1 && rng.isChecked()) {
    const ui  = SpreadsheetApp.getUi();
    const res = ui.alert(
      'Редагування',
      'Ви хочете перенести зміни до «КАТАЛОГ»?',
      ui.ButtonSet.YES_NO
    );

    if (res === ui.Button.YES) editFromCrudToResult_cat();
    rng.uncheck();
  }
}




/**
 * Зчитує формулу з Аркуш9!E1 та повертає
 *   { sheetName: 'CRUD КАТАЛОГ', triggerCellA1: 'C3', sourceSheetName: 'КАТАЛОГ', targetRows: [1005, 1006, 1007, 1008, 1009], triggerCol: 6, blockRanges: [...], ignoreCols: [...] }
 */
function getInputIdCatalogCfg_() {
  const CELL = 'Аркуш9!E1';
  const formula = SpreadsheetApp.getActive().getRange(CELL).getFormula();

  if (!formula) throw new Error(`У ${CELL} немає формули CFG_InputIdCatalog`);

  const re = /CFG_InputIdCatalog\(\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*'([^']+)'!([A-Za-z]+\d+)\s*;\s*([0-9]+)\s*;\s*"(.*?)"\s*;\s*"(.*?)"\s*\)/i;
  const m = formula.match(re);
  if (!m) throw new Error(`Не можу розібрати формулу в ${CELL}`);

  // Читаємо значення з H2 і H3
  const blockRanges = SpreadsheetApp.getActive().getRange('H2').getValue();
  const ignoreCols = SpreadsheetApp.getActive().getRange('H3').getValue();

  return {
    triggerSheetName: m[1],               // 'CRUD КАТАЛОГ'
    triggerCellA1: m[2],                  // 'C3'
    sourceSheetName: m[3],                // 'КАТАЛОГ'
    targetRows: parseRowRange_(m[4]),     // '1005:1009'
    triggerCol: parseInt(m[5], 10),      // 6
    blockRanges: blockRanges.split(';').map(x => x.trim()),   // Розділяємо на масив
    ignoreCols: ignoreCols.split(';').map(x => x.trim())      // Розділяємо на масив
  };
}

/** "1005:1009" → [1005,1006,1007,1008,1009] */
function parseRowRange_(txt) {
  const [a, b] = txt.split(':').map(t => parseInt(t.trim(), 10));
  const out = [];
  for (let i = a; i <= b; i++) out.push(i);
  return out;
}


function onEdit_deleteCatalogRow(e) {
  const { sheetName, chkCellA1 } = getDeleteCatalogCfg_();  // читаємо конфіг

  const sheet = e.range.getSheet();
  if (sheet.getName() !== sheetName) return;

  if (e.range.getA1Notation() === chkCellA1 && e.range.isChecked()) {
    const ui = SpreadsheetApp.getUi();
    const res = ui.alert(
      'Видалення',
      "Ви справді хочете видалити пристрій із 'КАТАЛОГ'?",
      ui.ButtonSet.YES_NO
    );

    if (res === ui.Button.YES) deleteFromCrud_cat();

    e.range.uncheck();
  }
}

