/**
 * Плейсхолдер-функція для передачі трьох параметрів.
 *
 * @param {Range|any[][]} editRange   Діапазон редагування
 * @param {string}        sheetName   Назва цільового аркуша
 * @param {Range|any[][]} extraRange  Додатковий діапазон
 * @return {string}                   "OK" – просто маркер, що формула коректна
 * @customfunction
 */
function MyParams(editRange, sheetName) {
  return "OK";
}

function onEditGrabParams(e) {
  const rng   = e.range;
  const sheet = rng.getSheet();

  // реагуємо лише на зміну A2 аркуша «Аркуш11»
  if (sheet.getName() !== 'Аркуш11' || rng.getA1Notation() !== 'A2') return;

  // === читаємо саме формулу з B2 =========================
  const cellB2     = sheet.getRange('B2');
  const formulaB2  = cellB2.getFormula();        // якщо формула є → текст, інакше пусто
  const shownValue = cellB2.getDisplayValue();   // те, що бачить користувач

  const msg = formulaB2
            ? `Формула в B2:  ${formulaB2}`
            : `У B2 немає формули, показане значення:  ${shownValue}`;

  // toast + лог
  sheet.getParent().toast(msg, 'Аркуш11!B2', 7);
  Logger.log(msg);
}