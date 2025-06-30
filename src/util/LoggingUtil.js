function ensureLogSheet(logSheetName) {
    const ss = SpreadsheetApp.getActive();
    let sheet = ss.getSheetByName(logSheetName);
    if (!sheet) {
        sheet = ss.insertSheet(logSheetName);
        sheet.appendRow([
            'Редагувальник',  // хто
            'Операція',       // тип
            'Статус',         // успіх/помилка/пропущено
            'Коментар',       // деталі або текст помилки
            'Час'             // timestamp
        ]);
    }
    return sheet;
}

/**
 * Базова функція логування.
 * @param {string} logSheetName — назва листа (наприклад, 'CatalogLog' або 'TechDeviceLog')
 * @param {OperationType} operation
 * @param {StatusType} status
 * @param {string} comment
 */
function MyLogFunc(logSheetName, operation, status, comment) {
    const sheet = ensureLogSheet(logSheetName);
    const user = Session.getActiveUser().getEmail() || 'unknown';
    const timestamp = new Date();
    sheet.appendRow([ user, operation, status, comment, timestamp ]);
}

/** Обгортка для логування операцій на «Д пристроїв» */
function TechDeviceLog(operation, status, comment) {
    MyLogFunc('Технічний пристрій ЛОГ', operation, status, comment);
}

/** Обгортка для логування операцій на «КАТАЛОГ» */
function CatalogLog(operation, status, comment) {
    MyLogFunc('Каталог ЛОГ', operation, status, comment);
}
