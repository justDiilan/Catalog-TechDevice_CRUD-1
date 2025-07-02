/**
 * @customfunction
 * @param {A1Notation} triggerCell            Ссылка на чек-бокс, напр. 'CRUD Д пристроїв'!D274
 * @param {string}     resultSheetName        Имя листа-результата, напр. "Д пристроїв"
 * @param {number}     headerRow              Номер строки заголовков, напр. 5
 * @param {number}     baseRow                Базовая строка CRUD-блока, напр. 274
 * @param {number}     maxOffset              Кол-во строк в CRUD-блоке, напр. 5
 * @param {number}     startCol               Первая колонка блока (A→1)
 * @param {number}     triggerCol             Колонка чек-бокса (D→4 или K→11)
 * @param {number}     keyOffset              Колонка ключа (E→5)
 * @param {string}     blockRanges            Текст вида "[E:G;J:L;P:R]"
 * @param {Range}      ignoredHeadersRange    Именованный диапазон для игнор-заголовков
 * @return {string}                          Всегда "OK"
 */
function CFG_AddTechDevice(triggerCell,
                           resultSheetName,
                           headerRow,         // ← добавили
                           baseRow,
                           maxOffset,
                           startCol,
                           triggerCol,
                           keyOffset,
                           blockRanges,
                           ignoredHeadersRange) {
    return "OK";
}

/**
 * @customfunction
 * @param {A1Notation} keyRangeA1             Диапазон ключей, напр. 'CRUD Д пристроїв'!J279:J283
 * @param {string}     sourceSheetName        Лист-источник, напр. "Д пристроїв"
 * @param {string}     keyRowsRange           Текст вида "279:283"
 * @param {number}     triggerCol             Колонка для ввода ключа (J→10)
 * @param {number}     sourceKeyCol           Колонка ключа в источнике (E→5)
 * @param {number}     headerRow              Строка заголовков (5)
 * @param {Range}      ignoredHeadersRange    Именованный диапазон для игнор-заголовков
 * @return {string}                          Всегда "OK"
 */
function CFG_UpdateKeyTechDevice(keyRangeA1, sourceSheetName,
                                 keyRowsRange, triggerCol,
                                 sourceKeyCol, headerRow,
                                 ignoredHeadersRange) {
    return "OK";
}

/**
 * @customfunction
 * @param {A1Notation} triggerCell            Ссылка на чек-бокс, напр. 'CRUD Д пристроїв'!D279
 * @param {string}     sourceSheetName        Лист-результата, напр. "Д пристроїв"
 * @param {string}     keyRowsRange           Текст вида "279:283"
 * @param {number}     editCol                 Колонка, где вводят ключ в CRUD (J→10)
 * @param {number}     sourceKeyCol           Колонка-ключа в листе-результате (E→5)
 * @param {number}     triggerCol             Колонка чек-бокса (D→4)
 * @param {number}     headerRow              Строка заголовков (5)
 * @param {number}     startCol               Первая колонка для записи данных (A→1)
 * @param {Range}      ignoredHeadersRange    Именованный диапазон для игнор-заголовков
 * @return {string}                            Всегда "OK"
 */
function CFG_EditTechDevice(triggerCell,
                            sourceSheetName,
                            keyRowsRange,
                            editCol,
                            sourceKeyCol,
                            triggerCol,
                            headerRow,
                            startCol,
                            ignoredHeadersRange) {
    return "OK";
}

/**
 * @customfunction
 * @param {A1Notation} triggerCell            Ссылка на чек-бокс, напр. 'CRUD Д пристроїв'!D284
 * @param {string}     resultSheetName        Лист-результата, напр. "Д пристроїв"
 * @param {A1Notation} keyCellA1              Ссылка на ячейку с ключом, напр. 'CRUD Д пристроїв'!J284
 * @param {number}     headerRow              Строка заголовков (5)
 * @return {string}                          Всегда "OK"
 */
function CFG_DeleteTechDevice(triggerCell, resultSheetName,
                              keyCellA1, headerRow) {
    return "OK";
}
