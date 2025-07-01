/**
 * @customfunction
 * @param {A1Notation} triggerCell            Ссылка на чек-бокс-триггер, например 'CRUD Д пристроїв'!D274
 * @param {string}     resultSheetName        Имя листа-результата, например "Д пристроїв"
 * @param {number}     baseRow                Номер базовой строки CRUD-блока, например 274
 * @param {number}     maxOffset              Количество строк в CRUD-блоке, например 5
 * @param {number}     startCol               Номер первой колонки CRUD-блока, например 1 (A)
 * @param {number}     triggerCol             Номер колонки чек-бокса, например 4 (D) или 11 (K)
 * @param {number}     keyOffset              Номер колонки ключа, например 5 (E)
 * @param {string}     blockRanges            Текст вида "[E:G;J:L;P:R]"
 * @param {Range}      ignoredHeadersRange    Именованный диапазон заголовков, которые игнорируем
 * @return {string}                          Всегда "OK"
 */
function CFG_AddTechDevice(triggerCell, resultSheetName,
                           baseRow, maxOffset, startCol,
                           triggerCol, keyOffset,
                           blockRanges,
                           ignoredHeadersRange) {
    return "OK";
}

/**
 * @customfunction
 * @param {A1Notation} keyRangeA1             Диапазон ячеек с ключами, например 'CRUD Д пристроїв'!J279:J283
 * @param {string}     sourceSheetName        Имя листа-источника, например "Д пристроїв"
 * @param {string}     keyRowsRange           Текст вида "279:283"
 * @param {number}     triggerCol             Номер колонки, где вводят ключ, например 10 (J)
 * @param {number}     sourceKeyCol           Номер колонки-ключа в источнике, например 5 (E)
 * @param {number}     headerRow              Номер строки заголовков, например 5
 * @param {Range}      ignoredHeadersRange    Именованный диапазон заголовков, которые игнорируем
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
 * @param {A1Notation} triggerCell            Ссылка на чек-бокс, например 'CRUD Д пристроїв'!D279
 * @param {string}     resultSheetName        Имя листа-результата, например "Д пристроїв"
 * @param {string}     keyRowsRange           Текст вида "279:283"
 * @param {number}     triggerCol             Номер колонки чек-бокса, например 11 (K)
 * @param {number}     headerRow              Номер строки заголовков, например 5
 * @param {Range}      ignoredHeadersRange    Именованный диапазон заголовков, которые игнорируем
 * @return {string}                          Всегда "OK"
 */
function CFG_EditTechDevice(triggerCell, resultSheetName,
                            keyRowsRange, triggerCol,
                            headerRow, ignoredHeadersRange) {
    return "OK";
}

/**
 * @customfunction
 * @param {A1Notation} triggerCell            Ссылка на чек-бокс, например 'CRUD Д пристроїв'!D284
 * @param {string}     resultSheetName        Имя листа-результата, например "Д пристроїв"
 * @param {A1Notation} keyCellA1              Ссылка на ячейку с ключом, например 'CRUD Д пристроїв'!J284
 * @param {number}     headerRow              Номер строки заголовков, например 5
 * @return {string}                          Всегда "OK"
 */
function CFG_DeleteTechDevice(triggerCell, resultSheetName,
                              keyCellA1, headerRow) {
    return "OK";
}
