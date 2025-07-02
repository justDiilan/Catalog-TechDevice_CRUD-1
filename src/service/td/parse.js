function test_parseTrigger() {
    const input1 = "'CRUD Д пристроїв'!D274";
    const input2 = "CRUD Д пристроїв!D274";
    const input3 = "'Some Sheet'! B2 ";

    const result1 = _parseTrigger(input1);
    const result2 = _parseTrigger(input2);
    const result3 = _parseTrigger(input3);

    Logger.log(result1); // { sheetName: 'CRUD Д пристроїв', cellA1: 'D274' }
    Logger.log(result2); // { sheetName: 'CRUD Д пристроїв', cellA1: 'D274' }
    Logger.log(result3); // { sheetName: 'Some Sheet', cellA1: 'B2' }
}
