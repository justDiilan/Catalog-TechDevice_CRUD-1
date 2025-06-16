function initTriggers() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const summary = [];

    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
        ScriptApp.deleteTrigger(trigger);
        summary.push(`❌ Deleted trigger: ${trigger.getHandlerFunction()}`);
    });

    createHandleEditAddBtnTrigger(spreadsheet, summary);

    /* CATALOG */
    createAddRow_CatTrigger(spreadsheet, summary);

    createCheckBoxCatTrigger(spreadsheet, summary);

    createInputIdCatTrigger(spreadsheet, summary);

    createDelete_catTrigger(spreadsheet, summary);

    return summary;
}

function createHandleEditAddBtnTrigger(spreadsheet, summary) {
    ScriptApp.newTrigger("handleEditAddBtn")
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    summary.push("✅ Created trigger: handleEditAddBtn (onEdit)");
}

function createAddRow_CatTrigger(spreadsheet, summary) {
    ScriptApp.newTrigger("onedit_addrow_cat")
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    summary.push("✅ Created trigger: addrow_cat (onEdit)");
}

function createCheckBoxCatTrigger(spreadsheet, summary) {
    ScriptApp.newTrigger("onedit_checkBoxCat")
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    summary.push("✅ Created trigger: checkBoxCat (onEdit)");
}

function createInputIdCatTrigger(spreadsheet, summary) {
    ScriptApp.newTrigger("onedit_inputIdCat")
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    summary.push("✅ Created trigger: inputIdCat (onEdit)");
}


function createDelete_catTrigger(spreadsheet, summary) {
    ScriptApp.newTrigger("onedit_delete_cat")
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    summary.push("✅ Created trigger: delete_cat (onEdit)");
}