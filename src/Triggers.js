function initTriggers() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const summary = [];

    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
        ScriptApp.deleteTrigger(trigger);
        summary.push(`❌ Deleted trigger: ${trigger.getHandlerFunction()}`);
    });

    createAddTechDeviceTrigger(spreadsheet, summary);

    /* CATALOG */
    createAddRow_CatTrigger(spreadsheet, summary);

    createCheckBoxCatTrigger(spreadsheet, summary);

    createInputIdCatTrigger(spreadsheet, summary);

    createDelete_catTrigger(spreadsheet, summary);

    return summary;
}

/* TechDevice */

function createAddTechDeviceTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_AddTechDeviceBtn";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

/* CATALOG */

function createAddRow_CatTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_addRowCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createCheckBoxCatTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_checkBoxCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createInputIdCatTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_inputIdCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createDelete_catTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_deleteCatalogRow";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}