function initTriggers() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const summary = [];

    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
        ScriptApp.deleteTrigger(trigger);
        summary.push(`❌ Deleted trigger: ${trigger.getHandlerFunction()}`);
    });

    /* TechDevice */

    createAddTechDeviceTrigger(spreadsheet, summary);

    createUpdateKeyZoneTechDeviceTrigger(spreadsheet, summary);

    createUpdateTechDeviceTrigger(spreadsheet, summary);

    /* CATALOG */
    createAddRowCatalogTrigger(spreadsheet, summary);

    createCheckBoxCatalogTrigger(spreadsheet, summary);

    createInputIdCatalogTrigger(spreadsheet, summary);

    createDeleteCatalogTrigger(spreadsheet, summary);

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

function createUpdateKeyZoneTechDeviceTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_UpdateKeyZoneTechDevice";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createUpdateTechDeviceTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_UpdateTechDevice";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

/* CATALOG */

function createAddRowCatalogTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_addRowCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createCheckBoxCatalogTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_checkBoxCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createInputIdCatalogTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_inputIdCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createDeleteCatalogTrigger(spreadsheet, summary) {
    const triggerName = "onEdit_deleteCatalogRow";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}