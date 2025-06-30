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

    createaddRowCatalog(spreadsheet, summary);

    createcheckBoxCatalog(spreadsheet, summary);

    createinputIdCatalog(spreadsheet, summary);


    createDeleteCatalogTrigger(spreadsheet, summary);

    createDeleteTechDeviceTrigger(spreadsheet, summary);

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
    const triggerName = "onEdit_UpdateTechDeviceBtn";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createDeleteTechDeviceTrigger(spreadsheet, summary) {
    const name = "onEdit_deleteTechDevice";
    ScriptApp.newTrigger(name)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    summary.push("✅ Created trigger: " + name);
    Logger.log(msg);
    summary.push(msg);
}





/* CATALOG */

function createaddRowCatalog(spreadsheet, summary) {
    const triggerName = "onEdit_addRowCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createcheckBoxCatalog(spreadsheet, summary) {
    const triggerName = "onEdit_checkBoxCatalog";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}

function createinputIdCatalog(spreadsheet, summary) {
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