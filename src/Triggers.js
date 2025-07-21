function initTriggers() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const summary = [];

    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
        ScriptApp.deleteTrigger(trigger);
        summary.push(`❌ Deleted trigger: ${trigger.getHandlerFunction()}`);
    });

    /* TechDevice */

    //createTESTAddTechDeviceTrigger(spreadsheet, summary);

    createAddTechDeviceTrigger(spreadsheet, summary);

    createUpdateKeyZoneTechDeviceTrigger(spreadsheet, summary);

    createUpdateTechDeviceTrigger(spreadsheet, summary);

    /* CATALOG */

    createaddRowCatalog(spreadsheet, summary);

    createcheckBoxCatalog(spreadsheet, summary);

    //createinputIdCatalog(spreadsheet, summary);

    createDeleteTechDeviceTrigger(spreadsheet, summary);

    createDeleteCatalogRow(spreadsheet, summary);

    return summary;
}

/* TechDevice */

/*for test*/
// function createTESTAddTechDeviceTrigger(spreadsheet, summary) {
//     const triggerName = "onEdit_TESTAddTechDeviceBtn";
//     ScriptApp.newTrigger(triggerName)
//         .forSpreadsheet(spreadsheet)
//         .onEdit()
//         .create();
//     const msg = "✅ Created trigger: " + triggerName;
//     Logger.log(msg);
//     summary.push(msg);
// }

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



function createDeleteTechDeviceTrigger() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const triggerName = "onEdit_deleteTechDevice";

    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();

    const msg = "✅ Створено тригер для видалення: " + triggerName;
    Logger.log(msg);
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

// function createinputIdCatalog(spreadsheet, summary) {
//     const triggerName = "onEdit_inputIdCatalog";
//     ScriptApp.newTrigger(triggerName)
//         .forSpreadsheet(spreadsheet)
//         .onEdit()
//         .create();
//     const msg = "✅ Created trigger: " + triggerName;
//     Logger.log(msg);
//     summary.push(msg);
// }

function createDeleteCatalogRow(spreadsheet, summary) {
    const triggerName = "onEdit_deleteCatalogRow";
    ScriptApp.newTrigger(triggerName)
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    const msg = "✅ Created trigger: " + triggerName;
    Logger.log(msg);
    summary.push(msg);
}