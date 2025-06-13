function initTriggers() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const summary = [];

    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
        ScriptApp.deleteTrigger(trigger);
        summary.push(`❌ Deleted trigger: ${trigger.getHandlerFunction()}`);
    });

    createHandleEditAddBtnTrigger(spreadsheet, summary);

    return summary;
}

function createHandleEditAddBtnTrigger(spreadsheet, summary) {
    ScriptApp.newTrigger("handleEditAddBtn")
        .forSpreadsheet(spreadsheet)
        .onEdit()
        .create();
    summary.push("✅ Created trigger: handleEditAddBtn (onEdit)");
}