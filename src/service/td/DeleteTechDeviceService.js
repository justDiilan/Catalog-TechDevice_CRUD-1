function onEdit_deleteTechDevice(e) {
    const sheet = e.range.getSheet();
    const a1 = e.range.getA1Notation();

    if (sheet.getName() !== 'CRUD пристоїв') return;
    if (a1 !== 'D284') return;
    if (!e.range.isChecked()) return;

    const ui = SpreadsheetApp.getUi();
    const res = ui.alert(
        'Видалити пристрій?',
        'Ви точно хочете видалити цей пристрій з "Д пристроїв"?',
        ui.ButtonSet.YES_NO
    );

    if (res === ui.Button.YES) {
        deleteFromCrud_devicesList();
    }

    e.range.uncheck();
}

function deleteFromCrud_devicesList() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const crudSheet = ss.getSheetByName('CRUD пристоїв');
    const deviceSheet = ss.getSheetByName('Д пристроїв');

    const nameToDelete = (crudSheet.getRange('J284').getValue() || '').toString().trim();
    if (!nameToDelete) {
        SpreadsheetApp.getUi().alert('⚠️ J284 порожнє.');
        return;
    }

    try {
        const names = deviceSheet.getRange(1, 5, deviceSheet.getLastRow()).getValues(); // колонка E
        const index = names.findIndex(r => (r[0] || '').toString().trim() === nameToDelete);
        if (index === -1) {
            SpreadsheetApp.getUi().alert(`❌ "${nameToDelete}" не знайдено.`);
            TechDeviceLog(
                OperationType.DELETE,
                StatusType.ERROR,
                `Device "${nameToDelete}" not found`
            );
            return;
        }

        deviceSheet.deleteRow(index + 1);
        crudSheet.getRange('J284').clearContent();
        SpreadsheetApp.getUi().alert(`✅ "${nameToDelete}" видалено.`);
        TechDeviceLog(
            OperationType.DELETE,
            StatusType.SUCCESS,
            `Deleted device "${nameToDelete}"`
        );
    } catch (e) {
        TechDeviceLog(
            OperationType.DELETE,
            StatusType.ERROR,
            `Error deleting "${nameToDelete}": ${e.message}`
        );
        throw e;
    }
}
