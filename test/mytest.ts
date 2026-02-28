function runTest(workbook: ExcelScript.Workbook): void {
    const sheet = workbook.getActiveWorksheet();
    const range = sheet.getRange("A1");
    const values = range.getValues();
    console.log(values);                 //tsconfig.json - lib 配置必须包含 DOM

}