/**
 * @environment Office Scripts for Excel
 * @api ExcelScript (NOT Office.js)
 * @key_differences
 *   - 使用 ExcelScript 命名空间，不是 Excel
 *   - 同步 API：直接调用，无需 await context.sync()
 *   - 入口：function main(workbook: ExcelScript.Workbook)
 *   - 无 import/export，无模块系统
 *   - 支持 fetch（仅在手动运行时）
 * @copilot_instructions
 *   生成代码时，必须使用 ExcelScript 命名空间
 *   所有 API 调用都是同步的
 *   不要生成 async/await 包装（除非需要 fetch）
 */

// ==================== 业务逻辑区域 ====================

function processData(workbook: ExcelScript.Workbook): void {
  // 在这里编写业务逻辑
  // 需求：读取工作表 CopilotDemo1 A1:D10的数据，计算每行的总和，写入 E 列
  // 要求：使用 ExcelScript API，同步调用
  const sheet = workbook.getWorksheet("CopilotDemo1");
  if (!sheet) {
    throw new Error("Worksheet 'CopilotDemo1' not found");
  }

  const range = sheet.getRange("A1:D10");
  const values = range.getValues() as (number | string)[][];

  // 读取 → 计算 → 写入：在内存数组上计算所有总和，然后一次性写回 E1:E10
  const sums = values.map(row => {
    const total = row.reduce<number>((acc, val) => acc + (typeof val === "number" ? val : (Number(val) || 0)), 0);
    return [total];
  });

  const writeRange = sheet.getRange("E1:E" + String(sums.length));
  writeRange.setValues(sums);
}

// ==================== 入口函数（固定格式）====================

function main(workbook: ExcelScript.Workbook): void {
  try {
    processData(workbook);

    // 写入状态到名为 CopilotStatus 的工作表（不存在则创建），以避免使用 console.log
    let statusSheet = workbook.getWorksheet("CopilotStatus");
    if (!statusSheet) {
      statusSheet = workbook.addWorksheet("CopilotStatus");
    }
    statusSheet.getRange("A1").setValue("执行成功");
  } catch (error) {
    let statusSheet = workbook.getWorksheet("CopilotStatus");
    if (!statusSheet) {
      statusSheet = workbook.addWorksheet("CopilotStatus");
    }
    const message = error instanceof Error ? error.message : String(error);
    statusSheet.getRange("A1").setValue("错误: " + message);
  }
}

