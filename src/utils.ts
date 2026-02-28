/**
 * 共享工具函数
 * 注意：复制到 Excel Online 时，需要将这些函数合并到主脚本中
 */

// 日期格式化：将 Excel 序列号转为 YYYY-MM-DD
function formatDate(serial: number): string {
  const excelEpoch = new Date(1899, 11, 30);
  const date = new Date(excelEpoch.getTime() + serial * 24 * 60 * 60 * 1000);
  return date.toISOString().split('T')[0];
}

// 验证邮箱格式
function isValidEmail(email: string): boolean {
  const regex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return regex.test(email);
}

// 计算数组平均值（忽略非数字）
function calculateAverage(values: any[]): number {
  const numbers = values.filter(v => typeof v === "number");
  if (numbers.length === 0) return 0;
  const sum = numbers.reduce((a, b) => a + b, 0);
  return sum / numbers.length;
}

// 查找列索引（根据标题名）
function findColumnIndex(headers: any[], columnName: string): number {
  return headers.findIndex(h => String(h).trim() === columnName);
}

// 导出（在 VS Code 中有用，复制到 Excel 时需删除）
// export { formatDate, isValidEmail, calculateAverage, findColumnIndex };