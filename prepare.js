const fs = require('fs');
const path = require('path');

// 确保 out/ 目录存在
const outDir = 'out';
if (!fs.existsSync(outDir)) {
  fs.mkdirSync(outDir, { recursive: true });
}

const inputFile = process.argv[2];

if (!inputFile) {
  console.log('用法: node prepare.js src/sales-report.ts');
  console.log('   或: node prepare.js test/test-sales-report.ts');
  process.exit(1);
}

// 检查文件是否存在
if (!fs.existsSync(inputFile)) {
  console.log(`❌ 错误: 文件 ${inputFile} 不存在`);
  process.exit(1);
}

const content = fs.readFileSync(inputFile, 'utf8');

// 清理代码：删除注释、import/export
let cleaned = content
  .replace(/\/\*\*[\s\S]*?\*\//g, '')  // 删除 /** */ 注释
  .replace(/^\s*import\s+.*?from\s+['"].*?['"];?\s*$/gm, '')  // 删除 import
  .replace(/^\s*export\s+/gm, '')  // 删除 export
  .trim();

// 测试文件特殊处理：将 setupTestData 重命名为 main
if (inputFile.includes('test')) {
  cleaned = cleaned.replace(
    /function\s+setupTestData\s*\(\s*workbook\s*:\s*ExcelScript\.Workbook\s*\)/,
    'function main(workbook: ExcelScript.Workbook)'
  );
  console.log('📝 测试文件：已将 setupTestData 重命名为 main');
}

// 生成输出文件名
const baseName = path.basename(inputFile, '.ts');
const outputFile = path.join(outDir, `${baseName}-excel.ts`);

fs.writeFileSync(outputFile, cleaned);
console.log(`✅ 已生成: ${outputFile}`);
console.log('📋 复制文件内容到 Excel Online Office Scripts 编辑器');