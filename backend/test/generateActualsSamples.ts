import ExcelJS from "exceljs";
import path from "path";

async function generate(fileName: string, rows: [string, number, number][]) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("実績データ");
  sheet.getRow(1).values = ["部門", "売上金額", "原価"];
  rows.forEach((row, i) => {
    sheet.getRow(2 + i).values = row;
  });
  const outPath = path.join(__dirname, fileName);
  await workbook.xlsx.writeFile(outPath);
  console.log(`生成完了: ${outPath}`);
}

async function main() {
  // 8月実績（当期）
  await generate("sample-actuals-august.xlsx", [
    ["営業第一部", 5000000, 3000000],
    ["営業第二部", 2800000, 1900000],
    ["マーケティング部", 2200000, 1200000],
  ]);

  // 7月実績（比較対象・前月）
  await generate("sample-actuals-july.xlsx", [
    ["営業第一部", 4200000, 2600000],
    ["営業第二部", 3100000, 2000000],
    ["マーケティング部", 1800000, 900000],
  ]);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
