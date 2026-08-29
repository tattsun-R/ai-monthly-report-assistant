/**
 * 検証用サンプルExcel生成スクリプト。
 * 「特定企業様式に依存しない」ことを確認するため、あえて実際の企業帳票にありがちな
 * クセ（タイトル結合セル・空白行・部門別＋月別の2軸表）を再現している。
 */
import ExcelJS from "exceljs";
import path from "path";

async function main() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("月次実績");

  // タイトル行（結合セル）
  sheet.mergeCells("A1:E1");
  sheet.getCell("A1").value = "2026年8月度 部門別売上実績";
  sheet.getCell("A1").font = { bold: true, size: 14 };

  // 空白行（実務ではよくある）
  sheet.getRow(2).values = [];

  // ヘッダー行
  sheet.getRow(3).values = ["部門", "担当者", "売上金額", "原価", "件数"];

  // データ本体
  const data = [
    ["営業第一部", "山田太郎", 4200000, 2600000, 34],
    ["営業第二部", "佐藤花子", 3100000, 2000000, 21],
    ["マーケティング部", "鈴木一郎", 1800000, 900000, 12],
    ["カスタマーサクセス部", "田中次郎", 950000, 400000, 40],
  ];
  data.forEach((row, i) => {
    sheet.getRow(4 + i).values = row;
  });

  // 合計行（既存Excelにありがちな「見た目上の合計」。AIに計算させず参考値として残す）
  sheet.getRow(9).values = ["合計", "", 10050000, 5900000, 107];
  sheet.getRow(9).font = { bold: true };

  const outPath = path.join(__dirname, "sample-monthly-report.xlsx");
  await workbook.xlsx.writeFile(outPath);
  console.log(`サンプルExcelを生成しました: ${outPath}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
