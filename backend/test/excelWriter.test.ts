import fs from "fs";
import path from "path";
import crypto from "crypto";
import AdmZip from "adm-zip";
import ExcelJS from "exceljs";
import { writeAggregatedDataToTemplate } from "../src/services/functions/excelWriter.service";
import { getExcelJsSafeReadPath, cleanupSafeReadCopy } from "../src/utils/excelSafeReadCopy.utils";
import { FieldMapping } from "../src/types/template.types";

const TEMPLATE_PATH = path.join(__dirname, "sample-template-with-chart.xlsx");
const OUTPUT_PATH = path.join(__dirname, "output-with-chart.xlsx");

function sha256OfEntry(zipPath: string, entryName: string): string {
  const zip = new AdmZip(zipPath);
  const entry = zip.getEntry(entryName);
  if (!entry) throw new Error(`エントリが見つかりません: ${entryName}`);
  return crypto.createHash("sha256").update(entry.getData()).digest("hex");
}

const fieldMappings: FieldMapping[] = [
  {
    fieldId: "field_department",
    label: "部門",
    role: "department",
    sheetName: "月次実績",
    columnLetter: "A",
    dataStartRow: 4,
    dataEndRow: 6,
    confidence: 1,
  },
  {
    fieldId: "field_sales_amount",
    label: "売上金額",
    role: "sales_amount",
    sheetName: "月次実績",
    columnLetter: "B",
    dataStartRow: 4,
    dataEndRow: 6,
    confidence: 1,
  },
];

async function main() {
  console.log("=== update_excel（書式・グラフ保持）実証テスト ===");

  // 1. 更新前のグラフXMLのハッシュを記録
  const chartHashBefore = sha256OfEntry(TEMPLATE_PATH, "xl/charts/chart1.xml");
  console.log("更新前 chart1.xml のSHA256:", chartHashBefore);

  // 2. Node側の書き込み処理を実行（新しい集計結果で上書き）
  await writeAggregatedDataToTemplate({
    templateFilePath: TEMPLATE_PATH,
    fieldMappings,
    groupRows: [
      { department: "営業第一部", sales_amount: 5000000 }, // 4,200,000 → 5,000,000 に更新
      { department: "営業第二部", sales_amount: 2800000 }, // 3,100,000 → 2,800,000 に更新
      { department: "マーケティング部", sales_amount: 2200000 }, // 1,800,000 → 2,200,000 に更新
    ],
    outputFilePath: OUTPUT_PATH,
  });
  console.log("書き込み完了:", OUTPUT_PATH);

  // 3. 更新後のグラフXMLのハッシュを比較（一切触れていなければ完全一致するはず）
  const chartHashAfter = sha256OfEntry(OUTPUT_PATH, "xl/charts/chart1.xml");
  console.log("更新後 chart1.xml のSHA256:", chartHashAfter);

  // 4. 値と書式が正しく反映されているかを確認する
  //    （出力ファイルの読み込み自体も、グラフが含まれるためExcelJSクラッシュ回避が必要）
  const safeRead = getExcelJsSafeReadPath(OUTPUT_PATH);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(safeRead.path);
  cleanupSafeReadCopy(safeRead);
  const ws = wb.getWorksheet("月次実績")!;

  const b4 = ws.getCell("B4");
  const a3 = ws.getCell("A3");

  const assertions: [string, boolean][] = [
    ["グラフXML(chart1.xml)がバイト単位で完全一致（一切変更されていない）", chartHashBefore === chartHashAfter],
    ["B4セルの値が5,000,000に更新されている", b4.value === 5000000],
    ["B4セルの通貨書式（#,##0\"円\"）が維持されている", b4.numFmt === '#,##0"円"'],
    ["A3セル（ヘッダー）の太字書式が維持されている", a3.font?.bold === true],
    ["A3セル（ヘッダー）の値は書き込み対象外のため変更されていない", a3.value === "部門"],
  ];

  console.log("\n=== 検証結果 ===");
  let allPassed = true;
  for (const [label, passed] of assertions) {
    console.log(`${passed ? "OK " : "NG "} ${label}`);
    if (!passed) allPassed = false;
  }

  if (!allPassed) {
    console.error("\n一部の検証に失敗しました");
    process.exit(1);
  }
  console.log(
    "\n全ての検証に成功しました。update_excelは書式・グラフを一切破壊せず、値のみを正確に更新しています。"
  );
}

main().catch((err) => {
  console.error("検証エラー:", err);
  process.exit(1);
});
