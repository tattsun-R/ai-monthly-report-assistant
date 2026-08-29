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

/**
 * 合計行の再計算 & 欠落部門行の「対象外」表記の検証。
 * sample-monthly-report.xlsx（4部門 + 合計行9行目）を使い、あえて3部門分しか
 * 実績データが無いケースを再現する（generateSample.ts参照）。
 */
async function totalRowAndMissingDepartmentTest() {
  console.log("\n=== 合計行再計算・欠落部門「対象外」表記の検証 ===");

  const templatePath = path.join(__dirname, "sample-monthly-report.xlsx");
  const outputPath = path.join(__dirname, "output-total-row-test.xlsx");

  const fieldMappings: FieldMapping[] = [
    { fieldId: "f_department", label: "部門", role: "department", sheetName: "月次実績", columnLetter: "A", dataStartRow: 4, dataEndRow: 9, confidence: 1 },
    { fieldId: "f_sales", label: "売上金額", role: "sales_amount", sheetName: "月次実績", columnLetter: "C", dataStartRow: 4, dataEndRow: 9, confidence: 1 },
    { fieldId: "f_cost", label: "原価", role: "cost_amount", sheetName: "月次実績", columnLetter: "D", dataStartRow: 4, dataEndRow: 9, confidence: 1 },
  ];

  // カスタマーサクセス部の実績は今回存在しない、という状況を再現
  const groupRows = [
    { department: "営業第一部", sales_amount: 5000000, cost_amount: 3000000 },
    { department: "営業第二部", sales_amount: 2800000, cost_amount: 1900000 },
    { department: "マーケティング部", sales_amount: 2200000, cost_amount: 1200000 },
  ];

  const result = await writeAggregatedDataToTemplate({
    templateFilePath: templatePath,
    fieldMappings,
    groupRows,
    groupByRole: "department",
    outputFilePath: outputPath,
  });

  const safeRead = getExcelJsSafeReadPath(outputPath);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(safeRead.path);
  cleanupSafeReadCopy(safeRead);
  const ws = wb.getWorksheet("月次実績")!;

  const assertions: [string, boolean][] = [
    ["合計行(9行目)を検出して更新した", result.totalRowUpdated],
    ["欠落部門としてカスタマーサクセス部を検出した", result.notApplicableDepartments.includes("カスタマーサクセス部")],
    ["合計行C9が書き込んだ3部門の実値から再計算されている(10,000,000)", ws.getCell("C9").value === 10000000],
    ["合計行D9が書き込んだ3部門の実値から再計算されている(6,100,000)", ws.getCell("D9").value === 6100000],
    ["テンプレート固定値(10,050,000)ではなくなっている", ws.getCell("C9").value !== 10050000],
    ["カスタマーサクセス部行(7行目)のC列が「対象外」になっている", ws.getCell("C7").value === "対象外"],
    ["カスタマーサクセス部行(7行目)のD列が「対象外」になっている", ws.getCell("D7").value === "対象外"],
    ["カスタマーサクセス部の部門名ラベル自体は変更されていない", ws.getCell("A7").value === "カスタマーサクセス部"],
    ["営業第一部行(4行目)は実績値に更新されている", ws.getCell("C4").value === 5000000],
  ];

  console.log("=== 検証結果 ===");
  let allPassed = true;
  for (const [label, passed] of assertions) {
    console.log(`${passed ? "OK " : "NG "} ${label}`);
    if (!passed) allPassed = false;
  }
  if (!allPassed) {
    console.error("\n一部の検証に失敗しました");
    process.exit(1);
  }
  console.log("全ての検証に成功しました。合計行の再計算・欠落部門の「対象外」表記は正しく動作しています。");
}

async function run() {
  let failed = false;

  try {
    await main();
  } catch (err) {
    console.error("グラフ保持テストでエラー:", err);
    failed = true;
  }

  try {
    await totalRowAndMissingDepartmentTest();
  } catch (err) {
    console.error("合計行/対象外表記テストでエラー:", err);
    failed = true;
  }

  if (failed) process.exit(1);
}

run();
