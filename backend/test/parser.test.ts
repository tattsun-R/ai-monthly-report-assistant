/**
 * excelParser.service の動作検証スクリプト。
 * 「最初にやってほしいこと④」の動作確認単位として、
 * サンプルExcelを実際にExcelJSで解析し、結果をコンソールに出力する。
 */
import path from "path";
import { analyzeExcelStructure } from "../src/services/excelParser.service";

async function main() {
  const filePath = path.join(__dirname, "sample-monthly-report.xlsx");
  const structure = await analyzeExcelStructure(filePath, "sample-monthly-report.xlsx");

  console.log("=== ExcelStructure 抽出結果 ===");
  console.log(JSON.stringify(structure, null, 2));

  // --- 簡易アサーション（自動検証） ---
  const sheet = structure.sheets[0];
  const assertions: [string, boolean][] = [
    ["シート名が取得できている", sheet.sheetName === "月次実績"],
    ["結合セル(A1:E1)を検出", sheet.mergedCells.some((m) => m.range === "A1:E1")],
    ["結合セルの値がタイトル文言と一致", sheet.mergedCells[0]?.value === "2026年8月度 部門別売上実績"],
    ["ヘッダー候補行(3行目)を検出", sheet.headerCandidates.some((h) => h.rowIndex === 3)],
    ["列Cのヘッダー推定が「売上金額」", sheet.columns.find((c) => c.col === 3)?.headerGuess === "売上金額"],
    ["列Cの型推定が number", sheet.columns.find((c) => c.col === 3)?.inferredType === "number"],
    ["列Aの型推定が string(部門名)", sheet.columns.find((c) => c.col === 1)?.inferredType === "string"],
    ["データ範囲の開始行が4行目", sheet.estimatedDataRange?.startRow === 4],
    [
      "データ行(文字列比率50%)が誤ってヘッダー候補と判定されていない(regression)",
      !sheet.headerCandidates.some((h) => h.rowIndex >= 4),
    ],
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
  console.log("\n全ての検証に成功しました。Excel構造抽出（プログラム側）は正しく動作しています。");
}

main().catch((err) => {
  console.error("テスト実行エラー:", err);
  process.exit(1);
});
