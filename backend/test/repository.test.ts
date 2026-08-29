import "dotenv/config";
import {
  createTemplate,
  createTemplateDefinition,
  getTemplateWithDefinition,
  listTemplates,
} from "../src/db/template.repository";
import { pool } from "../src/db/client";
import { FieldMapping } from "../src/types/template.types";

const sampleMappings: FieldMapping[] = [
  {
    fieldId: "field_department",
    label: "部門",
    role: "department",
    sheetName: "月次実績",
    columnLetter: "A",
    dataStartRow: 4,
    dataEndRow: 8,
    confidence: 0.97,
    aiReasoning: "ヘッダー文言「部門」と、値が全て組織名らしき文字列であることから推定",
  },
  {
    fieldId: "field_sales_amount",
    label: "売上金額",
    role: "sales_amount",
    sheetName: "月次実績",
    columnLetter: "C",
    dataStartRow: 4,
    dataEndRow: 8,
    confidence: 0.95,
    aiReasoning: "ヘッダー文言「売上金額」と、数値型であることから推定",
  },
];

async function main() {
  console.log("=== template.repository 実DB検証 ===");

  const template = await createTemplate({
    name: "検証用: 月次売上報告書",
    originalFileName: "sample-monthly-report.xlsx",
    createdBy: "verification-script",
  });
  console.log("OK  templates INSERT成功:", template.id);

  const definition = await createTemplateDefinition({
    templateId: template.id,
    fieldMappings: sampleMappings,
    rawStructureJson: { note: "検証用スナップショット" },
    aiModel: "claude-sonnet-4-6",
    confirmedByUser: true,
  });
  console.log("OK  template_definitions INSERT成功:", definition.id, "version:", definition.version);

  const fetched = await getTemplateWithDefinition(template.id);
  const assertions: [string, boolean][] = [
    ["テンプレートが取得できる", fetched?.template.id === template.id],
    ["current_definition_idが自動で紐付く", fetched?.template.current_definition_id === definition.id],
    ["fields_jsonが正しくラウンドトリップする(2件)", fetched?.definition?.fields_json.length === 2],
    [
      "1件目のroleがdepartmentとして保存/復元される",
      fetched?.definition?.fields_json[0].role === "department",
    ],
    ["confirmed_by_userがtrueで保存される", fetched?.definition?.confirmed_by_user === true],
  ];

  console.log("\n=== 検証結果 ===");
  let allPassed = true;
  for (const [label, passed] of assertions) {
    console.log(`${passed ? "OK " : "NG "} ${label}`);
    if (!passed) allPassed = false;
  }

  const list = await listTemplates();
  console.log(`\n登録済みテンプレート件数: ${list.length}`);

  // クリーンアップ
  await pool.query("DELETE FROM templates WHERE id = $1", [template.id]);
  console.log("検証データをクリーンアップしました");

  await pool.end();

  if (!allPassed) {
    console.error("\n一部の検証に失敗しました");
    process.exit(1);
  }
  console.log("\n全ての検証に成功しました。DB層（プログラム側の永続化ロジック）は正しく動作しています。");
}

main().catch((err) => {
  console.error("検証エラー:", err);
  process.exit(1);
});
