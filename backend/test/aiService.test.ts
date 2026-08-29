/**
 * ClaudeAIService の単体テスト。
 * 実際のAnthropic APIキーを使わず、Anthropicクライアントをモックに差し替えて
 * 「AIの提案（列と役割）をプログラムが行範囲で補完し、存在しないシート名は
 * エラーにする」というAI/プログラム分離ロジックを決定的に検証する。
 */
import { ClaudeAIService } from "../src/services/ai.service";
import { ExcelStructure } from "../src/types/template.types";

const fakeStructure: ExcelStructure = {
  fileName: "sample-monthly-report.xlsx",
  analyzedAt: new Date().toISOString(),
  sheets: [
    {
      sheetName: "月次実績",
      rowCount: 9,
      columnCount: 5,
      usedRange: "A1:E9",
      mergedCells: [],
      headerCandidates: [],
      estimatedDataRange: { startRow: 4, endRow: 9 }, // プログラムが解析した「正解」の行範囲
      columns: [
        { col: 1, columnLetter: "A", headerGuess: "部門", sampleValues: ["営業第一部"], inferredType: "string" },
        { col: 3, columnLetter: "C", headerGuess: "売上金額", sampleValues: [4200000], inferredType: "number" },
      ],
    },
  ],
};

/** Anthropic SDKクライアントのモック。tool_use ブロックを返すだけの偽実装 */
function createMockAnthropicClient(toolInput: any, includeHallucinatedRowNumbers = false) {
  return {
    messages: {
      create: async (_params: any) => {
        return {
          content: [
            {
              type: "tool_use",
              id: "toolu_mock",
              name: "propose_field_mapping",
              input: toolInput,
            },
          ],
        };
      },
    },
  } as any;
}

async function testNormalMapping() {
  console.log("--- テスト1: 正常な項目マッピング提案の補完処理 ---");

  // AIは列と役割の"意味"だけを返す（行番号は返さない設計を模擬）
  const mockClient = createMockAnthropicClient({
    mappings: [
      {
        sheetName: "月次実績",
        columnLetter: "A",
        role: "department",
        label: "部門",
        confidence: 0.95,
        reasoning: "ヘッダーが「部門」で、値が組織名の文字列であるため",
      },
      {
        sheetName: "月次実績",
        columnLetter: "C",
        role: "sales_amount",
        label: "売上金額",
        confidence: 0.98,
        reasoning: "ヘッダーが「売上金額」で、値が数値であるため",
      },
    ],
  });

  const service = new ClaudeAIService(mockClient);
  const mappings = await service.interpretTemplateStructure(fakeStructure);

  const assertions: [string, boolean][] = [
    ["2件のマッピングが返る", mappings.length === 2],
    ["1件目のroleがdepartment", mappings[0].role === "department"],
    [
      "行範囲はAIの出力ではなく、プログラムのestimatedDataRangeが使われる(4-9)",
      mappings[0].dataStartRow === 4 && mappings[0].dataEndRow === 9,
    ],
    ["confidenceがそのまま保持される", mappings[1].confidence === 0.98],
    ["aiReasoningが保存される(説明可能性)", typeof mappings[0].aiReasoning === "string" && mappings[0].aiReasoning.length > 0],
  ];

  let allPassed = true;
  for (const [label, passed] of assertions) {
    console.log(`${passed ? "OK " : "NG "} ${label}`);
    if (!passed) allPassed = false;
  }
  return allPassed;
}

async function testUnknownRoleFallback() {
  console.log("\n--- テスト2: 未知のroleが返された場合、'other'にフォールバックする ---");
  const mockClient = createMockAnthropicClient({
    mappings: [
      {
        sheetName: "月次実績",
        columnLetter: "A",
        role: "invalid_role_hallucinated_by_ai", // ツールのenum制約を無視した想定外の値
        label: "部門",
        confidence: 0.9,
        reasoning: "テスト用",
      },
    ],
  });
  const service = new ClaudeAIService(mockClient);
  const mappings = await service.interpretTemplateStructure(fakeStructure);

  const passed = mappings[0].role === "other";
  console.log(`${passed ? "OK " : "NG "} 未知のroleが'other'に丸められる（不正値の混入を防ぐ）`);
  return passed;
}

async function testHallucinatedSheetNameRejected() {
  console.log("\n--- テスト3: 存在しないシート名をAIが返した場合はエラーにする ---");
  const mockClient = createMockAnthropicClient({
    mappings: [
      {
        sheetName: "存在しないシート",
        columnLetter: "A",
        role: "department",
        label: "部門",
        confidence: 0.9,
        reasoning: "テスト用",
      },
    ],
  });
  const service = new ClaudeAIService(mockClient);

  try {
    await service.interpretTemplateStructure(fakeStructure);
    console.log("NG  エラーが発生しなかった（本来は例外を投げるべき）");
    return false;
  } catch (err: any) {
    const passed = /存在しないシート/.test(err.message);
    console.log(`${passed ? "OK " : "NG "} 存在しないシート名の参照がエラーとして検出される: ${err.message}`);
    return passed;
  }
}

async function main() {
  const results = await Promise.all([
    testNormalMapping(),
    testUnknownRoleFallback(),
    testHallucinatedSheetNameRejected(),
  ]);

  if (results.every(Boolean)) {
    console.log("\n全てのAIサービス単体テストに成功しました（実APIキー不要、モックで検証）。");
  } else {
    console.error("\n一部のテストに失敗しました。");
    process.exit(1);
  }
}

main();
