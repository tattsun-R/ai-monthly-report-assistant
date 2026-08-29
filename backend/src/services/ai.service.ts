/**
 * ============================================================================
 * ai.service.ts
 * ----------------------------------------------------------------------------
 * 実装プロンプトの要求:
 *   「AI: Anthropic Claude API（AIServiceとして抽象化し、将来OpenAI/Geminiにも
 *     切替可能な設計にすること）」
 *
 * 【AI/プログラムの責任分離を型で強制する設計】
 *   interpretTemplateStructure() の戻り値は FieldMapping[] のみ。
 *   AggregationResult や ComparisonResult 等、数値計算を含む型は
 *   このインターフェースのどのメソッドの戻り値にも一切含まれない。
 *   → AIは「意味を提案する」ことしかできず、「数値を計算する」ことは
 *     型システム上そもそも不可能な設計になっている。
 *
 * 【さらに徹底した分離】
 *   AIにExcelのセル位置や行範囲そのものを出力させない。
 *   AIが返すのは "sheetName / columnLetter / role / label / confidence / reasoning"
 *   のみであり、dataStartRow・dataEndRow は必ずプログラム側
 *   （ExcelStructureのestimatedDataRange）から機械的に補完する。
 *   AIの出力にありがちな行番号のハルシネーションを構造的に排除するため。
 * ============================================================================
 */

import Anthropic from "@anthropic-ai/sdk";
import {
  ExcelStructure,
  FieldMapping,
  FieldRole,
  AggregationResult,
  ComparisonResult,
} from "../types/template.types";

export interface IAIService {
  /**
   * Excel構造(事実)を渡し、各列の意味（部署列・売上列など）をAIに推定させる。
   * 戻り値はあくまで"提案"であり、confirmedByUser=falseの状態でDBに保存され、
   * ユーザーがUIで確認・修正して初めて本番利用される。
   */
  interpretTemplateStructure(structure: ExcelStructure): Promise<FieldMapping[]>;

  /**
   * 「B. 2回目以降の月次報告書作成フロー」ステップ4に対応。
   * 新しい実績データ(ExcelStructure)の列を、既に確定済みのテンプレート項目
   * （FieldMappingのrole・label群）に対応付ける。
   * 実績データは月によって列順や列数が微妙に変わりうるため、都度AIに
   * 意味的な対応付けをさせる（ただしDBのテンプレート定義自体は再解析しない
   * → 要件「AIに毎回再解析させない」を満たす）。
   */
  remapDataToTemplate(
    newDataStructure: ExcelStructure,
    existingMapping: FieldMapping[]
  ): Promise<FieldMapping[]>;

  /**
   * 集計結果（数値のみ）を渡し、分析コメント文章を生成させる。
   * Excel全体やセル位置情報は一切渡さない（トークン削減・情報漏洩防止のため）。
   */
  generateAnalysisComment(
    aggregations: AggregationResult[],
    comparisons: ComparisonResult[]
  ): Promise<string>;
}

const FIELD_ROLES: FieldRole[] = [
  "department",
  "sales_amount",
  "cost_amount",
  "quantity",
  "date",
  "category",
  "person",
  "other",
];

/** Claude Function Calling用のツール定義。role分類の語彙を厳密に制限する */
const PROPOSE_FIELD_MAPPING_TOOL: Anthropic.Tool = {
  name: "propose_field_mapping",
  description:
    "Excelの列構造を解析し、各列がどの業務項目に対応するかを提案する。行番号やセル座標は含めない（プログラム側で機械的に補完するため）。",
  input_schema: {
    type: "object",
    properties: {
      mappings: {
        type: "array",
        items: {
          type: "object",
          properties: {
            sheetName: { type: "string" },
            columnLetter: { type: "string", description: "例: 'A', 'B', 'C'" },
            role: { type: "string", enum: FIELD_ROLES },
            label: { type: "string", description: "その列の意味を表す日本語ラベル（元のヘッダー文言を優先）" },
            confidence: { type: "number", description: "0.0〜1.0の確信度" },
            reasoning: { type: "string", description: "なぜこの意味だと判断したか、日本語で簡潔に" },
          },
          required: ["sheetName", "columnLetter", "role", "label", "confidence", "reasoning"],
        },
      },
    },
    required: ["mappings"],
  },
};

function buildStructurePrompt(structure: ExcelStructure, requiredRolesHint?: string): string {
  const sheetsDescription = structure.sheets
    .map((sheet) => {
      const columns = sheet.columns
        .filter((c) => c.inferredType !== "empty")
        .map(
          (c) =>
            `  - ${c.columnLetter}列: ヘッダー候補="${c.headerGuess ?? "(なし)"}", 型=${c.inferredType}, サンプル値=[${c.sampleValues.join(", ")}]`
        )
        .join("\n");

      return `シート「${sheet.sheetName}」（データ範囲: ${
        sheet.estimatedDataRange
          ? `${sheet.estimatedDataRange.startRow}行目〜${sheet.estimatedDataRange.endRow}行目`
          : "不明"
      }）\n${columns}`;
    })
    .join("\n\n");

  return `以下はExcelファイルの構造解析結果です。各列がどの業務項目を表しているかを推定し、propose_field_mappingツールで回答してください。

${sheetsDescription}

注意:
- 特定企業に依存しない一般的な観点で判断してください（部門・売上・原価・数量・日付・カテゴリ・担当者など）。
- ヘッダー候補が複数ある場合、実際のデータ列見出しとして最も適切なものを選んでください（タイトル行のような結合セルは無視してください）。
- どの役割にも当てはまらない列はroleを"other"としてください。
- 行番号やセルのA1参照は出力に含めないでください（列単位の判断のみで十分です）。${
    requiredRolesHint ? `\n${requiredRolesHint}` : ""
  }`;
}

export class ClaudeAIService implements IAIService {
  private client: Anthropic;
  private model: string;

  constructor(client?: Anthropic, model = "claude-sonnet-4-6") {
    if (!client && !process.env.ANTHROPIC_API_KEY) {
      throw new Error(
        "AI_SERVICE_CONFIG_ERROR: ANTHROPIC_API_KEYが設定されていません。backend/.envに設定してください。"
      );
    }
    this.client = client ?? new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY });
    this.model = model;
  }

  /**
   * propose_field_mappingツールを呼び出し、AIの提案(role+column単位)を
   * プログラム側の事実（行範囲・シート存在チェック）で補完・検証する共通処理。
   * interpretTemplateStructure / remapDataToTemplate の両方から使われる。
   */
  private async runFieldMappingTool(
    structure: ExcelStructure,
    requiredRolesHint?: string
  ): Promise<FieldMapping[]> {
    const prompt = buildStructurePrompt(structure, requiredRolesHint);

    const response = await this.client.messages.create({
      model: this.model,
      max_tokens: 2000,
      tools: [PROPOSE_FIELD_MAPPING_TOOL],
      tool_choice: { type: "tool", name: "propose_field_mapping" },
      messages: [{ role: "user", content: prompt }],
    });

    const toolUse = response.content.find(
      (block): block is Anthropic.ToolUseBlock => block.type === "tool_use"
    );
    if (!toolUse) {
      throw new Error("AI_SERVICE_ERROR: propose_field_mappingツールの呼び出しが得られませんでした。");
    }

    const rawMappings = (toolUse.input as { mappings: any[] }).mappings ?? [];

    // ---- ここから先はプログラムの責任範囲: AIの提案を機械的な事実で補完・検証する ----
    return rawMappings.map((raw, index) => {
      const sheet = structure.sheets.find((s) => s.sheetName === raw.sheetName);
      if (!sheet) {
        throw new Error(
          `AI_SERVICE_ERROR: AIが存在しないシート名「${raw.sheetName}」を返しました。`
        );
      }
      // 行範囲はAIの出力を信用せず、必ずプログラムが解析した実際のデータ範囲を使う
      const dataStartRow = sheet.estimatedDataRange?.startRow ?? 1;
      const dataEndRow = sheet.estimatedDataRange?.endRow ?? 1;

      const role: FieldRole = FIELD_ROLES.includes(raw.role) ? raw.role : "other";

      return {
        fieldId: `field_${role}_${raw.columnLetter}_${index}`,
        label: String(raw.label ?? raw.columnLetter),
        role,
        sheetName: raw.sheetName,
        columnLetter: String(raw.columnLetter).toUpperCase(),
        dataStartRow,
        dataEndRow,
        confidence: typeof raw.confidence === "number" ? Math.max(0, Math.min(1, raw.confidence)) : 0.5,
        aiReasoning: raw.reasoning,
      } satisfies FieldMapping;
    });
  }

  async interpretTemplateStructure(structure: ExcelStructure): Promise<FieldMapping[]> {
    return this.runFieldMappingTool(structure);
  }

  async remapDataToTemplate(
    newDataStructure: ExcelStructure,
    existingMapping: FieldMapping[]
  ): Promise<FieldMapping[]> {
    const requiredRoles = Array.from(new Set(existingMapping.map((m) => m.role)));
    const roleLabels = existingMapping.map((m) => `${m.role}(${m.label})`).join(", ");
    const hint = `- このデータは既存テンプレートの実績データ更新用です。次のロールが含まれるはずです: ${roleLabels}\n- 可能な限りこれらのロール（${requiredRoles.join(
      ", "
    )}）に対応する列を優先的に見つけてください。`;

    return this.runFieldMappingTool(newDataStructure, hint);
  }

  async generateAnalysisComment(
    aggregations: AggregationResult[],
    comparisons: ComparisonResult[]
  ): Promise<string> {
    // Excel全体は渡さず、集計結果の数値のみを渡す（トークン削減・情報漏洩防止）
    const response = await this.client.messages.create({
      model: this.model,
      max_tokens: 1000,
      messages: [
        {
          role: "user",
          content: `以下は月次報告書の集計結果です。300字程度で分析コメントを日本語で書いてください。数値の再計算はせず、与えられた数値のみを根拠にしてください。\n\n集計結果:\n${JSON.stringify(aggregations, null, 2)}\n\n比較結果:\n${JSON.stringify(comparisons, null, 2)}`,
        },
      ],
    });

    const textBlock = response.content.find(
      (block): block is Anthropic.TextBlock => block.type === "text"
    );
    return textBlock?.text ?? "";
  }
}

/**
 * AIServiceFactory: プロバイダ切替の入口。
 * 将来的に OpenAIService / GeminiService を追加してもルーティング層は変更不要。
 * AI_PROVIDER=mock は、ANTHROPIC_API_KEY無しでもE2E動作確認・デモができるように
 * 用意した決定的（非LLM）な実装。本番運用では claude を使うこと。
 */
export function createAIService(): IAIService {
  const provider = process.env.AI_PROVIDER ?? "claude";
  switch (provider) {
    case "claude":
      return new ClaudeAIService();
    case "mock":
      return new MockAIService();
    default:
      throw new Error(`AI_SERVICE_CONFIG_ERROR: 未対応のAIプロバイダです: ${provider}`);
  }
}

/**
 * MockAIService: キーワードマッチによる決定的な実装。
 * 実際のLLMは使わないため「AIらしい柔軟な意味理解」はできないが、
 * ANTHROPIC_API_KEYが無い環境でもE2Eの動作フロー（DB保存・集計・Excel書き込み等）
 * を確認できるようにするためのテスト/デモ用実装。IAIServiceの契約は満たす。
 */
export class MockAIService implements IAIService {
  private guessRole(headerGuess: string | null, inferredType: string): FieldRole {
    const text = (headerGuess ?? "").toLowerCase();
    if (/部門|部署|department/.test(text)) return "department";
    if (/カテゴリ|category|品目/.test(text)) return "category";
    if (/売上|sales/.test(text)) return "sales_amount";
    if (/原価|コスト|cost/.test(text)) return "cost_amount";
    if (/数量|件数|quantity/.test(text)) return "quantity";
    if (/担当|person/.test(text)) return "person";
    if (/日付|年月|date/.test(text)) return "date";
    if (inferredType === "number") return "quantity";
    return "other";
  }

  async interpretTemplateStructure(structure: ExcelStructure): Promise<FieldMapping[]> {
    const mappings: FieldMapping[] = [];
    for (const sheet of structure.sheets) {
      for (const col of sheet.columns) {
        if (col.inferredType === "empty") continue;
        const role = this.guessRole(col.headerGuess, col.inferredType);
        mappings.push({
          fieldId: `field_${role}_${col.columnLetter}`,
          label: col.headerGuess ?? col.columnLetter,
          role,
          sheetName: sheet.sheetName,
          columnLetter: col.columnLetter,
          dataStartRow: sheet.estimatedDataRange?.startRow ?? 1,
          dataEndRow: sheet.estimatedDataRange?.endRow ?? 1,
          confidence: role === "other" ? 0.3 : 0.8,
          aiReasoning: `[mock] ヘッダー文言「${col.headerGuess}」からのキーワード一致`,
        });
      }
    }
    return mappings;
  }

  async remapDataToTemplate(
    newDataStructure: ExcelStructure,
    _existingMapping: FieldMapping[]
  ): Promise<FieldMapping[]> {
    return this.interpretTemplateStructure(newDataStructure);
  }

  async generateAnalysisComment(
    aggregations: AggregationResult[],
    comparisons: ComparisonResult[]
  ): Promise<string> {
    const total = aggregations[0]?.total ?? 0;
    const trendNote = comparisons.length > 0 ? `前期比較を${comparisons.length}件算出しました。` : "";
    return `[mockコメント] 合計値は${total.toLocaleString()}でした。${trendNote}`;
  }
}

/** Function Calling設計の全体像（実装済み/予定の一覧） */
export const PLANNED_TOOL_SCHEMAS = [
  "analyze_excel", // 実装済み: excelParser.service.analyzeExcelStructure
  "propose_field_mapping", // 実装済み: ClaudeAIService.interpretTemplateStructure（AI）
  "get_data", // Week3: プログラム
  "filter_data", // Week3: プログラム
  "aggregate_data", // Week3: プログラム
  "calculate_comparison", // Week3: プログラム
  "update_excel", // Week3: プログラム
  "create_chart", // Week3: プログラム
  "generate_report", // Week3: プログラム（オーケストレーション）
] as const;

