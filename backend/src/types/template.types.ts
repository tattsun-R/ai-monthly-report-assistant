/**
 * ============================================================================
 * 型定義: Excel構造 & テンプレート定義
 * ----------------------------------------------------------------------------
 * この型はシステムの中核契約である。
 *
 * 設計原則（実装プロンプト「最重要設計原則」に基づく）:
 *   - ExcelStructure   : プログラム(excelParser.service)が機械的に抽出する「事実」
 *                        セル位置・結合セル・値の型など、解釈を含まない生データ。
 *   - TemplateDefinition: AI(ai.service)がExcelStructureを解釈して生成する「意味」
 *                        「B列は売上金額である」等の意味づけ結果。
 *                        ただしAIは"提案"するだけで、確定させるのはユーザー確認(UI)。
 *
 * これにより「AIは意味を判断し、プログラムは数値を計算する」という責任分離を
 * 型レベルで強制する。AggregationResult等の数値系の型にAIは一切書き込めず、
 * aggregation.service（プログラム）のみが生成できる。
 * ============================================================================
 */

// ---- 1. Excel構造（プログラムが抽出する客観的事実） -----------------------

export interface CellAddress {
  row: number; // 1-indexed（ExcelJSの仕様に合わせる）
  col: number; // 1-indexed
  a1: string; // 例: "B3"（人間可読・AIへのプロンプト用）
}

export interface MergedCellInfo {
  range: string; // 例: "A1:D1"
  topLeft: CellAddress;
  value: string | number | null;
}

/** ヘッダー候補行。文字列セルの比率が高い行を機械的に検出する */
export interface HeaderCandidateRow {
  rowIndex: number;
  cells: { col: number; a1: string; value: string }[];
  stringRatio: number; // その行に含まれる文字列セルの割合(0-1)
}

/** 列ごとのサンプル値（AIに項目の意味を推定させるための材料） */
export interface ColumnSample {
  col: number;
  columnLetter: string;
  headerGuess: string | null; // ヘッダー候補行から拾った文字列
  sampleValues: (string | number | null)[]; // 先頭N件の実データサンプル
  inferredType: "number" | "string" | "date" | "mixed" | "empty";
}

/** シート単位の構造情報 */
export interface SheetStructure {
  sheetName: string;
  rowCount: number;
  columnCount: number;
  usedRange: string; // 例: "A1:F42"
  mergedCells: MergedCellInfo[];
  headerCandidates: HeaderCandidateRow[];
  columns: ColumnSample[];
  /** データ本体と推定される行範囲（ヘッダー行より下、末尾の空行より上） */
  estimatedDataRange: { startRow: number; endRow: number } | null;
}

/** analyze_excel Functionの出力そのもの（プログラムのみが生成） */
export interface ExcelStructure {
  fileName: string;
  sheets: SheetStructure[];
  analyzedAt: string; // ISO8601
}

// ---- 2. テンプレート定義（AIが推定し、ユーザーが確定する「意味」） --------

export type FieldRole =
  | "department" // 部署・部門
  | "sales_amount" // 売上金額
  | "cost_amount" // 費用・原価
  | "quantity" // 数量
  | "date" // 日付・年月
  | "category" // カテゴリ・品目
  | "person" // 担当者
  | "other";

/** AIが推定した1項目のマッピング（セル位置はプログラムの構造情報からそのまま転記） */
export interface FieldMapping {
  fieldId: string; // 例: "field_sales_amount"
  label: string; // 例: "売上金額"（元Excelのヘッダー文言）
  role: FieldRole;
  sheetName: string;
  columnLetter: string; // 例: "B"
  dataStartRow: number;
  dataEndRow: number;
  confidence: number; // AIの推定確信度 0-1
  aiReasoning?: string; // なぜこの列をこの意味だと判断したか（説明可能性のため保持）
}

/** テンプレート定義全体。DBに保存される最小単位。セル位置をコードにハードコードしない。 */
export interface TemplateDefinition {
  templateId: string;
  version: number;
  sourceFileName: string;
  fieldMappings: FieldMapping[];
  chartRefs?: { sheetName: string; chartIndex: number; purpose: string }[];
  confirmedByUser: boolean;
  createdAt: string;
  updatedAt: string;
}

// ---- 3. 集計・比較結果（プログラムのみが生成。AIはこれを"読む"だけ） ------

export interface AggregationResult {
  fieldId: string;
  groupBy?: string; // 例: "department"
  metric: "sum" | "count" | "average" | "max" | "min";
  results: { groupKey: string; value: number }[];
  total: number;
  calculatedAt: string;
}

export interface ComparisonResult {
  fieldId: string;
  baseLabel: string; // 例: "2026年8月"
  compareLabel: string; // 例: "2026年7月"
  baseValue: number;
  compareValue: number;
  diff: number;
  diffRate: number | null; // %（compareValueが0の場合はnull）
}
