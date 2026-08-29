/**
 * ============================================================================
 * aggregation.service.ts
 * ----------------------------------------------------------------------------
 * 【責任範囲】プログラム側 ── AIは一切関与しない
 * Function Calling設計の `aggregate_data` の実体。
 * MVP必須要件: 合計/件数/平均/最大/最小、部門別/月別集計に対応。
 * ============================================================================
 */
import { DataRow } from "./dataExtraction.service";
import { AggregationResult } from "../../types/template.types";
import { AppError } from "../../middleware/errorHandler";

export type Metric = "sum" | "count" | "average" | "max" | "min";

function toNumber(value: string | number | null): number | null {
  if (value === null) return null;
  if (typeof value === "number") return value;
  const parsed = Number(value);
  return Number.isNaN(parsed) ? null : parsed;
}

function computeMetric(values: number[], metric: Metric): number {
  if (values.length === 0) return 0;
  switch (metric) {
    case "sum":
      return values.reduce((a, b) => a + b, 0);
    case "count":
      return values.length;
    case "average":
      return values.reduce((a, b) => a + b, 0) / values.length;
    case "max":
      return Math.max(...values);
    case "min":
      return Math.min(...values);
  }
}

/**
 * aggregate_data Functionの実体。
 * @param rows        get_dataで抽出済みのデータ行
 * @param metricField  集計対象のrole（例: "sales_amount"）
 * @param metric       合計/件数/平均/最大/最小
 * @param groupByField 部門別・月別などでグルーピングするroleを指定（省略時は全体集計）
 */
export function aggregateData(
  rows: DataRow[],
  params: { fieldId: string; metricField: string; metric: Metric; groupByField?: string }
): AggregationResult {
  if (params.metric !== "count" && rows.length > 0 && !(params.metricField in rows[0])) {
    throw new AppError(
      "VALIDATION_ERROR",
      `集計対象のフィールド「${params.metricField}」がデータ行に存在しません。`
    );
  }

  const groups = new Map<string, number[]>();

  for (const row of rows) {
    const groupKey = params.groupByField
      ? String(row[params.groupByField] ?? "(未分類)")
      : "__total__";

    const numericValue = toNumber(row[params.metricField]);
    if (numericValue === null && params.metric !== "count") continue;

    if (!groups.has(groupKey)) groups.set(groupKey, []);
    groups.get(groupKey)!.push(numericValue ?? 0);
  }

  const results = Array.from(groups.entries()).map(([groupKey, values]) => ({
    groupKey,
    value: computeMetric(values, params.metric),
  }));

  const allValues = Array.from(groups.values()).flat();
  const total = computeMetric(allValues, params.metric === "count" ? "sum" : params.metric);
  // count集計の場合の総計は、各グループのcountの合計（=全行数）にする
  const grandTotal =
    params.metric === "count" ? results.reduce((sum, r) => sum + r.value, 0) : total;

  return {
    fieldId: params.fieldId,
    groupBy: params.groupByField,
    metric: params.metric,
    results,
    total: grandTotal,
    calculatedAt: new Date().toISOString(),
  };
}
