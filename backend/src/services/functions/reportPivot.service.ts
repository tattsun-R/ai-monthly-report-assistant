/**
 * AggregationResult[]（role別・グループ別の集計結果）を、
 * excelWriter.service.writeAggregatedDataToTemplate が要求する
 * 「1グループ=1行」形式のWriteRow[]に変換する。
 * これも数値を一切加工しない、純粋なデータ整形（プログラムの責任範囲）。
 */
import { AggregationResult } from "../../types/template.types";
import { WriteRow } from "./excelWriter.service";

export function pivotAggregationsToRows(
  aggregations: AggregationResult[],
  groupByRole: string | undefined
): WriteRow[] {
  if (!groupByRole) {
    const row: WriteRow = {};
    for (const agg of aggregations) row[agg.fieldId] = agg.total;
    return [row];
  }

  // 集計結果全体からグループキー（部門名など）の和集合を取り、出現順を保つ
  const groupKeys: string[] = [];
  const seen = new Set<string>();
  for (const agg of aggregations) {
    for (const r of agg.results) {
      if (!seen.has(r.groupKey)) {
        seen.add(r.groupKey);
        groupKeys.push(r.groupKey);
      }
    }
  }

  return groupKeys.map((key) => {
    const row: WriteRow = { [groupByRole]: key };
    for (const agg of aggregations) {
      const found = agg.results.find((r) => r.groupKey === key);
      row[agg.fieldId] = found ? found.value : 0;
    }
    return row;
  });
}
