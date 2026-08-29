/**
 * ============================================================================
 * comparison.service.ts
 * ----------------------------------------------------------------------------
 * 【責任範囲】プログラム側 ── AIは一切関与しない
 * Function Calling設計の `calculate_comparison` の実体。
 * 前月比・前年比較など、2つのAggregationResultを groupKey で突き合わせて
 * 差分・増減率を計算する。
 * ============================================================================
 */
import { AggregationResult, ComparisonResult } from "../../types/template.types";

export function calculateComparison(params: {
  base: AggregationResult;
  compare: AggregationResult;
  baseLabel: string;
  compareLabel: string;
}): ComparisonResult[] {
  const { base, compare, baseLabel, compareLabel } = params;

  const compareMap = new Map(compare.results.map((r) => [r.groupKey, r.value]));
  const baseMap = new Map(base.results.map((r) => [r.groupKey, r.value]));

  // baseとcompare両方に出現するgroupKeyの和集合を対象にする
  const allGroupKeys = new Set<string>([...baseMap.keys(), ...compareMap.keys()]);

  const results: ComparisonResult[] = [];
  for (const groupKey of allGroupKeys) {
    const baseValue = baseMap.get(groupKey) ?? 0;
    const compareValue = compareMap.get(groupKey) ?? 0;
    const diff = baseValue - compareValue;
    const diffRate = compareValue !== 0 ? (diff / compareValue) * 100 : null;

    results.push({
      fieldId: `${base.fieldId}__vs__${compare.fieldId}__${groupKey}`,
      baseLabel: `${groupKey} (${baseLabel})`,
      compareLabel: `${groupKey} (${compareLabel})`,
      baseValue,
      compareValue,
      diff,
      diffRate,
    });
  }

  return results;
}
