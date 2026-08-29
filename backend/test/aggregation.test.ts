import { aggregateData } from "../src/services/functions/aggregation.service";
import { calculateComparison } from "../src/services/functions/comparison.service";
import { DataRow } from "../src/services/functions/dataExtraction.service";

const augustRows: DataRow[] = [
  { department: "営業第一部", sales_amount: 4200000, cost_amount: 2600000 },
  { department: "営業第二部", sales_amount: 3100000, cost_amount: 2000000 },
  { department: "マーケティング部", sales_amount: 1800000, cost_amount: 900000 },
  { department: "カスタマーサクセス部", sales_amount: 950000, cost_amount: 400000 },
];

const julyRows: DataRow[] = [
  { department: "営業第一部", sales_amount: 3900000, cost_amount: 2500000 },
  { department: "営業第二部", sales_amount: 3300000, cost_amount: 2100000 },
  { department: "マーケティング部", sales_amount: 1500000, cost_amount: 850000 },
  // カスタマーサクセス部は7月データなし → 比較で0扱いになることを確認する
];

function main() {
  console.log("=== aggregateData 検証（部門別・合計） ===");
  const augustSalesAgg = aggregateData(augustRows, {
    fieldId: "sales_amount_by_department",
    metricField: "sales_amount",
    metric: "sum",
    groupByField: "department",
  });
  console.log(JSON.stringify(augustSalesAgg, null, 2));

  const assertions: [string, boolean][] = [
    [
      "営業第一部の合計が4,200,000（電卓での再計算と一致）",
      augustSalesAgg.results.find((r) => r.groupKey === "営業第一部")?.value === 4200000,
    ],
    [
      "全体合計が10,050,000（4200000+3100000+1800000+950000）",
      augustSalesAgg.total === 4200000 + 3100000 + 1800000 + 950000,
    ],
    ["4部門分の結果が返る", augustSalesAgg.results.length === 4],
  ];

  console.log("\n--- average/max/min/count の検証 ---");
  const avg = aggregateData(augustRows, {
    fieldId: "avg",
    metricField: "sales_amount",
    metric: "average",
  });
  const max = aggregateData(augustRows, { fieldId: "max", metricField: "sales_amount", metric: "max" });
  const min = aggregateData(augustRows, { fieldId: "min", metricField: "sales_amount", metric: "min" });
  const count = aggregateData(augustRows, {
    fieldId: "count",
    metricField: "sales_amount",
    metric: "count",
    groupByField: "department",
  });

  const expectedAvg = (4200000 + 3100000 + 1800000 + 950000) / 4;
  assertions.push(
    ["average(全体)が正しい", avg.total === expectedAvg],
    ["max(全体)が4,200,000", max.total === 4200000],
    ["min(全体)が950,000", min.total === 950000],
    ["count(部門別)が各部門1件ずつ", count.results.every((r) => r.value === 1)]
  );

  console.log("\n=== calculateComparison 検証（8月 vs 7月） ===");
  const julySalesAgg = aggregateData(julyRows, {
    fieldId: "sales_amount_by_department",
    metricField: "sales_amount",
    metric: "sum",
    groupByField: "department",
  });

  const comparisons = calculateComparison({
    base: augustSalesAgg,
    compare: julySalesAgg,
    baseLabel: "2026年8月",
    compareLabel: "2026年7月",
  });
  console.log(JSON.stringify(comparisons, null, 2));

  const eigyo1 = comparisons.find((c) => c.baseLabel.startsWith("営業第一部"));
  const css = comparisons.find((c) => c.baseLabel.startsWith("カスタマーサクセス部"));

  assertions.push(
    [
      "営業第一部: diff=300,000（4,200,000-3,900,000）",
      eigyo1?.diff === 300000,
    ],
    [
      "営業第一部: diffRateが約7.69%（300000/3900000*100）",
      Math.abs((eigyo1?.diffRate ?? 0) - (300000 / 3900000) * 100) < 0.001,
    ],
    [
      "7月データがないカスタマーサクセス部はcompareValue=0として扱われる",
      css?.compareValue === 0 && css?.diffRate === null,
    ]
  );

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
  console.log("\n全ての検証に成功しました。集計・比較（プログラム側の数値計算）は正しく動作しています。");
}

main();
