# Function Calling実装ディレクトリ（Week2-3で実装）

実装プロンプト「C. Function Calling設計」に対応するディレクトリです。
LLMに直接Excelを操作させず、以下のFunctionをここに実装し、AIには
「どのFunctionをどの引数で呼ぶか」だけを選択させます。

| ファイル | 対応Function | 実装フェーズ | 担当 |
|---|---|---|---|
| (backend/src/services/excelParser.service.ts) | `analyze_excel` | **実装済み（Phase1）** | プログラム |
| `getData.ts` | `get_data` | Week3 | プログラム |
| `filterData.ts` | `filter_data` | Week3 | プログラム |
| `aggregateData.ts` | `aggregate_data` | Week3 | プログラム |
| `calculateComparison.ts` | `calculate_comparison` | Week3 | プログラム |
| `updateExcel.ts` | `update_excel` | Week3 | プログラム |
| `createChart.ts` | `create_chart` | Week3 | プログラム |
| `generateReport.ts` | `generate_report` | Week3 | プログラム（他Functionのオーケストレーション） |

すべての関数は「数値計算・ファイル操作を含む処理」であり、AIはこれらの
戻り値を受け取って文章化する（analysis commentの生成）以外の数値操作を行いません。
これは `ai.service.ts` の型定義（`IAIService`）で強制されています。
