# CLAUDE.md

このファイルはClaude Codeがこのリポジトリで作業する際に自動的に読み込む前提のプロジェクトガイドです。
人間の開発者はまず `README.md` を、Claude Codeはこのファイルを起点にしてください。

## プロジェクト概要

AI月次報告書作成システム（AI Monthly Report Assistant）。既存Excel様式を維持したまま、
AIが構造・意味を理解し、プログラムが正確な数値処理を実行する業務自動化システムのMVP。
Phase1〜3（Excel解析・AI項目マッピング・集計/比較/Excel反映）まで実装・実機検証済み。
**あなた（Claude Code）への依頼は、Phase4（仕上げ・デプロイ）を完成させることです。**

## 絶対に守ること: AI/プログラムの責任分離

このプロジェクトの核心的な設計原則。新しいコードを書く際も必ず踏襲してください。

- **AIの責任範囲**: 自然言語理解、列の意味推定（`ai.service.ts`）、分析コメント文章生成
- **プログラムの責任範囲**: Excel読み書き、数値計算・集計・比較（`services/functions/*.ts`）、ファイル生成
- AIには行番号・セル座標を一切出力させない。AIが返すのは「列＋役割（role）」のみで、
  行範囲は必ずプログラム側（`ExcelStructure.estimatedDataRange`）で機械的に補完する
  （`ai.service.ts` の `runFieldMappingTool` 参照）。これはAIのハルシネーション対策でもある。
- 新機能を追加する際、「AIに数値を計算させていないか」を必ず自問すること。

## 開発環境のセットアップ

```bash
# 1. PostgreSQL起動（Docker推奨）
docker compose up -d postgres

# 2. バックエンド
cd backend
npm install
cp .env.example .env
# .envを編集: DATABASE_URL=postgresql://app_user:app_password@localhost:5432/monthly_report_db
# ANTHROPIC_API_KEYが無い場合は AI_PROVIDER=mock を設定（デモ用の決定的モック実装が動く）
npm run dev   # http://localhost:3001 （起動時にschema.sqlが自動適用される）

# 3. フロントエンド
cd frontend
npm install
npm run dev   # http://localhost:3000
```

## 動作確認（作業前に必ず全て通ることを確認し、作業後も再実行すること）

```bash
cd backend
npx tsc -p tsconfig.build.json --noEmit   # 型チェック
npx ts-node test/generateSample.ts        # サンプルExcel生成（parser.test.tsの前提）
npx ts-node test/parser.test.ts           # Excel構造解析
npx ts-node test/aggregation.test.ts      # 集計・比較（電卓レベルの数値検証）
npx ts-node test/aiService.test.ts        # AIサービス（モック、APIキー不要）
npx ts-node test/repository.test.ts       # DB層（要DATABASE_URL、PostgreSQL起動必須）

# グラフ保持の検証（要 python3 -m pip install openpyxl）
python3 test/generateSampleWithChart.py
npx ts-node test/excelWriter.test.ts

cd ../frontend
npm run build   # Nuxt本番ビルド確認
```

## 絶対に踏んではいけない地雷（既知の技術的制約）

### ExcelJS 4.4.0はグラフ入りファイルの読み込みでクラッシュする

- `workbook.xlsx.readFile()` を、画像なし・グラフ(graphicFrame)のみのdrawingパートを持つファイルに対して呼ぶと、
  `Cannot read properties of undefined (reading 'anchors')` で例外になる（ライブラリのバグ、修正版なし）。
- **対処済み**: 読み取り専用の解析には `src/utils/excelSafeReadCopy.utils.ts` の
  `getExcelJsSafeReadPath()` を必ず経由すること。ExcelJSで `.xlsx.readFile()` を直接呼ぶ新しいコードを
  書く場合は、必ずこのユーティリティ経由にすること（でなければ本番でクラッシュする）。
- **書き込み**は `ExcelJS` を使わず `src/utils/rawXlsxPatcher.utils.ts` の生XML直接パッチ方式を使っている。
  Excelファイルへの書き込みロジックを追加・変更する場合、ExcelJSの `workbook.xlsx.writeFile()` を
  安易に使うとグラフを含むファイルで同様にクラッシュするか、グラフが失われる。既存の `patchCellsAndSave()` を
  拡張する方針で進めること。
- ExcelJSには **グラフ作成・編集API自体が存在しない**（`addChart`が`undefined`であることを確認済み）。
  グラフの「新規生成」機能（`create_chart`）は未実装。下記「未実装のタスク」参照。

### ヘッダー候補検出はヒューリスティックであり完璧ではない

`excelParser.service.ts` の `STRING_RATIO_THRESHOLD = 0.8` は、実データで発見された
「2列テーブルで文字列比率50%のデータ行が誤ってヘッダーと判定される」バグを修正した値。
この値を変更する場合は `test/parser.test.ts` の regression テストが通ることを必ず確認すること。

### RenderのFreeプランではテンプレート原本・生成レポートが再起動で消える

`template-files/`・`report-output/`はコンテナのローカルディスクに保存する設計（`templateFileStorage.ts`,
`reportOutputStorage.ts`）。`render.yaml`は永続ディスク（`disk:`、Starter以上の有料プランのみ）を
付与していないため、Freeプランでは再デプロイ・コンテナ再起動のたびにこれらのファイルが失われる
（DBの`templates`レコード自体は残るため、報告書生成時に`404 TEMPLATE_NOT_FOUND`で気づく形になる）。
有料プラン化・永続ディスク追加・S3等への差し替えのいずれかで対応可能だが、今回はFreeプランでの
デプロイを優先し、既知の制約として許容する判断とした。

### 実績データ側に存在しないroleの列（合計行含む）は更新されない（仕様）

テンプレート側で「件数」等のroleが定義されていても、その月にアップロードされた実績Excelに
対応する列が実在しない場合、`analyze_excel`（プログラム）がそもそもその列を抽出できないため、
`aggregate_data`・`update_excel`のどちらもそのroleを一切扱わず、Excel上は旧テンプレートの値の
ままになる（合計行の再計算対象からも除外される）。AIマッピングの見落としではなく、「対応する値
が無いセルには触れない」（`excelWriter.service.ts`の基本方針）に基づく意図した挙動。
実績0件の月を反映したい場合は、実績データ側に値`0`の行・列を明示的に用意する運用とする。

## 未実装のタスク（Phase4として依頼したい作業）

優先度順に記載。それぞれ着手前に既存コードとREADMEの該当セクションを読むこと。

### 1. `create_chart`（グラフの新規生成）の実現方式を検討・実装 [優先度: 中]
- 現状: 既存グラフの「維持」は完全に動作するが、テンプレートにグラフが無い場合の「新規追加」は未実装。
- 検討すべき選択肢:
  a. OOXML（`xl/charts/chartN.xml`, `xl/drawings/drawingN.xml`）を手動構築し、`rawXlsxPatcher.utils.ts` と
     同様にzip直接操作で追加する。バーチャートなど単純な形式から着手するのが現実的。
  b. `xlsx-chart` 等のnpmパッケージの調査（メンテナンス状況・ExcelJSとの共存可否を確認すること）。
  c. スコープを再定義し、「グラフはテンプレート作成者が事前にExcelで用意しておく」ことを製品要件として
     明記し、本機能は見送るという判断もあり得る（README現状の立場）。
- どの方針を取るにせよ、値の更新（既存の`update_excel`）を壊さないこと。

### 2. 月別集計のサポート [優先度: 低]
- 現状 `aggregation.service.ts` は部門別(department)集計のみ実装済み。`date` roleを使った
  月次グルーピング（例: `YYYY-MM`単位）を追加する。

### 3. グループ数がテンプレート行数を超える場合の書式継承 [優先度: 低]
- `rawXlsxPatcher.utils.ts` の `insertRow()` は新規行に既存スタイルを継承しない（既知の制限）。
  直前行の `<row>` タグから `spans`, セルの `s`(style) 属性を引き継ぐロジックを追加できるとよい。

### 4. CI（GitHub Actions）の追加 [優先度: 中]
- 上記の「動作確認」セクションのコマンド群をCIで自動実行する。
  PostgreSQLはGitHub Actionsのservice containerとして起動可能。

### 5. デプロイの実行 [優先度: 高、最終ゴール]
- バックエンド: `render.yaml` を使い、RenderにBlueprintとしてデプロイ。DBはRenderの無料PostgreSQL
  （30日で期限切れになる）ではなく、永続無料プランを持つ[Neon](https://neon.tech)を使う構成にしている。
  そのため`render.yaml`に`databases:`セクションは無く、デプロイ後Renderダッシュボードで
  `DATABASE_URL`（Neonの接続文字列）・`ANTHROPIC_API_KEY`（本番用の実キー）を設定し、Vercel側のURLが
  確定してから`FRONTEND_ORIGIN`を設定すること（このファイルには秘匿情報を書いていない）。
- フロントエンド: `frontend/vercel.json` を使い、VercelにNuxtプロジェクトとしてデプロイ。
  環境変数 `NUXT_PUBLIC_API_BASE` にRenderのバックエンドURL（例: `https://xxx.onrender.com/api`）を設定。
- デプロイ後、`/api/health` で `dbConnected: true` になっていることを必ず確認すること
  （起動時に自動マイグレーションが走るので、DBのテーブルは自動作成される。`src/db/migrate.ts`参照）。
- デプロイ後のE2E動作確認は、このセッションでbackend/test配下に作った検証スクリプト群と
  同じ手順（テンプレート登録→報告書生成→ダウンロード）をブラウザから実施すること。

### 6. UI仕上げ [優先度: 低]
- ローディング状態・エラーメッセージの表示は最低限実装済みだが、デザインの磨き込みは未着手。
  `frontend/pages/*.vue` を参照。フロントエンドスタイルを大きく変える場合は
  `/mnt/skills/public/frontend-design/SKILL.md` 相当のデザイン原則（もしClaude Code環境にあれば）を踏襲するとよい。

## ディレクトリ構成の要点

```
backend/src/
  services/excelParser.service.ts       # analyze_excel（Phase1・構造解析）
  services/ai.service.ts                # AIService抽象化層 + ClaudeAIService + MockAIService
  services/functions/                    # Function Calling設計の各Function（プログラム側）
    dataExtraction.service.ts           # get_data / filter_data
    aggregation.service.ts              # aggregate_data
    comparison.service.ts               # calculate_comparison
    excelWriter.service.ts              # update_excel
    reportPivot.service.ts              # 集計結果→Excel書き込み用行データ変換
  utils/
    excelCell.utils.ts                  # セル値正規化・列文字変換
    excelSafeReadCopy.utils.ts          # ExcelJSクラッシュ回避（読み取り専用）
    rawXlsxPatcher.utils.ts             # 生XML直接パッチ（書き込み、グラフ保持）
  routes/
    excel.routes.ts                     # POST /api/excel/analyze-structure
    templates.routes.ts                 # テンプレート登録・一覧・取得
    reports.routes.ts                   # generate_report オーケストレーション
  db/
    schema.sql                          # Templates/TemplateDefinitions/ProcessingHistory
    migrate.ts                          # 起動時の自動マイグレーション
    templateFileStorage.ts              # テンプレート原本ファイルの永続化（ローカルディスク）
    reportOutputStorage.ts              # 生成済み報告書ファイルの一時保存
  middleware/
    errorHandler.ts                     # 統一エラーハンドリング（AppError）
    validation.ts                       # Zodバリデーションスキーマ

frontend/pages/
  index.vue      # テンプレート登録フロー（アップロード→AI提案→確認→保存）
  generate.vue   # 月次報告書生成フロー（テンプレート選択→実績アップロード→ダウンロード）
```

## コーディング規約・スタイル

- 全てのコメントは日本語（このプロジェクトの既存コードに合わせる）
- 新しいAPIエンドポイントを追加する場合、必ず `AppError` + Zodスキーマ（`middleware/validation.ts`）で
  バリデーションすること
- ファイル操作を伴うルートでは、`finally` ブロックで一時アップロードファイルを必ず削除すること
  （既存の `excel.routes.ts`, `templates.routes.ts`, `reports.routes.ts` を参考にする）
- 新しいテストは `backend/test/` に追加し、モック（`AI_PROVIDER=mock` またはAnthropicクライアントの
  モック注入）で実APIキーなしに動作確認できるようにすること
