# AI月次報告書作成システム（AI Monthly Report Assistant）

既存Excel様式を維持したまま、**AIが構造・意味を理解し、プログラムが正確な数値処理を実行する**業務自動化システムのMVPです。単なる「ChatGPTでExcelを分析するツール」ではなく、AIとプログラムの責任範囲を明確に分離した設計になっています。

## 現在の実装状況

| フェーズ | 内容 | 状態 |
|---|---|---|
| Phase1 (Week1) | Excelアップロード・構造解析（プログラム側） | ✅ 実装・実機検証済み |
| Phase2 (Week2) | AI項目マッピング・Function Calling基盤・確認UI・DB永続化 | ✅ 実装・実機検証済み |
| Phase3 (Week3) | 集計・前月比較・Excel自動反映（書式・グラフ維持）・AIコメント | ✅ 実装・実機検証済み（グラフ「新規生成」のみ既知の制約により見送り。下記参照） |
| Phase4 (Week4) | エラー処理仕上げ・セキュリティ強化・デプロイ設定 | ✅ 実装・実機検証済み（実デプロイ実行はCLAUDE.md参照でClaude Codeに引き継ぎ） |

## アーキテクチャ

```
Frontend (Nuxt3) → Backend (Node.js/TypeScript) → [ExcelJS / Anthropic Claude API / PostgreSQL]
```

### 最重要設計原則: AIとプログラムの責任分離

| 領域 | 担当 | 実装箇所 |
|---|---|---|
| Excel構造の機械的抽出（セル位置・結合セル・型） | プログラム | `excelParser.service.ts` |
| 列の意味推定（「この列は売上金額」） | AI（提案のみ） | `ai.service.ts` (`ClaudeAIService`) |
| 行範囲・セル位置の確定 | プログラム（AIの出力は信用せず、構造解析結果で上書き） | `ai.service.ts` 内 `interpretTemplateStructure` |
| 数値計算・集計・比較 | プログラム（Phase3で実装） | `services/functions/*` |
| 分析コメントの文章生成 | AI（数値のみ受け取り、計算はしない） | `ai.service.ts` (`generateAnalysisComment`) |

`IAIService` インターフェースの型定義上、`AggregationResult`（集計結果）や`ComparisonResult`（比較結果）を返すメソッドは一切存在しません。AIが数値計算を行うことは型システムレベルで不可能な設計です。

## ポートフォリオとしてのアピールポイント

1. **LLMによる自然言語・構造理解**: `ai.service.ts` の `ClaudeAIService.interpretTemplateStructure` が、ExcelJSで抽出した構造情報（ヘッダー候補・列サンプル値・型推定）を自然言語プロンプトに変換し、Claude APIに項目の意味推定を行わせています。
2. **Tool Calling（Function Calling）**: `propose_field_mapping` というJSON Schemaベースのツールを定義し、`tool_choice: { type: "tool", name: "..." }` で構造化出力を強制。AIの自由回答によるパース失敗リスクを排除しています。
3. **Excel解析（非構造データ処理）**: `excelParser.service.ts` が結合セル・ヘッダー候補・データ範囲・列の型推定をExcelJSベースで機械的に行います。特定企業の様式にハードコードしない汎用設計です。
4. **プログラムによる正確な集計**: AIには行範囲や数値を一切出力させず、必ずプログラム側の構造解析結果（`estimatedDataRange`）で上書きする設計により、AIのハルシネーション（存在しない行番号を生成する等）を構造的に排除しています（`test/aiService.test.ts` で実証）。
5. **AIによる意味的テンプレートマッピング**: 列の役割（`department`, `sales_amount` 等）をAIが推定し、確信度・判断根拠（`aiReasoning`）とともにユーザーに提示、UIで確認・修正できます。
6. **テンプレート定義の永続化・再利用**: PostgreSQL（`templates` / `template_definitions` テーブル）にセル位置・役割マッピングをJSONBで保存。バージョニング対応で様式変更にも追跡可能。2回目以降はAIに再解析させず、DBから読み込むことでAPI利用量を削減する設計です。
7. **Web API設計**: Express + TypeScriptによるRESTful API。エラーはコード化（`AppError`）され、`400/404/503` 等の適切なステータスと共に構造化JSONで返却されます。
8. **Webアプリとしての公開**: Nuxt3のSSRサーバーとしてビルド可能（`npm run build` → `.output/server/index.mjs`）。Vercel/Renderへのデプロイを想定した構成です。

## 実機検証の実績（Phase1・2完了時点）

このプロジェクトは「書いただけ」ではなく、以下をすべて実際に実行して検証しています。

- `backend`: `npm run build` でTypeScriptコンパイル成功（エラー0件）
- `frontend`: `npm run build` でNuxt本番ビルド成功
- サンプルExcel（タイトル結合セル・空白行・部門別実績表を含む）を生成し、`POST /api/excel/analyze-structure` へ実際にアップロード → 結合セル・ヘッダー候補・データ範囲・列の型推定が正しく抽出されることを確認
- PostgreSQL 16を実際に起動し、`schema.sql` を適用（外部キー制約・JSONB・インデックスを含め全て成功）
- `template.repository.ts` を実DBに対して実行し、INSERT/SELECT・JSONBのラウンドトリップ・バージョニングを確認
- `ClaudeAIService` を**モックのAnthropicクライアント**に差し替えて単体テストを実行し、以下を確認:
  - AIが提案した列マッピングに、プログラム側の行範囲情報が正しく補完されること
  - AIが未定義のroleを返した場合、`"other"` に安全にフォールバックすること
  - AIが存在しないシート名を返した場合（ハルシネーション）、エラーとして検出されること
- E2Eで「Excel構造解析 → 項目マッピング確定 → DB保存 → 取得」の一連のAPIフローを実行し、`201 Created` でテンプレートが保存され、`GET`で正しく取得できることを確認
- `ANTHROPIC_API_KEY` 未設定時に `suggest-mapping` エンドポイントが `503 AI_SERVICE_ERROR` を適切に返すことを確認（フェイルファストな設計）

## 技術的制約と対処（Phase3で判明した重要な発見）

### ExcelJS 4.4.0はグラフ入りファイルの読み込みでクラッシュする

実装中に、要件定義で指定されたExcelJS（v4.4.0）には以下2つの制約があることが実機検証で判明しました。

1. **グラフ作成・操作APIが存在しない**（`workbook.addChart` 等は `undefined`）
2. **画像を含まずグラフ(graphicFrame)のみで構成されるdrawingパートを解析できず、`workbook.xlsx.readFile()` の時点でクラッシュする**（`model.drawings[name]` が `undefined` のまま `.anchors` にアクセスして例外）

②はPhase1の構造解析にも影響する重大な問題でした（実務のExcelテンプレートは高確率でグラフを含むため）。対処として、以下の設計に切り替えています。

- **読み取り**（構造解析・実データ抽出）: `excelSafeReadCopy.utils.ts` が、グラフのみのdrawingパートを一時的に空へ置換した「使い捨てコピー」を作成し、それをExcelJSに読ませる。元ファイルは一切変更しない。
- **書き込み**（Excelへの反映）: `rawXlsxPatcher.utils.ts` が、ExcelJSを一切経由せず、xlsx内部のシートXMLパートだけをテキストレベルで直接パッチする。グラフ・画像・スタイル定義等の他パートはバイト単位でzipにそのまま再格納するため、100%維持される。
- **グラフの「新規生成」**（既存テンプレートにグラフが無い場合に新規追加する機能）は、ExcelJSにAPIが存在せず、OOXMLを手動構築する必要があり複雑・高リスクなため、今回のスコープでは見送りました。既存グラフの「維持」は完全に実装・検証済みです。

**実機検証**: openpyxl（別実装のPythonライブラリ）で生成後のファイルを独立検証し、グラフ定義XML（`xl/charts/chart1.xml`）が更新前後でSHA256ハッシュ完全一致することを確認しました（`test/excelWriter.test.ts`）。

### ヘッダー候補検出の閾値バグ（実機テストで発見・修正）

2列構成のテーブル（例: 部門名(文字列)＋売上金額(数値)）では、データ行の文字列比率がちょうど50%になり、閾値0.5以上を「ヘッダー候補」とする初期実装では**データ行を誤ってヘッダーと判定してしまう**バグがありました。5列のテストデータでは発覚しなかった（文字列比率40%で閾値を下回っていたため）ものの、グラフ付きテンプレートでの実機検証時に発覚し、閾値を0.8に引き上げて修正しています。回帰テストを追加済みです（`test/parser.test.ts`）。

### 実績データ側に存在しないroleの列は更新されない（仕様・意図した挙動）

テンプレートに「件数」列が定義されていても、その月の実績データ（アップロードされたExcel）に**件数に相当する列が実在しない**場合、その列は集計されず、Excel反映時もテンプレートの古い値のまま変更されません（合計行を含む）。

これはAI項目マッピングの見落としではなく、`analyze_excel`（プログラム側の構造解析）が実績データに存在する列しか抽出しない以上、`remapDataToTemplate`（AI）にも渡す元データが無く、後続の`aggregate_data`・`update_excel`（プログラム側）も対象roleが無いため何もしない、という一連の設計通りの挙動です。「対応する値が無いセルには触れない」というupdate_excelの基本方針（書式・既存値を不用意に消さないため）に基づいています。

実績データに件数が本当に0件だった月がある場合は、実績データ側にその列を含め、値として`0`を入れて用意してください（その場合は正しく`0`として反映されます）。

## generate_report のオーケストレーション設計について

要件定義のFunction Calling設計は「AIがどのFunctionを呼ぶか選択する」ことを示唆していますが、実装では月次報告書生成のパイプライン（データ抽出→集計→比較→Excel反映）は**常に同じ順序で実行される決定的な処理**であるため、プログラム側が固定シーケンスでオーケストレーションする設計にしました（`reports.routes.ts`）。AIのFunction呼び出し判断は、真に意味解釈が必要な2箇所に絞っています。

1. `remapDataToTemplate`: 実績データの列をテンプレート項目に対応付ける
2. `generateAnalysisComment`: 集計結果の数値から分析コメントを生成する

これは「プログラムが担当: 数値計算・集計・比較・ファイル生成」という要件の趣旨を守りつつ、月次報告書生成という決定的なワークフローに適した設計判断です。

## Phase3のE2E実機検証の実績

- グラフ・通貨書式付きのテンプレート（openpyxlで生成）を実際に登録し、`POST /api/templates`（multipart, 原本ファイル込み）で保存
- 8月・7月の実績データ（2ファイル）をアップロードし、`POST /api/reports/generate` を実行
- レスポンスの集計値・比較値が、手計算した期待値と完全に一致することを確認（例: 営業第一部の差分800,000円、増減率19.05%）
- 生成された報告書ファイルを`GET /api/reports/download/:id`でダウンロードし、**openpyxl（別実装）で独立検証**:
  - セル値が集計結果と一致
  - 通貨書式（`#,##0"円"`）が維持
  - グラフが1件存在し、`chart1.xml`のSHA256ハッシュが元テンプレートと完全一致
- `processing_history`テーブルに実行結果（status=completed, 入出力ファイル名）が正しく記録されることを確認
- 存在しないtemplateIdを指定した場合に`404 TEMPLATE_NOT_FOUND`を返すことを確認

## AI_PROVIDER=mock について

`backend/.env` で `AI_PROVIDER=mock` を指定すると、Anthropic APIキーなしでもキーワードマッチによる決定的なロジックでAI相当の項目マッピング・コメント生成を行う `MockAIService` が使われます（`IAIService`の契約は満たす）。これは本番運用向けではなく、E2E動作確認・デモ・APIキーが無い環境での試用のために用意したものです（`ai.service.ts` 参照）。上記のPhase3 E2E検証もこのモードで実施しました。本番では `AI_PROVIDER=claude`（デフォルト）を使用してください。

## セットアップ

### Docker Composeで一括起動（推奨）

```bash
docker compose up -d postgres   # PostgreSQLのみコンテナ起動（schema.sqlは初回自動適用）
cd backend && npm install && cp .env.example .env
# .envのDATABASE_URLを postgresql://app_user:app_password@localhost:5432/monthly_report_db に
npm run dev
```

または `docker compose up` でバックエンドごとコンテナ化して起動することも可能です（`docker-compose.yml`参照）。

### 手動セットアップ

### バックエンド

```bash
cd backend
npm install
cp .env.example .env   # DATABASE_URL, ANTHROPIC_API_KEY を設定
# PostgreSQLにスキーマを適用
psql "$DATABASE_URL" -f src/db/schema.sql
npm run dev             # http://localhost:3001
```

検証スクリプト:
```bash
npm run generate:sample   # サンプルExcel生成
npm run test:parser       # Excel構造解析の検証
npx ts-node test/aggregation.test.ts # 集計・比較の検証
npx ts-node test/aiService.test.ts   # AIサービスのモックテスト（APIキー不要）
npx ts-node test/repository.test.ts  # DB層の検証（要DATABASE_URL）
npx ts-node test/excelWriter.test.ts # 書式・グラフ保持の検証（要Python3+openpyxlで生成した sample-template-with-chart.xlsx）
```

グラフ付きサンプルの生成（要 `pip install openpyxl`）:
```bash
python3 test/generateSampleWithChart.py
```

### フロントエンド

```bash
cd frontend
npm install
npm run dev   # http://localhost:3000
```

## セキュリティ・運用上の配慮

- アップロードファイルは処理後に自動削除（`excel.routes.ts`, `reports.routes.ts`）
- アップロードサイズは15MBに制限、`.xlsx`以外は`400 UNSUPPORTED_FILE_FORMAT`で拒否（超過時は`FILE_TOO_LARGE`）
- `ANTHROPIC_API_KEY` 等の秘匿情報は `.env`（gitignore対象）で管理し、コードにハードコードしない
- Excel全体をAIに渡さず、構造のサマリーや集計結果の数値のみを送信することでトークン消費と情報漏洩リスクを低減
- テンプレート原本ファイルはPostgreSQLではなくファイルシステム（`template-files/`）に保存し、DBにはメタ情報のみを持たせる設計（`templateFileStorage.ts` にS3等への差し替え口を用意）
- **既知の制約（Renderデプロイ時）**: `template-files/`・`report-output/`はコンテナのローカルディスクに保存する設計のため、Renderの永続ディスク（`disk:`、Starter以上の有料プランのみ）を付与していないFreeプランでは、再デプロイやコンテナ再起動のたびに登録済みテンプレート原本・生成済み報告書が失われる。Freeプランで運用する場合はこの制約を許容するか、有料プランで永続ディスクを追加するか、`templateFileStorage.ts`/`reportOutputStorage.ts`をS3等の外部オブジェクトストレージに差し替える対応が必要（`render.yaml`参照）。
- **Phase4で追加**: 全APIリクエストへのレート制限（15分あたり300件）、AI呼び出しエンドポイントへの追加レート制限（15分あたり30件）、Helmetによるセキュリティヘッダー付与（CSP, X-Frame-Options等）、Zodによるリクエストボディの型・形式バリデーション、起動時の環境変数チェック（DATABASE_URL/ANTHROPIC_API_KEY未設定時に警告）

## Phase4で追加した内容（エラー処理仕上げ・セキュリティ・デプロイ準備）

- **Zodバリデーション** (`middleware/validation.ts`): テンプレート保存・報告書生成のリクエストボディをスキーマ検証。不正な`templateId`（UUID形式でない）等を実機で`400 VALIDATION_ERROR`として確認済み
- **Multerエラーハンドリング**: アップロードサイズ超過時に`400 FILE_TOO_LARGE`を返す（従来は汎用エラーだった）
- **DB接続エラーハンドリング**: PostgreSQL未起動時に`503`で分かりやすいメッセージを返す
- **起動時自動マイグレーション** (`db/migrate.ts`): 起動時に`schema.sql`を自動適用。まっさらなPostgreSQLに対して実機検証済み（テーブル0件→起動→3テーブル自動作成、2回目起動でも冪等にエラーなく完了することを確認）。Renderなどにデプロイした際、手動で`psql -f schema.sql`を実行する必要がない
- **Helmet**: セキュリティヘッダー付与を実機確認（`Content-Security-Policy`, `X-Frame-Options`, `Strict-Transport-Security`等）
- **express-rate-limit**: 全体レート制限＋AI呼び出しエンドポイントへの追加制限
- **デプロイ設定一式**: `backend/Dockerfile`（マルチステージビルド）, `docker-compose.yml`（ローカル開発用、PostgreSQL+バックエンド）, `render.yaml`（Render Blueprint、backendのみ）, `frontend/vercel.json`（Vercel設定）
- **DB本番運用**: 本番のPostgreSQLはRenderの無料プラン（30日で期限切れ）ではなく、永続無料プランを持つ[Neon](https://neon.tech)を使用。そのため`render.yaml`に`databases:`セクションは無く、`DATABASE_URL`はRenderダッシュボードで手動設定する運用にしている

## Claude Codeへの引き継ぎについて

実際のクラウド環境へのデプロイ実行、および残タスク（グラフ新規生成の実現方式検討、月別集計、CI構築など）は、このプロジェクトルートの **`CLAUDE.md`** に優先度付きで詳細に記載しています。Claude Codeで本リポジトリを開くと自動的に読み込まれ、既知の技術的制約（ExcelJSのグラフ問題など）を踏まえた実装を継続できるようにしています。

## セットアップ
