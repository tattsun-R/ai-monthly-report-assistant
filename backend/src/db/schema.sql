-- ============================================================================
-- AI月次報告書作成システム - PostgreSQLスキーマ
-- ----------------------------------------------------------------------------
-- 設計方針（実装プロンプト「データベース設計」より）:
--   Templates            : テンプレート（Excel様式）のメタ情報
--   TemplateDefinitions  : AIが解析し、ユーザーが確定した「項目マッピング」の実体。
--                           ここにセル位置(A1形式)を保存することで、
--                           バックエンドコードに特定企業の様式をハードコードしない。
--                           1テンプレートに対し複数バージョンを保持できるようにし、
--                           様式変更時にも過去バージョンを追跡できる。
--   ProcessingHistory    : 月次報告書生成の実行ログ。失敗時の原因追跡・利用量把握に使う。
--   Users                : MVPでは省略（実装プロンプト「今回のMVPでは実装しないもの」参照）
--                           将来的な認証導入に備え、created_by列だけ用意しておく。
-- ============================================================================

CREATE EXTENSION IF NOT EXISTS "uuid-ossp";

-- ---------------------------------------------------------------------------
-- Templates: テンプレート（Excel様式）そのもののメタ情報
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS templates (
  id                UUID PRIMARY KEY DEFAULT uuid_generate_v4(),
  name              VARCHAR(255) NOT NULL,          -- 例: "月次売上報告書（本社用）"
  original_filename VARCHAR(255) NOT NULL,
  description        TEXT,
  -- 最新の確定済みバージョンへの参照（NULLの場合は未確定 = ユーザー確認待ち）
  current_definition_id UUID,
  created_by        VARCHAR(255),                   -- 将来のUsersテーブル導入まではメールアドレス等の文字列で代替可
  created_at        TIMESTAMPTZ NOT NULL DEFAULT now(),
  updated_at        TIMESTAMPTZ NOT NULL DEFAULT now()
);

-- ---------------------------------------------------------------------------
-- TemplateDefinitions: AIが推定し、ユーザーが確定した項目マッピングの実体
--   - fields_json: FieldMapping[] をそのままJSONBで保持（型定義はtemplate.types.tsと対応）
--   - raw_structure_json: 解析元となったExcelStructureのスナップショット（再現性のため保持）
--   - confirmed_by_user: falseの間は「AI提案段階」。trueになったものだけが本番生成に使われる
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS template_definitions (
  id                UUID PRIMARY KEY DEFAULT uuid_generate_v4(),
  template_id       UUID NOT NULL REFERENCES templates(id) ON DELETE CASCADE,
  version           INTEGER NOT NULL DEFAULT 1,
  fields_json       JSONB NOT NULL,                 -- FieldMapping[]
  chart_refs_json   JSONB,                           -- chartRefs（グラフの位置・用途）
  raw_structure_json JSONB,                          -- ExcelStructureのスナップショット
  ai_model          VARCHAR(100),                    -- 例: "claude-sonnet-4-6"（再現性・コスト分析のため記録）
  confirmed_by_user BOOLEAN NOT NULL DEFAULT false,
  created_at        TIMESTAMPTZ NOT NULL DEFAULT now(),
  updated_at        TIMESTAMPTZ NOT NULL DEFAULT now(),

  UNIQUE (template_id, version)
);

ALTER TABLE templates
  ADD CONSTRAINT fk_templates_current_definition
  FOREIGN KEY (current_definition_id) REFERENCES template_definitions(id)
  ON DELETE SET NULL;

-- ---------------------------------------------------------------------------
-- ProcessingHistory: 月次報告書生成の実行履歴（成功/失敗を問わず記録）
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS processing_history (
  id                  UUID PRIMARY KEY DEFAULT uuid_generate_v4(),
  template_id         UUID REFERENCES templates(id) ON DELETE SET NULL,
  template_definition_id UUID REFERENCES template_definitions(id) ON DELETE SET NULL,
  input_filename      VARCHAR(255) NOT NULL,
  output_filename     VARCHAR(255),
  user_instruction    TEXT,                          -- 例: "8月分の月次報告書を作成してください"
  status              VARCHAR(50) NOT NULL DEFAULT 'pending',
                      -- pending | mapping | aggregating | generating | completed | failed
  error_code          VARCHAR(100),
  error_message       TEXT,
  ai_tokens_used       INTEGER,                       -- API利用量削減の効果測定に使う
  aggregation_summary_json JSONB,                      -- AIに渡した集計結果のみ（Excel全体は保存しない=プライバシー配慮）
  started_at          TIMESTAMPTZ NOT NULL DEFAULT now(),
  completed_at        TIMESTAMPTZ
);

CREATE INDEX IF NOT EXISTS idx_template_definitions_template_id ON template_definitions(template_id);
CREATE INDEX IF NOT EXISTS idx_processing_history_template_id ON processing_history(template_id);
CREATE INDEX IF NOT EXISTS idx_processing_history_status ON processing_history(status);
