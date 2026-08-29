import "dotenv/config";
import express from "express";
import cors from "cors";
import helmet from "helmet";
import rateLimit from "express-rate-limit";
import excelRoutes from "./routes/excel.routes";
import templatesRoutes from "./routes/templates.routes";
import reportsRoutes from "./routes/reports.routes";
import { errorHandler } from "./middleware/errorHandler";
import { checkDbConnection } from "./db/client";
import { runMigrations } from "./db/migrate";

/**
 * 起動時の環境変数チェック。
 * 必須ではない変数が未設定でも起動は継続するが、警告を出す（Fail-Fastと運用性のバランス）。
 * DATABASE_URL: 未設定だとテンプレート保存・報告書生成が全て失敗するため、起動時に警告する。
 */
function checkEnvOnStartup() {
  const warnings: string[] = [];
  if (!process.env.DATABASE_URL) {
    warnings.push("DATABASE_URLが未設定です。テンプレート保存・報告書生成機能は動作しません。");
  }
  if (!process.env.ANTHROPIC_API_KEY && (process.env.AI_PROVIDER ?? "claude") === "claude") {
    warnings.push(
      "ANTHROPIC_API_KEYが未設定です。AI機能はエラーになります（AI_PROVIDER=mockでテスト実行は可能）。"
    );
  }
  for (const w of warnings) console.warn(`[起動時警告] ${w}`);
}

const app = express();
const PORT = process.env.PORT ? Number(process.env.PORT) : 3001;

checkEnvOnStartup();

app.use(helmet());
app.use(cors({ origin: process.env.FRONTEND_ORIGIN ?? "http://localhost:3000" }));
app.use(express.json({ limit: "10mb" })); // structure(ExcelStructure)を含むJSONを受け取るため上限を調整

// 全体的なレート制限（DoS・誤操作の連打対策）
const generalLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 300,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: { code: "RATE_LIMITED", message: "リクエストが多すぎます。しばらく待ってから再試行してください。" } },
});
app.use("/api", generalLimiter);

// AI呼び出しを伴うエンドポイントは、トークン消費・コストの観点でより厳しく制限する
const aiLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 30,
  standardHeaders: true,
  legacyHeaders: false,
  message: {
    error: {
      code: "RATE_LIMITED",
      message: "AI機能の呼び出し回数が上限に達しました。しばらく待ってから再試行してください。",
    },
  },
});
app.use("/api/templates/suggest-mapping", aiLimiter);
app.use("/api/reports/generate", aiLimiter);

app.get("/api/health", async (_req, res) => {
  const dbConnected = await checkDbConnection();
  res.json({
    status: "ok",
    dbConnected,
    aiConfigured: Boolean(process.env.ANTHROPIC_API_KEY) || process.env.AI_PROVIDER === "mock",
  });
});

app.use("/api/excel", excelRoutes);
app.use("/api/templates", templatesRoutes);
app.use("/api/reports", reportsRoutes);

app.use(errorHandler);

runMigrations().finally(() => {
  app.listen(PORT, () => {
    console.log(`AI月次報告書作成システム backend起動: http://localhost:${PORT}`);
    console.log(`ヘルスチェック: http://localhost:${PORT}/api/health`);
  });
});
