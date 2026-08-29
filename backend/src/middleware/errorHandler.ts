import { Request, Response, NextFunction } from "express";
import multer from "multer";

/**
 * アプリケーション全体で使う既知エラー。
 * code をフロントエンドが判定してユーザー向けメッセージを出し分けられるようにする。
 * （MVP必須チェックリスト「エラー処理」に対応）
 */
export class AppError extends Error {
  constructor(
    public code:
      | "UNSUPPORTED_FILE_FORMAT"
      | "FILE_TOO_LARGE"
      | "EMPTY_WORKBOOK"
      | "FIELD_MAPPING_FAILED"
      | "AI_SERVICE_ERROR"
      | "TEMPLATE_NOT_FOUND"
      | "VALIDATION_ERROR"
      | "RATE_LIMITED",
    message: string,
    public statusCode: number = 400
  ) {
    super(message);
    this.name = "AppError";
  }
}

export function errorHandler(
  err: unknown,
  _req: Request,
  res: Response,
  _next: NextFunction
) {
  if (err instanceof AppError) {
    console.error(`[AppError] ${err.code}: ${err.message}`);
    return res.status(err.statusCode).json({
      error: { code: err.code, message: err.message },
    });
  }

  // Multerのアップロードエラー（サイズ超過・想定外フィールド等）を分かりやすいメッセージに変換
  if (err instanceof multer.MulterError) {
    console.error(`[MulterError] ${err.code}: ${err.message}`);
    if (err.code === "LIMIT_FILE_SIZE") {
      return res.status(400).json({
        error: {
          code: "FILE_TOO_LARGE",
          message: "ファイルサイズが上限（15MB）を超えています。ファイルを分割するか圧縮してください。",
        },
      });
    }
    return res.status(400).json({
      error: {
        code: "VALIDATION_ERROR",
        message: `ファイルアップロードでエラーが発生しました（${err.code}）。`,
      },
    });
  }

  // ExcelJSの読み込み失敗（壊れたファイル・非対応形式）を判別
  if (err instanceof Error && /zip|central directory|xlsx/i.test(err.message)) {
    console.error(`[ExcelParseError] ${err.message}`);
    return res.status(400).json({
      error: {
        code: "UNSUPPORTED_FILE_FORMAT",
        message:
          "Excelファイルを読み込めませんでした。.xlsx形式か、ファイルが破損していないかご確認ください。",
      },
    });
  }

  // PostgreSQL接続エラー（DB未起動・接続情報誤りなど）を分かりやすく返す
  // Node.jsのdual-stack接続試行時、pgドライバの接続失敗はAggregateErrorとして投げられ、
  // その.messageは空文字列になる（詳細は.errors配列側）ため、messageだけでなくcodeも見る。
  const dbErrorPattern = /ECONNREFUSED|password authentication|does not exist/i;
  const errCode = (err as { code?: unknown })?.code;
  const isDbConnectionError =
    err instanceof Error &&
    (dbErrorPattern.test(err.message) || (typeof errCode === "string" && dbErrorPattern.test(errCode)));
  if (isDbConnectionError) {
    console.error(`[DbError] ${(err as Error).message || errCode}`);
    return res.status(503).json({
      error: {
        code: "VALIDATION_ERROR",
        message: "データベースに接続できませんでした。サーバー管理者にお問い合わせください。",
      },
    });
  }

  console.error("[UnhandledError]", err);
  return res.status(500).json({
    error: {
      code: "INTERNAL_ERROR",
      message: "サーバー内部でエラーが発生しました。時間をおいて再度お試しください。",
    },
  });
}
