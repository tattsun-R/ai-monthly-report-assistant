import { Router, Request, Response, NextFunction } from "express";
import multer from "multer";
import path from "path";
import fs from "fs";
import { randomUUID } from "crypto";
import { analyzeExcelStructure } from "../services/excelParser.service";
import { AppError } from "../middleware/errorHandler";

const router = Router();

const UPLOAD_DIR = path.join(__dirname, "..", "..", "uploads");
if (!fs.existsSync(UPLOAD_DIR)) fs.mkdirSync(UPLOAD_DIR, { recursive: true });

const upload = multer({
  storage: multer.diskStorage({
    destination: (_req, _file, cb) => cb(null, UPLOAD_DIR),
    filename: (_req, file, cb) => {
      const ext = path.extname(file.originalname);
      cb(null, `${randomUUID()}${ext}`);
    },
  }),
  limits: { fileSize: 15 * 1024 * 1024 }, // 15MB上限（MVP必須要件: アップロード制限）
  fileFilter: (_req, file, cb) => {
    const allowedExt = [".xlsx"];
    const ext = path.extname(file.originalname).toLowerCase();
    if (!allowedExt.includes(ext)) {
      return cb(
        new AppError(
          "UNSUPPORTED_FILE_FORMAT",
          `対応していないファイル形式です（${ext}）。.xlsx形式のファイルをアップロードしてください。`
        )
      );
    }
    cb(null, true);
  },
});

/**
 * POST /api/excel/analyze-structure
 * 「A. テンプレート初回登録フロー」ステップ1-2に対応。
 * Excelをアップロードし、構造情報(ExcelStructure)を返す。
 * ※ここではまだAIによる意味解釈は行わない（プログラムの責任範囲のみ）。
 */
router.post(
  "/analyze-structure",
  upload.single("file"),
  async (req: Request, res: Response, next: NextFunction) => {
    // 一時アップロードファイルは処理後に必ず削除する（セキュリティ要件）
    let tempFilePath: string | undefined;
    try {
      if (!req.file) {
        throw new AppError("VALIDATION_ERROR", "ファイルが指定されていません。");
      }
      tempFilePath = req.file.path;

      const structure = await analyzeExcelStructure(
        tempFilePath,
        req.file.originalname
      );

      res.json({ structure });
    } catch (err) {
      next(err);
    } finally {
      if (tempFilePath && fs.existsSync(tempFilePath)) {
        fs.unlink(tempFilePath, (unlinkErr) => {
          if (unlinkErr) console.error("一時ファイル削除に失敗:", unlinkErr);
        });
      }
    }
  }
);

export default router;
