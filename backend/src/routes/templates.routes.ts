import { Router, Request, Response, NextFunction } from "express";
import multer from "multer";
import fs from "fs";
import path from "path";
import { randomUUID } from "crypto";
import { createAIService } from "../services/ai.service";
import {
  createTemplate,
  createTemplateDefinition,
  getTemplateWithDefinition,
  listTemplates,
} from "../db/template.repository";
import { saveTemplateFile } from "../db/templateFileStorage";
import { AppError } from "../middleware/errorHandler";
import { validateOrThrow, SuggestMappingBodySchema, CreateTemplateBodySchema } from "../middleware/validation";
import { ExcelStructure, FieldMapping } from "../types/template.types";

const router = Router();

const UPLOAD_DIR = path.join(__dirname, "..", "..", "uploads");
if (!fs.existsSync(UPLOAD_DIR)) fs.mkdirSync(UPLOAD_DIR, { recursive: true });
const upload = multer({
  storage: multer.diskStorage({
    destination: (_req, _file, cb) => cb(null, UPLOAD_DIR),
    filename: (_req, file, cb) => cb(null, `${randomUUID()}${path.extname(file.originalname)}`),
  }),
  limits: { fileSize: 15 * 1024 * 1024 },
});

/**
 * POST /api/templates/suggest-mapping
 * 「A. テンプレート初回登録フロー」ステップ3-4に対応。
 * プログラムが抽出したExcelStructureをAIに渡し、項目マッピング案を生成する。
 * ※ここではまだDBに保存しない（ユーザー確認前の"提案"段階）。
 * ※DB再利用（要件B-3）はテンプレート確定後のみ行われ、
 *   このエンドポイントは常にAIを呼び出す（初回登録フロー専用のため利用量削減の対象外）。
 */
router.post(
  "/suggest-mapping",
  async (req: Request, res: Response, next: NextFunction) => {
    try {
      const body = validateOrThrow(SuggestMappingBodySchema, req.body);

      let aiService;
      try {
        aiService = createAIService();
      } catch (err: any) {
        throw new AppError("AI_SERVICE_ERROR", err.message, 503);
      }

      const fieldMappings = await aiService.interpretTemplateStructure(body.structure as ExcelStructure);
      res.json({ fieldMappings });
    } catch (err) {
      next(err);
    }
  }
);

/**
 * POST /api/templates
 * 「A. テンプレート初回登録フロー」ステップ5-6に対応。
 * ユーザーが確認・修正済みの fieldMappings を確定版としてDBに保存し、
 * 原本ファイル(.xlsx)も永続化する（Phase3の月次報告書生成で再利用するため）。
 * multipart/form-data: file, name, originalFileName, structure(JSON文字列), fieldMappings(JSON文字列)
 */
router.post("/", upload.single("file"), async (req: Request, res: Response, next: NextFunction) => {
  let tempFilePath: string | undefined;
  try {
    let parsedStructure: ExcelStructure | undefined;
    let parsedFieldMappings: unknown;

    try {
      parsedStructure = req.body.structure ? JSON.parse(req.body.structure) : undefined;
      parsedFieldMappings = req.body.fieldMappings ? JSON.parse(req.body.fieldMappings) : undefined;
    } catch {
      throw new AppError("VALIDATION_ERROR", "structure/fieldMappingsのJSON形式が不正です。");
    }

    const body = validateOrThrow(CreateTemplateBodySchema, {
      name: req.body.name,
      originalFileName: req.body.originalFileName,
      fieldMappings: parsedFieldMappings,
    });

    if (!req.file) {
      throw new AppError("VALIDATION_ERROR", "テンプレートの原本ファイル(file)が必要です。");
    }
    tempFilePath = req.file.path;

    const template = await createTemplate({ name: body.name, originalFileName: body.originalFileName });
    await saveTemplateFile(template.id, tempFilePath);

    const definition = await createTemplateDefinition({
      templateId: template.id,
      fieldMappings: body.fieldMappings as FieldMapping[],
      rawStructureJson: parsedStructure ?? null,
      aiModel: "claude-sonnet-4-6",
      confirmedByUser: true,
    });

    res.status(201).json({
      templateId: template.id,
      definitionId: definition.id,
      version: definition.version,
    });
  } catch (err) {
    next(err);
  } finally {
    if (tempFilePath && fs.existsSync(tempFilePath)) {
      fs.unlink(tempFilePath, () => {});
    }
  }
});

/** GET /api/templates: 登録済みテンプレート一覧（Bフローでの選択用） */
router.get("/", async (_req: Request, res: Response, next: NextFunction) => {
  try {
    const templates = await listTemplates();
    res.json({ templates });
  } catch (err) {
    next(err);
  }
});

/** GET /api/templates/:id: テンプレート＋確定済み定義の取得 */
router.get("/:id", async (req: Request, res: Response, next: NextFunction) => {
  try {
    const result = await getTemplateWithDefinition(req.params.id);
    if (!result) {
      throw new AppError("TEMPLATE_NOT_FOUND", "指定されたテンプレートが見つかりません。", 404);
    }
    res.json(result);
  } catch (err) {
    next(err);
  }
});

export default router;
