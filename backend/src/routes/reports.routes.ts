import { Router, Request, Response, NextFunction } from "express";
import multer from "multer";
import fs from "fs";
import path from "path";
import { randomUUID } from "crypto";
import { createAIService } from "../services/ai.service";
import { getTemplateWithDefinition, createProcessingHistory, completeProcessingHistory, getProcessingHistoryById } from "../db/template.repository";
import { templateFilePathFor, templateFileExists } from "../db/templateFileStorage";
import { reportOutputPathFor } from "../db/reportOutputStorage";
import { analyzeExcelStructure } from "../services/excelParser.service";
import { extractDataRows } from "../services/functions/dataExtraction.service";
import { aggregateData } from "../services/functions/aggregation.service";
import { calculateComparison } from "../services/functions/comparison.service";
import { pivotAggregationsToRows } from "../services/functions/reportPivot.service";
import { writeAggregatedDataToTemplate } from "../services/functions/excelWriter.service";
import { AppError } from "../middleware/errorHandler";
import { validateOrThrow, GenerateReportBodySchema } from "../middleware/validation";
import { FieldMapping, AggregationResult, ComparisonResult } from "../types/template.types";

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

/** 数値集計の対象とみなすrole（金額・数量系）。部門等のグルーピング用roleは除外する */
const NUMERIC_ROLES = ["sales_amount", "cost_amount", "quantity"];
const GROUPABLE_ROLES = ["department", "category"];

/**
 * 実績データ1ファイルを「AIによる列マッピング → プログラムによる集計」まで処理する内部ヘルパー。
 * B-4(AIマッピング)とB-5(プログラム集計)の責任分離をそのままコードでも表現している。
 */
async function processActualsFile(params: {
  filePath: string;
  originalFileName: string;
  templateFieldMappings: FieldMapping[];
  aiService: ReturnType<typeof createAIService>;
}): Promise<{ aggregations: AggregationResult[]; groupByRole: string | undefined; remapped: FieldMapping[] }> {
  const { filePath, originalFileName, templateFieldMappings, aiService } = params;

  // 1. プログラム: 実績データの構造を機械的に抽出（analyze_excel）
  const rawStructure = await analyzeExcelStructure(filePath, originalFileName);

  // 2. AI: 実績データの列を、テンプレートのrole群に意味的にマッピング（AIの責任範囲はここまで）
  const remapped = await aiService.remapDataToTemplate(rawStructure, templateFieldMappings);

  // 3. プログラム: 実データを抽出（get_data）
  const rows = await extractDataRows(filePath, remapped);

  // 4. プログラム: グルーピング対象role・数値role を機械的に検出し、集計する（aggregate_data）
  const groupByRole = remapped.find((m) => GROUPABLE_ROLES.includes(m.role))?.role;
  const numericRolesPresent = remapped
    .map((m) => m.role)
    .filter((role, idx, arr) => NUMERIC_ROLES.includes(role) && arr.indexOf(role) === idx);

  const aggregations = numericRolesPresent.map((role) =>
    aggregateData(rows, { fieldId: role, metricField: role, metric: "sum", groupByField: groupByRole })
  );

  return { aggregations, groupByRole, remapped };
}

/**
 * POST /api/reports/generate
 * 「B. 2回目以降の月次報告書作成フロー」全体（ステップ1-8）のオーケストレーション。
 * multipart/form-data:
 *   - templateId (必須): 使用する確定済みテンプレートのID
 *   - dataFile (必須): 当期の実績Excel
 *   - compareDataFile (任意): 比較対象期（前月・前年等）の実績Excel
 *   - baseLabel / compareLabel (任意): 比較結果の表示ラベル
 */
router.post(
  "/generate",
  upload.fields([
    { name: "dataFile", maxCount: 1 },
    { name: "compareDataFile", maxCount: 1 },
  ]),
  async (req: Request, res: Response, next: NextFunction) => {
    const files = req.files as { [field: string]: Express.Multer.File[] } | undefined;
    const dataFile = files?.dataFile?.[0];
    const compareDataFile = files?.compareDataFile?.[0];
    const tempFilesToCleanup = [dataFile?.path, compareDataFile?.path].filter(Boolean) as string[];

    let processingHistoryId: string | undefined;

    try {
      const { templateId, baseLabel, compareLabel } = validateOrThrow(GenerateReportBodySchema, {
        templateId: req.body?.templateId,
        baseLabel: req.body?.baseLabel || undefined,
        compareLabel: req.body?.compareLabel || undefined,
        userInstruction: req.body?.userInstruction || undefined,
      });
      if (!dataFile) throw new AppError("VALIDATION_ERROR", "実績データファイル(dataFile)は必須です。");

      // 3. DBから保存済みテンプレート定義を取得する（AIに毎回再解析させない）
      const templateResult = await getTemplateWithDefinition(templateId);
      if (!templateResult || !templateResult.definition) {
        throw new AppError("TEMPLATE_NOT_FOUND", "指定されたテンプレートが見つからないか、確定済み定義がありません。", 404);
      }
      if (!templateFileExists(templateId)) {
        throw new AppError(
          "TEMPLATE_NOT_FOUND",
          "テンプレートの原本ファイルが見つかりません。テンプレートを再登録してください。",
          404
        );
      }
      const templateFieldMappings = templateResult.definition.fields_json;

      const historyRow = await createProcessingHistory({
        templateId,
        templateDefinitionId: templateResult.definition.id,
        inputFileName: dataFile.originalname,
        userInstruction: req.body?.userInstruction,
      });
      processingHistoryId = historyRow.id;

      let aiService;
      try {
        aiService = createAIService();
      } catch (err: any) {
        throw new AppError("AI_SERVICE_ERROR", err.message, 503);
      }

      // 4-5. 当期データ: AIマッピング → プログラム集計
      const current = await processActualsFile({
        filePath: dataFile.path,
        originalFileName: dataFile.originalname,
        templateFieldMappings,
        aiService,
      });

      let comparisons: ComparisonResult[] = [];
      if (compareDataFile) {
        const compare = await processActualsFile({
          filePath: compareDataFile.path,
          originalFileName: compareDataFile.originalname,
          templateFieldMappings,
          aiService,
        });

        // プログラム: role単位で base/compare の集計結果を突き合わせる(calculate_comparison)
        for (const baseAgg of current.aggregations) {
          const compareAgg = compare.aggregations.find((a) => a.fieldId === baseAgg.fieldId);
          if (!compareAgg) continue;
          comparisons = comparisons.concat(
            calculateComparison({
              base: baseAgg,
              compare: compareAgg,
              baseLabel: baseLabel || "今回",
              compareLabel: compareLabel || "比較対象",
            })
          );
        }
      }

      // 6. AI: 集計結果の数値のみを渡して分析コメントを生成する（Excel全体は渡さない）
      let analysisComment = "";
      try {
        analysisComment = await aiService.generateAnalysisComment(current.aggregations, comparisons);
      } catch (err: any) {
        analysisComment = ""; // コメント生成の失敗はレポート生成自体の失敗にはしない（付加価値機能のため）
        console.error("[generateAnalysisComment] 失敗:", err.message);
      }

      // 7. プログラム: 元のレイアウト・書式・グラフを維持したままExcelに反映(update_excel)
      const groupRows = pivotAggregationsToRows(current.aggregations, current.groupByRole);
      const outputPath = reportOutputPathFor(processingHistoryId);
      const writeResult = await writeAggregatedDataToTemplate({
        templateFilePath: templateFilePathFor(templateId),
        fieldMappings: templateFieldMappings, // 書き込み先セル位置は「テンプレート」側の定義を使う
        groupRows,
        groupByRole: current.groupByRole,
        outputFilePath: outputPath,
      });

      await completeProcessingHistory({
        id: processingHistoryId,
        status: "completed",
        outputFileName: `${templateResult.template.name}_report.xlsx`,
        aggregationSummary: { aggregations: current.aggregations, comparisons },
      });

      res.status(201).json({
        processingHistoryId,
        downloadUrl: `/api/reports/download/${processingHistoryId}`,
        aggregations: current.aggregations,
        comparisons,
        analysisComment,
        totalRowUpdated: writeResult.totalRowUpdated,
        notApplicableDepartments: writeResult.notApplicableDepartments,
        unmatchedDataGroups: writeResult.unmatchedDataGroups,
      });
    } catch (err) {
      if (processingHistoryId) {
        const appErr = err instanceof AppError ? err : undefined;
        await completeProcessingHistory({
          id: processingHistoryId,
          status: "failed",
          errorCode: appErr?.code ?? "INTERNAL_ERROR",
          errorMessage: err instanceof Error ? err.message : String(err),
        }).catch((e) => console.error("processing_history更新失敗:", e));
      }
      next(err);
    } finally {
      for (const p of tempFilesToCleanup) {
        if (fs.existsSync(p)) fs.unlink(p, () => {});
      }
    }
  }
);

/** GET /api/reports/download/:id: 生成された月次報告書のダウンロード */
router.get("/download/:id", async (req: Request, res: Response, next: NextFunction) => {
  try {
    const history = await getProcessingHistoryById(req.params.id);
    if (!history || history.status !== "completed") {
      throw new AppError("TEMPLATE_NOT_FOUND", "指定された生成結果が見つかりません。", 404);
    }
    const filePath = reportOutputPathFor(req.params.id);
    if (!fs.existsSync(filePath)) {
      throw new AppError("TEMPLATE_NOT_FOUND", "生成済みファイルがサーバー上に見つかりません。", 404);
    }
    res.download(filePath, "monthly-report.xlsx");
  } catch (err) {
    next(err);
  }
});

export default router;
