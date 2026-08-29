/**
 * リクエストバリデーション用のZodスキーマを一元管理する。
 * 「エラー処理仕上げ（Phase4）」の一環として、これまで手動で
 * if文チェックしていたバリデーションをスキーマ化し、
 * ・エラーメッセージの一貫性
 * ・型安全性（parse後の型がそのまま使える）
 * を両立させる。
 */
import { z } from "zod";
import { AppError } from "./errorHandler";

export const FieldRoleSchema = z.enum([
  "department",
  "sales_amount",
  "cost_amount",
  "quantity",
  "date",
  "category",
  "person",
  "other",
]);

export const FieldMappingSchema = z.object({
  fieldId: z.string().min(1),
  label: z.string(),
  role: FieldRoleSchema,
  sheetName: z.string().min(1),
  columnLetter: z.string().regex(/^[A-Z]+$/i, "列は英字（例: A, B, AA）で指定してください"),
  dataStartRow: z.number().int().positive(),
  dataEndRow: z.number().int().positive(),
  confidence: z.number().min(0).max(1),
  aiReasoning: z.string().optional(),
});

export const CreateTemplateBodySchema = z.object({
  name: z.string().trim().min(1, "テンプレート名は必須です").max(255),
  originalFileName: z.string().min(1),
  fieldMappings: z.array(FieldMappingSchema).min(1, "少なくとも1件の項目マッピングが必要です"),
});

export const SuggestMappingBodySchema = z.object({
  structure: z.object({
    fileName: z.string(),
    sheets: z.array(z.any()).min(1, "解析対象のシートがありません"),
    analyzedAt: z.string(),
  }),
});

export const GenerateReportBodySchema = z.object({
  templateId: z.string().uuid("templateIdはUUID形式である必要があります"),
  baseLabel: z.string().optional(),
  compareLabel: z.string().optional(),
  userInstruction: z.string().max(1000).optional(),
});

/**
 * Zodのバリデーション結果を検証し、失敗時はAppErrorとして投げる共通ヘルパー。
 * ルートハンドラ側で `const body = validateOrThrow(Schema, req.body)` の形で使う。
 */
export function validateOrThrow<T>(schema: z.ZodType<T>, data: unknown): T {
  const result = schema.safeParse(data);
  if (!result.success) {
    const firstIssue = result.error.issues[0];
    const message = firstIssue ? `${firstIssue.path.join(".")}: ${firstIssue.message}` : "入力内容が不正です。";
    throw new AppError("VALIDATION_ERROR", message);
  }
  return result.data;
}
