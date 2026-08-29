/**
 * ============================================================================
 * template.repository.ts
 * ----------------------------------------------------------------------------
 * Templates / TemplateDefinitions テーブルへのアクセスを集約する。
 * ルート層(routes)やAIサービスがSQLを直接書かないようにするための層。
 * ============================================================================
 */
import { pool } from "./client";
import { FieldMapping } from "../types/template.types";

export interface TemplateRow {
  id: string;
  name: string;
  original_filename: string;
  current_definition_id: string | null;
  created_at: string;
  updated_at: string;
}

export interface TemplateDefinitionRow {
  id: string;
  template_id: string;
  version: number;
  fields_json: FieldMapping[];
  ai_model: string | null;
  confirmed_by_user: boolean;
  created_at: string;
}

export async function createTemplate(params: {
  name: string;
  originalFileName: string;
  createdBy?: string;
}): Promise<TemplateRow> {
  const { rows } = await pool.query<TemplateRow>(
    `INSERT INTO templates (name, original_filename, created_by)
     VALUES ($1, $2, $3)
     RETURNING *`,
    [params.name, params.originalFileName, params.createdBy ?? null]
  );
  return rows[0];
}

export async function createTemplateDefinition(params: {
  templateId: string;
  fieldMappings: FieldMapping[];
  rawStructureJson: unknown;
  aiModel?: string;
  confirmedByUser: boolean;
}): Promise<TemplateDefinitionRow> {
  // 既存バージョンの最大値+1を採番（同一テンプレートへの再編集・様式変更に対応）
  const { rows: versionRows } = await pool.query<{ next_version: number }>(
    `SELECT COALESCE(MAX(version), 0) + 1 AS next_version
     FROM template_definitions WHERE template_id = $1`,
    [params.templateId]
  );
  const nextVersion = versionRows[0].next_version;

  const { rows } = await pool.query<TemplateDefinitionRow>(
    `INSERT INTO template_definitions
       (template_id, version, fields_json, raw_structure_json, ai_model, confirmed_by_user)
     VALUES ($1, $2, $3, $4, $5, $6)
     RETURNING *`,
    [
      params.templateId,
      nextVersion,
      JSON.stringify(params.fieldMappings),
      JSON.stringify(params.rawStructureJson),
      params.aiModel ?? null,
      params.confirmedByUser,
    ]
  );

  // 確定済みの場合のみ、テンプレートの「現在の定義」として紐付ける
  if (params.confirmedByUser) {
    await pool.query(
      `UPDATE templates SET current_definition_id = $1, updated_at = now() WHERE id = $2`,
      [rows[0].id, params.templateId]
    );
  }

  return rows[0];
}

export async function getTemplateWithDefinition(templateId: string): Promise<{
  template: TemplateRow;
  definition: TemplateDefinitionRow | null;
} | null> {
  const { rows: templateRows } = await pool.query<TemplateRow>(
    `SELECT * FROM templates WHERE id = $1`,
    [templateId]
  );
  if (templateRows.length === 0) return null;
  const template = templateRows[0];

  if (!template.current_definition_id) {
    return { template, definition: null };
  }

  const { rows: defRows } = await pool.query<TemplateDefinitionRow>(
    `SELECT * FROM template_definitions WHERE id = $1`,
    [template.current_definition_id]
  );
  return { template, definition: defRows[0] ?? null };
}

export async function listTemplates(): Promise<TemplateRow[]> {
  const { rows } = await pool.query<TemplateRow>(
    `SELECT * FROM templates ORDER BY created_at DESC`
  );
  return rows;
}

// ---- ProcessingHistory ----

export interface ProcessingHistoryRow {
  id: string;
  template_id: string | null;
  status: string;
  error_code: string | null;
  error_message: string | null;
  started_at: string;
  completed_at: string | null;
}

export async function createProcessingHistory(params: {
  templateId: string;
  templateDefinitionId: string;
  inputFileName: string;
  userInstruction?: string;
}): Promise<ProcessingHistoryRow> {
  const { rows } = await pool.query<ProcessingHistoryRow>(
    `INSERT INTO processing_history
       (template_id, template_definition_id, input_filename, user_instruction, status)
     VALUES ($1, $2, $3, $4, 'pending')
     RETURNING *`,
    [params.templateId, params.templateDefinitionId, params.inputFileName, params.userInstruction ?? null]
  );
  return rows[0];
}

export async function completeProcessingHistory(params: {
  id: string;
  status: "completed" | "failed";
  outputFileName?: string;
  errorCode?: string;
  errorMessage?: string;
  aiTokensUsed?: number;
  aggregationSummary?: unknown;
}): Promise<void> {
  await pool.query(
    `UPDATE processing_history
     SET status = $2, output_filename = $3, error_code = $4, error_message = $5,
         ai_tokens_used = $6, aggregation_summary_json = $7, completed_at = now()
     WHERE id = $1`,
    [
      params.id,
      params.status,
      params.outputFileName ?? null,
      params.errorCode ?? null,
      params.errorMessage ?? null,
      params.aiTokensUsed ?? null,
      params.aggregationSummary ? JSON.stringify(params.aggregationSummary) : null,
    ]
  );
}

export async function getProcessingHistoryById(id: string): Promise<ProcessingHistoryRow | null> {
  const { rows } = await pool.query<ProcessingHistoryRow>(
    `SELECT * FROM processing_history WHERE id = $1`,
    [id]
  );
  return rows[0] ?? null;
}
