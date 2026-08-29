/**
 * バックエンドAPI呼び出しの共通処理。
 * エラーレスポンス（{ error: { code, message } } 形式）をアプリ全体で統一的に扱う。
 */
export interface ApiError {
  code: string;
  message: string;
}

export function useApi() {
  const config = useRuntimeConfig();

  async function uploadExcelForAnalysis(file: File): Promise<{
    data: any | null;
    error: ApiError | null;
  }> {
    const formData = new FormData();
    formData.append("file", file);

    try {
      const res = await $fetch<{ structure: any }>(
        `${config.public.apiBase}/excel/analyze-structure`,
        {
          method: "POST",
          body: formData,
        }
      );
      return { data: res.structure, error: null };
    } catch (err: any) {
      const apiError: ApiError = err?.data?.error ?? {
        code: "UNKNOWN_ERROR",
        message: "通信エラーが発生しました。バックエンドが起動しているかご確認ください。",
      };
      return { data: null, error: apiError };
    }
  }

  /** AIに項目マッピングを提案させる（Phase2: A-3,4） */
  async function suggestFieldMapping(structure: any): Promise<{
    data: any[] | null;
    error: ApiError | null;
  }> {
    try {
      const res = await $fetch<{ fieldMappings: any[] }>(
        `${config.public.apiBase}/templates/suggest-mapping`,
        {
          method: "POST",
          body: { structure },
        }
      );
      return { data: res.fieldMappings, error: null };
    } catch (err: any) {
      const apiError: ApiError = err?.data?.error ?? {
        code: "UNKNOWN_ERROR",
        message: "AI項目マッピングの取得に失敗しました。",
      };
      return { data: null, error: apiError };
    }
  }

  /** ユーザーが確認・修正した項目マッピングを確定保存する（Phase2: A-5,6） */
  async function saveTemplate(payload: {
    name: string;
    originalFileName: string;
    file: File;
    structure: any;
    fieldMappings: any[];
  }): Promise<{
    data: { templateId: string; definitionId: string; version: number } | null;
    error: ApiError | null;
  }> {
    const formData = new FormData();
    formData.append("name", payload.name);
    formData.append("originalFileName", payload.originalFileName);
    formData.append("file", payload.file);
    formData.append("structure", JSON.stringify(payload.structure));
    formData.append("fieldMappings", JSON.stringify(payload.fieldMappings));

    try {
      const res = await $fetch<{ templateId: string; definitionId: string; version: number }>(
        `${config.public.apiBase}/templates`,
        {
          method: "POST",
          body: formData,
        }
      );
      return { data: res, error: null };
    } catch (err: any) {
      const apiError: ApiError = err?.data?.error ?? {
        code: "UNKNOWN_ERROR",
        message: "テンプレートの保存に失敗しました。",
      };
      return { data: null, error: apiError };
    }
  }

  /** 登録済みテンプレート一覧（Bフロー: 月次報告書生成での選択用） */
  async function listTemplates(): Promise<{ data: any[] | null; error: ApiError | null }> {
    try {
      const res = await $fetch<{ templates: any[] }>(`${config.public.apiBase}/templates`);
      return { data: res.templates, error: null };
    } catch (err: any) {
      const apiError: ApiError = err?.data?.error ?? {
        code: "UNKNOWN_ERROR",
        message: "テンプレート一覧の取得に失敗しました。",
      };
      return { data: null, error: apiError };
    }
  }

  /** 月次報告書生成（Phase3: B全体のオーケストレーション） */
  async function generateReport(payload: {
    templateId: string;
    dataFile: File;
    compareDataFile?: File | null;
    baseLabel?: string;
    compareLabel?: string;
  }): Promise<{ data: any | null; error: ApiError | null }> {
    const formData = new FormData();
    formData.append("templateId", payload.templateId);
    formData.append("dataFile", payload.dataFile);
    if (payload.compareDataFile) formData.append("compareDataFile", payload.compareDataFile);
    if (payload.baseLabel) formData.append("baseLabel", payload.baseLabel);
    if (payload.compareLabel) formData.append("compareLabel", payload.compareLabel);

    try {
      const res = await $fetch<any>(`${config.public.apiBase}/reports/generate`, {
        method: "POST",
        body: formData,
      });
      return { data: res, error: null };
    } catch (err: any) {
      const apiError: ApiError = err?.data?.error ?? {
        code: "UNKNOWN_ERROR",
        message: "月次報告書の生成に失敗しました。",
      };
      return { data: null, error: apiError };
    }
  }

  return { uploadExcelForAnalysis, suggestFieldMapping, saveTemplate, listTemplates, generateReport };
}
