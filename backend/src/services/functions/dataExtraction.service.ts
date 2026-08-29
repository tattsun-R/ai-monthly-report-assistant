/**
 * ============================================================================
 * dataExtraction.service.ts
 * ----------------------------------------------------------------------------
 * 【責任範囲】プログラム側
 * Function Calling設計の `get_data` / `filter_data` の実体。
 * FieldMapping（AIが意味づけし、プログラムが行範囲を確定したもの）に基づき、
 * Excelから実際のデータ値を読み取る。AIはここでは一切関与しない。
 *
 * 戻り値は role をキーとしたレコードの配列。
 * 同一roleが複数列に存在する場合は最後に処理された列の値で上書きされる
 * （MVPの前提: 1テンプレートにつき1roleは基本1列という運用を想定）。
 * ============================================================================
 */
import ExcelJS from "exceljs";
import { FieldMapping } from "../../types/template.types";
import { columnLetterToNumber, normalizeCellValue } from "../../utils/excelCell.utils";
import { getExcelJsSafeReadPath, cleanupSafeReadCopy } from "../../utils/excelSafeReadCopy.utils";
import { AppError } from "../../middleware/errorHandler";

export type DataRow = Record<string, string | number | null>;

/**
 * get_data Function の実体。
 * fieldMappings（同一シート内の複数列を想定）が指すセル範囲から実データを読み取る。
 */
export async function extractDataRows(
  filePath: string,
  fieldMappings: FieldMapping[]
): Promise<DataRow[]> {
  if (fieldMappings.length === 0) return [];

  // 読み取り専用の使い捨てコピーを使う（グラフ入りファイルでのExcelJSクラッシュ回避）
  const safeRead = getExcelJsSafeReadPath(filePath);
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(safeRead.path);

    const sheetName = fieldMappings[0].sheetName;
    const worksheet = workbook.getWorksheet(sheetName);
    if (!worksheet) {
      throw new AppError(
        "VALIDATION_ERROR",
        `指定されたシート「${sheetName}」がExcelファイル内に見つかりません。`
      );
    }

    const startRow = Math.min(...fieldMappings.map((m) => m.dataStartRow));
    const endRow = Math.max(...fieldMappings.map((m) => m.dataEndRow));

    const rows: DataRow[] = [];
    for (let r = startRow; r <= endRow; r++) {
      const row: DataRow = {};
      let hasAnyValue = false;

      for (const mapping of fieldMappings) {
        const colIndex = columnLetterToNumber(mapping.columnLetter);
        const cell = worksheet.getRow(r).getCell(colIndex);
        const value = normalizeCellValue(cell.value);
        row[mapping.role] = value;
        if (value !== null && value !== "") hasAnyValue = true;
      }

      if (hasAnyValue) rows.push(row);
    }

    return rows;
  } finally {
    cleanupSafeReadCopy(safeRead);
  }
}

export type FilterOperator = "eq" | "neq" | "gt" | "gte" | "lt" | "lte" | "contains";

export interface FilterCondition {
  role: string;
  operator: FilterOperator;
  value: string | number;
}

/** filter_data Functionの実体。条件でデータ行を絞り込む */
export function filterRows(rows: DataRow[], condition: FilterCondition): DataRow[] {
  return rows.filter((row) => {
    const target = row[condition.role];
    if (target === null || target === undefined) return false;

    switch (condition.operator) {
      case "eq":
        return target === condition.value;
      case "neq":
        return target !== condition.value;
      case "gt":
        return Number(target) > Number(condition.value);
      case "gte":
        return Number(target) >= Number(condition.value);
      case "lt":
        return Number(target) < Number(condition.value);
      case "lte":
        return Number(target) <= Number(condition.value);
      case "contains":
        return String(target).includes(String(condition.value));
      default:
        return true;
    }
  });
}
