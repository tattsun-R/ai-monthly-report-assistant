/**
 * ============================================================================
 * excelWriter.service.ts
 * ----------------------------------------------------------------------------
 * 【責任範囲】プログラム側 ── AIは一切関与しない
 * Function Calling設計の `update_excel` の実体。
 *
 * 設計方針（実装プロンプト「プログラムが元のレイアウト・書式・グラフを
 * 維持したままExcelに反映」に対応）:
 *   - ExcelJSではなく rawXlsxPatcher.utils.ts を用いて、対象シートXMLの
 *     セル部分だけをテキストレベルで書き換える。
 *   - グラフ・画像・スタイル定義など、それ以外の全パートはバイト単位で
 *     一切変更せずzipに再格納するため、100%維持される。
 *   - なぜExcelJSを使わないか: ExcelJS 4.4.0は画像を含まずグラフのみで
 *     構成されるdrawingパートを解析できず、読み込み時にクラッシュすることを
 *     実機で確認したため（test/excelWriter.test.ts 参照）。
 * ============================================================================
 */
import ExcelJS from "exceljs";
import { FieldMapping } from "../../types/template.types";
import { AppError } from "../../middleware/errorHandler";
import { patchCellsAndSave, CellUpdate } from "../../utils/rawXlsxPatcher.utils";
import { columnLetterToNumber, normalizeCellValue } from "../../utils/excelCell.utils";
import { getExcelJsSafeReadPath, cleanupSafeReadCopy } from "../../utils/excelSafeReadCopy.utils";

export interface WriteRow {
  [role: string]: string | number | null;
}

/** 実績データが存在しない部門行の数値セルに書き込む表記（0との誤認を避けるため明示する） */
const NOT_APPLICABLE_LABEL = "対象外";

/**
 * テンプレートの既存表記から「合計行」を機械的に判定するためのキーワード。
 * 完全一致のみで判定する（部門名等の部分一致による誤検出を避けるため）。
 */
const TOTAL_ROW_LABELS = ["合計", "総合計", "総計", "小計", "grand total", "total", "subtotal"];

function isTotalRowLabel(label: string): boolean {
  const normalized = label.trim().toLowerCase();
  return normalized.length > 0 && TOTAL_ROW_LABELS.some((kw) => kw.toLowerCase() === normalized);
}

/**
 * グルーピング列（部門名など）の既存ラベルを行番号付きで読み取る。
 * 「合計行」の位置や「テンプレートに存在する部門一覧」を機械的に把握するための read-before-write。
 * ExcelJSでの読み取りはグラフ入りファイルでクラッシュするため、既存の安全コピー経由で行う。
 */
async function readColumnLabels(
  templateFilePath: string,
  sheetName: string,
  columnLetter: string,
  startRow: number,
  endRow: number
): Promise<Map<number, string>> {
  const safeRead = getExcelJsSafeReadPath(templateFilePath);
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(safeRead.path);
    const worksheet = workbook.getWorksheet(sheetName);
    const labels = new Map<number, string>();
    if (!worksheet) return labels;

    const colIndex = columnLetterToNumber(columnLetter);
    for (let r = startRow; r <= endRow; r++) {
      const value = normalizeCellValue(worksheet.getRow(r).getCell(colIndex).value);
      if (typeof value === "string" && value.trim() !== "") {
        labels.set(r, value.trim());
      }
    }
    return labels;
  } finally {
    cleanupSafeReadCopy(safeRead);
  }
}

export interface WriteAggregatedResult {
  writtenRows: number;
  sheetName: string;
  /** 合計行を機械的に検出し、実際に書き込んだ部門行の値から再計算できたか */
  totalRowUpdated: boolean;
  /** テンプレートには存在するが、今回の実績データに登場しなかったため「対象外」と明記した部門 */
  notApplicableDepartments: string[];
  /** 今回の実績データに存在するが、テンプレート側に対応する行が見つからず書き込めなかったグループ */
  unmatchedDataGroups: string[];
}

/**
 * update_excel Functionの実体。
 * @param templateFilePath 元のテンプレートファイル（登録時に保存したバイト列）
 * @param fieldMappings    テンプレート側の項目マッピング（＝書き込み先セル位置の定義）
 * @param groupRows        集計済みの行データ（1グループ=1行。department等でグルーピング済み）
 * @param groupByRole      groupRowsのグルーピングに使ったrole（例: "department"）。未指定（全体集計のみ）の場合は
 *                         部門ラベルでの突き合わせを行わず、従来通り先頭行から順に書き込む。
 * @param outputFilePath   出力先パス
 */
export async function writeAggregatedDataToTemplate(params: {
  templateFilePath: string;
  fieldMappings: FieldMapping[];
  groupRows: WriteRow[];
  groupByRole?: string;
  outputFilePath: string;
}): Promise<WriteAggregatedResult> {
  const { templateFilePath, fieldMappings, groupRows, groupByRole, outputFilePath } = params;

  if (fieldMappings.length === 0) {
    throw new AppError("VALIDATION_ERROR", "書き込み先のfieldMappingsが空です。");
  }

  const sheetName = fieldMappings[0].sheetName;
  const startRow = Math.min(...fieldMappings.map((m) => m.dataStartRow));
  const endRow = Math.max(...fieldMappings.map((m) => m.dataEndRow));
  const groupByMapping = groupByRole ? fieldMappings.find((m) => m.role === groupByRole) : undefined;

  // グルーピング列が無い(全体集計のみ)場合は、部門単位の突き合わせが不要なため従来通りの単純な書き込みに留める
  if (!groupByRole || !groupByMapping) {
    const updates: CellUpdate[] = [];
    groupRows.forEach((row, index) => {
      const rowNumber = startRow + index;
      for (const mapping of fieldMappings) {
        const value = row[mapping.role];
        if (value === undefined || value === null) continue;
        updates.push({ cellRef: `${mapping.columnLetter}${rowNumber}`, rowNumber, value });
      }
    });
    patchCellsAndSave({ templateFilePath, sheetName, updates, outputFilePath });
    return {
      writtenRows: groupRows.length,
      sheetName,
      totalRowUpdated: false,
      notApplicableDepartments: [],
      unmatchedDataGroups: [],
    };
  }

  // 実際に集計結果として登場するrole（=数値を書き込むべき列）のみを対象にする
  const numericFieldMappings = fieldMappings.filter(
    (m) => m.role !== groupByRole && groupRows.some((row) => row[m.role] !== undefined)
  );

  // 1. テンプレート側の既存ラベルを読み取り、「合計行」と「部門行」を機械的に判別する
  const existingLabels = await readColumnLabels(
    templateFilePath,
    sheetName,
    groupByMapping.columnLetter,
    startRow,
    endRow
  );

  let totalRowNumber: number | undefined;
  const departmentRowByLabel = new Map<string, number>();
  for (const [rowNumber, label] of existingLabels) {
    if (isTotalRowLabel(label)) {
      if (totalRowNumber !== undefined) {
        console.error(
          `[writeAggregatedDataToTemplate] 合計行の候補が複数見つかりました(${totalRowNumber}行目, ${rowNumber}行目)。${totalRowNumber}行目のみ更新します。`
        );
        continue;
      }
      totalRowNumber = rowNumber;
      continue;
    }
    departmentRowByLabel.set(label, rowNumber);
  }

  // 2. 今回の実績データを、ラベル一致でテンプレートの行に突き合わせて書き込む
  const updates: CellUpdate[] = [];
  const matchedRowNumbers = new Set<number>();
  const unmatchedDataGroups: string[] = [];

  for (const row of groupRows) {
    const groupKey = String(row[groupByRole] ?? "");
    const rowNumber = departmentRowByLabel.get(groupKey);
    if (rowNumber === undefined) {
      unmatchedDataGroups.push(groupKey);
      console.error(
        `[writeAggregatedDataToTemplate] 実績データのグループ「${groupKey}」に対応するテンプレート行が見つかりません。書き込みをスキップします。`
      );
      continue;
    }
    matchedRowNumbers.add(rowNumber);
    for (const mapping of numericFieldMappings) {
      const value = row[mapping.role];
      if (value === undefined || value === null) continue;
      updates.push({ cellRef: `${mapping.columnLetter}${rowNumber}`, rowNumber, value });
    }
  }

  // 3. テンプレートにはあるが今回の実績データに登場しなかった部門行 → 「対象外」と明記する（0と誤認させない）
  const notApplicableDepartments: string[] = [];
  for (const [label, rowNumber] of departmentRowByLabel) {
    if (matchedRowNumbers.has(rowNumber)) continue;
    notApplicableDepartments.push(label);
    for (const mapping of numericFieldMappings) {
      updates.push({ cellRef: `${mapping.columnLetter}${rowNumber}`, rowNumber, value: NOT_APPLICABLE_LABEL });
    }
  }

  // 4. 合計行: テンプレートの固定値ではなく、実際に書き込んだ部門行の値から都度再計算する
  //    （「対象外」とした行は合計に含めない）
  let totalRowUpdated = false;
  if (totalRowNumber !== undefined) {
    const rowNum = totalRowNumber;
    for (const mapping of numericFieldMappings) {
      const sum = groupRows.reduce((acc, row) => {
        const groupKey = String(row[groupByRole] ?? "");
        if (!matchedRowNumbers.has(departmentRowByLabel.get(groupKey) ?? -1)) return acc;
        const value = row[mapping.role];
        return typeof value === "number" ? acc + value : acc;
      }, 0);
      updates.push({ cellRef: `${mapping.columnLetter}${rowNum}`, rowNumber: rowNum, value: sum });
    }
    totalRowUpdated = true;
  }

  patchCellsAndSave({ templateFilePath, sheetName, updates, outputFilePath });

  return {
    writtenRows: matchedRowNumbers.size,
    sheetName,
    totalRowUpdated,
    notApplicableDepartments,
    unmatchedDataGroups,
  };
}
