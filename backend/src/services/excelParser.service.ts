/**
 * ============================================================================
 * excelParser.service.ts
 * ----------------------------------------------------------------------------
 * 【責任範囲】プログラム側（要件定義「最重要設計原則」より）
 *   - Excelファイルを読み込み、構造（セル位置・結合セル・表構造・ヘッダー候補）
 *     を"機械的に"抽出する。
 *   - ここでは一切の意味解釈（「この列は売上だ」等）を行わない。
 *     意味解釈は ai.service.ts の責任範囲であり、本ファイルはその入力となる
 *     客観的事実（ExcelStructure）を生成するだけに徹する。
 *
 * これにより Function Calling設計の `analyze_excel` Function の実体となる。
 * ============================================================================
 */

import ExcelJS from "exceljs";
import {
  ExcelStructure,
  SheetStructure,
  MergedCellInfo,
  HeaderCandidateRow,
  ColumnSample,
} from "../types/template.types";
import { columnLetter, toCellAddress, normalizeCellValue } from "../utils/excelCell.utils";
import { getExcelJsSafeReadPath, cleanupSafeReadCopy } from "../utils/excelSafeReadCopy.utils";

const MAX_HEADER_SCAN_ROWS = 10; // 先頭何行までをヘッダー候補として走査するか
const MAX_SAMPLE_VALUES = 5; // 列ごとに保持するサンプル値の件数
// ヘッダー候補行とみなす文字列セル比率の閾値。
// 0.5だと「2列構成で文字列1+数値1」のデータ行(比率0.5)を誤ってヘッダーと判定してしまうため、
// 実務のヘッダー行はほぼ全セルが文字列であることを踏まえ0.8に設定している
// （test/parser.test.ts, test/excelWriter.test.ts のE2E検証で確認済み）。
const STRING_RATIO_THRESHOLD = 0.8;

/** 結合セルの一覧を抽出する */
function extractMergedCells(worksheet: ExcelJS.Worksheet): MergedCellInfo[] {
  const merges: MergedCellInfo[] = [];
  // ExcelJSは worksheet.model.merges に "A1:D1" 形式の文字列配列を持つ
  const model = worksheet.model as any;
  const mergeRanges: string[] = model?.merges ?? [];

  for (const range of mergeRanges) {
    const [startA1] = range.split(":");
    const cell = worksheet.getCell(startA1);
    // 型定義上 cell.row/cell.col は string になっているが、実行時は number。
    // fullAddress.row/col は型・実行時ともに number で一致するため、こちらを利用する。
    merges.push({
      range,
      topLeft: toCellAddress(cell.fullAddress.row, cell.fullAddress.col),
      value: normalizeCellValue(cell.value),
    });
  }
  return merges;
}

/** 先頭N行を走査し、文字列セル比率が閾値を超える行をヘッダー候補として抽出 */
function extractHeaderCandidates(
  worksheet: ExcelJS.Worksheet,
  columnCount: number
): HeaderCandidateRow[] {
  const candidates: HeaderCandidateRow[] = [];
  const scanRows = Math.min(MAX_HEADER_SCAN_ROWS, worksheet.rowCount);

  for (let r = 1; r <= scanRows; r++) {
    const row = worksheet.getRow(r);
    const cells: { col: number; a1: string; value: string }[] = [];
    let stringCount = 0;
    let nonEmptyCount = 0;

    for (let c = 1; c <= columnCount; c++) {
      const cell = row.getCell(c);
      const normalized = normalizeCellValue(cell.value);
      if (normalized === null || normalized === "") continue;
      nonEmptyCount++;
      if (typeof normalized === "string") {
        stringCount++;
        cells.push({ col: c, a1: toCellAddress(r, c).a1, value: normalized });
      }
    }

    if (nonEmptyCount === 0) continue;
    const stringRatio = stringCount / nonEmptyCount;
    if (stringRatio >= STRING_RATIO_THRESHOLD && cells.length > 0) {
      candidates.push({ rowIndex: r, cells, stringRatio });
    }
  }
  return candidates;
}

/** データ本体の行範囲を推定する（最後のヘッダー候補行の次から、最終行まで） */
function estimateDataRange(
  worksheet: ExcelJS.Worksheet,
  headerCandidates: HeaderCandidateRow[]
): { startRow: number; endRow: number } | null {
  if (worksheet.rowCount === 0) return null;

  const lastHeaderRow =
    headerCandidates.length > 0
      ? headerCandidates[headerCandidates.length - 1].rowIndex
      : 0;
  const startRow = lastHeaderRow + 1;

  // 末尾から遡り、実際に値が入っている最終行を探す
  let endRow = startRow;
  for (let r = worksheet.rowCount; r >= startRow; r--) {
    const row = worksheet.getRow(r);
    let hasValue = false;
    row.eachCell({ includeEmpty: false }, () => {
      hasValue = true;
    });
    if (hasValue) {
      endRow = r;
      break;
    }
  }

  if (endRow < startRow) return null;
  return { startRow, endRow };
}

/** 列ごとにヘッダー候補文言とサンプル値・推定型を集計する */
function extractColumnSamples(
  worksheet: ExcelJS.Worksheet,
  columnCount: number,
  headerCandidates: HeaderCandidateRow[],
  dataRange: { startRow: number; endRow: number } | null
): ColumnSample[] {
  const columns: ColumnSample[] = [];
  const lastHeaderRow =
    headerCandidates.length > 0
      ? headerCandidates[headerCandidates.length - 1]
      : null;

  for (let c = 1; c <= columnCount; c++) {
    const headerGuess =
      lastHeaderRow?.cells.find((cell) => cell.col === c)?.value ?? null;

    const sampleValues: (string | number | null)[] = [];
    const typeCounts = { number: 0, string: 0, date: 0 };
    let sampledRows = 0;

    if (dataRange) {
      for (
        let r = dataRange.startRow;
        r <= dataRange.endRow && sampledRows < MAX_SAMPLE_VALUES + 20;
        r++
      ) {
        const cell = worksheet.getRow(r).getCell(c);
        const value = normalizeCellValue(cell.value);
        if (value === null || value === "") continue;
        sampledRows++;
        if (sampleValues.length < MAX_SAMPLE_VALUES) sampleValues.push(value);

        if (typeof value === "number") typeCounts.number++;
        else if (
          typeof value === "string" &&
          /^\d{4}-\d{2}-\d{2}T/.test(value)
        )
          typeCounts.date++;
        else typeCounts.string++;
      }
    }

    let inferredType: ColumnSample["inferredType"] = "empty";
    if (sampledRows > 0) {
      const dominant = Object.entries(typeCounts).sort((a, b) => b[1] - a[1])[0];
      const dominantRatio = dominant[1] / sampledRows;
      inferredType =
        dominantRatio >= 0.8 ? (dominant[0] as any) : "mixed";
    }

    columns.push({
      col: c,
      columnLetter: columnLetter(c),
      headerGuess,
      sampleValues,
      inferredType,
    });
  }

  return columns;
}

function analyzeSheet(worksheet: ExcelJS.Worksheet): SheetStructure {
  const columnCount = worksheet.columnCount || worksheet.actualColumnCount || 0;
  const rowCount = worksheet.rowCount || worksheet.actualRowCount || 0;

  const mergedCells = extractMergedCells(worksheet);
  const headerCandidates = extractHeaderCandidates(worksheet, columnCount);
  const estimatedDataRange = estimateDataRange(worksheet, headerCandidates);
  const columns = extractColumnSamples(
    worksheet,
    columnCount,
    headerCandidates,
    estimatedDataRange
  );

  return {
    sheetName: worksheet.name,
    rowCount,
    columnCount,
    usedRange: `A1:${columnLetter(columnCount)}${rowCount}`,
    mergedCells,
    headerCandidates,
    columns,
    estimatedDataRange,
  };
}

/**
 * Excelファイルを読み込み、構造情報(ExcelStructure)を抽出する。
 * Function Calling設計における `analyze_excel` Functionの実体。
 */
export async function analyzeExcelStructure(
  filePath: string,
  originalFileName: string
): Promise<ExcelStructure> {
  // ExcelJSはグラフのみで構成されるdrawingパートを解析できずクラッシュするため、
  // 読み取り専用の使い捨てコピー（グラフ部分のみ空に置換）を用いる。
  // 元ファイルは一切変更されない（詳細: excelSafeReadCopy.utils.ts）。
  const safeRead = getExcelJsSafeReadPath(filePath);
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(safeRead.path);

    if (workbook.worksheets.length === 0) {
      throw new Error("EMPTY_WORKBOOK: シートが1つも存在しません");
    }

    const sheets: SheetStructure[] = workbook.worksheets.map(analyzeSheet);

    return {
      fileName: originalFileName,
      sheets,
      analyzedAt: new Date().toISOString(),
    };
  } finally {
    cleanupSafeReadCopy(safeRead);
  }
}
