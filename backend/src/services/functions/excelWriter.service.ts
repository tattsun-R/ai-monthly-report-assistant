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
import { FieldMapping } from "../../types/template.types";
import { AppError } from "../../middleware/errorHandler";
import { patchCellsAndSave, CellUpdate } from "../../utils/rawXlsxPatcher.utils";

export interface WriteRow {
  [role: string]: string | number | null;
}

/**
 * update_excel Functionの実体。
 * @param templateFilePath 元のテンプレートファイル（登録時に保存したバイト列）
 * @param fieldMappings    テンプレート側の項目マッピング（＝書き込み先セル位置の定義）
 * @param groupRows        集計済みの行データ（1グループ=1行。department等でグルーピング済み）
 * @param outputFilePath   出力先パス
 */
export async function writeAggregatedDataToTemplate(params: {
  templateFilePath: string;
  fieldMappings: FieldMapping[];
  groupRows: WriteRow[];
  outputFilePath: string;
}): Promise<{ writtenRows: number; sheetName: string }> {
  const { templateFilePath, fieldMappings, groupRows, outputFilePath } = params;

  if (fieldMappings.length === 0) {
    throw new AppError("VALIDATION_ERROR", "書き込み先のfieldMappingsが空です。");
  }

  const sheetName = fieldMappings[0].sheetName;
  const startRow = Math.min(...fieldMappings.map((m) => m.dataStartRow));

  const updates: CellUpdate[] = [];
  groupRows.forEach((row, index) => {
    const rowNumber = startRow + index;
    for (const mapping of fieldMappings) {
      const value = row[mapping.role];
      if (value === undefined || value === null) continue; // 対応する値が無いセルには触れない(=書式・既存値を維持)

      updates.push({
        cellRef: `${mapping.columnLetter}${rowNumber}`,
        rowNumber,
        value,
      });
    }
  });

  patchCellsAndSave({
    templateFilePath,
    sheetName,
    updates,
    outputFilePath,
  });

  return { writtenRows: groupRows.length, sheetName };
}
