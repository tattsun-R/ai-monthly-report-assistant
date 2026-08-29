/**
 * Excel関連の共通ユーティリティ。
 * excelParser.service.ts と dataExtraction.service.ts の両方から使われる
 * 「セル値の正規化」「列番号⇄列文字の変換」をここに集約する（DRY）。
 */
import ExcelJS from "exceljs";
import { CellAddress } from "../types/template.types";

export function columnLetter(colNumber: number): string {
  let letter = "";
  let n = colNumber;
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

export function columnLetterToNumber(letter: string): number {
  let result = 0;
  const upper = letter.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result;
}

export function toCellAddress(row: number, col: number): CellAddress {
  return { row, col, a1: `${columnLetter(col)}${row}` };
}

/** セルの生値をシリアライズ可能な形（string|number|null）に正規化する */
export function normalizeCellValue(value: ExcelJS.CellValue): string | number | null {
  if (value === null || value === undefined) return null;
  if (typeof value === "number") return value;
  if (typeof value === "string") return value.trim();
  if (value instanceof Date) return value.toISOString();
  if (typeof value === "object") {
    const v: any = value;
    if ("result" in v) return normalizeCellValue(v.result);
    if ("richText" in v) {
      return v.richText.map((rt: any) => rt.text).join("");
    }
    if ("text" in v) return String(v.text);
  }
  return String(value);
}
