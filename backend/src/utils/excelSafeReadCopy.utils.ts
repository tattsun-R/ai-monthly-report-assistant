/**
 * ============================================================================
 * excelSafeReadCopy.utils.ts
 * ----------------------------------------------------------------------------
 * 【既知の問題】ExcelJS 4.4.0 は、画像を含まずグラフ(graphicFrame)のみで構成される
 * 描画(drawing)パートを解析できず、`workbook.xlsx.readFile()` の時点で例外を投げる。
 *   再現: model.drawings[name] が undefined のまま `.anchors` にアクセスし例外。
 *   検証: /mnt上のテスト (test/excelWriter.test.ts) で実際にクラッシュを再現済み。
 *
 * 【対処方針】
 *   - 「構造解析・データ読み取り」目的でのみ、chart系drawingパートを空に置き換えた
 *     "使い捨てコピー" を一時的に作成し、それをExcelJSに読ませる。
 *   - 元のファイルは絶対に変更しない（このコピーは書き込み・保存には使用しない）。
 *   - 実際の値の書き込み・ファイル生成は excelWriter.service.ts が
 *     ExcelJSを経由しない生XML直接パッチ方式で行うため、グラフは100%維持される。
 * ============================================================================
 */
import AdmZip from "adm-zip";
import fs from "fs";
import os from "os";
import path from "path";
import crypto from "crypto";

const EMPTY_DRAWING_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>';

/**
 * ExcelJSが解析できない「グラフのみのdrawingパート」を検出し、
 * 該当する場合のみ一時ファイルを作成してそのパスを返す。
 * 問題がなければ元のパスをそのまま返す（不要なコピーを作らない）。
 */
export function getExcelJsSafeReadPath(originalFilePath: string): {
  path: string;
  isTemporary: boolean;
} {
  const zip = new AdmZip(originalFilePath);
  const drawingEntries = zip
    .getEntries()
    .filter((e) => /^xl\/drawings\/drawing\d+\.xml$/.test(e.entryName));

  const problematicEntries = drawingEntries.filter((entry) => {
    const xml = entry.getData().toString("utf-8");
    // 画像(<xdr:pic)を含まず、グラフ(graphicFrame)のみで構成される場合にクラッシュする
    return xml.includes("graphicFrame") && !xml.includes(":pic>") && !xml.includes(":pic ");
  });

  if (problematicEntries.length === 0) {
    return { path: originalFilePath, isTemporary: false };
  }

  for (const entry of problematicEntries) {
    zip.updateFile(entry.entryName, Buffer.from(EMPTY_DRAWING_XML, "utf-8"));
  }

  const hash = crypto.createHash("md5").update(originalFilePath).digest("hex").slice(0, 8);
  const tmpPath = path.join(os.tmpdir(), `exceljs-safe-read-${hash}-${Date.now()}.xlsx`);
  zip.writeZip(tmpPath);

  return { path: tmpPath, isTemporary: true };
}

export function cleanupSafeReadCopy(result: { path: string; isTemporary: boolean }): void {
  if (result.isTemporary && fs.existsSync(result.path)) {
    fs.unlink(result.path, () => {});
  }
}
