/**
 * ============================================================================
 * rawXlsxPatcher.utils.ts
 * ----------------------------------------------------------------------------
 * xlsxはZIP+XMLの集合体である、という性質を利用し、対象シートのXMLパート
 * （xl/worksheets/sheetN.xml）だけをテキストレベルで書き換え、
 * それ以外の全パート（グラフ・画像・スタイル定義等）はバイト単位でそのまま
 * zipに再格納する。ExcelJSの完全なモデルパース(reconcile)を経由しないため、
 * ExcelJSが理解できない要素（グラフのgraphicFrame等）が存在しても
 * 一切変更されず、確実に元のまま維持される。
 *
 * この設計はREADMEで説明している技術的制約（ExcelJS 4.4.0がグラフ入り
 * ファイルの読み込みでクラッシュする）への根本的な対処である。
 * ============================================================================
 */
import AdmZip from "adm-zip";

function escapeXml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function extractAttr(tag: string, attr: string): string | null {
  const m = new RegExp(`${attr}="([^"]*)"`).exec(tag);
  return m ? m[1] : null;
}

/** xl/workbook.xml + xl/_rels/workbook.xml.rels からシート名→シートXMLパスを解決する */
function resolveSheetPartPath(zip: AdmZip, sheetName: string): string {
  const workbookXml = zip.getEntry("xl/workbook.xml")?.getData().toString("utf-8");
  const relsXml = zip.getEntry("xl/_rels/workbook.xml.rels")?.getData().toString("utf-8");
  if (!workbookXml || !relsXml) {
    throw new Error("MALFORMED_XLSX: workbook.xml または workbook.xml.rels が見つかりません");
  }

  const sheetTags = workbookXml.match(/<sheet\b[^>]*\/>/g) ?? [];
  const targetTag = sheetTags.find((tag) => extractAttr(tag, "name") === sheetName);
  if (!targetTag) {
    throw new Error(`SHEET_NOT_FOUND: シート「${sheetName}」がworkbook.xmlに見つかりません`);
  }
  const rId = extractAttr(targetTag, "r:id");
  if (!rId) throw new Error(`MALFORMED_XLSX: シート「${sheetName}」にr:idがありません`);

  const relTags = relsXml.match(/<Relationship\b[^>]*\/>/g) ?? [];
  const relTag = relTags.find((tag) => extractAttr(tag, "Id") === rId);
  if (!relTag) throw new Error(`MALFORMED_XLSX: リレーションシップ ${rId} が見つかりません`);

  let target = extractAttr(relTag, "Target");
  if (!target) throw new Error(`MALFORMED_XLSX: ${rId} のTargetが見つかりません`);
  if (!target.startsWith("worksheets/")) {
    target = `worksheets/${target.replace(/^\.?\/?/, "").split("/").pop()}`;
  }
  return `xl/${target}`;
}

/** 行内の既存セル(<c r="B4" .../> または <c r="B4" ...>...</c>)を探す */
function findCellTagInRow(rowXml: string, cellRef: string): { fullMatch: string; index: number } | null {
  const re = new RegExp(`<c r="${cellRef}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`);
  const m = re.exec(rowXml);
  if (!m) return null;
  return { fullMatch: m[0], index: m.index };
}

function buildCellXml(originalTag: string | null, cellRef: string, value: string | number): string {
  const styleAttr = originalTag ? extractAttr(originalTag, "s") : null;
  const styleFragment = styleAttr ? ` s="${styleAttr}"` : "";

  if (typeof value === "number") {
    return `<c r="${cellRef}"${styleFragment}><v>${value}</v></c>`;
  }
  return `<c r="${cellRef}"${styleFragment} t="inlineStr"><is><t xml:space="preserve">${escapeXml(
    value
  )}</t></is></c>`;
}

/** 列文字(A,B,...,AA)を列番号順に比較するための数値変換 */
function colLettersOf(cellRef: string): string {
  const m = /^([A-Z]+)(\d+)$/.exec(cellRef);
  return m ? m[1] : "";
}
function colNumberOf(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

/** 行XML内にセルを挿入する（列順を維持するため、正しい位置に挿入する） */
function insertCellIntoRow(rowXml: string, cellXml: string, cellRef: string): string {
  const targetCol = colNumberOf(colLettersOf(cellRef));
  const cellTagRe = /<c r="([A-Z]+\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
  let match: RegExpExecArray | null;
  let insertAt = rowXml.lastIndexOf("</row>");
  if (insertAt === -1) insertAt = rowXml.length;

  while ((match = cellTagRe.exec(rowXml)) !== null) {
    const existingCol = colNumberOf(colLettersOf(match[1]));
    if (existingCol > targetCol) {
      insertAt = match.index;
      break;
    }
  }
  return rowXml.slice(0, insertAt) + cellXml + rowXml.slice(insertAt);
}

/** シートXML内に行が存在しない場合、正しい位置に新規行を追加する */
function insertRow(sheetXml: string, rowNumber: number, cellsXml: string): string {
  const rowRe = /<row r="(\d+)"[^>]*>[\s\S]*?<\/row>/g;
  let match: RegExpExecArray | null;
  let insertAt: number | null = null;

  while ((match = rowRe.exec(sheetXml)) !== null) {
    if (Number(match[1]) > rowNumber) {
      insertAt = match.index;
      break;
    }
  }
  const newRowXml = `<row r="${rowNumber}">${cellsXml}</row>`;

  if (insertAt !== null) {
    return sheetXml.slice(0, insertAt) + newRowXml + sheetXml.slice(insertAt);
  }
  // 既存行が1つもない、または全て対象行より前 → </sheetData>の直前に追加
  const sheetDataCloseIdx = sheetXml.indexOf("</sheetData>");
  if (sheetDataCloseIdx === -1) {
    throw new Error("MALFORMED_XLSX: </sheetData> が見つかりません");
  }
  return sheetXml.slice(0, sheetDataCloseIdx) + newRowXml + sheetXml.slice(sheetDataCloseIdx);
}

export interface CellUpdate {
  cellRef: string; // 例: "B4"
  rowNumber: number;
  value: string | number;
}

/**
 * 指定シートの指定セルだけを直接書き換え、それ以外は一切変更せずに保存する。
 * @param templateFilePath 元のテンプレートファイルパス（変更されない）
 * @param sheetName        対象シート名
 * @param updates          書き換えるセルの一覧
 * @param outputFilePath   出力先パス
 */
export function patchCellsAndSave(params: {
  templateFilePath: string;
  sheetName: string;
  updates: CellUpdate[];
  outputFilePath: string;
}): void {
  const { templateFilePath, sheetName, updates, outputFilePath } = params;
  const zip = new AdmZip(templateFilePath);

  const sheetPartPath = resolveSheetPartPath(zip, sheetName);
  const sheetEntry = zip.getEntry(sheetPartPath);
  if (!sheetEntry) {
    throw new Error(`MALFORMED_XLSX: シートパート ${sheetPartPath} が見つかりません`);
  }
  let sheetXml = sheetEntry.getData().toString("utf-8");

  // 行番号ごとにグルーピングし、行単位で処理する
  const byRow = new Map<number, CellUpdate[]>();
  for (const u of updates) {
    if (!byRow.has(u.rowNumber)) byRow.set(u.rowNumber, []);
    byRow.get(u.rowNumber)!.push(u);
  }

  for (const [rowNumber, cellUpdates] of byRow) {
    const rowRe = new RegExp(`<row r="${rowNumber}"[^>]*>[\\s\\S]*?</row>`);
    const rowMatch = rowRe.exec(sheetXml);

    if (rowMatch) {
      let rowXml = rowMatch[0];
      for (const u of cellUpdates) {
        const existing = findCellTagInRow(rowXml, u.cellRef);
        const newCellXml = buildCellXml(existing?.fullMatch ?? null, u.cellRef, u.value);
        if (existing) {
          rowXml = rowXml.slice(0, existing.index) + newCellXml + rowXml.slice(existing.index + existing.fullMatch.length);
        } else {
          rowXml = insertCellIntoRow(rowXml, newCellXml, u.cellRef);
        }
      }
      sheetXml = sheetXml.slice(0, rowMatch.index) + rowXml + sheetXml.slice(rowMatch.index + rowMatch[0].length);
    } else {
      // 行自体が存在しない（テンプレートの元の行数より多い集計結果を書き込む場合）
      // スタイルは継承できないが、値としては正しく書き込まれる（既知の制限としてREADMEに明記）
      const cellsXml = cellUpdates
        .sort((a, b) => colNumberOf(colLettersOf(a.cellRef)) - colNumberOf(colLettersOf(b.cellRef)))
        .map((u) => buildCellXml(null, u.cellRef, u.value))
        .join("");
      sheetXml = insertRow(sheetXml, rowNumber, cellsXml);
    }
  }

  zip.updateFile(sheetPartPath, Buffer.from(sheetXml, "utf-8"));
  zip.writeZip(outputFilePath);
}
