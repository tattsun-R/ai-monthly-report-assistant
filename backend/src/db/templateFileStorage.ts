/**
 * ============================================================================
 * templateFileStorage.ts
 * ----------------------------------------------------------------------------
 * テンプレートの「原本ファイル」を永続化するストレージ層。
 *
 * 【設計判断】バイナリはPostgreSQLではなくファイルシステムに保存する。
 * 理由: Postgresにバイナリ(bytea)を直接持たせると、バックアップ肥大化・
 * レプリケーション負荷・pg_dump時間増大などの運用コストが大きい。
 * DBには「メタ情報 + 参照」だけを持たせ、実体はファイルストレージ
 * （MVPではローカルディスク、本番ではS3等のオブジェクトストレージに
 * 差し替え可能）に置くのは一般的なプラクティスである。
 * このモジュールを薄いインターフェースとして切り出すことで、
 * 将来的な差し替えを容易にしている。
 * ============================================================================
 */
import fs from "fs";
import path from "path";

const TEMPLATE_FILES_DIR = path.join(__dirname, "..", "..", "template-files");

if (!fs.existsSync(TEMPLATE_FILES_DIR)) {
  fs.mkdirSync(TEMPLATE_FILES_DIR, { recursive: true });
}

export function templateFilePathFor(templateId: string): string {
  return path.join(TEMPLATE_FILES_DIR, `${templateId}.xlsx`);
}

export async function saveTemplateFile(templateId: string, sourceTmpPath: string): Promise<void> {
  await fs.promises.copyFile(sourceTmpPath, templateFilePathFor(templateId));
}

export function templateFileExists(templateId: string): boolean {
  return fs.existsSync(templateFilePathFor(templateId));
}
