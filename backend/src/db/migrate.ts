/**
 * 起動時に schema.sql を自動適用する。
 * schema.sql は `CREATE TABLE IF NOT EXISTS` ベースで書かれているため、
 * 何度実行しても安全（冪等）。これにより、RenderなどにデプロイしたPostgreSQLが
 * まっさらな状態でも、手動で `psql -f schema.sql` を実行する手間なく
 * 自動的にテーブルが作成される。
 *
 * DB接続に失敗した場合はエラーログを出すが、アプリ自体の起動は継続する
 * （DATABASE_URL未設定でもExcel解析等の一部機能は使えるようにするため）。
 */
import fs from "fs";
import path from "path";
import { pool } from "./client";

export async function runMigrations(): Promise<void> {
  if (!process.env.DATABASE_URL) {
    console.warn("[migrate] DATABASE_URLが未設定のため、マイグレーションをスキップします。");
    return;
  }

  const schemaPath = path.join(__dirname, "schema.sql");
  if (!fs.existsSync(schemaPath)) {
    console.error(`[migrate] schema.sqlが見つかりません: ${schemaPath}`);
    return;
  }

  const schemaSql = fs.readFileSync(schemaPath, "utf-8");

  try {
    await pool.query(schemaSql);
    console.log("[migrate] スキーマの適用が完了しました（既存テーブルはスキップされます）。");
  } catch (err: any) {
    // ALTER TABLE ... ADD CONSTRAINT はIF NOT EXISTSに対応していないため、
    // 2回目以降の起動では「制約が既に存在する」エラーになるのは想定内(無視してよい)
    if (err.code === "42710" /* duplicate_object */) {
      console.log("[migrate] スキーマは既に最新です。");
      return;
    }
    console.error("[migrate] スキーマ適用中にエラーが発生しました:", err.message);
  }
}
