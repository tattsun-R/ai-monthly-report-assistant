import { Pool } from "pg";

/**
 * DB接続プール。DATABASE_URL未設定時はアプリ起動は許可しつつ、
 * DB利用時にわかりやすいエラーを出す（ローカルでExcel解析だけ試したい場合に配慮）。
 */
export const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
});

pool.on("error", (err) => {
  console.error("[DB] 予期しないプールエラー:", err.message);
});

export async function checkDbConnection(): Promise<boolean> {
  if (!process.env.DATABASE_URL) return false;
  try {
    await pool.query("SELECT 1");
    return true;
  } catch {
    return false;
  }
}
