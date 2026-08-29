import fs from "fs";
import path from "path";

const REPORT_OUTPUT_DIR = path.join(__dirname, "..", "..", "report-output");

if (!fs.existsSync(REPORT_OUTPUT_DIR)) {
  fs.mkdirSync(REPORT_OUTPUT_DIR, { recursive: true });
}

export function reportOutputPathFor(processingHistoryId: string): string {
  return path.join(REPORT_OUTPUT_DIR, `${processingHistoryId}.xlsx`);
}
