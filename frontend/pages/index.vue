<template>
  <div>
    <section class="card">
      <h2>1. Excelテンプレートをアップロード</h2>
      <p class="hint">
        既存の月次報告書テンプレート(.xlsx)をアップロードすると、シート構造・結合セル・ヘッダー候補列を
        自動抽出します（この段階ではAIによる意味解析は行わず、プログラムによる事実抽出のみです）。
      </p>

      <label
        class="dropzone"
        :class="{ dragging: isDragging, disabled: isLoading }"
        @dragover.prevent="isDragging = true"
        @dragleave.prevent="isDragging = false"
        @drop.prevent="onDrop"
      >
        <input
          type="file"
          accept=".xlsx"
          class="file-input"
          :disabled="isLoading"
          @change="onFileSelected"
        />
        <span v-if="!isLoading">
          クリックまたはドラッグ＆ドロップで .xlsx ファイルを選択
        </span>
        <span v-else>解析中...</span>
      </label>

      <p v-if="selectedFile" class="filename">選択中: {{ selectedFile.name }}</p>

      <div v-if="apiError" class="error-box">
        <strong>{{ apiError.code }}</strong>
        <p>{{ apiError.message }}</p>
      </div>
    </section>

    <section v-if="structure" class="card">
      <h2>2. 解析結果（プログラムが抽出した客観的事実）</h2>
      <p class="hint">
        ここで表示されるのは機械的に抽出された構造情報です。「この列は売上金額である」といった意味づけは
        Phase2で実装するAI項目マッピング機能で行います（本画面はPhase1の動作確認範囲です）。
      </p>

      <div v-for="sheet in structure.sheets" :key="sheet.sheetName" class="sheet-block">
        <h3>シート: {{ sheet.sheetName }}</h3>
        <div class="meta-grid">
          <div><span class="label">サイズ</span>{{ sheet.rowCount }}行 × {{ sheet.columnCount }}列</div>
          <div><span class="label">使用範囲</span>{{ sheet.usedRange }}</div>
          <div><span class="label">結合セル数</span>{{ sheet.mergedCells.length }}</div>
          <div>
            <span class="label">推定データ範囲</span>
            <template v-if="sheet.estimatedDataRange">
              {{ sheet.estimatedDataRange.startRow }}行目〜{{ sheet.estimatedDataRange.endRow }}行目
            </template>
            <template v-else>検出できず</template>
          </div>
        </div>

        <h4>ヘッダー候補行</h4>
        <ul class="header-candidates">
          <li v-for="h in sheet.headerCandidates" :key="h.rowIndex">
            {{ h.rowIndex }}行目（文字列比率 {{ Math.round(h.stringRatio * 100) }}%）:
            {{ h.cells.map((c) => c.value).join(" / ") }}
          </li>
        </ul>

        <h4>列ごとの推定内容</h4>
        <table class="columns-table">
          <thead>
            <tr>
              <th>列</th>
              <th>ヘッダー推定文言</th>
              <th>型推定</th>
              <th>サンプル値</th>
            </tr>
          </thead>
          <tbody>
            <tr v-for="col in sheet.columns" :key="col.col">
              <td>{{ col.columnLetter }}</td>
              <td>{{ col.headerGuess ?? "-" }}</td>
              <td>{{ col.inferredType }}</td>
              <td>{{ col.sampleValues.join(", ") }}</td>
            </tr>
          </tbody>
        </table>
      </div>

      <div class="next-phase-note">
        次のステップ: 下のボタンからAIに各列の意味（部門・売上金額など）を推定させ、
        内容を確認・修正してから確定保存できます。
      </div>

      <button class="primary-btn" :disabled="isSuggesting" @click="onSuggestMapping">
        {{ isSuggesting ? "AIが解析中..." : "AIに項目マッピングを提案させる" }}
      </button>

      <div v-if="mappingError" class="error-box">
        <strong>{{ mappingError.code }}</strong>
        <p>{{ mappingError.message }}</p>
      </div>
    </section>

    <section v-if="fieldMappings" class="card">
      <h2>3. AI提案の確認・修正（テンプレート初回登録フロー ステップ5）</h2>
      <p class="hint">
        AIは各列の「意味」だけを提案しています。行範囲（データがどこからどこまでか）は
        プログラムが構造解析した結果がそのまま使われており、AIの推定対象にはなっていません。
        内容を確認し、必要であれば役割やラベルを修正してから保存してください。
      </p>

      <table class="columns-table mapping-table">
        <thead>
          <tr>
            <th>シート</th>
            <th>列</th>
            <th>ラベル</th>
            <th>役割（AI推定）</th>
            <th>確信度</th>
            <th>AIの判断根拠</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="(m, idx) in fieldMappings" :key="m.fieldId ?? idx">
            <td>{{ m.sheetName }}</td>
            <td>{{ m.columnLetter }}</td>
            <td>
              <input v-model="m.label" class="cell-input" />
            </td>
            <td>
              <select v-model="m.role" class="cell-select">
                <option v-for="role in roleOptions" :key="role" :value="role">{{ role }}</option>
              </select>
            </td>
            <td>
              <span class="confidence-badge" :class="confidenceClass(m.confidence)">
                {{ Math.round((m.confidence ?? 0) * 100) }}%
              </span>
            </td>
            <td class="reasoning-cell">{{ m.aiReasoning }}</td>
          </tr>
        </tbody>
      </table>

      <div class="save-form">
        <label>
          テンプレート名
          <input v-model="templateName" placeholder="例: 月次売上報告書（本社用）" class="cell-input wide" />
        </label>
        <button class="primary-btn" :disabled="isSaving || !templateName" @click="onSaveTemplate">
          {{ isSaving ? "保存中..." : "確定して保存" }}
        </button>
      </div>

      <div v-if="saveError" class="error-box">
        <strong>{{ saveError.code }}</strong>
        <p>{{ saveError.message }}</p>
      </div>

      <div v-if="savedTemplate" class="success-box">
        テンプレートを保存しました（ID: {{ savedTemplate.templateId }} / version {{ savedTemplate.version }}）。
        次回以降はこのテンプレートを再利用し、AIに毎回再解析させずに月次報告書を生成できます（Phase3で実装）。
      </div>
    </section>
  </div>
</template>

<script setup lang="ts">
import { ref } from "vue";
import { useApi } from "~/composables/useApi";

const { uploadExcelForAnalysis, suggestFieldMapping, saveTemplate } = useApi();

const isDragging = ref(false);
const isLoading = ref(false);
const selectedFile = ref<File | null>(null);
const structure = ref<any | null>(null);
const apiError = ref<{ code: string; message: string } | null>(null);

const isSuggesting = ref(false);
const fieldMappings = ref<any[] | null>(null);
const mappingError = ref<{ code: string; message: string } | null>(null);

const templateName = ref("");
const isSaving = ref(false);
const saveError = ref<{ code: string; message: string } | null>(null);
const savedTemplate = ref<{ templateId: string; version: number } | null>(null);

const roleOptions = [
  "department",
  "sales_amount",
  "cost_amount",
  "quantity",
  "date",
  "category",
  "person",
  "other",
];

function confidenceClass(confidence: number) {
  if (confidence >= 0.85) return "high";
  if (confidence >= 0.6) return "mid";
  return "low";
}

async function handleFile(file: File) {
  selectedFile.value = file;
  structure.value = null;
  apiError.value = null;
  fieldMappings.value = null;
  savedTemplate.value = null;
  isLoading.value = true;

  const { data, error } = await uploadExcelForAnalysis(file);

  isLoading.value = false;
  if (error) {
    apiError.value = error;
    return;
  }
  structure.value = data;
}

function onFileSelected(event: Event) {
  const input = event.target as HTMLInputElement;
  const file = input.files?.[0];
  if (file) handleFile(file);
}

function onDrop(event: DragEvent) {
  isDragging.value = false;
  const file = event.dataTransfer?.files?.[0];
  if (file) handleFile(file);
}

async function onSuggestMapping() {
  if (!structure.value) return;
  isSuggesting.value = true;
  mappingError.value = null;
  fieldMappings.value = null;

  const { data, error } = await suggestFieldMapping(structure.value);
  isSuggesting.value = false;

  if (error) {
    mappingError.value = error;
    return;
  }
  fieldMappings.value = data;
}

async function onSaveTemplate() {
  if (!structure.value || !fieldMappings.value || !selectedFile.value) return;
  isSaving.value = true;
  saveError.value = null;
  savedTemplate.value = null;

  const { data, error } = await saveTemplate({
    name: templateName.value,
    originalFileName: selectedFile.value.name,
    file: selectedFile.value,
    structure: structure.value,
    fieldMappings: fieldMappings.value,
  });

  isSaving.value = false;
  if (error) {
    saveError.value = error;
    return;
  }
  savedTemplate.value = data;
}
</script>

<style scoped>
.card {
  background: white;
  border: 1px solid var(--color-border);
  border-radius: 12px;
  padding: 24px;
  margin-bottom: 24px;
}

.hint {
  color: var(--color-muted);
  font-size: 13px;
  line-height: 1.6;
}

.dropzone {
  display: flex;
  align-items: center;
  justify-content: center;
  height: 120px;
  border: 2px dashed var(--color-border);
  border-radius: 8px;
  cursor: pointer;
  position: relative;
  color: var(--color-muted);
  transition: all 0.15s;
}
.dropzone.dragging {
  border-color: var(--color-primary);
  background: #eff6ff;
}
.dropzone.disabled {
  opacity: 0.6;
  cursor: not-allowed;
}
.file-input {
  position: absolute;
  inset: 0;
  opacity: 0;
  cursor: pointer;
}

.filename {
  font-size: 13px;
  margin-top: 8px;
  color: var(--color-text);
}

.error-box {
  margin-top: 12px;
  padding: 12px 16px;
  background: #fef2f2;
  border: 1px solid #fecaca;
  border-radius: 8px;
  color: var(--color-danger);
  font-size: 13px;
}

.sheet-block {
  margin-top: 16px;
  padding-top: 16px;
  border-top: 1px solid var(--color-border);
}

.meta-grid {
  display: grid;
  grid-template-columns: repeat(2, 1fr);
  gap: 8px 24px;
  font-size: 13px;
  margin: 12px 0;
}
.label {
  display: block;
  color: var(--color-muted);
  font-size: 11px;
}

.header-candidates {
  font-size: 13px;
  padding-left: 20px;
}

.columns-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 13px;
  margin-top: 8px;
}
.columns-table th,
.columns-table td {
  border: 1px solid var(--color-border);
  padding: 6px 10px;
  text-align: left;
}
.columns-table th {
  background: #f1f5f9;
}

.next-phase-note {
  margin-top: 20px;
  padding: 12px 16px;
  background: #eff6ff;
  border-left: 3px solid var(--color-primary);
  font-size: 13px;
  color: #1e40af;
}

.primary-btn {
  margin-top: 16px;
  padding: 10px 20px;
  background: var(--color-primary);
  color: white;
  border: none;
  border-radius: 8px;
  font-size: 14px;
  cursor: pointer;
}
.primary-btn:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}

.mapping-table .cell-input,
.mapping-table .cell-select {
  width: 100%;
  padding: 4px 6px;
  border: 1px solid var(--color-border);
  border-radius: 4px;
  font-size: 13px;
}

.cell-input.wide {
  width: 320px;
  margin-left: 8px;
}

.reasoning-cell {
  font-size: 12px;
  color: var(--color-muted);
  max-width: 260px;
}

.confidence-badge {
  display: inline-block;
  padding: 2px 8px;
  border-radius: 999px;
  font-size: 12px;
  font-weight: 600;
}
.confidence-badge.high {
  background: #dcfce7;
  color: var(--color-success);
}
.confidence-badge.mid {
  background: #fef9c3;
  color: #a16207;
}
.confidence-badge.low {
  background: #fee2e2;
  color: var(--color-danger);
}

.save-form {
  margin-top: 20px;
  display: flex;
  align-items: center;
  gap: 16px;
  font-size: 13px;
}

.success-box {
  margin-top: 16px;
  padding: 12px 16px;
  background: #f0fdf4;
  border: 1px solid #bbf7d0;
  border-radius: 8px;
  color: var(--color-success);
  font-size: 13px;
}
</style>
