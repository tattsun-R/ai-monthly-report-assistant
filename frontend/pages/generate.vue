<template>
  <div>
    <section class="card">
      <h2>1. テンプレートを選択</h2>
      <p class="hint">
        事前に登録済みのテンプレートを選びます。ここではAIによる再解析は行われず、
        DBに保存済みの項目マッピングをそのまま再利用します（API利用量削減）。
      </p>

      <div v-if="isLoadingTemplates">読み込み中...</div>
      <div v-else-if="templates.length === 0" class="hint">
        登録済みテンプレートがありません。先に「① テンプレート登録」からテンプレートを作成してください。
      </div>
      <select v-else v-model="selectedTemplateId" class="cell-select wide">
        <option value="" disabled>テンプレートを選択してください</option>
        <option v-for="t in templates" :key="t.id" :value="t.id">{{ t.name }}</option>
      </select>
    </section>

    <section class="card">
      <h2>2. 実績データをアップロード</h2>
      <p class="hint">当期の実績Excel（必須）と、比較したい期間の実績Excel（任意）をアップロードします。</p>

      <div class="field-row">
        <label class="field-label">当期の実績データ（必須）</label>
        <input type="file" accept=".xlsx" @change="(e) => (dataFile = pickFile(e))" />
      </div>
      <div class="field-row">
        <label class="field-label">比較対象の実績データ（任意・前月/前年など）</label>
        <input type="file" accept=".xlsx" @change="(e) => (compareDataFile = pickFile(e))" />
      </div>
      <div class="field-row" v-if="compareDataFile">
        <label class="field-label">ラベル</label>
        <input v-model="baseLabel" placeholder="例: 2026年8月" class="cell-input" />
        <input v-model="compareLabel" placeholder="例: 2026年7月" class="cell-input" />
      </div>

      <button
        class="primary-btn"
        :disabled="!selectedTemplateId || !dataFile || isGenerating"
        @click="onGenerate"
      >
        {{ isGenerating ? "生成中（AIマッピング→集計→Excel反映）..." : "月次報告書を生成" }}
      </button>

      <div v-if="genError" class="error-box">
        <strong>{{ genError.code }}</strong>
        <p>{{ genError.message }}</p>
      </div>
    </section>

    <section v-if="result" class="card">
      <h2>3. 生成結果</h2>

      <a :href="downloadUrl" class="primary-btn download-btn" target="_blank">報告書をダウンロード</a>

      <div v-if="result.analysisComment" class="ai-comment-box">
        <strong>AI分析コメント</strong>
        <p>{{ result.analysisComment }}</p>
      </div>

      <h3>集計結果（プログラムが計算）</h3>
      <table class="columns-table" v-for="agg in result.aggregations" :key="agg.fieldId">
        <thead>
          <tr>
            <th colspan="2">{{ agg.fieldId }}（{{ agg.metric }}, groupBy={{ agg.groupBy }}）</th>
          </tr>
          <tr>
            <th>グループ</th>
            <th>値</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="r in agg.results" :key="r.groupKey">
            <td>{{ r.groupKey }}</td>
            <td>{{ r.value.toLocaleString() }}</td>
          </tr>
          <tr>
            <td><strong>合計</strong></td>
            <td><strong>{{ agg.total.toLocaleString() }}</strong></td>
          </tr>
        </tbody>
      </table>

      <div v-if="result.comparisons?.length">
        <h3>比較結果（前期比）</h3>
        <table class="columns-table">
          <thead>
            <tr>
              <th>グループ</th>
              <th>差分</th>
              <th>増減率</th>
            </tr>
          </thead>
          <tbody>
            <tr v-for="c in result.comparisons" :key="c.fieldId">
              <td>{{ c.baseLabel }}</td>
              <td :class="c.diff >= 0 ? 'positive' : 'negative'">{{ c.diff.toLocaleString() }}</td>
              <td :class="c.diff >= 0 ? 'positive' : 'negative'">
                {{ c.diffRate !== null ? c.diffRate.toFixed(1) + "%" : "-" }}
              </td>
            </tr>
          </tbody>
        </table>
      </div>
    </section>
  </div>
</template>

<script setup lang="ts">
import { ref, onMounted, computed } from "vue";
import { useApi } from "~/composables/useApi";

const { listTemplates, generateReport } = useApi();
const config = useRuntimeConfig();

const templates = ref<any[]>([]);
const isLoadingTemplates = ref(true);
const selectedTemplateId = ref("");

const dataFile = ref<File | null>(null);
const compareDataFile = ref<File | null>(null);
const baseLabel = ref("");
const compareLabel = ref("");

const isGenerating = ref(false);
const genError = ref<{ code: string; message: string } | null>(null);
const result = ref<any | null>(null);

function pickFile(event: Event): File | null {
  const input = event.target as HTMLInputElement;
  return input.files?.[0] ?? null;
}

onMounted(async () => {
  const { data } = await listTemplates();
  templates.value = data ?? [];
  isLoadingTemplates.value = false;
});

// config.public.apiBaseは末尾に/apiを含む（例: https://xxx.onrender.com/api）一方、
// backendが返すdownloadUrlも先頭に/apiを含む（例: /api/reports/download/:id）ため、
// 単純連結すると/apiが二重になる。apiBase側の末尾/apiを取り除いたオリジンに連結する。
const apiOrigin = computed(() => config.public.apiBase.replace(/\/api\/?$/, ""));
const downloadUrl = computed(() =>
  result.value ? `${apiOrigin.value}${result.value.downloadUrl}` : ""
);

async function onGenerate() {
  if (!selectedTemplateId.value || !dataFile.value) return;
  isGenerating.value = true;
  genError.value = null;
  result.value = null;

  const { data, error } = await generateReport({
    templateId: selectedTemplateId.value,
    dataFile: dataFile.value,
    compareDataFile: compareDataFile.value,
    baseLabel: baseLabel.value,
    compareLabel: compareLabel.value,
  });

  isGenerating.value = false;
  if (error) {
    genError.value = error;
    return;
  }
  result.value = data;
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
.cell-select.wide {
  width: 100%;
  padding: 8px;
  border: 1px solid var(--color-border);
  border-radius: 6px;
  font-size: 14px;
}
.field-row {
  display: flex;
  align-items: center;
  gap: 12px;
  margin-top: 12px;
}
.field-label {
  font-size: 13px;
  min-width: 220px;
  color: var(--color-text);
}
.cell-input {
  padding: 6px 10px;
  border: 1px solid var(--color-border);
  border-radius: 6px;
  font-size: 13px;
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
  display: inline-block;
  text-decoration: none;
}
.primary-btn:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}
.download-btn {
  margin-bottom: 20px;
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
.ai-comment-box {
  margin-bottom: 20px;
  padding: 12px 16px;
  background: #f5f3ff;
  border-left: 3px solid #7c3aed;
  border-radius: 6px;
  font-size: 13px;
}
.columns-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 13px;
  margin-bottom: 16px;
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
.positive {
  color: var(--color-success);
}
.negative {
  color: var(--color-danger);
}
</style>
