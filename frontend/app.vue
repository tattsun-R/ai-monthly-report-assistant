<template>
  <div class="app-shell">
    <header class="app-header">
      <h1>AI月次報告書作成システム</h1>
      <p class="subtitle">既存Excel様式を維持したまま、AIが構造を理解し、プログラムが正確に集計します</p>
      <nav class="app-nav">
        <NuxtLink to="/" class="nav-link">① テンプレート登録</NuxtLink>
        <NuxtLink to="/generate" class="nav-link">② 月次報告書を生成</NuxtLink>
      </nav>
    </header>
    <main>
      <NuxtPage />
    </main>
  </div>
</template>

<style>
:root {
  --color-primary: #2563eb;
  --color-bg: #f8fafc;
  --color-border: #e2e8f0;
  --color-text: #1e293b;
  --color-muted: #64748b;
  --color-danger: #dc2626;
  --color-success: #16a34a;
}

* {
  box-sizing: border-box;
}

body {
  margin: 0;
  font-family: "Hiragino Sans", "Yu Gothic", -apple-system, sans-serif;
  background: var(--color-bg);
  color: var(--color-text);
}

.app-shell {
  max-width: 960px;
  margin: 0 auto;
  padding: 32px 20px 80px;
}

.app-header h1 {
  font-size: 24px;
  margin-bottom: 4px;
}

.subtitle {
  color: var(--color-muted);
  font-size: 14px;
  margin-bottom: 16px;
}

.app-nav {
  display: flex;
  gap: 8px;
  margin-bottom: 32px;
}
.nav-link {
  padding: 8px 16px;
  border-radius: 8px;
  font-size: 13px;
  text-decoration: none;
  color: var(--color-text);
  background: white;
  border: 1px solid var(--color-border);
}
.nav-link.router-link-exact-active {
  background: var(--color-primary);
  color: white;
  border-color: var(--color-primary);
}
</style>
