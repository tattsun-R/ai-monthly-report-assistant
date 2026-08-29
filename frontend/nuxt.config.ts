export default defineNuxtConfig({
  compatibilityDate: "2026-08-01",
  devtools: { enabled: true },

  runtimeConfig: {
    public: {
      // バックエンドAPIのベースURL。特定企業のURLをハードコードしないよう環境変数経由にする
      apiBase: process.env.NUXT_PUBLIC_API_BASE || "http://localhost:3001/api",
    },
  },

  app: {
    head: {
      title: "AI月次報告書作成システム",
      meta: [
        { charset: "utf-8" },
        { name: "viewport", content: "width=device-width, initial-scale=1" },
      ],
    },
  },
});
