# AI月次報告書作成システム - バックエンド用Dockerfile
FROM node:20-slim AS build
WORKDIR /app
COPY package*.json ./
RUN npm ci
COPY . .
RUN npm run build

FROM node:20-slim
WORKDIR /app
ENV NODE_ENV=production
COPY package*.json ./
RUN npm ci --omit=dev
COPY --from=build /app/dist ./dist
COPY --from=build /app/src/db/schema.sql ./dist/db/schema.sql

# アップロード一時ファイル・テンプレート原本・生成物の永続化用ディレクトリ
# 本番ではボリュームマウント、または外部オブジェクトストレージへの差し替えを推奨
# （db/templateFileStorage.ts, db/reportOutputStorage.ts 参照）
RUN mkdir -p uploads template-files report-output

EXPOSE 3001
CMD ["node", "dist/index.js"]
