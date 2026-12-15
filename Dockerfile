# Multi-stage сборка TypeScript для продакшена
FROM node:22-alpine AS builder

WORKDIR /app

COPY package*.json ./
RUN npm ci

COPY tsconfig.server.json tsconfig.client.json ./
COPY src ./src
COPY public ./public

RUN npm run build

# Финальный образ без dev-зависимостей и исходников TS
FROM node:22-alpine

WORKDIR /app

COPY package*.json ./
RUN npm ci --omit=dev

COPY --from=builder /app/dist ./dist
COPY --from=builder /app/public ./public

RUN mkdir -p /app/data && chown -R node:node /app/data

USER node
ENV NODE_ENV=production \
    PORT=3000 \
    DB_PATH=/app/data/data.sqlite

EXPOSE 3000

HEALTHCHECK --interval=30s --timeout=5s --start-period=20s --retries=3 \
  CMD node -e "fetch('http://127.0.0.1:3000/health').then(r=>process.exit(r.ok?0:1)).catch(()=>process.exit(1))"

CMD ["node", "dist/server/index.js"]
