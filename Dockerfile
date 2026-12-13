# Образ для продакшена. Сборка: docker build -t sheets .
FROM node:22-alpine

WORKDIR /app

# сначала манифесты — так слой с зависимостями кэшируется
COPY package*.json ./
RUN npm ci --omit=dev

COPY . .

# база и логи живут в томе
RUN mkdir -p /app/data && chown -R node:node /app

USER node
ENV NODE_ENV=production \
    PORT=3000 \
    DB_PATH=/app/data/data.sqlite

EXPOSE 3000

HEALTHCHECK --interval=30s --timeout=5s --start-period=20s --retries=3 \
  CMD node -e "fetch('http://127.0.0.1:3000/health').then(r=>process.exit(r.ok?0:1)).catch(()=>process.exit(1))"

CMD ["node", "server.js"]
