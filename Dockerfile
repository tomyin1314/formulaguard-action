FROM node:22-slim

WORKDIR /app

COPY package.json ./
COPY bin ./bin

RUN npm install --omit=dev

ENTRYPOINT ["node", "bin/formulaguard-mcp.mjs"]
