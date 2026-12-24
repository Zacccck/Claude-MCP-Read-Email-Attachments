FROM node:24-bookworm-slim

WORKDIR /app

COPY package.json package-lock.json ./
RUN npm ci --omit=dev && npm cache clean --force

COPY . .

# The sign-in is kept here. Use a volume to keep it for the next start.
ENV NODE_ENV=production M365_MCP_DATA_DIR=/data
RUN mkdir /data && chown node:node /data
VOLUME /data
USER node

CMD ["node", "server.mjs"]
