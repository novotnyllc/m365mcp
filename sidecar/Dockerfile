FROM node:26-alpine@sha256:df75aada7d777a1df91caffb68473c444bd6c9704280d878e6d66b4f638a58d3 AS base

FROM base AS build
WORKDIR /app
COPY package.json package-lock.json tsconfig.base.json ./
COPY scripts/package.json scripts/
COPY controller/package.json controller/
COPY sidecar/package.json sidecar/
RUN npm ci --ignore-scripts --no-audit --no-fund
COPY sidecar/tsconfig.json sidecar/
COPY sidecar/src sidecar/src
RUN npm run build --workspace sidecar && npm ci --omit=dev --ignore-scripts --workspace sidecar --no-audit --no-fund

FROM base
WORKDIR /app
COPY LICENSE ./
COPY infra/m365-effects.json infra/m365-permissions.json infra/
COPY infra/softeria-LICENSE infra/
COPY --from=build /app/node_modules ./node_modules
COPY --from=build /app/sidecar/package.json ./sidecar/
COPY --from=build /app/sidecar/dist ./sidecar/dist
USER node
EXPOSE 8080
CMD ["node", "sidecar/dist/index.js"]
