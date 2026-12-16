FROM node:26-alpine@sha256:df75aada7d777a1df91caffb68473c444bd6c9704280d878e6d66b4f638a58d3 AS base

FROM base AS build
WORKDIR /app
COPY package.json package-lock.json tsconfig.base.json ./
COPY scripts/package.json scripts/
COPY sidecar/package.json sidecar/
COPY controller/package.json controller/
RUN npm ci --ignore-scripts --no-audit --no-fund
COPY controller/tsconfig.json controller/
COPY controller/src controller/src
COPY sidecar/src/analysis-wire.ts sidecar/src/analysis-cost.ts sidecar/src/
COPY sidecar/src/http/request.ts sidecar/src/http/
RUN npm run build --workspace controller && npm ci --omit=dev --ignore-scripts --workspace controller --no-audit --no-fund

FROM base
WORKDIR /app
COPY LICENSE controller/package.json ./
COPY --from=build /app/node_modules ./node_modules
COPY --from=build /app/controller/dist ./dist
RUN for op in pause resume; do \
      printf '#!/bin/sh\nexec node /app/dist/controller/src/index.js %s\n' "$op" > "/app/$op" && chmod 0555 "/app/$op" || exit 1; \
    done
USER node
EXPOSE 8080
ENTRYPOINT ["node","dist/controller/src/index.js"]
