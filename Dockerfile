FROM node:24-bookworm-slim AS build
WORKDIR /app
COPY package.json package-lock.json ./
RUN --mount=type=secret,id=build_ca \
    if [ -f /run/secrets/build_ca ]; then export NODE_EXTRA_CA_CERTS=/run/secrets/build_ca; fi && npm ci
COPY scripts/msal.js scripts/msal.js
RUN npm run build

FROM node:24-bookworm-slim
WORKDIR /app
ENV ADDIN_CHANNEL=tenant ADDIN_HOST=0.0.0.0 PORT=8080
COPY --chown=node:node --from=build /app/dist ./dist
COPY --chown=node:node package.json graph-scopes.json server.js manifest.xml ./
COPY --chown=node:node public ./public
USER node
EXPOSE 8080
CMD ["node", "server.js"]
