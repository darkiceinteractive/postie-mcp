FROM node:22-bookworm-slim AS build
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci
COPY tsconfig.json ./
COPY src ./src
RUN npm run build:selfhost
# Only the workerd package for this machine is installed, so the pattern matches one file.
RUN cp node_modules/@cloudflare/workerd-linux-*/bin/workerd /app/workerd-bin

FROM debian:bookworm-slim
WORKDIR /app
RUN apt-get update && apt-get install -y --no-install-recommends ca-certificates && rm -rf /var/lib/apt/lists/*
COPY --from=build /app/workerd-bin /usr/local/bin/workerd
COPY --from=build /app/dist ./dist
COPY public ./public
COPY selfhost ./selfhost
COPY workerd.capnp ./
RUN useradd --system --no-create-home --shell /usr/sbin/nologin app && mkdir -p /data && chown app:app /data
VOLUME /data
USER app
EXPOSE 8787
CMD ["workerd", "serve", "workerd.capnp", "--experimental"]
