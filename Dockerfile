# syntax=docker/dockerfile:1.7

# rustls-only build followed by a distroless non-root runtime.
ARG RUST_VERSION=1.93
FROM rust:${RUST_VERSION}-bookworm@sha256:7c4ae649a84014c467d79319bbf17ce2632ae8b8be123ac2fb2ea5be46823f31 AS builder

WORKDIR /build

COPY Cargo.toml Cargo.lock ./
RUN mkdir src && \
    echo 'fn main() { println!("dep stub"); }' > src/main.rs && \
    cargo build --release --locked && \
    rm -rf src target/release/deps/m365_mcp* target/release/m365-mcp*

COPY src ./src
COPY ui ./ui
RUN cargo build --release --locked

# Digest pinned to gcr.io/distroless/cc-debian13:nonroot (OCI index), the same
# digest jmap-mcp and carddav-mcp ship.
FROM gcr.io/distroless/cc-debian13:nonroot@sha256:147226966a55b5d45e282d5c504872f2b0abcc2ef2a3a7eba44f8e175f872bdd

LABEL org.opencontainers.image.source="https://github.com/take-back-control/m365-mcp" \
      org.opencontainers.image.url="https://github.com/take-back-control/m365-mcp" \
      org.opencontainers.image.licenses="MIT" \
      org.opencontainers.image.description="Remote MCP server exposing Microsoft 365 mail and calendars through Microsoft Graph"

WORKDIR /app
COPY --from=builder /build/target/release/m365-mcp /app/m365-mcp

# With a memory pool per thread, glibc keeps several times what a large answer needed.
ENV MALLOC_ARENA_MAX=1

# distroless nonroot is UID/GID 65532.
USER nonroot:nonroot

EXPOSE 3000
ENTRYPOINT ["/app/m365-mcp"]
