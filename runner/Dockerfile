FROM rust:1.100-alpine@sha256:b9969a2315e544f778bf37105059d408e975f4531f409e5177c65094a053f08d AS build
WORKDIR /build
COPY Cargo.toml Cargo.lock ./
COPY src/ src/
COPY tests/ tests/
RUN cargo fetch --locked
RUN --network=none cargo test --release --frozen && cargo build --release --frozen
RUN set -eu; \
    readelf -l target/release/idle target/release/supervisor > /headers; \
    if grep -q INTERP /headers; then exit 1; fi; \
    printf 'runner:x:65532:65532:runner:/:/nonexistent\n' > /passwd; \
    printf 'runner:x:65532:\n' > /group; \
    mkdir /notices; \
    cd "$CARGO_HOME"/registry/src/*; \
    for license in */LICENSE* */quickjs/LICENSE; do \
        cp "$license" "/notices/$(echo "$license" | tr / '-')"; \
    done

FROM scratch
COPY LICENSE /notices/runner-LICENSE
COPY --from=build /notices/ /notices/
COPY --from=build /passwd /etc/passwd
COPY --from=build /group /etc/group
COPY --from=build --chmod=0555 /build/target/release/idle /runner/idle
COPY --from=build --chmod=0555 /build/target/release/supervisor /runner/supervisor
USER 65532:65532
ENTRYPOINT ["/runner/idle"]
