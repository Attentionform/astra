# ASTra server mode as a container: the standalone program (with its validator) plus LibreOffice and fonts for rendering, run as a user without rights.
#
# The build context is the folder that a release archive unpacks to (`astra`, `ooxml-validator`, the licence files); CI builds it like this:
#   tar -xzf astra-<version>-linux-x64.tar.gz && docker build -f docker/Dockerfile astra-<version>-linux-x64
#
# Run it with a token and the limits that a container gives you; see docs/server-mode.md:
#   export ASTRA_SERVER_TOKEN="$(openssl rand -hex 32)"
#   docker run --rm -p 127.0.0.1:8787:8787 -e ASTRA_SERVER_TOKEN \
#     --read-only --tmpfs /work:uid=10001,mode=0700,size=512m --tmpfs /tmp:uid=10001,mode=0700,size=256m --tmpfs /home/astra:uid=10001,mode=0700,size=64m \
#     --cap-drop ALL --security-opt no-new-privileges --memory 2g --pids-limit 256 astra-server
# The base image is pinned, so a rebuild does not change it unseen. Update the digest when you take a newer Debian.
FROM debian:bookworm-slim@sha256:8fc23199a66929a35c183c2592c022cd5a99f07fd512fc0e1b9cee4b7329fe2c

RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      tini libreoffice-writer poppler-utils libicu72 ca-certificates \
      fonts-liberation2 fonts-dejavu-core fonts-crosextra-carlito fonts-crosextra-caladea fonts-noto-core \
 && rm -rf /var/lib/apt/lists/* \
 && useradd --uid 10001 --create-home --shell /usr/sbin/nologin astra \
 && mkdir -m 0700 /work && chown astra:astra /work

COPY astra ooxml-validator LICENSE NOTICE THIRD_PARTY_NOTICES.md BUN-NOTICES.md LGPL-2.0.txt LGPL-2.1.txt BUNDLED-NOTICES.txt DOTNET-LICENSE.TXT THIRD-PARTY-NOTICES.TXT /opt/astra/
RUN chmod 0755 /opt/astra /opt/astra/astra /opt/astra/ooxml-validator \
 && chmod -R a+rX /opt/astra

# The server and the health check both read ASTRA_PORT: change the port with `-e ASTRA_PORT=<n>`, not with --port.
ENV HOME=/home/astra ASTRA_TMPDIR=/tmp ASTRA_PORT=8787
USER 10001:10001
WORKDIR /work
EXPOSE 8787

HEALTHCHECK --interval=30s --timeout=3s --start-period=10s --retries=3 \
  CMD ["bash", "-c", "exec 3<>/dev/tcp/127.0.0.1/${ASTRA_PORT} && printf 'GET /healthz HTTP/1.0\\r\\n\\r\\n' >&3 && grep -q '\"ok\":true' <&3"]

# tini reaps killed child processes (such as soffice.bin) so they do not linger as zombies.
# The token comes from ASTRA_SERVER_TOKEN or `--token-file`; without one the server does not start.
ENTRYPOINT ["/usr/bin/tini", "--", "/opt/astra/astra", "serve", "--http"]
CMD ["--host", "0.0.0.0", "--work-dir", "/work"]
