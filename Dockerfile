# Image für owui-documents-mcp unter Linux. Anleitung: docs/installation-docker.md
# Die CI veröffentlicht es nach jedem Merge auf main als ghcr.io/t3chsynergy/owui-documents-mcp.
#
#   docker build -t owui-documents-mcp .

# Erste Stufe: das Programm bauen. Sie läuft auf der Architektur des Rechners, der baut, auch wenn das Image für eine
# andere entsteht.
FROM --platform=$BUILDPLATFORM mcr.microsoft.com/dotnet/sdk:10.0-noble AS build
ARG TARGETARCH
ENV DOTNET_CLI_TELEMETRY_OPTOUT=true DOTNET_NOLOGO=true
WORKDIR /src
COPY src/OwuiDocumentsMcp/OwuiDocumentsMcp.csproj src/OwuiDocumentsMcp/
RUN dotnet restore src/OwuiDocumentsMcp -a "$TARGETARCH"
COPY src/OwuiDocumentsMcp/ src/OwuiDocumentsMcp/
COPY templates/ templates/
# Die Beispielvorlagen bekommen einen eigenen Ordner.
RUN dotnet publish src/OwuiDocumentsMcp -c Release -a "$TARGETARCH" --no-restore -o /app \
  && mv /app/templates /templates

# Zweite Stufe: das Image, das läuft.
FROM mcr.microsoft.com/dotnet/aspnet:10.0-noble

# Verknüpft das veröffentlichte Image mit dem Repository.
LABEL org.opencontainers.image.source="https://github.com/T3chSynergy/owui-documents-mcp" \
  org.opencontainers.image.description="MCP-Server für Open WebUI: Word, Excel und PowerPoint lesen und erstellen" \
  org.opencontainers.image.licenses="MIT"

# Zum Zeichnen von Folien, Mermaid und SVG braucht der Server die Schriftverwaltung von Linux und Schriften. Carlito,
# Caladea und Liberation haben die Maße von Calibri, Cambria, Arial, Arial Narrow, Times New Roman und Courier New.
# Damit laufen Zeilen wie in Office. DejaVu liefert Zeichen, die den anderen fehlen. tini: siehe ENTRYPOINT.
RUN apt-get update \
  && apt-get install -y --no-install-recommends \
    libfontconfig1 \
    fonts-crosextra-carlito \
    fonts-crosextra-caladea \
    fonts-liberation \
    fonts-liberation-sans-narrow \
    fonts-dejavu-core \
    tini \
  && rm -rf /var/lib/apt/lists/*
COPY deploy/docker/fonts.conf /etc/fonts/local.conf

WORKDIR /app
COPY --from=build /app .
COPY --from=build /templates /templates
COPY LICENSE THIRD-PARTY-NOTICES.md ./

# Jede Einstellung aus appsettings.json lässt sich als Umgebungsvariable setzen: Documents__Name.
ENV Documents__TemplatesDirectory=/templates

# Der Server läuft ohne Rechte von root und horcht auf Port 8080.
USER $APP_UID
EXPOSE 8080

# Zustandsprüfung ohne zusätzliches Programm: Die Shell fragt /health selbst ab.
HEALTHCHECK --interval=30s --timeout=5s --start-period=30s --retries=3 \
  CMD bash -c 'exec 3<>/dev/tcp/127.0.0.1/${ASPNETCORE_HTTP_PORTS:-8080} && printf "GET /health HTTP/1.0\r\n\r\n" >&3 && grep -q "200 OK" <&3'

# tini startet den Server als Kindprozess und reicht Signale weiter, etwa das zum Beenden. Dem ersten Prozess eines
# Containers stellt Linux das Signal nicht zu, mit dem sich .NET nach einem Absturz selbst beendet: Auf ARM64 liefe
# der Server dann mit voller Last weiter, statt zu enden und neu zu starten. -s vermeidet eine Warnung bei --init.
ENTRYPOINT ["tini", "-s", "--", "dotnet", "OwuiDocumentsMcp.dll"]
