#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
CERTS_DIR="$ROOT_DIR/certs"
MANIFEST_SRC="$ROOT_DIR/manifests/manifest-excel-word-ppt.xml"
EXCEL_WEF_DIR="$HOME/Library/Containers/com.microsoft.Excel/Data/Documents/wef"
WORD_WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
PPT_WEF_DIR="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"

mkdir -p "$CERTS_DIR"

echo "============================================================"
echo "  GeminiAgent for Microsoft 365 — macOS Excel HTTPS Sideload Setup"
echo "============================================================"

# 1. Generate local CA + SAN-enabled localhost TLS cert (required by macOS WKWebView)
if [[ ! -f "$CERTS_DIR/localhost.pem" || ! -f "$CERTS_DIR/localhost-key.pem" ]]; then
  echo "→ Generating local Root CA & SAN-enabled localhost TLS certificate..."

  cat > "$CERTS_DIR/ca.cnf" <<'EOF'
[req]
distinguished_name = req_distinguished_name
x509_extensions = v3_ca
prompt = no

[req_distinguished_name]
CN = GeminiAgent Local Development Root CA
O = GeminiAgent for Microsoft 365 (CBRE EAP)

[v3_ca]
subjectKeyIdentifier = hash
authorityKeyIdentifier = keyid:always,issuer
basicConstraints = critical, CA:true
keyUsage = critical, digitalSignature, cRLSign, keyCertSign
EOF

  cat > "$CERTS_DIR/localhost.cnf" <<'EOF'
[req]
distinguished_name = req_distinguished_name
req_extensions = v3_req
prompt = no

[req_distinguished_name]
CN = localhost
O = GeminiAgent for Microsoft 365

[v3_req]
basicConstraints = CA:FALSE
keyUsage = critical, digitalSignature, keyEncipherment
extendedKeyUsage = serverAuth
subjectAltName = @alt_names

[alt_names]
DNS.1 = localhost
IP.1 = 127.0.0.1
EOF

  openssl genrsa -out "$CERTS_DIR/gemini-agent-local-ca-key.pem" 2048 2>/dev/null
  openssl req -x509 -new -nodes -key "$CERTS_DIR/gemini-agent-local-ca-key.pem" \
    -sha256 -days 825 -out "$CERTS_DIR/gemini-agent-local-ca.pem" \
    -config "$CERTS_DIR/ca.cnf" 2>/dev/null

  openssl genrsa -out "$CERTS_DIR/localhost-key.pem" 2048 2>/dev/null
  openssl req -new -key "$CERTS_DIR/localhost-key.pem" \
    -out "$CERTS_DIR/localhost.csr" \
    -config "$CERTS_DIR/localhost.cnf" 2>/dev/null

  openssl x509 -req -in "$CERTS_DIR/localhost.csr" \
    -CA "$CERTS_DIR/gemini-agent-local-ca.pem" \
    -CAkey "$CERTS_DIR/gemini-agent-local-ca-key.pem" \
    -CAcreateserial \
    -out "$CERTS_DIR/localhost.pem" \
    -days 825 -sha256 \
    -extfile "$CERTS_DIR/localhost.cnf" -extensions v3_req 2>/dev/null

  rm -f "$CERTS_DIR/localhost.csr" "$CERTS_DIR/ca.cnf" "$CERTS_DIR/localhost.cnf"
  echo "✓ Generated certs in: $CERTS_DIR"
else
  echo "✓ Existing localhost TLS certificates found in: $CERTS_DIR"
fi

# 2. Sideload manifest into macOS Excel (and Word/PowerPoint if installed)
if [[ -d "$HOME/Library/Containers/com.microsoft.Excel/Data/Documents" ]]; then
  mkdir -p "$EXCEL_WEF_DIR"
  cp "$MANIFEST_SRC" "$EXCEL_WEF_DIR/manifest-gemini-agent-m365.xml"
  echo "✓ Sideloaded Excel manifest -> $EXCEL_WEF_DIR/manifest-gemini-agent-m365.xml"
else
  echo "! Microsoft Excel container folder not found; open Excel once, then re-run."
fi

if [[ -d "$HOME/Library/Containers/com.microsoft.Word/Data/Documents" ]]; then
  mkdir -p "$WORD_WEF_DIR"
  cp "$MANIFEST_SRC" "$WORD_WEF_DIR/manifest-gemini-agent-m365.xml"
  echo "✓ Sideloaded Word manifest  -> $WORD_WEF_DIR/manifest-gemini-agent-m365.xml"
fi

if [[ -d "$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents" ]]; then
  mkdir -p "$PPT_WEF_DIR"
  cp "$MANIFEST_SRC" "$PPT_WEF_DIR/manifest-gemini-agent-m365.xml"
  echo "✓ Sideloaded PPT manifest   -> $PPT_WEF_DIR/manifest-gemini-agent-m365.xml"
fi

# 3. Check macOS trust status for local CA
if security verify-cert -c "$CERTS_DIR/localhost.pem" >/dev/null 2>&1; then
  echo "✓ TLS certificate is trusted by macOS Keychain."
else
  echo ""
  echo "============================================================"
  echo "  ONE-TIME MACOS TRUST STEP (Required for Excel WKWebView)"
  echo "============================================================"
  echo "Run this command in Terminal (prompts for Touch ID / password):"
  echo ""
  echo "  security add-trusted-cert -r trustRoot -k ~/Library/Keychains/login.keychain-db \"$CERTS_DIR/gemini-agent-local-ca.pem\""
  echo ""
  echo "Then start GeminiAgent over HTTPS:"
  echo "  cd \"$ROOT_DIR\" && bash ./start.sh --https"
  echo ""
  echo "Then open Microsoft Excel -> Insert -> Add-ins -> My Add-ins -> GeminiAgent for Microsoft 365"
  echo "(or click 'Ask GeminiAgent' on the Home ribbon)!"
fi
