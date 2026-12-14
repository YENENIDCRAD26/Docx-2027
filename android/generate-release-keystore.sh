#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
KEYSTORE_DIR="$SCRIPT_DIR/keystore"
KEYSTORE_FILE="$KEYSTORE_DIR/release.jks"
PROPS_FILE="$SCRIPT_DIR/keystore.properties"

mkdir -p "$KEYSTORE_DIR"

if [ -f "$KEYSTORE_FILE" ] && [ -f "$PROPS_FILE" ]; then
  echo "External release keystore already exists at $KEYSTORE_FILE"
  exit 0
fi

STORE_PASS="${ANDROID_KEYSTORE_PASSWORD:-$(openssl rand -hex 16)}"
KEY_PASS="${ANDROID_KEY_PASSWORD:-$STORE_PASS}"
KEY_ALIAS="${ANDROID_KEY_ALIAS:-word_excel_release}"

keytool -genkeypair -v \
  -keystore "$KEYSTORE_FILE" \
  -storetype PKCS12 \
  -keyalg RSA \
  -keysize 2048 \
  -validity 10000 \
  -alias "$KEY_ALIAS" \
  -storepass "$STORE_PASS" \
  -keypass "$KEY_PASS" \
  -dname "CN=Word Excel Editor, OU=Mobile, O=Office Suite, L=Riyadh, S=Riyadh, C=SA"

cat > "$PROPS_FILE" <<EOF
storeFile=keystore/release.jks
storePassword=$STORE_PASS
keyAlias=$KEY_ALIAS
keyPassword=$KEY_PASS
EOF

echo "Generated external RSA-2048 release keystore at $KEYSTORE_FILE and config at $PROPS_FILE"
