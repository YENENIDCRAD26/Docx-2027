#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
RELEASE_DIR="${1:-$SCRIPT_DIR/app/build/outputs/apk/release}"
AAB_FILE="${2:-$SCRIPT_DIR/app/build/outputs/bundle/release/app-release.aab}"
FINAL_APK="$RELEASE_DIR/app-release.apk"
ALIGNED_APK="$RELEASE_DIR/app-release-aligned.apk"
PROPS_FILE="$SCRIPT_DIR/keystore.properties"

if find "$RELEASE_DIR" -maxdepth 1 -name "*-unsigned.apk" | grep -q .; then
  echo "ERROR: Unsigned APK detected in $RELEASE_DIR. Aborting."
  exit 1
fi

if [ ! -f "$FINAL_APK" ]; then
  echo "ERROR: Expected APK not found at $FINAL_APK"
  exit 1
fi

SDK_ROOT="${ANDROID_SDK_ROOT:-${ANDROID_HOME:-}}"
if [ -z "$SDK_ROOT" ]; then
  echo "ERROR: ANDROID_SDK_ROOT or ANDROID_HOME is not set."
  exit 1
fi

ZIPALIGN="$(find "$SDK_ROOT/build-tools" -name zipalign -type f 2>/dev/null | sort -V | tail -n 1 || true)"
APKSIGNER="$(find "$SDK_ROOT/build-tools" -name apksigner -type f 2>/dev/null | sort -V | tail -n 1 || true)"

if [ -z "$ZIPALIGN" ] || [ -z "$APKSIGNER" ]; then
  echo "ERROR: zipalign or apksigner not found under $SDK_ROOT/build-tools"
  exit 1
fi

read_prop() {
  local key="$1"
  if [ -f "$PROPS_FILE" ]; then
    grep -E "^${key}=" "$PROPS_FILE" | head -n 1 | cut -d'=' -f2- | tr -d '\r'
  fi
}

STORE_FILE="${ANDROID_KEYSTORE_FILE:-$(read_prop storeFile)}"
STORE_PASS="${ANDROID_KEYSTORE_PASSWORD:-$(read_prop storePassword)}"
KEY_ALIAS="${ANDROID_KEY_ALIAS:-$(read_prop keyAlias)}"
KEY_PASS="${ANDROID_KEY_PASSWORD:-$(read_prop keyPassword)}"

if [ -n "$STORE_FILE" ] && [[ "$STORE_FILE" != /* ]]; then
  STORE_FILE="$SCRIPT_DIR/$STORE_FILE"
fi

if [ -z "$STORE_FILE" ] || [ ! -f "$STORE_FILE" ] || [ -z "$STORE_PASS" ] || [ -z "$KEY_ALIAS" ] || [ -z "$KEY_PASS" ]; then
  echo "ERROR: Valid external release keystore configuration not found."
  exit 1
fi

echo "Using zipalign:  $ZIPALIGN"
echo "Using apksigner: $APKSIGNER"

# 1. Verify archive integrity and uncompressed resources.arsc (Android 11+ requirement)
if command -v unzip >/dev/null 2>&1; then
  echo "Checking APK ZIP integrity..."
  unzip -tq "$FINAL_APK"
  ARSC_LINE="$(unzip -v "$FINAL_APK" | grep -E "[[:space:]]resources\.arsc$" || true)"
  echo "resources.arsc entry: $ARSC_LINE"
  if [ -n "$ARSC_LINE" ] && ! echo "$ARSC_LINE" | grep -q "Stored"; then
    echo "ERROR: resources.arsc MUST be uncompressed (Stored) for Android 11+."
    exit 1
  fi
fi

# 2. Align uncompressed entries (prefer 16 KB page alignment for Android 15+ devices when supported)
rm -f "$ALIGNED_APK" "${FINAL_APK}.idsig"
if "$ZIPALIGN" 2>&1 | grep -q -- "-P "; then
  echo "Aligning APK with 16 KB page alignment (-P 16 4)..."
  "$ZIPALIGN" -p -P 16 -f 4 "$FINAL_APK" "$ALIGNED_APK"
else
  echo "Aligning APK with standard 4-byte/page alignment (-p 4)..."
  "$ZIPALIGN" -p -f 4 "$FINAL_APK" "$ALIGNED_APK"
fi

# 3. Sign aligned APK with official apksigner (v1 + v2 + v3) into app-release.apk
"$APKSIGNER" sign \
  --ks "$STORE_FILE" \
  --ks-key-alias "$KEY_ALIAS" \
  --ks-pass "pass:$STORE_PASS" \
  --key-pass "pass:$KEY_PASS" \
  --v1-signing-enabled true \
  --v2-signing-enabled true \
  --v3-signing-enabled true \
  --v4-signing-enabled false \
  --out "$FINAL_APK" \
  "$ALIGNED_APK"

rm -f "$ALIGNED_APK" "${FINAL_APK}.idsig"

# 4. Read-only verification WITHOUT modifying the APK afterward
if "$ZIPALIGN" 2>&1 | grep -q -- "-P "; then
  "$ZIPALIGN" -c -p -P 16 4 "$FINAL_APK"
else
  "$ZIPALIGN" -c -p 4 "$FINAL_APK"
fi

if command -v unzip >/dev/null 2>&1; then
  unzip -tq "$FINAL_APK"
fi

VERIFY_DEFAULT="$("$APKSIGNER" verify --verbose --print-certs "$FINAL_APK" 2>&1)"
echo "=== apksigner verify --verbose --print-certs ==="
echo "$VERIFY_DEFAULT"
echo "$VERIFY_DEFAULT" | grep -q "Verifies"
echo "$VERIFY_DEFAULT" | grep -q "Verified using v2 scheme (APK Signature Scheme v2): true"
echo "$VERIFY_DEFAULT" | grep -q "Verified using v3 scheme (APK Signature Scheme v3): true"

VERIFY_ALL="$("$APKSIGNER" verify --verbose --min-sdk-version 21 --print-certs "$FINAL_APK" 2>&1)"
echo "=== apksigner verify (--min-sdk-version 21 for v1+v2+v3) ==="
echo "$VERIFY_ALL"
echo "$VERIFY_ALL" | grep -q "Verified using v1 scheme (JAR signing): true"
echo "$VERIFY_ALL" | grep -q "Verified using v2 scheme (APK Signature Scheme v2): true"
echo "$VERIFY_ALL" | grep -q "Verified using v3 scheme (APK Signature Scheme v3): true"

# 5. Assert APK SHA-256 certificate digest matches signingConfigs.release keystore
if command -v keytool >/dev/null 2>&1; then
  KS_SHA256="$(keytool -list -v -keystore "$STORE_FILE" -storepass "$STORE_PASS" -alias "$KEY_ALIAS" 2>/dev/null \
    | grep -i "SHA256:" | head -n 1 | sed -E 's/.*SHA256:[[:space:]]*//' | tr -d ':' | tr '[:upper:]' '[:lower:]')"
  APK_SHA256="$(echo "$VERIFY_DEFAULT" \
    | grep -i "certificate SHA-256 digest:" | head -n 1 | sed -E 's/.*digest:[[:space:]]*//' | tr -d ':' | tr '[:upper:]' '[:lower:]')"
  echo "Keystore SHA-256: $KS_SHA256"
  echo "APK Cert SHA-256: $APK_SHA256"
  if [ -n "$KS_SHA256" ] && [ -n "$APK_SHA256" ] && [ "$KS_SHA256" != "$APK_SHA256" ]; then
    echo "ERROR: APK certificate SHA-256 does NOT match release keystore!"
    exit 1
  fi
fi

# 6. Record file checksum & size for safe transfer verification
if command -v sha256sum >/dev/null 2>&1; then
  sha256sum "$FINAL_APK" | tee "${FINAL_APK}.sha256"
fi
ls -lh "$FINAL_APK"

# 7. Optional AAB verification if bundleRelease output exists
if [ -f "$AAB_FILE" ]; then
  echo "=== Verifying AAB bundle: $AAB_FILE ==="
  if command -v jarsigner >/dev/null 2>&1; then
    jarsigner -verify "$AAB_FILE"
  fi
  if command -v sha256sum >/dev/null 2>&1; then
    sha256sum "$AAB_FILE" | tee "${AAB_FILE}.sha256"
  fi
  ls -lh "$AAB_FILE"
fi

echo "✅ Verified aligned and signed release artifacts."
echo "ℹ️  Optional device install check: adb install -r \"$FINAL_APK\""
if [ -f "$AAB_FILE" ]; then
  echo "ℹ️  Optional AAB check (Play App Signing): bundletool build-apks --bundle=\"$AAB_FILE\" --output=/tmp/app.apks"
fi
