#!/bin/bash
# Builds the debug APK without Gradle. Usage: build.sh
set -euo pipefail
ROOT="${ROOT:-$(cd "$(dirname "$0")" && pwd)}"
SDK="${ANDROID_HOME:?build.sh: set ANDROID_HOME to the Android SDK folder}"
JDK="${JDK:-${JAVA_HOME:-}}"
if [ -z "$JDK" ]; then
  JAVAC_BIN="$(command -v javac || true)"
  if [ -z "$JAVAC_BIN" ]; then echo "build.sh: set JAVA_HOME to a JDK folder" >&2; exit 1; fi
  JDK="$(dirname "$(dirname "$JAVAC_BIN")")"
fi
BT=$SDK/build-tools/35.0.0
PLAT=$SDK/platforms/android-35/android.jar
KS="${KS:-}"
# Signing needs a real keystore and its passwords. There is no fallback key:
# every version must be signed with the same key so it installs over the last.
if [ -z "$KS" ] || [ ! -f "$KS" ]; then
  echo "build.sh: KS must point to the signing keystore file" >&2; exit 1
fi
: "${ANDROID_KEYSTORE_PASSWORD:?build.sh: the keystore password is not set}"
: "${ANDROID_KEY_PASSWORD:?build.sh: the key password is not set}"
: "${ANDROID_KEY_ALIAS:?build.sh: the key alias is not set}"
export JAVA_HOME=$JDK
export PATH=$JDK/bin:$PATH
. "$ROOT/app.conf"
OUT=$ROOT/build
rm -rf "$OUT"; mkdir -p "$OUT/classes" "$OUT/gen"
sh "$ROOT/gen-limits.sh" "$ROOT" "$OUT/gen"
# Resources come first: aapt2 writes the R class that the Java sources use.
"$BT/aapt2" compile --dir "$ROOT/res" -o "$OUT/res.zip"
"$BT/aapt2" link -o "$OUT/base.apk" --manifest "$ROOT/AndroidManifest.xml" -I "$PLAT" \
    --java "$OUT/gen" --min-sdk-version 24 --target-sdk-version 35 --version-code "$VERSION_CODE" --version-name "$VERSION_NAME" "$OUT/res.zip"
find "$ROOT/src" -name '*.java' > "$OUT/sources.txt"
find "$OUT/gen" -name '*.java' >> "$OUT/sources.txt"
javac -encoding UTF-8 --release 8 -classpath "$PLAT" -d "$OUT/classes" @"$OUT/sources.txt"
(cd "$OUT/classes" && find . -name '*.class' | sort > "$OUT/classlist.txt")
"$BT/d8" --release --min-api 24 --lib "$PLAT" --output "$OUT" $(sed "s#^\./#$OUT/classes/#" "$OUT/classlist.txt")
(cd "$OUT" && python3 -I -c "import zipfile;z=zipfile.ZipFile('base.apk','a',zipfile.ZIP_DEFLATED);z.write('classes.dex','classes.dex');z.close()")
"$BT/zipalign" -f -p 4 "$OUT/base.apk" "$OUT/aligned.apk"
# Passwords come from the environment (env: form), never from the command line.
"$BT/apksigner" sign --ks "$KS" --ks-pass env:ANDROID_KEYSTORE_PASSWORD --key-pass env:ANDROID_KEY_PASSWORD \
    --ks-key-alias "$ANDROID_KEY_ALIAS" --out "$OUT/excel-viewer-debug.apk" "$OUT/aligned.apk"
"$BT/apksigner" verify --verbose "$OUT/excel-viewer-debug.apk"
echo "APK: $OUT/excel-viewer-debug.apk"
