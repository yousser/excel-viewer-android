#!/bin/sh
# Writes FileLimits.java from app.conf. Usage: gen-limits.sh ROOT OUTDIR
# The file goes to OUTDIR/com/hyv/excelviewer/FileLimits.java; build.sh and test.sh compile it with the sources.
set -e
ROOT="$1"
OUTDIR="$2"
. "$ROOT/app.conf"
for name in MAX_FILE_BYTES MAX_PART_BYTES MAX_TOTAL_BYTES; do
  eval "value=\$$name"
  case "$value" in
    ''|*[!0-9]*) echo "gen-limits.sh: $name in app.conf must be a whole number" >&2; exit 1 ;;
  esac
done
DIR="$OUTDIR/com/hyv/excelviewer"
mkdir -p "$DIR"
cat > "$DIR/FileLimits.java" <<JAVA
// Generated from app.conf by gen-limits.sh. Do not edit.
package com.hyv.excelviewer;

public final class FileLimits {
    private FileLimits() { }

    public static final int MAX_FILE_BYTES = $MAX_FILE_BYTES;
    public static final int MAX_PART_BYTES = $MAX_PART_BYTES;
    public static final long MAX_TOTAL_BYTES = ${MAX_TOTAL_BYTES}L;
}
JAVA
