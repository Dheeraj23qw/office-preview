#!/usr/bin/env bash
# Approach B measurement: convert every sample to PDF with headless LibreOffice and
# record wall time + peak RSS. Runs on Linux (used here inside WSL Ubuntu 24.04).
#
# Usage: LO=/path/to/program/soffice ./libreoffice-benchmark.sh <samples-dir> <out-dir>
# Writes <out-dir>/results.csv and <out-dir>/*.pdf
set -u
SRC=${1:?samples dir}
OUT=${2:?output dir}
LO=${LO:-soffice}
mkdir -p "$OUT/work" "$OUT/pdf"
PROFILE="file:///tmp/lo-bench-profile"
echo "file,bytes,mode,seconds,peak_rss_mb,exit,pdf_bytes" > "$OUT/results.csv"

# Warm the user profile once (first-ever start creates it and is unrepresentatively slow).
"$LO" -env:UserInstallation=$PROFILE --headless --convert-to pdf --outdir "$OUT/work" /dev/null >/dev/null 2>&1 || true

convert() { # $1=file $2=mode label
  local f=$1 name base start end rss code pdf
  name=$(basename "$f"); base="${name%.*}"
  rm -f "$OUT/work/$base.pdf"
  start=$(date +%s.%N)
  # /usr/bin/time is not always installed; poll VmHWM of the soffice.bin child instead.
  timeout 180 "$LO" -env:UserInstallation=$PROFILE --headless --norestore --convert-to pdf --outdir "$OUT/work" "$f" >/dev/null 2>&1 &
  local pid=$! peak=0
  while kill -0 $pid 2>/dev/null; do
    for p in $(pgrep -f "soffice.bin.*lo-bench-profile"); do
      v=$(awk '/VmHWM/{print $2}' /proc/$p/status 2>/dev/null); [ -n "$v" ] && [ "$v" -gt "$peak" ] && peak=$v
    done
    sleep 0.05
  done
  wait $pid; code=$?
  end=$(date +%s.%N)
  pdf=$(stat -c %s "$OUT/work/$base.pdf" 2>/dev/null || echo 0)
  [ "$pdf" != 0 ] && cp "$OUT/work/$base.pdf" "$OUT/pdf/$name.pdf"
  printf "%s,%s,%s,%.2f,%d,%s,%s\n" "$name" "$(stat -c %s "$f")" "$2" "$(echo "$end - $start" | bc)" $((peak / 1024)) $code $pdf | tee -a "$OUT/results.csv"
}

for f in "$SRC"/*.docx "$SRC"/*.pptx "$SRC"/*.xlsx; do
  [ -f "$f" ] && convert "$f" cold-process
done
