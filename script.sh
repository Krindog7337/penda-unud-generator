#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"

INPUT=""
OUTPUT=""
REF_DOC="$SCRIPT_DIR/reference.docx"
REF_EXPLICIT=0
LUA_FILTER="$SCRIPT_DIR/filter.lua"
REF_SCRIPT="$SCRIPT_DIR/reference_format.py"
POST_SCRIPT="$SCRIPT_DIR/postprocess.py"
UPDATE_REF=0

usage() {
  cat <<EOF
Usage: $(basename "$0") [OPTIONS] [INPUT.md] [OUTPUT.docx]

Convert a Markdown file to a formatted Word (.docx) document.

Options:
  -i, --input FILE         Input Markdown file (default: demo.md)
  -o, --output FILE        Output .docx file (default: output/<input_name>.docx)
  -r, --reference FILE     Reference .docx template (default: reference.docx)
  -f, --filter FILE        Pandoc Lua filter (default: filter.lua)
      --update-reference   Also overwrite the reference .docx with patched styles
  -h, --help               Show this help message and exit

Examples:
  $(basename "$0")
  $(basename "$0") laporan.md
  $(basename "$0") -i laporan.md -o output/laporan_final.docx
EOF
}

die() {
  echo "Error: $*" >&2
  exit 1
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    -h|--help)
      usage
      exit 0
      ;;
    -i|--input)
      [[ $# -ge 2 && -n "$2" ]] || die "Missing value for $1"
      INPUT="$2"
      shift 2
      ;;
    -o|--output)
      [[ $# -ge 2 && -n "$2" ]] || die "Missing value for $1"
      OUTPUT="$2"
      shift 2
      ;;
    -r|--reference)
      [[ $# -ge 2 && -n "$2" ]] || die "Missing value for $1"
      REF_DOC="$2"
      REF_EXPLICIT=1
      shift 2
      ;;
    -f|--filter)
      [[ $# -ge 2 && -n "$2" ]] || die "Missing value for $1"
      LUA_FILTER="$2"
      shift 2
      ;;
    --update-reference)
      UPDATE_REF=1
      shift
      ;;
    -*)
      die "Unknown option: $1 (run with --help for usage)"
      ;;
    *)
      if [[ -z "$INPUT" ]]; then
        INPUT="$1"
      elif [[ -z "$OUTPUT" ]]; then
        OUTPUT="$1"
      else
        die "Unexpected positional argument: $1"
      fi
      shift
      ;;
  esac
done

# ------------------------------------------------------------------
# Dependency checks
# ------------------------------------------------------------------
if ! command -v pandoc >/dev/null 2>&1; then
  die "pandoc is not installed or not in PATH. Install Pandoc >= 3.0 (https://pandoc.org/installing.html)."
fi

PANDOC_VER="$(pandoc --version | awk 'NR==1 {print $2}')"
PANDOC_MAJOR="${PANDOC_VER%%.*}"
if [[ -z "$PANDOC_MAJOR" || ! "$PANDOC_MAJOR" =~ ^[0-9]+$ || "$PANDOC_MAJOR" -lt 3 ]]; then
  die "Pandoc >= 3.0 is required (found: ${PANDOC_VER:-unknown})."
fi

PYTHON_BIN=""
for candidate in python3 python; do
  if command -v "$candidate" >/dev/null 2>&1; then
    if "$candidate" -c "import sys; sys.exit(0 if sys.version_info[0] == 3 else 1)" >/dev/null 2>&1; then
      PYTHON_BIN="$candidate"
      break
    fi
  fi
done

if [[ -z "$PYTHON_BIN" ]]; then
  die "Python 3 is required but was not found in PATH."
fi

if ! "$PYTHON_BIN" -c "import re, sys, zipfile, shutil, os" >/dev/null 2>&1; then
  die "Python 3 is missing required standard library modules (re, sys, zipfile, shutil, os)."
fi

# ------------------------------------------------------------------
# Resolve defaults & validate input files
# ------------------------------------------------------------------
if [[ -z "$INPUT" ]]; then
  INPUT="$SCRIPT_DIR/demo.md"
fi

[[ -f "$INPUT" ]] || die "Input file not found: $INPUT"
if [[ "$REF_EXPLICIT" -eq 1 ]]; then
  [[ -f "$REF_DOC" ]] || die "Reference file not found: $REF_DOC"
fi
[[ -f "$LUA_FILTER" ]] || die "Lua filter not found: $LUA_FILTER"
[[ -f "$REF_SCRIPT" ]] || die "Reference patch script not found: $REF_SCRIPT"
[[ -f "$POST_SCRIPT" ]] || die "Postprocess script not found: $POST_SCRIPT"

if [[ -z "$OUTPUT" ]]; then
  INPUT_BASE="$(basename -- "$INPUT")"
  INPUT_STEM="${INPUT_BASE%.*}"
  OUTPUT="$SCRIPT_DIR/output/${INPUT_STEM}.docx"
fi

mkdir -p -- "$(dirname -- "$OUTPUT")"

# ------------------------------------------------------------------
# Run pipeline
# ------------------------------------------------------------------
TMP_REF="$(mktemp "${TMPDIR:-/tmp}/md_to_penda_ref_XXXXXX.docx")"
trap 'rm -f -- "$TMP_REF"' EXIT

echo "[1/3] Patching reference styles..."
"$PYTHON_BIN" "$REF_SCRIPT" "$REF_DOC" "$TMP_REF"
if [[ "$UPDATE_REF" -eq 1 ]]; then
  cp -- "$TMP_REF" "$REF_DOC"
fi

HIGHLIGHT_FLAG="--no-highlight"
if pandoc --help | grep -q -- '--syntax-highlighting'; then
  HIGHLIGHT_FLAG="--syntax-highlighting=none"
fi

INPUT_DIR="$(cd -- "$(dirname -- "$INPUT")" && pwd)"
RESOURCE_PATH="$INPUT_DIR:$SCRIPT_DIR:$SCRIPT_DIR/assets"

echo "[2/3] Converting Markdown to DOCX..."
pandoc "$INPUT" \
  --reference-doc="$TMP_REF" \
  --lua-filter="$LUA_FILTER" \
  --resource-path="$RESOURCE_PATH" \
  "$HIGHLIGHT_FLAG" \
  -o "$OUTPUT"

echo "[3/3] Post-processing list indentation..."
"$PYTHON_BIN" "$POST_SCRIPT" "$OUTPUT"

echo "Done: $OUTPUT"
