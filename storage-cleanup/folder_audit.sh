#!/bin/bash

BOLD='\033[1m'
CYAN='\033[0;36m'
YELLOW='\033[1;33m'
GREEN='\033[0;32m'
RED='\033[0;31m'
DIM='\033[2m'
NC='\033[0m'

usage() {
  echo "Usage: $(basename "$0") <folder_path> [min_file_size_mb]"
  echo ""
  echo "Investigate disk usage inside a folder and highlight removable/regenerable directories."
  echo ""
  echo "Arguments:"
  echo "  folder_path        Directory to inspect (e.g. ~/code, ~/Downloads)"
  echo "  min_file_size_mb   Minimum file size in MB for large file scan (default: 100)"
  exit 1
}

if [ -z "$1" ] || [ "$1" = "-h" ] || [ "$1" = "--help" ]; then
  usage
fi

# Expand leading ~ if passed quoted
RAW_PATH="$1"
case "$RAW_PATH" in
  "~")   RAW_PATH="$HOME" ;;
  "~/"*) RAW_PATH="$HOME/${RAW_PATH#~/}" ;;
esac

if [ ! -d "$RAW_PATH" ]; then
  echo -e "${RED}Error: Directory not found: $1${NC}" >&2
  exit 1
fi

TARGET_DIR=$(cd "$RAW_PATH" 2>/dev/null && pwd)
MIN_FILE_MB="${2:-100}"
if ! [[ "$MIN_FILE_MB" =~ ^[0-9]+$ ]]; then
  echo -e "${RED}Error: min_file_size_mb must be a positive integer.${NC}" >&2
  exit 1
fi

TOTAL_SIZE=$(du -sh "$TARGET_DIR" 2>/dev/null | cut -f1)

echo -e "${BOLD}${CYAN}====================================================${NC}"
echo -e "${BOLD}${CYAN}          FOLDER STORAGE AUDIT (READ-ONLY)          ${NC}"
echo -e "${BOLD}${CYAN}====================================================${NC}"
echo -e "Target     : ${BOLD}${TARGET_DIR}${NC}"
echo -e "Total Size : ${GREEN}${TOTAL_SIZE}${NC}"

echo -e "\n${BOLD}${YELLOW}1. IMMEDIATE SUBFOLDERS (DEPTH 1)${NC}"
du -h -d 1 "$TARGET_DIR" 2>/dev/null | sort -hr | awk -F'\t' -v root="$TARGET_DIR" '$2 != root {print}'

echo -e "\n${BOLD}${YELLOW}2. TOP 20 LARGEST NESTED FOLDERS (DEPTH <= 3)${NC}"
echo -e "${DIM}Scanning...${NC}"
du -h -d 3 "$TARGET_DIR" 2>/dev/null | sort -hr | awk -F'\t' -v root="$TARGET_DIR" '$2 != root {print}' | head -n 20

echo -e "\n${BOLD}${YELLOW}3. REMOVABLE / REGENERABLE DEV & CACHE FOLDERS${NC}"
echo -e "${DIM}Scanning for dependencies, build outputs, and caches...${NC}"

# Pruned find avoids descending into matched folders (faster + no double counting)
CLEANABLE_PATHS=$(find "$TARGET_DIR" -type d \( \
  -name "node_modules" -o \
  -name "Pods" -o \
  -name "DerivedData" -o \
  -name ".gradle" -o \
  -name ".next" -o \
  -name ".nuxt" -o \
  -name ".turbo" -o \
  -name ".parcel-cache" -o \
  -name ".vite" -o \
  -name ".svelte-kit" -o \
  -name ".astro" -o \
  -name ".venv" -o \
  -name "venv" -o \
  -name "__pycache__" -o \
  -name ".pytest_cache" -o \
  -name ".mypy_cache" -o \
  -name ".ruff_cache" -o \
  -name ".terraform" -o \
  -name ".build" -o \
  -name "dist" -o \
  -name "build" -o \
  -name "coverage" -o \
  -name ".nyc_output" -o \
  -name "xcuserdata" -o \
  -name ".cache" -o \
  -name "tmp" \
\) -prune 2>/dev/null)

if [ -z "$CLEANABLE_PATHS" ]; then
  echo "No common removable build/dependency folders found."
else
  # Measure sizes in KB for accurate sorting and totaling without temp files
  MEASURED=$(printf '%s\n' "$CLEANABLE_PATHS" | while IFS= read -r dir; do
    [ -n "$dir" ] && du -sk "$dir" 2>/dev/null
  done)

  if [ -z "$MEASURED" ]; then
    echo "No readable removable folders found."
  else
    echo -e "\n${BOLD}Summary by Folder Type:${NC}"
    printf '%s\n' "$MEASURED" | awk '
      {
        kb = $1
        path = $0
        sub(/^[0-9]+[[:space:]]+/, "", path)
        n = split(path, parts, "/")
        name = parts[n]
        sum[name] += kb
        cnt[name] += 1
        total_kb += kb
      }
      END {
        for (k in sum) {
          printf "%d\t%s\t%d\n", sum[k], k, cnt[k]
        }
        printf "TOTAL\t%d\n", total_kb
      }
    ' | sort -rn | awk -F'\t' '
      function fmt(kb) {
        if (kb >= 1048576) return sprintf("%.1fG", kb / 1048576)
        if (kb >= 1024)    return sprintf("%.1fM", kb / 1024)
        return sprintf("%dK", kb)
      }
      $1 == "TOTAL" {
        total = fmt($2)
        next
      }
      {
        printf "  %-20s (%3d dirs) : %s\n", $2, $3, fmt($1)
      }
      END {
        printf "\n  Total potentially reclaimable : %s\n", total
      }
    '

    echo -e "\n${BOLD}Top 20 Largest Removable Folders:${NC}"
    printf '%s\n' "$MEASURED" | sort -rn | head -n 20 | awk '
      function fmt(kb) {
        if (kb >= 1048576) return sprintf("%.1fG", kb / 1048576)
        if (kb >= 1024)    return sprintf("%.1fM", kb / 1024)
        return sprintf("%dK", kb)
      }
      {
        kb = $1
        path = $0
        sub(/^[0-9]+[[:space:]]+/, "", path)
        printf "  %-8s %s\n", fmt(kb), path
      }
    '
  fi
fi

echo -e "\n${BOLD}${YELLOW}4. LARGEST INDIVIDUAL FILES (> ${MIN_FILE_MB}MB)${NC}"
LARGE_FILES=$(find "$TARGET_DIR" -type f -size "+${MIN_FILE_MB}M" -exec du -h {} + 2>/dev/null | sort -hr | head -n 20)
if [ -z "$LARGE_FILES" ]; then
  echo "No files larger than ${MIN_FILE_MB}MB found."
else
  printf '%s\n' "$LARGE_FILES"
fi

echo -e "\n${BOLD}${YELLOW}5. NOTES ON SAFE REMOVAL${NC}"
echo -e "  - ${GREEN}node_modules, Pods, DerivedData, .gradle, .next, dist, build, .venv, .cache${NC}"
echo -e "    can generally be deleted and regenerated (e.g. npm/pnpm install, pod install, xcodebuild)."
echo -e "  - Inspect ${YELLOW}dist / build / tmp${NC} if any project stores non-generated assets there."
echo -e "  - To remove a specific folder: ${DIM}rm -rf \"/path/to/folder\"${NC}"

echo -e "\n${BOLD}${CYAN}====================================================${NC}"
echo -e "${BOLD}Audit complete. No files were modified or deleted.${NC}"
