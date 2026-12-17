#!/bin/bash

BOLD='\033[1m'
CYAN='\033[0;36m'
YELLOW='\033[1;33m'
GREEN='\033[0;32m'
DIM='\033[2m'
NC='\033[0m'

echo -e "${BOLD}${CYAN}====================================================${NC}"
echo -e "${BOLD}${CYAN}           MAC STORAGE AUDIT (READ-ONLY)            ${NC}"
echo -e "${BOLD}${CYAN}====================================================${NC}"

echo -e "\n${BOLD}${YELLOW}1. OVERALL DISK SPACE & APFS VOLUMES${NC}"
df -h | awk 'NR==1 || $NF=="/" || $NF ~ /^\/System\/Volumes\// || $NF ~ /CoreSimulator/'
echo -e "${DIM}Note: /System/Volumes/VM holds swap & sleepimage (rebooting clears swap).${NC}"
echo -e "${DIM}      /System/Volumes/Data holds Users, Applications, Library, /private, etc.${NC}"

echo -e "\n${BOLD}${YELLOW}2. ENTIRE DISK BREAKDOWN (/System/Volumes/Data)${NC}"
echo "Scanning entire Data volume (this may take 1-4 minutes)..."
DATA_ROOT="/System/Volumes/Data"
if [ ! -d "$DATA_ROOT" ]; then
  DATA_ROOT="/"
fi
DATA_DU=$(du -xh -d 2 "$DATA_ROOT" 2>/dev/null)

echo -e "\n${BOLD}2a. Top-level folders:${NC}"
printf '%s\n' "$DATA_DU" | awk -F'\t' -v root="$DATA_ROOT" '
  {
    path = $2
    if (path == root) { print; next }
    rel = path
    sub("^" root "/?", "", rel)
    if (rel !~ /\//) print
  }
' | sort -hr

echo -e "\n${BOLD}2b. Top 25 largest folders across the entire disk (depth <= 2):${NC}"
printf '%s\n' "$DATA_DU" | awk -F'\t' -v root="$DATA_ROOT" '$2 != root {print}' | sort -hr | head -n 25

echo -e "\n${BOLD}${YELLOW}3. TOP 20 LARGEST FOLDERS IN YOUR HOME DIRECTORY (~)${NC}"
echo "Scanning ~ (depth <= 2)..."
du -h -d 2 ~ 2>/dev/null | sort -hr | awk -F'\t' -v home="$HOME" '$2 != home {print}' | head -n 20

echo -e "\n${BOLD}${YELLOW}4. SAFE-TO-CLEAN CACHES, LOGS & DOWNLOADS${NC}"
TARGETS=(
  "$HOME/Library/Caches|User App Caches"
  "$HOME/Library/Logs|Application Logs"
  "$HOME/.Trash|Trash Bin"
  "$HOME/Downloads|Downloads Folder"
  "$HOME/Library/Application Support/MobileSync/Backup|Old iPhone/iPad Backups"
  "$HOME/Library/Containers/com.apple.mail/Data/Library/Mail Downloads|Mail Attachments Cache"
  "$HOME/Library/Messages/Attachments|iMessage Attachments"
  "$HOME/Library/CloudStorage|Cloud Storage Local Cache"
  "/Library/Caches|System Caches (/Library/Caches)"
  "/private/var/log|System Logs (/private/var/log)"
)

for item in "${TARGETS[@]}"; do
  path="${item%%|*}"
  label="${item#*|}"
  if [ -d "$path" ]; then
    size=$(du -sh "$path" 2>/dev/null | cut -f1)
    printf "%-48s : ${GREEN}%s${NC}\n" "$label" "$size"
  fi
done

echo -e "\n${BOLD}${YELLOW}5. DEVELOPER, AI & PACKAGE MANAGER CACHES${NC}"
DEV_TARGETS=(
  "$HOME/Library/Developer/Xcode/DerivedData|Xcode DerivedData"
  "$HOME/Library/Developer/Xcode/Archives|Xcode Archives"
  "$HOME/Library/Developer/CoreSimulator/Devices|iOS Simulator Devices"
  "/Library/Developer/CoreSimulator|System CoreSimulator Runtimes/Images"
  "$HOME/.android|Android SDK / AVDs"
  "$HOME/.gradle/caches|Gradle Caches"
  "$HOME/.npm|npm Cache"
  "$HOME/Library/pnpm|pnpm Store"
  "$HOME/Library/Caches/Homebrew|Homebrew Cache"
  "$HOME/Library/Containers/com.docker.docker|Docker Disk Image"
  "$HOME/.ollama|Ollama Local Models"
  "$HOME/.cache/huggingface|HuggingFace Models"
  "$HOME/.rbenv|rbenv Versions"
  "$HOME/.nodenv|nodenv Versions"
  "$HOME/.hermes|Hermes Cache"
  "$HOME/.gemini|Gemini CLI Cache"
)

for item in "${DEV_TARGETS[@]}"; do
  path="${item%%|*}"
  label="${item#*|}"
  if [ -d "$path" ]; then
    size=$(du -sh "$path" 2>/dev/null | cut -f1)
    printf "%-48s : ${GREEN}%s${NC}\n" "$label" "$size"
  fi
done

if command -v xcrun >/dev/null 2>&1; then
  echo -e "\n${BOLD}Installed Simulator Runtimes (xcrun simctl runtime list):${NC}"
  xcrun simctl runtime list 2>/dev/null | head -n 30
fi

echo -e "\n${BOLD}${YELLOW}6. LARGEST INDIVIDUAL FILES (> 500MB) ACROSS ENTIRE DISK${NC}"
find "$DATA_ROOT" -xdev -type f -size +500M -exec du -h {} + 2>/dev/null | sort -hr | head -n 25

echo -e "\n${BOLD}${YELLOW}7. LOCAL TIME MACHINE SNAPSHOTS${NC}"
snapshots=$(tmutil listlocalsnapshots / 2>/dev/null)
if [ -z "$snapshots" ]; then
  echo "No local snapshots found."
else
  echo "$snapshots"
fi

echo -e "\n${BOLD}${CYAN}====================================================${NC}"
echo -e "${BOLD}Audit complete. No files were modified or deleted.${NC}"
