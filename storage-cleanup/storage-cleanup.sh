cat << 'EOF' > ~/mac_storage_audit.sh
#!/bin/bash

# Colors for readable output
BOLD='\033[1m'
CYAN='\033[0;36m'
YELLOW='\033[1;33m'
GREEN='\033[0;32m'
NC='\033[0m' # No Color

echo -e "${BOLD}${CYAN}====================================================${NC}"
echo -e "${BOLD}${CYAN}           MAC STORAGE AUDIT (READ-ONLY)            ${NC}"
echo -e "${BOLD}${CYAN}====================================================${NC}"

# 1. Overall Disk Usage
echo -e "\n${BOLD}${YELLOW}1. OVERALL DISK SPACE${NC}"
df -h / | awk 'NR==1 || NR==2 {print $0}'

# 2. Top 15 Largest Folders in User Home Directory
echo -e "\n${BOLD}${YELLOW}2. TOP 15 LARGEST FOLDERS IN YOUR HOME DIRECTORY (~)${NC}"
echo "Scanning... (this may take 15-30 seconds)"
du -h -d 2 ~ 2>/dev/null | sort -hr | head -n 16 | tail -n 15

# 3. Common Safe-to-Clean Caches & Junk
echo -e "\n${BOLD}${YELLOW}3. SAFE-TO-CLEAN CACHES, LOGS & DOWNLOADS${NC}"
TARGETS=(
  "$HOME/Library/Caches|User App Caches"
  "$HOME/Library/Logs|Application Logs"
  "$HOME/.Trash|Trash Bin"
  "$HOME/Downloads|Downloads Folder"
  "$HOME/Library/Application Support/MobileSync/Backup|Old iPhone/iPad Backups"
  "$HOME/Library/Containers/com.apple.mail/Data/Library/Mail Downloads|Mail Attachments Cache"
  "$HOME/Library/Messages/Attachments|iMessage Attachments"
)

for item in "${TARGETS[@]}"; do
  IFS="|" read -r path label <<< "$item"
  if [ -d "$path" ]; then
    size=$(du -sh "$path" 2>/dev/null | cut -f1)
    printf "%-42s : ${GREEN}%s${NC}\n" "$label" "$size"
  fi
done

# 4. Developer & Power-User Bloat (If applicable)
echo -e "\n${BOLD}${YELLOW}4. DEVELOPER & PACKAGE MANAGER CACHES${NC}"
DEV_TARGETS=(
  "$HOME/Library/Developer/Xcode/DerivedData|Xcode DerivedData (Safe to delete)"
  "$HOME/Library/Developer/Xcode/Archives|Xcode Archives"
  "$HOME/Library/Developer/CoreSimulator/Devices|iOS Simulators"
  "$HOME/.npm|npm Cache"
  "$HOME/Library/Caches/yarn|Yarn Cache"
  "$HOME/Library/Caches/Homebrew|Homebrew Cache"
  "$HOME/.gradle/caches|Gradle Cache"
  "$HOME/Library/Containers/com.docker.docker|Docker Disk Image"
)

for item in "${DEV_TARGETS[@]}"; do
  IFS="|" read -r path label <<< "$item"
  if [ -d "$path" ]; then
    size=$(du -sh "$path" 2>/dev/null | cut -f1)
    printf "%-42s : ${GREEN}%s${NC}\n" "$label" "$size"
  fi
done

# 5. Top 15 Largest Single Files (> 500MB)
echo -e "\n${BOLD}${YELLOW}5. LARGEST INDIVIDUAL FILES (> 500MB)${NC}"
find ~ -type f -size +500M -exec du -h {} + 2>/dev/null | sort -hr | head -n 15

# 6. macOS Time Machine Local Snapshots
echo -e "\n${BOLD}${YELLOW}6. LOCAL TIME MACHINE SNAPSHOTS${NC}"
snapshots=$(tmutil listlocalsnapshots / 2>/dev/null)
if [ -z "$snapshots" ]; then
  echo "No local snapshots found."
else
  echo "$snapshots"
  echo -e "${CYAN}Tip: Local snapshots can consume tens of GBs as 'System Data'.${NC}"
fi

echo -e "\n${BOLD}${CYAN}====================================================${NC}"
echo -e "${BOLD}Audit complete. No files were modified or deleted.${NC}"
EOF

chmod +x ~/mac_storage_audit.sh
./mac_storage_audit.sh