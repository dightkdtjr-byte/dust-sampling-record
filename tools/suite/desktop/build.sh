#!/bin/bash
# LABVAULT.exe 만들기: bash tools/suite/desktop/build.sh <LABVAULT.html> <결과 폴더>   (먼저 저장소 맨 위에서 npm ci)
# 회사 양식이 들어 있으므로 결과물은 저장소·릴리스에 올리지 않는다
set -e
D=$(cd "$(dirname "$0")" && pwd); TOP=$(cd "$D/../../.." && pwd); H=$(realpath "$1"); mkdir -p "$2"; O=$(realpath "$2"); B=$O/exe; rm -rf "$B"; mkdir -p "$B/app"
cp "$D"/*.cjs "$D"/ask.html "$D"/icon.png "$D"/package.json "$B/app/"; cp "$H" "$B/app/LABVAULT.html"
V=$(node -p "require('$TOP/node_modules/electron/package.json').version")
cat > "$B/c.json" <<J
{ "appId": "labvault.desktop", "productName": "LABVAULT", "electronVersion": "$V", "electronLanguages": ["ko", "en-US"], "directories": { "output": "$B/out", "buildResources": "$B/app" },
  "files": ["**/*"], "npmRebuild": false, "win": { "target": ["portable"], "icon": "$B/app/icon.png" }, "portable": { "artifactName": "LABVAULT.exe" } }
J
cd "$TOP" && npx electron-builder --win portable --x64 --publish never --projectDir "$B/app" --config "$B/c.json"
mv "$B/out/LABVAULT.exe" "$O/LABVAULT.exe"; rm -rf "$B"
