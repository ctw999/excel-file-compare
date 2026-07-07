$ErrorActionPreference = "Stop"

Write-Host "Building Windows package for 业务单元数据比对工具..." -ForegroundColor Cyan

npm install
npm run build
npm run tauri -- build

Write-Host ""
Write-Host "Windows bundles are generated under:" -ForegroundColor Green
Write-Host "src-tauri\target\release\bundle"
