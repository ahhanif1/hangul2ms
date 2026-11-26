# Sideloads the Hangul HWP Office Web Add-in into Microsoft Word Desktop
$ErrorActionPreference = "Stop"

$workspaceDir = "D:\hangul2ms\word_addin_publishable"
$manifestPath = Join-Path $workspaceDir "manifest.xml"

# Create a local Trusted Add-in Catalog directory
$catalogDir = [System.IO.Path]::Combine($env:LOCALAPPDATA, "Microsoft\Office\AddinCatalog")
if (-not (Test-Path $catalogDir)) {
    New-Item -ItemType Directory -Path $catalogDir -Force | Out-Null
}

Write-Host ">>> Step 1: Copying manifest.xml to local Add-in Catalog..."
$targetManifest = Join-Path $catalogDir "HangulWordAddIn_Manifest.xml"
Copy-Item -Path $manifestPath -Destination $targetManifest -Force
Write-Host "  Manifest copied to: $targetManifest"

Write-Host ">>> Step 2: Registering catalog in Microsoft Word WEF (Web Extension Framework)..."
$catalogGuid = "{b7c84521-9d2e-4b13-8e7f-3a5c1f09e864}"
$regKey = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$catalogGuid"

if (-not (Test-Path $regKey)) {
    New-Item -Path $regKey -Force | Out-Null
}

Set-ItemProperty -Path $regKey -Name "Id" -Value $catalogGuid
Set-ItemProperty -Path $regKey -Name "Url" -Value $catalogDir
Set-ItemProperty -Path $regKey -Name "Flags" -Value 1 -Type DWord

Write-Host "  Registry updated: TrustedCatalogs -> $catalogDir"

Write-Host @"

================================================================================
[SUCCESS] Office Web Add-in Sideloaded for Microsoft Word!
================================================================================
How to test in Microsoft Word:
1. Start the local server:
   Run: D:\hangul2ms\word_addin_publishable\run_server.bat

2. Open Microsoft Word:
   - Go to: [삽입 (Insert)] -> [내 추가 기능 (My Add-ins)] -> [공유 폴더 (Shared Folder)]
   - You will see: "Hangul (HWP) Editor & Converter"
   - Click "추가 (Add)"!

3. You will now see the [한글 문서 (HWP)] tab right on the Word Ribbon bar!
================================================================================
"@
