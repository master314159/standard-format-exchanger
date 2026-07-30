param(
    [string]$LicensedPack = "",
    [string]$Python = "",
    [string]$Node = "",
    [int]$MaxPackageMB = 80
)

$ErrorActionPreference = "Stop"
$WebRoot = Split-Path -Parent $PSScriptRoot
$ProjectRoot = Split-Path -Parent $WebRoot
$Version = "1.3.6"
$DistParent = Join-Path $ProjectRoot "dist-web"
$DistRoot = Join-Path $DistParent "gongwen-formatter-static-web-v$Version-private"
$ZipPath = Join-Path $DistParent "gongwen-formatter-static-web-v$Version-private.zip"
if (-not $LicensedPack) { $LicensedPack = Join-Path $ProjectRoot ".build\licensed-fonts" }
if (-not $Python) { $Python = Join-Path $ProjectRoot ".build\venv38\Scripts\python.exe" }
if (-not $Node) {
    $BundledNode = "C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe"
    if (Test-Path -LiteralPath $BundledNode) { $Node = $BundledNode }
    else { $Node = (Get-Command node -ErrorAction SilentlyContinue).Source }
}
if (-not (Test-Path -LiteralPath $Python)) { throw "Private build Python runtime not found." }
if (-not $Node -or -not (Test-Path -LiteralPath $Node)) { throw "Node.js runtime not found for IE 11 compatibility build." }
if (-not (Test-Path -LiteralPath (Join-Path $LicensedPack "licensed-fonts-manifest.json"))) { throw "Validated licensed font pack not found." }
if (-not (Test-Path -LiteralPath (Join-Path $WebRoot "node_modules\jszip\dist\jszip.min.js"))) { throw "Web dependencies are missing. Run pnpm install first." }

$ResolvedParent = [System.IO.Path]::GetFullPath($DistParent).TrimEnd('\') + '\'
$ResolvedRoot = [System.IO.Path]::GetFullPath($DistRoot)
if (-not $ResolvedRoot.StartsWith($ResolvedParent, [System.StringComparison]::OrdinalIgnoreCase)) { throw "Unsafe output path." }
if (Test-Path -LiteralPath $DistRoot) { Remove-Item -LiteralPath $DistRoot -Recurse -Force }
New-Item -ItemType Directory -Force -Path (Join-Path $DistRoot "vendor") | Out-Null
Copy-Item -LiteralPath (Join-Path $WebRoot "src\assets") -Destination (Join-Path $DistRoot "assets") -Recurse -Force
Copy-Item -LiteralPath (Join-Path $WebRoot "src\index.html") -Destination $DistRoot
Copy-Item -LiteralPath (Join-Path $WebRoot "src\styles.css") -Destination $DistRoot
Copy-Item -LiteralPath (Join-Path $WebRoot "src\styles-legacy.css") -Destination $DistRoot
Copy-Item -LiteralPath (Join-Path $WebRoot "src\compat-bootstrap.js") -Destination $DistRoot
Copy-Item -LiteralPath (Join-Path $WebRoot "src\engine.js") -Destination $DistRoot
Copy-Item -LiteralPath (Join-Path $WebRoot "src\app.js") -Destination $DistRoot
Copy-Item -LiteralPath (Join-Path $WebRoot "node_modules\jszip\dist\jszip.min.js") -Destination (Join-Path $DistRoot "vendor\jszip.min.js")
Copy-Item -LiteralPath (Join-Path $WebRoot "node_modules\jszip\LICENSE.markdown") -Destination (Join-Path $DistRoot "vendor\LICENSE-JSZip.md")
Copy-Item -LiteralPath (Join-Path $WebRoot "node_modules\lie\dist\lie.polyfill.min.js") -Destination (Join-Path $DistRoot "vendor\promise-polyfill.min.js")
Copy-Item -LiteralPath (Join-Path $WebRoot "node_modules\lie\license.md") -Destination (Join-Path $DistRoot "vendor\LICENSE-Promise-Polyfill.md")
Copy-Item -LiteralPath (Join-Path $WebRoot "README.md") -Destination (Join-Path $DistRoot "README.md")
Copy-Item -LiteralPath (Join-Path $ProjectRoot "THIRD_PARTY_NOTICES.md") -Destination (Join-Path $DistRoot "THIRD_PARTY_NOTICES.md")

$Fallback = Join-Path $ProjectRoot "src\gongwen_formatter\assets\fonts\GongwenAssistantSerif-SemiBold.ttf"
$FontBundleArguments = @(
    (Join-Path $PSScriptRoot "build_font_bundle.py"),
    "--licensed-pack", $LicensedPack,
    "--fallback-font", $Fallback,
    "--output", (Join-Path $DistRoot "private-fonts.js")
)
$TemplateFontManifest = Join-Path $LicensedPack "template-fonts\template-fonts-manifest.json"
if (Test-Path -LiteralPath $TemplateFontManifest) {
    $FontBundleArguments += @("--template-font-manifest", $TemplateFontManifest)
}
& $Python @FontBundleArguments
if ($LASTEXITCODE -ne 0) { throw "Private web font bundle generation failed." }

& $Node (Join-Path $PSScriptRoot "build_legacy.cjs") (Join-Path $WebRoot "src") $DistRoot
if ($LASTEXITCODE -ne 0) { throw "IE 11 compatibility conversion failed." }

$LicenseRoot = Join-Path $DistRoot "font-licenses"
New-Item -ItemType Directory -Force -Path $LicenseRoot | Out-Null
Copy-Item -LiteralPath (Join-Path $ProjectRoot "src\gongwen_formatter\assets\fonts\LICENSE-NotoSerifSC.txt") -Destination $LicenseRoot
"This private static web package contains user-supplied licensed fonts. Use only on the authorized computer; do not publish or redistribute." | Set-Content -LiteralPath (Join-Path $LicenseRoot "PRIVATE-LICENSED-FONTS-ONLY.txt") -Encoding ASCII

$ManifestPath = Join-Path $DistRoot "file-hashes.json"
$Hashes = Get-ChildItem -LiteralPath $DistRoot -Recurse -File | ForEach-Object {
    [pscustomobject]@{ File = $_.FullName.Substring($DistRoot.Length + 1); SHA256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $_.FullName).Hash.ToLowerInvariant() }
}
$Hashes | ConvertTo-Json | Set-Content -LiteralPath $ManifestPath -Encoding UTF8
if (Test-Path -LiteralPath $ZipPath) { Remove-Item -LiteralPath $ZipPath -Force }
Compress-Archive -LiteralPath $DistRoot -DestinationPath $ZipPath -CompressionLevel Optimal
$ReleaseSize = (Get-Item -LiteralPath $ZipPath).Length
if ($ReleaseSize -gt ($MaxPackageMB * 1MB)) {
    throw "Static web package exceeds $MaxPackageMB MB: $([Math]::Round($ReleaseSize / 1MB, 2)) MB"
}
Write-Output "Static web build completed: $DistRoot"
Write-Output "Package: $ZipPath ($([Math]::Round($ReleaseSize / 1MB, 2)) MB)"
