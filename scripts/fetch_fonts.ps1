param(
    [string]$Destination = "",
    [string]$Python = "python"
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
if (-not $Destination) {
    $Destination = Join-Path $ProjectRoot "src\gongwen_formatter\assets\fonts"
}
$Destination = [System.IO.Path]::GetFullPath($Destination)
New-Item -ItemType Directory -Force -Path $Destination | Out-Null

$TempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("gongwen-fonts-" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Force -Path $TempRoot | Out-Null

function Download-File([string]$Url, [string]$Path) {
    Invoke-WebRequest -UseBasicParsing -Uri $Url -OutFile $Path
    if (-not (Test-Path -LiteralPath $Path) -or (Get-Item -LiteralPath $Path).Length -eq 0) {
        throw "下载失败：$Url"
    }
}

function Fetch-ZipFont([string]$Url, [string]$ExpectedName, [string]$OutputName) {
    $ZipPath = Join-Path $TempRoot ([guid]::NewGuid().ToString("N") + ".zip")
    $ExtractPath = Join-Path $TempRoot ([guid]::NewGuid().ToString("N"))
    Download-File $Url $ZipPath
    Expand-Archive -LiteralPath $ZipPath -DestinationPath $ExtractPath -Force
    $Font = Get-ChildItem -LiteralPath $ExtractPath -Recurse -File | Where-Object { $_.Name -eq $ExpectedName } | Select-Object -First 1
    if (-not $Font) {
        throw "压缩包内未找到字体：$ExpectedName"
    }
    Copy-Item -LiteralPath $Font.FullName -Destination (Join-Path $Destination $OutputName) -Force
}

try {
    Fetch-ZipFont "https://github.com/adobe-fonts/source-han-serif/releases/download/2.003R/09_SourceHanSerifSC.zip" "SourceHanSerifSC-SemiBold.otf" "SourceHanSerifSC-SemiBold.otf"
    $NotoVariable = Join-Path $TempRoot "NotoSerifSC-VF.ttf"
    Download-File "https://raw.githubusercontent.com/google/fonts/main/ofl/notoserifsc/NotoSerifSC%5Bwght%5D.ttf" $NotoVariable
    & $Python (Join-Path $PSScriptRoot "build_title_font.py") $NotoVariable (Join-Path $Destination "GongwenAssistantSerif-SemiBold.ttf") --weight 600
    if ($LASTEXITCODE -ne 0) {
        throw "生成 WPS 兼容标题字体失败"
    }
    Fetch-ZipFont "https://github.com/adobe-fonts/source-han-sans/releases/download/2.005R/09_SourceHanSansSC.zip" "SourceHanSansSC-Medium.otf" "SourceHanSansSC-Medium.otf"
    Fetch-ZipFont "https://github.com/TrionesType/zhuque/releases/download/v0.212/ZhuqueFangsong-v0.212.zip" "ZhuqueFangsong-Regular.ttf" "ZhuqueFangsong-Regular.ttf"
    Download-File "https://github.com/lxgw/LxgwWenKaiGB/releases/download/v1.522/LXGWWenKaiGB-Regular.ttf" (Join-Path $Destination "LXGWWenKaiGB-Regular.ttf")

    Download-File "https://raw.githubusercontent.com/adobe-fonts/source-han-serif/master/LICENSE.txt" (Join-Path $Destination "LICENSE-SourceHanSerif.txt")
    Download-File "https://raw.githubusercontent.com/google/fonts/main/ofl/notoserifsc/OFL.txt" (Join-Path $Destination "LICENSE-NotoSerifSC.txt")
    Download-File "https://raw.githubusercontent.com/adobe-fonts/source-han-sans/master/LICENSE.txt" (Join-Path $Destination "LICENSE-SourceHanSans.txt")
    Download-File "https://raw.githubusercontent.com/TrionesType/zhuque/main/LICENSE.txt" (Join-Path $Destination "LICENSE-ZhuqueFangsong.txt")
    Download-File "https://raw.githubusercontent.com/lxgw/LxgwWenKaiGB/main/OFL.txt" (Join-Path $Destination "LICENSE-LXGWWenKaiGB.txt")

    $Manifest = @()
    Get-ChildItem -LiteralPath $Destination -File | Where-Object { $_.Extension -in @(".ttf", ".otf") } | Sort-Object Name | ForEach-Object {
        $Manifest += [pscustomobject]@{
            file = $_.Name
            sha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $_.FullName).Hash.ToLowerInvariant()
            bytes = $_.Length
        }
    }
    $Manifest | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $Destination "font-manifest.json") -Encoding UTF8
    Write-Output "字体资源已准备到 $Destination"
    $Manifest | Format-Table -AutoSize
}
finally {
    if (Test-Path -LiteralPath $TempRoot) {
        Remove-Item -LiteralPath $TempRoot -Recurse -Force
    }
}
