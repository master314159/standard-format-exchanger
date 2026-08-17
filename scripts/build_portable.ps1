param(
    [switch]$SkipTests,
    [switch]$SkipFontDownload,
    [string]$BootstrapPython = "",
    [switch]$PrivateBuild,
    [string]$LicensedFontDir = "",
    [string]$LicenseDocument = "",
    [string]$TemplateFontDir = "",
    [switch]$IncludeCompatibilityLauncher,
    [string]$ReleaseVersion = "1.6.12",
    [int]$MaxPackageMB = 80
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
$BuildRoot = Join-Path $ProjectRoot ".build"
$PythonRoot = Join-Path $BuildRoot "python38"
$VenvRoot = Join-Path $BuildRoot "venv38"
$Installer = Join-Path $BuildRoot "python-3.8.10-amd64.exe"
$PythonExe = Join-Path $PythonRoot "python.exe"
$VenvPython = Join-Path $VenvRoot "Scripts\python.exe"
$Wheelhouse = Join-Path $BuildRoot "wheelhouse"
$FontsRoot = Join-Path $ProjectRoot "src\gongwen_formatter\assets\fonts"
$LicensedStage = Join-Path $BuildRoot "licensed-fonts"
$DistRoot = Join-Path $ProjectRoot "dist"
$BaseAppName = ([char]0x516c)+([char]0x6587)+([char]0x683c)+([char]0x5f0f)+([char]0x6574)+([char]0x7406)+([char]0x5668)
$AppName = "$BaseAppName-v$ReleaseVersion"

New-Item -ItemType Directory -Force -Path $BuildRoot | Out-Null

if (-not (Test-Path -LiteralPath $PythonExe)) {
    if (-not (Test-Path -LiteralPath $Installer)) {
        Invoke-WebRequest -UseBasicParsing -Uri "https://www.python.org/ftp/python/3.8.10/python-3.8.10-amd64.exe" -OutFile $Installer
    }
    $Arguments = @(
        "/quiet",
        "InstallAllUsers=0",
        "TargetDir=$PythonRoot",
        "Include_pip=1",
        "Include_tcltk=1",
        "Include_test=0",
        "Include_doc=0",
        "Include_launcher=0",
        "AssociateFiles=0",
        "Shortcuts=0",
        "PrependPath=0"
    )
    $Process = Start-Process -FilePath $Installer -ArgumentList $Arguments -Wait -PassThru -WindowStyle Hidden
    if ($Process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $PythonExe)) {
        throw "Python 3.8.10 build runtime installation failed. Exit code: $($Process.ExitCode)"
    }
}

$VenvUsable = $false
if (Test-Path -LiteralPath $VenvPython) {
    try {
        & $VenvPython -c "import sys; print(sys.executable)" *> $null
        $VenvUsable = ($LASTEXITCODE -eq 0)
    } catch {
        $VenvUsable = $false
    }
}
if (-not $VenvUsable) {
    # Python virtual environments contain an absolute base-runtime path and
    # become unusable when the portable source tree is moved to another drive.
    $ResolvedBuildRootForVenv = [System.IO.Path]::GetFullPath($BuildRoot).TrimEnd('\') + '\'
    $ResolvedVenvRoot = [System.IO.Path]::GetFullPath($VenvRoot)
    if (-not $ResolvedVenvRoot.StartsWith($ResolvedBuildRootForVenv, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to recreate a virtual environment outside the build directory."
    }
    if (Test-Path -LiteralPath $VenvRoot) {
        Remove-Item -LiteralPath $VenvRoot -Recurse -Force
    }
    & $PythonExe -m venv $VenvRoot
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $VenvPython)) {
        throw "Failed to recreate the Python 3.8 build environment."
    }
}

$RequiredWheels = @(
    (Join-Path $Wheelhouse "python_docx-1.1.2-py3-none-any.whl"),
    (Join-Path $Wheelhouse "pywin32-306-cp38-cp38-win_amd64.whl"),
    (Join-Path $Wheelhouse "importlib_metadata-8.5.0-py3-none-any.whl"),
    (Join-Path $Wheelhouse "zipp-3.20.2-py3-none-any.whl")
)
if ($RequiredWheels | Where-Object { -not (Test-Path -LiteralPath $_) }) {
    New-Item -ItemType Directory -Force -Path $Wheelhouse | Out-Null
    if (-not $BootstrapPython) {
        $Command = Get-Command python -ErrorAction SilentlyContinue
        if ($Command -and $Command.Source -notmatch "WindowsApps") {
            $BootstrapPython = $Command.Source
        }
    }
    if (-not $BootstrapPython) {
        $CodexPython = "C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
        if (Test-Path -LiteralPath $CodexPython) {
            $BootstrapPython = $CodexPython
        }
    }
    if (-not $BootstrapPython -or -not (Test-Path -LiteralPath $BootstrapPython)) {
        throw "A modern bootstrap Python is required once to download Python 3.8 wheels. Pass -BootstrapPython."
    }
    & $BootstrapPython -m pip download --disable-pip-version-check --dest $Wheelhouse --platform win_amd64 --python-version 38 --implementation cp --abi cp38 --only-binary=:all: -r (Join-Path $ProjectRoot "requirements-build-py38.txt")
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to prepare the offline Python 3.8 wheelhouse."
    }
}

& $VenvPython -m pip install --disable-pip-version-check --no-index --find-links $Wheelhouse -r (Join-Path $ProjectRoot "requirements-build-py38.txt")
if ($LASTEXITCODE -ne 0) {
    throw "Offline dependency installation failed."
}

if ($LicensedFontDir) {
    if (-not $PrivateBuild) {
        throw "Licensed fonts may only be included with -PrivateBuild."
    }
    $ResolvedBuildRoot = [System.IO.Path]::GetFullPath($BuildRoot).TrimEnd('\') + '\'
    $ResolvedStage = [System.IO.Path]::GetFullPath($LicensedStage)
    if (-not $ResolvedStage.StartsWith($ResolvedBuildRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Licensed font staging path is outside the build directory."
    }
    $ResolvedFontSource = [System.IO.Path]::GetFullPath($LicensedFontDir).TrimEnd('\')
    $ResolvedLicensedStage = [System.IO.Path]::GetFullPath($LicensedStage).TrimEnd('\')
    if ($ResolvedFontSource.Equals($ResolvedLicensedStage, [System.StringComparison]::OrdinalIgnoreCase)) {
        $FontSourceSnapshot = Join-Path $BuildRoot "licensed-font-source-snapshot"
        if (Test-Path -LiteralPath $FontSourceSnapshot) { Remove-Item -LiteralPath $FontSourceSnapshot -Recurse -Force }
        Copy-Item -LiteralPath $LicensedStage -Destination $FontSourceSnapshot -Recurse -Force
        $LicensedFontDir = $FontSourceSnapshot
    }
    if (Test-Path -LiteralPath $LicensedStage) {
        Remove-Item -LiteralPath $LicensedStage -Recurse -Force
    }
    $ImportArguments = @(
        (Join-Path $PSScriptRoot "import_licensed_fonts.py"),
        "--source", $LicensedFontDir,
        "--destination", $LicensedStage
    )
    if ($LicenseDocument) {
        $ImportArguments += @("--license", $LicenseDocument)
    }
    & $VenvPython @ImportArguments
    if ($LASTEXITCODE -ne 0) {
        throw "Licensed font validation failed."
    }
    $env:GONGWEN_LICENSED_FONT_PACK = $LicensedStage
} elseif ($PrivateBuild) {
    throw "-PrivateBuild requires -LicensedFontDir."
} else {
    Remove-Item Env:GONGWEN_LICENSED_FONT_PACK -ErrorAction SilentlyContinue
}

if ($TemplateFontDir) {
    if (-not $PrivateBuild) { throw "Template fonts may only be included with -PrivateBuild." }
    $TemplateFontStage = Join-Path $LicensedStage "template-fonts"
    & $VenvPython (Join-Path $PSScriptRoot "import_template_fonts.py") --source $TemplateFontDir --destination $TemplateFontStage
    if ($LASTEXITCODE -ne 0) { throw "Template font validation failed." }
}

if (-not $SkipFontDownload) {
    $ExpectedFonts = @(
        "SourceHanSerifSC-SemiBold.otf",
        "GongwenAssistantSerif-SemiBold.ttf",
        "SourceHanSansSC-Medium.otf",
        "ZhuqueFangsong-Regular.ttf",
        "LXGWWenKaiGB-Regular.ttf"
    )
    $Missing = $ExpectedFonts | Where-Object { -not (Test-Path -LiteralPath (Join-Path $FontsRoot $_)) }
    if ($Missing) {
        & (Join-Path $PSScriptRoot "fetch_fonts.ps1") -Destination $FontsRoot -Python $VenvPython
    }
}

if (-not $SkipTests) {
    # The general suite exercises the public v1 default as well as v2 directly.
    # Keep a private pack out of default-profile discovery during this suite,
    # then restore it for the actual PyInstaller build.
    $LicensedPackForBuild = $env:GONGWEN_LICENSED_FONT_PACK
    Remove-Item Env:GONGWEN_LICENSED_FONT_PACK -ErrorAction SilentlyContinue
    $env:PYTHONPATH = (Join-Path $ProjectRoot "src") + ";" + (Join-Path $ProjectRoot "tests")
    & $VenvPython -m unittest discover -s (Join-Path $ProjectRoot "tests") -v
    if ($LASTEXITCODE -ne 0) {
        throw "Automated tests failed; build stopped."
    }
    if ($LicensedPackForBuild) {
        $env:GONGWEN_LICENSED_FONT_PACK = $LicensedPackForBuild
    }
}

New-Item -ItemType Directory -Force -Path $DistRoot | Out-Null
# Keep older versioned builds side by side.  Deleting the entire dist folder
# fails when a user is still running an earlier release and also defeats the
# purpose of versioned portable packages.
$TargetPortableRoot = Join-Path $DistRoot $AppName
if (Test-Path -LiteralPath $TargetPortableRoot) {
    Remove-Item -LiteralPath $TargetPortableRoot -Recurse -Force
}
if ($PrivateBuild) {
    $env:GONGWEN_COMPACT_PRIVATE_BUILD = "1"
} else {
    $env:GONGWEN_COMPACT_PRIVATE_BUILD = "0"
}
$env:GONGWEN_APP_NAME = $AppName
$PyInstaller = Join-Path $VenvRoot "Scripts\pyinstaller.exe"
& $PyInstaller --noconfirm --clean (Join-Path $ProjectRoot "GongwenFormatter.spec") --distpath $DistRoot --workpath (Join-Path $BuildRoot "pyinstaller-work")
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller build failed."
}

$LicenseName = ([char]0x5b57)+([char]0x4f53)+([char]0x8bb8)+([char]0x53ef)+([char]0x8bc1)
$UsageName = ([char]0x4f7f)+([char]0x7528)+([char]0x8bf4)+([char]0x660e)+".md"
$FeatureListName = ([char]0x529f)+([char]0x80fd)+([char]0x6e05)+([char]0x5355)+"-v$ReleaseVersion.md"
$PortableGuideName = ([char]0x4fbf)+([char]0x643a)+([char]0x7248)+([char]0x4f7f)+([char]0x7528)+([char]0x8bf4)+([char]0x660e)+".txt"
$HashManifestName = ([char]0x6587)+([char]0x4ef6)+([char]0x6821)+([char]0x9a8c)+([char]0x6e05)+([char]0x5355)+".json"
$CompatibilityLauncherName = ([char]0x517c)+([char]0x5bb9)+([char]0x542f)+([char]0x52a8)+([char]0x5668)+".cmd"
$PortableRoot = Join-Path $DistRoot $AppName
$LicenseRoot = Join-Path $PortableRoot $LicenseName
New-Item -ItemType Directory -Force -Path $LicenseRoot | Out-Null
Get-ChildItem -LiteralPath $FontsRoot -Filter "LICENSE-*.txt" | Copy-Item -Destination $LicenseRoot -Force
Copy-Item -LiteralPath (Join-Path $ProjectRoot "THIRD_PARTY_NOTICES.md") -Destination (Join-Path $LicenseRoot "THIRD_PARTY_NOTICES.md") -Force
Copy-Item -LiteralPath (Join-Path $ProjectRoot "README.md") -Destination (Join-Path $PortableRoot $UsageName) -Force
Copy-Item -LiteralPath (Join-Path $ProjectRoot $FeatureListName) -Destination (Join-Path $PortableRoot $FeatureListName) -Force
Copy-Item -LiteralPath (Join-Path $ProjectRoot "assets\portable-guide.txt") -Destination (Join-Path $PortableRoot $PortableGuideName) -Force
Copy-Item -LiteralPath (Join-Path $ProjectRoot "RELEASE_CHECKLIST.md") -Destination (Join-Path $PortableRoot "RELEASE_CHECKLIST.md") -Force
if ($PrivateBuild) {
    "This private build contains user-supplied licensed fonts. Use only on the authorized current computer; do not redistribute." | Set-Content -LiteralPath (Join-Path $PortableRoot "PRIVATE-LICENSED-FONTS-ONLY.txt") -Encoding UTF8
}

if ($IncludeCompatibilityLauncher) {
    $RuntimeRoot = Join-Path $PortableRoot "runtime"
    $PortableAppRoot = Join-Path $PortableRoot "app"
    $PortableSourceRoot = Join-Path $PortableAppRoot "src"
    $PortablePackageRoot = Join-Path $PortableSourceRoot "gongwen_formatter"
    Copy-Item -LiteralPath $PythonRoot -Destination $RuntimeRoot -Recurse -Force
    New-Item -ItemType Directory -Force -Path $PortableSourceRoot | Out-Null
    Copy-Item -LiteralPath (Join-Path $ProjectRoot "src\gongwen_formatter") -Destination $PortablePackageRoot -Recurse -Force
    Copy-Item -LiteralPath (Join-Path $ProjectRoot "run_app.py") -Destination (Join-Path $PortableAppRoot "run_app.py") -Force
    if ($PrivateBuild) {
        $PortableLicensedRoot = Join-Path $PortablePackageRoot "assets\fonts\licensed"
        New-Item -ItemType Directory -Force -Path $PortableLicensedRoot | Out-Null
        Copy-Item -Path (Join-Path $LicensedStage "*") -Destination $PortableLicensedRoot -Recurse -Force
    }
    $RuntimeSitePackages = Join-Path $RuntimeRoot "Lib\site-packages"
    & (Join-Path $RuntimeRoot "python.exe") -m pip install --disable-pip-version-check --no-index --find-links $Wheelhouse --target $RuntimeSitePackages `
        "python-docx==1.1.2" "lxml==5.3.2" "fonttools==4.57.0" "tkinterdnd2==0.4.2" "pywin32==306" `
        "typing-extensions==4.13.2" "importlib-metadata==8.5.0" "zipp==3.20.2"
    if ($LASTEXITCODE -ne 0) { throw "Portable compatibility runtime assembly failed." }
    $Launcher = @'
@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONPATH=%~dp0app\src"
start "" "%~dp0runtime\pythonw.exe" "%~dp0app\run_app.py" %*
endlocal
'@
    [System.IO.File]::WriteAllText((Join-Path $PortableRoot $CompatibilityLauncherName), $Launcher, [System.Text.Encoding]::Default)
}

$Hashes = Get-ChildItem -LiteralPath $PortableRoot -Recurse -File | ForEach-Object {
    [pscustomobject]@{
        File = $_.FullName.Substring($PortableRoot.Length + 1)
        SHA256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $_.FullName).Hash.ToLowerInvariant()
    }
}
$Hashes | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $PortableRoot $HashManifestName) -Encoding UTF8

$ReleaseName = "gongwen-formatter-desktop-v$ReleaseVersion-private-compact.zip"
$ReleasePath = Join-Path $DistRoot $ReleaseName
if (Test-Path -LiteralPath $ReleasePath) { Remove-Item -LiteralPath $ReleasePath -Force }
Compress-Archive -LiteralPath $PortableRoot -DestinationPath $ReleasePath -CompressionLevel Optimal
$ReleaseSize = (Get-Item -LiteralPath $ReleasePath).Length
if ($ReleaseSize -gt ($MaxPackageMB * 1MB)) {
    throw "Portable package exceeds $MaxPackageMB MB: $([Math]::Round($ReleaseSize / 1MB, 2)) MB"
}

Write-Output "Portable build completed: $PortableRoot"
Write-Output "Executable: $(Join-Path $PortableRoot ($AppName + '.exe'))"
Write-Output "Release package: $ReleasePath ($([Math]::Round($ReleaseSize / 1MB, 2)) MB)"
