$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$srcDir = Join-Path $repoRoot "src"
$distDir = Join-Path $repoRoot "dist"
$tempDir = Join-Path $repoRoot "tmp"
$sedPath = Join-Path $tempDir "Build-ExcelContactsToVCF.sed"
$targetExe = Join-Path $distDir "ExcelContactsToVCF.exe"

New-Item -ItemType Directory -Force -Path $distDir | Out-Null
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null

$escapedTarget = $targetExe
$escapedSource = $srcDir
if (-not $escapedSource.EndsWith("\")) {
    $escapedSource += "\"
}

$sed = @"
[Version]
Class=IEXPRESS
SEDVersion=3

[Options]
PackagePurpose=InstallApp
ShowInstallProgramWindow=0
HideExtractAnimation=1
UseLongFileName=1
InsideCompressed=0
CAB_FixedSize=0
CAB_ResvCodeSigning=0
RebootMode=N
InstallPrompt=%InstallPrompt%
DisplayLicense=%DisplayLicense%
FinishMessage=%FinishMessage%
TargetName=%TargetName%
FriendlyName=%FriendlyName%
AppLaunched=%AppLaunched%
PostInstallCmd=%PostInstallCmd%
AdminQuietInstCmd=%AdminQuietInstCmd%
UserQuietInstCmd=%UserQuietInstCmd%
SourceFiles=SourceFiles

[Strings]
InstallPrompt=
DisplayLicense=
FinishMessage=
TargetName=$escapedTarget
FriendlyName=Excel Contacts to iPhone VCF
AppLaunched=wscript.exe LaunchExcelContactsToVCF.vbs
PostInstallCmd=<None>
AdminQuietInstCmd=
UserQuietInstCmd=
FILE0=ExcelContactsToVCF-GUI.ps1
FILE1=LaunchExcelContactsToVCF.vbs

[SourceFiles]
SourceFiles0=$escapedSource

[SourceFiles0]
%FILE0%=
%FILE1%=
"@

Set-Content -LiteralPath $sedPath -Value $sed -Encoding ASCII
iexpress.exe /N /Q $sedPath

Write-Host "Built $targetExe"
