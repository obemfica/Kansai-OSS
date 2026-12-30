param(
    [string]$Versao = "1.4.7"
)

$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$SrcDir = Join-Path $Root "src"
$DistDir = Join-Path $Root "dist"

if (-not (Test-Path $DistDir)) {
    New-Item -ItemType Directory -Path $DistDir -Force | Out-Null
}

$cscCandidates = @(
    "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe",
    "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
)
$csc = $cscCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $csc) {
    throw "Compilador C# (csc.exe .NET Framework 4.x) não encontrado."
}

$csFiles = Get-ChildItem -Path $SrcDir -Filter "*.cs" | Sort-Object Name | ForEach-Object { $_.FullName }
if (-not $csFiles -or $csFiles.Count -eq 0) {
    throw "Nenhum arquivo .cs encontrado em $SrcDir"
}

$outExe = Join-Path $DistDir "Kansai.exe"
$iconPath = Join-Path $SrcDir "kansai.ico"
$manifestPath = Join-Path $SrcDir "app.manifest"
$pixPath = Join-Path $SrcDir "pix_qr.png"

$argsCsc = @(
    "/nologo",
    "/target:winexe",
    "/optimize+",
    "/debug-",
    "/platform:anycpu",
    "/utf8output",
    "/out:$outExe",
    "/win32icon:$iconPath",
    "/win32manifest:$manifestPath",
    "/resource:$pixPath,Kansai.pix_qr.png",
    "/r:System.dll",
    "/r:System.Core.dll",
    "/r:System.Data.dll",
    "/r:System.Xml.dll",
    "/r:System.Drawing.dll",
    "/r:System.Windows.Forms.dll",
    "/r:System.Management.dll",
    "/r:System.DirectoryServices.dll",
    "/r:System.ServiceProcess.dll",
    "/r:System.Web.Extensions.dll",
    "/r:System.IO.Compression.dll",
    "/r:System.IO.Compression.FileSystem.dll"
) + $csFiles

Write-Host "Compilando Kansai v$Versao (Open Source, sem ofuscação, $($csFiles.Count) arquivos C#)..."
& $csc $argsCsc
if ($LASTEXITCODE -ne 0) {
    throw "Falha na compilação do Kansai.exe (ExitCode=$LASTEXITCODE)."
}

$sizeKb = [Math]::Round((Get-Item $outExe).Length / 1KB, 1)
$sha = (Get-FileHash -LiteralPath $outExe -Algorithm SHA256).Hash.ToLowerInvariant()
Write-Host "[OK] Kansai.exe compilado: $outExe ($sizeKb KB)"
Write-Host "[OK] SHA-256: $sha"
