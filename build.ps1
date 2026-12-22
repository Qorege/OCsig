$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$srcDir = Join-Path $scriptDir "src"
$outExe = Join-Path $scriptDir "OCSigInstaller.exe"
$logoPng = Join-Path $scriptDir "logo.png"
$tempIco = Join-Path $scriptDir "app_temp.ico"
$cscPath = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

if (-not (Test-Path $cscPath)) {
    throw "csc.exe not found at $cscPath"
}

$csFiles = Get-ChildItem -Path $srcDir -Filter "*.cs" | Sort-Object Name | ForEach-Object { $_.FullName }
if (-not $csFiles -or $csFiles.Count -eq 0) {
    throw "No .cs source files found in $srcDir"
}

$useIcon = $false
if (Test-Path $logoPng) {
    try {
        Add-Type -AssemblyName System.Drawing
        $srcBmp = New-Object System.Drawing.Bitmap($logoPng)
        $icoBmp = New-Object System.Drawing.Bitmap(32, 32)
        $g = [System.Drawing.Graphics]::FromImage($icoBmp)
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.Clear([System.Drawing.Color]::Transparent)
        $g.DrawImage($srcBmp, 0, 0, 32, 32)
        $g.Dispose()
        $srcBmp.Dispose()

        $msPng = New-Object System.IO.MemoryStream
        $icoBmp.Save($msPng, [System.Drawing.Imaging.ImageFormat]::Png)
        $pngBytes = $msPng.ToArray()
        $msPng.Dispose()
        $icoBmp.Dispose()

        $fs = [System.IO.File]::Create($tempIco)
        $bw = New-Object System.IO.BinaryWriter($fs)
        # ICONDIR header
        $bw.Write([uint16]0)   # reserved
        $bw.Write([uint16]1)   # type: icon
        $bw.Write([uint16]1)   # image count
        # ICONDIRENTRY
        $bw.Write([byte]32)    # width
        $bw.Write([byte]32)    # height
        $bw.Write([byte]0)     # color count
        $bw.Write([byte]0)     # reserved
        $bw.Write([uint16]1)   # planes
        $bw.Write([uint16]32)  # bpp
        $bw.Write([uint32]$pngBytes.Length)
        $bw.Write([uint32]22)  # offset to PNG data
        $bw.Write($pngBytes)
        $bw.Flush()
        $bw.Dispose()
        $fs.Dispose()
        $useIcon = $true
    } catch {
        Write-Warning "Could not convert logo.png to icon: $($_.Exception.Message)"
        $useIcon = $false
    }
}

$argsList = @(
    "/target:winexe",
    "/platform:anycpu",
    "/optimize+",
    "/nologo",
    "/out:$outExe",
    "/r:System.dll",
    "/r:System.Core.dll",
    "/r:System.Drawing.dll",
    "/r:System.Windows.Forms.dll"
)

if ($useIcon -and (Test-Path $tempIco)) {
    $argsList += "/win32icon:$tempIco"
}

$argsList += $csFiles

Write-Host "Compiling OCSigInstaller.exe..."
& $cscPath @argsList
$exitCode = $LASTEXITCODE

if (Test-Path $tempIco) {
    Remove-Item $tempIco -Force -ErrorAction SilentlyContinue
}

if ($exitCode -ne 0) {
    throw "Compilation failed with exit code $exitCode"
}

$fi = Get-Item $outExe
Write-Host ("Build succeeded: {0} ({1:N0} bytes)" -f $fi.FullName, $fi.Length)
