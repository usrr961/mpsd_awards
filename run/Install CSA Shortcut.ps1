param(
    [Parameter(Mandatory = $true)]
    [string]$ProjectRoot
)

$ErrorActionPreference = "Stop"
$ProjectRoot = (Resolve-Path $ProjectRoot).Path
$LogoPath = Join-Path $ProjectRoot "data\logo.jpg"
$PythonPath = Join-Path $ProjectRoot ".venv\Scripts\pythonw.exe"
if (!(Test-Path $PythonPath)) {
    $PythonPath = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
}
$ShortcutDirectory = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs"
$AssetDirectory = Join-Path $env:LOCALAPPDATA "CSA Awards"
$IconPath = Join-Path $AssetDirectory "CSA Awards.ico"
$ShortcutPath = Join-Path $ShortcutDirectory "CSA Awards.lnk"

if (!(Test-Path $PythonPath)) {
    throw "The virtual-environment Python interpreter was not found. Run Setup CSA.bat again."
}
if (!(Test-Path $LogoPath)) {
    throw "The CSA logo was not found: $LogoPath"
}

New-Item -ItemType Directory -Force -Path $ShortcutDirectory, $AssetDirectory | Out-Null
Add-Type -AssemblyName System.Drawing
$image = [System.Drawing.Image]::FromFile($LogoPath)
$bitmap = New-Object System.Drawing.Bitmap 256, 256
$graphics = [System.Drawing.Graphics]::FromImage($bitmap)
try {
    $graphics.DrawImage($image, 0, 0, 256, 256)
    $iconHandle = $bitmap.GetHicon()
    $icon = [System.Drawing.Icon]::FromHandle($iconHandle)
    $iconStream = [System.IO.File]::Open($IconPath, [System.IO.FileMode]::Create)
    try {
        $icon.Save($iconStream)
    }
    finally {
        $iconStream.Dispose()
        $icon.Dispose()
    }
}
finally {
    $graphics.Dispose()
    $bitmap.Dispose()
    $image.Dispose()
}

$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($ShortcutPath)
$shortcut.TargetPath = $PythonPath
$shortcut.Arguments = '"' + (Join-Path $ProjectRoot "app.py") + '"'
$shortcut.WorkingDirectory = $ProjectRoot
$shortcut.IconLocation = $IconPath
$shortcut.Description = "CSA Awards management application"
$shortcut.Save()