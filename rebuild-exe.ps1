$ErrorActionPreference = 'Stop'

$python = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
$dist = Join-Path $PSScriptRoot 'dist'
$name = 'Spending-Statistics'
$exe = Join-Path $dist "$name.exe"

if (-not (Test-Path -LiteralPath $python)) {
    & python -m venv (Join-Path $PSScriptRoot '.venv')
    if ($LASTEXITCODE -ne 0) {
        throw 'Could not create the Python virtual environment.'
    }
}

& $python -c 'import tkinter; tkinter.Tcl()'
if ($LASTEXITCODE -ne 0) {
    throw 'The build needs a working Python installation with Tcl/Tk support.'
}

& $python -m pip install -r (Join-Path $PSScriptRoot 'requirements.txt') 'PyInstaller>=6,<7'
if ($LASTEXITCODE -ne 0) {
    throw 'Could not install the application and build dependencies.'
}

New-Item -ItemType Directory -Path $dist -Force | Out-Null
$staging = Join-Path $dist ('.build-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $staging | Out-Null

try {
    & $python -m PyInstaller --onefile --windowed --name $name `
        --distpath $staging --workpath (Join-Path $staging 'work') `
        --specpath $staging (Join-Path $PSScriptRoot 'app.py')
    if ($LASTEXITCODE -ne 0) {
        throw 'Could not build the executable.'
    }

    $builtExe = Join-Path $staging "$name.exe"
    try {
        if ([System.IO.File]::Exists($exe)) {
            [System.IO.File]::Replace($builtExe, $exe, [System.Management.Automation.Language.NullString]::Value)
        } else {
            [System.IO.File]::Move($builtExe, $exe)
        }
    } catch [System.IO.IOException] {
        throw "Could not update $exe. If the app is running, close it and run this script again. $($_.Exception.Message)"
    }

    Write-Host "Updated $exe"
} finally {
    $stagingPath = (Resolve-Path -LiteralPath $staging).ProviderPath
    $stagingParent = [System.IO.Path]::GetDirectoryName($stagingPath)
    if ($stagingParent -eq (Resolve-Path -LiteralPath $dist).ProviderPath) {
        Remove-Item -LiteralPath $stagingPath -Recurse -Force
    }
}
