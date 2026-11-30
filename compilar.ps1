param(
    [string]$Python = (Join-Path $PSScriptRoot '..\.venv\Scripts\python.exe'),
    [string]$Destino = (Join-Path $PSScriptRoot '..\Programa NFS-e'),
    [string]$Nome = 'Central NFS-e'
)

$ErrorActionPreference = 'Stop'
$temporario = Join-Path ([System.IO.Path]::GetTempPath()) ('nfse-build-' + [guid]::NewGuid().ToString('N'))
$env:PYINSTALLER_CONFIG_DIR = Join-Path $temporario 'cache'
$argumentos = @(
    '-m', 'PyInstaller',
    '--noconfirm', '--onefile', '--windowed',
    '--name', $Nome,
    '--icon', (Join-Path $PSScriptRoot 'assets\central-nfse.ico'),
    '--collect-data', 'customtkinter',
    '--distpath', $Destino,
    '--workpath', (Join-Path $temporario 'build'),
    '--specpath', $temporario,
    (Join-Path $PSScriptRoot 'Novo programa de NF\interface.py')
)

& $Python @argumentos
if ($LASTEXITCODE -ne 0) {
    throw "Falha na geração do executável. Consulte $temporario."
}
