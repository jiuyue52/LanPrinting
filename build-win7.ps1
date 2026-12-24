# Run on a modern 64-bit Windows host; the target machine needs no Python.
param(
    [string]$OfflineDir,
    [string]$OutputDir = "$PSScriptRoot\dist"
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$work = Join-Path $PSScriptRoot ('build\win7-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$src = Join-Path $work 'src'
New-Item -ItemType Directory -Path $src -Force | Out-Null
$package = 'python.3.8.10.nupkg'
$pythonHash = 'C63A2FC8FC62612B5ABD391FDA99AE1D90BAD42ED8A9E99B1BD81C7FFDB4FEFA'
$pipArgs = @('--require-hashes', '--only-binary=:all:', '--disable-pip-version-check',
             '--no-warn-script-location', '--no-cache-dir')
if ($OfflineDir) {
    $cache = (Resolve-Path -LiteralPath $OfflineDir).Path
    $archive = Join-Path $cache $package
    $pipArgs += @('--no-index', '--find-links', (Join-Path $cache 'wheels'))
} else {
    $archive = Join-Path $work $package
    Invoke-WebRequest -UseBasicParsing -Uri "https://api.nuget.org/v3-flatcontainer/python/3.8.10/$package" -OutFile $archive
}
if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash -ne $pythonHash) {
    throw 'Unexpected Python archive digest.'
}
[IO.Compression.ZipFile]::ExtractToDirectory($archive, $work)
$python = Join-Path $work 'tools\python.exe'
function Run-Python {
    & $python -I @args
    if ($LASTEXITCODE -ne 0) { throw "Python exited with $LASTEXITCODE" }
}

Run-Python -m pip --isolated install @pipArgs -r "$PSScriptRoot\requirements-win7.txt"
Run-Python -m pip --isolated check
Push-Location -LiteralPath $PSScriptRoot
try {
    & $python -E -s -m unittest discover -s tests
    if ($LASTEXITCODE -ne 0) { throw 'Unit tests failed.' }
} finally {
    Pop-Location
}
foreach ($file in @('print_server2.6.py', 'print_server2.6.spec', 'file_paths.py',
                    'print_tasks.py', 'photo_print.py',
                    'scan_image_utils.py', 'requirements-win7.txt', 'logo.ico',
                    'bootstrap.min.css', 'bootstrap.bundle.min.js', 'LICENSE')) {
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot $file) -Destination $src
}
$priorCache = $env:PYINSTALLER_CONFIG_DIR
$priorPath = $env:Path
Push-Location -LiteralPath $src
try {
    $env:Path = "$work\tools;$env:SystemRoot\System32;$env:SystemRoot"
    $env:PYINSTALLER_CONFIG_DIR = Join-Path $work 'cache'
    Run-Python -m PyInstaller --log-level WARN print_server2.6.spec
} finally {
    $env:PYINSTALLER_CONFIG_DIR = $priorCache
    $env:Path = $priorPath
    Pop-Location
}
$bundle = Join-Path $src 'dist\print_server2.6'
foreach ($file in @('print_server2.6.exe', 'python38.dll', 'logo.ico', 'bootstrap.min.css',
                    'bootstrap.bundle.min.js', 'LICENSE', 'win32print.pyd', 'win32gui.pyd')) {
    if (!(Test-Path -LiteralPath (Join-Path $bundle $file) -PathType Leaf)) {
        throw "Missing bundle file: $file"
    }
}
New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
$zip = Join-Path (Resolve-Path -LiteralPath $OutputDir).Path 'lan-printing-win7-x64.zip'
if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
[IO.Compression.ZipFile]::CreateFromDirectory($bundle, $zip, [IO.Compression.CompressionLevel]::Optimal, $true)
$smoke = Join-Path $work 'smoke'
[IO.Compression.ZipFile]::ExtractToDirectory($zip, $smoke)
Push-Location -LiteralPath $smoke
try {
    $result = & '.\print_server2.6\print_server2.6.exe' --self-test
    if ($LASTEXITCODE -ne 0 -or $result -notcontains 'LANPRINT_SELF_TEST_OK') {
        throw "Packaged self-test failed: $result"
    }
    Write-Host 'LANPRINT_SELF_TEST_OK'
} finally {
    Pop-Location
}
Get-FileHash -LiteralPath $zip -Algorithm SHA256
