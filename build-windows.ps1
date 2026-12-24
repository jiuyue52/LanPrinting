# Build a portable Windows package on a modern 64-bit Windows host.
param(
    [ValidateSet('x64', 'x86')]
    [string]$Architecture = 'x64',
    [string]$OfflineDir,
    [string]$OutputDir = "$PSScriptRoot\dist"
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$work = Join-Path $PSScriptRoot ('build\windows-' + $Architecture + '-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$src = Join-Path $work 'src'
New-Item -ItemType Directory -Path $src -Force | Out-Null
if ($Architecture -eq 'x86') {
    $package = 'pythonx86.3.8.10.nupkg'
    $pythonHash = 'A8ACB270BDA76363B46614798AE3468B705221BAB153804DEF162EF46EE394F3'
    $packageId = 'pythonx86'
} else {
    $package = 'python.3.8.10.nupkg'
    $pythonHash = 'C63A2FC8FC62612B5ABD391FDA99AE1D90BAD42ED8A9E99B1BD81C7FFDB4FEFA'
    $packageId = 'python'
}
$requirementsName = if ($Architecture -eq 'x86') {
    'requirements-win7-x86.txt'
} else {
    'requirements-win7.txt'
}
$requirementsFile = Join-Path $PSScriptRoot $requirementsName
if (!(Test-Path -LiteralPath $requirementsFile -PathType Leaf)) {
    throw "Missing dependency lock file: $requirementsFile"
}
$pipArgs = @('--require-hashes', '--only-binary=:all:', '--disable-pip-version-check',
             '--no-warn-script-location', '--no-cache-dir')
if ($OfflineDir) {
    $cache = (Resolve-Path -LiteralPath $OfflineDir).Path
    $archive = Join-Path $cache $package
    $pipArgs += @('--no-index', '--find-links', (Join-Path $cache 'wheels'))
} else {
    $archive = Join-Path $work $package
    Invoke-WebRequest -UseBasicParsing -Uri "https://api.nuget.org/v3-flatcontainer/$packageId/3.8.10/$package" -OutFile $archive
}
if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash -ne $pythonHash) {
    throw 'Unexpected Python archive digest.'
}
[IO.Compression.ZipFile]::ExtractToDirectory($archive, $work)
$python = Join-Path $work 'tools\python.exe'
$expectedBits = if ($Architecture -eq 'x86') { 32 } else { 64 }
function Run-Python {
    & $python -I @args
    if ($LASTEXITCODE -ne 0) { throw "Python exited with $LASTEXITCODE" }
}
function Assert-PeArchitecture {
    param([string]$Path, [string]$ExpectedArchitecture)
    $expectedMachine = if ($ExpectedArchitecture -eq 'x86') { 0x014c } else { 0x8664 }
    $stream = [IO.File]::OpenRead($Path)
    $reader = New-Object IO.BinaryReader($stream)
    try {
        if ($reader.ReadUInt16() -ne 0x5a4d) { throw "Not a PE executable: $Path" }
        $stream.Position = 0x3c
        $peOffset = $reader.ReadInt32()
        $stream.Position = $peOffset
        if ($reader.ReadUInt32() -ne 0x00004550) { throw "Invalid PE signature: $Path" }
        $machine = $reader.ReadUInt16()
        if ($machine -ne $expectedMachine) {
            throw ("Unexpected executable architecture in {0} (machine 0x{1:x4})." -f $Path, $machine)
        }
    } finally {
        $reader.Dispose()
    }
}
$pythonBits = & $python -I -c "import struct; print(struct.calcsize('P') * 8)"
if ($LASTEXITCODE -ne 0 -or [int]$pythonBits -ne $expectedBits) {
    throw "Downloaded Python is not the requested $Architecture architecture."
}

Run-Python -m pip --isolated install @pipArgs -r $requirementsFile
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
                    'scan_image_utils.py', 'logo.ico',
                    'bootstrap.min.css', 'bootstrap.bundle.min.js', 'LICENSE',
                    'launcher.py', 'launcher.spec', 'config.default.json')) {
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot $file) -Destination $src
}
Copy-Item -LiteralPath $requirementsFile -Destination (Join-Path $src 'requirements-win7.txt')
$priorCache = $env:PYINSTALLER_CONFIG_DIR
$priorPath = $env:Path
Push-Location -LiteralPath $src
try {
    $env:Path = "$work\tools;$env:SystemRoot\System32;$env:SystemRoot"
    $env:PYINSTALLER_CONFIG_DIR = Join-Path $work 'cache'
    Run-Python -m PyInstaller --log-level WARN print_server2.6.spec
    Run-Python -m PyInstaller --log-level WARN launcher.spec
} finally {
    $env:PYINSTALLER_CONFIG_DIR = $priorCache
    $env:Path = $priorPath
    Pop-Location
}
$bundle = Join-Path $src 'dist\print_server2.6'
Assert-PeArchitecture -Path (Join-Path $bundle 'print_server2.6.exe') -ExpectedArchitecture $Architecture
Assert-PeArchitecture -Path (Join-Path $src 'dist\LanPrinting.exe') -ExpectedArchitecture $Architecture
foreach ($file in @('print_server2.6.exe', 'python38.dll', 'logo.ico', 'bootstrap.min.css',
                    'bootstrap.bundle.min.js', 'LICENSE', 'win32print.pyd', 'win32gui.pyd',
                    'config.default.json')) {
    if (!(Test-Path -LiteralPath (Join-Path $bundle $file) -PathType Leaf)) {
        throw "Missing bundle file: $file"
    }
}
$release = Join-Path $work 'release\LanPrinting'
New-Item -ItemType Directory -Path $release -Force | Out-Null
Copy-Item -LiteralPath $bundle -Destination (Join-Path $release 'runtime') -Recurse
Copy-Item -LiteralPath (Join-Path $src 'dist\LanPrinting.exe') -Destination $release
foreach ($file in @('debug.cmd', '使用说明.txt')) {
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot $file) -Destination $release
}
foreach ($directory in @('scanned_files', 'uploads')) {
    New-Item -ItemType Directory -Path (Join-Path $release $directory) | Out-Null
}
New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
$zip = Join-Path (Resolve-Path -LiteralPath $OutputDir).Path ('lan-printing-windows-' + $Architecture + '.zip')
if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
[IO.Compression.ZipFile]::CreateFromDirectory($release, $zip, [IO.Compression.CompressionLevel]::Optimal, $true)
$smoke = Join-Path $work 'smoke'
[IO.Compression.ZipFile]::ExtractToDirectory($zip, $smoke)
Push-Location -LiteralPath (Join-Path $smoke 'LanPrinting')
try {
    foreach ($file in @('LanPrinting.exe', 'debug.cmd',
                        '使用说明.txt', 'runtime\config.default.json')) {
        if (!(Test-Path -LiteralPath $file -PathType Leaf)) {
            throw "Missing portable package file: $file"
        }
    }
    if (Test-Path -LiteralPath 'config.json') {
        throw 'The portable package must not overwrite an existing user configuration.'
    }
    Assert-PeArchitecture -Path (Join-Path (Get-Location).Path 'LanPrinting.exe') -ExpectedArchitecture $Architecture
    Assert-PeArchitecture -Path (Join-Path (Get-Location).Path 'runtime\print_server2.6.exe') -ExpectedArchitecture $Architecture
    $result = & '.\runtime\print_server2.6.exe' --self-test
    if ($LASTEXITCODE -ne 0 -or $result -notcontains 'LANPRINT_SELF_TEST_OK') {
        throw "Packaged self-test failed: $result"
    }
    Write-Host "LANPRINT_SELF_TEST_OK ($Architecture)"
} finally {
    Pop-Location
}
Get-FileHash -LiteralPath $zip -Algorithm SHA256
