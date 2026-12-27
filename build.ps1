[CmdletBinding()]
param([switch]$Frozen)

$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    $library = Join-Path $PSScriptRoot '../lib/rust-desktop'
    if (!(Test-Path -LiteralPath "$library/Cargo.toml" -PathType Leaf)) {
        throw "Missing rust-desktop at $library. See README.md for setup."
    }
    if (!(Test-Path 'node_modules/.bin/tsx.cmd')) {
        npm.cmd ci
        if ($LASTEXITCODE) { throw 'npm ci failed' }
    }
    npm.cmd run build
    if ($LASTEXITCODE) { throw 'Web build failed' }

    $lockMode = if ($Frozen) { '--frozen' } else { '--locked' }
    cargo build --release $lockMode --manifest-path desktop/Cargo.toml
    if ($LASTEXITCODE) { throw 'Desktop build failed' }

    $release = New-Item -ItemType Directory -Force -Path './release'
    Copy-Item -LiteralPath './desktop/target/release/mytodo-desktop.exe' -Destination './release/myTodo.exe' -Force
    Copy-Item -LiteralPath './desktop/desktop-version.json' -Destination './release/myTodo.version.json' -Force
    Copy-Item -LiteralPath "$library/LICENSE" -Destination './release/rust-desktop.LICENSE.txt' -Force
    Write-Output (Join-Path $release.FullName 'myTodo.exe')
} finally {
    Pop-Location
}
