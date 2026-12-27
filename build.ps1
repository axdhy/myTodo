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
    $previousFlags = $env:CARGO_ENCODED_RUSTFLAGS
    try {
        $flags = @()
        if ($previousFlags) { $flags += $previousFlags.Split([char]31) }
        elseif ($env:RUSTFLAGS) { $flags += $env:RUSTFLAGS.Trim() -split '\s+' }
        $cargoHome = if ($env:CARGO_HOME) { $env:CARGO_HOME } else { Join-Path $HOME '.cargo' }
        $flags += "--remap-path-prefix=$((Resolve-Path $cargoHome).Path)=/cargo"
        $flags += "--remap-path-prefix=$PSScriptRoot=/myTodo"
        $flags += "--remap-path-prefix=$((Resolve-Path $library).Path)=/rust-desktop"
        $env:CARGO_ENCODED_RUSTFLAGS = $flags -join [char]31
        cargo build --release $lockMode --manifest-path desktop/Cargo.toml
        if ($LASTEXITCODE) { throw 'Desktop build failed' }
    } finally {
        $env:CARGO_ENCODED_RUSTFLAGS = $previousFlags
    }

    $release = New-Item -ItemType Directory -Force -Path './release'
    Copy-Item -LiteralPath './desktop/target/release/mytodo-desktop.exe' -Destination './release/myTodo.exe' -Force
    Copy-Item -LiteralPath './desktop/desktop-version.json' -Destination './release/myTodo.version.json' -Force
    Copy-Item -LiteralPath "$library/LICENSE" -Destination './release/rust-desktop.LICENSE.txt' -Force
    Write-Output (Join-Path $release.FullName 'myTodo.exe')
} finally {
    Pop-Location
}
