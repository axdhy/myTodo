[CmdletBinding()]
param(
    [switch]$Frozen,
    [ValidateSet('debug','release')]
    [string]$Profile = 'release'
)
$Profile = $Profile.ToLowerInvariant()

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
    if ($Profile -eq 'debug') {
        cargo build $lockMode --manifest-path desktop/Cargo.toml
        if ($LASTEXITCODE) { throw 'Debug build failed' }
    } else {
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
    }

    $outputDir = New-Item -ItemType Directory -Force -Path "./target/$Profile"
    Copy-Item -LiteralPath "./desktop/target/$Profile/mytodo-desktop.exe" -Destination "$outputDir/myTodo.exe" -Force
    Copy-Item -LiteralPath './desktop/desktop-version.json' -Destination "$outputDir/myTodo.version.json" -Force
    Copy-Item -LiteralPath "$library/LICENSE" -Destination "$outputDir/rust-desktop.LICENSE.txt" -Force
    Write-Output (Join-Path $outputDir.FullName 'myTodo.exe')
} finally {
    Pop-Location
}
