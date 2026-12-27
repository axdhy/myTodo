param([switch]$Live, [switch]$RecheckOnly)
$ErrorActionPreference = "Stop"
$previousConfig = $env:TAURI_CONFIG
Push-Location (Join-Path $PSScriptRoot "../..")
try {
    if (Get-Process myTodo,mytodo-desktop -ErrorAction SilentlyContinue) {
        throw "Exit myTodo before running CDP."
    }
    if (($Live -or $RecheckOnly) -and (!$env:MYTODO_PROBE_TASK -or !$env:MYTODO_PROBE_STEP)) {
        throw "Set MYTODO_PROBE_TASK and MYTODO_PROBE_STEP."
    }
    $env:TAURI_CONFIG='{"build":{"frontendDist":"../.e2e-local/cdp"}}'
    npm.cmd run build -- --config tests/live/vite.config.js
    if ($LASTEXITCODE) { throw "Frontend build failed" }
    cargo build --locked --manifest-path desktop/Cargo.toml
    if ($LASTEXITCODE) { throw "Desktop build failed" }
    $exe = Resolve-Path desktop/target/debug/mytodo-desktop.exe
    function Invoke-MyTodoCheck([string[]]$Flags, [int]$Expected) {
        $options = @('--hidden','--cdp-self-test') + $Flags
        $process = Start-Process -FilePath $exe -WindowStyle Hidden -ArgumentList $options -PassThru -Wait
        if ($process.ExitCode -ne $Expected) {
            throw "CDP failed at stage $($process.ExitCode). See tests/live/cdp.js and rust-desktop/src/cdp.rs."
        }
    }
    if (!$Live -and !$RecheckOnly) {
        Invoke-MyTodoCheck @() 44
        Write-Output "CDP smoke passed: workspace or sign-in controls ready."
    } else {
        if (!$RecheckOnly) {
            Invoke-MyTodoCheck @('--cdp-live') 42
            Write-Output "CDP passed: session, search, pull, rename, Graph readback, restore and recheck."
        }
        Invoke-MyTodoCheck @('--cdp-live','--cdp-recheck') 43
        Write-Output "CDP restart passed: persisted original completed step."
    }
} finally {
    $env:TAURI_CONFIG = $previousConfig
    Pop-Location
}
