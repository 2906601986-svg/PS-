[CmdletBinding()]
param(
    [switch]$CheckOnly,
    [switch]$Reconfigure
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$packageRoot = $PSScriptRoot
$packageLogFolder = Join-Path $packageRoot 'run_logs'
$packageLogPath = Join-Path $packageLogFolder 'portable_launch.log'
$fallbackLogFolder = Join-Path ([System.IO.Path]::GetTempPath()) 'Portable_PS_Artboard_Batch'
$fallbackLogPath = Join-Path $fallbackLogFolder 'portable_launch.log'
$script:activeLogPath = $fallbackLogPath

function Write-LaunchLog {
    param([string]$Text)

    $primaryWritten = $false
    try {
        New-Item -ItemType Directory -Path $packageLogFolder -Force | Out-Null
        [System.IO.File]::WriteAllText($packageLogPath, $Text, (New-Object System.Text.UTF8Encoding($true)))
        $primaryWritten = $true
    }
    catch { }

    New-Item -ItemType Directory -Path $fallbackLogFolder -Force | Out-Null
    [System.IO.File]::WriteAllText($fallbackLogPath, $Text, (New-Object System.Text.UTF8Encoding($true)))
    $script:activeLogPath = if ($primaryWritten) { $packageLogPath } else { $fallbackLogPath }
}

try {
    Write-LaunchLog ("STARTED|" + (Get-Date).ToString('o') + "|ROOT=" + $packageRoot)
    $bootstrapCandidates = @(Get-ChildItem -LiteralPath $packageRoot -File -Filter '*.ps1' |
        Where-Object {
            $_.FullName -ne $PSCommandPath -and
            (Select-String -LiteralPath $_.FullName -SimpleMatch -Quiet -Pattern 'function Get-RegisteredPhotoshop')
        })
    if ($bootstrapCandidates.Count -ne 1) {
        throw 'The Photoshop detection script is missing or ambiguous.'
    }

    $bootstrap = $bootstrapCandidates[0].FullName
    # Do not splat switch names as strings here: Windows PowerShell can pass
    # them positionally to the path parameter of the bootstrap script.
    if ($CheckOnly -and $Reconfigure) {
        & $bootstrap -CheckOnly -Reconfigure
    }
    elseif ($CheckOnly) {
        & $bootstrap -CheckOnly
    }
    elseif ($Reconfigure) {
        & $bootstrap -Reconfigure
    }
    else {
        & $bootstrap
    }
    Write-LaunchLog ("COMPLETED|" + (Get-Date).ToString('o') + "|BOOTSTRAP=" + $bootstrap)
}
catch {
    $failureMessage = $_.Exception.Message
    $details = "FAILED|" + (Get-Date).ToString('o') + [Environment]::NewLine + $_.Exception.ToString()
    try { Write-LaunchLog $details } catch { }
    try {
        Add-Type -AssemblyName PresentationFramework
        [System.Windows.MessageBox]::Show(
            'Launch failed: ' + $failureMessage + [Environment]::NewLine + [Environment]::NewLine +
            'Diagnostic log: ' + $script:activeLogPath,
            'Portable Photoshop Batch',
            'OK',
            'Error'
        ) | Out-Null
    }
    catch { }
    Write-Error $details
    exit 1
}

