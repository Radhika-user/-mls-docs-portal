# MLS Procedures Auto-Sync Script
$ErrorActionPreference = "SilentlyContinue"

$source = "\\pfbafileserver\File Server\Admin Ops\Research\MLS\Procedures"
$dest = "C:\Users\karthik.padmanathan\mls_docs_portal\sample_docs"
$repo = "C:\Users\karthik.padmanathan\mls_docs_portal"
$gitExe = "$HOME\AppData\Local\Programs\Git\cmd\git.exe"
$logFile = "$repo\sync.log"

function Write-Log($msg) {
    $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    Add-Content -Path $logFile -Value "[$timestamp] $msg"
}

# 1. Check if network file server is accessible
if (-not (Test-Path -LiteralPath $source)) {
    # Exit silently if not on corporate network/VPN
    exit 0
}

# 2. Check if git exists
if (-not (Test-Path -LiteralPath $gitExe)) {
    Write-Log "Git executable not found at $gitExe"
    exit 1
}

# Prevent overlapping sync runs
$createdNew = $false
$mutex = New-Object System.Threading.Mutex($true, "Global\MLS_Docs_AutoSync_Mutex", [ref]$createdNew)
if (-not $createdNew) {
    exit 0
}

try {
    Set-Location $repo

    # 3. Pull any UI uploads/deletes from GitHub (Cloud UI -> Office File Server)
    & $gitExe fetch origin main 2>$null
    $remoteAhead = (& $gitExe rev-list --count HEAD..origin/main 2>$null)
    if ([int]$remoteAhead -gt 0) {
        $remoteChanges = & $gitExe -c core.quotePath=false diff --name-status HEAD..origin/main -- sample_docs 2>$null
        $pullOut = & $gitExe pull --rebase --autostash origin main 2>&1
        if ($LASTEXITCODE -eq 0 -and $remoteChanges) {
            Write-Log "Cloud UI changes detected from GitHub. Applying to network file server..."
            foreach ($line in $remoteChanges) {
                if (-not $line) { continue }
                $parts = $line -split "`t"
                $op = $parts[0].Trim()
                if ($op -match '^[AM]$' -and $parts.Count -ge 2) {
                    $rel = ($parts[1].Trim('"') -replace '^sample_docs[/\\]', '') -replace '/', '\'
                    $srcLocal = Join-Path $dest $rel
                    $dstShare = Join-Path $source $rel
                    if (Test-Path -LiteralPath $srcLocal) {
                        $dstParent = Split-Path -Parent $dstShare
                        if (-not (Test-Path -LiteralPath $dstParent)) {
                            New-Item -ItemType Directory -Path $dstParent -Force | Out-Null
                        }
                        Copy-Item -LiteralPath $srcLocal -Destination $dstShare -Force
                        Write-Log "Replicated upload/update to share: $rel"
                    }
                } elseif ($op -eq 'D' -and $parts.Count -ge 2) {
                    $rel = ($parts[1].Trim('"') -replace '^sample_docs[/\\]', '') -replace '/', '\'
                    $dstShare = Join-Path $source $rel
                    if (Test-Path -LiteralPath $dstShare) {
                        Remove-Item -LiteralPath $dstShare -Force
                        Write-Log "Replicated deletion to share: $rel"
                    }
                } elseif ($op -match '^R' -and $parts.Count -ge 3) {
                    $oldRel = ($parts[1].Trim('"') -replace '^sample_docs[/\\]', '') -replace '/', '\'
                    $newRel = ($parts[2].Trim('"') -replace '^sample_docs[/\\]', '') -replace '/', '\'
                    $oldShare = Join-Path $source $oldRel
                    $newShare = Join-Path $source $newRel
                    $srcLocal = Join-Path $dest $newRel
                    if (Test-Path -LiteralPath $oldShare) {
                        Remove-Item -LiteralPath $oldShare -Force
                    }
                    if (Test-Path -LiteralPath $srcLocal) {
                        $dstParent = Split-Path -Parent $newShare
                        if (-not (Test-Path -LiteralPath $dstParent)) {
                            New-Item -ItemType Directory -Path $dstParent -Force | Out-Null
                        }
                        Copy-Item -LiteralPath $srcLocal -Destination $newShare -Force
                    }
                }
            }
        } else {
            Write-Log "Git pull check: $pullOut"
        }
    }

    # 4. Robocopy files from network share to local sample_docs
    # Robocopy exit codes: 0 = no changes, 1 = files copied successfully
    $robocopyArgs = @(
        $source,
        $dest,
        "/MIR",
        "/FFT",
        "/Z",
        "/NP",
        "/NDL",
        "/NJH",
        "/NJS",
        "/XF", "~$*", "~*", "*.tmp", "Thumbs.db"
    )

    & robocopy.exe @robocopyArgs
    $roboExit = $LASTEXITCODE

    # 5. Check git status to see if anything changed (additions, modifications, or deletions)
    $status = & $gitExe status --porcelain "sample_docs"

    if ($status) {
        Write-Log "Document changes detected (add/update/delete). Committing and pushing to GitHub..."
        & $gitExe add -A sample_docs
        & $gitExe commit -m "Auto-sync: updated procedures from network file server"
        $pushOutput = & $gitExe push origin main 2>&1
        Write-Log "Push complete: $pushOutput"
    } else {
        # Retry push if a prior commit is still ahead of origin/main
        $aheadCount = (& $gitExe rev-list --count origin/main..HEAD 2>$null)
        if ([int]$aheadCount -gt 0) {
            Write-Log "Found $aheadCount unpushed commit(s). Retrying push to GitHub..."
            $pushOutput = & $gitExe push origin main 2>&1
            Write-Log "Retry push complete: $pushOutput"
        } else {
            Write-Log "Sync check OK: No new changes on file server."
        }
        if (Test-Path $logFile) {
            $lines = Get-Content $logFile -Tail 20
            Set-Content -Path $logFile -Value $lines
        }
    }
} finally {
    $mutex.ReleaseMutex() | Out-Null
    $mutex.Dispose()
}
