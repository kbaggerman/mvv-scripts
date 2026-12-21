# Throwaway test harness for windows/Change-CdromDriveLetter_2026.ps1 on a GitHub Actions Windows runner.
# Not for merge: remove before the PR.
param([string] $IsoDir = "$env:RUNNER_TEMP\isos")
$ErrorActionPreference = 'Stop'
$script = Join-Path $PSScriptRoot '..\..\windows\Change-CdromDriveLetter_2026.ps1' | Resolve-Path
$results = [System.Collections.Generic.List[object]]::new()

function Get-CdLetters { @(Get-CimInstance -ClassName Win32_CDROMDrive | Where-Object { $_.Drive } | ForEach-Object { [string] $_.Drive } | Sort-Object) }
function Show-State($label) {
    Write-Host "--- state $label"
    Get-CimInstance -ClassName Win32_CDROMDrive | Format-Table Drive, Name, Caption -AutoSize | Out-String | Write-Host
    & mountvol.exe | Select-String -Pattern '^\s+[A-Z]:\\' | ForEach-Object { Write-Host $_.Line }
}
function Invoke-Case($name, [scriptblock] $run, [scriptblock] $check) {
    Write-Host "`n===== $name"
    $out = $null; $err = $null
    try { $out = & $run 2>&1 | Out-String } catch { $err = $_.Exception.Message }
    if ($out) { Write-Host $out }
    if ($err) { Write-Host "THROWN: $err" }
    $ok = & $check $err
    $after = (Get-CdLetters) -join ','
    Write-Host ("RESULT {0}: {1} (CD-ROM letters after: {2})" -f $name, $(if ($ok) { 'PASS' } else { 'FAIL' }), $after)
    $results.Add([pscustomobject]@{ Case = $name; Result = $(if ($ok) { 'PASS' } else { 'FAIL' }); Thrown = $err; LettersAfter = $after })
}
function Mount-Iso($path) {
    $img = Mount-DiskImage -ImagePath $path -PassThru
    for ($i = 0; $i -lt 30; $i++) {
        $l = ($img | Get-Volume).DriveLetter
        if ($l) { return "$($l):" }
        Start-Sleep -Seconds 1
    }
    throw "No letter for $path"
}

Write-Host "PowerShell $($PSVersionTable.PSVersion) on $((Get-CimInstance Win32_OperatingSystem).Caption) $((Get-CimInstance Win32_OperatingSystem).Version)"
Write-Host "Elevated: $(([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator))"
Write-Host "Date: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss K')"
Show-State 'before mount'

$first = Mount-Iso "$IsoDir\cd1.iso"
Write-Host "cd1.iso mounted on $first"
Show-State 'after mount'

# 1. One CD-ROM drive, free letter: the drive moves.
Invoke-Case '1 move to free letter R' { & $script -DriveLetter R } { param($e) -not $e -and ((Get-CdLetters) -join ',') -eq 'R:' }

# 2. Same command again: Unchanged.
Invoke-Case '2 same command again' { & $script -DriveLetter R | Format-Table -AutoSize } { param($e) -not $e -and ((Get-CdLetters) -join ',') -eq 'R:' }

# 3. Target letter in use (C:): stops, nothing changed.
Invoke-Case '3 target in use (C:)' { & $script -DriveLetter C } { param($e) $e -like '*C: is already in use*' -and ((Get-CdLetters) -join ',') -eq 'R:' }

# 4. Two CD-ROM drives: stops, nothing changed.
$second = Mount-Iso "$IsoDir\cd2.iso"
Write-Host "cd2.iso mounted on $second"
$before4 = (Get-CdLetters) -join ','
Invoke-Case '4 two CD-ROM drives' { & $script -DriveLetter S } { param($e) $e -like '*More than one CD-ROM drive to move*' -and ((Get-CdLetters) -join ',') -eq $before4 }
Dismount-DiskImage -ImagePath "$IsoDir\cd2.iso" | Out-Null
Start-Sleep -Seconds 2

# 5. Rollback: S1 lines commented out, target letter taken (C:). mountvol must fail and R: must come back.
$copy = Join-Path $env:RUNNER_TEMP 'Change-CdromDriveLetter_noS1.ps1'
$lines = Get-Content -LiteralPath $script
$patched = foreach ($line in $lines) {
    if ($line -match '^\$moving = ' -or $line -match '^if \(\$moving\.Count') { "# S1 disabled for test: $line" }
    elseif ($line -match '^\s+& mountvol\.exe \$target \$volume$') { $line; '    Write-Host "TEST assign exit code: $LASTEXITCODE"' }
    elseif ($line -match '^\s+& mountvol\.exe \$current \$volume \| Out-Null$') { $line; '        Write-Host "TEST restore exit code: $LASTEXITCODE"' }
    else { $line }
}
Set-Content -LiteralPath $copy -Value $patched
Write-Host "Patched copy, changed lines:"
Compare-Object $lines $patched | Format-Table -AutoSize | Out-String | Write-Host
Invoke-Case '5 rollback (S1 off, target C:)' { & $copy -DriveLetter C } { param($e) $e -like '*Could not assign C:. Restored R:*' -and ((Get-CdLetters) -join ',') -eq 'R:' }
Show-State 'end'

Write-Host "`n===== SUMMARY"
$results | Format-Table -AutoSize -Wrap | Out-String -Width 200 | Write-Host
if ($results.Result -contains 'FAIL') { exit 1 }
