# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE

$ErrorActionPreference = 'Stop'
if (-not $IsWindows -or $PSVersionTable.PSVersion.Major -lt 7) {
    throw 'Run the Windows suites with PowerShell 7 on Windows.'
}

# Fail on a missing fixture instead of silently losing its platform coverage.
$env:MOKREW_TEST_POWERSHELL = (Get-Process -Id $PID).Path
if (-not $env:MOKREW_TEST_CHROME_EXTENSION) {
    $env:MOKREW_TEST_CHROME_EXTENSION = Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe'
}
if (-not $env:MOKREW_MAKENSIS) { $env:MOKREW_MAKENSIS = 'makensis.exe' }
foreach ($tool in @('git.exe', 'rg.exe', 'powershell.exe', $env:MOKREW_TEST_CHROME_EXTENSION, $env:MOKREW_MAKENSIS)) {
    Get-Command $tool -CommandType Application | Out-Null
}
foreach ($name in @('ffmpeg', 'ffprobe')) {
    $key = 'MOKREW_' + $name.ToUpperInvariant()
    if (-not (Test-Path "Env:$key")) {
        Set-Item "Env:$key" (Get-Command "$name.exe" -CommandType Application).Source
    }
}

# Keep PTY timing and Chrome profile registration independent of the rest of the suite.
$isolated = @('host-tools.test.mjs', 'external-terminal.test.mjs', 'account.test.mjs', 'browser-tools.test.mjs')
foreach ($suite in $isolated) {
    node --test "tests/$suite"
    if ($LASTEXITCODE) { exit $LASTEXITCODE }
}
$files = Get-ChildItem tests/*.test.mjs, packages/growth.tui.framework/tests/*.test.mjs |
    Where-Object { $_.Name -notin $isolated }
node --test --test-concurrency=2 @($files.FullName)
if ($LASTEXITCODE) { exit $LASTEXITCODE }
node dist/cli.js tui --help
if ($LASTEXITCODE) { exit $LASTEXITCODE }
