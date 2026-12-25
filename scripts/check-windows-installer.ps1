# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
$ErrorActionPreference = 'Stop'
if ($env:GITHUB_ACTIONS -ne 'true' -or $env:RUNNER_OS -ne 'Windows' -or $env:MOKREW_TEST_RUNNER -ne 'github-hosted') {
  throw 'This check installs software only on a disposable GitHub-hosted Windows runner.'
}
$setup = @(Get-ChildItem -Path 'dist/installers/*-setup.exe')
if ($setup.Count -ne 1) { throw 'Expected exactly one Windows installer' }
$version = (Get-Content -Raw -LiteralPath package.json | ConvertFrom-Json).version
$bin = Join-Path $env:USERPROFILE '.local\bin'
$entry = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew'
$location = Join-Path $env:RUNNER_TEMP "Mokrew 测试 $([guid]::NewGuid())"
$uninstaller = Join-Path $location 'Uninstall.exe'
$exe = Join-Path $location 'app\mokrew.exe'
$shortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'Mokrew.lnk'
$commands = @('mk.cmd', 'mokrew.cmd') | ForEach-Object { Join-Path $bin $_ }
foreach ($path in @($location, $shortcut, $entry) + $commands) {
  if (Test-Path -LiteralPath $path) { throw "Unexpected existing installation at $path" }
}

function Invoke-MokrewSetup([string]$destination) {
  # NSIS requires the unquoted /D destination to be the final argument.
  $process = Start-Process -FilePath $setup[0].FullName -ArgumentList "/S /D=$destination" -Wait -PassThru
  return $process.ExitCode
}
function Assert-MokrewRegistration([bool]$installed) {
  foreach ($path in @($entry, $shortcut, $exe, $uninstaller) + $commands) {
    if ((Test-Path -LiteralPath $path) -ne $installed) { throw "Wrong installation state at $path" }
  }
  foreach ($ext in '.docx', '.xlsx', '.pptx', '.pdf') {
    $key = Get-Item -LiteralPath "HKCU:\Software\Classes\$ext\OpenWithProgids" -ErrorAction SilentlyContinue
    if (($null -ne $key -and $key.GetValueNames() -contains 'Mokrew.Document') -ne $installed) {
      throw "Wrong Open With registration for $ext"
    }
  }
}

# A pre-existing app directory must not be replaced by a fresh install.
$occupied = "$location occupied"
$otherApp = New-Item -ItemType Directory -Path (Join-Path $occupied 'app') -Force
$original = Join-Path $otherApp.FullName 'original.txt'
Set-Content -LiteralPath $original -Value 'keep'
if ((Invoke-MokrewSetup $occupied) -eq 0 -or (Get-Content -LiteralPath $original) -ne 'keep') {
  throw 'The installer did not protect a foreign application directory'
}
$note = Join-Path $location '用户文件.txt'
foreach ($cycle in 1, 2) {
  if ((Invoke-MokrewSetup $location) -ne 0) { throw "Installation failed on pass $cycle" }
  Assert-MokrewRegistration $true
  $registration = Get-ItemProperty -LiteralPath $entry
  if ($registration.InstallLocation -ne $location -or $registration.DisplayVersion -ne $version) {
    throw 'Unexpected installation path or version'
  }
  $entries = [Environment]::GetEnvironmentVariable('Path', 'User') -split ';'
  if (@($entries | Where-Object { $_ -eq $bin }).Count -ne 1) { throw 'Missing or duplicate CLI PATH entry' }
  foreach ($command in $commands) {
    $actual = & $command version --json
    if ($LASTEXITCODE -ne 0 -or ($actual | ConvertFrom-Json) -ne $version) { throw "Wrong version from $command" }
  }
  if ($cycle -eq 1) { Set-Content -LiteralPath $note -Value 'preserve' }
  if ((Get-Content -LiteralPath $note) -ne 'preserve') { throw 'Reinstallation changed an unrelated file' }
  Write-Host "Verified installation pass $cycle with a Unicode path and spaces."
}
$removed = Start-Process -FilePath $uninstaller -ArgumentList '/S' -Wait -PassThru
if ($removed.ExitCode -ne 0) { throw 'Uninstallation failed' }
Assert-MokrewRegistration $false
if ((Get-Content -LiteralPath $note) -ne 'preserve') { throw 'Uninstallation changed an unrelated file' }
Write-Host 'Verified removal of Mokrew files, CLI entries, shortcut and file associations. Unrelated files were kept.'
