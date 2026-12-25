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

function Invoke-MokrewSetup([string]$destination, $temporaryLock = $null) {
  # NSIS requires the unquoted /D destination to be the final argument.
  $process = Start-Process -FilePath $setup[0].FullName -ArgumentList "/S /D=$destination" -PassThru
  if ($temporaryLock) {
    try {
      if ($process.WaitForExit(2000)) { throw "Setup did not wait for the directory lock (exit $($process.ExitCode))" }
    } finally { $temporaryLock.Dispose() }
  }
  $process.WaitForExit()
  return $process.ExitCode
}

# Open the installed directory for reading, without sharing delete access.
# Holding the directory itself tests the rename regardless of antivirus timing.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
public static class InstallerProbe {
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
  static extern SafeFileHandle CreateFile(string path, uint access, uint share,
    IntPtr security, uint creation, uint flags, IntPtr template);
  public static SafeFileHandle Hold(string path) {
    var handle = CreateFile(path, 0x80000000, 3, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero);
    if (handle.IsInvalid) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
    return handle;
  }
}
'@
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
  $lock = $null
  if ($cycle -eq 2) {
    $app = Join-Path $location 'app'
    $lock = [InstallerProbe]::Hold($app)
    try {
      if ((Invoke-MokrewSetup $location) -eq 0) { throw 'Setup replaced a locked installation' }
      $null = Start-Process -FilePath $uninstaller -ArgumentList '/S' -Wait -PassThru
      Assert-MokrewRegistration $true
    } finally { $lock.Dispose() }
    Write-Host 'A persistent lock preserved the installation on update and removal.'

    # A failed registration after extraction must put back the previous app.
    $probe = Join-Path $app 'rollback-probe.txt'
    Set-Content -LiteralPath $probe -Value 'previous'
    $originalCommand = [IO.File]::ReadAllBytes($commands[0])
    try {
      Set-Content -LiteralPath $commands[0] -Value 'foreign'
      if ((Invoke-MokrewSetup $location) -eq 0) { throw 'Setup replaced an unmanaged CLI command' }
      Assert-MokrewRegistration $true
      if ((Get-Content -LiteralPath $probe) -ne 'previous' -or (Get-Content -LiteralPath $commands[0]) -ne 'foreign') {
        throw 'Failed registration did not preserve the app and unmanaged command'
      }
    } finally { [IO.File]::WriteAllBytes($commands[0], $originalCommand) }
    Write-Host 'Failed registration restored the previous app and kept the unmanaged command.'
    $lock = [InstallerProbe]::Hold($app)
  }
  $code = Invoke-MokrewSetup $location $lock
  if ($code -ne 0) { throw "Installation failed on pass $cycle with exit code $code" }
  if ($cycle -eq 2 -and (Test-Path -LiteralPath $probe)) { throw 'Update retained stale app files' }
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
if (@(Get-ChildItem -Force -LiteralPath $location).Count -ne 1) { throw 'Uninstall left staging files behind' }
if ((Get-Content -LiteralPath $note) -ne 'preserve') { throw 'Uninstallation changed an unrelated file' }
Write-Host 'Verified removal of Mokrew files, CLI entries, shortcut and file associations. Unrelated files were kept.'
