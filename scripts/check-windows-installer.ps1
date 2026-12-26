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
$marker = Join-Path $env:USERPROFILE '.local\.mokrew-cli-path'
$shared = (Test-Path -LiteralPath $bin) -and @(Get-ChildItem -LiteralPath $bin -Force).Count -gt 0
$environment = Get-Item -LiteralPath 'HKCU:\Environment'
$priorPath = $environment.GetValue('Path', $null, 'DoNotExpandEnvironmentNames')
$priorKind = if ($null -ne $priorPath) { $environment.GetValueKind('Path') }
$existing = @([Environment]::GetEnvironmentVariable('Path', 'User') -split ';' |
  Where-Object { $_.Trim().Trim([char]34).TrimEnd('\', '/') -eq $bin }).Count
$withBin = if ($existing) { $priorPath } elseif ($priorPath) { "$priorPath;$bin" } else { $bin }
$entry = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew'
$location = Join-Path $env:RUNNER_TEMP "Mokrew 测试 $([guid]::NewGuid())"
$uninstaller = Join-Path $location 'Uninstall.exe'
$exe = Join-Path $location 'app\mokrew.exe'
$shortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'Mokrew.lnk'
$commands = @('mk.cmd', 'mokrew.cmd') | ForEach-Object { Join-Path $bin $_ }
foreach ($path in @($location, $shortcut, $entry, $marker) + $commands) {
  if (Test-Path -LiteralPath $path) { throw "Unexpected existing installation at $path" }
}

function Invoke-MokrewSetup([string]$destination, $temporaryLock = $null) {
  # NSIS requires the unquoted /D destination to be the final argument.
  $process = Start-Process -FilePath $setup[0].FullName -ArgumentList "/S /D=$destination" -PassThru
  if ($temporaryLock) {
    try {
      if ($process.WaitForExit(6500)) { throw "Setup did not wait for the directory lock (exit $($process.ExitCode))" }
    } finally { $temporaryLock.Dispose() }
  }
  $process.WaitForExit()
  return $process.ExitCode
}

function Invoke-MokrewUninstall([switch]$holdImage) {
  # Otherwise the launcher returns its own exit code instead of the worker's.
  # Run a temporary copy so the installer can delete the original executable.
  $worker = Join-Path $env:RUNNER_TEMP "uninstall-$([guid]::NewGuid()).exe"
  Copy-Item -LiteralPath $uninstaller -Destination $worker
  try {
    $process = Start-Process -FilePath $worker -ArgumentList "/S _?=$location" -PassThru
    if ($holdImage) {
      # Lock the renamed image, not the live app directory. The CLI can still run.
      $timer = [Diagnostics.Stopwatch]::StartNew()
      $handle = $null
      do {
        foreach ($stage in [IO.Directory]::GetDirectories($location)) {
          if ($stage -eq $app -or $stage -eq $foreign.FullName) { continue }
          $image = Join-Path $stage 'mokrew.exe'
          if ([IO.File]::Exists($image)) {
            $handle = [InstallerProbe]::Hold($image)
            break
          }
        }
        if (!$handle -and ($process.WaitForExit(10) -or $timer.Elapsed.TotalSeconds -gt 30)) {
          throw 'Could not observe the staged executable during removal'
        }
      } until ($handle)
      try {
        # Once the other files are gone, only a retry can remove the locked image.
        while ([IO.Directory]::GetFileSystemEntries($stage).Length -gt 1) {
          if ($process.WaitForExit(20) -or $timer.Elapsed.TotalSeconds -gt 90) {
            throw 'Uninstaller failed to clean the other files around the locked image'
          }
        }
        if ($process.WaitForExit(500)) { throw 'Uninstaller did not wait for the locked executable' }
      } finally { $handle.Dispose() }
    }
  } finally {
    if ($process) { $process.WaitForExit() }
    # The image can stay mapped briefly after WaitForExit on Windows on Arm.
    for ($attempt = 0; ; $attempt++) {
      try { Remove-Item -LiteralPath $worker -Force -ErrorAction Stop; break }
      catch {
        if ($attempt -ge 50) { throw }
        Start-Sleep -Milliseconds 100
      }
    }
  }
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
  $expectedPath = if ($installed -or $shared) { $withBin } else { $priorPath }
  if ($environment.GetValue('Path', $null, 'DoNotExpandEnvironmentNames') -cne $expectedPath) {
    throw 'User PATH did not match the original entries and expected Mokrew command path'
  }
  if ($null -ne $priorKind -and $environment.GetValueKind('Path') -ne $priorKind) {
    throw 'The installer changed the registry type of the user PATH'
  }
  if ((Test-Path -LiteralPath $marker) -ne (!$existing -and ($installed -or $shared))) {
    throw 'Incorrect ownership of the Mokrew command path'
  }
  $expected = @('用户文件.txt', 'nscABCD.tmp')
  if ($installed) { $expected += @('app', 'Uninstall.exe') }
  $actual = @(Get-ChildItem -Force -LiteralPath $location -Name)
  if (Compare-Object $expected $actual) { throw "Unexpected installation directory contents: $actual" }
  if ((Get-Content -LiteralPath $note) -ne 'preserve' -or (Get-Content -LiteralPath $foreignExe) -ne 'keep') {
    throw 'An unrelated file in the installation directory was changed'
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
$otherUninstaller = Join-Path $occupied 'Uninstall.exe'
Rename-Item -LiteralPath $otherApp.FullName -NewName 'other'
Set-Content -LiteralPath $otherUninstaller -Value 'other uninstaller'
if ((Invoke-MokrewSetup $occupied) -eq 0 -or (Get-Content -LiteralPath $otherUninstaller) -ne 'other uninstaller') {
  throw 'The installer did not protect a foreign uninstaller'
}
$note = Join-Path $location '用户文件.txt'
$app = Join-Path $location 'app'
$foreign = New-Item -ItemType Directory -Path (Join-Path $location 'nscABCD.tmp') -Force
$foreignExe = Join-Path $foreign.FullName 'mokrew.exe'
Set-Content -LiteralPath $foreignExe -Value 'keep'
Set-Content -LiteralPath $note -Value 'preserve'
foreach ($cycle in 1, 2) {
  $lock = $null
  if ($cycle -eq 2) {
    $lock = [InstallerProbe]::Hold($app)
    try {
      if ((Invoke-MokrewSetup $location) -eq 0) { throw 'Setup replaced a locked installation' }
      if ((Invoke-MokrewUninstall) -eq 0) { throw 'Uninstall reported success on a locked installation' }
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
  foreach ($command in $commands) {
    $actual = & $command version --json
    if ($LASTEXITCODE -ne 0 -or ($actual | ConvertFrom-Json) -ne $version) { throw "Wrong version from $command" }
  }
  Write-Host "Verified installation pass $cycle with a Unicode path and spaces."
}
$code = Invoke-MokrewUninstall -holdImage
if ($code -ne 0) { throw "Uninstallation failed with exit code $code" }
Assert-MokrewRegistration $false
Write-Host 'Verified removal of Mokrew files, CLI entries, shortcut and file associations. Unrelated files were kept.'
