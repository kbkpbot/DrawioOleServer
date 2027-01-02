param([switch]$Unregister, [switch]$Machine, [switch]$UseCustomHandler, [string]$ExePath)
$ErrorActionPreference = 'Stop'
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($path in $paths) {
    if (Test-Path $path) {
      if ($Recurse) { Remove-Item $path -Recurse -Force -ErrorAction SilentlyContinue }
      else { Remove-Item $path -Force -ErrorAction SilentlyContinue }
    }
  }
}
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$base = if ($Machine) { 'HKLM:\SOFTWARE\Classes' } else { 'HKCU:\Software\Classes' }
$hive = if ($Machine) { [Microsoft.Win32.Registry]::LocalMachine } else { [Microsoft.Win32.Registry]::CurrentUser }
$hiveRoot = if ($Machine) { 'SOFTWARE\Classes' } else { 'Software\Classes' }
$clsid = '{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$handler = '{2F1A9E40-8B31-4C7D-9E52-6A1B3C4D5E60}'
$oleHandler = '{C8B2E4D0-7A1F-4C6B-9E3A-5D2F1B8C7A11}'
$cat = '{89BCB740-6119-101A-BCB7-00DD010655AF}'
if (-not $ExePath) { $ExePath = Join-Path $root 'out\DrawioOleServer.exe' }
$exe = "`"$ExePath`""
$dllPath = Join-Path (Split-Path -Parent $ExePath) 'DrawioOleHandler.dll'
$dll = "`"$dllPath`""
$backupDir = if ($Machine) { Join-Path $env:ProgramData 'DrawioOleServerAssoc' } else { Join-Path $env:LOCALAPPDATA 'DrawioOleServerAssoc' }
$backupName = if ($Machine) { 'drawio-assoc-machine.json' } else { 'drawio-assoc-user.json' }
$backup = Join-Path $backupDir $backupName
if ($Machine -and -not (Test-Path $backup)) {
  # Earlier builds stored the machine-wide backup per user; keep unregister compatible.
  $legacy = Join-Path $env:LOCALAPPDATA (Join-Path 'DrawioOleServerAssoc' $backupName)
  if (Test-Path $legacy) { $backup = $legacy }
}

function Set-Reg([string]$sub, [string]$name, [string]$value) {
  $k = $hive.CreateSubKey((Join-Path $hiveRoot $sub))
  try {
    if ($name -eq '(default)') { $k.SetValue('', $value, [Microsoft.Win32.RegistryValueKind]::String) }
    else { $k.SetValue($name, $value, [Microsoft.Win32.RegistryValueKind]::String) }
  } finally { $k.Close() }
}

function Test-OwnedAssoc {
  $k = $hive.OpenSubKey((Join-Path $hiveRoot '.drawio'))
  if ($null -eq $k) { return $false }
  try {
    return ($k.GetValue('', $null) -eq 'DrawioOle.Document' -and
            $k.GetValue('PersistentHandler', $null) -eq $handler)
  } finally { $k.Close() }
}

function Backup-DrawioAssoc {
  # If the association already points at this server, keep an existing real
  # backup; if there is none, there is no user state to preserve (unregister's
  # no-backup path removes only values owned by this server).
  if (Test-OwnedAssoc) { return }
  $keyPath = Join-Path $hiveRoot '.drawio'
  $k = $hive.OpenSubKey($keyPath)
  $state = [ordered]@{ existed = ($null -ne $k); default = $null; persistentHandler = $null }
  if ($null -ne $k) {
    $state.default = $k.GetValue('', $null)
    $state.persistentHandler = $k.GetValue('PersistentHandler', $null)
    $k.Close()
  }
  New-Item -ItemType Directory -Force $backupDir | Out-Null
  ($state | ConvertTo-Json -Compress) | Set-Content -Path $backup -Encoding ASCII
}

function Restore-DrawioAssoc {
  $keyPath = Join-Path $hiveRoot '.drawio'
  if (-not (Test-Path $backup)) {
    # No backup: remove only values owned by this server, never the whole .drawio key.
    $k = $hive.OpenSubKey($keyPath, $true)
    if ($null -ne $k) {
      if ($k.GetValue('PersistentHandler', $null) -eq $handler) { $k.DeleteValue('PersistentHandler', $false) }
      if ($k.GetValue('', $null) -eq 'DrawioOle.Document') {
        $subCount = @($k.GetSubKeyNames()).Count
        $otherValues = @($k.GetValueNames()) | Where-Object { $_ -ne '' }
        $k.Close()
        if ($subCount -eq 0 -and $otherValues.Count -eq 0) {
          try { $hive.DeleteSubKey($keyPath, $false) } catch { }
        } else {
          $k2 = $hive.OpenSubKey($keyPath, $true)
          if ($null -ne $k2) { $k2.DeleteValue('', $false); $k2.Close() }
        }
      } else { $k.Close() }
    }
    return
  }
  $state = Get-Content $backup -Raw | ConvertFrom-Json
  if (-not $state.existed) {
    try { $hive.DeleteSubKey($keyPath, $false) } catch { }
    return
  }
  $k = $hive.CreateSubKey($keyPath)
  try {
    if ($null -eq $state.default) { $k.DeleteValue('', $false) }
    else { $k.SetValue('', [string]$state.default, [Microsoft.Win32.RegistryValueKind]::String) }
    if ($null -eq $state.persistentHandler) { $k.DeleteValue('PersistentHandler', $false) }
    else { $k.SetValue('PersistentHandler', [string]$state.persistentHandler, [Microsoft.Win32.RegistryValueKind]::String) }
  } finally { $k.Close() }
}

if ($Unregister) {
  Invoke-SafeRemove @("$base\CLSID\$clsid") -Recurse
  Invoke-SafeRemove @("$base\DrawioOle.Document") -Recurse
  Invoke-SafeRemove @("$base\CLSID\$handler") -Recurse
  Invoke-SafeRemove @("$base\CLSID\$oleHandler") -Recurse
  Restore-DrawioAssoc
} else {
  Backup-DrawioAssoc
  # Windows caches the per-user LocalServer32 path: after the value changes, COM keeps
  # launching the old executable until the key is deleted or the machine reboots.
  # Deleting the owned CLSID key tree before re-creating it drops that cached entry.
  $clsKey = Join-Path $hiveRoot "CLSID\$clsid"
  $existing = $hive.OpenSubKey((Join-Path $clsKey 'LocalServer32'))
  $oldExe = $null
  if ($null -ne $existing) {
    $oldExe = $existing.GetValue('', $null)
    $existing.Close()
  }
  if ($null -ne $oldExe -and $oldExe -ne $exe) {
    try { $hive.DeleteSubKeyTree($clsKey, $false) } catch { }
  }
  Set-Reg "CLSID\$clsid" '(default)' 'Draw.io Diagram'
  Set-Reg "CLSID\$clsid\LocalServer32" '(default)' $exe
  # Experimental custom handler (opt-in): fixes Word "Create from file" activation display
  # but breaks WPS insertion and does not fix Word save-back. Default stays ole32.dll.
  if ($UseCustomHandler) {
    Set-Reg "CLSID\$clsid\InprocHandler32" '(default)' $dll
    Set-Reg "CLSID\$oleHandler" '(default)' 'Draw.io OLE Handler'
    Set-Reg "CLSID\$oleHandler\InprocServer32" '(default)' $dll
    Set-Reg "CLSID\$oleHandler\InprocServer32" 'ThreadingModel' 'Apartment'
  } else {
    Set-Reg "CLSID\$clsid\InprocHandler32" '(default)' 'ole32.dll'
    Invoke-SafeRemove @("$base\CLSID\$oleHandler") -Recurse
  }
  Set-Reg "CLSID\$clsid\ProgID" '(default)' 'DrawioOle.Document'
  Set-Reg "CLSID\$clsid\Insertable" '(default)' ''
  Set-Reg "CLSID\$clsid\MiscStatus" '(default)' '0'
  # 655376 = OLEMISC_SETCLIENTSITEFIRST (0x20000) | OLEMISC_IGNOREACTIVATEWHENVISIBLE
  # (0x80000) | OLEMISC_CANTLINKINSIDE (0x10). Must not contain
  # OLEMISC_RECOMPOSEONRESIZE (0x1): Word locks InlineShape size when set.
  Set-Reg "CLSID\$clsid\MiscStatus\1" '(default)' '655376'
  Set-Reg "CLSID\$clsid\DefaultIcon" '(default)' "$exe,0"
  Set-Reg "CLSID\$clsid" 'DefaultExtension' '.drawio,Draw.io Diagram (.drawio)'
  Set-Reg "CLSID\$clsid\AuxUserType" '2' 'Draw.io'
  Set-Reg "CLSID\$clsid\AuxUserType" '3' 'Draw.io Diagram'
  Set-Reg "CLSID\$clsid\Implemented Categories\{000C0118-0000-0000-C000-000000000046}" '(default)' ''
  Set-Reg "CLSID\$clsid\Verb\0" '(default)' '&Edit'
  Set-Reg "CLSID\$clsid\Verb\1" '(default)' '&Open'
  Set-Reg "DrawioOle.Document" '(default)' 'Draw.io Diagram'
  Set-Reg "DrawioOle.Document\CLSID" '(default)' $clsid
  # Office's Insert Object list enumerates ProgID-level Insertable/StdFileEditing keys
  # (MSDN OleUIInsertObject / Protocol\StdFileEditing), not only CLSID-level keys.
  Set-Reg "DrawioOle.Document\Insertable" '(default)' ''
  Set-Reg "DrawioOle.Document\DocObject" '(default)' '0'
  Set-Reg "DrawioOle.Document\protocol\StdFileEditing\server" '(default)' $exe
  Set-Reg "DrawioOle.Document\protocol\StdFileEditing\verb\0" '(default)' '&Edit'
  # OLE persistent handler so Office "Create from file" calls our IPersistFile for .drawio
  Set-Reg ".drawio" '(default)' 'DrawioOle.Document'
  Set-Reg ".drawio" 'PersistentHandler' $handler
  Set-Reg "CLSID\$handler" '(default)' 'Draw.io Persistent Handler'
  Set-Reg "CLSID\$handler\PersistentAddinsRegistered\$cat" '(default)' $clsid
}
