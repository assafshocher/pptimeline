# Read-only inventory. Do not start or register PowerPoint as part of this check.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$registered = $false
$serverExists = $false
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ([Environment]::Is64BitOperatingSystem) { $views += [Microsoft.Win32.RegistryView]::Registry64 }
foreach ($view in $views) {
    $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::ClassesRoot,$view)
    $progKey = $null
    $key = $null
    try {
        $progKey = $root.OpenSubKey('PowerPoint.Application\CLSID')
        if ($null -eq $progKey) { continue }
        $clsid = [string]$progKey.GetValue('')
        if (!$clsid) { continue }
        $registered = $true
        $key = $root.OpenSubKey('CLSID\' + $clsid + '\LocalServer32')
        if ($null -eq $key) { continue }
        $entry = [Environment]::ExpandEnvironmentVariables([string]$key.GetValue(''))
        $match = [regex]::Match($entry, '(?i)^\s*"?([^"]*?POWERPNT\.EXE)(?:"|\s|$)')
        if ($match.Success -and [IO.File]::Exists($match.Groups[1].Value)) { $serverExists = $true; break }
    } finally {
        if ($null -ne $key) { $key.Dispose() }
        if ($null -ne $progKey) { $progKey.Dispose() }
        $root.Dispose()
    }
}
if (!$registered) {
    $text = 'Desktop Office integration: skipped. PowerPoint.Application is not registered on this runner.'
} elseif (!$serverExists) {
    $text = 'Desktop Office integration: skipped. The registered PowerPoint server executable could not be verified on this runner.'
} else {
    $text = 'PowerPoint COM registration and executable detected. Live desktop verification requires an interactive Office session; run the packaged Verify Windows command there.'
}
Write-Output $text
if ($env:GITHUB_STEP_SUMMARY) { Add-Content -LiteralPath $env:GITHUB_STEP_SUMMARY -Value $text -Encoding UTF8 }
