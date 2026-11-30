# Inventory only. This never starts PowerPoint or changes Office settings.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$progId = 'PowerPoint.Application'
$type = [Type]::GetTypeFromProgID($progId, $false)
$serverExists = $false
if ($null -ne $type) {
    $key = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey('CLSID\' + $type.GUID.ToString('B') + '\LocalServer32')
    if ($null -ne $key) {
        try {
            $entry = [Environment]::ExpandEnvironmentVariables([string]$key.GetValue(''))
            $match = [regex]::Match($entry, '(?i)^\s*"?([^"]*?POWERPNT\.EXE)(?:"|\s|$)')
            $serverExists = $match.Success -and [IO.File]::Exists($match.Groups[1].Value)
        } finally { $key.Dispose() }
    }
}
if ($null -eq $type) {
    $text = 'Desktop Office integration: skipped. PowerPoint.Application is not registered on this runner.'
} elseif (-not $serverExists) {
    $text = 'Desktop Office integration: skipped. The registered PowerPoint server executable could not be verified on this runner.'
} else {
    $text = 'PowerPoint COM registration and executable detected. Live desktop verification requires an interactive Office session; run the packaged Verify Windows command there.'
}
Write-Output $text
if ($env:GITHUB_STEP_SUMMARY) { Add-Content -LiteralPath $env:GITHUB_STEP_SUMMARY -Value $text -Encoding UTF8 }
