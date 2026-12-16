# Fills in your hosting address in manifest.xml.
# Usage:  .\set-url.ps1 yourname.github.io/outlook-signature
param([Parameter(Mandatory = $true)][string]$BaseUrl)

$BaseUrl = $BaseUrl -replace '^https?://', '' -replace '/+$', ''
$path = Join-Path $PSScriptRoot 'manifest.xml'
$xml = [IO.File]::ReadAllText($path)
if ($xml -notmatch 'BASE_URL') { Write-Warning 'manifest.xml has no BASE_URL placeholder left (already set?).'; exit 1 }
[IO.File]::WriteAllText($path, $xml.Replace('BASE_URL', $BaseUrl), (New-Object Text.UTF8Encoding $false))
Write-Host "manifest.xml now points to https://$BaseUrl/"
