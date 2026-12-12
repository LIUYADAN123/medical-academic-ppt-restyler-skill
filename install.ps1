# Install medical-academic-ppt-restyler into %USERPROFILE%\.claude\skills
$ErrorActionPreference = "Stop"
$dest = Join-Path $env:USERPROFILE ".claude\skills\medical-academic-ppt-restyler"
New-Item -ItemType Directory -Force -Path $dest | Out-Null
Copy-Item -Path "$PSScriptRoot\*" -Destination $dest -Recurse -Force
Write-Output "Installed to $dest"
Write-Output "Python deps: pip install -r `"$dest\requirements.txt`""
