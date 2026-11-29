# Installs Lab Vault for the current user:
#   - copies labvault.py to %LOCALAPPDATA%\Programs\LabVault
#   - creates "Lab Vault" shortcuts on the Desktop and in the Start Menu
# Your lab data lives separately in Documents\LabVault and is never touched by this script.

$ErrorActionPreference = 'Stop'
$dest = Join-Path $env:LOCALAPPDATA 'Programs\LabVault'
New-Item -ItemType Directory -Force $dest | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'labvault.py') $dest -Force

$py = (& py -c "import sys; print(sys.executable)").Trim()
$pyw = Join-Path (Split-Path $py) 'pythonw.exe'
if (-not (Test-Path $pyw)) { throw "pythonw.exe not found next to $py" }

$shell = New-Object -ComObject WScript.Shell
$places = @(
    [Environment]::GetFolderPath('Desktop'),
    (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs')
)
foreach ($dir in $places) {
    $lnk = $shell.CreateShortcut((Join-Path $dir 'Lab Vault.lnk'))
    $lnk.TargetPath = $pyw
    $lnk.Arguments = '"' + (Join-Path $dest 'labvault.py') + '"'
    $lnk.WorkingDirectory = $dest
    $lnk.IconLocation = "$env:SystemRoot\System32\imageres.dll,174"
    $lnk.Description = 'Keep copies of your lab work and track Google Form submissions'
    $lnk.Save()
    Write-Output "Shortcut: $(Join-Path $dir 'Lab Vault.lnk')"
}
Write-Output "Installed to $dest"
