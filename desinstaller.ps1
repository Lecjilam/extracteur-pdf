# Extracteur PDF pour Excel - desinstallation complete
# Lancement : iex ((New-Object Net.WebClient).DownloadString('https://lecjilam.github.io/extracteur-pdf/desinstaller.ps1'))
$base = 'https://lecjilam.github.io/extracteur-pdf'
$self = "iex ((New-Object Net.WebClient).DownloadString('$base/desinstaller.ps1'))"

$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $admin) {
  Write-Host "Windows va demander l'autorisation administrateur : clique sur Oui." -ForegroundColor Yellow
  Start-Process powershell -Verb RunAs -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', $self
  return
}

function Etape($t) { Write-Host "  -> $t" -ForegroundColor Cyan }
Write-Host ""
Write-Host "  Desinstallation d'Extracteur PDF pour Excel" -ForegroundColor Green
Write-Host "  -------------------------------------------"
if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
  Write-Host "  Excel est ouvert. Enregistre ton travail et ferme Excel." -ForegroundColor Yellow
  Read-Host "  Puis appuie sur Entree pour continuer"
  Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
  Start-Sleep 2
}
Etape "Suppression du dossier partage"
Remove-SmbShare -Name ExtracteurPDF -Force -ErrorAction SilentlyContinue
Etape "Suppression des declarations dans Excel"
Remove-Item -Recurse -Force 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{8B1C3E2A-6F4D-4B7A-9E21-5C3D7A9F1B60}' -ErrorAction SilentlyContinue
Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -Name '6f3c2a9e-4b1d-4e8a-9c57-2d0b8e1f7a43' -ErrorAction SilentlyContinue
Etape "Suppression des fichiers (manifeste, cache des complements)"
Remove-Item -Recurse -Force (Join-Path $env:LOCALAPPDATA 'ExtracteurPDF') -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force (Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef') -ErrorAction SilentlyContinue

$m = "Extracteur PDF a ete retire de ce PC.`n`nTes classeurs ne sont pas modifies (valeurs, feuille Sources_PDF et PDF integres restent dedans).`n`nSi tu arretes definitivement l'outil, pense a supprimer le code sur GitHub :`nSettings > tout en bas 'Danger Zone' > 'Delete this repository'.`nLa page va s'ouvrir quand tu cliques sur OK."
Write-Host ""
Write-Host $m -ForegroundColor Green
try { (New-Object -ComObject WScript.Shell).Popup($m, 0, 'Extracteur PDF - desinstallation', 64) | Out-Null } catch { }
Start-Process 'https://github.com/Lecjilam/extracteur-pdf/settings'
Write-Host ""
Read-Host "  Appuie sur Entree pour fermer cette fenetre"
