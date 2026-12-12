# Extracteur PDF pour Excel - installation (Windows, Excel Microsoft 365)
# Lancement : iex ((New-Object Net.WebClient).DownloadString('https://lecjilam.github.io/extracteur-pdf/installer.ps1'))
$ErrorActionPreference = 'Stop'
$base = 'https://lecjilam.github.io/extracteur-pdf'
$self = "iex ((New-Object Net.WebClient).DownloadString('$base/installer.ps1'))"

# Droits administrateur necessaires (creation du dossier partage) : on se relance si besoin
$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $admin) {
  Write-Host "Windows va demander l'autorisation administrateur : clique sur Oui." -ForegroundColor Yellow
  Start-Process powershell -Verb RunAs -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', $self
  return
}

function Etape($t) { Write-Host "  -> $t" -ForegroundColor Cyan }
Write-Host ""
Write-Host "  Installation d'Extracteur PDF pour Excel" -ForegroundColor Green
Write-Host "  ----------------------------------------"
try {
  if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    Write-Host "  Excel est ouvert. Enregistre ton travail et ferme Excel." -ForegroundColor Yellow
    Read-Host "  Puis appuie sur Entree pour continuer"
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
    Start-Sleep 2
  }
  $d = Join-Path $env:LOCALAPPDATA 'ExtracteurPDF'
  Etape "Telechargement du manifeste"
  New-Item -ItemType Directory -Force $d | Out-Null
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  (New-Object Net.WebClient).DownloadFile("$base/manifest.xml", (Join-Path $d 'manifest.xml'))

  Etape "Creation du dossier partage (lecture seule, ton compte uniquement)"
  $u = [Security.Principal.WindowsIdentity]::GetCurrent().Name
  if (-not (Get-SmbShare -Name ExtracteurPDF -ErrorAction SilentlyContinue)) {
    New-SmbShare -Name ExtracteurPDF -Path $d -ReadAccess $u | Out-Null
  }

  Etape "Declaration du catalogue de complements dans Excel"
  $g = '{8B1C3E2A-6F4D-4B7A-9E21-5C3D7A9F1B60}'
  $k = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$g"
  New-Item -Force $k | Out-Null
  New-ItemProperty -Force $k -Name Id -Value $g | Out-Null
  New-ItemProperty -Force $k -Name Url -Value "\\$env:COMPUTERNAME\ExtracteurPDF" | Out-Null
  New-ItemProperty -Force $k -Name Flags -Value 1 -PropertyType DWord | Out-Null

  Etape "Nettoyage (ancienne declaration, cache des complements)"
  Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -Name '6f3c2a9e-4b1d-4e8a-9c57-2d0b8e1f7a43' -ErrorAction SilentlyContinue
  Remove-Item -Recurse -Force (Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef') -ErrorAction SilentlyContinue

  $m = "Installation terminee !`n`nDerniere etape, une seule fois, dans Excel :`nAccueil > Complements > Plus de complements`n> onglet DOSSIER PARTAGE > Extracteur PDF > Ajouter."
  Write-Host ""
  Write-Host $m -ForegroundColor Green
  try { (New-Object -ComObject WScript.Shell).Popup($m, 0, 'Extracteur PDF', 64) | Out-Null } catch { }
} catch {
  Write-Host ""
  Write-Host "  ERREUR : $($_.Exception.Message)" -ForegroundColor Red
  Write-Host "  Fais une capture de cette fenetre pour comprendre ce qui bloque." -ForegroundColor Red
}
Write-Host ""
Read-Host "  Appuie sur Entree pour fermer cette fenetre"
