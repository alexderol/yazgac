# Yazgaç'ı Windows'a kaydeder (yalnızca bu kullanıcı için, yönetici gerekmez):
#  - build\baslatici.cs dosyasını Yazgac.exe olarak derler (Windows'taki csc.exe ile)
#  - Ayarlar > Uygulamalar > Yüklü uygulamalar listesine ekler
#  - Ayarlar > Varsayılan uygulamalar listesine ekler
#  - .docx .xlsx .xlsm .xls .csv için "Birlikte aç" menüsüne "Yazgaç" seçeneğini ekler
#  - Başlat menüsüne kısayol koyar
# Kaldırmak için:  kayit.ps1 -Kaldir   (ya da kayit-kaldir.bat)

param([switch]$Kaldir, [switch]$AyarlariAcma)

$ErrorActionPreference = 'Stop'
$proje   = $PSScriptRoot
$exe     = Join-Path $proje 'Yazgac.exe'
$ico     = Join-Path $proje 'build\icon.ico'
$kaynak  = Join-Path $proje 'build\baslatici.cs'
$surum   = (Get-Content (Join-Path $proje 'package.json') -Raw -Encoding UTF8 | ConvertFrom-Json).version
$appAdi  = 'Yazgaç'
$kayitAdi = 'Yazgac'                      # RegisteredApplications / Uninstall anahtar adı
$baslat  = Join-Path ([Environment]::GetFolderPath('Programs')) "$appAdi.lnk"

$HKCU_CLS = 'HKCU:\Software\Classes'
$UZANTILAR = @{
  '.docx' = 'Yazgac.Belge'
  '.xlsx' = 'Yazgac.Tablo'
  '.xlsm' = 'Yazgac.Tablo'
  '.xls'  = 'Yazgac.Tablo'
  '.csv'  = 'Yazgac.Tablo'
}
$PROGIDLER = @{
  'Yazgac.Belge' = 'Yazgaç Word Belgesi'
  'Yazgac.Tablo' = 'Yazgaç Excel Tablosu'
}

function Kabuk-Yenile {
  # Gezgin'e dosya ilişkilendirmelerinin değiştiğini bildir (simgeler ve menüler yenilenir)
  $imza = '[DllImport("shell32.dll")] public static extern void SHChangeNotify(int eventId, int flags, IntPtr i1, IntPtr i2);'
  try {
    $t = Add-Type -MemberDefinition $imza -Name 'Shell32Notify' -Namespace 'Yazgac' -PassThru
    $t::SHChangeNotify(0x08000000, 0x1000, [IntPtr]::Zero, [IntPtr]::Zero)
  } catch { }
}

function Sil-Anahtar($yol) {
  if (Test-Path $yol) { Remove-Item $yol -Recurse -Force }
}

# ---------------------------------------------------------------- KALDIR
if ($Kaldir) {
  foreach ($ext in $UZANTILAR.Keys) {
    $owp = "$HKCU_CLS\$ext\OpenWithProgids"
    if (Test-Path $owp) {
      Remove-ItemProperty -Path $owp -Name $UZANTILAR[$ext] -ErrorAction SilentlyContinue
    }
  }
  foreach ($progId in $PROGIDLER.Keys) { Sil-Anahtar "$HKCU_CLS\$progId" }
  Sil-Anahtar "$HKCU_CLS\Applications\Yazgac.exe"
  Sil-Anahtar "HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths\Yazgac.exe"
  Sil-Anahtar "HKCU:\Software\$kayitAdi"
  Remove-ItemProperty -Path 'HKCU:\Software\RegisteredApplications' -Name $kayitAdi -ErrorAction SilentlyContinue
  Sil-Anahtar "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$kayitAdi"
  if (Test-Path $baslat) { Remove-Item $baslat -Force }
  Kabuk-Yenile
  Write-Host "Yazgaç Windows kaydı kaldırıldı. (Proje klasörü ve Yazgac.exe silinmedi.)" -ForegroundColor Green
  exit 0
}

# ---------------------------------------------------------------- 1) Yazgac.exe derle
$electron = Join-Path $proje 'node_modules\electron\dist\electron.exe'
if (-not (Test-Path $electron)) {
  Write-Host "Electron bulunamadı. Önce baslat.bat dosyasını çalıştırın (npm install yapar)." -ForegroundColor Yellow
  exit 1
}

$csc = @(
  "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe",
  "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $csc) {
  Write-Host "C# derleyicisi (csc.exe) bulunamadı; .NET Framework 4 gerekir." -ForegroundColor Red
  exit 1
}

$derle = -not (Test-Path $exe)
if (-not $derle) { $derle = (Get-Item $kaynak).LastWriteTime -gt (Get-Item $exe).LastWriteTime }
if ($derle) {
  Write-Host "Yazgac.exe derleniyor..."
  & $csc /nologo /target:winexe /optimize /platform:anycpu "/win32icon:$ico" "/out:$exe" "/reference:System.Windows.Forms.dll" $kaynak
  if ($LASTEXITCODE -ne 0 -or -not (Test-Path $exe)) { Write-Host "Derleme başarısız." -ForegroundColor Red; exit 1 }
}
$komut = "`"$exe`" `"%1`""

# ---------------------------------------------------------------- 2) Kayıt defteri
# ProgID'ler (dosya türleri)
foreach ($progId in $PROGIDLER.Keys) {
  $k = "$HKCU_CLS\$progId"
  New-Item -Path "$k\shell\open\command" -Force | Out-Null
  New-Item -Path "$k\DefaultIcon" -Force | Out-Null
  Set-ItemProperty -Path $k -Name '(Default)' -Value $PROGIDLER[$progId]
  Set-ItemProperty -Path $k -Name 'FriendlyTypeName' -Value $PROGIDLER[$progId]
  Set-ItemProperty -Path "$k\DefaultIcon" -Name '(Default)' -Value "`"$exe`",0"
  Set-ItemProperty -Path "$k\shell\open" -Name '(Default)' -Value "$appAdi ile Aç"
  Set-ItemProperty -Path "$k\shell\open\command" -Name '(Default)' -Value $komut
}

# Uzantılar: "Birlikte aç" listesine ekle (mevcut varsayılanı değiştirmez)
foreach ($ext in $UZANTILAR.Keys) {
  $owp = "$HKCU_CLS\$ext\OpenWithProgids"
  New-Item -Path $owp -Force | Out-Null
  Set-ItemProperty -Path $owp -Name $UZANTILAR[$ext] -Value ''
}

# Uygulama kaydı (Birlikte aç diyaloğunda ad ve simge)
$appK = "$HKCU_CLS\Applications\Yazgac.exe"
New-Item -Path "$appK\shell\open\command" -Force | Out-Null
New-Item -Path "$appK\DefaultIcon" -Force | Out-Null
New-Item -Path "$appK\SupportedTypes" -Force | Out-Null
Set-ItemProperty -Path $appK -Name 'FriendlyAppName' -Value $appAdi
Set-ItemProperty -Path $appK -Name 'ApplicationName' -Value $appAdi
Set-ItemProperty -Path $appK -Name 'ApplicationDescription' -Value 'Word ve Excel editörü'
Set-ItemProperty -Path "$appK\DefaultIcon" -Name '(Default)' -Value "`"$exe`",0"
Set-ItemProperty -Path "$appK\shell\open\command" -Name '(Default)' -Value $komut
foreach ($ext in $UZANTILAR.Keys) { Set-ItemProperty -Path "$appK\SupportedTypes" -Name $ext -Value '' }

# App Paths (Çalıştır penceresinde "yazgac" yazılabilir; Windows exe'yi burada bulur)
$ap = "HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths\Yazgac.exe"
New-Item -Path $ap -Force | Out-Null
Set-ItemProperty -Path $ap -Name '(Default)' -Value $exe
Set-ItemProperty -Path $ap -Name 'Path' -Value $proje

# Varsayılan Uygulamalar (Ayarlar > Uygulamalar > Varsayılan uygulamalar)
$cap = "HKCU:\Software\$kayitAdi\Capabilities"
New-Item -Path "$cap\FileAssociations" -Force | Out-Null
Set-ItemProperty -Path $cap -Name 'ApplicationName' -Value $appAdi
Set-ItemProperty -Path $cap -Name 'ApplicationDescription' -Value 'Yazgaç - Basit Word ve Excel editörü'
Set-ItemProperty -Path $cap -Name 'ApplicationIcon' -Value "`"$exe`",0"
foreach ($ext in $UZANTILAR.Keys) { Set-ItemProperty -Path "$cap\FileAssociations" -Name $ext -Value $UZANTILAR[$ext] }
New-Item -Path 'HKCU:\Software\RegisteredApplications' -Force | Out-Null
Set-ItemProperty -Path 'HKCU:\Software\RegisteredApplications' -Name $kayitAdi -Value "Software\$kayitAdi\Capabilities"

# Yüklü uygulamalar listesi (Ayarlar > Uygulamalar)
$un = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$kayitAdi"
New-Item -Path $un -Force | Out-Null
$boyutKB = [int]((Get-ChildItem $proje -Recurse -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum / 1KB)
$kaldirKomut = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$proje\kayit.ps1`" -Kaldir"
Set-ItemProperty -Path $un -Name 'DisplayName' -Value $appAdi
Set-ItemProperty -Path $un -Name 'DisplayVersion' -Value $surum
Set-ItemProperty -Path $un -Name 'Publisher' -Value $appAdi
Set-ItemProperty -Path $un -Name 'DisplayIcon' -Value $exe
Set-ItemProperty -Path $un -Name 'InstallLocation' -Value $proje
Set-ItemProperty -Path $un -Name 'UninstallString' -Value $kaldirKomut
Set-ItemProperty -Path $un -Name 'InstallDate' -Value (Get-Date -Format 'yyyyMMdd')
Set-ItemProperty -Path $un -Name 'EstimatedSize' -Value $boyutKB -Type DWord
Set-ItemProperty -Path $un -Name 'NoModify' -Value 1 -Type DWord
Set-ItemProperty -Path $un -Name 'NoRepair' -Value 1 -Type DWord

# Başlat menüsü kısayolu
$shell = New-Object -ComObject WScript.Shell
$sc = $shell.CreateShortcut($baslat)
$sc.TargetPath = $exe
$sc.WorkingDirectory = $proje
$sc.IconLocation = "$ico,0"
$sc.Description = 'Yazgaç - Word ve Excel editörü'
$sc.Save()

Kabuk-Yenile

Write-Host ""
Write-Host "Yazgaç Windows'a kaydedildi." -ForegroundColor Green
Write-Host "  Başlatıcı : $exe"
Write-Host "  Başlat menüsü, Yüklü uygulamalar ve Varsayılan uygulamalar listelerine eklendi."
Write-Host "  .docx .xlsx .xlsm .xls .csv için 'Birlikte aç' menüsünde 'Yazgaç' seçeneği var."
Write-Host ""
Write-Host "Varsayılan yapmak için (Windows bunu yalnızca sizin seçmenize izin verir):" -ForegroundColor Cyan
Write-Host "  a) Dosyaya sağ tık > Birlikte aç > Başka bir uygulama seç > Yazgaç > 'Her zaman'"
Write-Host "  b) ya da Ayarlar > Uygulamalar > Varsayılan uygulamalar > Yazgaç > her uzantı için seç"

if (-not $AyarlariAcma) {
  Start-Process "ms-settings:defaultapps?registeredAppUser=$kayitAdi"
}
