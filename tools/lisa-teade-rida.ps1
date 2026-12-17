# Lisab toidulehe igale osakonna lehele rea 32 "Teade kooki" (A32 silt, B32:G32 uhendatud tuhi lahter).
# Vorming kopeeritakse reast 31 ("Eri / markused"). Skript loeb appis lahtrit B32.
# ESIMENE KORD ILMA VOTMETA = ainult naitab, mida teeks (midagi ei salvestata).
# Salvestamiseks:  .\lisa-teade-rida.ps1 -Salvesta     (teeb enne varukoopia kausta "varukoopia")
# Sulge enne Excelis toidulehe fail (X:\Statistika\Toidulehed_2026 UUS.xlsx). Vajab Excelit (COM). Makrod EI kaivitu.
param([switch]$Salvesta, [string]$Fail = 'X:\Statistika\Toidulehed_2026 UUS.xlsx')
$ErrorActionPreference = 'Stop'
$lehed = '1A','2A-1','2A-2','2A-3','2B','2D','3A','3B','3C','3D','4A-1','4A-2','4A-3'
$silt = 'Teade k' + [char]0xF6 + [char]0xF6 + 'ki'   # "Teade kööki" (ASCII-failina, et Windows PowerShell ei rikuks tähti)

if (-not (Test-Path $Fail)) { throw "Faili ei leitud: $Fail" }
if ($Salvesta) {
  $bk = Join-Path (Split-Path $Fail) 'varukoopia'
  New-Item -ItemType Directory -Force $bk | Out-Null
  $kop = Join-Path $bk ([IO.Path]::GetFileNameWithoutExtension($Fail) + '_' + (Get-Date).ToString('yyyyMMdd-HHmm') + [IO.Path]::GetExtension($Fail))
  Copy-Item $Fail $kop
  Write-Host "Varukoopia: $kop"
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false
$xl.AutomationSecurity = 3   # makrod keelatud
try {
  $wb = $xl.Workbooks.Open($Fail, 0, (-not $Salvesta))
  if ($Salvesta -and $wb.ReadOnly) { throw 'Fail on kellelgi avatud (kirjutuskaitstud). Sulge see ja proovi uuesti.' }
  $muudetud = 0
  foreach ($nimi in $lehed) {
    try { $ws = $wb.Worksheets.Item($nimi) } catch { Write-Host "$nimi : lehte ei leitud, jatan vahele"; continue }
    $a31 = [string]$ws.Range('A31').Value2
    if ($a31 -notlike 'Eri*') { Write-Host "$nimi : A31 ei ole 'Eri / markused' ($a31), jatan vahele"; continue }
    $occ = @(); foreach ($c in 'A','B','C','D','E','F','G') { if ($ws.Range($c + '32').Value2 -ne $null) { $occ += $c } }
    if ($ws.Range('A32').Value2 -eq $silt -and $occ.Count -eq 1) { Write-Host "$nimi : juba olemas"; continue }
    if ($occ.Count -gt 0) { Write-Host "$nimi : rida 32 ON KASUTUSES ($($occ -join ',')), jatan vahele"; continue }
    Write-Host "$nimi : lisan A32 '$silt' ja uhendan B32:G32"
    if ($Salvesta) {
      $kaitstud = $ws.ProtectContents
      if ($kaitstud) {
        try { $ws.Unprotect() } catch { Write-Host "$nimi : leht on kaitstud PAROOLIGA, jatan vahele"; continue }
      }
      $ws.Range('A31:G31').Copy($ws.Range('A32:G32')) | Out-Null   # vorming (sh uhendatud lahtrid) reast 31
      try { $xl.CutCopyMode = [Microsoft.Office.Interop.Excel.XlCutCopyMode]::xlCopy; $xl.CutCopyMode = $false } catch {}
      $ws.Range('A32').Value2 = $silt
      $ws.Range('B32').ClearContents() | Out-Null
      if ($kaitstud) {   # sama kaitse tagasi, mis oli: sisu kaitstud, veergude/ridade vormindamine lubatud, parooli ei ole
        $m = [Type]::Missing
        $ws.Protect($m, $false, $true, $false, $false, $false, $true, $true) | Out-Null
      }
    }
    $muudetud++
  }
  if ($Salvesta -and $muudetud) { $wb.Save(); Write-Host "Salvestatud, muudetud lehti: $muudetud" }
  elseif ($Salvesta) { Write-Host 'Midagi polnud muuta' }
  else { Write-Host "Proovikaivitus: muudaks $muudetud lehte. Salvestamiseks lisa -Salvesta" }
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
