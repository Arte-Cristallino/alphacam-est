# Banco di prova di EST: apre ogni pezzo di prove\pezzi e i due disegni di esempio di Alphacam, lancia EST.api.Esegui
# con la tecnologia laminato e confronta il riassunto con prove\atteso.txt.
#   banco.ps1                 tutto, e confronto con l'atteso
#   banco.ps1 -Filtro lam*    solo i pezzi che corrispondono (niente esempi, niente confronto)
#   banco.ps1 -Aggiorna       riscrive atteso.txt con il risultato di adesso (solo dopo averlo controllato a mano)
# I pezzi sono pannelli 300x200x18 (Z da -18 a 0) con una feature in 150,0, fatti con crea-pezzi.ps1 (Inventor).
param([string]$Filtro = "*", [switch]$Aggiorna)
$qui = $PSScriptRoot
$acam = @("$env:USERPROFILE\.config\opencode\skills\alphacam\tools\acam.cmd", "$env:USERPROFILE\repos\skills-ufficio\skills\alphacam\tools\acam.cmd") | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $acam) { throw "non trovo acam.cmd (skill alphacam)" }
$tecnologia = "s:laminato"
$righe = @()
function Prova([string]$nome, [string]$file) {
    $r = @("== " + $nome)
    $o = & $acam disegno apri $file -Forza 2>&1
    if ($LASTEXITCODE -ne 0) { return $r + ("  apertura fallita: " + ($o -join ' | ')) }
    $o = & $acam esegui EST.api.Esegui $tecnologia 2>&1
    $dentro = $false
    foreach ($l in $o) {
        $t = $l.ToString().Trim()
        if ($t -match '^OK: EST.api.Esegui|^ERRORE|errore-esecuzione|^punto:') { $r += "  " + $t; $dentro = $false }
        elseif ($t -eq "avvisi:") { $r += "  avvisi:"; $dentro = $true }
        elseif ($dentro -and $t -ne "") { $r += "    " + $t }
    }
    $r += @(& $acam vba -File "$qui\riassunto.bas" 2>&1 | Where-Object { $_ -match '^\s+(geo|op|percorsi) ' } | ForEach-Object { $_.ToString() })
    # decimali sempre col punto: con Windows in italiano (osvaldo-dell) VBA scrive la virgola
    return @($r | ForEach-Object { $_ -replace '(\d),(\d)', '$1.$2' })
}
foreach ($p in @(Get-ChildItem "$qui\pezzi" -Filter "$Filtro.x_t" | Sort-Object Name)) { $righe += Prova $p.BaseName $p.FullName }
if ($Filtro -eq "*") {
    $es = Join-Path (Split-Path (Split-Path (Split-Path (Split-Path $qui)))) "Queries\Examples"
    foreach ($f in @("$es\Open Pockets and narrow rectangles with circular pocket\Solid with features.ard", "$es\Panel Parts\solid part for cupboards.ard")) {
        if (Test-Path $f) { $righe += Prova (Split-Path $f -Leaf) $f } else { $righe += "== manca " + $f }
    }
}
$righe | ForEach-Object { $_ }
if ($Filtro -ne "*") { return }
$atteso = Join-Path $qui "atteso.txt"
if ($Aggiorna) { Set-Content -Path $atteso -Value $righe -Encoding UTF8; "OK: atteso.txt riscritto"; return }
if (-not (Test-Path $atteso)) { "ATTENZIONE: manca atteso.txt: controlla il risultato e rilancia con -Aggiorna"; return }
# geometrie, operazioni e avvisi devono essere uguali; le lunghezze dei percorsi possono cambiare di poco tra una
# versione di Alphacam e l'altra (2020.0 contro 2020.1: 4 mm di contorno in ogni pezzo): tolleranza 1%, minimo 20 mm
function Lunghezze-Vicine([string]$a, [string]$b) {
    $na = [regex]::Matches($a, '\d+') | ForEach-Object { [double]$_.Value }
    $nb = [regex]::Matches($b, '\d+') | ForEach-Object { [double]$_.Value }
    if ($na.Count -ne $nb.Count) { return $false }
    for ($i = 0; $i -lt $na.Count; $i++) { if ([math]::Abs($na[$i] - $nb[$i]) -gt [math]::Max(20, 0.01 * $na[$i])) { return $false } }
    $true
}
$att = @(Get-Content $atteso -Encoding UTF8 | ForEach-Object { $_.TrimStart([char]0xFEFF) })
$diverse = @(); $vicine = 0
if ($att.Count -ne $righe.Count) { $diverse += "  numero di righe: atteso " + $att.Count + ", adesso " + $righe.Count }
else {
    for ($i = 0; $i -lt $att.Count; $i++) {
        if ($att[$i] -ceq $righe[$i]) { continue }
        if ($att[$i] -match '^\s+percorsi ' -and $righe[$i] -match '^\s+percorsi ' -and (Lunghezze-Vicine $att[$i] $righe[$i])) { $vicine++; continue }
        $diverse += "  riga " + ($i + 1) + ":"; $diverse += "    atteso: " + $att[$i]; $diverse += "    adesso: " + $righe[$i]
    }
}
if ($diverse.Count -eq 0) { "OK: uguale all'atteso" + $(if ($vicine) { " (lunghezze dei percorsi diverse di poco in $vicine righe: versione di Alphacam)" } else { "" }) }
else {
    "ERRORE: diverso dall'atteso:"
    $diverse
    exit 1
}
