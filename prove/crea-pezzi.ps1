# Pezzi di prova per EST: pannello 300x200x18 (Y da -100 a 100, Z da -18 a 0 come i disegni di EST) con una feature al centro (150,0).
# Le feature rotonde sono mezze sezioni (raggio, profondita' dall'alto) fatte ruotare attorno all'asse verticale.
# Uscita: un .x_t per pezzo in prove\pezzi (o nella cartella data), e in volume.txt il volume misurato da Inventor
# (da confrontare col conto a mano). Serve Inventor: su osvaldo-dell non c'e', i pezzi sono gia' in git.
#   crea-pezzi.ps1 [-Solo nome*]
param([string]$Uscita = (Join-Path $PSScriptRoot "pezzi"), [string]$Solo = "*")
$ErrorActionPreference = "Stop"
$CM = 10.0
$OP_CUT = 20482; $OP_NEW = 20485; $EXT_POS = 20993; $EXT_NEG = 20994; $DOC_PARTE = 12290
$SPESSORE = 18.0; $CENTRO_X = 150.0

# mezze sezioni: coppie (raggio, profondita') dall'asse in alto, in senso orario, chiuse sull'asse
$Rotondi = [ordered]@{
    "svasatura-passante"     = @(@(0,0), @(8,0), @(4,4), @(4,18), @(0,18))
    "svasatura-cieca"        = @(@(0,0), @(8,0), @(4,4), @(4,12), @(0,12))
    "svasature-concentriche" = @(@(0,0), @(15,0), @(10,5), @(4,10), @(4,18), @(0,18))
    "lamatura"               = @(@(0,0), @(10,0), @(10,5), @(4,5), @(4,18), @(0,18))
    "tasca-a-gradini"        = @(@(0,0), @(30,0), @(30,5), @(15,5), @(15,12), @(0,12))
    "lamatura-cieca"         = @(@(0,0), @(10,0), @(10,5), @(4,5), @(4,12), @(0,12))
    "foro-a-gradini"         = @(@(0,0), @(17.5,0), @(17.5,3), @(10,3), @(10,8), @(4,8), @(4,18), @(0,18))
    # foro cieco D8 col fondo a punta di 118 gradi, come lo fa il comando Foro di Inventor
    "foro-con-punta"         = @(@(0,0), @(4,0), @(4,12), @(0,14.403))
    # da sotto (profondita' 18 = faccia inferiore): EST non li deve lavorare dall'alto
    "foro-da-sotto"          = @(@(0,18), @(4,18), @(4,10), @(0,10))
    "svasatura-da-sotto"     = @(@(0,18), @(8,18), @(4,14), @(4,8), @(0,8))
}
# tasche rettangolari: elenco di (operazione, larghezza, altezza, profondita' dall'alto, spostamento x, spostamento y).
# T toglie materiale, U lo rimette (un'isola: due rettangoli nello stesso schizzo Inventor li rifiuta)
$Rettangoli = [ordered]@{
    "tasche-annidate"       = @(@("T", 150, 100, 4, 0, 0), @("T", 80, 40, 10, 0, 0))
    "tasca-con-isola"       = @(@("T", 120, 120, 6, 0, 0), @("U", 40, 40, 6, 0, 0))
    "tasca-due-isole"       = @(@("T", 160, 100, 6, 0, 0), @("U", 30, 30, 6, -40, 0), @("U", 30, 30, 6, 40, 0))
    "tasca-due-sottotasche" = @(@("T", 160, 100, 4, 0, 0), @("T", 40, 40, 10, -40, 0), @("T", 40, 40, 10, 40, 0))
}
# misti: prima le tasche rettangolari (R), poi la mezza sezione rotonda (S) sul loro fondo.
# Una tasca sola va scritta ,@(...): @(@(...)) PowerShell lo appiattisce in un elenco di numeri
$Misti = [ordered]@{
    "foro-in-tasca"       = @{ R = ,@("T", 100, 60, 6, 0, 0); S = @(@(0,6), @(4,6), @(4,14), @(0,14)) }
    "passante-in-tasca"   = @{ R = ,@("T", 100, 60, 6, 0, 0); S = @(@(0,6), @(4,6), @(4,18), @(0,18)) }
    "svasatura-in-tasca"  = @{ R = ,@("T", 100, 60, 6, 0, 0); S = @(@(0,6), @(8,6), @(4,10), @(4,18), @(0,18)) }
    "tre-livelli"         = @{ R = @(@("T", 150, 100, 4, 0, 0), @("T", 80, 40, 10, 0, 0)); S = @(@(0,10), @(4,10), @(4,18), @(0,18)) }
}

$inv = $null
try {
    $inv = New-Object -ComObject Inventor.Application
    $inv.SilentOperation = $true
    $tg = $inv.TransientGeometry
    New-Item -ItemType Directory -Force $Uscita | Out-Null
    $volumi = @()

    function Pannello {
        $doc = $inv.Documents.Add($DOC_PARTE, $inv.FileManager.GetTemplateFile($DOC_PARTE), $false)
        $cd = $doc.ComponentDefinition
        $sk = $cd.Sketches.Add($cd.WorkPlanes.Item(3))   # XY
        $a = $tg.CreatePoint2d(0, -10.0); $b = $tg.CreatePoint2d(30.0, -10.0); $c = $tg.CreatePoint2d(30.0, 10.0); $d = $tg.CreatePoint2d(0, 10.0)
        $l1 = $sk.SketchLines.AddByTwoPoints($a, $b)
        $l2 = $sk.SketchLines.AddByTwoPoints($l1.EndSketchPoint, $c)
        $l3 = $sk.SketchLines.AddByTwoPoints($l2.EndSketchPoint, $d)
        $l4 = $sk.SketchLines.AddByTwoPoints($l3.EndSketchPoint, $l1.StartSketchPoint)
        $f = $cd.Features.ExtrudeFeatures.AddByDistanceExtent($sk.Profiles.AddForSolid(), $SPESSORE / $CM, $EXT_NEG, $OP_NEW, $null)
        $doc
    }

    function Rettangolo-Schizzo($sk, [double]$larg, [double]$alt, [double]$dx, [double]$dy) {
        $x0 = ($CENTRO_X + $dx - $larg / 2) / $CM; $x1 = ($CENTRO_X + $dx + $larg / 2) / $CM; $y0 = ($dy - $alt / 2) / $CM; $y1 = ($dy + $alt / 2) / $CM
        $l1 = $sk.SketchLines.AddByTwoPoints($tg.CreatePoint2d($x0, $y0), $tg.CreatePoint2d($x1, $y0))
        $l2 = $sk.SketchLines.AddByTwoPoints($l1.EndSketchPoint, $tg.CreatePoint2d($x1, $y1))
        $l3 = $sk.SketchLines.AddByTwoPoints($l2.EndSketchPoint, $tg.CreatePoint2d($x0, $y1))
        $l4 = $sk.SketchLines.AddByTwoPoints($l3.EndSketchPoint, $l1.StartSketchPoint)
    }

    function Salva($doc, [string]$nome) {
        $cd = $doc.ComponentDefinition
        $malate = 0; for ($k = 1; $k -le $cd.Features.Count; $k++) { if ($cd.Features.Item($k).HealthStatus -ne 11778) { $malate++ } }
        $vol = $cd.SurfaceBodies.Item(1).Volume(0.0001) * 1000
        $f = Join-Path $Uscita ($nome + ".x_t")
        if (Test-Path $f) { Remove-Item $f }
        # Parasolid 30: Alphacam 2020.1 ha il nucleo 31 e non legge i file di Inventor 2024 (versione 35)
        $tr = $inv.ApplicationAddIns.ItemById("{8F9D3571-3CB8-42F7-8AFF-2DB2779C8465}")
        $ctx = $inv.TransientObjects.CreateTranslationContext(); $ctx.Type = 13059
        $opz = $inv.TransientObjects.CreateNameValueMap()
        [void]$tr.HasSaveCopyAsOptions($doc, $ctx, $opz)
        $opz.Value("Version") = 30; $opz.Value("IncludeSketches") = $false
        $dm = $inv.TransientObjects.CreateDataMedium(); $dm.FileName = $f
        $tr.SaveCopyAs($doc, $ctx, $opz, $dm)
        $doc.Close($true)
        $script:volumi += [string]::Format([Globalization.CultureInfo]::InvariantCulture, "{0} volume_mm3={1:0.0} feature_malate={2}", $nome, $vol, $malate)
        Write-Output ([string]::Format([Globalization.CultureInfo]::InvariantCulture, "{0}: {1:0.0} mm3, feature malate {2}, {3}", $nome, $vol, $malate, $(if (Test-Path $f) { "x_t scritto" } else { "x_t MANCANTE" })))
    }

    function Gira($doc, $sezione) {
        $cd = $doc.ComponentDefinition
        $sk = $cd.Sketches.Add($cd.WorkPlanes.Item(2))   # XZ, passa per Y=0 come l'asse della feature
        $pt = @()
        foreach ($q in $sezione) { $pt += $sk.ModelToSketchSpace($tg.CreatePoint(($CENTRO_X + $q[0]) / $CM, 0, (-$q[1]) / $CM)) }
        $linee = @(); $prima = $sk.SketchLines.AddByTwoPoints($pt[0], $pt[1]); $linee += $prima
        for ($k = 2; $k -lt $pt.Count; $k++) { $linee += $sk.SketchLines.AddByTwoPoints($linee[-1].EndSketchPoint, $pt[$k]) }
        $asse = $sk.SketchLines.AddByTwoPoints($linee[-1].EndSketchPoint, $prima.StartSketchPoint)
        $f = $cd.Features.RevolveFeatures.AddFull($sk.Profiles.AddForSolid(), $asse, $OP_CUT)
    }

    function Tasche($doc, $rettangoli) {
        $cd = $doc.ComponentDefinition
        $piano = $cd.WorkPlanes.Item(3)   # XY a Z=0, il piano superiore
        foreach ($t in $rettangoli) {
            $sk = $cd.Sketches.Add($piano)
            Rettangolo-Schizzo $sk $t[1] $t[2] $t[4] $t[5]
            $op = if ($t[0] -eq "U") { 20481 } else { $OP_CUT }
            $f = $cd.Features.ExtrudeFeatures.AddByDistanceExtent($sk.Profiles.AddForSolid(), $t[3] / $CM, $EXT_NEG, $op, $null)
        }
    }

    foreach ($nome in $Rotondi.Keys) {
        if ($nome -notlike $Solo) { continue }
        $doc = Pannello; Gira $doc $Rotondi[$nome]; Salva $doc $nome
    }
    foreach ($nome in $Rettangoli.Keys) {
        if ($nome -notlike $Solo) { continue }
        $doc = Pannello; Tasche $doc $Rettangoli[$nome]; Salva $doc $nome
    }
    foreach ($nome in $Misti.Keys) {
        if ($nome -notlike $Solo) { continue }
        $doc = Pannello; Tasche $doc $Misti[$nome].R; Gira $doc $Misti[$nome].S; Salva $doc $nome
    }
    Add-Content -Path (Join-Path $Uscita "volume.txt") -Value $volumi -Encoding ASCII
} finally {
    if ($inv) { try { $inv.SilentOperation = $false; $inv.Quit() } catch { } ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($inv) }
}
