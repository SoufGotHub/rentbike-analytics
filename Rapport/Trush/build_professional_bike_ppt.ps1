$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$metricsPath = Join-Path $root "ppt_professional_media\metrics.json"
$metrics = Get-Content -Raw -Encoding UTF8 $metricsPath | ConvertFrom-Json

$sourcePpt = Join-Path $root "bike_rental_dashboard.pptx"
$backupPpt = Join-Path $root "bike_rental_dashboard.backup.pptx"
$outputPpt = Join-Path $root "bike_rental_dashboard.pptx"

if (Test-Path $sourcePpt) {
    Copy-Item -LiteralPath $sourcePpt -Destination $backupPpt -Force
}

function OleRgb([int]$r, [int]$g, [int]$b) {
    return $r + ($g * 256) + ($b * 65536)
}

function Add-Text($slide, [string]$text, [double]$left, [double]$top, [double]$width, [double]$height, [int]$size, [int]$color, [bool]$bold = $false) {
    $shape = $slide.Shapes.AddTextbox(1, $left, $top, $width, $height)
    $shape.TextFrame.TextRange.Text = $text
    $shape.TextFrame.MarginLeft = 0
    $shape.TextFrame.MarginRight = 0
    $shape.TextFrame.MarginTop = 0
    $shape.TextFrame.MarginBottom = 0
    $shape.TextFrame.TextRange.Font.Name = "Aptos"
    $shape.TextFrame.TextRange.Font.Size = $size
    $shape.TextFrame.TextRange.Font.Color.RGB = $color
    if ($bold) { $shape.TextFrame.TextRange.Font.Bold = -1 }
    return $shape
}

function Add-Title($slide, [string]$title, [string]$subtitle = "") {
    Add-Text $slide $title 42 28 700 38 24 (OleRgb 21 29 48) $true | Out-Null
    if ($subtitle) {
        Add-Text $slide $subtitle 42 66 810 28 10 (OleRgb 91 104 124) $false | Out-Null
    }
    $line = $slide.Shapes.AddShape(1, 42, 96, 876, 1.2)
    $line.Fill.ForeColor.RGB = OleRgb 55 118 151
    $line.Line.Visible = 0
}

function Add-Footer($slide, [string]$section) {
    Add-Text $slide $section 42 516 370 14 7 (OleRgb 122 134 154) $false | Out-Null
    Add-Text $slide "Source: UCI Bike Sharing Dataset | Model: XGBoost" 590 516 330 14 7 (OleRgb 122 134 154) $false | Out-Null
}

function Add-Image($slide, [string]$path, [double]$left, [double]$top, [double]$width, [double]$height) {
    $shape = $slide.Shapes.AddPicture($path, 0, -1, $left, $top, $width, $height)
    return $shape
}

function Add-Card($slide, [string]$label, [string]$value, [double]$left, [double]$top, [double]$width, [double]$height, [int]$accent) {
    $card = $slide.Shapes.AddShape(1, $left, $top, $width, $height)
    $card.Fill.ForeColor.RGB = OleRgb 248 250 252
    $card.Line.ForeColor.RGB = OleRgb 223 229 236
    $card.Line.Weight = 1
    $bar = $slide.Shapes.AddShape(1, $left, $top, 4, $height)
    $bar.Fill.ForeColor.RGB = $accent
    $bar.Line.Visible = 0
    Add-Text $slide $value ($left + 16) ($top + 14) ($width - 24) 28 22 (OleRgb 21 29 48) $true | Out-Null
    Add-Text $slide $label ($left + 16) ($top + 48) ($width - 24) 24 9 (OleRgb 91 104 124) $false | Out-Null
}

function Add-Bullets($slide, [string[]]$items, [double]$left, [double]$top, [double]$width, [double]$height) {
    $txt = ($items | ForEach-Object { "• $_" }) -join "`r"
    $shape = Add-Text $slide $txt $left $top $width $height 14 (OleRgb 45 55 72) $false
    $shape.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 8
    return $shape
}

$pp = New-Object -ComObject PowerPoint.Application
$pp.Visible = -1
$pres = $pp.Presentations.Add()
$pres.PageSetup.SlideWidth = 960
$pres.PageSetup.SlideHeight = 540

$blank = 12
$blue = OleRgb 55 118 151
$green = OleRgb 91 141 125
$red = OleRgb 178 58 72
$dark = OleRgb 21 29 48

# Slide 1
$slide = $pres.Slides.Add(1, $blank)
$bg = $slide.Shapes.AddShape(1, 0, 0, 960, 540)
$bg.Fill.ForeColor.RGB = OleRgb 245 248 251
$bg.Line.Visible = 0
Add-Text $slide "Bike Rental Demand Analytics" 52 74 720 56 34 $dark $true | Out-Null
Add-Text $slide "Analyse exploratoire et modèle prédictif XGBoost pour anticiper la demande horaire de vélos" 54 136 740 42 15 (OleRgb 80 92 111) $false | Out-Null
Add-Card $slide "Période analysée" "$($metrics.start_date) → $($metrics.end_date)" 54 228 250 92 $blue
Add-Card $slide "Locations totales" ("{0:N0}" -f [int]$metrics.total_rentals) 330 228 250 92 $green
Add-Card $slide "Observations horaires" ("{0:N0}" -f [int]$metrics.rows) 606 228 250 92 $red
Add-Text $slide "Rapport professionnel - Data analysis & machine learning" 54 468 620 20 10 (OleRgb 91 104 124) $false | Out-Null

# Slide 2
$slide = $pres.Slides.Add(2, $blank)
Add-Title $slide "Executive summary" "Principaux résultats métier et performance du modèle"
Add-Card $slide "Croissance 2012 vs 2011" ("+{0:P1}" -f [double]$metrics.growth_2012) 50 132 245 90 $green
Add-Card $slide "Part abonnés" ("{0:P1}" -f [double]$metrics.registered_share) 330 132 245 90 $blue
Add-Card $slide "Heure de pointe" ("{0}h" -f [int]$metrics.peak_hour) 610 132 245 90 $red
Add-Bullets $slide @(
    "La demande suit un rythme pendulaire très marqué, avec un pic maximum vers 17h.",
    "Les abonnés représentent la majorité des locations, ce qui confirme un usage récurrent et utilitaire.",
    "La météo claire génère la meilleure demande moyenne.",
    "Le modèle XGBoost est évalué sans fuite de données: la variable registered est exclue des prédicteurs."
) 70 270 805 150 | Out-Null
Add-Footer $slide "01 | Synthèse"

# Slide 3
$slide = $pres.Slides.Add(3, $blank)
Add-Title $slide "Structure des données" "Corrélations entre variables numériques et volume de locations"
Add-Image $slide $metrics.paths.correlation 76 112 808 365 | Out-Null
Add-Footer $slide "02 | Exploration"

# Slide 4
$slide = $pres.Slides.Add(4, $blank)
Add-Title $slide "Effet des variables continues" "Température, humidité et vent face au nombre de locations"
Add-Image $slide $metrics.paths.continuous 48 118 864 350 | Out-Null
Add-Footer $slide "03 | Drivers continus"

# Slide 5
$slide = $pres.Slides.Add(5, $blank)
Add-Title $slide "Segmentation de la demande" "Distribution par météo, heure, saison, semaine et année"
Add-Image $slide $metrics.paths.categorical 45 116 870 365 | Out-Null
Add-Footer $slide "04 | Variables catégorielles"

# Slide 6
$slide = $pres.Slides.Add(6, $blank)
Add-Title $slide "Rythme journalier" "La demande atteint son maximum aux horaires de déplacement domicile-travail"
Add-Image $slide $metrics.paths.hourly 54 118 560 310 | Out-Null
Add-Bullets $slide @(
    "Pic principal: 17h, environ $("{0:N0}" -f [double]$metrics.peak_hour_avg) locations en moyenne.",
    "Pics secondaires visibles le matin vers 8h et le soir vers 18h.",
    "Les heures creuses entre 2h et 5h confirment un usage très faible la nuit."
) 650 150 250 180 | Out-Null
Add-Footer $slide "05 | Pattern horaire"

# Slide 7
$slide = $pres.Slides.Add(7, $blank)
Add-Title $slide "Evolution temporelle" "La demande 2012 dépasse fortement celle de 2011"
Add-Image $slide $metrics.paths.monthly 54 118 560 310 | Out-Null
Add-Card $slide "2011" ("{0:N0}" -f [int]$metrics.rentals_2011) 650 145 220 76 $blue
Add-Card $slide "2012" ("{0:N0}" -f [int]$metrics.rentals_2012) 650 240 220 76 $green
Add-Card $slide "Croissance" ("+{0:P1}" -f [double]$metrics.growth_2012) 650 335 220 76 $red
Add-Footer $slide "06 | Tendance"

# Slide 8
$slide = $pres.Slides.Add(8, $blank)
Add-Title $slide "Impact de la météo" "La météo dégrade progressivement la demande moyenne"
Add-Image $slide $metrics.paths.weather 66 120 520 310 | Out-Null
Add-Bullets $slide @(
    "La condition la plus favorable est: $($metrics.best_weather).",
    "Les épisodes pluie/neige réduisent nettement la demande.",
    "Ce facteur est utile pour anticiper la disponibilité et la maintenance."
) 640 158 250 170 | Out-Null
Add-Footer $slide "07 | Météo"

# Slide 9
$slide = $pres.Slides.Add(9, $blank)
Add-Title $slide "Modélisation prédictive" "Importance des variables dans le modèle XGBoost"
Add-Image $slide $metrics.paths.importance 62 118 560 330 | Out-Null
Add-Bullets $slide @(
    "Le modèle utilise les variables du notebook après préparation train/test.",
    "XGBoost est adapté aux effets non linéaires: heure, météo, saisonnalité et usage abonné.",
    "Les variables les plus importantes guident les priorités d'analyse et de pilotage."
) 650 150 250 190 | Out-Null
Add-Footer $slide "08 | Feature importance"

# Slide 10
$slide = $pres.Slides.Add(10, $blank)
Add-Title $slide "Performance du modèle" "Comparaison prédictions/réalité et distribution des erreurs"
Add-Image $slide $metrics.paths.performance 48 118 600 330 | Out-Null
Add-Card $slide "MAE" ("{0:N1}" -f [double]$metrics.mae) 690 150 170 78 $blue
Add-Card $slide "R²" ("{0:N3}" -f [double]$metrics.r2) 690 250 170 78 $green
Add-Text $slide "Lecture: les métriques sont calculées sans utiliser registered comme variable explicative, afin d'éviter une fuite de données." 670 365 220 72 11 (OleRgb 80 92 111) $false | Out-Null
Add-Footer $slide "09 | Evaluation"

# Slide 11
$slide = $pres.Slides.Add(11, $blank)
Add-Title $slide "Recommandations et limites" "Actions métier, gouvernance du modèle et points de vigilance"
Add-Text $slide "Actions opérationnelles" 72 124 360 28 16 $dark $true | Out-Null
Add-Bullets $slide @(
    "Renforcer la disponibilité entre 7h-9h et 16h-19h.",
    "Planifier la maintenance pendant les heures creuses.",
    "Adapter les stocks selon météo, saison et jour travaillé.",
    "Suivre séparément abonnés et occasionnels dans le reporting BI."
) 82 162 370 150 | Out-Null
Add-Text $slide "Avertissements méthodologiques" 520 124 360 28 16 $dark $true | Out-Null
Add-Bullets $slide @(
    "registered et casual ne doivent pas être utilisés pour prédire cnt en production.",
    "Les métriques affichées sont recalculées sans la variable registered.",
    "Le modèle reste évalué sur un split aléatoire; une validation temporelle serait préférable.",
    "Les résultats couvrent 2011-2012 et doivent être réentraînés avant usage actuel."
) 530 162 360 190 | Out-Null
Add-Text $slide "Conclusion: le rapport combine analyse BI, lecture métier et modèle prédictif sans fuite évidente de cible." 86 430 760 36 15 $dark $true | Out-Null
Add-Footer $slide "10 | Actions"

$pres.SaveAs($outputPpt, 24)
$pres.Close()
$pp.Quit()

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null

Write-Output "Presentation generated: $outputPpt"
Write-Output "Backup saved: $backupPpt"
