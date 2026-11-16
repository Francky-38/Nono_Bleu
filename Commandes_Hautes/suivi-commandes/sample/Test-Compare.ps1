#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\CommandeCore.ps1"

$rootFolder = $script:CommandeDefaultRootFolder
if (-not (Test-Path -LiteralPath $rootFolder -PathType Container)) {
    Write-Host "Skip: dossier exemple inaccessible ($rootFolder)"
    exit 0
}

$database = Build-CommandeDatabase -RootFolder $rootFolder
$left = Find-CommandeSingle -Database $database -Query '202501643SA'
$right = Find-CommandeSingle -Database $database -Query '202600463SA'

if ($null -eq $left -or $null -eq $right) {
    throw 'Expected both sample commandes'
}

$comparison = Compare-Commandes -CommandeLeft $left -CommandeRight $right
$score = Get-CommandeSimilarityScore -Comparison $comparison
$leftText = Format-CommandeComparisonColumnText `
    -Header $comparison.LeftHeader `
    -CommentairesDiff $comparison.Commentaires `
    -CtsDiff $comparison.CTs `
    -OptsDiff $comparison.OPTs `
    -FlfsDiff $comparison.FLFs `
    -Side 'Left' `
    -SideCommandeNumero $left.NumeroCommande `
    -Score $score

if ($leftText -notlike '*Facteur*' -or $leftText -notlike '*commentaires*' -or $leftText -notlike '*OPT*') {
    throw 'Compare report should include the similarity factor line'
}
$expectedFactor = Format-CommandeSimilarityScoreLine -Score $score
if ($leftText -notlike "*$expectedFactor*") {
    throw "Compare report missing detailed factor line: $expectedFactor"
}
if ($expectedFactor -notmatch 'commentaires \d+\+\d+=\d+ \+ CT \d+\+\d+=\d+ \+ OPT \d+\+\d+=\d+') {
    throw "Factor line should detail left+right for each category: $expectedFactor"
}

if (@($comparison.Commentaires.OnlyLeft).Count -lt 1 -and @($comparison.Commentaires.OnlyRight).Count -lt 1) {
    throw 'Expected comment differences between sample commandes'
}

$commentLeftByNumero = @{}
foreach ($item in (ConvertTo-CommandeDiffItemList -Value $comparison.Commentaires.OnlyLeft)) {
    $parsed = Parse-CommandeCommentaire -Commentaire $item
    $commentLeftByNumero[$parsed.Numero] = $parsed.Description
}
$commentRightByNumero = @{}
foreach ($item in (ConvertTo-CommandeDiffItemList -Value $comparison.Commentaires.OnlyRight)) {
    $parsed = Parse-CommandeCommentaire -Commentaire $item
    $commentRightByNumero[$parsed.Numero] = $parsed.Description
}
$sharedDifferentDescription = @($commentLeftByNumero.Keys | Where-Object {
    $commentRightByNumero.ContainsKey($_) -and $commentLeftByNumero[$_] -ne $commentRightByNumero[$_]
})
if ($sharedDifferentDescription.Count -lt 1) {
    throw 'Expected at least one comment with same number but different description'
}

if (@($comparison.CTs.OnlyLeft).Count -lt 1 -and @($comparison.CTs.OnlyRight).Count -lt 1) {
    throw 'Expected CT differences between sample commandes'
}

if (@($comparison.FLFs.OnlyLeft).Count -lt 1 -and @($comparison.FLFs.OnlyRight).Count -lt 1) {
    throw 'Expected FLF differences between sample commandes'
}

if ($leftText -like '*--- FLF*') {
    throw 'OPT-CT compare report should not include FLF section'
}
if ($leftText -notlike '*--- Commentaires*' -or $leftText -notlike '*--- CT*' -or $leftText -notlike '*--- OPT*') {
    throw 'OPT-CT compare report should include Commentaires, CT and OPT sections'
}

$flfText = Format-CommandeComparisonColumnText `
    -Header $comparison.LeftHeader `
    -CommentairesDiff $comparison.Commentaires `
    -CtsDiff $comparison.CTs `
    -OptsDiff $comparison.OPTs `
    -FlfsDiff $comparison.FLFs `
    -Side 'Left' `
    -SideCommandeNumero $left.NumeroCommande `
    -Mode 'FLF'
if ($flfText -notlike '*--- FLF*') {
    throw 'FLF compare report should include FLF section'
}
if ($flfText -like '*--- Commentaires*' -or $flfText -like '*--- CT*' -or $flfText -like '*--- OPT*') {
    throw 'FLF compare report should not include Commentaires/CT/OPT sections'
}

$leftFlfLines = @(ConvertTo-CommandeDiffItemList -Value $comparison.FLFs.OnlyLeft)
$rightFlfLines = @(ConvertTo-CommandeDiffItemList -Value $comparison.FLFs.OnlyRight)
$sampleFlfLine = if ($leftFlfLines.Count -gt 0) { $leftFlfLines[0] } else { $rightFlfLines[0] }
if ($sampleFlfLine -notlike '*| FT :*' -or $sampleFlfLine -notlike '*| FLG :*') {
    throw 'FLF difference line should include FT and FLG'
}

if ($leftText -notmatch '202501643SA') {
    throw 'Left comparison column missing commande number'
}

$c463 = Find-CommandeSingle -Database $database -Query '202600463SA'
$c466 = Find-CommandeSingle -Database $database -Query '202600466SA'
if ($null -ne $c463 -and $null -ne $c466) {
    $cmp463466 = Compare-Commandes -CommandeLeft $c463 -CommandeRight $c466
    $found0350 = @(ConvertTo-CommandeDiffItemList -Value $cmp463466.Commentaires.OnlyRight | Where-Object { $_ -like '*0003 -0350*' })
    if ($found0350.Count -ne 1) {
        throw 'Expected *0003 -0350 comment only in 202600466SA on right column'
    }

    $rightColumnText = Format-CommandeComparisonColumnText `
        -Header $cmp463466.RightHeader `
        -CommentairesDiff $cmp463466.Commentaires `
        -CtsDiff $cmp463466.CTs `
        -OptsDiff $cmp463466.OPTs `
        -FlfsDiff $cmp463466.FLFs `
        -Side 'Right' `
        -SideCommandeNumero $c466.NumeroCommande
    if ($rightColumnText -notlike '*0003 -0350*') {
        throw 'Right comparison column missing *0003 -0350 comment'
    }

    $singleItemDiff = New-CommandeSideDiffResult -OnlyLeft @() -OnlyRight @('*0003 -0350 - *PLASTIQUE RAL 6018')
    $singleItemText = Format-CommandeComparisonColumnText `
        -Header 'test' `
        -CommentairesDiff $singleItemDiff `
        -CtsDiff (New-CommandeSideDiffResult -OnlyLeft @() -OnlyRight @()) `
        -OptsDiff (New-CommandeSideDiffResult -OnlyLeft @() -OnlyRight @()) `
        -FlfsDiff (New-CommandeSideDiffResult -OnlyLeft @() -OnlyRight @()) `
        -Side 'Right' `
        -SideCommandeNumero '202600466SA'
    if ($singleItemText -notlike '*0003 -0350*') {
        throw 'Single-item comment diff must not be split character by character'
    }
}

Write-Host 'Compare tests OK'
