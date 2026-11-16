#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\CommandeCore.ps1"

$root = $script:CommandeDefaultRootFolder
Write-Host "Root: $root"

$dbZip = Get-CommandeDatabaseForRoot -RootFolder $root
Write-Host "DB from zip count: $($dbZip.CommandeCount)"

$c463 = Find-CommandeSingle -Database $dbZip -Query '202600463SA'
$c466 = Find-CommandeSingle -Database $dbZip -Query '202600466SA'
Write-Host "463 in zip DB: $($null -ne $c463)"
Write-Host "466 in zip DB: $($null -ne $c466)"

if ($null -ne $c466) {
    $comments466 = @($c466.Commentaires | ForEach-Object { Get-CommandeCommentaireText -Commentaire $_ })
    Write-Host "466 zip comment count: $($comments466.Count)"
    foreach ($c in $comments466) {
        if ($c -like '*0003*' -or $c -like '*0350*') {
            Write-Host "  ZIP 466 match: $c"
        }
    }
}

if ($null -ne $c463 -and $null -ne $c466) {
    $cmp = Compare-Commandes -CommandeLeft $c463 -CommandeRight $c466
    Write-Host "Compare 463 vs 466 OnlyLeft: $(@($cmp.Commentaires.OnlyLeft).Count)"
    Write-Host "Compare 463 vs 466 OnlyRight: $(@($cmp.Commentaires.OnlyRight).Count)"
    foreach ($item in @($cmp.Commentaires.OnlyRight)) {
        Write-Host "  OnlyRight: $item"
    }
    foreach ($item in @($cmp.Commentaires.OnlyLeft)) {
        Write-Host "  OnlyLeft: $item"
    }
}

$defPath = Join-Path $root 'ANGERS 12M ADAS 202600466SA\Cde Sap, Ctus\202600466SA_Definition.txt'
if (Test-Path -LiteralPath $defPath) {
    $parsed = Parse-CommandeDefinitionFile -Path $defPath
    Write-Host "Parsed 466 definition comment count: $($parsed.Commentaires.Count)"
    foreach ($comment in @($parsed.Commentaires)) {
        $text = Get-CommandeCommentaireText -Commentaire $comment
        if ($text -like '*0003*' -or $text -like '*0350*') {
            Write-Host "  DEF match: $text"
        }
    }
}

$fresh = Build-CommandeDatabase -RootFolder $root
$c466f = Find-CommandeSingle -Database $fresh -Query '202600466SA'
if ($null -ne $c466f) {
    $commentsFresh = @($c466f.Commentaires | ForEach-Object { Get-CommandeCommentaireText -Commentaire $_ })
    Write-Host "Fresh 466 comment count: $($commentsFresh.Count)"
    foreach ($c in $commentsFresh) {
        if ($c -like '*0003*' -or $c -like '*0350*') {
            Write-Host "  FRESH match: $c"
        }
    }

    $c463f = Find-CommandeSingle -Database $fresh -Query '202600463SA'
    if ($null -ne $c463f) {
        $cmpFresh = Compare-Commandes -CommandeLeft $c463f -CommandeRight $c466f
        Write-Host "Fresh compare OnlyRight: $(@($cmpFresh.Commentaires.OnlyRight).Count)"
        foreach ($item in @($cmpFresh.Commentaires.OnlyRight)) {
            Write-Host "  Fresh OnlyRight: $item"
        }
    }
}

$pairs = @(
    @('202501643SA', '202600466SA'),
    @('202600466SA', '202501643SA'),
    @('202600466SA', '202600463SA'),
    @('202600463SA', '202600466SA')
)

foreach ($n in @('202600463SA', '202600466SA', '202501643SA')) {
    $c = Find-CommandeSingle -Database $dbZip -Query $n
    if ($null -ne $c) {
        Write-Host "$n PartNbr=$($c.PartNbr) VANs=$(@($c.VANs) -join ', ')"
    }
}

foreach ($pair in $pairs) {
    $left = Find-CommandeSingle -Database $dbZip -Query $pair[0]
    $right = Find-CommandeSingle -Database $dbZip -Query $pair[1]
    if ($null -eq $left -or $null -eq $right) {
        continue
    }

    $cmp = Compare-Commandes -CommandeLeft $left -CommandeRight $right
    Write-Host "--- $($pair[0]) (cmd1/gauche) vs $($pair[1]) (cmd2/droite) ---"
    $left0350 = @($cmp.Commentaires.OnlyLeft | Where-Object { $_ -like '*0350*' })
    $right0350 = @($cmp.Commentaires.OnlyRight | Where-Object { $_ -like '*0350*' })
    Write-Host "  0350 OnlyLeft: $($left0350.Count) $(if ($left0350.Count) { $left0350[0] })"
    Write-Host "  0350 OnlyRight: $($right0350.Count) $(if ($right0350.Count) { $right0350[0] })"

    $rightText = Format-CommandeComparisonColumnText `
        -Header $cmp.RightHeader `
        -CommentairesDiff $cmp.Commentaires `
        -CtsDiff $cmp.CTs `
        -OptsDiff $cmp.OPTs `
        -FlfsDiff $cmp.FLFs `
        -Side 'Right' `
        -SideCommandeNumero $right.NumeroCommande
    if ($rightText -like '*0350*') {
        Write-Host '  Right column text contains 0350: YES'
    }
    else {
        Write-Host '  Right column text contains 0350: NO'
    }
}
