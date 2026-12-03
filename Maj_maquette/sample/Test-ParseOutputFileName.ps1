#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\PptxCore.ps1"

function Assert-Metadata {
    param(
        [string]$OutputPath,
        [string]$ExpectedTitre,
        [string]$ExpectedSection
    )

    $metadata = Get-PptxOutputFileNameMetadata -OutputPath $OutputPath
    if ($metadata.Titre -ne $ExpectedTitre -or $metadata.Section -ne $ExpectedSection) {
        throw "For '$OutputPath': expected titre='$ExpectedTitre', section='$ExpectedSection'; got titre='$($metadata.Titre)', section='$($metadata.Section)'"
    }
}

Assert-Metadata -OutputPath 'C:\temp\P1 Mon titre.pptx' -ExpectedTitre 'Mon titre' -ExpectedSection 'Poste 1'
Assert-Metadata -OutputPath 'C:\temp\_P2 Autre texte.pptx' -ExpectedTitre 'Autre texte' -ExpectedSection 'Poste 2'
Assert-Metadata -OutputPath 'C:\temp\__P3 Double underscore.pptx' -ExpectedTitre 'Double underscore' -ExpectedSection 'Poste 3'
Assert-Metadata -OutputPath 'C:\temp\__PASSERELLE Via double.pptx' -ExpectedTitre 'Via double' -ExpectedSection 'PASSERELLE'
Assert-Metadata -OutputPath 'C:\temp\PASSERELLE.pptx' -ExpectedTitre '' -ExpectedSection 'PASSERELLE'
Assert-Metadata -OutputPath 'C:\temp\PASSERELLE Mon texte.pptx' -ExpectedTitre 'Mon texte' -ExpectedSection 'PASSERELLE'
Assert-Metadata -OutputPath 'C:\temp\_PASSERELLE Encore.pptx' -ExpectedTitre 'Encore' -ExpectedSection 'PASSERELLE'
Assert-Metadata -OutputPath 'C:\temp\CFA.pptx' -ExpectedTitre '' -ExpectedSection 'CFA'
Assert-Metadata -OutputPath 'C:\temp\CFA FT123 Mon texte.pptx' -ExpectedTitre 'FT123 Mon texte' -ExpectedSection 'CFA'
Assert-Metadata -OutputPath 'C:\temp\_CFA Autre.pptx' -ExpectedTitre 'Autre' -ExpectedSection 'CFA'

try {
    Get-PptxOutputFileNameMetadata -OutputPath 'C:\temp\compile.pptx' | Out-Null
    throw 'Expected invalid filename to throw.'
}
catch {
    if ($_.Exception.Message -notlike '*Nom de fichier de sortie invalide*') {
        throw
    }
}

Write-Host 'Parse output filename test OK'
