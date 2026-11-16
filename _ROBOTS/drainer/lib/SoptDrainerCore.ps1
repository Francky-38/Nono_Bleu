#Requires -Version 5.1
<#
.SYNOPSIS
    Ramasse SOPT : references de slideMasters/slideMaster1.xml, fichier par fichier.
#>

Set-StrictMode -Version Latest

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:SoptSlideRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
$script:SoptMasterRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster'
$script:SoptLayoutRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
$script:SoptOfficeRelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function Convert-SoptHttpRootToUnc {
    param([string]$Root)

    if ([string]::IsNullOrWhiteSpace($Root)) {
        return ''
    }

    $text = $Root.Trim().TrimEnd('/')
    if ($text -notmatch '^(?i)https?://([^/]+)(/.*)?$') {
        return ''
    }

    $hostName = $Matches[1]
    $pathPart = if ($Matches[2]) { $Matches[2] } else { '' }
    $pathPart = $pathPart.Replace('/', '\').TrimStart('\')
    if ([string]::IsNullOrWhiteSpace($pathPart)) {
        return ('\\' + $hostName)
    }
    return ('\\' + $hostName + '\' + $pathPart)
}

function Test-SoptHttpRoot {
    param([string]$Root)
    return (-not [string]::IsNullOrWhiteSpace($Root) -and $Root.Trim() -match '^(?i)https?://')
}

function Resolve-SoptOpenXmlPartPath {
    param(
        [string]$FromPart,
        [string]$Target
    )

    if ([string]::IsNullOrWhiteSpace($Target)) {
        return ''
    }

    $target = $Target.Replace('\', '/').Split('?')[0]
    if ($target.StartsWith('/')) {
        return $target.TrimStart('/')
    }

    $from = if ([string]::IsNullOrWhiteSpace($FromPart)) { 'ppt' } else { $FromPart.Replace('\', '/') }
    $baseDir = ''
    $slash = $from.LastIndexOf('/')
    if ($slash -ge 0) {
        $baseDir = $from.Substring(0, $slash)
    }

    $combined = if ([string]::IsNullOrWhiteSpace($baseDir)) { $target } else { ($baseDir + '/' + $target) }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($piece in @($combined.Split('/'))) {
        if ([string]::IsNullOrWhiteSpace($piece) -or $piece -eq '.') {
            continue
        }
        if ($piece -eq '..') {
            if ($parts.Count -gt 0) {
                $parts.RemoveAt($parts.Count - 1)
            }
            continue
        }
        [void]$parts.Add($piece)
    }

    return ($parts -join '/')
}

function Get-SoptZipEntry {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$Name
    )

    if ($null -eq $Zip -or [string]::IsNullOrWhiteSpace($Name)) {
        return $null
    }

    $wanted = $Name.Replace('\', '/').TrimStart('/')
    foreach ($entry in $Zip.Entries) {
        if ([string]::Equals($entry.FullName.Replace('\', '/'), $wanted, [StringComparison]::OrdinalIgnoreCase)) {
            return $entry
        }
    }
    return $null
}

function Read-SoptZipXml {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$Name
    )

    $entry = Get-SoptZipEntry -Zip $Zip -Name $Name
    if ($null -eq $entry) {
        return $null
    }

    $stream = $entry.Open()
    try {
        $xml = New-Object System.Xml.XmlDocument
        $xml.XmlResolver = $null
        $xml.Load($stream)
        return $xml
    }
    finally {
        $stream.Dispose()
    }
}

function Get-SoptRelsMap {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$PartPath
    )

    $part = $PartPath.Replace('\', '/').TrimStart('/')
    $slash = $part.LastIndexOf('/')
    $dir = if ($slash -ge 0) { $part.Substring(0, $slash) } else { '' }
    $file = if ($slash -ge 0) { $part.Substring($slash + 1) } else { $part }
    $relsPath = if ([string]::IsNullOrWhiteSpace($dir)) {
        ('_rels/' + $file + '.rels')
    }
    else {
        ($dir + '/_rels/' + $file + '.rels')
    }

    $map = @{}
    $xml = Read-SoptZipXml -Zip $Zip -Name $relsPath
    if ($null -eq $xml) {
        return $map
    }

    foreach ($node in @($xml.SelectNodes('//*[local-name()="Relationship"]'))) {
        $id = [string]$node.GetAttribute('Id')
        $type = [string]$node.GetAttribute('Type')
        $target = [string]$node.GetAttribute('Target')
        if ([string]::IsNullOrWhiteSpace($id)) {
            continue
        }
        $map[$id] = [pscustomobject]@{
            Id     = $id
            Type   = $type
            Target = $target
            Path   = (Resolve-SoptOpenXmlPartPath -FromPart $part -Target $target)
        }
    }

    return $map
}

function Get-SoptRelationshipId {
    param([System.Xml.XmlNode]$Node)

    if ($null -eq $Node -or $null -eq $Node.Attributes) {
        return ''
    }

    foreach ($attribute in $Node.Attributes) {
        if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:SoptOfficeRelNs) {
            return [string]$attribute.Value
        }
    }

    $fallback = [string]$Node.GetAttribute('r:id')
    if (-not [string]::IsNullOrWhiteSpace($fallback)) {
        return $fallback
    }
    return ''
}

function Get-SoptFirstSlideMasterPath {
    param([System.IO.Compression.ZipArchive]$Zip)

    foreach ($candidate in @('ppt/slideMasters/slideMaster1.xml', 'slideMasters/slideMaster1.xml')) {
        $entry = Get-SoptZipEntry -Zip $Zip -Name $candidate
        if ($null -ne $entry) {
            return $entry.FullName.Replace('\', '/')
        }
    }

    foreach ($entry in $Zip.Entries) {
        $name = $entry.FullName.Replace('\', '/')
        if ($name -match '(?i)(^|/)slideMasters/slideMaster1\.xml$') {
            return $name
        }
    }

    return ''
}

function Get-SoptSlideReferences {
    param(
        [System.Xml.XmlDocument]$XmlContent,
        [string]$ReferenceRegexPattern
    )

    $results = New-Object System.Collections.Generic.List[object]
    if ($null -eq $XmlContent) {
        return @()
    }

    $textNodes = @($XmlContent.SelectNodes('//*[local-name()="t"]'))

    foreach ($textNode in $textNodes) {
        $text = $textNode.InnerText.Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            continue
        }

        foreach ($refMatch in [regex]::Matches($text, $ReferenceRegexPattern)) {
            $value = [string]$refMatch.Value
            if ([string]::IsNullOrWhiteSpace($value)) {
                continue
            }
            [void]$results.Add($value)
        }
    }

    return @($results.ToArray())
}

function Enable-SoptIntranetTls {
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    }
    catch {
    }
    try {
        [System.Net.ServicePointManager]::Expect100Continue = $false
    }
    catch {
    }
}

function Get-SoptDirectProxy {
    # Pas de proxy systeme : la decouverte WPAD expire souvent a 30 s sur la premiere requete intranet.
    return New-Object System.Net.WebProxy
}

function Get-SoptDirectoryUrl {
    param([string]$RootUrl)

    $url = $RootUrl.Trim()
    if (-not $url.EndsWith('/')) {
        $url += '/'
    }
    return $url
}

function Get-SoptHtmlListing {
    param(
        [string]$RootUrl,
        [int]$HeaderTimeoutMs = 300000,
        [int]$ReadTimeoutMs = 120000
    )

    Enable-SoptIntranetTls
    $url = Get-SoptDirectoryUrl -RootUrl $RootUrl
    $request = [System.Net.HttpWebRequest]::Create($url)
    $request.Method = 'GET'
    # Timeout framework = plafond total. L'attente des en-tetes est coupee par HeaderTimeoutMs.
    $request.Timeout = 900000
    $request.ReadWriteTimeout = $ReadTimeoutMs
    $request.UseDefaultCredentials = $true
    $request.AllowAutoRedirect = $true
    $request.Proxy = Get-SoptDirectProxy
    $request.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
    $request.UserAgent = 'NonoBleu-SoptDrainer'
    $request.Accept = 'text/html, */*'

    Write-Host ("Lecture du listing HTML (attente max {0} s, le dossier est volumineux)..." -f [int]($HeaderTimeoutMs / 1000)) -ForegroundColor DarkYellow

    $async = $request.BeginGetResponse($null, $null)
    $started = [System.Diagnostics.Stopwatch]::StartNew()
    $nextLog = 5
    $timedOut = $false
    while (-not $async.IsCompleted) {
        $null = $async.AsyncWaitHandle.WaitOne(250)
        if ('System.Windows.Forms.Application' -as [type]) {
            [System.Windows.Forms.Application]::DoEvents()
        }
        $seconds = [int]$started.Elapsed.TotalSeconds
        if ($seconds -ge $nextLog) {
            Write-Host ("  attente du listing... {0} s" -f $seconds) -ForegroundColor DarkGray
            $nextLog += 5
        }
        if ($started.ElapsedMilliseconds -ge $HeaderTimeoutMs) {
            $timedOut = $true
            try { $request.Abort() } catch { }
            break
        }
    }

    if ($timedOut) {
        throw 'Le délai de l''opération a expiré.'
    }

    $response = $request.EndGetResponse($async)
    try {
        $encoding = New-Object System.Text.UTF8Encoding $false
        $charset = ''
        try { $charset = [string]$response.CharacterSet } catch { $charset = '' }
        if (-not [string]::IsNullOrWhiteSpace($charset)) {
            try { $encoding = [System.Text.Encoding]::GetEncoding($charset) } catch { }
        }

        $stream = $response.GetResponseStream()
        try {
            $reader = New-Object System.IO.StreamReader($stream, $encoding, $true)
            try {
                $builder = New-Object System.Text.StringBuilder
                $buffer = New-Object char[] 32768
                $received = 0
                $nextReport = 262144
                while (($count = $reader.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    [void]$builder.Append($buffer, 0, $count)
                    $received += $count
                    if ($received -ge $nextReport) {
                        Write-Host ("  {0} Ko recus" -f [int]($received / 1024)) -ForegroundColor DarkGray
                        $nextReport += 262144
                    }
                    if ('System.Windows.Forms.Application' -as [type]) {
                        [System.Windows.Forms.Application]::DoEvents()
                    }
                }
                Write-Host ("Listing HTML recu : {0} Ko" -f [Math]::Max(1, [int]($received / 1024))) -ForegroundColor DarkCyan
                return $builder.ToString()
            }
            finally {
                $reader.Dispose()
            }
        }
        finally {
            $stream.Dispose()
        }
    }
    finally {
        $response.Dispose()
    }
}

function Get-SoptHttpFileName {
    param([string]$Url)

    $clean = $Url.Split('?')[0].TrimEnd('/')
    $name = [System.IO.Path]::GetFileName($clean.Replace('/', '\'))
    if ([string]::IsNullOrWhiteSpace($name)) {
        $name = 'sop.pptx'
    }
    return $name
}

function Get-SoptPptxUrlsFromHtml {
    param([string]$Html, [string]$BaseUrl)

    $urls = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    if ([string]::IsNullOrWhiteSpace($Html)) {
        return @()
    }

    $base = $BaseUrl.TrimEnd('/') + '/'
    foreach ($match in [regex]::Matches($Html, '(?i)href\s*=\s*["'']([^"'']+\.pptx)["'']')) {
        $href = [System.Uri]::UnescapeDataString($match.Groups[1].Value.Trim())
        if ($href.StartsWith('#')) {
            continue
        }
        $absolute = $href
        if ($href -notmatch '^(?i)https?://') {
            try {
                $absolute = ([Uri]::new([Uri]$base, $href)).AbsoluteUri
            }
            catch {
                continue
            }
        }
        if ($seen.Add($absolute)) {
            [void]$urls.Add($absolute)
        }
    }

    return @($urls.ToArray())
}

function Get-SoptPptxUrlsFromWebDav {
    param([string]$RootUrl)

    Enable-SoptIntranetTls
    $urls = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $body = '<?xml version="1.0" encoding="utf-8"?><d:propfind xmlns:d="DAV:"><d:prop><d:displayname/></d:prop></d:propfind>'
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)

    $request = [System.Net.HttpWebRequest]::Create((Get-SoptDirectoryUrl -RootUrl $RootUrl))
    $request.Method = 'PROPFIND'
    $request.Timeout = 300000
    $request.ReadWriteTimeout = 120000
    $request.UseDefaultCredentials = $true
    $request.Proxy = Get-SoptDirectProxy
    $request.ContentType = 'text/xml; charset="utf-8"'
    $request.Headers.Add('Depth', '1')
    $request.ContentLength = $bytes.Length
    $stream = $request.GetRequestStream()
    try {
        $stream.Write($bytes, 0, $bytes.Length)
    }
    finally {
        $stream.Dispose()
    }

    $response = $request.GetResponse()
    try {
        $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
        try {
            $xmlText = $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    finally {
        $response.Dispose()
    }

    foreach ($match in [regex]::Matches($xmlText, '(?i)<(?:[\w-]+:)?href>\s*([^<]+?)\s*</(?:[\w-]+:)?href>')) {
        $href = [System.Uri]::UnescapeDataString($match.Groups[1].Value.Trim())
        if ($href -notmatch '(?i)\.pptx$') {
            continue
        }
        if ($href -notmatch '^(?i)https?://') {
            try {
                $href = ([Uri]::new([Uri]($RootUrl.TrimEnd('/') + '/'), $href)).AbsoluteUri
            }
            catch {
                continue
            }
        }
        if ($seen.Add($href)) {
            [void]$urls.Add($href)
        }
    }

    return @($urls.ToArray())
}

function Get-SoptPptxSources {
    param([string]$RootPath)

    $root = $RootPath.Trim()
    $sources = New-Object System.Collections.Generic.List[object]

    $unc = ''
    if (Test-SoptHttpRoot -Root $root) {
        $unc = Convert-SoptHttpRootToUnc -Root $root
    }
    elseif ($root -like '\\*') {
        $unc = $root
    }

    $folder = ''
    if (-not [string]::IsNullOrWhiteSpace($unc) -and (Test-Path -LiteralPath $unc -PathType Container)) {
        $folder = $unc
    }
    elseif (-not (Test-SoptHttpRoot -Root $root) -and (Test-Path -LiteralPath $root -PathType Container)) {
        $folder = $root
    }

    if (-not [string]::IsNullOrWhiteSpace($folder)) {
        Write-Host ("Lecture directe du dossier : {0}" -f $folder) -ForegroundColor DarkCyan
        foreach ($file in @(Get-ChildItem -LiteralPath $folder -Filter '*.pptx' -File -ErrorAction Stop)) {
            [void]$sources.Add([pscustomobject]@{
                DisplayPath = $file.FullName
                LocalPath   = $file.FullName
                IsTemporary = $false
                Name        = $file.Name
                LastWrite   = $file.LastWriteTime
            })
        }
        return @($sources.ToArray())
    }

    if (-not (Test-SoptHttpRoot -Root $root)) {
        throw "Emplacement SOPT introuvable : $root"
    }

    Enable-SoptIntranetTls
    Write-Host ("Listing HTTP : {0}" -f $root) -ForegroundColor DarkCyan
    $urls = @()
    $htmlError = ''
    try {
        $html = Get-SoptHtmlListing -RootUrl $root
        $urls = @(Get-SoptPptxUrlsFromHtml -Html $html -BaseUrl $root)
        Write-Host ("{0} PPTX trouves dans le listing HTML." -f $urls.Count) -ForegroundColor DarkCyan
    }
    catch {
        $htmlError = $_.Exception.Message
        Write-Host ("Listing HTML indisponible : {0}" -f $htmlError) -ForegroundColor DarkYellow
    }

    if ($urls.Count -eq 0) {
        Write-Host 'Tentative WebDAV PROPFIND...' -ForegroundColor DarkYellow
        try {
            $urls = @(Get-SoptPptxUrlsFromWebDav -RootUrl $root)
        }
        catch {
            $webDavError = $_.Exception.Message
            if (-not [string]::IsNullOrWhiteSpace($htmlError)) {
                throw ("Impossible de lister les PPTX SOPT ({0}). Mappez le partage ou activez le listing. HTML : {1} WebDAV : {2}" -f $root, $htmlError, $webDavError)
            }
            throw ("Impossible de lister les PPTX SOPT ({0}). Mappez le partage ou activez le listing. Detail : {1}" -f $root, $webDavError)
        }
    }

    if ($urls.Count -eq 0) {
        throw ("Aucun fichier .pptx liste a l'adresse {0}." -f $root)
    }

    foreach ($url in $urls) {
        $name = Get-SoptHttpFileName -Url $url
        [void]$sources.Add([pscustomobject]@{
            DisplayPath = $url
            LocalPath   = $url
            IsTemporary = $true
            Name        = $name
            LastWrite   = $null
        })
    }

    return @($sources.ToArray())
}

function Get-SoptTemporaryPptxPath {
    param([string]$Url, [string]$FileName)

    Enable-SoptIntranetTls
    $safeName = [System.IO.Path]::GetFileName($FileName)
    if ([string]::IsNullOrWhiteSpace($safeName)) {
        $safeName = 'sop.pptx'
    }
    $tempPath = Join-Path ([System.IO.Path]::GetTempPath()) ('sopt-' + [Guid]::NewGuid().ToString('N') + '-' + $safeName)
    $client = New-Object System.Net.WebClient
    $client.UseDefaultCredentials = $true
    $client.Proxy = Get-SoptDirectProxy
    try {
        $client.DownloadFile($Url, $tempPath)
    }
    finally {
        $client.Dispose()
    }
    return $tempPath
}

function Get-SoptFileOwner {
    param([string]$Path)

    try {
        $owner = (Get-Acl -LiteralPath $Path).Owner
        if ($owner -match '\\(.+)$') {
            return $Matches[1]
        }
        return $owner
    }
    catch {
        return ''
    }
}

function Get-SoptFileStem {
    param([string]$FileName)

    if ([string]::IsNullOrWhiteSpace($FileName)) {
        return ''
    }
    $name = [System.IO.Path]::GetFileName($FileName.Trim())
    if ([string]::IsNullOrWhiteSpace($name)) {
        return ''
    }
    return [System.IO.Path]::GetFileNameWithoutExtension($name)
}

function Get-SoptItemDisplayName {
    param($Item)

    if ($null -eq $Item -or $null -eq $Item.PSObject) {
        return ''
    }
    foreach ($prop in @('Name', 'SOP', 'Path')) {
        if ($null -eq $Item.PSObject.Properties[$prop]) {
            continue
        }
        $value = [string]$Item.$prop
        if ([string]::IsNullOrWhiteSpace($value)) {
            continue
        }
        return [System.IO.Path]::GetFileName($value.Trim())
    }
    return ''
}

function Get-SoptItemLastWriteTicks {
    param($Item)

    if ($null -eq $Item -or $null -eq $Item.PSObject -or $null -eq $Item.PSObject.Properties['LastWrite'] -or $null -eq $Item.LastWrite) {
        return [int64]0
    }
    try {
        return ([datetime]$Item.LastWrite).Ticks
    }
    catch {
        return [int64]0
    }
}

function Get-SoptVersionIdentity {
    param([string]$FileName)

    $stem = Get-SoptFileStem -FileName $FileName
    $identity = [pscustomobject]@{
        Stem        = $stem
        BaseName    = $stem
        VersionText = ''
        VersionRank = -1
        IsVersioned = $false
    }
    if ([string]::IsNullOrWhiteSpace($stem) -or $stem.Length -lt 4) {
        return $identity
    }

    # '_' en 4e position depuis la fin du nom sans extension : les 3 derniers caracteres sont la version.
    if ($stem[$stem.Length - 4] -ne [char]'_') {
        return $identity
    }

    $versionText = $stem.Substring($stem.Length - 3)
    $identity.IsVersioned = $true
    $identity.BaseName = $stem.Substring(0, $stem.Length - 4)
    $identity.VersionText = $versionText
    $rank = 0
    if ([int]::TryParse($versionText, [System.Globalization.NumberStyles]::None, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$rank)) {
        $identity.VersionRank = $rank
    }
    return $identity
}

function Compare-SoptVersionIdentity {
    param(
        $Left,
        $Right
    )

    if ($null -eq $Left -and $null -eq $Right) {
        return 0
    }
    if ($null -eq $Left) {
        return -1
    }
    if ($null -eq $Right) {
        return 1
    }
    if ($Left.VersionRank -ge 0 -and $Right.VersionRank -ge 0) {
        return $Left.VersionRank.CompareTo($Right.VersionRank)
    }
    return [string]::Compare($Left.VersionText, $Right.VersionText, [StringComparison]::OrdinalIgnoreCase)
}

function Select-SoptLatestVersionItems {
    param(
        [object[]]$Items,
        [switch]$Quiet
    )

    if ($null -eq $Items -or $Items.Count -eq 0) {
        return @()
    }

    $kept = New-Object System.Collections.Generic.List[object]
    $best = @{}
    $dropped = 0

    foreach ($item in $Items) {
        $name = Get-SoptItemDisplayName -Item $item
        $identity = Get-SoptVersionIdentity -FileName $name
        if (-not $identity.IsVersioned) {
            [void]$kept.Add($item)
            continue
        }

        $key = $identity.BaseName.ToUpperInvariant()
        if (-not $best.ContainsKey($key)) {
            $best[$key] = @{
                Item     = $item
                Identity = $identity
                Slot     = $kept.Count
            }
            [void]$kept.Add($item)
            continue
        }

        $current = $best[$key]
        $cmp = Compare-SoptVersionIdentity -Left $identity -Right $current.Identity
        if ($cmp -eq 0) {
            $newTicks = Get-SoptItemLastWriteTicks -Item $item
            $oldTicks = Get-SoptItemLastWriteTicks -Item $current.Item
            if ($newTicks -gt $oldTicks) {
                $cmp = 1
            }
        }

        if ($cmp -gt 0) {
            $dropped++
            if (-not $Quiet) {
                $oldName = Get-SoptItemDisplayName -Item $current.Item
                Write-Host ("    Version ancienne ignoree : {0} (garde {1})" -f $oldName, $name) -ForegroundColor DarkGray
            }
            $current.Item = $item
            $current.Identity = $identity
            $kept[$current.Slot] = $item
        }
        else {
            $dropped++
            if (-not $Quiet) {
                $keptName = Get-SoptItemDisplayName -Item $current.Item
                Write-Host ("    Version ancienne ignoree : {0} (garde {1})" -f $name, $keptName) -ForegroundColor DarkGray
            }
        }
    }

    if (-not $Quiet -and $dropped -gt 0) {
        Write-Host ("Versions SOP : {0} ancienne(s) ignoree(s), {1} retenue(s)." -f $dropped, $kept.Count) -ForegroundColor DarkCyan
    }

    return @($kept.ToArray())
}

function Get-SoptItemApplicationDate {
    param($Item)

    if ($null -eq $Item -or $null -eq $Item.PSObject -or $null -eq $Item.PSObject.Properties['DateApplication']) {
        return $null
    }

    $text = [string]$Item.DateApplication
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $null
    }

    $parsed = [datetime]::MinValue
    $formats = [string[]]@('dd/MM/yyyy', 'dd/MM/yyyy HH:mm:ss')
    $ok = [datetime]::TryParseExact(
        $text.Trim(),
        $formats,
        [System.Globalization.CultureInfo]::GetCultureInfo('fr-FR'),
        [System.Globalization.DateTimeStyles]::None,
        [ref]$parsed
    )
    if (-not $ok) {
        return $null
    }
    return $parsed.Date
}

function Select-SoptByApplicationDate {
    param(
        [object[]]$Items,
        [switch]$Quiet
    )

    if ($null -eq $Items -or $Items.Count -eq 0) {
        return @()
    }

    $today = (Get-Date).Date
    $groups = @{}
    foreach ($item in $Items) {
        $name = Get-SoptItemDisplayName -Item $item
        $identity = Get-SoptVersionIdentity -FileName $name
        $key = $identity.BaseName.ToUpperInvariant()
        if ([string]::IsNullOrWhiteSpace($key)) {
            $key = $name.ToUpperInvariant()
        }
        if (-not $groups.ContainsKey($key)) {
            $groups[$key] = New-Object System.Collections.Generic.List[object]
        }
        [void]$groups[$key].Add([pscustomobject]@{
            Item     = $item
            Identity = $identity
        })
    }

    $kept = New-Object System.Collections.Generic.List[object]
    $futureCount = 0
    $pastCount = 0
    $undatedCount = 0

    foreach ($group in $groups.Values) {
        $dated = New-Object System.Collections.Generic.List[object]
        $undated = New-Object System.Collections.Generic.List[object]
        foreach ($member in $group) {
            $date = Get-SoptItemApplicationDate -Item $member.Item
            if ($null -eq $date) {
                [void]$undated.Add($member.Item)
                continue
            }
            [void]$dated.Add([pscustomobject]@{
                Item     = $member.Item
                Identity = $member.Identity
                Date     = $date
            })
        }

        if ($dated.Count -eq 0) {
            foreach ($fallback in @(Select-SoptLatestVersionItems -Items @($undated.ToArray()) -Quiet)) {
                [void]$kept.Add($fallback)
                $undatedCount++
            }
            continue
        }

        foreach ($entry in $dated) {
            if ($entry.Date -ge $today) {
                [void]$kept.Add($entry.Item)
                $futureCount++
            }
        }

        $bestPast = $null
        foreach ($entry in $dated) {
            if ($entry.Date -ge $today) {
                continue
            }
            if ($null -eq $bestPast) {
                $bestPast = $entry
                continue
            }
            $dateCompare = $entry.Date.CompareTo($bestPast.Date)
            if ($dateCompare -gt 0) {
                $bestPast = $entry
                continue
            }
            if ($dateCompare -lt 0) {
                continue
            }
            $versionCompare = Compare-SoptVersionIdentity -Left $entry.Identity -Right $bestPast.Identity
            if ($versionCompare -gt 0) {
                $bestPast = $entry
                continue
            }
            if ($versionCompare -eq 0) {
                $newTicks = Get-SoptItemLastWriteTicks -Item $entry.Item
                $oldTicks = Get-SoptItemLastWriteTicks -Item $bestPast.Item
                if ($newTicks -gt $oldTicks) {
                    $bestPast = $entry
                }
            }
        }
        if ($null -ne $bestPast) {
            [void]$kept.Add($bestPast.Item)
            $pastCount++
        }
    }

    $dropped = $Items.Count - $kept.Count
    if (-not $Quiet) {
        if ($futureCount -eq 0 -and $pastCount -eq 0) {
            Write-Host ("Pas de date d'application : dernier indice conserve ({0}), {1} ignore(s)." -f $undatedCount, $dropped) -ForegroundColor DarkCyan
        }
        else {
            Write-Host ("Dates d'application : {0} du jour ou future(s), {1} passee(s), {2} sans date (dernier indice), {3} ignoree(s)." -f $futureCount, $pastCount, $undatedCount, $dropped) -ForegroundColor DarkCyan
        }
    }

    return @($kept.ToArray())
}

function Export-SoptFirstPageReferences {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootPath,

        [string]$OutputFile = '',

        [string]$ReferenceRegexPattern = '[THRS]?\d{5,10}',

        [switch]$KeepEmptySops
    )

    $startTime = Get-Date
    if ([string]::IsNullOrWhiteSpace($RootPath)) {
        throw 'Emplacement SOPT vide.'
    }

    if ([string]::IsNullOrWhiteSpace($OutputFile)) {
        $OutputFile = Join-Path ([System.IO.Path]::GetTempPath()) 'SOPT.clixml'
    }
    else {
        $OutputFile = [System.IO.Path]::ChangeExtension($OutputFile, 'clixml')
    }

    $zipOutputPath = [System.IO.Path]::ChangeExtension($OutputFile, 'zip')
    Write-Host ''
    Write-Host 'Ramassage SOPT : references de ppt/slideMasters/slideMaster1.xml.' -ForegroundColor DarkYellow
    Write-Host ("Source : {0}" -f $RootPath) -ForegroundColor DarkCyan
    Write-Host ("Sortie (ZIP) : {0}" -f $zipOutputPath) -ForegroundColor DarkCyan
    Write-Host 'Les fichiers sont lus un par un (memoire / copie temporaire puis suppression).' -ForegroundColor DarkGray

    if ([string]::IsNullOrWhiteSpace($ReferenceRegexPattern)) {
        $ReferenceRegexPattern = '[THRS]?\d{5,10}'
    }

    $sources = @(Get-SoptPptxSources -RootPath $RootPath)
    Write-Host ("{0} fichier(s) PPTX listes." -f $sources.Count) -ForegroundColor DarkCyan
    $sources = @(Select-SoptByApplicationDate -Items $sources)
    Write-Host ("{0} fichier(s) PPTX a traiter (dernier indice, pas de date source)." -f $sources.Count) -ForegroundColor DarkCyan
    if ($KeepEmptySops) {
        Write-Host 'SOP sans reference : conservees.' -ForegroundColor DarkGray
    }
    else {
        Write-Host 'SOP sans reference : ignorees (lignes vides).' -ForegroundColor DarkGray
    }

    $allEntries = New-Object System.Collections.Generic.List[object]
    $totalReferences = 0
    $totalFiles = 0
    $failed = 0
    $emptySkipped = 0
    $applicationDate = Get-SoptHarvestApplicationDate
    Write-Host ("Date d'application (veille du ramassage) : {0}" -f $applicationDate) -ForegroundColor DarkCyan

    foreach ($source in $sources) {
        $totalFiles++
        $localPath = $source.LocalPath
        $deleteAfter = $false
        Write-Host ("[{0}/{1}] {2}" -f $totalFiles, $sources.Count, $source.Name) -ForegroundColor DarkGray

        try {
            if ($source.IsTemporary) {
                $localPath = Get-SoptTemporaryPptxPath -Url $source.LocalPath -FileName $source.Name
                $deleteAfter = $true
            }

            $zipArchive = [System.IO.Compression.ZipFile]::OpenRead($localPath)
            try {
                $masterPath = Get-SoptFirstSlideMasterPath -Zip $zipArchive
                if ([string]::IsNullOrWhiteSpace($masterPath)) {
                    Write-Host '    slideMaster1.xml introuvable.' -ForegroundColor DarkYellow
                    $masterName = 'slideMaster1.xml'
                    $references = @()
                }
                else {
                    $masterXml = Read-SoptZipXml -Zip $zipArchive -Name $masterPath
                    $masterName = [System.IO.Path]::GetFileName($masterPath.Replace('/', '\'))
                    $references = @(Get-SoptSlideReferences -XmlContent $masterXml -ReferenceRegexPattern $ReferenceRegexPattern)
                }
            }
            finally {
                $zipArchive.Dispose()
            }

            $uniqueRefs = New-Object System.Collections.Generic.List[string]
            $seenRefs = @{}
            foreach ($reference in $references) {
                $refText = if ($reference -is [string]) { $reference } else { Get-SoptReferenceText -Reference $reference }
                if ([string]::IsNullOrWhiteSpace($refText)) {
                    continue
                }
                $refKey = $refText.ToUpperInvariant()
                if (-not $seenRefs.ContainsKey($refKey)) {
                    $seenRefs[$refKey] = $true
                    [void]$uniqueRefs.Add($refText)
                }
            }

            $totalReferences += $uniqueRefs.Count
            if ($uniqueRefs.Count -eq 0 -and -not $KeepEmptySops) {
                $emptySkipped++
                Write-Host ("    SOP sans reference ignoree ({0})" -f $masterName) -ForegroundColor DarkGray
            }
            else {
                [void]$allEntries.Add([pscustomobject]@{
                    SOP             = $source.Name
                    References      = [string[]]$uniqueRefs.ToArray()
                    DateApplication = $applicationDate
                })
                Write-Host ("    {0} reference(s) ({1})" -f $uniqueRefs.Count, $masterName) -ForegroundColor DarkGray
            }
        }
        catch {
            $failed++
            Write-Host ("    Erreur : {0}" -f $_.Exception.Message) -ForegroundColor Red
        }
        finally {
            if ($deleteAfter -and -not [string]::IsNullOrWhiteSpace($localPath) -and (Test-Path -LiteralPath $localPath -PathType Leaf)) {
                Remove-Item -LiteralPath $localPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    Write-SoptIndexZip -Entries $allEntries -OutputFile $OutputFile -StartTime $startTime `
        -ReadCount $totalFiles -Failed $failed -EmptySkipped $emptySkipped `
        -ReferenceCount $totalReferences -ReadLabel 'Fichiers PPTX traites'
}

function Write-SoptIndexZip {
    param(
        [System.Collections.Generic.List[object]]$Entries,
        [string]$OutputFile,
        [datetime]$StartTime,
        [int]$ReadCount,
        [int]$Failed,
        [int]$EmptySkipped,
        [int]$ReferenceCount,
        [string]$ReadLabel
    )

    if ($null -eq $Entries -or $Entries.Count -eq 0) {
        throw 'Aucune SOP traitee.'
    }

    $zipOutputPath = [System.IO.Path]::ChangeExtension($OutputFile, 'zip')
    Write-Host 'Creation de l''archive ZIP (SOP + Reference)...' -ForegroundColor DarkYellow
    $payload = [pscustomobject]@{
        Format  = 'SoptSlim'
        Version = 3
        Entries = @($Entries.ToArray())
    }
    $outDir = [System.IO.Path]::GetDirectoryName($OutputFile)
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }
    $payload | Export-Clixml -Path $OutputFile -Force

    if (Test-Path -LiteralPath $zipOutputPath) {
        Remove-Item -LiteralPath $zipOutputPath -Force
    }
    $zipArchive = [System.IO.Compression.ZipFile]::Open($zipOutputPath, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
            $zipArchive,
            $OutputFile,
            [System.IO.Path]::GetFileName($OutputFile),
            [System.IO.Compression.CompressionLevel]::Optimal
        ) | Out-Null
    }
    finally {
        $zipArchive.Dispose()
    }
    Remove-Item -LiteralPath $OutputFile -Force

    $duration = (Get-Date) - $StartTime
    Write-Host ''
    Write-Host 'OK - Traitement SOPT termine.' -ForegroundColor Green
    Write-Host ("  - {0} : {1}" -f $ReadLabel, $ReadCount) -ForegroundColor DarkCyan
    Write-Host ("  - Fichiers en erreur : {0}" -f $Failed) -ForegroundColor DarkCyan
    Write-Host ("  - SOP sans reference ignorees : {0}" -f $EmptySkipped) -ForegroundColor DarkCyan
    Write-Host ("  - SOP conservees : {0}" -f $Entries.Count) -ForegroundColor DarkCyan
    Write-Host ("  - References extraites : {0}" -f $ReferenceCount) -ForegroundColor DarkCyan
    Write-Host ("  - Fichier de sortie : {0}" -f $zipOutputPath) -ForegroundColor DarkCyan
    Write-Host ("  - Duree : {0}h {1}m {2}s" -f $duration.Hours, $duration.Minutes, $duration.Seconds) -ForegroundColor DarkCyan
}

function Read-SoptTextFile {
    param([string]$Path)

    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $bytes = New-Object byte[] $stream.Length
        $offset = 0
        while ($offset -lt $bytes.Length) {
            $read = $stream.Read($bytes, $offset, $bytes.Length - $offset)
            if ($read -le 0) { break }
            $offset += $read
        }
    }
    finally {
        $stream.Dispose()
    }

    if ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 254 -and $bytes[1] -eq 255) {
        return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }

    $utf8 = New-Object System.Text.UTF8Encoding $false, $true
    try {
        return $utf8.GetString($bytes)
    }
    catch {
        return [System.Text.Encoding]::GetEncoding(1252).GetString($bytes)
    }
}

function Get-SoptCsvColumnKey {
    param([string]$Name)

    if ([string]::IsNullOrWhiteSpace($Name)) {
        return ''
    }

    $form = $Name.Trim().ToLowerInvariant().Normalize([System.Text.NormalizationForm]::FormD)
    $builder = New-Object System.Text.StringBuilder
    foreach ($char in $form.ToCharArray()) {
        if ([System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($char) -eq [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            continue
        }
        if ($char -eq [char]0x00B0 -or [char]::IsWhiteSpace($char)) {
            continue
        }
        [void]$builder.Append($char)
    }
    return $builder.ToString()
}

function Get-SoptHarvestApplicationDate {
    return (Get-Date).Date.AddDays(-1).ToString('dd/MM/yyyy', [System.Globalization.CultureInfo]::GetCultureInfo('fr-FR'))
}

function ConvertTo-SoptApplicationDateText {
    param([datetime]$Date)
    return $Date.ToString('dd/MM/yyyy', [System.Globalization.CultureInfo]::GetCultureInfo('fr-FR'))
}

function Split-SoptCsvReferences {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Ky
    )

    if ([string]::IsNullOrWhiteSpace($Ky)) {
        return
    }

    $text = $Ky.ToUpperInvariant()
    $text = [regex]::Replace($text, '\s+', ' ').Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return
    }

    $enDash = [string][char]0x2013
    $pattern = '[,.:/\\_+;()' + $enDash + '-]|\bET\b'
    $text = [regex]::Replace($text, $pattern, '|')
    $text = [regex]::Replace($text, '\|{2,}', '|').Trim('|')
    if ([string]::IsNullOrWhiteSpace($text)) {
        return
    }

    foreach ($part in $text.Split('|')) {
        $value = $part.Trim()
        if ($value.Length -lt 4) {
            continue
        }
        Write-Output $value
    }
}

function Add-SoptCsvReferenceList {
    param(
        $Bucket,
        [string]$Ky
    )

    foreach ($value in @(Split-SoptCsvReferences -Ky $Ky)) {
        if (-not $Bucket.Seen.ContainsKey($value)) {
            $Bucket.Seen[$value] = $true
            [void]$Bucket.Refs.Add($value)
        }
    }
}

function Get-SoptCsvFileName {
    param(
        [string]$SopNumber,
        [string]$Indice
    )

    $sop = $SopNumber.Trim()
    if ([string]::IsNullOrWhiteSpace($sop)) {
        return ''
    }

    $indice = $Indice.Trim()
    if ([string]::IsNullOrWhiteSpace($indice)) {
        return ($sop + '.pptx')
    }

    $rank = 0
    if ([int]::TryParse($indice, [System.Globalization.NumberStyles]::Integer, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$rank)) {
        $indice = $rank.ToString('000', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return ($sop + '_' + $indice + '.pptx')
}

function Get-SoptExportCsvEntries {
    param(
        [Parameter(Mandatory = $true)]
        [string]$CsvPath,

        [string]$ReferenceRegexPattern = '[THRS]?\d{5,10}',

        [switch]$KeepEmptySops
    )

    $text = Read-SoptTextFile -Path $CsvPath
    if ([string]::IsNullOrWhiteSpace($text)) {
        throw "Fichier CSV SOPT vide : $CsvPath"
    }

    $lines = @($text -split '\r\n|\n|\r')
    $header = $lines[0]
    $delimiter = "`t"
    if ($header.IndexOf("`t") -lt 0) {
        if ($header.IndexOf(';') -ge 0) {
            $delimiter = ';'
        }
        else {
            throw "Separateur CSV introuvable (tabulation ou point-virgule) : $CsvPath"
        }
    }

    $headers = @($header.Split($delimiter))
    $kyIndex = -1
    $sopIndex = -1
    $indiceIndex = -1
    $dateIndex = -1
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $key = Get-SoptCsvColumnKey -Name $headers[$i]
        if ($key -eq 'ky') { $kyIndex = $i }
        elseif ($key -eq 'nsop') { $sopIndex = $i }
        elseif ($key -eq 'indice') { $indiceIndex = $i }
        elseif ($key -like '*application*') { $dateIndex = $i }
    }
    if ($kyIndex -lt 0 -or $sopIndex -lt 0 -or $indiceIndex -lt 0) {
        throw 'Colonnes CSV attendues : KY, N° SOP, Indice.'
    }
    if ($dateIndex -lt 0) {
        Write-Host 'Colonne Date d''application absente : dates laissees vides.' -ForegroundColor DarkYellow
    }

    $byFile = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    $lineCount = 0
    $skipped = 0

    for ($lineIndex = 1; $lineIndex -lt $lines.Count; $lineIndex++) {
        $line = $lines[$lineIndex]
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }
        $lineCount++
        $cells = @($line.Split($delimiter))
        $sopNumber = ''
        $indice = ''
        $ky = ''
        $dateText = ''
        if ($sopIndex -lt $cells.Count) { $sopNumber = [string]$cells[$sopIndex] }
        if ($indiceIndex -lt $cells.Count) { $indice = [string]$cells[$indiceIndex] }
        if ($kyIndex -lt $cells.Count) { $ky = [string]$cells[$kyIndex] }
        if ($dateIndex -ge 0 -and $dateIndex -lt $cells.Count) { $dateText = [string]$cells[$dateIndex] }

        $fileName = Get-SoptCsvFileName -SopNumber $sopNumber -Indice $indice
        if ([string]::IsNullOrWhiteSpace($fileName)) {
            $skipped++
            continue
        }

        $fileKey = $fileName.ToUpperInvariant()
        if (-not $byFile.ContainsKey($fileKey)) {
            $byFile[$fileKey] = [pscustomobject]@{
                Name            = $fileName
                LastWrite       = $null
                DateApplication = ''
                Refs            = (New-Object System.Collections.Generic.List[string])
                Seen            = @{}
            }
        }
        $bucket = $byFile[$fileKey]

        $parsedDate = [datetime]::MinValue
        $dateFormats = [string[]]@('dd/MM/yyyy HH:mm:ss', 'dd/MM/yyyy')
        $dateOk = [datetime]::TryParseExact(
            $dateText.Trim(),
            $dateFormats,
            [System.Globalization.CultureInfo]::GetCultureInfo('fr-FR'),
            [System.Globalization.DateTimeStyles]::None,
            [ref]$parsedDate
        )
        if ($dateOk -and ($null -eq $bucket.LastWrite -or $parsedDate -gt $bucket.LastWrite)) {
            $bucket.LastWrite = $parsedDate
            $bucket.DateApplication = ConvertTo-SoptApplicationDateText -Date $parsedDate
        }

        Add-SoptCsvReferenceList -Bucket $bucket -Ky $ky

        if (($lineCount % 10000) -eq 0) {
            Write-Host ("  {0} lignes lues..." -f $lineCount) -ForegroundColor DarkGray
        }
    }

    $items = New-Object System.Collections.Generic.List[object]
    foreach ($bucket in $byFile.Values) {
        [void]$items.Add($bucket)
    }
    Write-Host ("{0} ligne(s) lue(s), {1} fichier(s) SOP distinct(s)." -f $lineCount, $items.Count) -ForegroundColor DarkCyan

    $latest = @(Select-SoptByApplicationDate -Items @($items.ToArray()))

    $entries = New-Object System.Collections.Generic.List[object]
    $emptySkipped = 0
    $referenceCount = 0
    foreach ($item in $latest) {
        $refs = [string[]]@($item.Refs.ToArray())
        if ($refs.Count -eq 0 -and -not $KeepEmptySops) {
            $emptySkipped++
            continue
        }
        $referenceCount += $refs.Count
        [void]$entries.Add([pscustomobject]@{
            SOP             = [string]$item.Name
            References      = $refs
            DateApplication = [string]$item.DateApplication
        })
    }

    if ($KeepEmptySops) {
        Write-Host 'SOP sans reference : conservees.' -ForegroundColor DarkGray
    }
    else {
        Write-Host 'SOP sans reference : ignorees (lignes vides).' -ForegroundColor DarkGray
    }
    if ($skipped -gt 0) {
        Write-Host ("  - Lignes sans N° SOP : {0}" -f $skipped) -ForegroundColor DarkGray
    }

    return [pscustomobject]@{
        Entries        = $entries
        ReadCount      = $lineCount
        EmptySkipped   = $emptySkipped
        ReferenceCount = $referenceCount
        Failed         = $skipped
    }
}

function Export-SoptReferencesFromCsv {
    param(
        [Parameter(Mandatory = $true)]
        [string]$CsvPath,

        [string]$OutputFile = '',

        [string]$ReferenceRegexPattern = '[THRS]?\d{5,10}',

        [switch]$KeepEmptySops
    )

    $startTime = Get-Date
    if ([string]::IsNullOrWhiteSpace($CsvPath)) {
        throw 'Fichier CSV SOPT vide.'
    }
    if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) {
        throw "Fichier CSV SOPT introuvable : $CsvPath"
    }

    if ([string]::IsNullOrWhiteSpace($OutputFile)) {
        $OutputFile = Join-Path ([System.IO.Path]::GetTempPath()) 'SOPT.clixml'
    }
    else {
        $OutputFile = [System.IO.Path]::ChangeExtension($OutputFile, 'clixml')
    }

    $zipOutputPath = [System.IO.Path]::ChangeExtension($OutputFile, 'zip')
    Write-Host ''
    Write-Host 'Ramassage SOPT : fichier CSV (KY, N° SOP, Indice).' -ForegroundColor DarkYellow
    Write-Host ("Source : {0}" -f $CsvPath) -ForegroundColor DarkCyan
    Write-Host ("Sortie (ZIP) : {0}" -f $zipOutputPath) -ForegroundColor DarkCyan

    $built = Get-SoptExportCsvEntries -CsvPath $CsvPath -ReferenceRegexPattern $ReferenceRegexPattern -KeepEmptySops:$KeepEmptySops
    Write-SoptIndexZip -Entries $built.Entries -OutputFile $OutputFile -StartTime $startTime `
        -ReadCount $built.ReadCount -Failed $built.Failed -EmptySkipped $built.EmptySkipped `
        -ReferenceCount $built.ReferenceCount -ReadLabel 'Lignes CSV lues'
}

function ConvertTo-SoptCsvField {
    param([string]$Value)

    $text = if ($null -eq $Value) { '' } else { [string]$Value }
    if ($text -match '[;"\r\n]') {
        return '"' + ($text.Replace('"', '""')) + '"'
    }
    return $text
}

function Resolve-SoptZipPath {
    param([string]$OutputPath)

    if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        return ''
    }
    if ([System.IO.Path]::GetExtension($OutputPath) -ieq '.zip') {
        return $OutputPath
    }
    return ($OutputPath + '.zip')
}

function Get-SoptExportsDirectory {
    param([string]$ZipPath)

    $resolvedZip = Resolve-SoptZipPath -OutputPath $ZipPath
    $zipDir = [System.IO.Path]::GetDirectoryName($resolvedZip)
    if ([string]::IsNullOrWhiteSpace($zipDir)) {
        return ''
    }
    $exportsDir = Join-Path $zipDir 'EXPORTS'
    if (-not (Test-Path -LiteralPath $exportsDir -PathType Container)) {
        New-Item -ItemType Directory -Path $exportsDir -Force | Out-Null
    }
    return $exportsDir
}

function Get-SoptReferenceProperty {
    param(
        $Reference,
        [string]$Name
    )

    if ($null -eq $Reference -or [string]::IsNullOrWhiteSpace($Name)) {
        return ''
    }
    if ($Reference -is [string]) {
        if ($Name -eq 'Value') {
            return $Reference
        }
        return ''
    }
    if ($Reference -is [System.Collections.IDictionary]) {
        foreach ($key in @($Name, $Name.ToLowerInvariant(), $Name.ToUpperInvariant())) {
            if ($Reference.Contains($key)) {
                return [string]$Reference[$key]
            }
        }
        return ''
    }
    if ($null -ne $Reference.PSObject -and $null -ne $Reference.PSObject.Properties[$Name]) {
        return [string]$Reference.$Name
    }
    return ''
}

function Get-SoptReferenceText {
    param($Reference)
    return (Get-SoptReferenceProperty -Reference $Reference -Name 'Value')
}

function ConvertTo-SoptSlimEntries {
    param($Index)

    $entries = New-Object System.Collections.Generic.List[object]
    if ($null -eq $Index) {
        return @()
    }

    $raw = $null
    if ($Index -is [hashtable]) {
        if ($Index.ContainsKey('Entries')) {
            $raw = $Index['Entries']
        }
        elseif ($Index.ContainsKey('AllEntries')) {
            $raw = $Index['AllEntries']
        }
    }
    elseif ($null -ne $Index.PSObject) {
        if ($null -ne $Index.PSObject.Properties['Entries'] -and $null -ne $Index.Entries) {
            $raw = $Index.Entries
        }
        elseif ($null -ne $Index.PSObject.Properties['AllEntries'] -and $null -ne $Index.AllEntries) {
            $raw = $Index.AllEntries
        }
    }

    if ($null -eq $raw) {
        return @()
    }

    foreach ($item in $raw) {
        if ($null -eq $item) {
            continue
        }

        $sop = ''
        if ($null -ne $item.PSObject.Properties['SOP'] -and -not [string]::IsNullOrWhiteSpace([string]$item.SOP)) {
            $sop = [string]$item.SOP
        }
        elseif ($null -ne $item.PSObject.Properties['Path'] -and -not [string]::IsNullOrWhiteSpace([string]$item.Path)) {
            $sop = [System.IO.Path]::GetFileName(([string]$item.Path).Trim())
        }
        if ([string]::IsNullOrWhiteSpace($sop)) {
            continue
        }

        $refs = New-Object System.Collections.Generic.List[string]
        $seen = @{}

        if ($null -ne $item.PSObject.Properties['References'] -and $null -ne $item.References) {
            foreach ($reference in $item.References) {
                $text = Get-SoptReferenceText -Reference $reference
                if ([string]::IsNullOrWhiteSpace($text)) {
                    continue
                }
                $key = $text.ToUpperInvariant()
                if (-not $seen.ContainsKey($key)) {
                    $seen[$key] = $true
                    [void]$refs.Add($text)
                }
            }
        }

        if ($null -ne $item.PSObject.Properties['Reference'] -and -not [string]::IsNullOrWhiteSpace([string]$item.Reference)) {
            $text = [string]$item.Reference
            $key = $text.ToUpperInvariant()
            if (-not $seen.ContainsKey($key)) {
                $seen[$key] = $true
                [void]$refs.Add($text)
            }
        }

        if ($null -ne $item.PSObject.Properties['Pages'] -and $null -ne $item.Pages) {
            foreach ($page in $item.Pages) {
                if ($null -eq $page -or $null -eq $page.PSObject.Properties['References'] -or $null -eq $page.References) {
                    continue
                }
                foreach ($reference in $page.References) {
                    $text = Get-SoptReferenceText -Reference $reference
                    if ([string]::IsNullOrWhiteSpace($text)) {
                        continue
                    }
                    $key = $text.ToUpperInvariant()
                    if (-not $seen.ContainsKey($key)) {
                        $seen[$key] = $true
                        [void]$refs.Add($text)
                    }
                }
            }
        }

        $dateApplication = ''
        if ($null -ne $item.PSObject.Properties['DateApplication'] -and $null -ne $item.DateApplication) {
            $dateApplication = [string]$item.DateApplication
        }

        [void]$entries.Add([pscustomobject]@{
            SOP             = $sop
            References      = [string[]]$refs.ToArray()
            DateApplication = $dateApplication
        })
    }

    return [object[]]@(Select-SoptByApplicationDate -Items @($entries.ToArray()) -Quiet)
}

function Get-SoptReferenceType {
    param($Reference)
    return (Get-SoptReferenceProperty -Reference $Reference -Name 'Type')
}

function Import-SoptIndexFromZip {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath
    )

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    if (-not (Test-Path -LiteralPath $ZipPath -PathType Leaf)) {
        throw "Base ZIP introuvable : $ZipPath"
    }

    $archive = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    $tempPath = Join-Path ([System.IO.Path]::GetTempPath()) ('sopt-csv-' + [Guid]::NewGuid().ToString('N') + '.clixml')
    try {
        $entry = @($archive.Entries | Where-Object { $_.Name -like '*.clixml' }) | Select-Object -First 1
        if ($null -eq $entry) {
            throw "Aucun fichier .clixml dans l'archive : $ZipPath"
        }

        Write-Host ("Lecture {0} ({1})" -f $entry.Name, $ZipPath) -ForegroundColor DarkGray
        $inputStream = $entry.Open()
        try {
            $outputStream = [System.IO.File]::Create($tempPath)
            try {
                $inputStream.CopyTo($outputStream)
            }
            finally {
                $outputStream.Dispose()
            }
        }
        finally {
            $inputStream.Dispose()
        }

        return (Import-Clixml -LiteralPath $tempPath)
    }
    finally {
        $archive.Dispose()
        if (Test-Path -LiteralPath $tempPath -PathType Leaf) {
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Export-SoptDatabaseCsv {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath,

        [string]$CsvPath = '',

        [switch]$KeepEmptySops
    )

    $resolvedZip = Resolve-SoptZipPath -OutputPath $ZipPath
    if ([string]::IsNullOrWhiteSpace($resolvedZip)) {
        throw 'Chemin ZIP SOPT vide.'
    }
    if (-not (Test-Path -LiteralPath $resolvedZip -PathType Leaf)) {
        throw "Base ZIP introuvable : $resolvedZip"
    }
    if ([string]::IsNullOrWhiteSpace($CsvPath)) {
        $dir = Get-SoptExportsDirectory -ZipPath $resolvedZip
        $base = [System.IO.Path]::GetFileNameWithoutExtension($resolvedZip)
        $CsvPath = Join-Path $dir ($base + '.csv')
    }

    Write-Host ("Export CSV SOPT a partir de {0}" -f $resolvedZip) -ForegroundColor DarkYellow
    $index = Import-SoptIndexFromZip -ZipPath $resolvedZip
    $entries = ConvertTo-SoptSlimEntries -Index $index

    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add('SOP;Reference;Date d''application')
    $sopCount = 0
    $refCount = 0

    foreach ($entry in $entries) {
        $sop = [string]$entry.SOP
        $references = [string[]]$entry.References
        $dateApplication = ''
        if ($null -ne $entry.PSObject.Properties['DateApplication'] -and $null -ne $entry.DateApplication) {
            $dateApplication = [string]$entry.DateApplication
        }
        $dateField = ConvertTo-SoptCsvField -Value $dateApplication
        if ($null -eq $references -or $references.Count -eq 0) {
            if ($KeepEmptySops) {
                $sopCount++
                [void]$lines.Add(((ConvertTo-SoptCsvField -Value $sop) + ';;' + $dateField))
            }
            continue
        }

        $sopCount++

        foreach ($reference in $references) {
            $refCount++
            [void]$lines.Add((
                (ConvertTo-SoptCsvField -Value $sop) + ';' + (ConvertTo-SoptCsvField -Value $reference) + ';' + $dateField
            ))
        }

        if (($sopCount % 50) -eq 0) {
            Write-Host ("  {0} SOP lue(s)..." -f $sopCount) -ForegroundColor DarkGray
        }
    }

    $outDir = [System.IO.Path]::GetDirectoryName($CsvPath)
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $utf8Bom = New-Object System.Text.UTF8Encoding $true
    [System.IO.File]::WriteAllLines($CsvPath, @($lines.ToArray()), $utf8Bom)
    Write-Host ("CSV ecrit : {0}" -f $CsvPath) -ForegroundColor DarkCyan
    Write-Host ("  - SOP : {0}" -f $sopCount) -ForegroundColor DarkCyan
    Write-Host ("  - References : {0}" -f $refCount) -ForegroundColor DarkCyan
    Write-Host ("  - Lignes : {0}" -f ($lines.Count - 1)) -ForegroundColor DarkCyan
    return $CsvPath
}
