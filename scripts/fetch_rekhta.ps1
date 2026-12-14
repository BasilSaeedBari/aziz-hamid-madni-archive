$ErrorActionPreference = 'Stop'
$utf8NoBom = New-Object System.Text.UTF8Encoding $false
$rawOutPath = Join-Path $PSScriptRoot "raw_rekhta_data.json"
$cacheDir = Join-Path $env:TEMP "aziz_rekhta_cache"
$oldCache = Join-Path $PSScriptRoot "html_cache"
New-Item -ItemType Directory -Force -Path $cacheDir | Out-Null
if (Test-Path $oldCache) {
    Get-ChildItem $oldCache -Filter "*.html" | ForEach-Object {
        $dest = Join-Path $cacheDir $_.Name
        if (-not (Test-Path $dest)) { Copy-Item $_.FullName $dest -Force -ErrorAction SilentlyContinue }
    }
}

$ua = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36'

function Get-RekhtaPage {
    param(
        [string]$Url,
        [int]$DelayMs = 350,
        [int]$MaxRetries = 4
    )
    $hashBytes = [System.Security.Cryptography.MD5]::Create().ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Url))
    $hashHex = ([System.BitConverter]::ToString($hashBytes)).Replace("-", "").ToLower()
    $cacheFile = Join-Path $cacheDir "$hashHex.html"

    if (Test-Path $cacheFile) {
        $cached = [System.IO.File]::ReadAllText($cacheFile, $utf8NoBom)
        if ($cached.Length -gt 5000 -and $cached -notmatch '502 Bad Gateway') {
            return $cached
        }
    }

    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        Start-Sleep -Milliseconds $DelayMs
        $tmpFile = "$cacheFile.tmp"
        $httpCode = & curl.exe -sL --max-time 25 -A $ua -H "Accept-Language: en-US,en;q=0.9,ur;q=0.8" -o $tmpFile -w "%{http_code}" $Url
        if ($LASTEXITCODE -eq 0 -and $httpCode -eq '200' -and (Test-Path $tmpFile)) {
            $content = [System.IO.File]::ReadAllText($tmpFile, $utf8NoBom)
            if ($content.Length -gt 5000 -and $content -notmatch '502 Bad Gateway') {
                Move-Item -Force $tmpFile $cacheFile
                return $content
            }
        }
        Write-Warning "Attempt $attempt failed for $Url (HTTP $httpCode, exit $LASTEXITCODE)"
        if (Test-Path $tmpFile) { Remove-Item -Force $tmpFile -ErrorAction SilentlyContinue }
        if ($attempt -lt $MaxRetries) {
            Start-Sleep -Seconds (2 * $attempt)
        }
    }
    Write-Warning "Giving up on $Url after $MaxRetries attempts."
    return ""
}

function Clean-Text {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $t = [System.Net.WebUtility]::HtmlDecode($Text)
    $t = [regex]::Replace($t, '<[^>]+>', '')
    $t = [regex]::Replace($t, '\s+', ' ')
    return $t.Trim()
}

function Parse-DecodedPoemBlocks {
    param([string]$Html)
    if ([string]::IsNullOrWhiteSpace($Html)) { return @() }
    $dec = [System.Net.WebUtility]::HtmlDecode($Html)
    $idx = $dec.IndexOf("<div class='pMC'")
    if ($idx -lt 0) { return @() }
    $sub = $dec.Substring($idx)
    $endIdx = $sub.IndexOf("<div class='pMC_bot")
    if ($endIdx -lt 0) { $endIdx = $sub.IndexOf('<div class="pMC_bot') }
    if ($endIdx -lt 0) { $endIdx = $sub.IndexOf("</div></div></div>") }
    if ($endIdx -gt 0) {
        $sub = $sub.Substring(0, $endIdx + 18)
    }

    $couplets = @()
    $cMatches = [regex]::Matches($sub, "<div class='c'[^>]*>(.*?)</div>", 'Singleline')
    foreach ($cm in $cMatches) {
        $lines = @()
        $pMatches = [regex]::Matches($cm.Groups[1].Value, "<p\b[^>]*data-l='[^']+'[^>]*>(.*?)</p>", 'Singleline')
        foreach ($pm in $pMatches) {
            $line = Clean-Text $pm.Groups[1].Value
            if ($line.Length -gt 0) { $lines += $line }
        }
        if ($lines.Count -gt 0) { $couplets += ,$lines }
    }
    return $couplets
}

function Parse-Title {
    param([string]$Html)
    if ([string]::IsNullOrWhiteSpace($Html)) { return "" }
    $m = [regex]::Match($Html, '<title>(.*?)</title>', 'Singleline')
    if ($m.Success) { return (Clean-Text $m.Groups[1].Value) }
    return ""
}

function Parse-Profile {
    param([string]$Html)
    if ([string]::IsNullOrWhiteSpace($Html)) { return @{ dates=""; short_desc=""; long_desc="" } }
    $mPara = [regex]::Match($Html, '<div class="poetDetailPara"[^>]*>(.*?)</div>', 'Singleline')
    $shortDesc = if ($mPara.Success) { Clean-Text $mPara.Groups[1].Value } else { "" }
    $mDate = [regex]::Match($Html, '<span class="poetDate"[^>]*>(.*?)</span>', 'Singleline')
    $dates = if ($mDate.Success) { Clean-Text $mDate.Groups[1].Value } else { "" }
    $mDesc = [regex]::Match($Html, '<div class="poetDesc"[^>]*>(.*?)</div>', 'Singleline')
    $longDesc = if ($mDesc.Success) { Clean-Text $mDesc.Groups[1].Value } else { "" }
    if (-not $longDesc) {
        $mMeta = [regex]::Match($Html, '<meta name="description" content="([^"]*)"', 'IgnoreCase')
        if ($mMeta.Success) { $longDesc = Clean-Text $mMeta.Groups[1].Value }
    }
    return @{ dates = $dates; short_desc = $shortDesc; long_desc = $longDesc }
}

function Parse-CoupletListing {
    param([string]$Html)
    if ([string]::IsNullOrWhiteSpace($Html)) { return @() }
    $dec = [System.Net.WebUtility]::HtmlDecode($Html)
    $matches = [regex]::Matches($dec, "<div class='pMC'[^>]*>(.*?)</div></div></div>", 'Singleline')
    $list = @()
    $seen = @{}
    foreach ($m in $matches) {
        $lines = [regex]::Matches($m.Groups[1].Value, "<p\b[^>]*data-l='[^']+'[^>]*>(.*?)</p>", 'Singleline') |
            ForEach-Object { Clean-Text $_.Groups[1].Value } |
            Where-Object { $_.Length -gt 0 }
        if ($lines.Count -gt 0) {
            # Normalize key for deduplication
            $key = (($lines -join " | ") -replace '[\s\p{P}]+', '').ToLower()
            if (-not $seen.ContainsKey($key)) {
                $seen[$key] = $true
                $list += ,$lines
            }
        }
    }
    return $list
}

function Parse-EbookDetail {
    param([string]$Html)
    if ([string]::IsNullOrWhiteSpace($Html)) { return @{ title=""; details=""; about=""; reader_url="" } }
    $title = Parse-Title $Html
    $m = [regex]::Match($Html, '<div class="ebkFlDtlContainer"[^>]*>(.*?)(?:For any query|</section>|<div class="ebkreviewreadWrite)', 'Singleline')
    $detailText = if ($m.Success) { Clean-Text $m.Groups[1].Value } else { "" }
    $mAbt = [regex]::Match($Html, '<div class="abtBookTxtDesc[^"]*"[^>]*>(.*?)</div>', 'Singleline')
    $about = if ($mAbt.Success) { Clean-Text $mAbt.Groups[1].Value } else { "" }
    $mRead = [regex]::Match($Html, 'https://www\.rekhta\.org/ebooks/(?!detail/)[^"''<>\s]+', 'IgnoreCase')
    $readUrl = if ($mRead.Success) { $mRead.Value } else { "" }
    return @{ title = $title; details = $detailText; about = $about; reader_url = $readUrl }
}

Write-Host "1. Fetching Rekhta poet index pages..."
$ghazalsListHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/ghazals"
$ghazalUrls = [regex]::Matches($ghazalsListHtml, 'https://www\.rekhta\.org/ghazals/[^"''<>\s\?]+') |
    ForEach-Object { $_.Value } | Sort-Object -Unique
Write-Host "Found $($ghazalUrls.Count) ghazal URLs."

$nazmsListHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/nazms"
$nazmUrls = [regex]::Matches($nazmsListHtml, 'https://www\.rekhta\.org/nazms/[^"''<>\s\?]+') |
    ForEach-Object { $_.Value } | Sort-Object -Unique
Write-Host "Found $($nazmUrls.Count) nazm URLs."

$ebooksListHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/ebooks"
$ebookUrls = [regex]::Matches($ebooksListHtml, 'https://www\.rekhta\.org/ebooks/detail/[^"''<>\s\?]+') |
    ForEach-Object { $_.Value } | Sort-Object -Unique
Write-Host "Found $($ebookUrls.Count) ebook URLs."

Write-Host "2. Fetching Profile (EN & UR)..."
$profEnHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/profile"
$profUrHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/profile?lang=ur"
$profileData = @{ en = Parse-Profile $profEnHtml; ur = Parse-Profile $profUrHtml }

Write-Host "3. Fetching Ghazals (UR & Roman)..."
$ghazalsData = @()
$i = 0
foreach ($u in $ghazalUrls) {
    $i++
    $slug = ($u -split '/')[-1]
    Write-Host "  [$i/$($ghazalUrls.Count)] $slug"
    $urHtml = Get-RekhtaPage "$u`?lang=ur"
    $roHtml = Get-RekhtaPage $u
    $urCouplets = Parse-DecodedPoemBlocks $urHtml
    $roCouplets = Parse-DecodedPoemBlocks $roHtml
    $ghazalsData += [PSCustomObject]@{
        index = $i
        slug = $slug
        url = $u
        title_ur = Parse-Title $urHtml
        title_roman = Parse-Title $roHtml
        couplets_ur = $urCouplets
        couplets_roman = $roCouplets
        couplet_count_ur = $urCouplets.Count
        couplet_count_roman = $roCouplets.Count
    }
}

Write-Host "4. Fetching Nazms (UR & Roman)..."
$nazmsData = @()
$j = 0
foreach ($u in $nazmUrls) {
    $j++
    $slug = ($u -split '/')[-1]
    Write-Host "  [$j/$($nazmUrls.Count)] $slug"
    $urHtml = Get-RekhtaPage "$u`?lang=ur"
    $roHtml = Get-RekhtaPage $u
    $urBlocks = Parse-DecodedPoemBlocks $urHtml
    $roBlocks = Parse-DecodedPoemBlocks $roHtml
    $nazmsData += [PSCustomObject]@{
        index = $j
        slug = $slug
        url = $u
        title_ur = Parse-Title $urHtml
        title_roman = Parse-Title $roHtml
        stanzas_ur = $urBlocks
        stanzas_roman = $roBlocks
        stanza_count_ur = $urBlocks.Count
        stanza_count_roman = $roBlocks.Count
    }
}

Write-Host "5. Fetching Selected Couplets (UR & Roman)..."
$coupletsUrHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/couplets?lang=ur"
$coupletsRoHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/couplets"
$coupletsUr = Parse-CoupletListing $coupletsUrHtml
$coupletsRo = Parse-CoupletListing $coupletsRoHtml
Write-Host "  Couplets UR: $($coupletsUr.Count), Roman: $($coupletsRo.Count)"

Write-Host "6. Fetching Ebooks Metadata (EN & UR)..."
$ebooksData = @()
foreach ($eu in $ebookUrls) {
    Write-Host "  Ebook: $eu"
    $enHtml = Get-RekhtaPage $eu
    $urHtml = Get-RekhtaPage "$eu`?lang=ur"
    $ebooksData += [PSCustomObject]@{
        url = $eu
        en = Parse-EbookDetail $enHtml
        ur = Parse-EbookDetail $urHtml
    }
}

Write-Host "7. Fetching Audio & Video Listings..."
$audHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/audio"
$audDec = [System.Net.WebUtility]::HtmlDecode($audHtml)
$audTrackNames = [regex]::Matches($audDec, 'class="[^"]*(?:TrackName|audioTitle|audioTrackTitle)[^"]*"[^>]*>(.*?)<', 'Singleline') |
    ForEach-Object { Clean-Text $_.Groups[1].Value } | Where-Object { $_ } | Sort-Object -Unique

$vidHtml = Get-RekhtaPage "https://www.rekhta.org/poets/aziz-hamid-madni/video"
$ytIds = [regex]::Matches($vidHtml, 'youtube\.com/vi/([A-Za-z0-9_-]{6,20})/') |
    ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique
$vidTitles = [regex]::Matches($vidHtml, 'class="[^"]*videoTitle[^"]*"[^>]*>(.*?)<', 'Singleline') |
    ForEach-Object { Clean-Text $_.Groups[1].Value } | Where-Object { $_ }

$outputObj = [PSCustomObject]@{
    fetched_at = (Get-Date).ToString("o")
    profile = $profileData
    ghazals = $ghazalsData
    nazms = $nazmsData
    couplets_ur = $coupletsUr
    couplets_roman = $coupletsRo
    ebooks = $ebooksData
    audio_tracks = $audTrackNames
    youtube_video_ids = $ytIds
    video_titles = $vidTitles
}

$json = $outputObj | ConvertTo-Json -Depth 10
[System.IO.File]::WriteAllText($rawOutPath, $json, $utf8NoBom)
Write-Host "Saved raw Rekhta corpus to $rawOutPath"
Write-Host "Summary: Ghazals=$($ghazalsData.Count), Nazms=$($nazmsData.Count), CoupletsUR=$($coupletsUr.Count), CoupletsRO=$($coupletsRo.Count), Ebooks=$($ebooksData.Count), YT_IDs=$($ytIds.Count)"
