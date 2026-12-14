$ErrorActionPreference = 'Stop'
$utf8NoBom = New-Object System.Text.UTF8Encoding $false
$scriptsDir = $PSScriptRoot
$archiveRoot = Split-Path -Parent $scriptsDir

$u = Get-Content "$scriptsDir\unified_corpus.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$tn = Get-Content "$scriptsDir\trans_nazms.json" -Raw -Encoding UTF8 | ConvertFrom-Json

$transAll = @{}
foreach ($tf in @('trans_1.json','trans_2.json','trans_3.json','trans_4.json')) {
    $obj = Get-Content "$scriptsDir\$tf" -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($prop in $obj.PSObject.Properties) {
        $transAll[$prop.Name] = $prop.Value
    }
}

function Norm-Ur($s) {
    return ($s -replace '[\s\p{P}\u064B-\u065F\u0670\u0654\u0621\u200c]+','') -replace 'یک','یک'
}

function Clean-Slug($slug) {
    $s = $slug -replace '-aziz-hamid-madni-ghazals(-\d+)?$','' -replace '-aziz-hamid-madni-nazms$',''
    if ($s.Length -gt 65) { $s = $s.Substring(0, 65).TrimEnd('-') }
    return $s
}

# Build couplet lookup for Selected Couplets
$coupletMap = @{}
for ($i = 0; $i -lt $u.ghazals.Count; $i++) {
    $n = "$($i+1)"
    $g = $u.ghazals[$i]
    $t = $transAll[$n]
    for ($c = 0; $c -lt $g.couplets_ur.Count; $c++) {
        $key = Norm-Ur $g.couplets_ur[$c][0]
        if (-not $coupletMap.ContainsKey($key)) {
            $coupletMap[$key] = $t[$c]
        }
    }
}

# ==============================================================================
# 1. GHAZALS
# ==============================================================================
$ghazalsDir = Join-Path $archiveRoot "02_Ghazals"
$ghazalsIndDir = Join-Path $ghazalsDir "individual"
New-Item -ItemType Directory -Force -Path $ghazalsIndDir | Out-Null

$indexSb = New-Object System.Text.StringBuilder
[void]$indexSb.AppendLine("# Ghazals Index | فہرستِ غزلیات")
[void]$indexSb.AppendLine("")
[void]$indexSb.AppendLine("Complete collection of **$($u.ghazals.Count) unique Ghazals** (**$(($u.ghazals | Measure-Object -Property couplet_count_ur -Sum).Sum) couplets**) by **Aziz Hamid Madni (عزیز حامد مدنی)** in Original Urdu, Roman Urdu, and English Translation.")
[void]$indexSb.AppendLine("")
[void]$indexSb.AppendLine("- Full Compiled Book File: [all_ghazals_bilingual.md](./all_ghazals_bilingual.md)")
[void]$indexSb.AppendLine("")
[void]$indexSb.AppendLine("| # | Urdu Matla (مطلع) | Roman Urdu | English Opening | Couplets | File |")
[void]$indexSb.AppendLine("| :---: | :--- | :--- | :--- | :---: | :--- |")

$compSb = New-Object System.Text.StringBuilder
[void]$compSb.AppendLine("# Kulliyat-e-Ghazaliyat: Aziz Hamid Madni (Bilingual Edition)")
[void]$compSb.AppendLine("# غزلیاتِ عزیز حامد مدنی (اردو، رومن اور انگریزی ترجمہ)")
[void]$compSb.AppendLine("")
[void]$compSb.AppendLine("> **Author:** Aziz Hamid Madni (عزیز حامد مدنی, 1922–1991)  ")
[void]$compSb.AppendLine("> **Corpus:** $($u.ghazals.Count) Ghazals | $(($u.ghazals | Measure-Object -Property couplet_count_ur -Sum).Sum) Couplets  ")
[void]$compSb.AppendLine("> **Primary Source:** Rekhta.org (cross-verified with Ghazalsara.org)")
[void]$compSb.AppendLine("")
[void]$compSb.AppendLine("---")
[void]$compSb.AppendLine("")

for ($i = 0; $i -lt $u.ghazals.Count; $i++) {
    $num = $i + 1
    $numPad = $num.ToString("00")
    $g = $u.ghazals[$i]
    $t = $transAll["$num"]
    $shortSlug = Clean-Slug $g.slug
    $fname = "${numPad}_${shortSlug}.md"
    $fpath = Join-Path $ghazalsIndDir $fname

    $matlaUr = $g.couplets_ur[0][0]
    $matlaRo = if ($g.couplets_roman.Count -gt 0) { $g.couplets_roman[0][0] } else { "" }
    $matlaEn = $t[0][0]

    $matlaUrEsc = $matlaUr -replace '\|','/'
    $matlaRoEsc = $matlaRo -replace '\|','/'
    $matlaEnEsc = $matlaEn -replace '\|','/'
    [void]$indexSb.AppendLine("| $num | $matlaUrEsc | $matlaRoEsc | $matlaEnEsc | $($g.couplet_count_ur) | [$fname](./individual/$fname) |")

    # Individual Ghazal Markdown
    $gsb = New-Object System.Text.StringBuilder
    [void]$gsb.AppendLine("# Ghazal ${num}: $matlaUr")
    [void]$gsb.AppendLine("## $matlaRo")
    [void]$gsb.AppendLine("")
    [void]$gsb.AppendLine("- **Poet:** Aziz Hamid Madni (عزیز حامد مدنی)")
    [void]$gsb.AppendLine("- **Couplets:** $($g.couplet_count_ur)")
    [void]$gsb.AppendLine("- **Source:** $($g.url)")
    [void]$gsb.AppendLine("")
    [void]$gsb.AppendLine("---")
    [void]$gsb.AppendLine("")
    [void]$gsb.AppendLine("## 1. Original Urdu (اردو متن)")
    [void]$gsb.AppendLine("")
    for ($c = 0; $c -lt $g.couplets_ur.Count; $c++) {
        [void]$gsb.AppendLine("**$($c+1).**")
        [void]$gsb.AppendLine("$($g.couplets_ur[$c][0])  ")
        if ($g.couplets_ur[$c].Count -gt 1) {
            [void]$gsb.AppendLine("$($g.couplets_ur[$c][1])")
        }
        [void]$gsb.AppendLine("")
    }
    [void]$gsb.AppendLine("---")
    [void]$gsb.AppendLine("")
    [void]$gsb.AppendLine("## 2. Roman Urdu Transliteration")
    [void]$gsb.AppendLine("")
    for ($c = 0; $c -lt $g.couplets_roman.Count; $c++) {
        [void]$gsb.AppendLine("**$($c+1).**")
        [void]$gsb.AppendLine("$($g.couplets_roman[$c][0])  ")
        if ($g.couplets_roman[$c].Count -gt 1) {
            [void]$gsb.AppendLine("$($g.couplets_roman[$c][1])")
        }
        [void]$gsb.AppendLine("")
    }
    [void]$gsb.AppendLine("---")
    [void]$gsb.AppendLine("")
    [void]$gsb.AppendLine("## 3. English Translation")
    [void]$gsb.AppendLine("")
    for ($c = 0; $c -lt $t.Count; $c++) {
        [void]$gsb.AppendLine("**$($c+1).**")
        [void]$gsb.AppendLine("$($t[$c][0])  ")
        if ($t[$c].Count -gt 1) {
            [void]$gsb.AppendLine("$($t[$c][1])")
        }
        [void]$gsb.AppendLine("")
    }

    [System.IO.File]::WriteAllText($fpath, $gsb.ToString(), $utf8NoBom)

    # Append to Compilation (parallel couplet blocks for clean book reading)
    [void]$compSb.AppendLine("## Ghazal ${num}: $matlaUr")
    [void]$compSb.AppendLine("### $matlaRo")
    [void]$compSb.AppendLine("*Couplets: $($g.couplet_count_ur) | Source: $($g.url)*")
    [void]$compSb.AppendLine("")
    for ($c = 0; $c -lt $g.couplets_ur.Count; $c++) {
        $u1 = $g.couplets_ur[$c][0]
        $u2 = if ($g.couplets_ur[$c].Count -gt 1) { $g.couplets_ur[$c][1] } else { "" }
        $r1 = if ($c -lt $g.couplets_roman.Count) { $g.couplets_roman[$c][0] } else { "" }
        $r2 = if ($c -lt $g.couplets_roman.Count -and $g.couplets_roman[$c].Count -gt 1) { $g.couplets_roman[$c][1] } else { "" }
        $e1 = $t[$c][0]
        $e2 = if ($t[$c].Count -gt 1) { $t[$c][1] } else { "" }
        [void]$compSb.AppendLine("**($($c+1))**")
        [void]$compSb.AppendLine("> $u1  ")
        if ($u2) { [void]$compSb.AppendLine("> $u2") }
        [void]$compSb.AppendLine("")
        [void]$compSb.AppendLine("*$r1*  ")
        if ($r2) { [void]$compSb.AppendLine("*$r2*") }
        [void]$compSb.AppendLine("")
        [void]$compSb.AppendLine("$e1  ")
        if ($e2) { [void]$compSb.AppendLine("$e2") }
        [void]$compSb.AppendLine("")
    }
    [void]$compSb.AppendLine("---")
    [void]$compSb.AppendLine("")
}

[System.IO.File]::WriteAllText((Join-Path $ghazalsDir "INDEX.md"), $indexSb.ToString(), $utf8NoBom)
[System.IO.File]::WriteAllText((Join-Path $ghazalsDir "all_ghazals_bilingual.md"), $compSb.ToString(), $utf8NoBom)

# ==============================================================================
# 2. NAZMS AND POEMS
# ==============================================================================
$nazmsDir = Join-Path $archiveRoot "03_Nazms_and_Poems"
$nazmsIndDir = Join-Path $nazmsDir "individual"
New-Item -ItemType Directory -Force -Path $nazmsIndDir | Out-Null

# Nazm 1: Kitaab ka Keeda (30 lines)
$n1 = $u.nazms[0]
$n1t = $tn.nazm_1
$n1Sb = New-Object System.Text.StringBuilder
[void]$n1Sb.AppendLine("# Nazm 1: $($n1t.title_ur) | $($n1t.title_roman) ($($n1t.title_en))")
[void]$n1Sb.AppendLine("")
[void]$n1Sb.AppendLine("- **Poet:** Aziz Hamid Madni (عزیز حامد مدنی)")
[void]$n1Sb.AppendLine("- **Length:** $($n1.stanzas_ur.Count) lines / 15 rhyming couplets")
[void]$n1Sb.AppendLine("- **Source:** $($n1.url)")
[void]$n1Sb.AppendLine("")
[void]$n1Sb.AppendLine("---")
[void]$n1Sb.AppendLine("")
[void]$n1Sb.AppendLine("## 1. Original Urdu (اردو متن)")
[void]$n1Sb.AppendLine("")
for ($k = 0; $k -lt $n1.stanzas_ur.Count; $k += 2) {
    $l1 = $n1.stanzas_ur[$k][0]
    $l2 = if (($k+1) -lt $n1.stanzas_ur.Count) { $n1.stanzas_ur[$k+1][0] } else { "" }
    [void]$n1Sb.AppendLine("$l1  ")
    if ($l2) { [void]$n1Sb.AppendLine("$l2") }
    [void]$n1Sb.AppendLine("")
}
[void]$n1Sb.AppendLine("---")
[void]$n1Sb.AppendLine("")
[void]$n1Sb.AppendLine("## 2. Roman Urdu Transliteration")
[void]$n1Sb.AppendLine("")
for ($k = 0; $k -lt $n1.stanzas_roman.Count; $k += 2) {
    $l1 = $n1.stanzas_roman[$k][0]
    $l2 = if (($k+1) -lt $n1.stanzas_roman.Count) { $n1.stanzas_roman[$k+1][0] } else { "" }
    [void]$n1Sb.AppendLine("$l1  ")
    if ($l2) { [void]$n1Sb.AppendLine("$l2") }
    [void]$n1Sb.AppendLine("")
}
[void]$n1Sb.AppendLine("---")
[void]$n1Sb.AppendLine("")
[void]$n1Sb.AppendLine("## 3. English Translation")
[void]$n1Sb.AppendLine("")
for ($k = 0; $k -lt $n1t.lines_en.Count; $k += 2) {
    $l1 = $n1t.lines_en[$k]
    $l2 = if (($k+1) -lt $n1t.lines_en.Count) { $n1t.lines_en[$k+1] } else { "" }
    [void]$n1Sb.AppendLine("$l1  ")
    if ($l2) { [void]$n1Sb.AppendLine("$l2") }
    [void]$n1Sb.AppendLine("")
}
[System.IO.File]::WriteAllText((Join-Path $nazmsIndDir "01_kitaab_ka_keeda.md"), $n1Sb.ToString(), $utf8NoBom)

# Nazm 2: Sarma ki Ek Raat (3 stanzas)
$n2 = $u.nazms[1]
$n2t = $tn.nazm_2
$n2Sb = New-Object System.Text.StringBuilder
[void]$n2Sb.AppendLine("# Nazm 2: $($n2t.title_ur) | $($n2t.title_roman)")
[void]$n2Sb.AppendLine("## $($n2t.title_en)")
[void]$n2Sb.AppendLine("")
[void]$n2Sb.AppendLine("- **Poet:** Aziz Hamid Madni (عزیز حامد مدنی)")
[void]$n2Sb.AppendLine("- **Stanzas:** $($n2.stanzas_ur.Count)")
[void]$n2Sb.AppendLine("- **Source:** $($n2.url)")
[void]$n2Sb.AppendLine("")
[void]$n2Sb.AppendLine("---")
[void]$n2Sb.AppendLine("")
for ($s = 0; $s -lt $n2.stanzas_ur.Count; $s++) {
    [void]$n2Sb.AppendLine("## Stanza $($s+1) | بند $($s+1)")
    [void]$n2Sb.AppendLine("")
    [void]$n2Sb.AppendLine("### Original Urdu (اردو)")
    foreach ($ln in $n2.stanzas_ur[$s]) { [void]$n2Sb.AppendLine("$ln  ") }
    [void]$n2Sb.AppendLine("")
    [void]$n2Sb.AppendLine("### Roman Urdu")
    foreach ($ln in $n2.stanzas_roman[$s]) { [void]$n2Sb.AppendLine("$ln  ") }
    [void]$n2Sb.AppendLine("")
    [void]$n2Sb.AppendLine("### English Translation")
    foreach ($ln in $n2t.stanzas_en[$s]) { [void]$n2Sb.AppendLine("$ln  ") }
    [void]$n2Sb.AppendLine("")
    [void]$n2Sb.AppendLine("---")
    [void]$n2Sb.AppendLine("")
}
[System.IO.File]::WriteAllText((Join-Path $nazmsIndDir "02_sarma_ki_ek_raat.md"), $n2Sb.ToString(), $utf8NoBom)

# Nazm 3 (Documented Excerpt): Aakhri Raat
$n3t = $tn.nazm_3_excerpt
$n3Sb = New-Object System.Text.StringBuilder
[void]$n3Sb.AppendLine("# Nazm 3: $($n3t.title_ur) | $($n3t.title_roman)")
[void]$n3Sb.AppendLine("## $($n3t.title_en)")
[void]$n3Sb.AppendLine("")
[void]$n3Sb.AppendLine("- **Poet:** Aziz Hamid Madni (عزیز حامد مدنی)")
[void]$n3Sb.AppendLine("- **Note:** Documented excerpt from Ahmad Javaid's lecture/recitation (https://www.youtube.com/watch?v=udEM_FHXIDg). Full printed text appears in *Kulliyat-e-Azeez Hamid Madani*.")
[void]$n3Sb.AppendLine("")
[void]$n3Sb.AppendLine("---")
[void]$n3Sb.AppendLine("")
[void]$n3Sb.AppendLine("## 1. Original Urdu (اردو اقتباس)")
[void]$n3Sb.AppendLine("")
foreach ($ln in $n3t.lines_ur) { [void]$n3Sb.AppendLine("$ln  ") }
[void]$n3Sb.AppendLine("")
[void]$n3Sb.AppendLine("---")
[void]$n3Sb.AppendLine("")
[void]$n3Sb.AppendLine("## 2. Roman Urdu Transliteration")
[void]$n3Sb.AppendLine("")
foreach ($ln in $n3t.lines_roman) { [void]$n3Sb.AppendLine("$ln  ") }
[void]$n3Sb.AppendLine("")
[void]$n3Sb.AppendLine("---")
[void]$n3Sb.AppendLine("")
[void]$n3Sb.AppendLine("## 3. English Translation")
[void]$n3Sb.AppendLine("")
foreach ($ln in $n3t.lines_en) { [void]$n3Sb.AppendLine("$ln  ") }
[void]$n3Sb.AppendLine("")
[System.IO.File]::WriteAllText((Join-Path $nazmsIndDir "03_aakhri_raat_excerpt.md"), $n3Sb.ToString(), $utf8NoBom)

# Nazms INDEX & Compilation
$nazmIdx = @"
# Nazms and Poems Index | فہرستِ نظمیں

Collected Nazms by **Aziz Hamid Madni (عزیز حامد مدنی)** in Original Urdu, Roman Urdu, and English Translation.

- Full Compiled Nazms File: [all_nazms_bilingual.md](./all_nazms_bilingual.md)

| # | Urdu Title | Roman Title | English Title | Scope | File |
| :---: | :--- | :--- | :--- | :--- | :--- |
| 1 | کتاب کا کیڑا | Kitaab ka Keeda | The Bookworm | Complete (30 lines) | [01_kitaab_ka_keeda.md](./individual/01_kitaab_ka_keeda.md) |
| 2 | سرما کی ایک رات (اس شہر میں رات کا گزرنا) | Sarma ki Ek Raat (Is Shahr Mein Raat ka Guzarna) | A Winter's Night | Complete (3 stanzas, 55 lines) | [02_sarma_ki_ek_raat.md](./individual/02_sarma_ki_ek_raat.md) |
| 3 | آخری رات | Aakhri Raat | The Final Night | Documented Excerpt (13 lines) | [03_aakhri_raat_excerpt.md](./individual/03_aakhri_raat_excerpt.md) |

*(Additional famous nazm titles documented in literary records include **"Aaj Ki Raat Ke Baad" (آج کی رات کے بعد)**, recited at the 1946 Raipur mushaira, **"Wida'" (وداع)**, and **"Qaseeda-e-Shab" (قصیدۂ شب)**, available in Madni's own voice in the Lutfullah Khan Audio Archive — see [audio_video_archive.md](../06_Interviews_Criticism_and_Media/audio_video_archive.md).)*
"@
[System.IO.File]::WriteAllText((Join-Path $nazmsDir "INDEX.md"), $nazmIdx, $utf8NoBom)

$allNazmsContent = @"
# Nazms of Aziz Hamid Madni (Bilingual Edition)
# نظمیں: عزیز حامد مدنی (اردو، رومن اور انگریزی ترجمہ)

---

$($n1Sb.ToString())

---

$($n2Sb.ToString())

---

$($n3Sb.ToString())
"@
[System.IO.File]::WriteAllText((Join-Path $nazmsDir "all_nazms_bilingual.md"), $allNazmsContent, $utf8NoBom)

# ==============================================================================
# 3. SELECTED COUPLETS (ASH'AAR)
# ==============================================================================
$asharDir = Join-Path $archiveRoot "04_Selected_Couplets_Ashar"
New-Item -ItemType Directory -Force -Path $asharDir | Out-Null

$csb = New-Object System.Text.StringBuilder
[void]$csb.AppendLine("# Selected Couplets (Ash'aar) | منتخب اشعارِ عزیز حامد مدنی")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("A curated collection of **$($u.couplets.Count) celebrated couplets** from Rekhta plus **3 historically documented verses** (Madni's final verses composed hours before his death on 23 April 1991, and a Na'at matla preserved in literary memoirs) — presented in Original Urdu, Roman Urdu, and English Translation.")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("---")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("## Part I: Selected Couplets from Rekhta ($($u.couplets.Count) Ash'aar)")
[void]$csb.AppendLine("")

foreach ($cp in $u.couplets) {
    $k = Norm-Ur $cp.ur[0]
    $enPair = $coupletMap[$k]
    if (-not $enPair -and $cp.index -eq 5) {
        $enPair = @("Granted, stubbornness too has its place in life;", "You are human—at least listen, you are not God.")
    }
    [void]$csb.AppendLine("### Couplet $($cp.index)")
    [void]$csb.AppendLine("> $($cp.ur[0])  ")
    if ($cp.ur.Count -gt 1) { [void]$csb.AppendLine("> $($cp.ur[1])") }
    [void]$csb.AppendLine("")
    if ($cp.roman.Count -gt 0) {
        [void]$csb.AppendLine("*$($cp.roman[0])*  ")
        if ($cp.roman.Count -gt 1) { [void]$csb.AppendLine("*$($cp.roman[1])*") }
        [void]$csb.AppendLine("")
    }
    if ($enPair) {
        [void]$csb.AppendLine("$($enPair[0])  ")
        if ($enPair.Count -gt 1) { [void]$csb.AppendLine("$($enPair[1])") }
        [void]$csb.AppendLine("")
    }
}

[void]$csb.AppendLine("---")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("## Part II: Historically Documented Verses (Final Couplets & Na'at)")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("### 38. Final Verses — Composed 2–3 Hours Before Passing (23 April 1991)")
[void]$csb.AppendLine("*Source: Daily Pakistan (1 June 2016)*")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("> سارے مزاج آشنا بیٹھے رہے بہار کے  ")
[void]$csb.AppendLine("> تیز ہوا دکھا گئی ہاتھ کئی کٹار کے")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("*Sāre mizāj-āshnā baiThe rahe bahār ke*  ")
[void]$csb.AppendLine("*Tez havā dikhā ga.ī hāth ka.ī kaTār ke*")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("All those acquainted with spring's ways remained seated in wait;  ")
[void]$csb.AppendLine("The fierce wind flashed the strokes of many a dagger.")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("### 39. Final Verses (Second Couplet, 23 April 1991)")
[void]$csb.AppendLine("> خانۂ عشق میں ضرور چاہئے کوئی یادگار  ")
[void]$csb.AppendLine("> پیرہنِ سفر زدہ رکھ تو دیا اتار کے")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("*Khāna-e-ishq meñ zarūr chāhiye koī yādgār*  ")
[void]$csb.AppendLine("*Pairahan-e-safar-zada rakh to diyā utār ke*")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("In the house of love there must surely remain some keepsake;  ")
[void]$csb.AppendLine("I have laid down, after taking it off, my travel-stained garment.")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("### 40. Na'at Matla (نعت کا مطلع)")
[void]$csb.AppendLine("*Source: Daily Pakistan (1 June 2016)*")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("> مرحبا سیّدِؐ والا یہ اُفق تابی بھی  ")
[void]$csb.AppendLine("> حرف کا طاق ہُوا جاتا ہے محرابی بھی")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("*Marhabā Sayyid-e-Vālā ye ufuq-tābī bhī*  ")
[void]$csb.AppendLine("*Harf kā tāq huā jaatā hai mihrābī bhī*")
[void]$csb.AppendLine("")
[void]$csb.AppendLine("Hail, O Exalted Master—this radiance upon the horizon too!  ")
[void]$csb.AppendLine("The very arch of every written letter is turning into a prayer-niche too.")
[void]$csb.AppendLine("")

[System.IO.File]::WriteAllText((Join-Path $asharDir "selected_couplets_bilingual.md"), $csb.ToString(), $utf8NoBom)
Write-Host "Archive poetry files built successfully!"
