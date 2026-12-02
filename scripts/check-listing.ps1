<#
check-listing.ps1 - Amazon listing field validator (2026 rules)
Runs on Windows PowerShell 5.1 and PowerShell 7.

Usage (use -Command; -File collapses arrays into one string and silently disables brand checks):
  powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "& 'check-listing.ps1' -Path 'listing-fields.json' -BrandTerms 'Square D','QO','Homeline' -ForbiddenBrands 'Siemens','Eaton','Murray','GE'"
Brand rule: every -BrandTerms mention must follow 'compatible with' or 'replacement for'.

Exit code: 0 = pass (warnings allowed), 1 = at least one FAIL.
#>
[CmdletBinding()]
param(
    [string]$Path = "listing-fields.json",
    [string[]]$BrandTerms = @(),
    [string[]]$ForbiddenBrands = @(),
    [int]$MaxTitle = 75,
    [int]$MaxHighlight = 125,
    [int]$MaxBullet = 500,
    [int]$MaxSearchTermsBytes = 250,
    [string[]]$ExtraBannedWords = @()
)

$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $Path)) { Write-Host "[FAIL] file not found: $Path"; exit 1 }
$data = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json

$script:fail = 0
$script:warn = 0
function Fail([string]$m) { Write-Host "[FAIL] $m" -ForegroundColor Red;    $script:fail++ }
function Warn([string]$m) { Write-Host "[WARN] $m" -ForegroundColor Yellow; $script:warn++ }
function Pass([string]$m) { Write-Host "[PASS] $m" -ForegroundColor Green }

function Get-Words([string]$text) {
    [regex]::Matches($text.ToLowerInvariant(), "[a-z0-9]+") | ForEach-Object { $_.Value }
}

# ---------- title ----------
$title = [string]$data.title
if ([string]::IsNullOrWhiteSpace($title)) {
    Fail "Title: empty"
} else {
    if ($title.Length -gt $MaxTitle) { Fail "Title: $($title.Length) chars (> $MaxTitle)" }
    else { Pass "Title: $($title.Length) chars (<= $MaxTitle)" }

    if ($title -match '[!\$\?_\{\}\^\u00AC\u00A6]') { Fail "Title: forbidden character" }
    else { Pass "Title: no forbidden characters (! $ ? _ { } ^)" }

    if ($title.TrimEnd() -match '[\.\,\;\:\-]$') { Fail "Title: ends with punctuation" }

    $caps = [regex]::Matches($title, '\b[A-Z]{4,}\b')
    if ($caps.Count -gt 0) { Fail ("Title: all-caps word(s): " + (($caps | ForEach-Object { $_.Value }) -join ', ')) }

    $counts = @{}
    foreach ($w in Get-Words $title) { $counts[$w] = 1 + ($counts[$w] -as [int]) }
    foreach ($k in $counts.Keys) {
        if ($counts[$k] -gt 2) { Fail "Title: word '$k' repeated $($counts[$k]) times (> 2)" }
    }
    Pass "Title: word repetition checked"

    $num = [regex]::Matches($title, '\b[1-9]\b(?![\s\-/]*(?:in|ft|mm|cm|amp|a|v|w|x|"|#|/))')
    if ($num.Count -gt 0) {
        Warn ("Title: digit(s) 1-9 should usually be spelled out unless a measurement: " + (($num | ForEach-Object { $_.Value }) -join ', '))
    }

    foreach ($brand in $BrandTerms) {
        foreach ($m in [regex]::Matches($title, [regex]::Escape($brand), 'IgnoreCase')) {
            $start = [Math]::Max(0, $m.Index - 60)
            $ctx = $title.Substring($start, [Math]::Min(120, $title.Length - $start))
            if ($ctx -notmatch '(?i)\b(for|compatible with|fits)\b') {
                Fail "Title: brand '$brand' not preceded by for / compatible with: ...$ctx..."
            }
        }
    }
}

# ---------- highlights ----------
$highlights = @($data.highlights)
if ($highlights.Count -lt 1) { Warn "Highlights: none" }
if ($highlights.Count -gt 3) { Warn "Highlights: $($highlights.Count) groups (2 is recommended)" }
$i = 0
foreach ($h in $highlights) {
    $i++
    $h = [string]$h
    if ($h.Length -gt $MaxHighlight) { Fail "Highlight ${i}: $($h.Length) chars (> $MaxHighlight)" }
    else { Pass "Highlight ${i}: $($h.Length) chars (<= $MaxHighlight)" }
    if ($h.TrimEnd() -match '[\.\!\?]$') { Fail "Highlight ${i}: ends with punctuation" }
    if ($h -match ',.*,.*,') { Pass "Highlight ${i}: comma-separated phrases" }
    else { Warn "Highlight ${i}: expected comma-separated phrases (at least 3)" }
}

# ---------- bullets ----------
$bullets = @($data.bullets)
if ($bullets.Count -ne 5) { Warn "Bullets: $($bullets.Count) (expected 5)" }
$labels = @{}
$i = 0
foreach ($b in $bullets) {
    $i++
    $b = [string]$b
    if ($b -match '^([A-Za-z][A-Za-z0-9 /&''\-]{0,30}):\s*(\S)') {
        $label = $Matches[1]
        $first = $Matches[2]
        $labels[$label.ToLower()] = 1 + ($labels[$label.ToLower()] -as [int])
        if ($first -cmatch '^[A-Z]$') { Pass "Bullet ${i}: label '$label' -> uppercase first letter" }
        else { Fail "Bullet ${i}: first letter after '${label}:' must be uppercase (got '$first')" }
        if ($label -cmatch '^[a-z]') { Warn "Bullet ${i}: label '$label' starts lowercase" }
    } else {
        Fail "Bullet ${i}: missing 'Label: ' prefix"
    }

    if ($b.Length -lt 10) { Fail "Bullet ${i}: $($b.Length) chars (< 10)" }
    elseif ($b.Length -gt $MaxBullet) { Fail "Bullet ${i}: $($b.Length) chars (> $MaxBullet)" }
    else { Pass "Bullet ${i}: $($b.Length) chars (10-$MaxBullet)" }

    if ($b.TrimEnd() -match '[\.\!\?]$') { Fail "Bullet ${i}: ends with punctuation" }
    if ($b -match '\.\s+[A-Z]') { Warn "Bullet ${i}: period followed by capital; use semicolon for multiple sentences" }
}
foreach ($k in $labels.Keys) { if ($labels[$k] -gt 1) { Fail "Bullet: label '$k' reused $($labels[$k]) times" } }

# ---------- global text ----------
$front = @($title) + $highlights + $bullets
$textAll = ($front -join "`n")

$literalBanned = @('free shipping','best seller','hot item','100% quality','money back','lifetime warranty','best quality')
foreach ($w in ($literalBanned + $ExtraBannedWords)) {
    if ($textAll -match [regex]::Escape($w)) { Fail "Banned text: '$w'" }
}
$regexBanned = @(
    '(?i)\bguarantee[ds]?\b', '(?i)\bwarrant(y|ies)\b', '(?i)\brefund\b', '(?i)\breplacement\b(?!\s+for\b)',
    '(?i)\bUL\b', '(?i)\bETL\b', '(?i)\bCSA\b', '(?i)\bFCC\b', '(?i)\bcertified\b', '(?i)\blisted\b',
    '(?i)\bcode compliant\b', '(?i)\binspector approved\b',
    '(?i)\bbetter than\b', '(?i)\bunlike other', '(?i)\bmost kits\b', '(?i)#1',
    '(?i)\bNA\b', '(?i)\bn/a\b', '(?i)\bTBD\b'
)
foreach ($p in $regexBanned) {
    foreach ($m in [regex]::Matches($textAll, $p)) { Warn "Risky phrase: '$($m.Value)'" }
}

if ($textAll -match '[\u2122\u00AE\u00A9\u00B1\u007E]') { Fail "Trademark/special symbol found (TM, (R), (C), +/-, ~)" }
if ($textAll -match '[\p{So}]') { Warn "Symbol/emoji character found" }

$scratch = $textAll + "`n" + [string]$data.description
if ($scratch -match '(?i)(?<!not a )transfer switch') { Warn "Positive 'transfer switch' found; only 'not a transfer switch' is safe" }

foreach ($bad in $ForbiddenBrands) {
    $pat = '(?<![A-Za-z0-9])' + [regex]::Escape($bad) + '(?![A-Za-z0-9])'
    $opt = if ($bad -cmatch '^[A-Z]{1,4}$') { 'None' } else { 'IgnoreCase' }
    if ([regex]::IsMatch($textAll + "`n" + [string]$data.description, $pat, $opt)) { Fail "Forbidden brand '$bad' appears in front-end copy" }
}

# ---------- brand prefix: only 'compatible with' / 'replacement for' ----------
if ($BrandTerms.Count -gt 0) {
    $brandAlt = ($BrandTerms | Sort-Object Length -Descending | ForEach-Object { [regex]::Escape($_) }) -join '|'
    $descBody = (([string]$data.description) -split '(?<=[\.\n])' | Where-Object { $_ -notmatch '(?i)trademark' }) -join ''
    $fields = @(@('Title',$title)) + @($highlights | ForEach-Object { ,@('Highlight',[string]$_) }) + @($bullets | ForEach-Object { ,@('Bullet',[string]$_) }) + @(,@('Description',$descBody))
    $badPrefix = 0
    foreach ($fld in $fields) {
        $txt = [string]$fld[1]
        foreach ($m in [regex]::Matches($txt, "(?i)\b(?:$brandAlt)\b")) {
            $pre = $txt.Substring(0, $m.Index)
            do { $old = $pre; $pre = [regex]::Replace($pre, "(?i)(?:$brandAlt)\s*$", '').TrimEnd() } while ($pre -ne $old)
            if ($pre -notmatch '(?i)(compatible with|replacement for)$') {
                $s0 = [Math]::Max(0, $m.Index - 30)
                Fail ("$($fld[0]): brand '$($m.Value)' must follow 'compatible with' or 'replacement for': ..." + $txt.Substring($s0, [Math]::Min(60, $txt.Length - $s0)) + '...')
                $badPrefix++
            }
        }
    }
    if ($badPrefix -eq 0) { Pass "Brand prefix: every brand mention follows 'compatible with' / 'replacement for'" }
}

# ---------- description ----------
$desc = [string]$data.description
if ($desc) {
    if ($desc.Length -gt 2000) { Fail "Description: $($desc.Length) chars (> 2000)" }
    else { Pass "Description: $($desc.Length) chars (<= 2000)" }
    if ($BrandTerms.Count -gt 0 -and $desc -notmatch '(?i)trademark') {
        Warn "Description: no trademark disclaimer sentence"
    }
}

# ---------- search terms ----------
$st = [string]$data.searchTerms
if ($st) {
    $bytes = [Text.Encoding]::UTF8.GetByteCount($st)
    if ($bytes -gt $MaxSearchTermsBytes) { Fail "SearchTerms: $bytes bytes (> $MaxSearchTermsBytes)" }
    else { Pass "SearchTerms: $bytes bytes (<= $MaxSearchTermsBytes)" }
    if ($st -match ',') { Warn "SearchTerms: contains comma; use spaces" }
    if ($st -match '[^\x20-\x7E]') { Warn "SearchTerms: non-ASCII characters found" }
    $titleWords = @{}
    foreach ($w in Get-Words $title) { $titleWords[$w] = $true }
    $dup = @()
    foreach ($w in Get-Words $st) { if ($titleWords.ContainsKey($w)) { $dup += $w } }
    if ($dup.Count -gt 0) { Warn ("SearchTerms: words already in title (no extra weight): " + (($dup | Select-Object -Unique) -join ', ')) }
}

# ---------- summary ----------
Write-Host ''
Write-Host "Result: $($script:fail) fail, $($script:warn) warn"
if ($script:fail -gt 0) { exit 1 }
