#requires -Version 5.1
<#
.SYNOPSIS
  Pobiera dane z API Sejmu (Dziennik Ustaw, obserwowane akty, projekty ustaw) i zapisuje je jako sejm.json.

.DESCRIPTION
  Uruchamiany przez GitHub Actions (workflow strona.yml). Dzięki temu przeglądarki odwiedzających
  nie wysyłają zapytań do API Sejmu: strona wczytuje gotowy plik sejm.json z własnego serwera.

  - Listy haseł i obserwowanych aktów czyta z CONFIG w index.html, więc są w jednym miejscu.
  - Pyta API rzadko i spokojnie: nowe dane najwyżej co $MinHours godzin, zapytania po kolei, z przerwą.
  - Gdy API odrzuca zapytania (zapora „Request Rejected”) albo nie odpowiada, zatrzymuje się
    i zostawia poprzednie dane z opublikowanego pliku. Błąd API nigdy nie zatrzymuje publikacji strony.
  Działa w Windows PowerShell 5.1 i PowerShell 7.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts/sejm.ps1 -Html index.html -Out sejm.json
#>
param(
    [string]$Html = 'index.html',
    [string]$Out = 'sejm.json',
    [string]$Prev = 'https://prawoplanu.pl/sejm.json',   # opublikowany plik z poprzedniego przebiegu (URL albo ścieżka)
    [string]$Api = 'https://api.sejm.gov.pl',
    [double]$MinHours = 5.5,      # młodszych danych nie pobiera ponownie (automat działa co 3 h, więc wychodzi co 6 h)
    [int]$PauseMs = 500,          # przerwa po każdym zapytaniu
    [int]$TitleWindowDays = 120,  # tytuły aktów zmieniających z ostatnich dni (i wszystkich przyszłych z kalendarza)
    [int]$MaxTitles = 60,         # najwięcej nowych tytułów w jednym przebiegu (reszta w kolejnych)
    [switch]$Force                # pobierz od nowa, nawet jeśli dane są świeże
)

$ErrorActionPreference = 'Stop'
$Html = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Html)
$Out = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
if ($PSVersionTable.PSVersion.Major -lt 6) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
}
$UA = 'PrawoPlanu/1.0 (+https://prawoplanu.pl; automat GitHub Actions, kilka razy dziennie)'
$Utf8 = New-Object Text.UTF8Encoding $false
$DateKind = (Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')   # PowerShell 7.5+: daty zostają tekstem

function Write-Note([string]$msg, [switch]$Warn) {
    if ($Warn -and $env:GITHUB_ACTIONS) { Write-Host "::warning::sejm.ps1: $msg" } else { Write-Host $msg }
}
function ConvertFrom-JsonText([string]$text) {
    if ($DateKind) { return ($text | ConvertFrom-Json -DateKind String) }
    return ($text | ConvertFrom-Json)
}
function Get-Text($v) {   # tekst albo $null; daty zamienione z powrotem na tekst ISO
    if ($null -eq $v) { return $null }
    if ($v -is [datetime]) { return $v.ToString('yyyy-MM-ddTHH:mm:ss') }
    return [string]$v
}
function Get-Pairs($obj) {   # pary nazwa–wartość z hashtable albo obiektu z JSON
    if ($null -eq $obj) { return }
    if ($obj -is [System.Collections.IDictionary]) { foreach ($k in @($obj.Keys)) { [pscustomobject]@{ Name = [string]$k; Value = $obj[$k] } } }
    else { foreach ($p in $obj.PSObject.Properties) { [pscustomobject]@{ Name = $p.Name; Value = $p.Value } } }
}
function Get-Member2($obj, [string]$name) {
    if ($null -eq $obj) { return $null }
    if ($obj -is [System.Collections.IDictionary]) { return $obj[$name] }
    $p = $obj.PSObject.Properties[$name]
    if ($p) { return $p.Value } else { return $null }
}
function Get-WebText([string]$url, [hashtable]$headers) {
    $r = Invoke-WebRequest $url -UseBasicParsing -TimeoutSec 40 -Headers $headers
    return [pscustomobject]@{ Type = [string]$r.Headers['Content-Type']; Text = $Utf8.GetString($r.RawContentStream.ToArray()) }
}

# ---------- 1. Konfiguracja z index.html ----------
$src = [IO.File]::ReadAllText($Html, [Text.Encoding]::UTF8)
$m = [regex]::Match($src, '(?s)const CONFIG = \{(.*?)\n\s*terms:\s*\[')
if (-not $m.Success) { throw 'Nie znalazłem CONFIG w index.html' }
$cfg = $m.Groups[1].Value
function Get-ConfigList([string]$name, [string]$pattern = "'([^']*)'") {
    $mm = [regex]::Match($cfg, "(?s)\b${name}:\s*\[(.*?)\]")
    if (-not $mm.Success) { throw "Brak listy $name w CONFIG" }
    $list = @([regex]::Matches($mm.Groups[1].Value, $pattern) | ForEach-Object { $_.Groups[1].Value })
    if (-not $list.Count) { throw "Pusta lista $name w CONFIG" }
    return , $list
}
$keywords = Get-ConfigList 'keywords'
$titlePhrases = Get-ConfigList 'titlePhrases'
$watchedElis = Get-ConfigList 'watched' "eli:\s*'([^']+)'"
$sejmPhrases = Get-ConfigList 'sejmPhrases'
$lookbackDays = [int]([regex]::Match($cfg, 'lookbackDays:\s*(\d+)').Groups[1].Value)
$calendarDays = [int]([regex]::Match($cfg, 'calendarDays:\s*(\d+)').Groups[1].Value)
if ($lookbackDays -le 0) { $lookbackDays = 365 }
if ($calendarDays -le 0) { $calendarDays = 365 }
Write-Note ("CONFIG: {0} słów kluczowych, {1} fraz w tytułach, {2} obserwowanych aktów, {3} fraz Sejmu" -f $keywords.Count, $titlePhrases.Count, $watchedElis.Count, $sejmPhrases.Count)

# ---------- 2. Poprzedni plik ----------
$prevText = $null; $prevData = $null
if ($Prev) {
    try {
        if ($Prev -match '^https?://') { $prevText = (Get-WebText ($Prev + '?t=' + [DateTime]::UtcNow.Ticks) @{ 'User-Agent' = $UA }).Text }
        elseif (Test-Path $Prev) { $prevText = [IO.File]::ReadAllText($Prev, [Text.Encoding]::UTF8) }
        if ($prevText) {
            $p = ConvertFrom-JsonText $prevText
            if ($p.v -eq 1 -and $null -ne $p.acts -and $null -ne $p.watched) { $prevData = $p } else { $prevText = $null }
        }
    } catch { $prevText = $null; $prevData = $null; Write-Note "Brak poprzedniego pliku ($($_.Exception.Message))" }
}
function Save-Prev([string]$why) {
    if ($prevText) {
        [IO.File]::WriteAllText($Out, $prevText, $Utf8)
        Write-Note "$why Zostawiam poprzedni plik z $($prevData.generated)."
    } else {
        Write-Note "$why Poprzedniego pliku nie ma, więc sejm.json nie powstanie (strona pobierze dane sama)." -Warn
    }
}
function ConvertTo-Utc($v) {
    if ($v -is [datetime]) { return $v.ToUniversalTime() }
    return [datetime]::Parse([string]$v, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]'AssumeUniversal, AdjustToUniversal')
}
if ($prevData -and -not $Force) {
    try {
        $age = ([DateTime]::UtcNow - (ConvertTo-Utc $prevData.generated)).TotalHours
        if ($age -lt $MinHours) {
            [IO.File]::WriteAllText($Out, $prevText, $Utf8)
            Write-Note ("Dane z API Sejmu mają {0:N1} h (< {1} h), nie pytam API ponownie." -f $age, $MinHours)
            return
        }
    } catch { Write-Note "Nie odczytałem daty poprzedniego pliku: $($_.Exception.Message)" }
}

# ---------- 3. Zapytania do API: po kolei, z przerwą; zapora albo seria błędów = koniec ----------
$script:req = 0; $script:ok = 0; $script:failRow = 0; $script:stop = ''
function Get-Api([string]$path) {
    if ($script:stop) { throw "pominięte: $($script:stop)" }
    for ($i = 0; ; $i++) {
        $script:req++
        try {
            $r = Get-WebText ($Api + $path) @{ 'User-Agent' = $UA; 'Accept' = 'application/json' }
            Start-Sleep -Milliseconds $PauseMs
            if ($r.Type -notmatch 'json') {
                $script:stop = 'API odrzuca zapytania (zapora „Request Rejected”)'
                throw $script:stop
            }
            $script:ok++; $script:failRow = 0
            return (ConvertFrom-JsonText $r.Text)
        } catch {
            if ($script:stop) { throw }
            Start-Sleep -Milliseconds $PauseMs
            if ($i -ge 1) {
                $script:failRow++
                if ($script:failRow -ge 3) { $script:stop = 'API nie odpowiada (3 błędy z rzędu)' }
                throw
            }
            Start-Sleep -Seconds 3
        }
    }
}

try {
    $errors = New-Object System.Collections.ArrayList
    $today = [DateTime]::UtcNow.Date
    $dateFrom = $today.AddDays(-$lookbackDays).ToString('yyyy-MM-dd')

    # 3a. Akty z Dziennika Ustaw
    $acts = [ordered]@{}; $actsFailed = $false
    $queries = @($keywords | ForEach-Object { @{ q = 'keyword=' + [uri]::EscapeDataString($_); d = $_ } }) +
               @($titlePhrases | ForEach-Object { @{ q = 'title=' + [uri]::EscapeDataString($_); d = $_ } })
    foreach ($qq in $queries) {
        try {
            $offset = 0; $total = [int]::MaxValue
            while ($offset -lt $total -and $offset -lt 2000) {
                $r = Get-Api "/eli/acts/search?publisher=DU&dateFrom=$dateFrom&limit=500&offset=$offset&$($qq.q)"
                $items = @(@($r.items) | Where-Object { $_ })
                foreach ($it in $items) {
                    if (-not $it.ELI) { continue }
                    $acts[[string]$it.ELI] = [ordered]@{
                        ELI = [string]$it.ELI; title = Get-Text $it.title; displayAddress = Get-Text $it.displayAddress
                        address = Get-Text $it.address; type = Get-Text $it.type; status = Get-Text $it.status
                        promulgation = Get-Text $it.promulgation; entryIntoForce = Get-Text $it.entryIntoForce
                        keywords = @(@($it.keywords) | Where-Object { $_ } | ForEach-Object { [string]$_ })
                    }
                }
                if ($null -ne $r.totalCount) { $total = [int]$r.totalCount } elseif ($null -ne $r.count) { $total = [int]$r.count } else { $total = $items.Count }
                if (-not $items.Count) { break }
                $offset += $items.Count
            }
        } catch { $actsFailed = $true; [void]$errors.Add([ordered]@{ k = 'errSearch'; d = $qq.d; m = $_.Exception.Message }) }
    }

    # 3b. Obserwowane akty (status i odnośniki: nowelizacje, akty wykonawcze…)
    $watched = [ordered]@{}
    foreach ($eli in $watchedElis) {
        try {
            $a = Get-Api "/eli/acts/$eli"
            $refs = [ordered]@{}
            foreach ($pr in @(Get-Pairs $a.references)) {
                $refs[$pr.Name] = @(@($pr.Value) | Where-Object { $_ -and $_.id } | ForEach-Object { [ordered]@{ id = [string]$_.id; date = Get-Text $_.date } })
            }
            $watched[$eli] = [ordered]@{ title = Get-Text $a.title; status = Get-Text $a.status; address = Get-Text $a.address; references = $refs }
        } catch {
            $old = if ($prevData) { Get-Member2 $prevData.watched $eli } else { $null }
            if ($old) { $watched[$eli] = $old } else { [void]$errors.Add([ordered]@{ k = 'errWatch'; d = $eli; m = $_.Exception.Message }) }
        }
    }

    # 3c. Projekty ustaw w Sejmie
    $term = $null; $procs = [ordered]@{}; $sejmFailed = $false
    try {
        $terms = @(Get-Api '/sejm/term')
        $cur = @($terms | Where-Object { $_.current })[0]
        if (-not $cur) { $cur = $terms[-1] }
        $term = [int]$cur.num
    } catch { $sejmFailed = $true; [void]$errors.Add([ordered]@{ k = 'errTerm'; d = ''; m = $_.Exception.Message }) }
    if ($term) {
        foreach ($ph in $sejmPhrases) {
            try {
                foreach ($p in @(Get-Api "/sejm/term$term/processes?title=$([uri]::EscapeDataString($ph))")) {
                    if (-not $p -or -not $p.number) { continue }
                    $k = [string]$p.number
                    if ($procs.Contains($k)) { continue }
                    $procs[$k] = [ordered]@{
                        number = $k; documentType = Get-Text $p.documentType; title = Get-Text $p.title; description = Get-Text $p.description
                        processStartDate = Get-Text $p.processStartDate; changeDate = Get-Text $p.changeDate
                        passed = [bool]$p.passed; closureDate = Get-Text $p.closureDate; ELI = Get-Text $p.ELI
                    }
                }
            } catch { $sejmFailed = $true; [void]$errors.Add([ordered]@{ k = 'errSejm'; d = $ph; m = $_.Exception.Message }) }
        }
    }

    if ($script:ok -eq 0) { Save-Prev "API Sejmu nie dało żadnych danych ($($script:stop))."; return }

    # 3d. Luki uzupełnione danymi z poprzedniego pliku
    $patched = @()
    if ($actsFailed -and $prevData) {
        foreach ($a in @($prevData.acts)) {
            $e = [string]$a.ELI
            if ($e -and -not $acts.Contains($e) -and (Get-Text $a.promulgation) -ge $dateFrom) { $acts[$e] = $a }
        }
        $patched += 'akty'
    }
    if ($sejmFailed -and $prevData) {
        if (-not $term) { $term = $prevData.term }
        if ($term -eq $prevData.term) { foreach ($p in @($prevData.procs)) { $k = [string]$p.number; if ($k -and -not $procs.Contains($k)) { $procs[$k] = $p } } }
        $patched += 'projekty ustaw'
    }
    if ($prevData) {   # błędy pokryte starszymi danymi nie są pokazywane na stronie
        $errors = @($errors | Where-Object { $_.k -eq 'errWatch' })
    }

    # 3e. Tytuły aktów zmieniających (do kalendarza i listy nowelizacji)
    $titles = [ordered]@{}; $fetched = 0
    $lo = $today.AddDays(-$TitleWindowDays).ToString('yyyy-MM-dd'); $hi = $today.AddDays($calendarDays).ToString('yyyy-MM-dd')
    $prevTitles = if ($prevData) { $prevData.titles } else { $null }
    $ids = New-Object System.Collections.Generic.List[string]
    foreach ($w in $watched.Values) {
        foreach ($pr in @(Get-Pairs (Get-Member2 $w 'references'))) {
            foreach ($r in @($pr.Value)) {
                $d = Get-Text (Get-Member2 $r 'date'); $id = [string](Get-Member2 $r 'id')
                if ($id -and $d -and $d.Length -ge 10 -and $d.Substring(0, 10) -ge $lo -and $d.Substring(0, 10) -le $hi -and -not $ids.Contains($id)) { $ids.Add($id) }
            }
        }
    }
    foreach ($id in $ids) {
        if ($acts.Contains($id)) { $a = $acts[$id]; $titles[$id] = [ordered]@{ t = Get-Text (Get-Member2 $a 'title'); d = Get-Text (Get-Member2 $a 'displayAddress'); a = Get-Text (Get-Member2 $a 'address') }; continue }
        $old = Get-Member2 $prevTitles $id
        if ($old) { $titles[$id] = $old; continue }
        if ($fetched -ge $MaxTitles -or $script:stop) { continue }
        try {
            $fetched++
            $a = Get-Api "/eli/acts/$id"
            $titles[$id] = [ordered]@{ t = Get-Text $a.title; d = Get-Text $a.displayAddress; a = Get-Text $a.address }
        } catch { <# bez tytułu strona pokaże sam numer #> }
    }

    # ---------- 4. Zapis ----------
    $outObj = [ordered]@{
        v = 1
        generated = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
        source = $Api
        dateFrom = $dateFrom
        requests = $script:req
        acts = @($acts.Values)
        watched = $watched
        term = $term
        procs = @($procs.Values)
        titles = $titles
        errors = @($errors)
    }
    [IO.File]::WriteAllText($Out, ($outObj | ConvertTo-Json -Depth 12 -Compress), $Utf8)
    Write-Note ("sejm.json: {0} aktów, {1} obserwowanych, {2} projektów ustaw, {3} tytułów; {4} zapytań do API, błędów: {5}{6}" -f `
        $acts.Count, $watched.Count, $procs.Count, $titles.Count, $script:req, @($errors).Count,
        $(if ($patched.Count) { '; uzupełnione starszymi danymi: ' + ($patched -join ', ') } else { '' }))
    if ($script:stop) { Write-Note "Przerwano zapytania: $($script:stop)" -Warn }
} catch {
    Save-Prev "Błąd skryptu: $($_.Exception.Message)."
}
