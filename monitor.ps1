[CmdletBinding()]
param(
    [string]$ConfigPath
)

$ErrorActionPreference = 'Stop'

$ScriptDirectory = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($ScriptDirectory)) {
    $ScriptDirectory = (Get-Location).Path
}

if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $ScriptDirectory 'config.json'
}

# ============================================================
# НАСТРОЙКИ (можно менять)
# ============================================================

$DefaultNewsUrl = 'https://crimea-energy.ru/about/news'

# Какие типы публикаций присылать:
#   outage  - отключения
#   warning - предупреждения (погода, режим готовности и т.п.)
#   news    - обычные новости
# Чтобы не получать обычные новости, удалите слово 'news' из списка.
$SendTypes = @('outage', 'warning', 'news')

# Личные фильтры (профили в Telegram).
# По умолчанию как раньше: публикацию получает только тот, у кого совпала его территория или улица.
$AlwaysSendWarnings = $false            # $true - предупреждения (погода и т.п.) получают ВСЕ подписчики
$SendEverythingWithoutProfile = $false  # $true - подписчики с пустым профилем получают все публикации

# VK: сколько запусков подряд VK может не читаться, прежде чем бот напишет администратору
$VkAlertAfterFailures = 12

# Запросы к сайту
$RequestTimeoutSeconds = 20
$RequestAttempts = 3
$RetryDelaySeconds = 5

# Слежение за изменениями в уже отправленных публикациях
$WatchHours = 72          # сколько часов после публикации следим за правками
$FastWatchHours = 6       # первые часы проверяем при каждом запуске, дальше - примерно раз в час
$MaxWatchedPerRun = 8     # не больше стольких публикаций за один запуск
$MaxUpdatesPerArticle = 5 # не больше стольких уведомлений об изменениях по одной публикации

# Размер истории в state.json
$MaxTrackedArticles = 80
$MaxStoredLines = 120

# ============================================================
# СПРАВОЧНИКИ
# ============================================================

$MonthList = @(
    'января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
    'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'
)
$MonthNames = $MonthList -join '|'

$DayNames = @('воскресенье', 'понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота')

$TypeInfo = @{
    outage  = @{ Badge = '🔴'; Label = 'ОТКЛЮЧЕНИЕ';     Icon = '⚡' }
    warning = @{ Badge = '🟠'; Label = 'ПРЕДУПРЕЖДЕНИЕ'; Icon = '⚠️' }
    news    = @{ Badge = '🔵'; Label = 'НОВОСТЬ';        Icon = '📰' }
}

# Признаки типа по заголовку
$OutageTitleRx = 'отключ|обесточ|(?<!\p{L})ремонт|неотложн|восстановительн|аварийн\p{L}*\s+(?:работ|отключ)|график\p{L}*\s+(?:отключ|ремонт|работ)|плановы\p{L}*\s+(?:работ|ремонт)|перерыв\p{L}*\s+в\s+(?:электро|энерго)снабжен|отсутствует\s+(?:электро|энерго)снабжен|нарушен\p{L}*\s+(?:электро|энерго)снабжен|без\s+(?:света|электро\p{L}+)|нет\s+(?:света|электро\p{L}+)|ограничени\p{L}*\s+(?:электро|энерго)'
$WarningTitleRx = 'опасн|предупрежд|гидрометеор|метеор|штормов|непогод|ураган|гололед|гололёд|снегопад|ливн|мороз|жара|пожароопасн|режим\p{L}*\s+повышенной|чрезвычайн|внимани|напомина|рекомендац|как\s+действовать|куда\s+сообщ'

# Признаки типа по тексту
$OutageBodyPatterns = @(
    'отключен', 'обесточ', 'плановы\p{L}*\s+(?:работ|ремонт)',
    'график', 'ремонт', 'неотложн\p{L}*\s+работ',
    'отсутствует\s+(?:электро|энерго)снабжен',
    'перерыв\p{L}*\s+в\s+(?:электро|энерго)снабжен',
    'подач\p{L}*\s+электро', 'введ[её]нн\p{L}*\s+ограничени', 'улиц\p{L}*\s*:'
)
$WarningBodyPatterns = @(
    'порыв', 'ветр', 'шторм', 'ураган', 'гололед', 'гололёд', 'снегопад', 'ливн',
    'режим\p{L}*\s+повышенной\s+готовности', 'напоминаем', 'горяч\p{L}+\s+лини',
    'чрезвычайн', 'неблагоприятн', 'мчс', 'опасн\p{L}+\s+(?:явлен|погод)'
)

# Строки, которые не нужны в тексте публикации
$NoiseLineRx = '^(?i)(?:поделиться|просмотр\p{L}*:?\s*\d*|читайте также.*|назад|печать|версия для печати)$'

# После чисел это НЕ время (ветер, проценты, даты и т.п.)
$NotTimeTailRx = '^\s*(?:м/с|км|%|°|мм|см|м\b|градус|метр|процент|тыс|млн|руб|₽|раз|дн\p{L}*|сут\p{L}*|мин\p{L}*|недел\p{L}*|человек|лет\b|год|числа|число|(?:' + $MonthNames + '))'

# Типы улиц: нужны, чтобы "ул. 15 Апреля" не принималась за дату
$StreetTypeRx = '(?:ул|улиц[аыуе]?|пер|переул\p{L}*|просп|проспект\p{L}*|пр-т|пр-кт|бул|бульвар\p{L}*|пл|площад\p{L}*|проезд\p{L}*|наб|набережн\p{L}*|шоссе|тупик\p{L}*|аллея|аллеи|линия|квартал|кв-л|мкр|микрорайон\p{L}*)'

# Начало списка улиц: "Улицы: ..." и конец такого списка
$AddressHeaderRx = '(?i)^\s*(?:улиц[аы]?|ул\.?|переулк[иов]?|пер\.?|проспект[ы]?|пр-т|шосс[е]?|бульвар[ы]?|бул\.?|проезд[ы]?|набережн\p{L}*|тупик\p{L}*|адрес\p{L}*)\s*:'
$AddressBlockEndRx = '(?i)^\s*(?:дата|период|время|причина|дополнительно|телефон|контакт)\s*:|^\s*(?:(?:городск\p{L}*|муниципальн\p{L}*)\s+округ|район\p{L}*|г\.о\.|г\.|с\.|село|пгт\.?|пос\.?|город)\s+\p{L}'

# Слова, которые сами по себе ничего не говорят о территории
$AreaStopWords = @('район', 'района', 'районе', 'округ', 'округа', 'городской', 'городского', 'муниципальный', 'муниципального', 'город', 'города', 'село', 'села', 'пгт', 'пос', 'посёлок', 'поселок', 'г', 'с')

# ============================================================
# JSON / СОСТОЯНИЕ
# ============================================================

function Read-JsonFile {
    param(
        [string]$Path,
        $Default
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return $Default
    }

    $Raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8

    if ([string]::IsNullOrWhiteSpace($Raw)) {
        return $Default
    }

    return ($Raw | ConvertFrom-Json)
}

function Save-JsonFile {
    param(
        $Object,
        [string]$Path
    )

    $Object | ConvertTo-Json -Depth 10 |
        Set-Content -LiteralPath $Path -Encoding UTF8
}

function Ensure-StateProperties {
    param($State)

    if ($null -eq $State.known_urls) {
        $State | Add-Member -NotePropertyName known_urls -NotePropertyValue @()
    }

    if ($null -eq $State.sent_urls) {
        $State | Add-Member -NotePropertyName sent_urls -NotePropertyValue @()
    }

    if ($null -eq $State.subscribers) {
        $State | Add-Member -NotePropertyName subscribers -NotePropertyValue @()
    }

    if ($null -eq $State.initialized) {
        $State | Add-Member -NotePropertyName initialized -NotePropertyValue $false
    }

    if ($null -eq $State.telegram_update_offset) {
        $State | Add-Member -NotePropertyName telegram_update_offset -NotePropertyValue 0
    }

    # Новое: журнал отправленных публикаций (для отслеживания изменений)
    if ($null -eq $State.articles) {
        $State | Add-Member -NotePropertyName articles -NotePropertyValue @()
    }

    # Отдельная история публикаций VK
    if ($null -eq $State.vk_known_ids) {
        $State | Add-Member -NotePropertyName vk_known_ids -NotePropertyValue @()
    }

    if ($null -eq $State.vk_initialized) {
        $State | Add-Member -NotePropertyName vk_initialized -NotePropertyValue $false
    }

    # Сколько запусков подряд VK не читался и было ли уже предупреждение администратору
    if ($null -eq $State.vk_fail_count) {
        $State | Add-Member -NotePropertyName vk_fail_count -NotePropertyValue 0
    }

    if ($null -eq $State.vk_alert_sent) {
        $State | Add-Member -NotePropertyName vk_alert_sent -NotePropertyValue $false
    }

    # Личные профили (территории и улицы)
    if ($null -eq $State.user_profiles) {
        $State | Add-Member -NotePropertyName user_profiles -NotePropertyValue ([pscustomobject]@{})
    }

    if ($null -eq $State.channel_profiles) {
        $State | Add-Member -NotePropertyName channel_profiles -NotePropertyValue ([pscustomobject]@{})
    }

    if ($null -eq $State.channel_id) {
        $State | Add-Member -NotePropertyName channel_id -NotePropertyValue ''
    }

    if ($null -eq $State.channel_admin_id) {
        $State | Add-Member -NotePropertyName channel_admin_id -NotePropertyValue ''
    }

    return $State
}

# ============================================================
# ЗАГРУЗКА СТРАНИЦ
# ============================================================

function Get-Page {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Url
    )

    $Headers = @{
        'User-Agent' =
            'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0.0.0 Safari/537.36'
        'Accept' =
            'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8'
        'Accept-Language' =
            'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7'
        'Cache-Control' = 'no-cache'
        'Pragma' = 'no-cache'
    }

    $Response = Invoke-WebRequest `
        -Uri $Url `
        -Headers $Headers `
        -MaximumRedirection 10 `
        -TimeoutSec $RequestTimeoutSeconds `
        -UseBasicParsing `
        -ErrorAction Stop

    if ([string]::IsNullOrWhiteSpace($Response.Content)) {
        throw 'Сайт вернул пустой ответ.'
    }

    return [string]$Response.Content
}

# Несколько попыток. Если сайт не отвечает - возвращает $null
# (бот просто попробует в следующий запуск, а не будет висеть).
function Get-PageWithRetry {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Url
    )

    $script:LastHttpStatus = 0

    for ($Attempt = 1; $Attempt -le $RequestAttempts; $Attempt++) {
        try {
            Write-Host ('HTTP GET ({0}/{1}): {2}' -f $Attempt, $RequestAttempts, $Url)
            return (Get-Page -Url $Url)
        }
        catch {
            $Code = 0

            if ($_.Exception.Response) {
                try { $Code = [int]$_.Exception.Response.StatusCode } catch { $Code = 0 }
            }

            $script:LastHttpStatus = $Code

            Write-Warning ('Попытка {0} не удалась: {1}' -f $Attempt, $_.Exception.Message)

            # Страницы нет совсем - повторять бессмысленно
            if ($Code -in @(404, 410)) {
                return $null
            }

            if ($Attempt -lt $RequestAttempts) {
                Start-Sleep -Seconds $RetryDelaySeconds
            }
        }
    }

    return $null
}

# ============================================================
# ССЫЛКИ
# ============================================================

function To-AbsoluteUrl {
    param(
        [string]$Href,
        [uri]$BaseUri
    )

    if ([string]::IsNullOrWhiteSpace($Href)) {
        return $null
    }

    $CleanHref = [System.Net.WebUtility]::HtmlDecode($Href).Trim()

    try {
        $Uri = [uri]::new($BaseUri, $CleanHref)

        if ($Uri.Scheme -notin @('http', 'https')) {
            return $null
        }

        return $Uri.AbsoluteUri
    }
    catch {
        return $null
    }
}

function Normalize-ArticleUrl {
    param(
        [string]$Url
    )

    try {
        $Uri = [uri]$Url

        if ($Uri.Scheme -notin @('http', 'https')) {
            return $null
        }

        return $Uri.GetLeftPart([System.UriPartial]::Path).TrimEnd('/')
    }
    catch {
        return $null
    }
}

function Test-ArticleUrl {
    param(
        [string]$Url
    )

    try {
        $Uri = [uri]$Url
        return ($Uri.AbsolutePath -match '^/about/news/[^/]+$')
    }
    catch {
        return $false
    }
}

# ============================================================
# РАЗБОР HTML
# ============================================================

function Convert-HtmlToText {
    param(
        [string]$Html
    )

    if ([string]::IsNullOrWhiteSpace($Html)) {
        return ''
    }

    $Text = $Html

    $Text = [regex]::Replace($Text, '<script\b[^>]*>.*?</script>', '', 'IgnoreCase,Singleline')
    $Text = [regex]::Replace($Text, '<style\b[^>]*>.*?</style>', '', 'IgnoreCase,Singleline')
    $Text = [regex]::Replace($Text, '<noscript\b[^>]*>.*?</noscript>', '', 'IgnoreCase,Singleline')

    $Text = [regex]::Replace($Text, '<br\s*/?>', "`n", 'IgnoreCase')
    $Text = [regex]::Replace($Text, '</(?:p|div|li|tr|h[1-6]|ul|ol|table|section)\s*>', "`n", 'IgnoreCase')
    $Text = [regex]::Replace($Text, '<li\b[^>]*>', "`n", 'IgnoreCase')

    $Text = $Text -replace '<[^>]+>', ' '
    $Text = [System.Net.WebUtility]::HtmlDecode($Text)
    $Text = $Text.Replace([string][char]0x00A0, ' ')

    $Text = [regex]::Replace($Text, '[ \t]+', ' ')
    $Text = [regex]::Replace($Text, ' *\n *', "`n")
    $Text = [regex]::Replace($Text, '\n{3,}', "`n`n")

    return $Text.Trim()
}

# <div ...> ... </div> с учётом вложенных div (раньше текст обрезался на первом </div>)
function Get-BalancedDivContent {
    param(
        [string]$Html,
        [string]$OpenPattern
    )

    $Open = [regex]::Match($Html, $OpenPattern, 'IgnoreCase,Singleline')

    if (-not $Open.Success) {
        return $null
    }

    $Start = $Open.Index + $Open.Length
    $Rest = $Html.Substring($Start)
    $Depth = 1

    foreach ($Tag in [regex]::Matches($Rest, '<(/?)div\b[^>]*>', 'IgnoreCase')) {
        if ($Tag.Groups[1].Value -eq '/') {
            $Depth--
        }
        else {
            $Depth++
        }

        if ($Depth -eq 0) {
            return $Rest.Substring(0, $Tag.Index)
        }
    }

    return $Rest
}

function Get-ArticleBodyHtml {
    param(
        [string]$Html
    )

    $Div = Get-BalancedDivContent `
        -Html $Html `
        -OpenPattern '<div\b[^>]*itemprop\s*=\s*["'']articleBody["''][^>]*>'

    if ($Div) {
        return $Div
    }

    $Article = [regex]::Match($Html, '<article\b[^>]*>(?<value>.*?)</article>', 'IgnoreCase,Singleline')

    if ($Article.Success -and $Article.Groups['value'].Value) {
        return $Article.Groups['value'].Value
    }

    $Body = [regex]::Match($Html, '<body\b[^>]*>(?<value>.*?)</body>', 'IgnoreCase,Singleline')

    if ($Body.Success) {
        return $Body.Groups['value'].Value
    }

    return $Html
}

function Get-ArticleLinks {
    param(
        [string]$Html,
        [uri]$BaseUri
    )

    # url -> лучший (самый длинный) текст ссылки; порядок как на странице
    $Found = [ordered]@{}

    $Pattern = '<a\b[^>]*href\s*=\s*["''](?<href>[^"'']+)["''][^>]*>(?<text>.*?)</a>'

    foreach ($Match in [regex]::Matches($Html, $Pattern, 'IgnoreCase,Singleline')) {
        $Url = To-AbsoluteUrl -Href $Match.Groups['href'].Value -BaseUri $BaseUri

        if (-not $Url) { continue }
        if (-not (Test-ArticleUrl -Url $Url)) { continue }

        $Url = Normalize-ArticleUrl -Url $Url

        if (-not $Url) { continue }

        $Title = Convert-HtmlToText -Html $Match.Groups['text'].Value

        if (-not $Found.Contains($Url)) {
            $Found[$Url] = $Title
        }
        elseif ($Title.Length -gt ([string]$Found[$Url]).Length) {
            $Found[$Url] = $Title
        }
    }

    $Result = @()

    foreach ($Key in $Found.Keys) {
        $Result += [pscustomobject]@{
            Url = [string]$Key
            Title = [string]$Found[$Key]
        }
    }

    return @($Result)
}

# ============================================================
# ЗАГОЛОВОК
# ============================================================

# "ДЖАНКОЙ" -> "Джанкой", "Г. ДЖАНКОЙ" -> "Г. Джанкой" (только если всё написано заглавными)
function ConvertTo-NameCase {
    param(
        [string]$Text
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $Text
    }

    if ($Text -cmatch '^[^\p{Ll}]*\p{Lu}[^\p{Ll}]*$') {
        return [System.Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase($Text.ToLowerInvariant())
    }

    return $Text
}

function Clean-Title {
    param(
        [string]$Title
    )

    if ([string]::IsNullOrWhiteSpace($Title)) {
        return ''
    }

    $T = [System.Net.WebUtility]::HtmlDecode($Title)
    $T = ($T -replace '\s+', ' ').Trim()

    # Заголовок целиком ЗАГЛАВНЫМИ приводим к обычному виду
    if (($T.Length -ge 4) -and ($T -cmatch '^[^\p{Ll}]*\p{Lu}[^\p{Ll}]*$')) {
        if (@($T -split ' ').Count -le 4) {
            $T = ConvertTo-NameCase -Text $T
        }
        else {
            $Lower = $T.ToLowerInvariant()
            $T = $Lower.Substring(0, 1).ToUpperInvariant() + $Lower.Substring(1)
        }
    }

    # Убираем хвост с названием сайта: "... | Крымэнерго", "... - Новости"
    $T = $T -replace '\s*[|\-–—]\s*(?:ГУП\s+РК\s*)?[«"]?Крымэнерго[»"]?\s*$', ''
    $T = $T -replace '\s*[|\-–—]\s*Новости\s*$', ''
    $T = $T.Trim(' ', '|', '-', '–', '—')

    # Слишком общие заголовки не годятся
    if ($T -match '^(?i)(?:новости|крымэнерго|главная|news|без названия)$') {
        return ''
    }

    if ($T.Length -lt 4) {
        return ''
    }

    if ($T.Length -gt 220) {
        $T = $T.Substring(0, 217).TrimEnd() + '…'
    }

    return $T
}

function Get-ArticleTitle {
    param(
        [string]$Html,
        [string]$FallbackTitle,
        [string[]]$BodyLines
    )

    $Candidates = @()

    $Patterns = @(
        '<h[12]\b[^>]*itemprop\s*=\s*["'']headline["''][^>]*>(?<value>.*?)</h[12]>',
        '<meta\b[^>]*property\s*=\s*["'']og:title["''][^>]*content\s*=\s*["''](?<value>[^"'']*)["'']',
        '<meta\b[^>]*content\s*=\s*["''](?<value>[^"'']*)["''][^>]*property\s*=\s*["'']og:title["'']',
        '<h1\b[^>]*>(?<value>.*?)</h1>',
        '<title\b[^>]*>(?<value>.*?)</title>'
    )

    foreach ($Pattern in $Patterns) {
        $Match = [regex]::Match($Html, $Pattern, 'IgnoreCase,Singleline')

        if ($Match.Success) {
            $Candidates += (Convert-HtmlToText -Html $Match.Groups['value'].Value)
        }
    }

    # Название со страницы со списком новостей
    $Candidates += $FallbackTitle

    foreach ($Candidate in $Candidates) {
        $Clean = Clean-Title -Title $Candidate

        if ($Clean) {
            return $Clean
        }
    }

    # Крайний случай: первая строка текста
    if (@($BodyLines).Count -gt 0) {
        $First = [string]@($BodyLines)[0]

        if ($First.Length -gt 120) {
            $First = $First.Substring(0, 117).TrimEnd() + '…'
        }

        return $First
    }

    return 'Публикация Крымэнерго'
}

# ============================================================
# ТЕКСТ ПУБЛИКАЦИИ
# ============================================================

function Get-NormalizedKey {
    param(
        [string]$Text
    )

    if ($null -eq $Text) {
        return ''
    }

    return ($Text.ToLowerInvariant() -replace '[^\p{L}\p{Nd}]+', '')
}

function Get-Sha256 {
    param(
        [string]$Text
    )

    $Sha = [System.Security.Cryptography.SHA256]::Create()

    try {
        $Bytes = $Sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text))
        return [System.BitConverter]::ToString($Bytes).Replace('-', '')
    }
    finally {
        $Sha.Dispose()
    }
}

function Get-BodyLines {
    param(
        [string]$BodyHtml,
        [string]$Title
    )

    $Plain = Convert-HtmlToText -Html $BodyHtml
    $TitleKey = Get-NormalizedKey -Text $Title
    $Result = New-Object System.Collections.Generic.List[string]
    $PrevKey = ''

    foreach ($Raw in ($Plain -split "`r`n|`n|`r")) {
        $Line = ($Raw -replace '\s+', ' ').Trim()

        if (-not $Line) { continue }
        if ($Line -match $NoiseLineRx) { continue }

        $Key = Get-NormalizedKey -Text $Line

        if (-not $Key) { continue }

        # Заголовок, повторённый в начале текста
        if (($Key -eq $TitleKey) -and ($Result.Count -eq 0)) { continue }

        # Подряд идущие дубли
        if ($Key -eq $PrevKey) { continue }

        $PrevKey = $Key
        $Result.Add($Line)
    }

    return @($Result)
}

# Ссылки из текста и из <a href> - в кнопки под сообщением
function Get-ExtraLinks {
    param(
        [string]$BodyHtml,
        [string]$PlainText,
        [string]$ArticleUrl
    )

    $OwnUrl = Normalize-ArticleUrl -Url $ArticleUrl
    $Seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $Result = @()
    $All = @()

    foreach ($Match in [regex]::Matches($BodyHtml, '<a\b[^>]*href\s*=\s*["''](?<href>[^"'']+)["'']', 'IgnoreCase,Singleline')) {
        $All += [System.Net.WebUtility]::HtmlDecode($Match.Groups['href'].Value).Trim()
    }

    foreach ($Match in [regex]::Matches($PlainText, 'https?://[^\s<>"'']+')) {
        $All += $Match.Value.TrimEnd('.', ',', ';', ')', ':')
    }

    foreach ($Candidate in $All) {
        if ($Candidate -notmatch '^https?://') { continue }

        try { $Uri = [uri]$Candidate } catch { continue }

        $Normalized = $Candidate.TrimEnd('/')

        if ($OwnUrl -and ($Normalized -eq $OwnUrl)) { continue }
        if (-not $Seen.Add($Normalized)) { continue }

        $Result += [pscustomobject]@{
            Url = $Candidate
            Label = (Get-LinkLabel -Uri $Uri)
        }
    }

    return @($Result | Select-Object -First 6)
}

function Get-LinkLabel {
    param(
        [uri]$Uri
    )

    $HostName = ($Uri.Host.ToLowerInvariant() -replace '^www\.', '')

    if ($HostName -match '(^|\.)max\.ru$') { return 'MAX' }
    if ($HostName -match '(^|\.)vk\.(com|ru)$') { return 'ВКонтакте' }
    if ($HostName -match '(^|\.)ok\.ru$') { return 'Одноклассники' }
    if ($HostName -match '(^|\.)t\.me$') { return 'Telegram' }
    if ($HostName -match '(^|\.)crimea-energy\.ru$') { return 'Ещё на сайте' }

    return $HostName
}

# Убираем ссылки из строк (они уходят в кнопки)
function Remove-UrlsFromLines {
    param(
        [string[]]$Lines
    )

    $Result = @()

    foreach ($Line in $Lines) {
        if ($Line -notmatch 'https?://') {
            $Result += $Line
            continue
        }

        $Clean = ($Line -replace 'https?://\S+', '').Trim()
        $Clean = ($Clean -replace '\s+', ' ').Trim(' ', '-', '–', '—')

        if ($Clean.Length -lt 3) { continue }
        if ($Clean -match '^[\p{P}\s]*$') { continue }
        if ($Clean.EndsWith(':')) { continue }

        $Result += $Clean
    }

    return @($Result)
}

# ============================================================
# ДАТЫ И ВРЕМЯ
# ============================================================

# Похоже ли "15 апреля" на название улицы (а не на дату)?
# Улицы вида "15 Апреля", "1 Мая", "8 Марта" очень часто встречаются в адресах отключений.
# Смотрим не на сами слова, а на то, что рядом с ними.
function Test-StreetLikeDate {
    param(
        [string]$Line,
        $Match,
        [bool]$InAddressBlock
    )

    $Before = $Line.Substring(0, $Match.Index)
    $After = $Line.Substring($Match.Index + $Match.Length)
    $MonthWord = $Match.Groups['m'].Value
    $HasYear = $Match.Groups['y'].Success

    # 1. Прямо перед числом стоит тип улицы: "ул. 15 Апреля", "пер. им. 1 Мая"
    if ($Before -match ('(?i)(?<![\p{L}\p{Nd}])' + $StreetTypeRx + '\.?\s*(?:им(?:ени|\.)?\s*)?$')) {
        return $true
    }

    # 2. Сразу после даты идёт тип улицы: "15 Апреля ул."
    if ($After -match ('(?i)^\s*[,.]?\s*' + $StreetTypeRx + '(?![\p{L}])')) {
        return $true
    }

    # 3. Месяц с большой буквы и без года: у улиц он пишется с заглавной ("1 Мая"),
    #    в обычных датах - со строчной ("1 мая 2026")
    if ((-not $HasYear) -and ($MonthWord.Length -gt 0) -and [char]::IsUpper($MonthWord[0])) {
        return $true
    }

    # Слова, которые говорят, что в строке речь именно о дате отключения
    $HasDateWords = $Line -match '(?i)дата|период|будет|состоится|отключен|планов|числа|года|(?<![\p{L}])с\s+\d|(?<![\p{L}])до\s+\d'

    # 4. Внутри списка улиц ("Улицы: ...") дата без года и без слов про отключение - это улица
    if ($InAddressBlock -and (-not $HasYear) -and (-not $HasDateWords)) {
        return $true
    }

    # 5. Раньше в строке уже были названия улиц, слов про дату нет - это продолжение списка улиц
    if (
        (-not $HasYear) -and
        (-not $HasDateWords) -and
        ($Before -match ('(?i)(?<![\p{L}\p{Nd}])' + $StreetTypeRx + '\.?\s'))
    ) {
        return $true
    }

    return $false
}

function Get-DateMentions {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }

    $Items = @()
    $InAddressBlock = $false
    $LineNumber = 0

    $P1 = '(?<![\d.])(?<d>\d{1,2})\s+(?<m>' + $MonthNames + ')(?:\s+(?<y>\d{4}))?(?!\d)'
    $P2 = '(?<![\d.])(?<d>\d{1,2})\.(?<mo>\d{2})\.(?<y>\d{4})(?!\d)'

    foreach ($RawLine in ($Text -split "`r`n|`n|`r")) {
        $LineNumber++
        $Line = ([string]$RawLine).Trim()

        if (-not $Line) { continue }

        # Список улиц начинается со строки "Улицы:" и заканчивается новым разделом
        if ($Line -match $AddressHeaderRx) {
            $InAddressBlock = $true
        }
        elseif ($Line -match $AddressBlockEndRx) {
            $InAddressBlock = $false
        }

        foreach ($Match in [regex]::Matches($Line, $P1, 'IgnoreCase')) {
            $Day = [int]$Match.Groups['d'].Value
            $Month = [array]::IndexOf($MonthList, $Match.Groups['m'].Value.ToLowerInvariant()) + 1

            if ($Day -lt 1 -or $Month -lt 1) { continue }

            $Year = 2000
            if ($Match.Groups['y'].Success) { $Year = [int]$Match.Groups['y'].Value }

            try { $null = [datetime]::new($Year, $Month, $Day) } catch { continue }

            # Название улицы, а не дата
            if (Test-StreetLikeDate -Line $Line -Match $Match -InAddressBlock $InAddressBlock) { continue }

            $Before = $Line.Substring([Math]::Max(0, $Match.Index - 45), [Math]::Min(45, $Match.Index))
            $AfterStart = $Match.Index + $Match.Length
            $After = $Line.Substring($AfterStart, [Math]::Min(45, $Line.Length - $AfterStart))
            $Context = $Before + ' ' + $After

            $Items += [pscustomobject]@{
                D = $Day
                M = $MonthList[$Month - 1]
                Y = $Match.Groups['y'].Value
                Score = [int]($Context -match '(?i)отключ|будет произвед|планов|дата|период|состоится|числа|на\s+\d')
                Index = ($LineNumber * 10000) + $Match.Index
            }
        }

        foreach ($Match in [regex]::Matches($Line, $P2)) {
            $Day = [int]$Match.Groups['d'].Value
            $Mon = [int]$Match.Groups['mo'].Value

            try { $null = [datetime]::new([int]$Match.Groups['y'].Value, $Mon, $Day) } catch { continue }

            $Items += [pscustomobject]@{
                D = $Day
                M = $MonthList[$Mon - 1]
                Y = $Match.Groups['y'].Value
                Score = 1
                Index = ($LineNumber * 10000) + $Match.Index
            }
        }
    }

    if ($Items.Count -eq 0) { return @() }

    # Сначала даты с контекстом отключения; дальше порядок появления в тексте
    $Best = @($Items | Sort-Object -Property @{Expression = 'Score'; Descending = $true}, @{Expression = 'Index'; Descending = $false})
    $Years = @($Best | Where-Object { $_.Y } | ForEach-Object { $_.Y } | Select-Object -Unique)
    $Out = @()

    foreach ($Item in $Best) {
        $Y = $Item.Y

        if ((-not $Y) -and ($Years.Count -eq 1)) {
            $Y = $Years[0]
        }

        $Value = '{0} {1}' -f $Item.D, $Item.M

        if ($Y) { $Value += ' ' + $Y }

        if ($Out -notcontains $Value) { $Out += $Value }
    }

    return @($Out | Select-Object -First 3)
}

# Время отключения: только настоящие периоды "с 09:00 до 17:00".
# Скорость ветра "15-20 м/с", даты, проценты и несуществующее время вроде 25:00 отбрасываются.
function Get-TimePeriods {
    param(
        [string]$Text
    )

    $Result = @()

    $HourMark = '(?:\s*ч(?:ас\p{L}*)?\.?)'

    $PatternA = '(?<![\p{L}\d:.,])[сc]\s*(?<h1>\d{1,2})(?:[:.](?<m1>\d{2}))?(?<hr1>' + $HourMark + ')?\s*(?:до|по|-|–|—)\s*(?<h2>\d{1,2})(?:[:.](?<m2>\d{2}))?(?<hr2>' + $HourMark + ')?(?!\d)(?![.:]\d)'
    $PatternB = '(?<![\d:.,])(?<h1>\d{1,2}):(?<m1>\d{2})\s*(?:до|по|-|–|—)\s*(?<h2>\d{1,2}):(?<m2>\d{2})(?![\d:])'

    foreach ($Pattern in @($PatternA, $PatternB)) {
        foreach ($Match in [regex]::Matches($Text, $Pattern, 'IgnoreCase')) {
            $H1 = [int]$Match.Groups['h1'].Value
            $H2 = [int]$Match.Groups['h2'].Value
            $M1 = 0
            $M2 = 0
            $HasMinutes = $false

            if ($Match.Groups['m1'].Success -and $Match.Groups['m2'].Success) {
                $HasMinutes = $true
            }

            if ($Match.Groups['m1'].Success) { $M1 = [int]$Match.Groups['m1'].Value }
            if ($Match.Groups['m2'].Success) { $M2 = [int]$Match.Groups['m2'].Value }

            # Корректное время
            if ($H1 -gt 23) { continue }
            if ($H2 -gt 24) { continue }
            if ($M1 -gt 59 -or $M2 -gt 59) { continue }
            if (($H2 -eq 24) -and ($M2 -ne 0)) { continue }
            if (($H1 -eq $H2) -and ($M1 -eq $M2)) { continue }

            # Что идёт сразу после (м/с, %, месяц и т.п.) - значит это не время
            $TailStart = $Match.Index + $Match.Length
            $Tail = $Text.Substring($TailStart, [Math]::Min(20, $Text.Length - $TailStart))

            if ($Tail -match $NotTimeTailRx) { continue }

            # "с 9 до 17" без минут принимаем только если рядом "час" или конец фразы
            if ((-not $HasMinutes) -and ($Pattern -eq $PatternA)) {
                $HasHourWord = $Match.Groups['hr1'].Success -or $Match.Groups['hr2'].Success
                $EndsPhrase = ($Tail -match '^\s*(?:[,.;:)\n]|$)')

                if ((-not $HasHourWord) -and (-not $EndsPhrase)) { continue }
            }

            $Period = 'с {0:00}:{1:00} до {2:00}:{3:00}' -f $H1, $M1, $H2, $M2

            if ($Result -notcontains $Period) {
                $Result += $Period
            }
        }
    }

    # Если полного периода нет, ищем только конец ("до 19 часов", "до 19:00")
    if ($Result.Count -eq 0) {
        $PatternC = '(?<![\p{L}\d:.,])(?:до|не\s+позднее)\s*(?<h>\d{1,2})(?:[:.](?<m>\d{2}))?(?<hr>' + $HourMark + ')?(?!\d)(?![.:]\d)'

        foreach ($Match in [regex]::Matches($Text, $PatternC, 'IgnoreCase')) {
            $HasM = $Match.Groups['m'].Success
            $HasHr = $Match.Groups['hr'].Success

            if ((-not $HasM) -and (-not $HasHr)) { continue }

            $H = [int]$Match.Groups['h'].Value
            $M = 0
            if ($HasM) { $M = [int]$Match.Groups['m'].Value }

            if ($H -gt 24 -or $M -gt 59) { continue }
            if (($H -eq 24) -and ($M -ne 0)) { continue }

            # "до 3 часов" чаще означает длительность, а не время
            if ((-not $HasM) -and ($H -lt 6)) { continue }

            $TailStart = $Match.Index + $Match.Length
            $Tail = $Text.Substring($TailStart, [Math]::Min(20, $Text.Length - $TailStart))

            if ($Tail -match $NotTimeTailRx) { continue }

            $Period = 'до {0:00}:{1:00}' -f $H, $M

            if ($Result -notcontains $Period) {
                $Result += $Period
            }
        }
    }

    # Только начало ("с 9 часов", "с 09:30")
    if ($Result.Count -eq 0) {
        $PatternD = '(?<![\p{L}\d:.,])[сc]\s*(?<h>\d{1,2})(?:[:.](?<m>\d{2}))?(?<hr>' + $HourMark + ')?(?!\d)(?![.:]\d)(?!\s*(?:до|по|-|–|—))'

        foreach ($Match in [regex]::Matches($Text, $PatternD, 'IgnoreCase')) {
            $HasM = $Match.Groups['m'].Success
            $HasHr = $Match.Groups['hr'].Success

            if ((-not $HasM) -and (-not $HasHr)) { continue }

            $H = [int]$Match.Groups['h'].Value
            $M = 0
            if ($HasM) { $M = [int]$Match.Groups['m'].Value }

            if ($H -gt 23 -or $M -gt 59) { continue }

            $TailStart = $Match.Index + $Match.Length
            $Tail = $Text.Substring($TailStart, [Math]::Min(20, $Text.Length - $TailStart))

            if ($Tail -match $NotTimeTailRx) { continue }

            $Period = 'с {0:00}:{1:00}' -f $H, $M

            if ($Result -notcontains $Period) {
                $Result += $Period
            }
        }
    }

    return @($Result)
}

# ============================================================
# СПРАВОЧНИК НАСЕЛЁННЫХ ПУНКТОВ
# ============================================================

function Get-SettlementDirectory {
    if ($null -ne $script:SettlementDirectory) {
        return @($script:SettlementDirectory)
    }

    $Path = Join-Path $ScriptDirectory 'settlements.json'

    if (-not (Test-Path -LiteralPath $Path)) {
        Write-Warning ('Не найден справочник населённых пунктов: {0}. Используется прежнее распознавание.' -f $Path)
        $script:SettlementDirectory = @()
        return @()
    }

    try {
        $Data = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
        $script:SettlementDirectory = @($Data.settlements)
        Write-Host ('Settlement directory loaded: {0}' -f @($script:SettlementDirectory).Count)
        return @($script:SettlementDirectory)
    }
    catch {
        Write-Warning ('Не удалось прочитать settlements.json: {0}. Используется прежнее распознавание.' -f $_.Exception.Message)
        $script:SettlementDirectory = @()
        return @()
    }
}

function Get-DirectoryPlaceMentions {
    param(
        [string]$Source,
        [string[]]$Lines
    )

    $Items = @()
    $Directory = @(Get-SettlementDirectory)

    foreach ($Entry in $Directory) {
        $Aliases = @($Entry.name) + @($Entry.aliases)
        $Aliases = @($Aliases | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Sort-Object Length -Descending -Unique)
        $Matched = $false

        foreach ($Alias in $Aliases) {
            # Быстрая проверка: если названия в тексте нет вообще - дальше не разбираем
            if ($Source.IndexOf([string]$Alias, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) {
                continue
            }

            $Escaped = [regex]::Escape([string]$Alias)
            $Pattern = '(?<![\p{L}\p{Nd}])' + $Escaped + '(?![\p{L}\p{Nd}])'

            foreach ($Found in [regex]::Matches($Source, $Pattern, 'IgnoreCase')) {
                $Start = [Math]::Max(0, $Found.Index - 35)
                $Length = [Math]::Min(100, $Source.Length - $Start)
                $Context = $Source.Substring($Start, $Length)

                # Без типа населённого пункта принимаем совпадение, если оно похоже
                # на заголовок адресного блока: «Мирное — ул. ...», «Мирное: ул. ...».
                $Explicit = $Context -match ('(?i)(?:\bс\.?\s*|\bсело\s+|\bпос(?:ёлок|елок)?\s+|\bпгт\.?\s*)' + $Escaped)
                $AddressBlock = $Context -match ('(?i)' + $Escaped + '\s*(?:[-–—:,]|\r?\n)\s*(?:ул\.?|улиц|пер\.?|переул|просп|шоссе|дом|д\.)')
                $LineStart = $Context -match ('(?im)(?:^|\r?\n)\s*' + $Escaped + '\s*(?:$|[,;:.])')

                if (-not ($Explicit -or $AddressBlock -or $LineStart)) {
                    continue
                }

                $Matched = $true
                break
            }

            if ($Matched) { break }
        }

        if (-not $Matched) { continue }

        $Prefix = ''

        switch ([string]$Entry.kind) {
            'city' { $Prefix = 'г.' }
            'urban_settlement' { $Prefix = 'пгт' }
            'settlement' { $Prefix = 'пос.' }
            'village' { $Prefix = 'с.' }
        }

        $DisplayName = [string]$Entry.name
        $PlaceText = $DisplayName

        if ($Prefix) {
            $PlaceText = '{0} {1}' -f $Prefix, $DisplayName
        }

        $Items += [pscustomobject]@{
            Prio = 1
            Text = $PlaceText
            Name = $DisplayName
            Admin = [string]$Entry.admin
        }

        # Административную принадлежность добавляем только если она однозначно
        # указана у конкретной записи справочника.
        if (-not [string]::IsNullOrWhiteSpace([string]$Entry.admin)) {
            $AdminText = [string]$Entry.admin

            if ($AdminText -notmatch '(?i)район|округ') {
                $AdminText += ' район'
            }

            $Items += [pscustomobject]@{
                Prio = 2
                Text = $AdminText
                Name = $AdminText
                Admin = ''
            }
        }
    }

    return @($Items)
}

# ============================================================
# ВАЖНОЕ ДЛЯ ШАПКИ: МЕСТО, ПРИЧИНА, ТЕЛЕФОНЫ, ДАТА
# ============================================================

# Места: "в селе Веселое", "городского округа Судак", "Белогорском районе", списки "г. Симферополь"
function Get-PlaceMentions {
    param(
        [string]$Title,
        [string]$Text,
        [string[]]$Lines
    )

    $Source = $Title + "`n" + $Text
    # Пробелы только внутри строки: название не должно захватывать слово со следующей строки
    $Name = '\p{Lu}[\p{L}\-]{2,}(?:[ \t]+\p{Lu}[\p{L}\-]{2,})?'
    $Items = @()

    $Kinds = @{
        'селе' = 'с.'; 'селах' = 'с.'
        'городе' = 'г.'; 'городах' = 'г.'
        'пгт' = 'пгт'
        'посёлке' = 'пос.'; 'поселке' = 'пос.'
        'микрорайоне' = 'мкр.'
    }

    # Ключевые слова ищем без учёта регистра, а названия - только с заглавной буквы
    $P1 = '(?<![\p{L}])(?i:(?:в|во|на)\s+(?<k>селе|селах|городе|городах|пгт|посёлке|поселке|микрорайоне))[ \t]+(?<n>' + $Name + ')'

    foreach ($Match in [regex]::Matches($Source, $P1)) {
        $Items += [pscustomobject]@{
            Prio = 1
            Text = ('{0} {1}' -f $Kinds[$Match.Groups['k'].Value.ToLowerInvariant()], (ConvertTo-NameCase -Text $Match.Groups['n'].Value))
            Name = (ConvertTo-NameCase -Text $Match.Groups['n'].Value)
        }
    }

    $P2 = '(?<![\p{L}/])(?<k>(?i:с\.|г\.|пгт\.?|пос\.))[ \t]*(?<n>' + $Name + ')'

    foreach ($Match in [regex]::Matches($Source, $P2)) {
        $K = $Match.Groups['k'].Value.ToLowerInvariant().TrimEnd('.')

        if ($K -ne 'пгт') {
            $K = $K + '.'
        }

        $Items += [pscustomobject]@{
            Prio = 1
            Text = ('{0} {1}' -f $K, (ConvertTo-NameCase -Text $Match.Groups['n'].Value))
            Name = (ConvertTo-NameCase -Text $Match.Groups['n'].Value)
        }
    }

    $P3 = '(?i:(?:городск\p{L}+|муниципальн\p{L}+)\s+округ\p{L}*)[ \t]+(?<n>' + $Name + ')'

    foreach ($Match in [regex]::Matches($Source, $P3)) {
        $Items += [pscustomobject]@{
            Prio = 3
            Text = ('г.о. {0}' -f (ConvertTo-NameCase -Text $Match.Groups['n'].Value))
            Name = (ConvertTo-NameCase -Text $Match.Groups['n'].Value)
        }
    }

    foreach ($Match in [regex]::Matches($Source, '(?<n>\p{Lu}[\p{L}\-]+)\s+район(?:е|а|ом|ы|ов)?(?![\p{L}])')) {
        $Adj = (ConvertTo-NameCase -Text $Match.Groups['n'].Value)
        $Adj = $Adj -replace 'ск(?:ом|ого|ому|им|ие|их)$', 'ский'
        $Adj = $Adj -replace 'цк(?:ом|ого|ому|им|ие|их)$', 'цкий'

        $Items += [pscustomobject]@{
            Prio = 2
            Text = ('{0} район' -f $Adj)
            Name = $Adj
        }
    }

    # Справочник: позволяет находить населённые пункты без слов «село», «город» и т.п.
    $Items += @(Get-DirectoryPlaceMentions -Source $Source -Lines $Lines)

    # Списки территорий в тексте
    $AreaLines = @($Lines | Where-Object { (Test-AreaLine -Line $_) -and ($_ -notmatch 'район|округ') })

    foreach ($Line in $AreaLines) {
        $Clean = $Line.Trim(' ', ',', ':', ';', '.')

        $Items += [pscustomobject]@{
            Prio = 2
            Text = $Clean
            Name = $Clean
        }
    }

    # Сначала населённые пункты, потом районы, потом округа; дубли убираем
    $Out = @()
    $SeenKeys = @()
    $SettlementNames = @(
        $Items | Where-Object { $_.Prio -eq 1 } |
        ForEach-Object { Get-NormalizedKey -Text $_.Name }
    )

    foreach ($Item in ($Items | Sort-Object Prio -Stable)) {
        $Key = Get-NormalizedKey -Text $Item.Text
        $NameKey = Get-NormalizedKey -Text $Item.Name

        if ($SeenKeys -contains $Key) { continue }

        # "г.о. Судак" не нужен, если уже есть "г. Судак"
        if (($Item.Prio -eq 3) -and ($SettlementNames -contains $NameKey)) { continue }

        $SeenKeys += $Key
        $Out += $Item.Text
    }

    if ($Out.Count -gt 4) {
        $More = $Out.Count - 3
        $Out = @($Out | Select-Object -First 3)
        $Out += ('и ещё {0}' -f $More)
    }

    return ($Out -join ', ')
}

function Get-Reason {
    param(
        [string]$Text
    )

    $L = $Text.ToLowerInvariant()

    if ($L -match 'неотложн') { return 'неотложные работы' }
    if ($L -match 'аварийн\p{L}*\s+(?:работ|ремонт|отключ)') { return 'аварийные работы' }
    if ($L -match 'плановы\p{L}*\s+(?:работ|ремонт|отключ)') { return 'плановые работы' }
    if ($L -match '(?<!\p{L})ремонт') { return 'ремонтные работы' }
    if ($L -match 'погодн|ветер|ветра|шторм|ураган|гололед|гололёд|снегопад|ливн') { return 'непогода' }

    return ''
}

function Get-Phones {
    param(
        [string]$Text
    )

    $Result = @()

    foreach ($Match in [regex]::Matches($Text, '(?<!\d)(?:8|0)\s?800[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}(?!\d)')) {
        $Phone = ($Match.Value -replace '\s+', ' ').Trim()

        if ($Result -notcontains $Phone) {
            $Result += $Phone
        }
    }

    return @($Result | Select-Object -First 2)
}

# "23 ноября 2026" -> "23 ноября 2026 (понедельник)"; сегодня/завтра подписываем словами
function Format-DateLabel {
    param(
        [string]$DateText
    )

    $Today = [DateTimeOffset]::UtcNow.ToOffset([TimeSpan]::FromHours(3)).Date
    $ShortDays = @('вс', 'пн', 'вт', 'ср', 'чт', 'пт', 'сб')

    $Entries = @()

    foreach ($Item in ($DateText -split ',\s*')) {
        $Item = $Item.Trim()

        if (-not $Item) { continue }

        $Match = [regex]::Match($Item, '^(\d{1,2})\s+(' + $MonthNames + ')(?:\s+(\d{4}))?$')

        if ($Match.Success) {
            $Entries += [pscustomobject]@{
                Raw = $Item
                Day = [int]$Match.Groups[1].Value
                Month = $Match.Groups[2].Value
                Year = $Match.Groups[3].Value
            }
        }
        else {
            $Entries += [pscustomobject]@{ Raw = $Item; Day = 0; Month = ''; Year = '' }
        }
    }

    # Группируем даты одного месяца и года: "23 ноября, 24 ноября" -> "23–24 ноября"
    $Groups = [ordered]@{}

    foreach ($Entry in $Entries) {
        if ($Entry.Day -eq 0) {
            $Groups['raw:' + $Entry.Raw] = @($Entry)
            continue
        }

        $Key = $Entry.Month + '|' + $Entry.Year

        if (-not $Groups.Contains($Key)) {
            $Groups[$Key] = @()
        }

        $Groups[$Key] += $Entry
    }

    $Lines = @()

    foreach ($Key in $Groups.Keys) {
        $Group = @($Groups[$Key])

        if ($Group[0].Day -eq 0) {
            $Lines += $Group[0].Raw
            continue
        }

        $Month = $Group[0].Month
        $Year = $Group[0].Year
        $Days = @($Group | ForEach-Object { $_.Day } | Sort-Object -Unique)

        # Подряд идущие дни склеиваем в диапазон
        $Runs = @()
        $Start = $Days[0]
        $Prev = $Days[0]

        for ($i = 1; $i -le $Days.Count; $i++) {
            $Current = $null
            if ($i -lt $Days.Count) { $Current = $Days[$i] }

            if (($null -ne $Current) -and ($Current -eq ($Prev + 1))) {
                $Prev = $Current
                continue
            }

            if ($Start -eq $Prev) {
                $Runs += [string]$Start
            }
            else {
                $Runs += ('{0}–{1}' -f $Start, $Prev)
            }

            if ($null -ne $Current) {
                $Start = $Current
                $Prev = $Current
            }
        }

        if ($Runs.Count -gt 1) {
            $DaysText = (($Runs | Select-Object -SkipLast 1) -join ', ') + ' и ' + $Runs[-1]
        }
        else {
            $DaysText = $Runs[0]
        }

        $Text = '{0} {1}' -f $DaysText, $Month

        if ($Year) {
            $Text += ' ' + $Year

            # День недели (и "сегодня/завтра" для одной даты)
            $MonthNumber = [array]::IndexOf($MonthList, $Month) + 1
            $Weekdays = @()
            $Relative = ''

            foreach ($Day in $Days) {
                try {
                    $Date = [datetime]::new([int]$Year, $MonthNumber, [int]$Day)

                    if ($Days.Count -eq 1) {
                        $Weekdays += $DayNames[[int]$Date.DayOfWeek]

                        $Diff = ($Date.Date - $Today).Days

                        if ($Diff -eq 0) { $Relative = 'сегодня, ' }
                        elseif ($Diff -eq 1) { $Relative = 'завтра, ' }
                        elseif ($Diff -eq -1) { $Relative = 'вчера, ' }
                    }
                    else {
                        $Weekdays += $ShortDays[[int]$Date.DayOfWeek]
                    }
                }
                catch {
                    # несуществующая дата - день недели не пишем
                }
            }

            if ($Weekdays.Count -gt 0) {
                $Text += ' ({0}{1})' -f $Relative, ($Weekdays -join ', ')
            }
        }

        $Lines += $Text
    }

    return @($Lines)
}

# ============================================================
# ТИП ПУБЛИКАЦИИ
# ============================================================

function Get-ArticleType {
    param(
        [string]$Title,
        [string]$Text,
        [string[]]$TimePeriods,
        [string[]]$Lines
    )

    $TitleLower = $Title.ToLowerInvariant()
    $BodyLower = $Text.ToLowerInvariant()

    # 1. По заголовку: он самый надёжный
    if ($TitleLower -match $OutageTitleRx) { return 'outage' }
    if ($TitleLower -match $WarningTitleRx) { return 'warning' }

    # 2. По тексту: считаем баллы
    $OutageScore = 0

    foreach ($Pattern in $OutageBodyPatterns) {
        if ($BodyLower -match $Pattern) { $OutageScore++ }
    }

    if (@($TimePeriods).Count -gt 0) { $OutageScore += 3 }

    $AreaCount = @($Lines | Where-Object { Test-AreaLine -Line $_ }).Count

    if ($AreaCount -ge 2) { $OutageScore++ }

    $WarningScore = 0

    foreach ($Pattern in $WarningBodyPatterns) {
        if ($BodyLower -match $Pattern) { $WarningScore++ }
    }

    if (($OutageScore -ge 3) -and ($OutageScore -ge $WarningScore)) { return 'outage' }
    if ($WarningScore -ge 2) { return 'warning' }

    return 'news'
}

function Test-AreaLine {
    param(
        [string]$Line
    )

    if ($Line.Length -gt 90) {
        return $false
    }

    # Строка со временем - это уже описание, а не название территории
    if ($Line -match '\d{1,2}[:.]\d{2}') {
        return $false
    }

    if ($Line -match '^(?:г\.|г\s|город\s|с\.|пгт\.?|пос\.|посёлок|поселок)\s*\p{Lu}') {
        return $true
    }

    if ($Line -match '(?:район\p{L}*|округ\p{L}*)\s*[,;:.]?$') {
        return $true
    }

    return $false
}

# ============================================================
# СТАТЬЯ
# ============================================================

function Get-Article {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Url,
        [string]$FallbackTitle
    )

    $Html = Get-PageWithRetry -Url $Url

    if (-not $Html) {
        return $null
    }

    $BodyHtml = Get-ArticleBodyHtml -Html $Html
    $RawLines = @(Get-BodyLines -BodyHtml $BodyHtml -Title '')
    $Title = Get-ArticleTitle -Html $Html -FallbackTitle $FallbackTitle -BodyLines $RawLines

    # Повторно собираем строки уже зная заголовок (чтобы убрать его дубль в начале текста)
    $RawLines = @(Get-BodyLines -BodyHtml $BodyHtml -Title $Title)

    $PlainText = ($RawLines -join "`n")
    $Links = @(Get-ExtraLinks -BodyHtml $BodyHtml -PlainText $PlainText -ArticleUrl $Url)

    $Lines = @(Remove-UrlsFromLines -Lines $RawLines | Select-Object -First $MaxStoredLines)
    $Text = ($Lines -join "`n")

    $TimePeriods = @(Get-TimePeriods -Text $Text)
    $Dates = @(Get-DateMentions -Text ($Title + "`n" + $Text))
    $Type = Get-ArticleType -Title $Title -Text ($Title + "`n" + $Text) -TimePeriods $TimePeriods -Lines $Lines

    $TimeNote = ''
    if ($Text -match '(?i)ориентировочн|примерн|предположительн') {
        $TimeNote = 'ориентировочно'
    }

    $Place = Get-PlaceMentions -Title $Title -Text $Text -Lines $Lines
    $Reason = Get-Reason -Text ($Title + "`n" + $Text)
    $Phones = @(Get-Phones -Text $Text)

    $HashSource = (Get-NormalizedKey -Text $Title) + '|' +
        (($Lines | ForEach-Object { Get-NormalizedKey -Text $_ }) -join '|')

    return [pscustomobject]@{
        Url = $Url
        Title = $Title
        Type = $Type
        Date = ($Dates -join ', ')
        Time = ($TimePeriods -join ', ')
        TimeNote = $TimeNote
        Place = $Place
        Reason = $Reason
        Phones = $Phones
        Lines = $Lines
        Links = $Links
        Hash = (Get-Sha256 -Text $HashSource)
    }
}

# ============================================================
# TELEGRAM: ОТПРАВКА
# ============================================================

function ConvertTo-TgHtml {
    param(
        [string]$Text
    )

    # Telegram требует экранировать только эти три символа
    return $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
}

function Invoke-Telegram {
    param(
        [string]$Method,
        $Payload,
        $Config
    )

    $Token = [string]$Config.telegram_bot_token

    if ([string]::IsNullOrWhiteSpace($Token)) {
        throw 'telegram_bot_token не указан.'
    }

    $Json = $Payload | ConvertTo-Json -Compress -Depth 10

    $Uri = 'https://api.telegram.org/bot{0}/{1}' -f $Token, $Method

    for ($Try = 1; $Try -le 3; $Try++) {
        try {
            return Invoke-RestMethod `
                -Method Post `
                -Uri $Uri `
                -ContentType 'application/json; charset=utf-8' `
                -Body $Json `
                -TimeoutSec 60 `
                -ErrorAction Stop
        }
        catch {
            $Details = [string]$_.ErrorDetails.Message

            # Telegram просит притормозить
            if (($Details -match '"error_code":429') -and ($Try -lt 3)) {
                $Wait = 5

                if ($Details -match '"retry_after":(\d+)') {
                    $Wait = [int]$Matches[1] + 1
                }

                Write-Warning ('Telegram: лимит, ждём {0} сек.' -f $Wait)
                Start-Sleep -Seconds $Wait
                continue
            }

            throw
        }
    }
}

# ============================================================
# ЛИЧНЫЕ ПРОФИЛИ: ТЕРРИТОРИИ И УЛИЦЫ
# ============================================================

# Основа слова для поиска в склонённом виде:
# "Симферопольский" найдёт "Симферопольском", "Киевская" найдёт "Киевской".
function Get-WordStemPattern {
    param(
        [string]$Word
    )

    $W = $Word.Trim()
    $Suffix = 2

    if ($W.Length -ge 8) {
        $Stem = $W.Substring(0, $W.Length - 2)
        $Suffix = 4
    }
    elseif ($W.Length -ge 6) {
        $Stem = $W.Substring(0, $W.Length - 1)
    }
    else {
        $Stem = $W
    }

    return ('(?<![\p{L}\p{Nd}])' + [regex]::Escape($Stem) + '\p{L}{0,' + $Suffix + '}(?![\p{L}\p{Nd}])')
}

# Формы слова для названия территории (с падежами), но БЕЗ форм названий улиц.
# "Симферополь" найдёт "Симферополя", "в Симферополе", но НЕ "ул. Симферопольская".
function Get-AreaWordPattern {
    param(
        [string]$Word
    )

    $W = $Word.Trim()
    $L = $W.ToLowerInvariant()
    $Start = '(?<![\p{L}\p{Nd}])'
    $End = '(?![\p{L}\p{Nd}])'

    # Мирное, Веселое: Мирного, Мирном (но не улица "Мирная")
    if (($L.Length -ge 5) -and ($L -match '(?:ое|ее)$')) {
        $Base = $W.Substring(0, $W.Length - 2)
        return ($Start + [regex]::Escape($Base) + '(?:ое|ее|ого|его|ом|ем|ому|ему|ым|им)' + $End)
    }

    # Симферопольский, Новый: мужской род (район, округ)
    if (($L.Length -ge 6) -and ($L -match '(?:ий|ый|ой)$')) {
        $Base = $W.Substring(0, $W.Length - 2)
        return ($Start + [regex]::Escape($Base) + '(?:ий|ый|ой|ого|его|ом|ем|ому|ему|им|ым|ие|ые|их|ых|ими|ыми)' + $End)
    }

    # Красная (Поляна): женский род
    if (($L.Length -ge 5) -and ($L -match '(?:ая|яя)$')) {
        $Base = $W.Substring(0, $W.Length - 2)
        return ($Start + [regex]::Escape($Base) + '(?:ая|яя|ой|ей|ую|юю|ою|ею)' + $End)
    }

    # Обычное название: Симферополь, Джанкой, Судак, Алушта, Саки
    $Base = $W

    if (($L.Length -ge 4) -and ($L -match '[аяоеиыьй]$')) {
        $Base = $W.Substring(0, $W.Length - 1)
    }

    return ($Start + [regex]::Escape($Base) + '(?:[аяеиоуюыьй]|ом|ем|ой|ей|ою|ею|ам|ям)?' + $End)
}

# Прилагательное от названия: Симферополь -> Симферопольский (для "Симферопольский район")
function Get-DerivedAdjectivePattern {
    param(
        [string]$Word
    )

    $W = $Word.Trim()

    if ($W.Length -lt 4) { return '' }
    if ($W -match '(?i)(?:ое|ее|ий|ый|ой|ая|яя)$') { return '' }

    $Endings = '(?:ий|ого|ом|ому|им|ие|их|ими)'
    $Bases = @($W + 'ск')

    if ($W -match '(?i)ск$') { $Bases += $W }
    if ($W -match '(?i)[аяоеиыю]$') { $Bases += ($W.Substring(0, $W.Length - 1) + 'ск') }

    $Alts = @($Bases | Select-Object -Unique | ForEach-Object { [regex]::Escape($_) + $Endings })

    return ('(?<![\p{L}\p{Nd}])(?:' + ($Alts -join '|') + ')(?![\p{L}\p{Nd}])')
}

# Из названия территории из профиля делаем набор шаблонов поиска
function Get-AreaPatterns {
    param(
        [string]$Area
    )

    if ($null -eq $script:AreaPatternCache) {
        $script:AreaPatternCache = @{}
    }

    if ($script:AreaPatternCache.ContainsKey($Area)) {
        return @($script:AreaPatternCache[$Area])
    }

    $Patterns = @()
    $District = ''
    $NameTokens = @()

    foreach ($Token in @($Area -split '[\s,.\-–—]+' | Where-Object { $_.Length -ge 2 })) {
        $Lower = $Token.ToLowerInvariant()

        if ($Lower -match '^район') { $District = 'район' }
        elseif ($Lower -match '^округ') { $District = 'округ' }
        elseif ($AreaStopWords -contains $Lower) { continue }
        else { $NameTokens += $Token }
    }

    if ($NameTokens.Count -gt 0) {
        $NameRx = (@($NameTokens | ForEach-Object { Get-AreaWordPattern -Word $_ }) -join '[ \t.\-–—]+')
        $DerivedRx = ''

        if ($NameTokens.Count -eq 1) {
            $DerivedRx = Get-DerivedAdjectivePattern -Word $NameTokens[0]
        }

        if ($District) {
            # "Симферопольский район", "городской округ Судак": название рядом со словом район/округ
            $Alt = $NameRx

            if ($DerivedRx) {
                $Alt = '(?:' + $NameRx + '|' + $DerivedRx + ')'
            }

            # "Судакский городской округ" = "городской округ Судак"
            if (($District -eq 'округ') -and ($NameTokens.Count -eq 1) -and ($NameTokens[0] -match '(?i)(?:ский|цкий)$') -and ($NameTokens[0].Length -ge 7)) {
                $NounBase = $NameTokens[0].Substring(0, $NameTokens[0].Length - 4)
                $Alt = '(?:' + $Alt + '|' + (Get-AreaWordPattern -Word $NounBase) + ')'
            }

            $Patterns += ($Alt + '(?:[ \t]+\p{L}+){0,2}[ \t]+' + $District + '\p{L}{0,3}(?![\p{L}\p{Nd}])')
            $Patterns += ('(?<![\p{L}\p{Nd}])' + $District + '\p{L}{0,3}[ \t]+(?:\p{L}+[ \t]+){0,2}' + $Alt)
        }
        else {
            $Patterns += $NameRx

            # Кто выбрал "Симферополь", получает и "Симферопольский район" (как и раньше), но не улицу "Симферопольская"
            if ($DerivedRx) {
                $Patterns += ($DerivedRx + '(?:[ \t]+\p{L}+)?[ \t]+(?:район|округ)\p{L}{0,3}(?![\p{L}\p{Nd}])')
            }
        }
    }

    $script:AreaPatternCache[$Area] = $Patterns

    return @($Patterns)
}

# Упоминается ли территория профиля в тексте.
# Название ищется как отдельное слово (с падежами) или рядом со словом "район"/"округ".
# Названия улиц ("Симферопольская", "Бахчисарайская") территорией не считаются.
function Test-AreaMatch {
    param(
        [string]$Area,
        [string]$Source,
        [string]$NormSource
    )

    $Clean = $Area.Trim()

    if (-not $Clean) {
        return $false
    }

    foreach ($Pattern in @(Get-AreaPatterns -Area $Clean)) {
        if ([regex]::IsMatch($Source, $Pattern, 'IgnoreCase')) {
            return $true
        }
    }

    return $false
}

# Улица профиля ищется в строках с адресами (там есть "ул.", "пер." и т.п. или это список после "Улицы:").
# Строка с обычной датой ("15 апреля будет отключено...") улицей не считается.
function Test-StreetMatch {
    param(
        [string]$Settlement,
        [string]$StreetName,
        [string[]]$Lines,
        [string]$Source,
        [string]$NormSource
    )

    $Name = $StreetName.Trim()

    if (($Name.Length -lt 2) -or ($Settlement.Trim().Length -lt 3)) {
        return $false
    }

    # Населённый пункт должен упоминаться в публикации
    if (-not (Test-AreaMatch -Area $Settlement -Source $Source -NormSource $NormSource)) {
        return $false
    }

    $Patterns = @()

    if ($Name -match '\d') {
        # "15 Апреля", "50 лет Октября": ищем фразу целиком
        $Patterns += ('(?<![\p{L}\p{Nd}])' + ([regex]::Escape($Name) -replace '\\ ', '\s+') + '(?![\p{L}\p{Nd}])')
    }
    else {
        foreach ($Word in @($Name -split '[\s,.\-–—]+' | Where-Object { $_.Length -ge 3 })) {
            $Patterns += (Get-WordStemPattern -Word $Word)
        }
    }

    if ($Patterns.Count -eq 0) {
        return $false
    }

    $InAddress = $false

    foreach ($Line in $Lines) {
        if ($Line -match $AddressHeaderRx) {
            $InAddress = $true
        }
        elseif ($Line -match $AddressBlockEndRx) {
            $InAddress = $false
        }

        $HasStreetWord = $Line -match ('(?i)(?<![\p{L}\p{Nd}])' + $StreetTypeRx + '(?![\p{L}])')

        if ((-not $InAddress) -and (-not $HasStreetWord)) {
            continue
        }

        $All = $true

        foreach ($Pattern in $Patterns) {
            if (-not [regex]::IsMatch($Line, $Pattern, 'IgnoreCase')) {
                $All = $false
                break
            }
        }

        if ($All) {
            return $true
        }
    }

    return $false
}

function Get-ProfileMatch {
    param(
        $Article,
        $Profile
    )

    $Result = [pscustomobject]@{ Match = $false; Addresses = @() }

    if ($null -eq $Profile) {
        return $Result
    }

    $Lines = @($Article.Lines | ForEach-Object { [string]$_ })
    $Source = ([string]$Article.Title + "`n" + ($Lines -join "`n"))
    $NormSource = Get-NormalizedKey -Text $Source
    $Matched = @()

    foreach ($Area in @($Profile.areas)) {
        if (Test-AreaMatch -Area ([string]$Area) -Source $Source -NormSource $NormSource) {
            $Matched += [string]$Area
        }
    }

    foreach ($Street in @($Profile.streets)) {
        $Settlement = [string]$Street.settlement
        $StreetName = [string]$Street.name

        if (Test-StreetMatch -Settlement $Settlement -StreetName $StreetName -Lines $Lines -Source $Source -NormSource $NormSource) {
            $Matched += ('{0}, ул. {1}' -f $Settlement, $StreetName)
        }
    }

    $Result.Addresses = @($Matched | Select-Object -Unique)
    $Result.Match = ($Result.Addresses.Count -gt 0)

    return $Result
}

function Get-ProfileForChat {
    param($State, [long]$ChatId)

    $Key = [string]$ChatId

    if ($null -eq $State.user_profiles.PSObject.Properties[$Key]) {
        return $null
    }

    return $State.user_profiles.$Key
}

function Set-ProfileValue {
    param($Profiles, [string]$Key, $Value)

    if ($null -eq $Profiles.PSObject.Properties[$Key]) {
        $Profiles | Add-Member -NotePropertyName $Key -NotePropertyValue $Value
    }
    else {
        $Profiles.$Key = $Value
    }
}

function Send-HelpMessage {
    param([long]$ChatId, $Config)

    $Help = @'
Команды личных настроек:
/start — включить личный профиль
/profile — показать настройки
/addarea Симферопольский район — добавить территорию
/delarea Симферопольский район — удалить территорию
/addstreet Симферополь|Киевская — добавить улицу
/delstreet Симферополь|Киевская — удалить улицу

Настройки канала (сначала привязать канал):
/setchannel -1001234567890
/channelprofile
/channeladdarea Мирное
/channeldelarea Мирное
/channeladdstreet Мирное|Центральная
/channeldelstreet Мирное|Центральная

Район или населённый пункт включает все адреса на этой территории.
Улица выбирается вместе с населённым пунктом.
'@

    Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text=$Help} -Config $Config | Out-Null
}

function Receive-Subscribers {
    param($Config, $State)

    try {
        $Response = Invoke-Telegram -Method 'getUpdates' -Payload @{
            offset = [long]$State.telegram_update_offset
            timeout = 0
            allowed_updates = @('message','my_chat_member')
        } -Config $Config

        foreach ($Update in @($Response.result)) {
            $State.telegram_update_offset = [long]$Update.update_id + 1
            if (-not $Update.message) { continue }

            $Message = $Update.message
            $ChatId = [long]$Message.chat.id
            $UserId = [long]$Message.from.id
            $Text = ([string]$Message.text).Trim()
            if ($Message.chat.type -ne 'private' -or [string]::IsNullOrWhiteSpace($Text)) { continue }

            $Key = [string]$ChatId
            $Profile = Get-ProfileForChat -State $State -ChatId $ChatId
            if ($null -eq $Profile) {
                $Profile = [pscustomobject]@{ areas=@(); streets=@() }
                Set-ProfileValue -Profiles $State.user_profiles -Key $Key -Value $Profile
            }

            if ($Text -match '^/start(?:@\w+)?(?:\s|$)') {
                if ($State.subscribers -notcontains $ChatId) { $State.subscribers += $ChatId }
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text='Личный профиль создан. По умолчанию ничего не отправляю, пока ты не выберешь территории. Команда /help — список настроек.'} -Config $Config | Out-Null
                continue
            }
            if ($Text -match '^/help(?:@\w+)?$') { Send-HelpMessage -ChatId $ChatId -Config $Config; continue }
            if ($Text -match '^/stop(?:@\w+)?$') {
                $State.subscribers = @($State.subscribers | Where-Object { [long]$_ -ne $ChatId })
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text='Личные уведомления отключены.'} -Config $Config | Out-Null
                continue
            }

            if ($Text -match '^/profile$') {
                $Areas = @($Profile.areas) -join ', '
                $Streets = @($Profile.streets | ForEach-Object { '{0}: {1}' -f $_.settlement,$_.name }) -join "`n"
                $Out = "Твой профиль:`nТерритории: $Areas`nУлицы:`n$Streets"
                if (-not $Areas -and -not $Streets) { $Out += "`nПока ничего не выбрано." }
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text=$Out} -Config $Config | Out-Null
                continue
            }

            if ($Text -match '^/(addarea|delarea)\s+(.+)$') {
                $Cmd=$Matches[1]; $Value=$Matches[2].Trim()
                if ($Cmd -eq 'addarea' -and @($Profile.areas) -notcontains $Value) { $Profile.areas=@(@($Profile.areas)+$Value) }
                if ($Cmd -eq 'delarea') { $Profile.areas=@($Profile.areas | Where-Object { $_ -ne $Value }) }
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text="Личный профиль обновлён. Территории: $(@($Profile.areas) -join ', ')"} -Config $Config | Out-Null
                continue
            }
            if ($Text -match '^/(addstreet|delstreet)\s+([^|]+)\|(.+)$') {
                $Cmd=$Matches[1]; $Settlement=$Matches[2].Trim(); $StreetName=$Matches[3].Trim()
                $Existing=@($Profile.streets | Where-Object { $_.settlement -eq $Settlement -and $_.name -eq $StreetName })
                if ($Cmd -eq 'addstreet' -and $Existing.Count -eq 0) {
                    $Profile.streets=@(@($Profile.streets)+@([pscustomobject]@{settlement=$Settlement;name=$StreetName}))
                }
                if ($Cmd -eq 'delstreet') {
                    $Profile.streets=@($Profile.streets | Where-Object { -not ($_.settlement -eq $Settlement -and $_.name -eq $StreetName) })
                }
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text='Список улиц обновлён.'} -Config $Config | Out-Null
                continue
            }

            if ($Text -match '^/setchannel\s+(\S+)$') {
                $Target=$Matches[1]
                try {
                    $ChatInfo=Invoke-Telegram -Method 'getChat' -Payload @{chat_id=$Target} -Config $Config
                    $ChannelId=[string]$ChatInfo.result.id
                    $Member=Invoke-Telegram -Method 'getChatMember' -Payload @{chat_id=$ChannelId;user_id=$UserId} -Config $Config
                    if ($Member.result.status -notin @('administrator','creator')) { throw 'Пользователь не является администратором канала.' }
                    $State.channel_id=$ChannelId
                    $State.channel_admin_id=[string]$UserId
                    if ($null -eq $State.channel_profiles.PSObject.Properties[$ChannelId]) {
                        Set-ProfileValue -Profiles $State.channel_profiles -Key $ChannelId -Value ([pscustomobject]@{areas=@();streets=@()})
                    }
                    Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text="Канал $ChannelId привязан. Настраивай его отдельно командами /channeladdarea и /channeladdstreet."} -Config $Config | Out-Null
                } catch {
                    Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text="Не удалось привязать канал: $($_.Exception.Message)"} -Config $Config | Out-Null
                }
                continue
            }

            if ($Text -match '^/channelprofile$') {
                if ([string]$State.channel_admin_id -ne [string]$UserId) {
                    Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text='Нет прав администратора для настройки канала.'} -Config $Config | Out-Null
                    continue
                }
                $ChannelId=[string]$State.channel_id
                if (-not $ChannelId) { $Out='Канал ещё не привязан. Используй /setchannel ID_КАНАЛА.' }
                else {
                    $CP=$State.channel_profiles.$ChannelId
                    $Out="Профиль канала $ChannelId`nТерритории: $(@($CP.areas) -join ', ')`nУлицы: $(@($CP.streets | ForEach-Object { "$($_.settlement): $($_.name)" }) -join ', ')"
                }
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text=$Out} -Config $Config | Out-Null
                continue
            }

            if ($Text -match '^/(channeladdarea|channeldelarea)\s+(.+)$') {
                if ([string]$State.channel_admin_id -ne [string]$UserId) {
                    Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text='Нет прав администратора для настройки канала.'} -Config $Config | Out-Null
                    continue
                }
                $ChannelId=[string]$State.channel_id
                if (-not $ChannelId) { $Out='Сначала привяжи канал: /setchannel ID_КАНАЛА.' }
                else {
                    $CP=$State.channel_profiles.$ChannelId; $Cmd=$Matches[1]; $Value=$Matches[2].Trim()
                    if ($Cmd -eq 'channeladdarea' -and @($CP.areas) -notcontains $Value) { $CP.areas=@(@($CP.areas)+$Value) }
                    if ($Cmd -eq 'channeldelarea') { $CP.areas=@($CP.areas | Where-Object { $_ -ne $Value }) }
                    $Out='Настройки территории канала обновлены.'
                }
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text=$Out} -Config $Config | Out-Null
                continue
            }
            if ($Text -match '^/(channeladdstreet|channeldelstreet)\s+([^|]+)\|(.+)$') {
                if ([string]$State.channel_admin_id -ne [string]$UserId) {
                    Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text='Нет прав администратора для настройки канала.'} -Config $Config | Out-Null
                    continue
                }
                $ChannelId=[string]$State.channel_id
                if (-not $ChannelId) { $Out='Сначала привяжи канал: /setchannel ID_КАНАЛА.' }
                else {
                    $CP=$State.channel_profiles.$ChannelId; $Cmd=$Matches[1]; $Settlement=$Matches[2].Trim(); $StreetName=$Matches[3].Trim()
                    $Existing=@($CP.streets | Where-Object { $_.settlement -eq $Settlement -and $_.name -eq $StreetName })
                    if ($Cmd -eq 'channeladdstreet' -and $Existing.Count -eq 0) { $CP.streets=@(@($CP.streets)+@([pscustomobject]@{settlement=$Settlement;name=$StreetName})) }
                    if ($Cmd -eq 'channeldelstreet') { $CP.streets=@($CP.streets | Where-Object { -not ($_.settlement -eq $Settlement -and $_.name -eq $StreetName) }) }
                    $Out='Список улиц канала обновлён.'
                }
                Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=$ChatId; text=$Out} -Config $Config | Out-Null
                continue
            }
        }
    }
    catch {
        Write-Warning ('Telegram getUpdates error: {0}' -f $_.Exception.Message)
    }
}

# Разбивка слишком длинной строки
function Split-LongLine {
    param(
        [string]$Line,
        [int]$Max = 2500
    )

    if ($Line.Length -le $Max) {
        return @($Line)
    }

    $Parts = @()
    $Remaining = $Line

    while ($Remaining.Length -gt $Max) {
        $Cut = $Remaining.LastIndexOf(' ', $Max)

        if ($Cut -lt 1) {
            $Cut = $Max
        }

        $Parts += $Remaining.Substring(0, $Cut)
        $Remaining = $Remaining.Substring($Cut).TrimStart()
    }

    if ($Remaining) {
        $Parts += $Remaining
    }

    return @($Parts)
}

function Get-Buttons {
    param(
        $Article,
        [switch]$SiteOnly
    )

    $Rows = @()

    $SourceButtonText = '🌐 Открыть на сайте'

    if ([string]$Article.Url -match '(?i)^https?://(?:www\.)?vk\.(?:com|ru)/') {
        $SourceButtonText = '🌐 Открыть в VK'
    }

    $Rows += , @(
        @{ text = $SourceButtonText; url = $Article.Url }
    )

    if (-not $SiteOnly) {
        $Row = @()

        foreach ($Link in @($Article.Links)) {
            $Row += @{ text = ('🔗 {0}' -f $Link.Label); url = $Link.Url }

            if ($Row.Count -eq 2) {
                $Rows += , @($Row)
                $Row = @()
            }
        }

        if ($Row.Count -gt 0) {
            $Rows += , @($Row)
        }
    }

    return , $Rows
}

# Отправка набора сообщений во все чаты.
# ReplyTo: @{ "<chat_id>" = <message_id> } - на какое сообщение отвечать.
# Возвращает @{ "<chat_id>" = <id первого сообщения> } для чатов, куда дошло.
function Send-Parts {
    param(
        [string[]]$Parts,
        $Buttons,
        $Config,
        $State,
        [long[]]$ChatIds,
        $ReplyTo
    )

    $Sent = @{}

    foreach ($ChatId in $ChatIds) {
        $FirstId = $null

        try {
            for ($i = 0; $i -lt $Parts.Count; $i++) {
                $Payload = @{
                    chat_id = $ChatId
                    text = $Parts[$i]
                    parse_mode = 'HTML'
                    link_preview_options = @{ is_disabled = $true }
                }

                if (($i -eq 0) -and $ReplyTo -and $ReplyTo.ContainsKey([string]$ChatId)) {
                    $Payload.reply_parameters = @{
                        message_id = [long]$ReplyTo[[string]$ChatId]
                        allow_sending_without_reply = $true
                    }
                }

                if (($i -eq ($Parts.Count - 1)) -and $Buttons) {
                    $Payload.reply_markup = @{ inline_keyboard = $Buttons }
                }

                try {
                    $Result = Invoke-Telegram -Method 'sendMessage' -Payload $Payload -Config $Config
                }
                catch {
                    $Details = [string]$_.ErrorDetails.Message

                    # Если Telegram не принял разметку - отправляем простым текстом
                    if ($Details -match "can't parse entities") {
                        Write-Warning 'Telegram не принял HTML-разметку, отправляю простым текстом.'

                        $Plain = [System.Net.WebUtility]::HtmlDecode(($Parts[$i] -replace '<[^>]+>', ''))
                        $Payload.text = $Plain
                        $Payload.Remove('parse_mode')

                        $Result = Invoke-Telegram -Method 'sendMessage' -Payload $Payload -Config $Config
                    }
                    else {
                        throw
                    }
                }

                if (($i -eq 0) -and $Result.result.message_id) {
                    $FirstId = [long]$Result.result.message_id
                }

                Start-Sleep -Milliseconds 150
            }

            if ($null -ne $FirstId) {
                $Sent[[string]$ChatId] = $FirstId
            }
        }
        catch {
            $Details = [string]$_.ErrorDetails.Message

            Write-Warning ('Не удалось отправить в чат {0}: {1} {2}' -f $ChatId, $_.Exception.Message, $Details)

            # Бота заблокировали или выгнали из чата - больше туда не пишем
            if ($Details -match '"error_code":403') {
                $State.subscribers = @(
                    $State.subscribers |
                    Where-Object { $_ -ne $ChatId }
                )

                Write-Warning ('Чат {0} удалён из подписчиков.' -f $ChatId)
            }
        }
    }

    return $Sent
}

# ============================================================
# TELEGRAM: ОФОРМЛЕНИЕ
# ============================================================

function Format-BodyLine {
    param(
        [string]$Line,
        [string]$Type
    )

    $Encoded = ConvertTo-TgHtml -Text $Line

    if (($Type -eq 'outage') -and (Test-AreaLine -Line $Line)) {
        return ('📍 <b>' + $Encoded + '</b>')
    }

    # Короткие строки ЗАГЛАВНЫМИ (например "НАПОМИНАЕМ") выделяем жирным
    if (($Line.Length -le 40) -and ($Line -cmatch '^[^\p{Ll}]*\p{Lu}[^\p{Ll}]*$')) {
        return ('<b>' + $Encoded + '</b>')
    }

    return $Encoded
}

function Join-Quote {
    param(
        [string]$Prefix,
        [string[]]$Lines,
        [bool]$Expandable
    )

    if (@($Lines).Count -eq 0) {
        return $Prefix
    }

    $Tag = '<blockquote>'

    if ($Expandable) {
        $Tag = '<blockquote expandable>'
    }

    return ($Prefix + "`n" + $Tag + ($Lines -join "`n") + '</blockquote>')
}

function Format-PostParts {
    param(
        $Article
    )

    $Info = $TypeInfo[$Article.Type]
    $Limit = 3600

    $Head = @()
    $Head += ('{0} <b>{1}</b> · Крымэнерго' -f $Info.Badge, $Info.Label)
    $Head += ''
    $Head += ('{0} <b>{1}</b>' -f $Info.Icon, (ConvertTo-TgHtml -Text $Article.Title))

    # Главное - сразу под заголовком
    $Facts = @()

    if (@($Article.UserAddresses).Count -gt 0) {
        $AddressText = @($Article.UserAddresses | ForEach-Object { ConvertTo-TgHtml -Text ([string]$_) }) -join ', '
        $Facts += ('📌 <b>ВАШ АДРЕС:</b> {0}' -f $AddressText)
    }

    if (($Article.Type -in @('outage', 'warning')) -and $Article.Date) {
        $DateLines = @(Format-DateLabel -DateText $Article.Date)

        if ($DateLines.Count -eq 1) {
            $Facts += ('📅 <b>Когда:</b> {0}' -f (ConvertTo-TgHtml -Text $DateLines[0]))
        }
        elseif ($DateLines.Count -gt 1) {
            # Несколько разных периодов - каждый с новой строки
            $Facts += '📅 <b>Когда:</b>'

            foreach ($DateLine in $DateLines) {
                $Facts += ('• ' + (ConvertTo-TgHtml -Text $DateLine))
            }
        }
    }

    if (($Article.Type -eq 'outage') -and $Article.Time) {
        $TimeText = ConvertTo-TgHtml -Text $Article.Time

        if ($Article.TimeNote) {
            $TimeText += ' <i>(' + (ConvertTo-TgHtml -Text $Article.TimeNote) + ')</i>'
        }

        $Facts += ('🕒 <b>Время:</b> {0}' -f $TimeText)
    }

    if (($Article.Type -eq 'outage') -and $Article.Place) {
        $Facts += ('📍 <b>Где:</b> {0}' -f (ConvertTo-TgHtml -Text $Article.Place))
    }

    if (($Article.Type -eq 'outage') -and $Article.Reason) {
        $Facts += ('🔧 <b>Причина:</b> {0}' -f (ConvertTo-TgHtml -Text $Article.Reason))
    }

    if (($Article.Type -eq 'warning') -and (@($Article.Phones).Count -gt 0)) {
        $Facts += ('📞 <b>Горячая линия:</b> {0}' -f (ConvertTo-TgHtml -Text (@($Article.Phones) -join '  ·  ')))
    }

    if ($Facts.Count -gt 0) {
        $Head += ''
        $Head += $Facts
    }

    $HeadText = ($Head -join "`n")

    $BodyLines = @()

    foreach ($Line in @($Article.Lines)) {
        foreach ($Piece in (Split-LongLine -Line $Line)) {
            $BodyLines += (Format-BodyLine -Line $Piece -Type $Article.Type)
        }
    }

    $Total = 0
    foreach ($B in $BodyLines) { $Total += $B.Length + 1 }

    $Expandable = ($Total -gt 350)

    $Parts = @()
    $Prefix = $HeadText

    if ($BodyLines.Count -gt 0) {
        $Prefix += "`n`n📝 <b>Подробности</b>"
    }
    $Current = @()
    $CurrentLen = 0

    foreach ($B in $BodyLines) {
        if (
            ($Current.Count -gt 0) -and
            (($Prefix.Length + $CurrentLen + $B.Length + 80) -gt $Limit)
        ) {
            $Parts += (Join-Quote -Prefix $Prefix -Lines $Current -Expandable $Expandable)
            $Prefix = '📄 <i>Продолжение</i>'
            $Current = @()
            $CurrentLen = 0
        }

        $Current += $B
        $CurrentLen += $B.Length + 1
    }

    $Parts += (Join-Quote -Prefix $Prefix -Lines $Current -Expandable $Expandable)

    return @($Parts)
}

# ============================================================
# ИЗМЕНЕНИЯ В ПУБЛИКАЦИИ
# ============================================================

function Compare-Article {
    param(
        $Record,
        $Article
    )

    $OldKeys = [System.Collections.Generic.HashSet[string]]::new()
    $NewKeys = [System.Collections.Generic.HashSet[string]]::new()

    foreach ($Line in @($Record.lines)) {
        [void]$OldKeys.Add((Get-NormalizedKey -Text ([string]$Line)))
    }

    foreach ($Line in @($Article.Lines)) {
        [void]$NewKeys.Add((Get-NormalizedKey -Text ([string]$Line)))
    }

    $Added = @($Article.Lines | Where-Object { -not $OldKeys.Contains((Get-NormalizedKey -Text $_)) })
    $Removed = @($Record.lines | Where-Object { -not $NewKeys.Contains((Get-NormalizedKey -Text ([string]$_))) })

    $TitleChanged = (
        (Get-NormalizedKey -Text ([string]$Record.title)) -ne
        (Get-NormalizedKey -Text $Article.Title)
    )

    $OldTime = [string]$Record.time
    $OldDate = [string]$Record.date
    $OldPlace = [string]$Record.place

    $TimeChanged = ($Article.Type -eq 'outage') -and ($OldTime -ne $Article.Time) -and ($OldTime -or $Article.Time)
    $DateChanged = ($Article.Type -in @('outage', 'warning')) -and ($OldDate -ne $Article.Date) -and ($OldDate -or $Article.Date)

    return [pscustomobject]@{
        HasChanges = ($TitleChanged -or ($Added.Count -gt 0) -or ($Removed.Count -gt 0))
        TitleChanged = $TitleChanged
        OldTitle = [string]$Record.title
        Added = $Added
        Removed = $Removed
        TimeChanged = $TimeChanged
        OldTime = $OldTime
        DateChanged = $DateChanged
        OldDate = $OldDate
        PlaceChanged = ($Article.Type -eq 'outage') -and $OldPlace -and ($OldPlace -ne $Article.Place)
        OldPlace = $OldPlace
    }
}

function Format-ShortLines {
    param(
        [string[]]$Lines,
        [int]$Max = 5
    )

    $Out = @()
    $Count = 0

    foreach ($Line in $Lines) {
        if ($Count -ge $Max) {
            $Out += ('… и ещё {0}' -f (@($Lines).Count - $Max))
            break
        }

        $Text = $Line

        if ($Text.Length -gt 250) {
            $Text = $Text.Substring(0, 247).TrimEnd() + '…'
        }

        $Out += (ConvertTo-TgHtml -Text $Text)
        $Count++
    }

    return $Out
}

function Format-ChangeMessage {
    param(
        $Article,
        $Diff
    )

    $Info = $TypeInfo[$Article.Type]

    $Text = @()
    $Text += ('🔄 <b>Публикация обновлена</b> · {0}' -f $Info.Label)
    $Text += ('<b>{0}</b>' -f (ConvertTo-TgHtml -Text $Article.Title))
    $Text += ''
    $Text += '✏️ <b>Что изменилось</b>'

    if ($Diff.TitleChanged) {
        $Text += ''
        $Text += ('Заголовок: <s>{0}</s> → {1}' -f
            (ConvertTo-TgHtml -Text $Diff.OldTitle),
            (ConvertTo-TgHtml -Text $Article.Title))
    }

    if ($Diff.DateChanged) {
        $Text += ''
        $Text += ('📅 Дата: <s>{0}</s> → {1}' -f
            (ConvertTo-TgHtml -Text $(if ($Diff.OldDate) { (@(Format-DateLabel -DateText $Diff.OldDate) -join '; ') } else { 'не указана' })),
            (ConvertTo-TgHtml -Text $(if ($Article.Date) { (@(Format-DateLabel -DateText $Article.Date) -join '; ') } else { 'не указана' })))
    }

    if ($Diff.PlaceChanged) {
        $Text += ''
        $Text += ('📍 Где: <s>{0}</s> → {1}' -f
            (ConvertTo-TgHtml -Text $Diff.OldPlace),
            (ConvertTo-TgHtml -Text $(if ($Article.Place) { $Article.Place } else { 'не указано' })))
    }

    if ($Diff.TimeChanged) {
        $Text += ''
        $Text += ('🕒 Время: <s>{0}</s> → {1}' -f
            (ConvertTo-TgHtml -Text $(if ($Diff.OldTime) { $Diff.OldTime } else { 'не указано' })),
            (ConvertTo-TgHtml -Text $(if ($Article.Time) { $Article.Time } else { 'не указано' })))
    }

    if (@($Diff.Added).Count -gt 0) {
        $Text += ''
        $Text += '➕ <b>Добавлено</b>'
        $Text += ('<blockquote>' + ((Format-ShortLines -Lines $Diff.Added) -join "`n") + '</blockquote>')
    }

    if (@($Diff.Removed).Count -gt 0) {
        $Text += ''
        $Text += '➖ <b>Убрано</b>'
        $Text += ('<blockquote>' + ((Format-ShortLines -Lines $Diff.Removed) -join "`n") + '</blockquote>')
    }

    return ($Text -join "`n")
}

# ============================================================
# ОТПРАВКА ПУБЛИКАЦИЙ И ЖУРНАЛ
# ============================================================

function Find-ArticleRecord {
    param(
        $State,
        [string]$Url
    )

    return (
        @($State.articles) |
        Where-Object { $_.url -eq $Url } |
        Select-Object -First 1
    )
}

function Send-NewArticle {
    param($Article, $Config, $State)

    $Destinations = @()

    foreach ($ChatValue in @($State.subscribers)) {
        $ChatId = [long]$ChatValue
        $Profile = Get-ProfileForChat -State $State -ChatId $ChatId

        # $null - этому подписчику не отправлять
        $Addresses = $null

        if ($null -eq $Profile) {
            if ($SendEverythingWithoutProfile) { $Addresses = @() }
        }
        else {
            $Check = Get-ProfileMatch -Article $Article -Profile $Profile
            $IsEmpty = (@($Profile.areas).Count -eq 0) -and (@($Profile.streets).Count -eq 0)

            if ($Check.Match) {
                $Addresses = @($Check.Addresses)
            }
            elseif ($AlwaysSendWarnings -and ($Article.Type -eq 'warning')) {
                $Addresses = @()
            }
            elseif ($SendEverythingWithoutProfile -and $IsEmpty) {
                $Addresses = @()
            }
        }

        if ($null -ne $Addresses) {
            $Destinations += [pscustomobject]@{ chat = $ChatId; addresses = @($Addresses) }
        }
    }

    $ChannelId = [string]$State.channel_id

    if ($ChannelId) {
        $ChannelProfile = $State.channel_profiles.$ChannelId

        if ($null -ne $ChannelProfile) {
            $Check = Get-ProfileMatch -Article $Article -Profile $ChannelProfile

            if ($Check.Match) {
                $Destinations += [pscustomobject]@{ chat = [long]$ChannelId; addresses = @($Check.Addresses) }
            }
            elseif ($AlwaysSendWarnings -and ($Article.Type -eq 'warning')) {
                $Destinations += [pscustomobject]@{ chat = [long]$ChannelId; addresses = @() }
            }
        }
    }

    if ($Destinations.Count -eq 0) {
        Write-Host ('Фильтры: публикация не подходит ни одному профилю - {0}' -f $Article.Title)
        return $true
    }

    $Pairs = @()
    $Buttons = Get-Buttons -Article $Article

    foreach ($Destination in $Destinations) {
        # Для каждого получателя своя копия: у кого сработал адрес, тому он выделяется в шапке
        $TargetArticle = [pscustomobject]@{}

        foreach ($Property in $Article.PSObject.Properties) {
            $TargetArticle | Add-Member -NotePropertyName $Property.Name -NotePropertyValue $Property.Value
        }

        $TargetArticle | Add-Member -NotePropertyName UserAddresses -NotePropertyValue @($Destination.addresses)

        $Parts = @(Format-PostParts -Article $TargetArticle)

        $Sent = Send-Parts `
            -Parts $Parts `
            -Buttons $Buttons `
            -Config $Config `
            -State $State `
            -ChatIds @([long]$Destination.chat) `
            -ReplyTo @{}

        if ($Sent.ContainsKey([string]$Destination.chat)) {
            $Pairs += [pscustomobject]@{
                chat = [long]$Destination.chat
                id = [long]$Sent[[string]$Destination.chat]
            }
        }
    }

    # Публикации VK в журнал правок не пишем: их нечем перепроверять
    $IsVkPost = [string]$Article.Url -match '(?i)^https?://(?:www\.)?vk\.(?:com|ru)/'

    if (($Pairs.Count -gt 0) -and (-not $IsVkPost)) {
        $Record = [pscustomobject]@{
            url = $Article.Url
            title = $Article.Title
            type = $Article.Type
            date = $Article.Date
            time = $Article.Time
            place = $Article.Place
            hash = $Article.Hash
            lines = @($Article.Lines)
            first_seen = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
            updates = 0
            sent = @($Pairs)
        }

        $State.articles = @(
            @(@($State.articles) + @($Record)) |
            Select-Object -Last $MaxTrackedArticles
        )
    }

    return $true
}

function Send-ChangeNotice {
    param(
        $Record,
        $Article,
        $Diff,
        $Config,
        $State
    )

    $PairsSent = @($Record.sent)
    $Chats = [long[]]@($PairsSent | ForEach-Object { [long]$_.chat } | Select-Object -Unique)

    if ($Chats.Count -eq 0) { return }

    # Отвечаем только тем получателям, которым была отправлена исходная публикация.
    $ReplyTo = @{}

    foreach ($Pair in $PairsSent) {
        $ReplyTo[[string][long]$Pair.chat] = [long]$Pair.id
    }

    $Parts = @(Format-ChangeMessage -Article $Article -Diff $Diff)
    $Buttons = Get-Buttons -Article $Article -SiteOnly

    $null = Send-Parts `
        -Parts $Parts `
        -Buttons $Buttons `
        -Config $Config `
        -State $State `
        -ChatIds $Chats `
        -ReplyTo $ReplyTo
}

# ============================================================
# VK: ПУБЛИЧНАЯ СТЕНА БЕЗ API-КЛЮЧА
# ============================================================

function Get-VkWallPosts {
    param([int]$Count = 10)

    if ($Count -lt 1) {
        throw 'Количество публикаций VK должно быть больше нуля.'
    }

    $Url = 'https://vk.ru/al_wall.php'
    $Body = @{
        '__query' = 'wall-129160034'
        'al'      = '1'
        'al_id'   = '0'
    }
    $Headers = @{
        'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/152.0.0.0 Safari/537.36'
        'Accept'     = '*/*'
        'Origin'     = 'https://vk.ru'
        'Referer'    = 'https://vk.ru/wall-129160034'
    }

    # Публичная стена загружается анонимным запросом.
    # Cookies, access token и VK API key не используются.
    $Response = Invoke-WebRequest `
        -Uri $Url `
        -Method POST `
        -Body $Body `
        -Headers $Headers `
        -ContentType 'application/x-www-form-urlencoded' `
        -UseBasicParsing `
        -TimeoutSec 30 `
        -ErrorAction Stop

    if ([int]$Response.StatusCode -ne 200) {
        throw ('VK вернул HTTP {0}.' -f [int]$Response.StatusCode)
    }

    $Content = [string]$Response.Content
    if ([string]::IsNullOrWhiteSpace($Content)) {
        throw 'VK вернул пустой ответ.'
    }

    # Ответ VK обёрнут в HTML-комментарий: <!--{ JSON }-->
    $Content = $Content.Trim()
    if ($Content.StartsWith('<!--')) {
        $Content = $Content.Substring(4).Trim()
    }
    if ($Content.EndsWith('-->')) {
        $Content = $Content.Substring(0, $Content.Length - 3).Trim()
    }

    try {
        $Json = ConvertFrom-Json -InputObject $Content -ErrorAction Stop
    }
    catch {
        throw ('Не удалось разобрать JSON ответа VK: {0}' -f $_.Exception.Message)
    }

    if ($null -eq $Json.payload -or @($Json.payload).Count -lt 2) {
        throw 'В ответе VK отсутствует ожидаемый payload. История VK не изменена.'
    }

    $Html = [string]$Json.payload[1][1]
    if ([string]::IsNullOrWhiteSpace($Html)) {
        throw 'VK вернул пустую HTML-разметку стены. История VK не изменена.'
    }

    # Берём именно контейнеры публикаций, а не все вхождения ID:
    # один и тот же ID встречается в HTML несколько раз.
    $PostAttributes = [regex]::Matches(
        $Html,
        '(?is)<div\b(?=[^>]*class="[^"]*\bPostContentContainer\b[^"]*")(?=[^>]*data-exec="(?<exec>.*?)")[^>]*>'
    )

    $Posts = @()
    $SeenIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $ParseErrors = 0

    foreach ($Match in $PostAttributes) {
        $EncodedExec = $Match.Groups['exec'].Value
        if ([string]::IsNullOrWhiteSpace($EncodedExec)) {
            continue
        }

        try {
            $ExecJson = [System.Net.WebUtility]::HtmlDecode($EncodedExec)
            $Component = ConvertFrom-Json -InputObject $ExecJson -ErrorAction Stop
            $Item = $Component.'PostContentContainer/init'.item

            if ($null -eq $Item) {
                continue
            }

            $OwnerId = [long]$Item.owner_id
            if ($OwnerId -eq 0 -and $null -ne $Item.from_id) {
                $OwnerId = [long]$Item.from_id
            }

            $PostId = [long]$Item.id
            $UnixDate = [long]$Item.date
            $RawText = [string]$Item.text

            if ($OwnerId -ne -129160034 -or $PostId -le 0 -or $UnixDate -le 0) {
                continue
            }
            if ([string]::IsNullOrWhiteSpace($RawText)) {
                continue
            }
            if (-not $SeenIds.Add([string]$PostId)) {
                continue
            }

            # Сохраняем переносы строк и декодируем HTML-сущности.
            $PostText = [System.Net.WebUtility]::HtmlDecode($RawText)
            $PostText = [regex]::Replace($PostText, '(?i)<br\s*/?>', "`n")
            $PostText = [regex]::Replace($PostText, '(?i)</(?:div|p|li)>', "`n")
            $PostText = [regex]::Replace($PostText, '<[^>]+>', ' ')
            $PostText = [System.Net.WebUtility]::HtmlDecode($PostText)
            $PostText = $PostText.Replace([string][char]0x00A0, ' ')
            $PostText = $PostText -replace "`r`n|`r", "`n"
            $PostText = [regex]::Replace($PostText, '[ \t]+', ' ')
            $PostText = [regex]::Replace($PostText, ' *\n *', "`n")
            $PostText = [regex]::Replace($PostText, '\n{3,}', "`n`n").Trim()

            if ([string]::IsNullOrWhiteSpace($PostText)) {
                continue
            }

            $Posts += [pscustomobject]@{
                id       = $PostId
                owner_id = $OwnerId
                date     = $UnixDate
                text     = $PostText
            }
        }
        catch {
            $ParseErrors++
            continue
        }
    }

    if ($Posts.Count -eq 0) {
        throw ('Не удалось извлечь публикации из ответа VK. Контейнеров найдено: {0}; ошибок разбора: {1}. История VK не изменена.' -f $PostAttributes.Count, $ParseErrors)
    }

    $SortedPosts = @(
        $Posts |
        Sort-Object -Property date -Descending |
        Select-Object -First $Count
    )

    Write-Host ('VK: получено публикаций: {0}; контейнеров найдено: {1}.' -f $SortedPosts.Count, $PostAttributes.Count)
    return @($SortedPosts)
}

function Convert-VkPostToArticle {
    param($Post)

    $Text = [string]$Post.text

    $AllLines = @(
        $Text -split "`r`n|`n|`r" |
        ForEach-Object { ($_ -replace '\s+', ' ').Trim() } |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    )

    $PostId = [long]$Post.id
    $OwnerId = [long]$Post.owner_id
    $Url = 'https://vk.ru/wall{0}_{1}' -f $OwnerId, $PostId

    # Дата публикации по Крыму (UTC+3). Месяц берём из своего списка, а не из языка системы.
    $PostDate = [DateTimeOffset]::FromUnixTimeSeconds([long]$Post.date).ToOffset([TimeSpan]::FromHours(3))
    $DateText = '{0} {1} {2}' -f $PostDate.Day, $MonthList[$PostDate.Month - 1], $PostDate.Year

    # Ссылки из текста уходят в кнопки, из текста их убираем
    $Links = @(Get-ExtraLinks -BodyHtml '' -PlainText ($AllLines -join "`n") -ArticleUrl $Url)
    $CleanLines = @(Remove-UrlsFromLines -Lines $AllLines)

    # Заголовок - первая строка поста
    $FirstLine = ''

    if ($CleanLines.Count -gt 0) {
        $FirstLine = [string]$CleanLines[0]
    }

    $Title = $FirstLine

    if ($Title.Length -gt 110) {
        $Cut = $Title.LastIndexOf(' ', 107)

        if ($Cut -lt 40) { $Cut = 107 }

        $Title = $Title.Substring(0, $Cut).TrimEnd(' ', ',', ';', ':', '-') + '…'
    }

    if (-not $Title) {
        $Title = 'Публикация Крымэнерго во ВКонтакте'
    }

    # Если первая строка целиком ушла в заголовок, в тексте её не повторяем
    $BodyLines = $CleanLines

    if (($CleanLines.Count -gt 0) -and ($FirstLine.Length -le 110)) {
        $BodyLines = @($CleanLines | Select-Object -Skip 1)
    }

    # Разбор ведём по всему тексту (включая первую строку)
    $Full = ($CleanLines -join "`n")

    $TimePeriods = @(Get-TimePeriods -Text $Full)
    $Dates = @(Get-DateMentions -Text $Full)

    if ($Dates.Count -eq 0) {
        $Dates = @($DateText)
    }

    $Type = Get-ArticleType -Title $Title -Text $Full -TimePeriods $TimePeriods -Lines $CleanLines

    $TimeNote = ''
    if ($Full -match '(?i)ориентировочн|примерн|предположительн') {
        $TimeNote = 'ориентировочно'
    }

    $Place = Get-PlaceMentions -Title $Title -Text $Full -Lines $CleanLines
    $Reason = Get-Reason -Text $Full
    $Phones = @(Get-Phones -Text $Full)

    $HashSource = (Get-NormalizedKey -Text $Title) + '|' +
        (($BodyLines | ForEach-Object { Get-NormalizedKey -Text $_ }) -join '|')

    return [pscustomobject]@{
        Url = $Url
        Title = $Title
        Type = $Type
        Date = ($Dates -join ', ')
        Time = ($TimePeriods -join ', ')
        TimeNote = $TimeNote
        Place = $Place
        Reason = $Reason
        Phones = $Phones
        Lines = @($BodyLines)
        Links = $Links
        Hash = (Get-Sha256 -Text $HashSource)
    }
}

# Сообщение администратору (тому, кто привязал канал, либо admin_chat_id из config.json)
function Send-AdminMessage {
    param(
        $Config,
        $State,
        [string]$Text
    )

    $Admin = [string]$State.channel_admin_id

    if (-not $Admin) {
        $Admin = [string]$Config.admin_chat_id
    }

    if (-not $Admin) {
        return $false
    }

    try {
        Invoke-Telegram -Method 'sendMessage' -Payload @{ chat_id = [long]$Admin; text = $Text } -Config $Config | Out-Null
        return $true
    }
    catch {
        Write-Warning ('Не удалось написать администратору: {0}' -f $_.Exception.Message)
        return $false
    }
}

function Invoke-VkMonitor {
    param($Config, $State)

    try {
        $Posts = @(Get-VkWallPosts -Count 10)
    }
    catch {
        $State.vk_fail_count = [int]$State.vk_fail_count + 1

        Write-Warning ('VK: не удалось прочитать группу ({0} раз подряд): {1}' -f $State.vk_fail_count, $_.Exception.Message)

        # VK молча перестал читаться - предупреждаем администратора один раз
        if (([int]$State.vk_fail_count -ge $VkAlertAfterFailures) -and (-not [bool]$State.vk_alert_sent)) {
            $AlertText = '⚠️ Бот уже {0} запусков подряд не может прочитать группу VK Крымэнерго. Публикации с сайта продолжают приходить. Возможно, VK изменил формат или закрыл доступ с серверов GitHub. Подробности в логе запуска (вкладка Actions).' -f $State.vk_fail_count

            if (Send-AdminMessage -Config $Config -State $State -Text $AlertText) {
                $State.vk_alert_sent = $true
            }
        }

        return
    }

    if ([bool]$State.vk_alert_sent) {
        [void](Send-AdminMessage -Config $Config -State $State -Text '✅ VK снова читается.')
        $State.vk_alert_sent = $false
    }

    $State.vk_fail_count = 0

    if ($Posts.Count -eq 0) {
        Write-Host 'VK: публикации не получены; состояние истории не меняем.'
        return
    }

    $KnownIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($Id in @($State.vk_known_ids)) {
        if ($null -ne $Id) { [void]$KnownIds.Add([string]$Id) }
    }

    # Первый запуск: только фиксируем последние 10 ID, ничего не рассылаем.
    if (-not [bool]$State.vk_initialized) {
        $State.vk_known_ids = @($Posts | ForEach-Object { [string]$_.id })
        $State.vk_initialized = $true
        Write-Host ('VK: первичная инициализация. Запомнено {0} последних публикаций; рассылки нет.' -f $Posts.Count)
        return
    }

    $Candidates = @($Posts | Where-Object { -not $KnownIds.Contains([string]$_.id) })

    Write-Host ('VK: проверено последних {0}, новых публикаций: {1}.' -f $Posts.Count, $Candidates.Count)

    # Отправка от старых к новым, чтобы сохранить хронологию.
    [array]::Reverse($Candidates)

    # Сюда попадают только обработанные публикации: если отправка оборвалась,
    # пост не запоминается и будет повторён при следующем запуске.
    $Processed = @()

    foreach ($Post in $Candidates) {
        $Id = [string]$Post.id
        $Article = Convert-VkPostToArticle -Post $Post

        Write-Host ('VK candidate #{0}: {1} [{2}]' -f $Id, $Article.Title, $Article.Type)

        if ((-not [string]::IsNullOrWhiteSpace($Article.Title)) -and ($Article.Type -in $SendTypes)) {
            try {
                if (Send-NewArticle -Article $Article -Config $Config -State $State) {
                    Write-Host ('VK: обработано #{0}' -f $Id)
                    $Processed += $Id
                }
            }
            catch {
                Write-Warning ('VK: ошибка обработки #{0}; повторим в следующем запуске: {1}' -f $Id, $_.Exception.Message)
            }
        }
        else {
            Write-Host ('VK: NOT SENT #{0} (пустой текст или тип отключён)' -f $Id)
            $Processed += $Id
        }
    }

    # Храним ограниченную историю ID: обработанные сейчас, уже известные из последних 10 и прежние.
    $AlreadyKnown = @(
        $Posts |
        Where-Object { $KnownIds.Contains([string]$_.id) } |
        ForEach-Object { [string]$_.id }
    )

    $Combined = @($Processed) + @($AlreadyKnown) + @($State.vk_known_ids)
    $Seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $Ordered = @()

    foreach ($Id in $Combined) {
        if ((-not [string]::IsNullOrWhiteSpace([string]$Id)) -and $Seen.Add([string]$Id)) {
            $Ordered += [string]$Id
        }
    }

    $State.vk_known_ids = @($Ordered | Select-Object -First 500)
    $State.vk_initialized = $true
}

# ============================================================
# START
# ============================================================

Write-Host ''
Write-Host '========================================'
Write-Host ' Crimea Energy Telegram Monitor'
Write-Host '========================================'
Write-Host ''

$Config = Read-JsonFile -Path $ConfigPath -Default $null

if (-not $Config) {
    throw ('Не найден config.json: {0}' -f $ConfigPath)
}

if ([string]::IsNullOrWhiteSpace([string]$Config.telegram_bot_token)) {
    throw 'В config.json отсутствует telegram_bot_token.'
}

$StatePath = Join-Path $ScriptDirectory 'state.json'

$State = Read-JsonFile `
    -Path $StatePath `
    -Default (
        [pscustomobject]@{
            known_urls = @()
            sent_urls = @()
            initialized = $false
            subscribers = @()
            telegram_update_offset = 0
            articles = @()
        }
    )

$State = Ensure-StateProperties -State $State

Receive-Subscribers -Config $Config -State $State
Save-JsonFile -Object $State -Path $StatePath

Write-Host ('Telegram subscribers: {0}' -f @($State.subscribers).Count)

$NewsUrl = [string]$Config.news_url

if ([string]::IsNullOrWhiteSpace($NewsUrl)) {
    $NewsUrl = $DefaultNewsUrl
}

$NewsUri = [uri]$NewsUrl

Write-Host ('Reading news: {0}' -f $NewsUrl)

$NewsHtml = Get-PageWithRetry -Url $NewsUrl

if (-not $NewsHtml) {
    Write-Warning 'Страница новостей недоступна. Пропускаем сайт и продолжаем проверку VK.'

    Write-Host ''
    Write-Host 'VK MONITOR (сайт недоступен)'
    try { Invoke-VkMonitor -Config $Config -State $State }
    catch { Write-Warning ('VK monitor error: {0}' -f $_.Exception.Message) }

    Save-JsonFile -Object $State -Path $StatePath
    Write-Host 'RUN COMPLETE (сайт недоступен, VK проверен).'
    exit 0
}

$Links = @(Get-ArticleLinks -Html $NewsHtml -BaseUri $NewsUri)

Write-Host ('Article links found: {0}' -f $Links.Count)

if ($Links.Count -eq 0) {
    Write-Warning ('На странице {0} не найдено ссылок на статьи. Пропускаем сайт и продолжаем проверку VK.' -f $NewsUrl)

    Write-Host ''
    Write-Host 'VK MONITOR (ссылки сайта не найдены)'
    try { Invoke-VkMonitor -Config $Config -State $State }
    catch { Write-Warning ('VK monitor error: {0}' -f $_.Exception.Message) }

    Save-JsonFile -Object $State -Path $StatePath
    Write-Host 'RUN COMPLETE (ссылки сайта не найдены, VK проверен).'
    exit 0
}

$KnownSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

foreach ($Url in @($State.known_urls)) {
    if ($Url) { [void]$KnownSet.Add([string]$Url) }
}

$SentSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

foreach ($Url in @($State.sent_urls)) {
    if ($Url) { [void]$SentSet.Add([string]$Url) }
}

function Save-AllState {
    $State.known_urls = @($KnownSet | Select-Object -Last 1000)
    $State.sent_urls = @($SentSet | Select-Object -Last 500)
    Save-JsonFile -Object $State -Path $StatePath
}

# ============================================================
# ПЕРВЫЙ ЗАПУСК
# ============================================================

if (-not [bool]$State.initialized) {

    Write-Host ''
    Write-Host 'FIRST RUN: чистая инициализация. Старые публикации не рассылаются.'

    # Всё, что уже есть на сайте, считаем просмотренным.
    foreach ($Link in $Links) {
        [void]$KnownSet.Add($Link.Url)
    }

    $State.initialized = $true

    # VK имеет собственную инициализацию: первый запуск читает не более 10 последних постов.
    Write-Host ''
    Write-Host 'VK MONITOR'
    try { Invoke-VkMonitor -Config $Config -State $State }
    catch { Write-Warning ('VK monitor error; сайт продолжит работу: {0}' -f $_.Exception.Message) }

    Save-AllState

    Write-Host 'FIRST RUN COMPLETE.'
    exit 0
}

# ============================================================
# ОБЫЧНЫЙ ЗАПУСК
# ============================================================

Write-Host ''
Write-Host 'NORMAL RUN'

# --- 1. Новые публикации -------------------------------------

$NewLinks = @(
    $Links |
    Where-Object { -not $KnownSet.Contains($_.Url) }
)

Write-Host ('New URLs: {0}' -f $NewLinks.Count)

# На странице: новая -> старая. Обрабатываем: от старых новых к свежим.
[array]::Reverse($NewLinks)

foreach ($Link in $NewLinks) {

    Write-Host ''
    Write-Host ('NEW ARTICLE: {0}' -f $Link.Url)

    $Article = Get-Article -Url $Link.Url -FallbackTitle $Link.Title

    if (-not $Article) {
        # Страницы нет совсем - пропускаем навсегда. Иначе (сбой сайта) - попробуем в следующий запуск.
        if ($script:LastHttpStatus -in @(404, 410)) {
            [void]$KnownSet.Add($Link.Url)
            Save-AllState
            continue
        }

        Write-Warning 'Статья не загрузилась, остановка. Повтор при следующем запуске.'
        break
    }

    Write-Host ('Title: {0}' -f $Article.Title)
    Write-Host ('Type: {0}' -f $Article.Type)

    if ($Article.Type -in $SendTypes) {
        if (Send-NewArticle -Article $Article -Config $Config -State $State) {
            Write-Host 'Telegram: SENT'
            [void]$SentSet.Add($Article.Url)
        }
    }
    else {
        Write-Host 'Telegram: NOT SENT (тип отключён в настройках)'
    }

    [void]$KnownSet.Add($Link.Url)
    Save-AllState
}

# --- 2. Изменения в уже отправленных публикациях -------------

$Now = [DateTimeOffset]::UtcNow
$NowSeconds = $Now.ToUnixTimeSeconds()
$MinuteNow = $Now.Minute

$Watch = @()

foreach ($Record in (@($State.articles) | Sort-Object { [long]$_.first_seen } -Descending)) {
    # Публикации VK перепроверять нечем (это не страницы сайта)
    if ([string]$Record.url -match '(?i)^https?://(?:www\.)?vk\.(?:com|ru)/') { continue }

    $AgeHours = ($NowSeconds - [long]$Record.first_seen) / 3600.0

    if ($AgeHours -gt $WatchHours) { continue }

    # Свежие проверяем каждый запуск, более старые - примерно раз в час
    if (($AgeHours -gt $FastWatchHours) -and ($MinuteNow -ge 10)) { continue }

    $Watch += $Record
}

$Watch = @($Watch | Select-Object -First $MaxWatchedPerRun)

Write-Host ''
Write-Host ('Проверка изменений, публикаций: {0}' -f $Watch.Count)

foreach ($Record in $Watch) {

    $Article = Get-Article -Url $Record.url -FallbackTitle $Record.title

    # Не загрузилась или пустая страница - ничего не трогаем
    if (-not $Article) { continue }
    if (@($Article.Lines).Count -eq 0) { continue }

    if ($Article.Hash -eq $Record.hash) { continue }

    $Diff = Compare-Article -Record $Record -Article $Article

    if ($Diff.HasChanges -and ([int]$Record.updates -lt $MaxUpdatesPerArticle)) {
        Write-Host ('CHANGED: {0}' -f $Article.Title)

        Send-ChangeNotice `
            -Record $Record `
            -Article $Article `
            -Diff $Diff `
            -Config $Config `
            -State $State

        $Record.updates = [int]$Record.updates + 1
    }

    # Запоминаем новую версию
    $Record.title = $Article.Title
    $Record.type = $Article.Type
    $Record.date = $Article.Date
    $Record.time = $Article.Time

    if ($null -eq $Record.PSObject.Properties['place']) {
        $Record | Add-Member -NotePropertyName place -NotePropertyValue ''
    }

    $Record.place = $Article.Place
    $Record.hash = $Article.Hash
    $Record.lines = @($Article.Lines)

    Save-AllState
}

# --- 3. Публикации VK (последние 10, дедупликация по ID) ----

Write-Host ''
Write-Host 'VK MONITOR'
try { Invoke-VkMonitor -Config $Config -State $State }
catch { Write-Warning ('VK monitor error; состояние сайта сохранено: {0}' -f $_.Exception.Message) }

Save-AllState

Write-Host ''
Write-Host 'NORMAL RUN COMPLETE.'
