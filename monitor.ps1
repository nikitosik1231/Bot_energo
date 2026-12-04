[CmdletBinding()]
param(
    [string]$ConfigPath
)

$ErrorActionPreference = 'Stop'

# Для Windows PowerShell 5.1: включаем TLS 1.2 (в PowerShell 7 это уже по умолчанию)
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }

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

# Сколько запусков подряд бот пробует доставить публикацию, если Telegram не принял её ни у кого
$MaxSendAttempts = 5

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

# Строки про режим работы офиса / приём граждан: время в них - не время отключения
$TimeExcludeRx = '(?i)режим\p{L}*\s+работы|часы\s+работы|приём\s+граждан|прием\s+граждан|личн\p{L}*\s+приём|личн\p{L}*\s+прием|круглосуточн|по\s+будн|ежедневно\s+с'

# Слова, после которых "до 6 часов" означает длительность ("света не будет до 6 часов"), а не время суток
$DurationCueRx = '(?i)не\s+будет|не\s+будут|нет\s+(?:электро|энерго|света)|без\s+(?:электро|энерго|света)|займ[её]т|продлится|продлятся|потребуется|в\s+течени[ие]|на\s+период|продолжительност|длительност'

# Слова про ВОЗВРАТ света ("будет восстановлено до 19:00", "вернут к 14:00") - это время включения, а не отключения
$RestoreRx = '(?i)восстанов|возобнов|вернут|дадут|включат|включени'

# Слова про сам факт отключения (без них время вроде "до 18:00" может относиться к чему угодно)
$OffCueRx = '(?i)отключ|обесточ|отсутств|без\s+(?:электро|энерго|света)|нет\s+(?:электро|энерго|света)|не\s+будет'
$OutageCueRx = '(?i)отключ|обесточ|отсутств|без\s+(?:электро|энерго|света)|нет\s+(?:электро|энерго|света)|не\s+будет|электроснабжени|энергоснабжени|подач\p{L}*\s+электро|ограничени'

# Заголовки, после которых начинается другой раздел (старая дата и время на него не переносятся)
$SectionChangeRx = '(?i)аварийн|внеплан|неотложн|восстановительн|планов|график|территори|район|округ|рэс|список'

# Заголовок списка населённых пунктов: "В населённых пунктах: Мирное, Ореховка, ..."
$SettlementListHeaderRx = '(?i)(?:населённ\p{L}*|населенн\p{L}*)\s+пункт\p{L}*(?:\s+\p{L}+){0,2}?\s*[:–—-]\s*(?<rest>.*)$|^\s*(?:в\s+)?(?:селах|городах|посёлках|поселках|пгт)\s*[:–—-]\s*(?<rest>.*)$'

# "Электроснабжение отсутствует" (уже без света) и "будет отключено" (ещё впереди)
$PresentRx = '(?i)(?<![\p{L}])(?:отсутствует|отсутствуют|отсутствие|отключен[аоы]?(?![\p{L}])|нет\s+(?:электро|энерго|света)|без\s+(?:электро|энерго|света))'
$FutureRx = '(?i)(?<!не\s)(?:будет|будут)|планиру|произвед|состоится|запланирован|предстоящ'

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

    # Счётчики неудачных доставок (по ссылке публикации)
    if ($null -eq $State.send_attempts) {
        $State | Add-Member -NotePropertyName send_attempts -NotePropertyValue ([pscustomobject]@{})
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

    # "город ДЖАНКОЙ, ДЖАНКОЙСКИЙ район" -> "город Джанкой, Джанкойский район" (слова из 4+ букв, целиком заглавными)
    if ($T -cmatch '\p{Ll}') {
        $T = [regex]::Replace($T, '\b\p{Lu}{4,}\b', { param($m) $m.Value.Substring(0, 1) + $m.Value.Substring(1).ToLowerInvariant() })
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

# Дата "сегодня" по Крыму (UTC+3). Unix > 0 - на момент публикации, иначе сейчас.
function Get-CrimeaDate {
    param(
        [long]$Unix = 0
    )

    $Moment = [DateTimeOffset]::UtcNow

    if ($Unix -gt 0) {
        $Moment = [DateTimeOffset]::FromUnixTimeSeconds($Unix)
    }

    return $Moment.ToOffset([TimeSpan]::FromHours(3)).Date
}

# Если в тексте нет года: берём ближайший подходящий (давно прошедшая дата - это уже следующий год)
function Resolve-DateYear {
    param(
        [int]$Day,
        [int]$Month,
        [datetime]$RefDate
    )

    try { $Date = [datetime]::new($RefDate.Year, $Month, $Day) } catch { return '' }

    if ($Date -lt $RefDate.AddDays(-90)) {
        try { $Date = [datetime]::new($RefDate.Year + 1, $Month, $Day) } catch { return '' }
    }

    return [string]$Date.Year
}

# Даты одной строки: "25 ноября 2026", "25.11.2026", а также "сегодня", "завтра", "послезавтра"
function Get-LineDateItems {
    param(
        [string]$Line,
        [bool]$InAddressBlock,
        [datetime]$RefDate,
        [int]$LineNumber = 0
    )

    $Items = @()
    $P1 = '(?<![\d.])(?<d>\d{1,2})\s+(?<m>' + $MonthNames + ')(?:\s+(?<y>\d{4}))?(?!\d)'
    $P2 = '(?<![\d.])(?<d>\d{1,2})\.(?<mo>\d{2})\.(?<y>\d{4})(?!\d)'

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
            Rel = $false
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
            Rel = $false
        }
    }

    foreach ($Match in [regex]::Matches($Line, '(?<![\p{L}])(?<w>сегодня|завтра|послезавтра)(?![\p{L}])', 'IgnoreCase')) {
        $Offset = 0

        switch ($Match.Groups['w'].Value.ToLowerInvariant()) {
            'завтра' { $Offset = 1 }
            'послезавтра' { $Offset = 2 }
        }

        $Date = $RefDate.AddDays($Offset)

        $Items += [pscustomobject]@{
            D = $Date.Day
            M = $MonthList[$Date.Month - 1]
            Y = [string]$Date.Year
            Score = 1
            Index = ($LineNumber * 10000) + $Match.Index
            Rel = $true
        }
    }

    return @($Items)
}

# Список дат в виде "25 ноября 2026" (год достраивается, если его нет в тексте)
function ConvertTo-DateStringList {
    param(
        $Items,
        [datetime]$RefDate,
        [int]$Max = 3
    )

    $Items = @($Items)

    if ($Items.Count -eq 0) { return @() }

    # Явные даты важнее слов "сегодня/завтра"
    $Explicit = @($Items | Where-Object { -not $_.Rel })

    if ($Explicit.Count -gt 0) { $Items = $Explicit }

    # Сначала даты с контекстом отключения; дальше порядок появления в тексте
    $Best = @($Items | Sort-Object -Property @{Expression = 'Score'; Descending = $true}, @{Expression = 'Index'; Descending = $false})
    $Years = @($Best | Where-Object { $_.Y } | ForEach-Object { $_.Y } | Select-Object -Unique)
    $Out = @()

    foreach ($Item in $Best) {
        $Y = $Item.Y

        if (-not $Y) {
            if ($Years.Count -eq 1) {
                $Y = $Years[0]
            }
            else {
                $Y = Resolve-DateYear -Day $Item.D -Month ([array]::IndexOf($MonthList, $Item.M) + 1) -RefDate $RefDate
            }
        }

        $Value = '{0} {1}' -f $Item.D, $Item.M

        if ($Y) { $Value += ' ' + $Y }

        if ($Out -notcontains $Value) { $Out += $Value }
    }

    return @($Out | Select-Object -First $Max)
}

function Get-DateMentions {
    param(
        [string]$Text,
        [datetime]$RefDate = [datetime]::MinValue
    )

    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }

    if ($RefDate -eq [datetime]::MinValue) {
        $RefDate = Get-CrimeaDate
    }

    $Items = @()
    $InAddressBlock = $false
    $LineNumber = 0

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

        $Items += @(Get-LineDateItems -Line $Line -InAddressBlock $InAddressBlock -RefDate $RefDate -LineNumber $LineNumber)
    }

    return @(ConvertTo-DateStringList -Items $Items -RefDate $RefDate)
}

# Время одной строки. Режимы:
#   range - полный период ("с 09:00 до 17:00")
#   until - только конец ("до 19 часов")
#   from  - только начало ("с 14:00")
# Скорость ветра "15-20 м/с", даты, проценты, время работы офиса и несуществующее время вроде 25:00 отбрасываются.
function Get-LineTimeItems {
    param(
        [string]$Line,
        [string]$Mode
    )

    if ([string]::IsNullOrWhiteSpace($Line)) { return @() }
    if ($Line -match $TimeExcludeRx) { return @() }

    $Result = @()
    $Approx = [bool]($Line -match '(?i)ориентировочн|примерн|предположительн')
    $HourMark = '(?:\s*ч(?:ас\p{L}*)?\.?)'

    # Выражения про длительность ("до 6 часов", "от 3 до 6 часов") временем суток не считаем
    $DurationSpans = @(Get-LineDurationMatches -Line $Line)

    if ($Mode -eq 'range') {
        $PatternA = '(?<![\p{L}\d:.,])[сc]\s*(?<h1>\d{1,2})(?:[:.](?<m1>\d{2}))?(?<hr1>' + $HourMark + ')?\s*(?:до|по|-|–|—)\s*(?<h2>\d{1,2})(?:[:.](?<m2>\d{2}))?(?<hr2>' + $HourMark + ')?(?!\d)(?![.:]\d)'
        $PatternB = '(?<![\d:.,])(?<h1>\d{1,2}):(?<m1>\d{2})\s*(?:до|по|-|–|—)\s*(?<h2>\d{1,2}):(?<m2>\d{2})(?![\d:])'
        # Старый стиль: "с 8-30 до 17-00"
        $PatternE = '(?<![\p{L}\d:.,])[сc]\s*(?<h1>\d{1,2})[-–](?<m1>00|15|30|45)\s*(?:до|по)\s*(?<h2>\d{1,2})[-–](?<m2>00|15|30|45)(?!\d)'

        foreach ($Pattern in @($PatternA, $PatternB, $PatternE)) {
            foreach ($Match in [regex]::Matches($Line, $Pattern, 'IgnoreCase')) {
                $H1 = [int]$Match.Groups['h1'].Value
                $H2 = [int]$Match.Groups['h2'].Value
                $M1 = 0
                $M2 = 0
                $HasMinutes = $Match.Groups['m1'].Success -and $Match.Groups['m2'].Success

                if ($Match.Groups['m1'].Success) { $M1 = [int]$Match.Groups['m1'].Value }
                if ($Match.Groups['m2'].Success) { $M2 = [int]$Match.Groups['m2'].Value }

                # Корректное время
                if ($H1 -gt 23) { continue }
                if ($H2 -gt 24) { continue }
                if ($M1 -gt 59 -or $M2 -gt 59) { continue }
                if (($H2 -eq 24) -and ($M2 -ne 0)) { continue }

                $StartMin = ($H1 * 60) + $M1
                $EndMin = ($H2 * 60) + $M2
                $Span = ($EndMin - $StartMin + 1440) % 1440

                # Начало = конец или длиннее 16 часов - это почти наверняка не время отключения
                if (($Span -eq 0) -or ($Span -gt 960)) { continue }

                if (Test-SpanOverlap -Index $Match.Index -Length $Match.Length -Spans $DurationSpans) { continue }

                # Что идёт сразу после (м/с, %, месяц и т.п.) - значит это не время
                $TailStart = $Match.Index + $Match.Length
                $Tail = $Line.Substring($TailStart, [Math]::Min(20, $Line.Length - $TailStart))

                if ($Tail -match $NotTimeTailRx) { continue }

                # "с 9 до 17" без минут принимаем только если рядом "час" или конец фразы
                if ((-not $HasMinutes) -and ($Pattern -eq $PatternA)) {
                    $HasHourWord = $Match.Groups['hr1'].Success -or $Match.Groups['hr2'].Success
                    $EndsPhrase = ($Tail -match '^\s*(?:[,.;:)\n]|$)')

                    if ((-not $HasHourWord) -and (-not $EndsPhrase)) { continue }
                }

                $Result += [pscustomobject]@{ Kind = 'range'; StartMin = $StartMin; EndMin = $EndMin; Approx = $Approx; Index = $Match.Index; Length = $Match.Length }
            }
        }
    }
    elseif ($Mode -eq 'until') {
        $PatternC = '(?<![\p{L}\d:.,])(?:до|не\s+позднее)\s*(?<h>\d{1,2})(?:[:.](?<m>\d{2}))?(?<hr>' + $HourMark + ')?(?!\d)(?![.:]\d)'

        foreach ($Match in [regex]::Matches($Line, $PatternC, 'IgnoreCase')) {
            $HasM = $Match.Groups['m'].Success
            $HasHr = $Match.Groups['hr'].Success

            $TailStart = $Match.Index + $Match.Length
            $Tail = $Line.Substring($TailStart, [Math]::Min(20, $Line.Length - $TailStart))

            # "до 6 утра", "до 7 вечера": явное время суток
            $DayPart = [regex]::Match($Tail, '(?i)^\s*(?<d>утра|вечера|дня|ночи)')

            if ((-not $HasM) -and (-not $HasHr) -and (-not $DayPart.Success)) { continue }

            $H = [int]$Match.Groups['h'].Value
            $M = 0
            if ($HasM) { $M = [int]$Match.Groups['m'].Value }

            if ($H -gt 24 -or $M -gt 59) { continue }
            if (($H -eq 24) -and ($M -ne 0)) { continue }

            if ($DayPart.Success) {
                if ($H -gt 12) { continue }

                switch ($DayPart.Groups['d'].Value.ToLowerInvariant()) {
                    'вечера' { if ($H -lt 12) { $H += 12 } }
                    'дня' { if ($H -lt 12) { $H += 12 } }
                    'ночи' { if ($H -eq 12) { $H = 0 } }
                }

                $Result += [pscustomobject]@{ Kind = 'until'; StartMin = $null; EndMin = (($H * 60) + $M); Approx = $Approx; Index = $Match.Index; Length = $Match.Length }
                continue
            }

            # "до 6 часов" без уточнения: если это длительность - времени нет
            if (Test-SpanOverlap -Index $Match.Index -Length $Match.Length -Spans $DurationSpans) { continue }

            # "до 3 часов" чаще означает длительность, а не время
            if ((-not $HasM) -and ($H -lt 6)) { continue }

            if ($Tail -match $NotTimeTailRx) { continue }

            $Result += [pscustomobject]@{ Kind = 'until'; StartMin = $null; EndMin = (($H * 60) + $M); Approx = $Approx; Index = $Match.Index; Length = $Match.Length }
        }
    }
    elseif ($Mode -eq 'from') {
        $PatternD = '(?<![\p{L}\d:.,])[сc]\s*(?<h>\d{1,2})(?:[:.](?<m>\d{2}))?(?<hr>' + $HourMark + ')?(?!\d)(?![.:]\d)(?!\s*(?:до|по|-|–|—))'

        foreach ($Match in [regex]::Matches($Line, $PatternD, 'IgnoreCase')) {
            $HasM = $Match.Groups['m'].Success
            $HasHr = $Match.Groups['hr'].Success

            if ((-not $HasM) -and (-not $HasHr)) { continue }

            $H = [int]$Match.Groups['h'].Value
            $M = 0
            if ($HasM) { $M = [int]$Match.Groups['m'].Value }

            if ($H -gt 23 -or $M -gt 59) { continue }

            $TailStart = $Match.Index + $Match.Length
            $Tail = $Line.Substring($TailStart, [Math]::Min(20, $Line.Length - $TailStart))

            if ($Tail -match $NotTimeTailRx) { continue }

            $Result += [pscustomobject]@{ Kind = 'from'; StartMin = (($H * 60) + $M); EndMin = $null; Approx = $Approx; Index = $Match.Index; Length = $Match.Length }
        }
    }
    elseif ($Mode -eq 'at') {
        # Одна точка во времени: "в 14:00", "в 14 часов", "около 7 часов вечера"
        $PatternF = '(?<![\p{L}\d:.,])(?:в|около|к)\s+(?<h>\d{1,2})(?:[:.](?<m>\d{2}))?(?<hr>' + $HourMark + ')?(?!\d)(?![.:]\d)'

        foreach ($Match in [regex]::Matches($Line, $PatternF, 'IgnoreCase')) {
            $HasM = $Match.Groups['m'].Success
            $HasHr = $Match.Groups['hr'].Success

            $TailStart = $Match.Index + $Match.Length
            $Tail = $Line.Substring($TailStart, [Math]::Min(20, $Line.Length - $TailStart))
            $DayPart = [regex]::Match($Tail, '(?i)^\s*(?<d>утра|вечера|дня|ночи)')

            if ((-not $HasM) -and (-not $HasHr) -and (-not $DayPart.Success)) { continue }

            $H = [int]$Match.Groups['h'].Value
            $M = 0
            if ($HasM) { $M = [int]$Match.Groups['m'].Value }

            if ($H -gt 23 -or $M -gt 59) { continue }

            if (Test-SpanOverlap -Index $Match.Index -Length $Match.Length -Spans $DurationSpans) { continue }

            if ($DayPart.Success) {
                if ($H -gt 12) { continue }

                switch ($DayPart.Groups['d'].Value.ToLowerInvariant()) {
                    'вечера' { if ($H -lt 12) { $H += 12 } }
                    'дня' { if ($H -lt 12) { $H += 12 } }
                    'ночи' { if ($H -eq 12) { $H = 0 } }
                }
            }
            elseif ($Tail -match $NotTimeTailRx) { continue }

            $Result += [pscustomobject]@{ Kind = 'at'; StartMin = (($H * 60) + $M); EndMin = $null; Approx = $Approx; Index = $Match.Index; Length = $Match.Length }
        }
    }

    # Один и тот же период могут найти сразу два шаблона - оставляем один
    $Unique = @()
    $SeenKeys = @()

    foreach ($Item in $Result) {
        $Key = '{0}|{1}|{2}' -f $Item.Kind, $Item.StartMin, $Item.EndMin

        if ($SeenKeys -notcontains $Key) {
            $SeenKeys += $Key
            $Unique += $Item
        }
    }

    return @($Unique)
}

# Пересекается ли найденный фрагмент с уже распознанными выражениями о длительности
function Test-SpanOverlap {
    param(
        [int]$Index,
        [int]$Length,
        $Spans
    )

    foreach ($Span in @($Spans)) {
        if (($Index -lt ($Span.Index + $Span.Length)) -and ($Span.Index -lt ($Index + $Length))) {
            return $true
        }
    }

    return $false
}

# Время публикации страницы (если оно есть в разметке с точностью до минут), иначе 0
function Get-ArticlePublishedUnix {
    param(
        [string]$Html
    )

    $Patterns = @(
        '<meta\b[^>]*property\s*=\s*["'']article:published_time["''][^>]*content\s*=\s*["''](?<v>[^"'']+)["'']',
        '<meta\b[^>]*content\s*=\s*["''](?<v>[^"'']+)["''][^>]*property\s*=\s*["'']article:published_time["'']',
        '<meta\b[^>]*itemprop\s*=\s*["'']datePublished["''][^>]*content\s*=\s*["''](?<v>[^"'']+)["'']',
        '<[^>]*itemprop\s*=\s*["'']datePublished["''][^>]*datetime\s*=\s*["''](?<v>[^"'']+)["'']',
        '"datePublished"\s*:\s*"(?<v>[^"]+)"'
    )

    foreach ($Pattern in $Patterns) {
        foreach ($Match in [regex]::Matches($Html, $Pattern, 'IgnoreCase')) {
            $Value = $Match.Groups['v'].Value.Trim()

            # Только дата без времени - не подходит
            if ($Value.Length -lt 16) { continue }

            $Culture = [System.Globalization.CultureInfo]::InvariantCulture

            if ($Value -match '(?:Z|[+-]\d{2}:?\d{2})$') {
                $Parsed = [DateTimeOffset]::MinValue

                if ([DateTimeOffset]::TryParse($Value, $Culture, [System.Globalization.DateTimeStyles]::None, [ref]$Parsed)) {
                    return $Parsed.ToUnixTimeSeconds()
                }
            }
            else {
                # Часовой пояс не указан - считаем, что это время по Крыму
                $Local = [datetime]::MinValue

                if ([datetime]::TryParse($Value, $Culture, [System.Globalization.DateTimeStyles]::None, [ref]$Local)) {
                    return ([DateTimeOffset]::new($Local, [TimeSpan]::FromHours(3))).ToUnixTimeSeconds()
                }
            }
        }
    }

    return 0
}

# Округление до 10 минут как в школе: 21-24 -> 20, 25-29 -> 30, 51 -> 50
function Round-ToTenMinutes {
    param(
        [int]$MinuteOfDay
    )

    return [int]([Math]::Floor(($MinuteOfDay + 5) / 10) * 10)
}

function Format-Clock {
    param(
        [int]$Minutes
    )

    return ('{0:00}:{1:00}' -f [int][Math]::Floor($Minutes / 60), ($Minutes % 60))
}

# "с 09:00 до 17:00" (или коротко "09:00–17:00")
function Format-TimeItem {
    param(
        $Item,
        [bool]$Compact = $false
    )

    if ($Item.Kind -eq 'range') {
        if ($Compact) {
            return ('{0}–{1}' -f (Format-Clock -Minutes $Item.StartMin), (Format-Clock -Minutes $Item.EndMin))
        }

        return ('с {0} до {1}' -f (Format-Clock -Minutes $Item.StartMin), (Format-Clock -Minutes $Item.EndMin))
    }

    if ($Item.Kind -eq 'until') {
        return ('до {0}' -f (Format-Clock -Minutes $Item.EndMin))
    }

    if ($Item.Kind -eq 'from') {
        return ('с {0}' -f (Format-Clock -Minutes $Item.StartMin))
    }

    if ($Item.Kind -eq 'at') {
        return ('в {0}' -f (Format-Clock -Minutes $Item.StartMin))
    }

    return ''
}

# Время одной строки: ВСЕ найденные форматы сразу (полный период, "до 19:00", "с 14:00", "в 14:00").
# Role = off - время отключения, on - время ВКЛЮЧЕНИЯ ("будет восстановлено до 19:00").
# "до 19:00" / "с 14:00" / "в 14:00" берём только если в строке есть слова про отключение или место:
# так "звоните до 18:00" не попадёт в время отключения.
function Get-LineTimes {
    param(
        [string]$Line,
        [bool]$HasPlace = $false
    )

    if ([string]::IsNullOrWhiteSpace($Line)) { return @() }
    if ($Line -match $TimeExcludeRx) { return @() }

    $Ranges = @(Get-LineTimeItems -Line $Line -Mode 'range')
    $Untils = @(Get-LineTimeItems -Line $Line -Mode 'until')
    $Froms = @(Get-LineTimeItems -Line $Line -Mode 'from')
    $Ats = @(Get-LineTimeItems -Line $Line -Mode 'at')

    $IsRestore = [bool]($Line -match $RestoreRx)
    $IsPureRestore = $IsRestore -and (-not ($Line -match $OffCueRx))
    $HasContext = $HasPlace -or $IsRestore -or [bool]($Line -match $OutageCueRx)

    $Result = @()
    $Taken = @()

    foreach ($Item in $Ranges) {
        $Role = 'off'
        if ($IsPureRestore) { $Role = 'on' }

        $Result += [pscustomobject]@{ Kind = $Item.Kind; StartMin = $Item.StartMin; EndMin = $Item.EndMin; Approx = $Item.Approx; Index = $Item.Index; Length = $Item.Length; Role = $Role }
        $Taken += $Item
    }

    if ($HasContext) {
        foreach ($Group in @($Untils, $Froms, $Ats)) {
            foreach ($Item in $Group) {
                # Уже учтено как часть полного периода или другого значения
                if (Test-SpanOverlap -Index $Item.Index -Length $Item.Length -Spans $Taken) { continue }

                $Role = 'off'
                if ($IsRestore) { $Role = 'on' }

                $Result += [pscustomobject]@{ Kind = $Item.Kind; StartMin = $Item.StartMin; EndMin = $Item.EndMin; Approx = $Item.Approx; Index = $Item.Index; Length = $Item.Length; Role = $Role }
                $Taken += $Item
            }
        }
    }

    return @($Result)
}

# Старый интерфейс: список строк "с 09:00 до 17:00" (время отключения, все форматы)
function Get-TimePeriods {
    param(
        [string]$Text
    )

    $Out = @()

    foreach ($Line in @($Text -split "`r`n|`n|`r")) {
        foreach ($Item in @(Get-LineTimes -Line $Line | Where-Object { $_.Role -eq 'off' })) {
            $Formatted = Format-TimeItem -Item $Item

            if ($Out -notcontains $Formatted) {
                $Out += $Formatted
            }
        }
    }

    return @($Out)
}

# Время ВКЛЮЧЕНИЯ: "будет восстановлено до 19:00"
function Get-RestoreTimes {
    param(
        [string]$Text
    )

    $Out = @()

    foreach ($Line in @($Text -split "`r`n|`n|`r")) {
        foreach ($Item in @(Get-LineTimes -Line $Line | Where-Object { $_.Role -eq 'on' })) {
            $Formatted = Format-TimeItem -Item $Item

            if ($Out -notcontains $Formatted) {
                $Out += $Formatted
            }
        }
    }

    return @($Out)
}

function Format-Duration {
    param(
        [int]$Minutes
    )

    if ($Minutes -lt 60) {
        return ('{0} мин' -f $Minutes)
    }

    $Hours = [int][Math]::Floor($Minutes / 60)
    $Rest = $Minutes % 60

    if ($Rest -eq 0) {
        return ('{0} ч' -f $Hours)
    }

    return ('{0} ч {1} мин' -f $Hours, $Rest)
}

# Длительность словами. Понимает:
#   "в течение 2 часов", "на 2 часа", "займёт около 40 минут"  - точная
#   "до 6 часов" (если рядом "света не будет" и т.п.)           - не дольше
#   "не менее 2 часов"                                          - не меньше
#   "от 3 до 6 часов", "3-6 часов", "от 30 минут до 2 часов"    - от и до
# Возвращает все найденные выражения вместе с их положением в строке
# (чтобы "до 6 часов" не принималось за время суток).
function Get-LineDurationMatches {
    param(
        [string]$Line
    )

    $Result = @()

    if ([string]::IsNullOrWhiteSpace($Line)) { return @() }
    if ($Line -match $TimeExcludeRx) { return @() }

    $HasCue = [bool]($Line -match $DurationCueRx)
    $Unit = 'час\p{L}*|ч(?![\p{L}\d])|мин\p{L}*'
    $DayPartRx = '(?i)^\s*(?:утра|вечера|дня|ночи)'

    # 1. Диапазон: "от 3 до 6 часов", "3-6 часов", "от 30 минут до 2 часов"
    $RangePattern = '(?i)(?<![\p{L}\d.,:])(?<from>от\s+)?(?<n1>\d{1,2}(?:[.,]\d)?)\s*(?<u1>' + $Unit + ')?\s*(?<sep>до|-|–|—)\s*(?<n2>\d{1,2}(?:[.,]\d)?)\s*(?<u2>' + $Unit + ')'

    foreach ($Match in [regex]::Matches($Line, $RangePattern)) {
        $HasFrom = $Match.Groups['from'].Success
        $Separator = $Match.Groups['sep'].Value

        # "с 3 до 6 часов" - это время суток; как длительность читаем только "от 3 до 6 часов"
        if (($Separator -eq 'до') -and (-not $HasFrom)) { continue }

        $Before = $Line.Substring(0, $Match.Index)

        if ((-not $HasFrom) -and ($Before -match '(?i)(?<![\p{L}])[сc]\s*$')) { continue }

        $TailStart = $Match.Index + $Match.Length
        $Tail = $Line.Substring($TailStart, [Math]::Min(14, $Line.Length - $TailStart))

        if ($Tail -match $DayPartRx) { continue }

        $Unit2 = $Match.Groups['u2'].Value
        $Unit1 = $Match.Groups['u1'].Value
        if (-not $Unit1) { $Unit1 = $Unit2 }

        $N1 = [double]($Match.Groups['n1'].Value -replace ',', '.')
        $N2 = [double]($Match.Groups['n2'].Value -replace ',', '.')

        $Min1 = $N1 * 60
        if ($Unit1 -match '(?i)^мин') { $Min1 = $N1 }

        $Min2 = $N2 * 60
        if ($Unit2 -match '(?i)^мин') { $Min2 = $N2 }

        if (($Min1 -lt 5) -or ($Min2 -le $Min1) -or ($Min2 -gt 4320)) { continue }

        $Result += [pscustomobject]@{
            Index = $Match.Index
            Length = $Match.Length
            Item = [pscustomobject]@{
                Kind = 'range'
                MinMinutes = [int][Math]::Round($Min1)
                Minutes = [int][Math]::Round($Min2)
                Approx = [bool]($Line -match '(?i)ориентировочн|примерн|около')
            }
        }
    }

    # 1б. "Ориентировочное время отключения - 3 часа", "продолжительность отключения: 4 часа", "срок - 2 часа"
    $LabelPattern = '(?i)(?<lab>(?:ориентировочн\p{L}*|примерн\p{L}*|предварительн\p{L}*|расч[её]тн\p{L}*|планируем\p{L}*|максимальн\p{L}*)\s+)?(?:время|продолжительность|длительность|срок)(?:\s+\p{L}+){0,3}?\s*(?:[-–—:]|составит|составляет|будет|равна|равен)?\s*(?<a>(?:около|примерно|до|не\s+более|не\s+менее|ориентировочно)\s+)?(?<n>\d{1,2}(?:[.,]\d)?)\s*(?<u>' + $Unit + ')'

    foreach ($Match in [regex]::Matches($Line, $LabelPattern)) {
        $Inside = $false

        foreach ($Known in $Result) {
            if (($Match.Index -lt ($Known.Index + $Known.Length)) -and ($Known.Index -lt ($Match.Index + $Match.Length))) {
                $Inside = $true
            }
        }

        if ($Inside) { continue }

        $Lead = ($Match.Groups['a'].Value -replace '\s+', ' ').Trim().ToLowerInvariant()
        $Number = [double]($Match.Groups['n'].Value -replace ',', '.')
        $IsMinutes = $Match.Groups['u'].Value -match '(?i)^мин'

        $Minutes = $Number * 60
        if ($IsMinutes) { $Minutes = $Number }

        $TailStart = $Match.Index + $Match.Length
        $Tail = $Line.Substring($TailStart, [Math]::Min(14, $Line.Length - $TailStart))

        if ($Tail -match $DayPartRx) { continue }
        if (($Minutes -lt 5) -or ($Minutes -gt 4320)) { continue }

        $Kind = 'exact'
        if ($Lead -in @('до', 'не более')) { $Kind = 'upper' }
        if ($Lead -eq 'не менее') { $Kind = 'lower' }

        $Result += [pscustomobject]@{
            Index = $Match.Index
            Length = $Match.Length
            Item = [pscustomobject]@{
                Kind = $Kind
                MinMinutes = 0
                Minutes = [int][Math]::Round($Minutes)
                Approx = [bool]($Match.Groups['lab'].Success -or ($Lead -in @('около', 'примерно', 'ориентировочно')))
            }
        }
    }

    # 2. Одно значение: "в течение 2 часов", "до 6 часов", "не менее 2 часов\"
    $Pattern = '(?i)(?<p>в\s+течени[ие]|продолжительност\p{L}*(?:\s+работ)?|займ[её]т|займут|продлится|продлятся|будет\s+продолжаться|будут\s+продолжаться|длится|продолжится|потребуется|на\s+срок|не\s+более|не\s+менее|ориентировочно|примерно|около|на|до)\s+(?<a>(?:около|примерно|до|не\s+более)\s+)?(?<n>\d{1,2}(?:[.,]\d)?)\s*(?<u>' + $Unit + ')'

    foreach ($Match in [regex]::Matches($Line, $Pattern)) {
        # Уже учтено как часть диапазона
        $Inside = $false

        foreach ($Known in $Result) {
            if (($Match.Index -lt ($Known.Index + $Known.Length)) -and ($Known.Index -lt ($Match.Index + $Match.Length))) {
                $Inside = $true
            }
        }

        if ($Inside) { continue }

        $Prefix = ($Match.Groups['p'].Value -replace '\s+', ' ').ToLowerInvariant()
        $Lead = ($Match.Groups['a'].Value -replace '\s+', ' ').Trim().ToLowerInvariant()

        # "с 3 до 6 часов": здесь "до" - часть периода времени суток, а не длительность
        if ($Prefix -eq 'до') {
            $BeforeText = $Line.Substring(0, $Match.Index)

            if ($BeforeText -match '(?i)(?<![\p{L}])[сc]\s*\d{1,2}(?:[:.]\d{2})?\s*(?:ч\p{L}*\.?)?\s*$') { continue }
        }
        $Number = [double]($Match.Groups['n'].Value -replace ',', '.')
        $IsMinutes = $Match.Groups['u'].Value -match '(?i)^мин'

        $Minutes = $Number * 60
        if ($IsMinutes) { $Minutes = $Number }

        # "на 10 часов утра", "до 6 часов утра" - это время суток
        $TailStart = $Match.Index + $Match.Length
        $Tail = $Line.Substring($TailStart, [Math]::Min(14, $Line.Length - $TailStart))

        if ($Tail -match $DayPartRx) { continue }

        $Kind = 'exact'
        if (($Prefix -in @('до', 'не более')) -or ($Lead -in @('до', 'не более'))) { $Kind = 'upper' }
        if ($Prefix -eq 'не менее') { $Kind = 'lower' }

        # "до 19 часов" - время суток. "до 6 часов" - длительность, если число небольшое
        # или рядом слова вроде "света не будет".
        if (($Prefix -eq 'до') -and (-not $IsMinutes)) {
            if ($Number -gt 12) { continue }
            if (($Number -gt 8) -and (-not $HasCue)) { continue }
        }

        if (($Prefix -eq 'на') -and (-not $IsMinutes) -and ($Number -gt 12)) { continue }

        # "ориентировочно 3 часа" - длительность; "около 14 часов" - скорее время суток
        $ApproxPrefix = $Prefix -in @('ориентировочно', 'примерно', 'около')
        if ($ApproxPrefix -and (-not $IsMinutes) -and ($Number -gt 12)) { continue }
        if (($Minutes -lt 5) -or ($Minutes -gt 4320)) { continue }

        $Result += [pscustomobject]@{
            Index = $Match.Index
            Length = $Match.Length
            Item = [pscustomobject]@{
                Kind = $Kind
                MinMinutes = 0
                Minutes = [int][Math]::Round($Minutes)
                Approx = [bool](($Lead -in @('около', 'примерно')) -or $ApproxPrefix)
            }
        }
    }

    return @($Result)
}

# Первое найденное выражение о длительности (или $null)
function Get-LineDuration {
    param(
        [string]$Line
    )

    $Found = @(Get-LineDurationMatches -Line $Line)

    if ($Found.Count -eq 0) { return $null }

    return $Found[0].Item
}

function Format-DurationItem {
    param(
        $Item
    )

    if ($null -eq $Item) { return '' }

    if ($Item.Kind -eq 'range') {
        # "от 3 до 6 ч" (если оба значения в целых часах), иначе "от 30 мин до 2 ч"
        if ((($Item.MinMinutes % 60) -eq 0) -and (($Item.Minutes % 60) -eq 0) -and ($Item.MinMinutes -ge 60)) {
            return ('от {0} до {1} ч' -f ($Item.MinMinutes / 60), ($Item.Minutes / 60))
        }

        return ('от {0} до {1}' -f (Format-Duration -Minutes $Item.MinMinutes), (Format-Duration -Minutes $Item.Minutes))
    }

    $Text = Format-Duration -Minutes $Item.Minutes

    if ($Item.Kind -eq 'upper') { return ('до ' + $Text) }
    if ($Item.Kind -eq 'lower') { return ('от ' + $Text) }
    if ($Item.Approx) { return ('около ' + $Text) }

    return $Text
}

# Если известно, когда выключат ("в 14:00") и на сколько ("3 часа"), считаем, когда включат
function Get-EstimatedEnd {
    param(
        $Times,
        $DurationItem
    )

    $Times = @($Times)

    if (($Times.Count -ne 1) -or ($null -eq $DurationItem)) { return '' }
    if (@('from', 'at') -notcontains $Times[0].Kind) { return '' }
    if ($DurationItem.Kind -ne 'exact') { return '' }

    $End = ($Times[0].StartMin + $DurationItem.Minutes) % 1440

    return ('около ' + (Format-Clock -Minutes $End))
}

# Длительность: считаем по периоду "с 09:00 до 17:00" (8 ч) или берём из текста ("на 2 часа")
function Get-DurationText {
    param(
        $Times,
        $DurationItem
    )

    $Times = @($Times)

    # Если в тексте прямо сказано, сколько не будет света ("до 6 часов"), это важнее длины окна работ
    if ($null -ne $DurationItem) {
        return (Format-DurationItem -Item $DurationItem)
    }

    # Иначе считаем по периоду "с 09:00 до 17:00"
    if (($Times.Count -eq 1) -and ($Times[0].Kind -eq 'range')) {
        $Span = ($Times[0].EndMin - $Times[0].StartMin + 1440) % 1440
        return (Format-Duration -Minutes $Span)
    }

    return ''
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
        $script:SettlementKeyIndex = $null
        $script:SettlementStemIndex = $null
        $script:AliasRegexCache = $null

        # Названия и синонимы сортируем один раз (самые длинные первыми), а не при каждой проверке
        foreach ($Entry in $script:SettlementDirectory) {
            $AliasList = @()

            foreach ($Alias in (@($Entry.name) + @($Entry.aliases))) {
                if (-not [string]::IsNullOrWhiteSpace([string]$Alias)) {
                    $AliasList += [string]$Alias
                }
            }

            $AliasList = @($AliasList | Sort-Object -Property @{ Expression = { $_.Length }; Descending = $true } -Unique)
            $Entry | Add-Member -NotePropertyName AliasList -NotePropertyValue $AliasList -Force
        }

        Write-Host ('Settlement directory loaded: {0}' -f @($script:SettlementDirectory).Count)
        return @($script:SettlementDirectory)
    }
    catch {
        Write-Warning ('Не удалось прочитать settlements.json: {0}. Используется прежнее распознавание.' -f $_.Exception.Message)
        $script:SettlementDirectory = @()
        return @()
    }
}

# Ключ для сравнения названий: без регистра, знаков и различий "е/ё"
function Get-DirectoryKey {
    param(
        [string]$Text
    )

    return ((Get-NormalizedKey -Text $Text) -replace 'ё', 'е')
}

# Название (и каждый синоним) -> записи справочника. Нужно для списков без слов "село", "город".
function Get-SettlementKeyIndex {
    if ($null -ne $script:SettlementKeyIndex) {
        return $script:SettlementKeyIndex
    }

    $Index = @{}

    foreach ($Entry in @(Get-SettlementDirectory)) {
        foreach ($Alias in @($Entry.AliasList)) {
            $Key = Get-DirectoryKey -Text ([string]$Alias)

            if (-not $Key) { continue }

            if (-not $Index.ContainsKey($Key)) {
                $Index[$Key] = @()
            }

            if ($Index[$Key] -notcontains $Entry) {
                $Index[$Key] += $Entry
            }
        }
    }

    $script:SettlementKeyIndex = $Index

    return $Index
}

function Get-DirectoryPlaceMentions {
    param(
        [string]$Source,
        [string[]]$Lines
    )

    $Items = @()
    $Directory = @(Get-SettlementDirectory)

    foreach ($Entry in $Directory) {
        $Aliases = @($Entry.AliasList)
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
        $NameKey = Get-DirectoryKey -Text $DisplayName
        $KeyIndex = Get-SettlementKeyIndex
        $Ambiguous = $KeyIndex.ContainsKey($NameKey) -and (@($KeyIndex[$NameKey]).Count -gt 1)

        if ((-not $Ambiguous) -and (-not [string]::IsNullOrWhiteSpace([string]$Entry.admin))) {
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
# СПИСКИ НАСЕЛЁННЫХ ПУНКТОВ ("В населённых пунктах: Мирное, Ореховка, ...")
# ============================================================

# Эта строка - продолжение списка (названия через запятую или одно короткое название)?
function Test-ListLine {
    param(
        [string]$Line
    )

    if ($Line.Length -gt 800) { return $false }
    if ($Line -match $AddressHeaderRx) { return $false }

    # В списке названий нет слов про отключение, время и обычных предложений
    if ($Line -match '(?i)отключ|электро|будет|будут|просим|информ|ориентиров|время|года|числа|телефон|уважаем') { return $false }

    if (@($Line -split '[,;]').Count -ge 2) { return $true }

    return ($Line.Length -le 40)
}

# Знак вида населённого пункта по записям справочника ("с.", "г.", "пгт", "пос."); если виды разные - без знака
function Get-KindPrefix {
    param(
        $Entries
    )

    $Kinds = @(@($Entries) | ForEach-Object { [string]$_.kind } | Select-Object -Unique)

    if ($Kinds.Count -ne 1) { return '' }

    switch ($Kinds[0]) {
        'city' { return 'г.' }
        'urban_settlement' { return 'пгт' }
        'settlement' { return 'пос.' }
        'village' { return 'с.' }
    }

    return ''
}

# Индекс по первым трём буквам названий: чтобы искать названия с падежами ("Джанкоя", "в Мирном"),
# не перебирая весь справочник
function Get-SettlementStemIndex {
    if ($null -ne $script:SettlementStemIndex) {
        return $script:SettlementStemIndex
    }

    $Index = @{}

    foreach ($Entry in @(Get-SettlementDirectory)) {
        foreach ($Alias in @($Entry.AliasList)) {
            $Key = Get-DirectoryKey -Text ([string]$Alias)

            if ($Key.Length -lt 3) { continue }

            $Prefix = $Key.Substring(0, 3)

            if (-not $Index.ContainsKey($Prefix)) {
                $Index[$Prefix] = @()
            }

            $Index[$Prefix] += [pscustomobject]@{ Entry = $Entry; Alias = [string]$Alias }
        }
    }

    $script:SettlementStemIndex = $Index

    return $Index
}

# Шаблон одного названия со всеми падежами; "Симферополь" подходит к "в Симферополе", но НЕ к улице "Симферопольская"
function Get-AliasRegex {
    param(
        [string]$Alias
    )

    if ($null -eq $script:AliasRegexCache) {
        $script:AliasRegexCache = @{}
    }

    if (-not $script:AliasRegexCache.ContainsKey($Alias)) {
        $Patterns = @(Get-AreaPatterns -Area $Alias)
        $Regex = $null

        if ($Patterns.Count -gt 0) {
            $Regex = [regex]::new('^(?:' + $Patterns[0] + ')$', 'IgnoreCase')
        }

        $script:AliasRegexCache[$Alias] = $Regex
    }

    return $script:AliasRegexCache[$Alias]
}

# Записи справочника для названия: сначала точное совпадение (с синонимами), потом с падежами
function Find-SettlementEntries {
    param(
        [string]$Token
    )

    $Key = Get-DirectoryKey -Text $Token

    if ($Key.Length -lt 3) { return @() }

    $Exact = Get-SettlementKeyIndex

    if ($Exact.ContainsKey($Key)) {
        return @($Exact[$Key])
    }

    $Stem = Get-SettlementStemIndex
    $Prefix = $Key.Substring(0, 3)

    if (-not $Stem.ContainsKey($Prefix)) { return @() }

    $Found = @()

    foreach ($Candidate in @($Stem[$Prefix])) {
        $Regex = Get-AliasRegex -Alias $Candidate.Alias

        if (($null -ne $Regex) -and $Regex.IsMatch($Token)) {
            if ($Found -notcontains $Candidate.Entry) {
                $Found += $Candidate.Entry
            }
        }
    }

    return @($Found)
}

# Место из явного упоминания ("в селе Мирном", "с. Мирное"): если оно есть в справочнике,
# берём правильное название и знак из справочника ("с. Мирное")
function New-SettlementItem {
    param(
        [string]$RawName,
        [string]$Prefix
    )

    $Name = ConvertTo-NameCase -Text $RawName
    $Entries = @(Find-SettlementEntries -Token $Name)

    if ($Entries.Count -gt 0) {
        $Canonical = [string]$Entries[0].name
        $KindPrefix = Get-KindPrefix -Entries $Entries

        if (-not $KindPrefix) { $KindPrefix = $Prefix }

        return [pscustomobject]@{ Prio = 1; Text = (('{0} {1}' -f $KindPrefix, $Canonical).Trim()); Name = $Canonical }
    }

    return [pscustomobject]@{ Prio = 1; Text = (('{0} {1}' -f $Prefix, $Name).Trim()); Name = $Name }
}

# Названия через запятую -> населённые пункты. Решает справочник (с синонимами и падежами):
#  heading  - стоит перед словом "улицы:" ("Изумрудное, Джанкой – улицы: ..."): берём и неизвестные названия;
#  list     - внутри списка после "В населённых пунктах:": берём и неизвестные названия;
#  majority - всё остальное: берём, только если большая часть названий есть в справочнике.
# Названия, похожие на улицы ("Заводская", "Симферопольская", "Джанкойская", "Ленина"), как неизвестные не принимаются.
function Resolve-SettlementTokens {
    param(
        [string]$Text,
        [string]$Mode
    )

    $Tokens = @()

    foreach ($Raw in ($Text -split ',')) {
        $Token = ($Raw -replace '\([^)]*\)', ' ')
        $Token = ($Token -replace '\s+', ' ').Trim(' ', '.', ':', '–', '—', '-')
        $Token = $Token -replace '(?i)^(?:в|во|на|для|из)\s+', ''
        $Token = $Token -replace '(?i)^(?:с|г|пгт|пос|мкр|д)\.\s*', ''
        $Token = $Token -replace '(?i)^(?:село|селе|город|городе|посёлок|посёлке|поселок|поселке|пгт|микрорайон)\s+', ''
        $Token = ($Token -replace '\s+', ' ').Trim()

        if (($Token.Length -lt 3) -or ($Token.Length -gt 40)) { continue }
        if ($Token -match '\d') { continue }
        if ($Token -match '(?i)^(?:другие|прочие|остальные|и\s+др)') { continue }

        $Tokens += $Token
    }

    if ($Tokens.Count -eq 0) { return @() }

    $Resolved = @()

    foreach ($Token in $Tokens) {
        $Entries = @(Find-SettlementEntries -Token $Token)

        if ($Entries.Count -gt 0) {
            $Prefix = Get-KindPrefix -Entries $Entries
            $Display = [string]$Entries[0].name

            if ($Prefix) { $Display = '{0} {1}' -f $Prefix, $Display }

            $Resolved += [pscustomobject]@{ Text = $Display; InDirectory = $true }
        }
        elseif (
            ($Mode -ne 'majority') -and
            ($Token -cmatch '^\p{Lu}[\p{L}\-]+(?:[ \t]+\p{Lu}[\p{L}\-]+){0,2}$') -and
            ($Token -notmatch '(?i)(?:(?:ск|цк)(?:ая|ой|ую|ий|ого|ие|их)|(?:ов|ев|ёв|ин|ын)(?:а|ой|ым)?|ого|его|ная|ной|ний|ный|ая|яя|ой|ий|ый)$')
        ) {
            # Названия нет в справочнике, но оно стоит там, где перечисляют населённые пункты
            $Resolved += [pscustomobject]@{ Text = (ConvertTo-NameCase -Text $Token); InDirectory = $false }
        }
    }

    if ($Mode -eq 'majority') {
        $Hits = @($Resolved | Where-Object { $_.InDirectory })

        if (($Hits.Count / [double]$Tokens.Count) -lt 0.6) { return @() }

        return @($Hits | ForEach-Object { $_.Text })
    }

    return @($Resolved | ForEach-Object { $_.Text })
}

# Названия населённых пунктов из одной строки. State помнит, где мы: внутри списка ("В населённых пунктах:")
# или внутри блока улиц. Строка делится по точке с запятой на части, и каждая часть читается отдельно:
#  - перед "улицы:" / "переулки:" - населённые пункты (названия блока); после - улицы, их пропускаем;
#    но чтение на этом НЕ заканчивается: следующий посёлок или город в той же строке и на следующих строках найдётся;
#  - в блоке улиц отдельные названия, которых нет в справочнике, считаются улицами.
function Get-SettlementListLine {
    param(
        [string]$Line,
        $State
    )

    if ([string]::IsNullOrWhiteSpace($Line)) { return @() }

    $StreetHeaderRx = '(?i)[\s–—-]*(?:улиц\p{L}*|переул\p{L}*|проспект\p{L}*|бульвар\p{L}*|проезд\p{L}*|набережн\p{L}*|тупик\p{L}*)\s*:'
    $Work = $Line
    $Header = [regex]::Match($Line, $SettlementListHeaderRx)

    if ($Header.Success) {
        # "В населённых пунктах:" - дальше идёт список населённых пунктов
        $State.Active = $true
        $State.InAddr = $false
        $Work = $Header.Groups['rest'].Value
    }
    elseif ($Line -match $AddressBlockEndRx) {
        $State.InAddr = $false
    }

    if ([string]::IsNullOrWhiteSpace($Work)) { return @() }

    $Result = @()

    foreach ($Segment in ($Work -split ';')) {
        $Text = $Segment.Trim()

        if (-not $Text) { continue }

        $Cut = [regex]::Match($Text, $StreetHeaderRx)

        if ($Cut.Success) {
            $Before = $Text.Substring(0, $Cut.Index)

            if (-not [string]::IsNullOrWhiteSpace($Before)) {
                $Result += @(Resolve-SettlementTokens -Text $Before -Mode 'heading')
            }

            $State.InAddr = $true
            $State.Active = $false
            continue
        }

        if ($State.Active -and (Test-ListLine -Line $Text)) {
            $Result += @(Resolve-SettlementTokens -Text $Text -Mode 'list')
            continue
        }

        if ($State.Active) { $State.Active = $false }

        # Остальное: берём, только если названия подтверждены справочником
        $MinTokens = 3
        if ($State.InAddr) { $MinTokens = 1 }

        if (@($Text -split ',').Count -ge $MinTokens) {
            $Result += @(Resolve-SettlementTokens -Text $Text -Mode 'majority')
        }
    }

    return @($Result)
}

# Все названия из списков населённых пунктов во всём тексте
function Get-ListPlaceMentions {
    param(
        [string[]]$Lines
    )

    $State = [pscustomobject]@{ Active = $false; InAddr = $false }
    $Items = @()

    foreach ($Line in $Lines) {
        foreach ($Text in @(Get-SettlementListLine -Line ([string]$Line) -State $State)) {
            $Items += [pscustomobject]@{
                Prio = 1
                Text = $Text
                Name = ($Text -replace '^(?:г\.|с\.|пгт|пос\.|мкр\.)\s+', '')
            }
        }
    }

    return @($Items)
}

# ============================================================
# ВАЖНОЕ ДЛЯ ШАПКИ: МЕСТО, ПРИЧИНА, ТЕЛЕФОНЫ, ДАТА
# ============================================================

# Места: "в селе Веселое", "городского округа Судак", "Белогорском районе", списки "г. Симферополь"
function Get-PlaceList {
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
        $Items += New-SettlementItem -RawName $Match.Groups['n'].Value -Prefix $Kinds[$Match.Groups['k'].Value.ToLowerInvariant()]
    }

    $P2 = '(?<![\p{L}/])(?<k>(?i:с\.|г\.|пгт\.?|пос\.))[ \t]*(?<n>' + $Name + ')'

    foreach ($Match in [regex]::Matches($Source, $P2)) {
        $K = $Match.Groups['k'].Value.ToLowerInvariant().TrimEnd('.')

        if ($K -ne 'пгт') {
            $K = $K + '.'
        }

        $Items += New-SettlementItem -RawName $Match.Groups['n'].Value -Prefix $K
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
    # Списки вида "В населённых пунктах: Мирное, Ореховка, ..." (идут первыми: порядок как в тексте)
    $Items += @(Get-ListPlaceMentions -Lines $Lines)

    $Items += @(Get-DirectoryPlaceMentions -Source $Source -Lines $Lines)

    # Списки территорий в тексте
    $AreaLines = @($Lines | Where-Object { (Test-AreaLine -Line $_) -and ($_ -notmatch 'район|округ') -and ($_ -notmatch '[,:;]|(?<![\p{L}])ул(?:иц|\.)') })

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

    # Сортировка по приоритету с сохранением исходного порядка (без Sort-Object -Stable, он есть только в PowerShell 6+)
    foreach ($Item in ($Items | Sort-Object -Property @{ Expression = { $_.Prio } }, @{ Expression = { [array]::IndexOf($Items, $_) } })) {
        $Key = Get-NormalizedKey -Text $Item.Text
        $NameKey = Get-NormalizedKey -Text $Item.Name

        if ($SeenKeys -contains $Key) { continue }

        # "г.о. Судак" не нужен, если уже есть "г. Судак"
        if (($Item.Prio -eq 3) -and ($SettlementNames -contains $NameKey)) { continue }

        $SeenKeys += $Key
        $Out += $Item.Text
    }

    # "Белоглинка" (из справочника без знака вида) и "с. Белоглинка" (из текста) - одно место
    return @(Merge-Places -First $Out)
}

# Места одной строкой для шапки: сначала населённые пункты (до трёх, остальные - "и ещё N"),
# потом районы и округа. N считается только по населённым пунктам.
function Format-PlaceSummary {
    param(
        [string[]]$Places,
        [int]$MaxShown = 3
    )

    $Places = @(Merge-Places -First @($Places | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }))
    $Areas = @($Places | Where-Object { $_ -match 'район|округ|^г\.о\.' })
    $Towns = @($Places | Where-Object { $_ -notmatch 'район|округ|^г\.о\.' })
    $Out = @()

    if ($Towns.Count -gt ($MaxShown + 1)) {
        $Out += @($Towns | Select-Object -First $MaxShown)
        $Out += ('и ещё {0}' -f ($Towns.Count - $MaxShown))

        # Населённых пунктов много: районы и округа в шапку не выносим, это лишнее
        return ($Out -join ', ')
    }

    $Out += $Towns

    # Район или округ называем, только если населённых пунктов нет совсем: иначе он уже
    # есть в заголовке публикации и в шапке только лишний
    if ($Towns.Count -eq 0) {
        $Out += @($Areas | Select-Object -First 2)
    }

    return ($Out -join ', ')
}

function Get-PlaceMentions {
    param(
        [string]$Title,
        [string]$Text,
        [string[]]$Lines
    )

    return (Format-PlaceSummary -Places @(Get-PlaceList -Title $Title -Text $Text -Lines $Lines))
}

# Ключ места без знака вида: "с. Мирное", "Мирное" и "мирное" - одно и то же
function Get-PlaceNameKey {
    param(
        [string]$Text
    )

    $Name = ($Text -replace '^\s*(?:г\.|с\.|пгт\.?|пос\.|мкр\.)\s*', '')

    return (Get-DirectoryKey -Text $Name)
}

# Список мест без повторов: одно место - один раз; вариант со знаком вида ("с. Мирное") лучше, чем без знака ("Мирное")
function Merge-Places {
    param(
        [string[]]$First,
        [string[]]$Second
    )

    $Out = @()
    $Keys = @()

    $Parts = @()

    foreach ($Raw in (@($First) + @($Second))) {
        if ([string]::IsNullOrWhiteSpace($Raw)) { continue }

        # Если в одном "месте" перечислено несколько ("с. Мирное, с. Белоглинка"), делим на отдельные
        foreach ($Piece in ([string]$Raw -split ',')) {
            if (-not [string]::IsNullOrWhiteSpace($Piece)) { $Parts += $Piece.Trim() }
        }
    }

    foreach ($Item in $Parts) {
        $Key = Get-PlaceNameKey -Text $Item
        $Index = [array]::IndexOf($Keys, $Key)

        if ($Index -lt 0) {
            $Keys += $Key
            $Out += $Item
        }
        elseif (($Out[$Index] -notmatch '^(?:г\.|с\.|пгт|пос\.|мкр\.)') -and ($Item -match '^(?:г\.|с\.|пгт|пос\.|мкр\.)')) {
            $Out[$Index] = $Item
        }
    }

    return @($Out)
}

# Объединение двух списков без повторов, порядок сохраняется
function Merge-UniqueStrings {
    param(
        [string[]]$First,
        [string[]]$Second,
        [int]$Max = 0
    )

    $Out = @()

    foreach ($Item in (@($First) + @($Second))) {
        if ((-not [string]::IsNullOrWhiteSpace($Item)) -and ($Out -notcontains $Item)) {
            $Out += $Item
        }
    }

    if ($Max -gt 0) {
        $Out = @($Out | Select-Object -First $Max)
    }

    return @($Out)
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
            $DaysText = (@($Runs[0..($Runs.Count - 2)]) -join ', ') + ' и ' + $Runs[-1]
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
# РАСПИСАНИЕ ОТКЛЮЧЕНИЙ: КОГДА, НА СКОЛЬКО, ГДЕ
# ============================================================

# "25 ноября 2026 (среда) · 09:00–17:00 · 8 ч"
function Format-GroupWhen {
    param(
        $Group
    )

    $Parts = @()

    if (@($Group.Dates | Where-Object { $null -ne $_ }).Count -gt 0) {
        $Parts += (@(Format-DateLabel -DateText (@($Group.Dates) -join ', ')) -join ' / ')
    }

    if ($Group.Time) { $Parts += [string]$Group.Time }
    if ($Group.Duration) { $Parts += [string]$Group.Duration }

    return ($Parts -join ' · ')
}

# Строка без территории, но с адресами (улицы, дома) - продолжение предыдущего блока
function Test-AddressContinuation {
    param(
        [string]$Line
    )

    if ($Line -match $AddressHeaderRx) { return $true }
    if ($Line -match ('(?i)(?<![\p{L}\p{Nd}])' + $StreetTypeRx + '(?![\p{L}])')) { return $true }

    $Commas = ([regex]::Matches($Line, '[,;]')).Count

    # Перечисление через запятую, без обычных предложений
    if (($Commas -ge 2) -and ($Line.Length -le 600) -and ($Line -notmatch '[\p{Ll}]{3,}[.!?]\s+\p{Lu}')) { return $true }

    # Одно название ("Киевская", "Ленина 5")
    if ($Line -match '^\s*\p{Lu}[\p{L}\-]+(?:\s+\d[\d\-/\p{L}]*)?\s*$') { return $true }

    return $false
}

# Короткий нейтральный подзаголовок ("Адреса:") - дату и время не сбрасывает.
# Подзаголовок про другой раздел ("Аварийные отключения:") - сбрасывает.
function Test-NeutralHeading {
    param(
        [string]$Line
    )

    if ($Line.Length -gt 70) { return $false }
    if ($Line -notmatch ':\s*$') { return $false }
    if ($Line -match '\d') { return $false }
    if ($Line -match $SectionChangeRx) { return $false }

    return $true
}

# Разбирает публикацию по блокам: заголовки с датой и временем, дальше территории и улицы.
# Каждой территории достаётся её дата и время. Правила, чтобы дата и время не "перетекали" не туда:
#  - у территории своя дата -> время из предыдущего блока ей не передаётся;
#  - обычный абзац или заголовок другого раздела ("Аварийные отключения:") обнуляет контекст;
#  - территории, для которых время не определилось, показываются отдельно ("время не указано").
# Форматы времени ("с 9 до 17", "до 19:00", "с 14:00", "в 14:00") разбираются в каждой строке отдельно.
function Get-OutageSchedule {
    param(
        [string]$Title,
        [string[]]$Lines,
        [datetime]$RefDate,
        [long]$PublishedUnix = 0
    )

    $DocLines = @($Lines | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    $AllLines = @()

    if ($Title) { $AllLines += $Title }

    $AllLines += $DocLines

    $CtxDates = @()
    $CtxTimes = @()
    $CtxDuration = $null
    $CtxNow = $false
    $Entries = New-Object System.Collections.Generic.List[object]
    $Cur = $null
    $AllDateItems = @()
    $AllTimeItems = @()
    $RestoreItems = @()
    $AllDurations = @()
    $AllPlaces = @()
    $NowFlag = $false
    $ApproxFlag = $false
    $InAddr = $false
    $LineNo = 0
    $ListState = [pscustomobject]@{ Active = $false; InAddr = $false }
    $PresentAny = $false

    foreach ($Line in $AllLines) {
        $LineNo++
        $IsTitle = ([bool]$Title) -and ($LineNo -eq 1)

        if ($Line -match $AddressHeaderRx) {
            $InAddr = $true
        }
        elseif ($Line -match $AddressBlockEndRx) {
            $InAddr = $false
        }

        $DateItems = @(Get-LineDateItems -Line $Line -InAddressBlock $InAddr -RefDate $RefDate -LineNumber $LineNo)
        $AllDateItems += $DateItems
        $DateStrings = @(ConvertTo-DateStringList -Items $DateItems -RefDate $RefDate)
        $HasOwnDate = $DateStrings.Count -gt 0

        # Заголовок только задаёт дату/время для следующих строк; территории ищем в тексте
        $Places = @()

        if (-not $IsTitle) {
            $Places = @(Get-PlaceList -Title '' -Text $Line -Lines @($Line))

            foreach ($ListPlace in @(Get-SettlementListLine -Line $Line -State $ListState)) {
                if ($Places -notcontains $ListPlace) { $Places += $ListPlace }
            }
        }

        foreach ($Place in $Places) {
            if ($AllPlaces -notcontains $Place) { $AllPlaces += $Place }
        }

        $LineAll = @(Get-LineTimes -Line $Line -HasPlace ($Places.Count -gt 0))
        $LineTimes = @($LineAll | Where-Object { $_.Role -eq 'off' })
        $LineRestore = @($LineAll | Where-Object { $_.Role -eq 'on' })
        $LineDuration = Get-LineDuration -Line $Line
        $Present = ($Line -match $PresentRx) -and ($Line -notmatch $FutureRx)
        if ($Present) { $PresentAny = $true }

        foreach ($Item in $LineTimes) {
            $AllTimeItems += $Item
            if ($Item.Approx) { $ApproxFlag = $true }
        }

        foreach ($Item in $LineRestore) { $RestoreItems += $Item }

        if ($null -ne $LineDuration) { $AllDurations += $LineDuration }
        if ($Present -and ($LineTimes.Count -gt 0)) { $NowFlag = $true }

        if ($Places.Count -eq 0) {
            # Строка без территорий: новая дата / новое время / продолжение списка улиц / абзац
            if ($HasOwnDate) {
                $CtxDates = $DateStrings
                $CtxTimes = @()
                $CtxDuration = $null
                $CtxNow = $false
                $Cur = $null
            }

            if ($LineTimes.Count -gt 0) {
                $CtxTimes = $LineTimes
                $CtxNow = $Present
            }

            if ($null -ne $LineDuration) { $CtxDuration = $LineDuration }

            $Informative = $HasOwnDate -or ($LineTimes.Count -gt 0) -or ($LineRestore.Count -gt 0) -or ($null -ne $LineDuration)

            if (-not $Informative) {
                if (($null -ne $Cur) -and (Test-AddressContinuation -Line $Line)) {
                    $Cur.Lines += $Line
                }
                elseif (Test-NeutralHeading -Line $Line) {
                    # подзаголовок вроде "Адреса:" - контекст остаётся
                }
                else {
                    # обычный абзац или другой раздел - прежние дату и время дальше не переносим
                    $CtxDates = @()
                    $CtxTimes = @()
                    $CtxDuration = $null
                    $CtxNow = $false
                    $Cur = $null
                }
            }
        }
        else {
            # Строка с территорией: свои дата/время, а если их нет - из заголовка выше.
            # Если у территории своя ДРУГАЯ дата, время из прежнего блока ей не подходит.
            $SameDate = (-not $HasOwnDate) -or ((@($DateStrings) -join ',') -eq (@($CtxDates) -join ','))

            $EntryDates = $CtxDates
            if ($HasOwnDate) { $EntryDates = $DateStrings }

            $EntryTimes = @()
            $EntryNow = $false

            if ($LineTimes.Count -gt 0) {
                $EntryTimes = $LineTimes
                $EntryNow = $Present
            }
            elseif ($SameDate) {
                $EntryTimes = $CtxTimes
                $EntryNow = $CtxNow
            }

            $EntryDuration = $null

            if ($null -ne $LineDuration) { $EntryDuration = $LineDuration }
            elseif ($SameDate) { $EntryDuration = $CtxDuration }

            $Entry = [pscustomobject]@{
                Dates = @($EntryDates)
                Times = @($EntryTimes)
                Duration = $EntryDuration
                Now = $EntryNow
                Places = @($Places)
                Lines = @($Line)
            }

            $Entries.Add($Entry)
            $Cur = $Entry

            if (-not $SameDate) {
                $CtxDates = @()
                $CtxTimes = @()
                $CtxDuration = $null
                $CtxNow = $false
            }
        }
    }

    # Группы: одинаковые дата+время объединяем, территории складываем
    $Merged = [ordered]@{}
    $UnscheduledPlaces = @()
    $UnscheduledLines = @()

    foreach ($Entry in $Entries) {
        if ((@($Entry.Dates).Count -eq 0) -and (@($Entry.Times).Count -eq 0)) {
            foreach ($Place in $Entry.Places) {
                if ($UnscheduledPlaces -notcontains $Place) { $UnscheduledPlaces += $Place }
            }

            $UnscheduledLines += $Entry.Lines
            continue
        }

        $TimeKey = (@($Entry.Times | ForEach-Object { Format-TimeItem -Item $_ -Compact $true }) -join ',')
        $DurKey = ''
        if ($null -ne $Entry.Duration) { $DurKey = [string]$Entry.Duration.Minutes }

        $Key = (@($Entry.Dates) -join ',') + '|' + $TimeKey + '|' + $DurKey

        if (-not $Merged.Contains($Key)) {
            $Merged[$Key] = [pscustomobject]@{
                Dates = @($Entry.Dates)
                Times = @($Entry.Times)
                Duration = $Entry.Duration
                Now = $Entry.Now
                Places = @()
                Lines = @()
            }
        }

        $Group = $Merged[$Key]

        foreach ($Place in $Entry.Places) {
            if ($Group.Places -notcontains $Place) { $Group.Places += $Place }
        }

        $Group.Lines += $Entry.Lines
    }

    # Район или округ сам по себе территорией без времени не считаем, а то, что уже есть
    # в группах с временем, повторно не выносим ("время не указано: Джанкойский район" - лишнее)
    $Covered = @()

    foreach ($CoveredGroup in $Merged.Values) { $Covered += @($CoveredGroup.Places) }

    $UnscheduledPlaces = @($UnscheduledPlaces | Where-Object { ($_ -notmatch 'район|округ|^г\.о\.') -and ($Covered -notcontains $_) })

    $Groups = @()

    # Расписание из групп показываем, если групп несколько или есть территории без времени
    # (иначе общая сводка выглядела бы так, будто время относится ко всем территориям)
    if (($Merged.Count -ge 2) -or (($Merged.Count -ge 1) -and ($UnscheduledPlaces.Count -gt 0))) {
        foreach ($Group in $Merged.Values) {
            $Groups += [pscustomobject]@{
                Dates = @($Group.Dates)
                Time = (@($Group.Times | ForEach-Object { Format-TimeItem -Item $_ -Compact $true }) -join ', ')
                Duration = (Get-DurationText -Times $Group.Times -DurationItem $Group.Duration)
                Now = [bool]$Group.Now
                Places = @($Group.Places)
                Lines = @($Group.Lines)
            }
        }

        if ($UnscheduledPlaces.Count -gt 0) {
            $Groups += [pscustomobject]@{
                Dates = @()
                Time = 'время не указано'
                Duration = ''
                Now = $false
                Places = @($UnscheduledPlaces)
                Lines = @($UnscheduledLines)
            }
        }

        $Groups = @($Groups | Select-Object -First 8)
    }

    # Общая сводка: одинаковые периоды один раз; длительность - из текста или по периоду
    $Distinct = @()
    $TimeStrings = @()

    foreach ($Item in $AllTimeItems) {
        $Formatted = Format-TimeItem -Item $Item

        if ($TimeStrings -notcontains $Formatted) {
            $TimeStrings += $Formatted
            $Distinct += $Item
        }
    }

    $RestoreStrings = @()

    foreach ($Item in $RestoreItems) {
        $Formatted = Format-TimeItem -Item $Item

        if ($RestoreStrings -notcontains $Formatted) { $RestoreStrings += $Formatted }
    }

    $FirstDuration = $null
    if ($AllDurations.Count -gt 0) { $FirstDuration = $AllDurations[0] }

    $HasRange = @($Distinct | Where-Object { $_.Kind -eq 'range' }).Count -gt 0
    $HasUntil = @($Distinct | Where-Object { $_.Kind -eq 'until' }).Count -gt 0

    # Свет УЖЕ выключен, а когда начали - не сказано: началом считаем время публикации поста,
    # округлённое до 10 минут. Конец берём из текста ("до 19:00") или считаем по длительности ("3 часа").
    $ImplicitUsed = $false
    $ImplicitTimes = @()
    $ImplicitDates = @()
    $ImplicitRestore = ''
    $ImplicitDuration = ''

    $HasStart = @($Distinct | Where-Object { @('range', 'from', 'at') -contains $_.Kind }).Count -gt 0

    if (($PublishedUnix -gt 0) -and $PresentAny -and (-not $HasStart) -and ($Groups.Count -eq 0)) {
        $Published = [DateTimeOffset]::FromUnixTimeSeconds($PublishedUnix).ToOffset([TimeSpan]::FromHours(3))
        $StartMin = Round-ToTenMinutes -MinuteOfDay (($Published.Hour * 60) + $Published.Minute)
        $DayShift = 0

        # 23:57 округляется до 00:00 следующих суток
        if ($StartMin -ge 1440) {
            $StartMin -= 1440
            $DayShift = 1
        }

        $EndMin = $null
        $UntilItems = @($Distinct | Where-Object { $_.Kind -eq 'until' })

        if ($UntilItems.Count -gt 0) {
            $EndMin = $UntilItems[0].EndMin
        }
        elseif (($null -ne $FirstDuration) -and ($FirstDuration.Kind -eq 'exact')) {
            $EndMin = ($StartMin + $FirstDuration.Minutes) % 1440
        }

        if ($null -ne $EndMin) {
            $Span = ($EndMin - $StartMin + 1440) % 1440

            if (($Span -eq 0) -or ($Span -gt 960)) {
                $EndMin = $null
            }
        }

        if ($null -ne $EndMin) {
            $ImplicitItem = [pscustomobject]@{ Kind = 'range'; StartMin = $StartMin; EndMin = $EndMin; Approx = $true; Index = 0; Length = 0 }

            if ($null -eq $FirstDuration) {
                $ImplicitDuration = Format-Duration -Minutes (($EndMin - $StartMin + 1440) % 1440)
            }
        }
        else {
            $ImplicitItem = [pscustomobject]@{ Kind = 'from'; StartMin = $StartMin; EndMin = $null; Approx = $true; Index = 0; Length = 0 }

            # Длительность не точная ("до 6 часов", "от 3 до 6 часов") - даём вилку времени включения
            if ($null -ne $FirstDuration) {
                if ($FirstDuration.Kind -eq 'upper') {
                    $ImplicitRestore = 'не позднее ' + (Format-Clock -Minutes (($StartMin + $FirstDuration.Minutes) % 1440))
                }
                elseif ($FirstDuration.Kind -eq 'range') {
                    $ImplicitRestore = 'между {0} и {1}' -f (Format-Clock -Minutes (($StartMin + $FirstDuration.MinMinutes) % 1440)), (Format-Clock -Minutes (($StartMin + $FirstDuration.Minutes) % 1440))
                }
            }
        }

        $ImplicitUsed = $true
        $ImplicitTimes = @(Format-TimeItem -Item $ImplicitItem)

        # Даты в тексте нет - берём день публикации
        if (@($AllDateItems | Where-Object { -not $_.Rel }).Count -eq 0) {
            $PublishedDay = $Published.Date.AddDays($DayShift)
            $ImplicitDates = @('{0} {1} {2}' -f $PublishedDay.Day, $MonthList[$PublishedDay.Month - 1], $PublishedDay.Year)
        }
    }

    return [pscustomobject]@{
        Implicit = $ImplicitUsed
        ImplicitTimes = @($ImplicitTimes)
        ImplicitDates = @($ImplicitDates)
        ImplicitRestore = $ImplicitRestore
        ImplicitDuration = $ImplicitDuration
        Dates = @(ConvertTo-DateStringList -Items $AllDateItems -RefDate $RefDate)
        Times = @($TimeStrings)
        Restore = @($RestoreStrings)
        Places = @($AllPlaces)
        Duration = (Get-DurationText -Times $Distinct -DurationItem $FirstDuration)
        EstimatedEnd = (Get-EstimatedEnd -Times $Distinct -DurationItem $FirstDuration)
        Now = ($NowFlag -and $HasUntil -and (-not $HasRange))
        Approx = $ApproxFlag
        Groups = @($Groups)
    }
}

# Когда именно отключат ТЕХ, чьи адреса выбраны в профиле (если в публикации несколько расписаний)
function Get-UserScheduleLines {
    param(
        $Article,
        $Profile
    )

    $Groups = @($Article.Groups | Where-Object { $null -ne $_ })

    if (($Groups.Count -lt 2) -or ($null -eq $Profile)) {
        return @()
    }

    $Result = @()

    foreach ($Group in $Groups) {
        $GroupText = (@($Group.Lines) -join "`n")
        $Norm = Get-NormalizedKey -Text $GroupText
        $Hit = $false

        foreach ($Area in @($Profile.areas)) {
            if (Test-AreaMatch -Area ([string]$Area) -Source $GroupText -NormSource $Norm) {
                $Hit = $true
                break
            }
        }

        if (-not $Hit) {
            foreach ($Street in @($Profile.streets)) {
                if (Test-StreetMatch -Settlement ([string]$Street.settlement) -StreetName ([string]$Street.name) -Lines @($Group.Lines) -Source $GroupText -NormSource $Norm) {
                    $Hit = $true
                    break
                }
            }
        }

        if ($Hit) {
            $Line = Format-GroupWhen -Group $Group

            if ($Line -and ($Result -notcontains $Line)) {
                $Result += $Line
            }
        }
    }

    return @($Result)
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
        [string]$FallbackTitle,
        [long]$RefUnix = 0
    )

    $Html = Get-PageWithRetry -Url $Url

    if (-not $Html) {
        return $null
    }

    # Время публикации: из страницы (если указано с минутами), иначе момент, когда бот увидел пост
    # (при повторной проверке - момент первого появления, чтобы результат не менялся)
    $PublishedUnix = Get-ArticlePublishedUnix -Html $Html
    $PublishedSource = 'времени публикации поста'
    $NowUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()

    if (($PublishedUnix -le 0) -or ($PublishedUnix -gt ($NowUnix + 3600)) -or ($PublishedUnix -lt ($NowUnix - 172800))) {
        $PublishedUnix = $NowUnix
        $PublishedSource = 'времени появления поста на сайте'

        if ($RefUnix -gt 0) { $PublishedUnix = $RefUnix }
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

    # "Сегодня/завтра" считаем от момента публикации (при повторной проверке - от первого появления)
    $Ref = Get-CrimeaDate -Unix $RefUnix

    # Подробное расписание (когда, на сколько, где). Если разбор не удался, работает обычная сводка.
    $Schedule = $null

    try {
        $Schedule = Get-OutageSchedule -Title $Title -Lines $Lines -RefDate $Ref -PublishedUnix $PublishedUnix
    }
    catch {
        Write-Warning ('Не удалось построить расписание: {0}' -f $_.Exception.Message)
    }

    # Сводка и расписание собираются разными функциями, поэтому итог - объединение обоих результатов:
    # то, что нашёл один способ, не теряется в другом.
    $ScheduleTimes = @()
    $ScheduleDates = @()
    $SchedulePlaces = @()
    $ScheduleRestore = @()

    if ($null -ne $Schedule) {
        $ScheduleTimes = @($Schedule.Times)
        $ScheduleDates = @($Schedule.Dates)
        $SchedulePlaces = @($Schedule.Places)
        $ScheduleRestore = @($Schedule.Restore)
    }

    $TimePeriods = @(Merge-UniqueStrings -First @(Get-TimePeriods -Text $Text) -Second $ScheduleTimes)
    $Dates = @(Merge-UniqueStrings -First @(Get-DateMentions -Text ($Title + "`n" + $Text) -RefDate $Ref) -Second $ScheduleDates -Max 4)
    $RestoreTimes = @(Merge-UniqueStrings -First @(Get-RestoreTimes -Text $Text) -Second $ScheduleRestore)
    $PlaceList = @(Merge-Places -First @(Get-PlaceList -Title $Title -Text $Text -Lines $Lines) -Second $SchedulePlaces)

    $Type = Get-ArticleType -Title $Title -Text ($Title + "`n" + $Text) -TimePeriods $TimePeriods -Lines $Lines

    $TimeNote = ''

    if ($null -ne $Schedule) {
        if ($Schedule.Approx) { $TimeNote = 'ориентировочно' }
    }
    elseif ($Text -match '(?i)ориентировочн|примерн|предположительн') {
        $TimeNote = 'ориентировочно'
    }

    $Place = Format-PlaceSummary -Places $PlaceList

    # "Электроснабжение отсутствует", а начало не названо: начало = время публикации (округлено до 10 минут)
    $ImplicitDuration = ''
    $ImplicitRestore = ''
    $ImplicitStart = $false

    if (($Type -eq 'outage') -and ($null -ne $Schedule) -and $Schedule.Implicit) {
        $ImplicitStart = $true
        $TimePeriods = @($Schedule.ImplicitTimes)

        if (@($Schedule.ImplicitDates).Count -gt 0) { $Dates = @($Schedule.ImplicitDates) }

        $ImplicitDuration = [string]$Schedule.ImplicitDuration
        $ImplicitRestore = [string]$Schedule.ImplicitRestore
        $TimeNote = 'ориентировочно, начало - по ' + $PublishedSource
    }

    # Дата отключения в тексте не названа - значит это день публикации
    if (($Type -eq 'outage') -and ($Dates.Count -eq 0)) {
        $PublishedDay = [DateTimeOffset]::FromUnixTimeSeconds($PublishedUnix).ToOffset([TimeSpan]::FromHours(3)).Date
        $Dates = @('{0} {1} {2}' -f $PublishedDay.Day, $MonthList[$PublishedDay.Month - 1], $PublishedDay.Year)
    }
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
        Duration = $(if ($null -ne $Schedule) { if ($Schedule.Duration) { [string]$Schedule.Duration } else { $ImplicitDuration } } else { '' })
        Now = $(if (($null -ne $Schedule) -and (-not $ImplicitStart)) { [bool]$Schedule.Now } else { $false })
        Groups = $(if ($null -ne $Schedule) { @($Schedule.Groups) } else { @() })
        Restore = (@($RestoreTimes) -join ', ')
        EstimatedEnd = $(if ($ImplicitStart) { $ImplicitRestore } elseif ($null -ne $Schedule) { [string]$Schedule.EstimatedEnd } else { '' })
        Place = $Place
        Places = @($PlaceList)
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

            # Временные сбои (сервер Telegram или сеть): пробуем ещё раз
            $IsTransient = ([string]::IsNullOrWhiteSpace($Details)) -or ($Details -match '"error_code":5\d\d')

            if ($IsTransient -and ($Try -lt 3)) {
                Write-Warning ('Telegram: временный сбой, повтор через {0} сек.' -f (2 * $Try))
                Start-Sleep -Seconds (2 * $Try)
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
        $Adjective = $Start + [regex]::Escape($Base) + '(?:ий|ый|ой|ого|его|ом|ем|ому|ему|им|ым|ие|ые|их|ых|ими|ыми)' + $End

        # "Джанкой" - существительное на "-ой": Джанкоя, в Джанкое (рядом - и прилагательные вроде "Большой")
        if ($L -match 'ой$') {
            $NounBase = $W.Substring(0, $W.Length - 1)
            $Noun = $Start + [regex]::Escape($NounBase) + '(?:й|я|е|ю|ем)' + $End

            return ('(?:' + $Adjective + '|' + $Noun + ')')
        }

        return $Adjective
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
            # Город и одноимённый район - разные территории:
            # "Бахчисарай" находит "г. Бахчисарай", но НЕ "Бахчисарайский район" и НЕ "городской округ Бахчисарай".
            # Чтобы получать район, добавь его отдельно: /addarea Бахчисарайский район
            $Patterns += ('(?<!(?:округ|район)\p{L}{0,3}[ \t]+)' + $NameRx)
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
            # Смещение двигаем сразу: команда, на которой случилась ошибка, не будет повторяться
            # бесконечно, а остальные команды обрабатываются дальше (ошибка ловится ниже).
            $State.telegram_update_offset = [long]$Update.update_id + 1

            try {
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
            catch {
                Write-Warning ('Не удалось обработать команду (update {0}): {1}' -f $Update.update_id, $_.Exception.Message)

                # Пользователю сообщаем, что команда не выполнилась
                try {
                    if ($Update.message -and ($Update.message.chat.type -eq 'private')) {
                        Invoke-Telegram -Method 'sendMessage' -Payload @{chat_id=[long]$Update.message.chat.id; text='Не удалось выполнить команду. Попробуй ещё раз чуть позже.'} -Config $Config | Out-Null
                    }
                }
                catch { }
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

    if (@($Article.UserAddresses | Where-Object { $null -ne $_ }).Count -gt 0) {
        $AddressText = @($Article.UserAddresses | ForEach-Object { ConvertTo-TgHtml -Text ([string]$_) }) -join ', '
        $Facts += ('📌 <b>ВАШ АДРЕС:</b> {0}' -f $AddressText)
    }

    # Если в публикации несколько расписаний - сразу показываем то, что относится к адресу из профиля.
    # "Время не указано" не пишем, если для адреса есть конкретное время.
    $UserLines = @($Article.UserWhen | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
    $SpecificLines = @($UserLines | Where-Object { $_ -ne 'время не указано' })

    if ($SpecificLines.Count -gt 0) { $UserLines = $SpecificLines }

    foreach ($WhenLine in $UserLines) {
        $Facts += ('⏰ <b>Для вас:</b> {0}' -f (ConvertTo-TgHtml -Text ([string]$WhenLine)))
    }

    $ShownGroups = @($Article.Groups | Where-Object { $null -ne $_ })
    $MultiGroups = ($Article.Type -eq 'outage') -and ($ShownGroups.Count -ge 2)

    if ($MultiGroups -and ($UserLines.Count -gt 0)) {
        # Для получателя уже названо его время - полный список расписаний дублировать не нужно
        $Facts += ('ℹ️ <i>В публикации несколько расписаний ({0}), остальные - в подробностях</i>' -f $ShownGroups.Count)
    }
    elseif ($MultiGroups) {
        # Несколько дат/времён: по строке на каждое, под ней - территории
        $Facts += '🗓 <b>Когда и где:</b>'
        $Shown = 0

        foreach ($Group in $ShownGroups) {
            if ($Shown -ge 4) {
                $Facts += ('… и ещё {0}' -f ($ShownGroups.Count - 4))
                break
            }

            $Facts += ('• ' + (ConvertTo-TgHtml -Text (Format-GroupWhen -Group $Group)))

            $GroupPlaces = @($Group.Places | Where-Object { $null -ne $_ })

            if ($GroupPlaces.Count -gt 0) {
                $Facts += ('   📍 ' + (ConvertTo-TgHtml -Text (Format-PlaceSummary -Places $GroupPlaces)))
            }

            $Shown++
        }
    }
    else {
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

            # "Электроснабжение отсутствует ... до 19:00" - свет уже выключен
            if ($Article.Now) {
                $TimeText = 'сейчас без света, ' + $TimeText
            }

            if ($Article.TimeNote) {
                $TimeText += ' <i>(' + (ConvertTo-TgHtml -Text $Article.TimeNote) + ')</i>'
            }

            $Facts += ('🕒 <b>Время:</b> {0}' -f $TimeText)
        }

        if (($Article.Type -eq 'outage') -and $Article.Duration) {
            $Facts += ('⏳ <b>Продолжительность:</b> {0}' -f (ConvertTo-TgHtml -Text ([string]$Article.Duration)))
        }

        if (($Article.Type -eq 'outage') -and $Article.Place) {
            $Facts += ('📍 <b>Где:</b> {0}' -f (ConvertTo-TgHtml -Text $Article.Place))
        }
    }

    if ($Article.Type -eq 'outage') {
        if ($Article.Restore) {
            $Facts += ('🔌 <b>Включат:</b> {0}' -f (ConvertTo-TgHtml -Text ([string]$Article.Restore)))
        }
        elseif ($Article.EstimatedEnd) {
            $Facts += ('🔌 <b>Включат:</b> {0}' -f (ConvertTo-TgHtml -Text ([string]$Article.EstimatedEnd)))
        }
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

# Сколько раз подряд не удалось доставить публикацию
function Step-SendAttempt {
    param(
        $State,
        [string]$Key
    )

    $Count = 0
    $Prop = $State.send_attempts.PSObject.Properties[$Key]

    if ($null -ne $Prop) {
        $Count = [int]$Prop.Value
    }

    $Count++

    if ($null -eq $Prop) {
        $State.send_attempts | Add-Member -NotePropertyName $Key -NotePropertyValue $Count
    }
    else {
        $State.send_attempts.PSObject.Properties[$Key].Value = $Count
    }

    return $Count
}

function Clear-SendAttempt {
    param(
        $State,
        [string]$Key
    )

    if ($null -ne $State.send_attempts.PSObject.Properties[$Key]) {
        $State.send_attempts.PSObject.Properties.Remove($Key)
    }
}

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
            $Destinations += [pscustomobject]@{ chat = $ChatId; addresses = @($Addresses); profile = $Profile }
        }
    }

    $ChannelId = [string]$State.channel_id

    if ($ChannelId) {
        $ChannelProfile = $State.channel_profiles.$ChannelId

        if ($null -ne $ChannelProfile) {
            $Check = Get-ProfileMatch -Article $Article -Profile $ChannelProfile

            if ($Check.Match) {
                $Destinations += [pscustomobject]@{ chat = [long]$ChannelId; addresses = @($Check.Addresses); profile = $ChannelProfile }
            }
            elseif ($AlwaysSendWarnings -and ($Article.Type -eq 'warning')) {
                $Destinations += [pscustomobject]@{ chat = [long]$ChannelId; addresses = @(); profile = $ChannelProfile }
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

        $UserWhen = @()

        try { $UserWhen = @(Get-UserScheduleLines -Article $Article -Profile $Destination.profile) }
        catch { Write-Warning ('Не удалось определить время для адреса: {0}' -f $_.Exception.Message) }

        $TargetArticle | Add-Member -NotePropertyName UserWhen -NotePropertyValue @($UserWhen)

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

    # Подходящие получатели были, но Telegram не принял сообщение ни у одного:
    # публикацию не считаем обработанной, бот повторит попытку в следующем запуске.
    if ($Pairs.Count -eq 0) {
        Write-Warning ('Публикация не доставлена ни одному получателю: {0}' -f $Article.Title)
        return $false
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

    # "Сегодня/завтра" считаем от даты публикации поста
    $Ref = Get-CrimeaDate -Unix ([long]$Post.date)

    $Schedule = $null

    try {
        $Schedule = Get-OutageSchedule -Title '' -Lines $CleanLines -RefDate $Ref -PublishedUnix ([long]$Post.date)
    }
    catch {
        Write-Warning ('VK: не удалось построить расписание: {0}' -f $_.Exception.Message)
    }

    # Сводка = объединение с расписанием (см. Get-Article)
    $ScheduleTimes = @()
    $ScheduleDates = @()
    $SchedulePlaces = @()
    $ScheduleRestore = @()

    if ($null -ne $Schedule) {
        $ScheduleTimes = @($Schedule.Times)
        $ScheduleDates = @($Schedule.Dates)
        $SchedulePlaces = @($Schedule.Places)
        $ScheduleRestore = @($Schedule.Restore)
    }

    $TimePeriods = @(Merge-UniqueStrings -First @(Get-TimePeriods -Text $Full) -Second $ScheduleTimes)
    $Dates = @(Merge-UniqueStrings -First @(Get-DateMentions -Text $Full -RefDate $Ref) -Second $ScheduleDates -Max 4)
    $RestoreTimes = @(Merge-UniqueStrings -First @(Get-RestoreTimes -Text $Full) -Second $ScheduleRestore)
    $PlaceList = @(Merge-Places -First @(Get-PlaceList -Title $Title -Text $Full -Lines $CleanLines) -Second $SchedulePlaces)

    if ($Dates.Count -eq 0) {
        $Dates = @($DateText)
    }

    $Type = Get-ArticleType -Title $Title -Text $Full -TimePeriods $TimePeriods -Lines $CleanLines

    $TimeNote = ''

    if ($null -ne $Schedule) {
        if ($Schedule.Approx) { $TimeNote = 'ориентировочно' }
    }
    elseif ($Full -match '(?i)ориентировочн|примерн|предположительн') {
        $TimeNote = 'ориентировочно'
    }

    $Place = Format-PlaceSummary -Places $PlaceList

    # "Электроснабжение отсутствует", а начало не названо: начало = время публикации поста (округлено до 10 минут)
    $ImplicitDuration = ''
    $ImplicitRestore = ''
    $ImplicitStart = $false

    if (($Type -eq 'outage') -and ($null -ne $Schedule) -and $Schedule.Implicit) {
        $ImplicitStart = $true
        $TimePeriods = @($Schedule.ImplicitTimes)

        if (@($Schedule.ImplicitDates).Count -gt 0) { $Dates = @($Schedule.ImplicitDates) }

        $ImplicitDuration = [string]$Schedule.ImplicitDuration
        $ImplicitRestore = [string]$Schedule.ImplicitRestore
        $TimeNote = 'ориентировочно, начало - по времени публикации поста'
    }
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
        Duration = $(if ($null -ne $Schedule) { if ($Schedule.Duration) { [string]$Schedule.Duration } else { $ImplicitDuration } } else { '' })
        Now = $(if (($null -ne $Schedule) -and (-not $ImplicitStart)) { [bool]$Schedule.Now } else { $false })
        Groups = $(if ($null -ne $Schedule) { @($Schedule.Groups) } else { @() })
        Restore = (@($RestoreTimes) -join ', ')
        EstimatedEnd = $(if ($ImplicitStart) { $ImplicitRestore } elseif ($null -ne $Schedule) { [string]$Schedule.EstimatedEnd } else { '' })
        Place = $Place
        Places = @($PlaceList)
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
                    Clear-SendAttempt -State $State -Key ('vk:' + $Id)
                    $Processed += $Id
                }
                else {
                    $Tries = Step-SendAttempt -State $State -Key ('vk:' + $Id)

                    if ($Tries -ge $MaxSendAttempts) {
                        Write-Warning ('VK: #{0} не доставлен после {1} попыток, пропускаем.' -f $Id, $Tries)
                        [void](Send-AdminMessage -Config $Config -State $State -Text ('⚠️ Не удалось доставить пост VK после {0} попыток: {1}' -f $Tries, $Article.Url))
                        Clear-SendAttempt -State $State -Key ('vk:' + $Id)
                        $Processed += $Id
                    }
                    else {
                        Write-Warning ('VK: #{0} не доставлен (попытка {1} из {2}), повторим в следующем запуске.' -f $Id, $Tries, $MaxSendAttempts)
                    }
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

    $Delivered = $true

    if ($Article.Type -in $SendTypes) {
        if (Send-NewArticle -Article $Article -Config $Config -State $State) {
            Write-Host 'Telegram: SENT'
            [void]$SentSet.Add($Article.Url)
        }
        else {
            $Delivered = $false
        }
    }
    else {
        Write-Host 'Telegram: NOT SENT (тип отключён в настройках)'
    }

    if (-not $Delivered) {
        $Tries = Step-SendAttempt -State $State -Key $Link.Url

        if ($Tries -lt $MaxSendAttempts) {
            Write-Warning ('Не доставлено (попытка {0} из {1}). Публикация останется в очереди до следующего запуска.' -f $Tries, $MaxSendAttempts)
            Save-AllState
            break
        }

        Write-Warning ('Не доставлено после {0} попыток, публикация пропущена.' -f $Tries)
        [void](Send-AdminMessage -Config $Config -State $State -Text ('⚠️ Не удалось доставить публикацию после {0} попыток: {1} {2}' -f $Tries, $Article.Title, $Link.Url))
    }

    Clear-SendAttempt -State $State -Key $Link.Url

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

    $Article = Get-Article -Url $Record.url -FallbackTitle $Record.title -RefUnix ([long]$Record.first_seen)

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
