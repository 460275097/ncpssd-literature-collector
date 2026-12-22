# 页级并行补采：每个 (词, 页) 一个任务，16 路并发，结果按页写 JSON
param(
    [string]$ListFile  = "$env:TEMP\补采清单.txt",
    [string]$OutDir    = "$env:TEMP\补采2",
    [int]$Throttle     = 16,
    [int]$PageSize     = 50,
    [int]$Cap          = 5000,
    [string]$StartFile = "$env:TEMP\补采起点.txt"
)
$ErrorActionPreference = 'Continue'
$Log = Join-Path ([IO.Path]::GetTempPath()) '_采集日志.txt'
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36'
if (!(Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }

function WLog([string]$m) {
    $line = "[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $m
    try { Add-Content -LiteralPath $Log -Value $line -Encoding utf8 } catch {}
    Write-Output $line
}

$keys = Get-Content -LiteralPath $ListFile -Encoding utf8 | Where-Object { $_.Trim() -ne '' }
$starts = @{}
if (Test-Path $StartFile) {
    foreach ($ln in Get-Content -LiteralPath $StartFile -Encoding utf8) {
        if ($ln -match '^(.+)\|(\d+)$') { $starts[$Matches[1].Trim()] = [int]$Matches[2] }
    }
}

# 第一步：取每个词第 1 页，拿到总条数，算出要翻多少页
$plan = $keys | ForEach-Object -Parallel {
    $key = $_.Trim()
    $term = ($key -split '\|', 2)[1]
    $PageSize = $using:PageSize
    $Cap = $using:Cap
    $UA = $using:UA
    $body = @{
        search = '(IKTE="{0}" OR IKPYTE="{0}")' -f $term
        pageNum = '1'; pageSize = "$PageSize"; sort = ''; sType = '0'
        ajaxKeys = $term; customShowCondition = '题名/关键词="{0}"' -f $term
    }
    for ($t = 1; $t -le 12; $t++) {
        try {
            $r = Invoke-WebRequest 'https://www.ncpssd.cn/searchHandler/search' -Method POST -Body $body -TimeoutSec 45 -UseBasicParsing -UserAgent $UA
            $j = $r.Content | ConvertFrom-Json -AsHashtable
            $total = [int]$j.data.total
            $need = [math]::Min($total, $Cap)
            $pages = [math]::Ceiling($need / $PageSize)
            if ($pages -lt 1) { $pages = 1 }
            $st = 1
            $localStarts = $using:starts
            if ($localStarts -and $localStarts.ContainsKey($key)) { $st = [int]$localStarts[$key] }
            if ($st -gt $pages) { $st = 1 }
            return [pscustomobject]@{ key = $key; term = $term; total = $total; pages = $pages; start = $st }
        } catch { Start-Sleep -Milliseconds (600 + $t * 500) }
    }
    return [pscustomobject]@{ key = $key; term = $term; total = -1; pages = 0 }
} -ThrottleLimit $Throttle

WLog ("规划完成：{0} 个词，合计 {1} 页" -f $plan.Count, (($plan | Measure-Object pages -Sum).Sum))

# 第二步：把所有页展开成任务，页级并行抓
$tasks = foreach ($p in $plan) {
    if ($p.pages -le 0) { continue }
    for ($pg = $p.start; $pg -le $p.pages; $pg++) {
        [pscustomobject]@{ key = $p.key; term = $p.term; page = $pg; total = $p.total }
    }
}
WLog ("开始抓取 {0} 页，并发 {1}" -f $tasks.Count, $Throttle)

$done = 0
$tasks | ForEach-Object -Parallel {
    $t = $_
    $PageSize = $using:PageSize
    $UA = $using:UA
    $OutDir = $using:OutDir
    $safe = ($t.key -replace '[\\/:*?"<>|]', '_')
    $dir = Join-Path $OutDir $safe
    if (!(Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $file = Join-Path $dir ('p{0:d4}.json' -f $t.page)
    if (Test-Path $file) { return 'skip' }
    $body = @{
        search = '(IKTE="{0}" OR IKPYTE="{0}")' -f $t.term
        pageNum = "$($t.page)"; pageSize = "$PageSize"; sort = ''; sType = '0'
        ajaxKeys = $t.term; customShowCondition = '题名/关键词="{0}"' -f $t.term
    }
    for ($try = 1; $try -le 30; $try++) {
        try {
            $r = Invoke-WebRequest 'https://www.ncpssd.cn/searchHandler/search' -Method POST -Body $body -TimeoutSec 45 -UseBasicParsing -UserAgent $UA
            $j = $r.Content | ConvertFrom-Json -AsHashtable
            $payload = @{ key = $t.key; total = $t.total; page = $t.page; rows = @($j.data.rows) }
            $json = $payload | ConvertTo-Json -Depth 6 -Compress
            [IO.File]::WriteAllText($file, $json, (New-Object Text.UTF8Encoding($false)))
            return 'ok'
        } catch {
            Start-Sleep -Milliseconds (400 + $try * 400)
        }
    }
    return 'fail'
} -ThrottleLimit $Throttle | Out-Null

$okFiles = (Get-ChildItem $OutDir -Recurse -Filter *.json | Measure-Object).Count
WLog ("页级补采结束：已落 {0} 页 JSON（计划 {1} 页），目录 $OutDir" -f $okFiles, $tasks.Count)
