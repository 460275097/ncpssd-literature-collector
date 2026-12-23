# 采集软件用的取数帮手：Python 被官网拦时，由它代发请求，把官网返回的 JSON 原样吐出来
param(
    [Parameter(Mandatory = $true)][string]$Search,
    [Parameter(Mandatory = $true)][string]$Term,
    [string]$Page = '1',
    [string]$PageSize = '50',
    [string]$Field = '题名/关键词'
)
$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36'
$base = 'https://www.ncpssd.cn'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$body = @{
    search              = $Search
    pageNum             = $Page
    pageSize            = $PageSize
    sort                = ''
    sType               = '0'
    ajaxKeys            = $Term
    customShowCondition = ('{0}="{1}"' -f $Field, $Term)
}
$s = $null
try { $null = Invoke-WebRequest "$base/Literature/articlelist?nav=0" -UseBasicParsing -TimeoutSec 25 -UserAgent $UA -SessionVariable s } catch {}
$err = ''
for ($t = 1; $t -le 6; $t++) {
    try {
        $p = @{
            Uri             = "$base/searchHandler/search"
            Method          = 'POST'
            Body            = $body
            ContentType     = 'application/x-www-form-urlencoded; charset=UTF-8'
            Headers         = @{ 'X-Requested-With' = 'XMLHttpRequest'; 'Referer' = "$base/Literature/articlelist?nav=0" }
            TimeoutSec      = 50
            UseBasicParsing = $true
            UserAgent       = $UA
        }
        if ($s) { $p.WebSession = $s }
        $r = Invoke-WebRequest @p
        if ($r.Content.Length -gt 60) { [Console]::Out.Write($r.Content); exit 0 }
        $err = '返回内容过短'
    } catch { $err = $_.Exception.Message }
    Start-Sleep -Milliseconds (600 + $t * 800)
}
[Console]::Error.Write("fetch failed: $err")
exit 3
