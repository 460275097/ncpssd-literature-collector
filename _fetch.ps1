param(
    [Parameter(Mandatory = $true)][string]$Search,
    [Parameter(Mandatory = $true)][string]$Term,
    [string]$Page = '1',
    [string]$PageSize = '50',
    [string]$Field = '题名/关键词'
)
# 采集软件用的取数帮手：Python 被官网拦时，由它代发请求，把官网返回的 JSON 原样吐出来
$ErrorActionPreference = 'Stop'
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36'
$body = @{
    search             = $Search
    pageNum            = $Page
    pageSize           = $PageSize
    sort               = ''
    sType              = '0'
    ajaxKeys           = $Term
    customShowCondition = ('{0}="{1}"' -f $Field, $Term)
}
[Console]::OutputEncoding = [Text.Encoding]::UTF8
for ($t = 1; $t -le 6; $t++) {
    try {
        $r = Invoke-WebRequest 'https://www.ncpssd.cn/searchHandler/search' -Method POST -Body $body `
            -TimeoutSec 50 -UseBasicParsing -UserAgent $UA
        $txt = $r.Content
        if ($txt.Length -gt 60) { [Console]::Out.Write($txt); exit 0 }
    } catch {
        $err = $_.Exception.Message
    }
    Start-Sleep -Milliseconds (500 + $t * 700)
}
[Console]::Error.Write("fetch failed: $err")
exit 3
