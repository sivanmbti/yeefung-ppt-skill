# Read-only. Use the current PowerShell session to avoid starting a second host.
param([string[]]$Keyword=@(), [switch]$Capacity, [switch]$Peak, [switch]$Example, [switch]$Brief)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
function Read-ShortSource([string]$relative){
    Get-Content -LiteralPath (Join-Path $root $relative) -Encoding UTF8 -Raw
}
if($Brief){
    foreach($file in 'workflows/quick.md','references/review.md'){
        "[$file]"
        Read-ShortSource $file
    }
}
$spec=Read-ShortSource 'catalog/templates.json' | ConvertFrom-Json
"版本 $($spec.version) | UTF-8 JSON，字段名及单行字数上限，closing 自动填入"
$spec.limits | ConvertTo-Json -Compress
if($Example){
    '以下仅为字段示范，不构成项目或设备事实：'
    Read-ShortSource 'examples/text5.json'
}
$terms=@($Keyword | ForEach-Object {if($_){$_.Trim()}} | Where-Object {$_} | Select-Object -Unique)
$term=$terms -join '、'
if(!$term -and !$Capacity -and !$Peak){return}
$solution=Read-ShortSource 'references/knowledge/solutions/parking.md'
if($term){
    '关键词按字面匹配。场景建议不能证明设备型号，案例数值不能当成本项目承诺。'
    foreach($kind in 'products','cases','solutions'){
        $path="references/knowledge/$kind/parking.md"
        $doc=if($kind -eq 'solutions'){$solution}else{Read-ShortSource $path}
        $rows=@($doc -split '\r?\n' | Where-Object { $_.StartsWith('|') })
        $hits=@{}
        $matchesFound=@(foreach($row in ($rows | Select-Object -Skip 2)){
            $plain=$row -replace '\]\(https?://[^)]+\)',']'
            $include=$false
            foreach($word in $terms){
                if($plain.IndexOf($word,[StringComparison]::OrdinalIgnoreCase) -ge 0){
                    $hits[$word]=$true
                    $include=$true
                }
            }
            if($include){$row}
        })
        "[$path]"
        if(!$matchesFound.Count){"未匹配：$term。缺少依据时标待核。";continue}
        $missing=@($terms|Where-Object {!$hits.ContainsKey($_)})
        if($missing.Count){"本表未匹配：$($missing -join '、')"}
        $rows[0]
        $matchesFound
        if($kind -eq 'products' -and ($matchesFound -join '') -match 'PCS|垂直升降'){
            ($doc -split '(?m)^## ' | Where-Object {$_ -match '^PCS '})
        }
    }
}
foreach($section in ($solution -split '(?m)^## ')){
    if(($Capacity -and $section.StartsWith('容量复核')) -or ($Peak -and $section.StartsWith('客户关心高峰等待'))){
        $section.Trim()
    }
}
'公开案例须保留来源，照片使用权另核。'
