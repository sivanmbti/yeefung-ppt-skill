param(
    [Parameter(Mandatory)][string]$File,
    [string]$ExpectedTopic2,
    [switch]$PassThru
)
# Read-only check for the employee drafts and the 19-page general design.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-SlidePart([string]$Path) {
    $entry = $zip.GetEntry($Path)
    if (!$entry) { throw "Missing part: $Path" }
    $stream = $entry.Open()
    try {
        $doc = New-Object Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.Load($stream)
        return $doc
    } finally { $stream.Dispose() }
}

function Read-SlideTargets([string]$Part) {
    $path = [IO.Path]::GetDirectoryName($Part).Replace('\','/') + '/_rels/' + [IO.Path]::GetFileName($Part) + '.rels'
    $targets = @{}
    if ($zip.GetEntry($path)) {
        $rels = Read-SlidePart $path
        foreach ($rel in $rels.DocumentElement.ChildNodes) {
            if ($rel.Type -notlike '*/slide' -or $rel.TargetMode -eq 'External') { continue }
            $baseUri = [uri]("https://local.invalid/" + $Part)
            $target = [uri]::new($baseUri, [string]$rel.Target)
            $targets[$rel.Id] = $target.AbsolutePath.TrimStart('/')
        }
    }
    return $targets
}

function Check-SlideValue($name, $expected, $label) {
    if ($fields[$name] -cne $expected) {
        $issues.Add("P$page $label [$($fields[$name])] 应为 $expected")
    }
}

$issues = [Collections.Generic.List[string]]::new()
$review = [Collections.Generic.List[string]]::new()
$roles = @()
$chapters = @()
$contents = @()
$ref = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$zip = [IO.Compression.ZipFile]::OpenRead((Get-Item -LiteralPath $File).FullName)
try {
    $main = 'ppt/presentation.xml'
    $pres = Read-SlidePart $main
    $targets = Read-SlideTargets $main
    $parts = @($pres.SelectNodes("/*/*[local-name()='sldIdLst']/*[local-name()='sldId']") | ForEach-Object {
        $part = $targets[$_.GetAttribute('id',$ref)]
        if (!$part) { throw 'Slide relationship missing' }
        $part
    })
    if (!$parts.Count) { throw 'No slides' }
    $seen = @{}
    $topicPage = 0
    $tocPage = 0
    for ($page = 1; $page -le $parts.Count; $page++) {
        $part = $parts[$page - 1]
        if ($seen[$part]) { $issues.Add("P$page 重复引用 P$($seen[$part])") }
        $seen[$part] = $page
        $doc = Read-SlidePart $part
        if ($doc.DocumentElement.GetAttribute('show') -in '0','false') { $review.Add("P$page 隐藏页，人工核对编号") }
        $fields = @{}
        $shapes = @{}
        foreach ($sp in $doc.SelectNodes("//*[local-name()='sp']")) {
            $nv = $sp.SelectSingleNode("./*[local-name()='nvSpPr']/*[local-name()='cNvPr']")
            if (!$nv) { continue }
            $name = $nv.GetAttribute('name')
            $nodes = $sp.SelectNodes("./*[local-name()='txBody']//*[local-name()='t']")
            if (!$nodes.Count) { continue }
            if ($fields.ContainsKey($name)) { $review.Add("P$page 同名文本框 $name") }
            $fields[$name] = (($nodes | ForEach-Object { $_.InnerText }) -join '').Trim()
            $shapes[$name] = $sp
        }
        if ($page -eq 1) {
            $draft = $fields.ContainsKey('YF-17') -and $fields.ContainsKey('YF-18') -and $fields.ContainsKey('YF-25')
            $general = $fields.ContainsKey('封面标题')
            if (!$draft -and !$general) { $review.Add('未识别封面，需核对整稿编号基准') }
            if ($ExpectedTopic2 -and !$draft) { $issues.Add('P1 缺少短稿议题栏') }
        }

        $footer = $null
        $role = 'unknown'
        if ($page -eq 1 -and ($general -or $draft)) {
            $role = 'cover'
            if ($draft) {
                Check-SlideValue 'YF-19' '01' '封面议题一'
                Check-SlideValue 'YF-23' '02' '封面议题二'
                Check-SlideValue 'YF-26' '03' '封面议题三'
                if ($ExpectedTopic2) { Check-SlideValue 'YF-22' $ExpectedTopic2 '封面议题二标题' }
            }
        } elseif ($fields.ContainsKey('章节编号') -or $fields.ContainsKey('章节名称')) {
            $role = 'chapter'
            $number = $fields['章节编号']
            $title = $fields['章节名称']
            if (!$title) { $issues.Add("P$page 章节名称缺失") }
            Check-SlideValue '章节编号' ('{0:D2}' -f ($chapters.Count + 1)) '章号'
            if ($chapters.Count -and $chapters[-1].page -eq ($page - 1)) {
                $review.Add("P$page 连续章节入口，核对上一章是否缺少正文")
            }
            if ($chapters | Where-Object { $_.number -eq $number -or $_.title -eq $title }) {
                $issues.Add("P$page 章节入口重复 $number $title")
            }
            $chapters += @{number=$number; title=$title; part=$part; page=$page}
        } elseif ($fields.ContainsKey('目录标题0')) {
            $role = 'contents'
            $footer = '页码'
            if ($tocPage) { $issues.Add("P$page 重复总目录") }
            $tocPage = $page
            $tocTargets = Read-SlideTargets $part
            foreach ($key in ($fields.Keys | Where-Object { $_ -match '^章节\d+$' } | Sort-Object { [int]$_.Substring(2) })) {
                $suffix = $key.Substring(2)
                $links = @()
                foreach ($field in $key,("编号"+$suffix)) {
                    if (!$shapes[$field]) { continue }
                    foreach ($link in $shapes[$field].SelectNodes(".//*[local-name()='hlinkClick']")) {
                        $links += $tocTargets[$link.GetAttribute('id',$ref)]
                    }
                }
                $contents += @{number=$fields["编号"+$suffix]; title=$fields[$key]; links=$links}
            }
        } elseif ($fields.ContainsKey('YF-30') -and $fields.ContainsKey('YF-33') -and $fields.ContainsKey('YF-53')) {
            $role = 'topic'
            if ($topicPage) { $issues.Add("P$page 重复 P$topicPage 第二议题入口，新增内容改用正文") }
            else { $topicPage = $page }
            Check-SlideValue 'YF-29' '02' '第二议题大号编号'
            foreach ($n in 0..4) {
                Check-SlideValue ('YF-' + (32 + 5*$n)) ('{0:D2}' -f ($n+1)) '条件列表序号'
            }
        } elseif ($fields.ContainsKey('YF-102') -and $fields.ContainsKey('YF-49')) {
            $role = 'body'
            $footer = 'YF-103'
        } elseif ($fields.ContainsKey('YF-12') -and $fields.ContainsKey('YF-13') -and $fields.ContainsKey('YF-9')) {
            $role = 'case'
            $footer = 'YF-8'
        } elseif ($fields.ContainsKey('案例标题')) {
            $role = 'case'
            if ($fields.ContainsKey('页码')) { $footer = '页码' }
        } elseif ($fields.ContainsKey('公司简称') -or $fields.ContainsKey('页码') -or ($general -and $fields.ContainsKey('页标题'))) {
            $role = if ($fields.ContainsKey('公司简称')) { 'about' } else { 'body' }
            $footer = '页码'
        } elseif ($fields.ContainsKey('品牌口号') -or ($draft -and $fields.ContainsKey('YF-4'))) {
            $role = 'closing'
            if ($page -ne $parts.Count) { $issues.Add("P$page 结束页后仍有内容") }
        } else {
            $review.Add("P$page 未识别页面，人工核对用途和编号")
        }
        if ($footer -and ($draft -or $general)) {
            $position = if ($draft) { $page } else { $page - 1 }
            Check-SlideValue $footer ('{0:D2}' -f $position) '页脚'
        }
        $roles += $role
    }
    if ($roles[-1] -ne 'closing') { $review.Add('未识别末页，核对是否有意省略结束页') }
    if ($draft -and !$topicPage) { $review.Add('未识别第二议题入口，核对封面与正文') }
    if ($tocPage) {
        if ($contents.Count -ne $chapters.Count) { $issues.Add("P$tocPage 目录 $($contents.Count) 项与章节入口 $($chapters.Count) 个不符") }
        for ($i=0; $i -lt [Math]::Min($contents.Count,$chapters.Count); $i++) {
            $c = $contents[$i]
            $chapter = $chapters[$i]
            if ($c.number -ne $chapter.number -or $c.title -ne $chapter.title) {
                $issues.Add("P$tocPage 目录与 P$($chapter.page) 章号或名称不符")
            }
            if (!$c.links.Count) { $review.Add("P$tocPage 目录 $($c.title) 未识别文字跳转") }
            foreach ($link in $c.links) {
                if ($link -ne $chapter.part) { $issues.Add("P$tocPage 目录 $($c.title) 跳转目标不符"); break }
            }
        }
    }
} finally { $zip.Dispose() }
$status = if ($issues.Count) { 'BLOCKED' } elseif ($review.Count) { 'REVIEW' } else { 'STRUCTURE_OK' }
$result = [ordered]@{status=$status; pages=$parts.Count; roles=$roles; issues=$issues.ToArray(); review=$review.ToArray()}
if ($PassThru) { return $result }
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$result | ConvertTo-Json -Compress
if ($issues.Count) { exit 1 }
