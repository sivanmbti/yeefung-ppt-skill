# Convert a source-backed manuscript into native slide slots. Never infer missing facts.
[CmdletBinding(DefaultParameterSetName='File')]
param(
 [Parameter(Mandatory,Position=0,ParameterSetName='File')][string]$Manuscript,
 [Parameter(Mandatory,ParameterSetName='Inline')][string]$ContentJson,
 [Parameter(Position=1)][string]$Output,
 [switch]$PlanOnly,
 [string[]]$RequiredText,
 [ValidateRange(0,2147483647)][int]$ExpectedPages=0
)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$inline=$PSCmdlet.ParameterSetName -eq 'Inline'
if(!$PlanOnly -and !$Output){throw 'Provide -Output or use -PlanOnly'}
if($inline){
 $j=ConvertFrom-Json -InputObject $ContentJson
 if($j -isnot [PSCustomObject] -or !$ContentJson.TrimStart().StartsWith('{')){throw 'Expected one manuscript object'}
}else{
 $j=Get-Content -LiteralPath $Manuscript -Raw -Encoding UTF8|ConvertFrom-Json
}
if($j.mode -eq 'brand'){
 if($inline){throw 'Use -Manuscript for brand decks with local assets.'}
 $terms=ConvertTo-Json -InputObject @($RequiredText | Where-Object {$null -ne $_}) -Compress
 $encoded=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($terms))
 $target=if($PlanOnly){'--plan-only'}else{$Output}
 & python -B -X utf8 "$PSScriptRoot/brand_deck.py" $Manuscript $target --expected $ExpectedPages --terms $encoded
 if($LASTEXITCODE -ne 0){throw 'Brand deck failed. Review the source, templates and page capacity.'}
 return
}
if($j.mode -eq 'layout'){
 if($j.cover -isnot [bool] -or $j.cover -or $j.closing){throw 'Body layouts require cover=false and no closing'}
 foreach($part in 'SKILL.md','catalog/templates.json','templates/sales.pptx','scripts/compose_layout.py'){
  if(!(Test-Path -LiteralPath (Join-Path "$PSScriptRoot/.." $part) -PathType Leaf)){
   throw "怡丰制稿文件不可用：$part。请提供本会话可访问的完整技能目录，停止制稿。"
  }
 }
 $target=if($PlanOnly){'--plan-only'}else{$Output}
 $terms=ConvertTo-Json -InputObject @($RequiredText | Where-Object {$null -ne $_}) -Compress
 $encoded=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($terms))
 if($inline){
  # ASCII transport also works with Windows PowerShell 5.1. Never evaluate manuscript text.
  [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($ContentJson)) |
   & python -B -X utf8 "$PSScriptRoot/compose_layout.py" --flow-stdin $target $ExpectedPages $encoded
 }else{
  & python -B -X utf8 "$PSScriptRoot/compose_layout.py" $Manuscript $target $ExpectedPages $encoded
 }
 if($LASTEXITCODE -ne 0){throw 'Layout failed. Check the evidence, shapes and capacity.'}
 return
}
if($j.PSObject.Properties['mode'] -and $j.mode -ne 'normal'){throw 'Use mode=layout for body composition or omit mode for fixed masters.'}
if($j.PSObject.Properties['requiredText']){throw 'Use -RequiredText for fixed masters. The requiredText JSON field requires mode=layout.'}
$pages=@()
foreach($b in $j.blocks){
 if([string]::IsNullOrWhiteSpace($b.topic) -or [string]::IsNullOrWhiteSpace($b.source) -or $b.topic.Length -gt $(if($j.lang -eq 'en'){8}else{5})){throw 'Missing topic or evidence'}
 if($null -ne $b.groupTitles){
  if($b.groupTitles -isnot [array] -or $b.groupTitles.Count -ne 3 -or $b.items.Count -ne 6 -or
     $b.relation -notin 'sequence','parallel' -or $b.tag -or $b.notes -or $b.product -or
     ($b.psobject.Properties.Name -match '^(splitAt|next.*)$')){
   throw 'Use three groupTitles for six pairs with explicit parallel or sequence only. Keep split pages for distinct metadata.'
  }
  $columns=@()
  for($i=0;$i -lt 3;$i++){
   $a=$b.items[2*$i];$d=$b.items[2*$i+1]
   if($a -isnot [array] -or $d -isnot [array] -or $a.Count -ne 2 -or $d.Count -ne 2 -or $b.groupTitles[$i] -isnot [string]){throw 'Expected a group name and two title/detail pairs per column'}
   $columns+=,(@($b.groupTitles[$i])+$a+$d)
  }
  $b.items=$columns
 }
 if($b.items.Count -gt 5){
  if(!$b.splitAt -or [string]::IsNullOrWhiteSpace($b.nextTopic) -or $b.nextTopic.Length -gt $(if($j.lang -eq 'en'){8}else{5})){throw 'Split at a meaningful boundary before rendering'}
  $k=[int]$b.splitAt
  if($k -lt 3 -or $k -gt 5 -or ($b.items.Count-$k) -notin 3,5 -or $k -eq 4){throw 'Unsupported split'}
  $tail=$b.psobject.Copy()
  $tail.topic=$b.nextTopic
  $nextHeading=if(![string]::IsNullOrWhiteSpace($b.nextHeading)){$b.nextHeading}else{([string]$b.heading).Replace($b.topic,$tail.topic)}
  $tail | Add-Member -Force -NotePropertyMembers @{heading=$nextHeading;title=$b.nextTitle;lead=$b.nextLead}
  foreach($field in 'source','tag','notes','relation'){
   $next="next$field"
   if($b.$next){$tail | Add-Member -Force -NotePropertyName $field -NotePropertyValue $b.$next}
  }
  if($b.items.Count-$k -eq 3){
   if([string]::IsNullOrWhiteSpace($tail.title) -or [string]::IsNullOrWhiteSpace($tail.lead)){throw 'Provide nextTitle and nextLead for the continuation'}
   if($b.items[$k].Count -eq 4 -and !$b.nextNotes){throw 'Metric continuation needs its own nextNotes'}
  }
  $tail.items=$b.items[$k..($b.items.Count-1)];$b.items=$b.items[0..($k-1)]
  $pages+=$b;$pages+=$tail
 }else{$pages+=$b}
}
if(!$pages.Count){throw 'Missing body'}
$omitCover=$j.cover -eq $false -and $null -ne $j.cover
$planned=$pages.Count+[int](!$omitCover)+[int]([bool]$j.closing)
if($ExpectedPages -and $ExpectedPages -ne $planned){
 throw "Requested $ExpectedPages pages, planned $planned after splitting ($($pages.Count) body pages). Replan before rendering. Do not discard evidence."
}
foreach($p in $pages){
 foreach($t in @($p.topic,$p.heading,$p.source,$p.title,$p.lead,$p.tag,$p.product,$j.title,$j.subtitle,$j.closing)+@($p.notes)){if("$t" -match '[;|{}\r\n]'){throw 'Reserved character in field'}}
}

$types=@('T01');$lines=@((@($j.title,$j.subtitle)+@($pages.topic)) -join '|')
$groups=@()
foreach($b in $pages){
 $items=@($b.items)
 $lens=@($items|ForEach-Object {@($_).Count}|Select-Object -Unique)
 if($lens.Count -ne 1){throw 'Mixed field counts'}
 $flat=@(foreach($it in $items){foreach($t in $it){if([string]::IsNullOrWhiteSpace($t) -or "$t" -match '[;|{}\r\n]'){throw 'Empty or reserved input'};"$t"}})
 $base=@($b.heading,$b.source,$b.title,$b.lead)
 $key="$($items.Count)/$($lens[0])"
 if($key -ne '3/4' -and $b.notes){throw 'Only metric pages accept notes. Retain business conditions in the body.'}
 switch($key){
 '3/3' {
  if(!$b.product -or $b.product -ne $b.title){throw 'Product title must equal catalog model'}
  $type='S02';$v=@($b.heading,$b.source,$b.tag,$b.product,$b.lead)+$flat
 }
 '3/4' {
  if($b.notes.Count -ne 5 -or $b.relation -notin 'total','independent'){throw 'Declare metric relationship and notes'}
  $type='S06';$v=$base+$flat+@($b.notes)
  if($b.relation -eq 'total' -and ($items[0][1] -ne $items[1][1] -or $items[0][1] -ne $items[2][1] -or [int]$items[0][0] -ne ([int]$items[1][0]+[int]$items[2][0]))){throw 'Inconsistent units or totals'}
 }
 '3/5' {
  if($b.relation -notin 'sequence','parallel'){throw 'Declare sequence or parallel'}
  $type=if($b.relation -eq 'sequence'){'S05'}else{'P05'}
  $v=$base+$flat
 }
 '3/2' {$type='T04';$v=@($b.heading,$b.source,$b.tag,$b.title,$b.lead)+$flat}
 '5/1' {
  if($b.title -or $b.lead -or $b.tag){throw 'T03 only shows topic and five lines. Preserve the additional title, lead or tag in a body item or choose another layout.'}
  $type='T03';$v=$flat
 }
 default {throw "No verified slot pattern for $key. Replan, do not discard content."}
 }
 $groups+=[string]$b.compareGroup
 $types+=$type;$lines+=($v -join '|')
}
if($j.closing){$types+='T05';$lines+=$j.closing}
& "$PSScriptRoot/compose.ps1" -PlanOnly:$PlanOnly -ComparisonGroups $groups -ExpectedPages $ExpectedPages -RequiredText $RequiredText -Brief 'manuscript' -Content ($lines -join ';') -Output $Output -Sequence ($types -join '/') -NoCover:$omitCover -English:($j.lang -eq 'en')
