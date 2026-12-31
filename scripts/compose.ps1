param([Parameter(Mandatory)][string]$Brief,[Parameter(Mandatory)][string]$Content,[string]$Output,[switch]$PlanOnly,[string]$Sequence,[switch]$English,[switch]$NoCover,[string[]]$ComparisonGroups,[string[]]$RequiredText,[ValidateRange(0,2147483647)][int]$ExpectedPages=0)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$root=Join-Path $PSScriptRoot '../templates'
if(!$PlanOnly){
if(!$Output){throw 'Provide -Output or use -PlanOnly'}
$dest=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if($dest -notmatch '\.pptx$' -or (Test-Path -LiteralPath $dest)){throw 'Choose a new .pptx filename'}
}
if($Sequence){
 if($Sequence -notmatch "^T01(/(T04|T03|S05|P05|S06|S02))+(/T05)?$"){throw "Invalid sequence"}
 $ids=$Sequence.Split("/");$route=$Sequence
}else{
$plan=(& "$PSScriptRoot/select.ps1" -Brief $Brief -Assets '主题,重点,三条依据,结语,五个独立要点,五条说明')|ConvertFrom-Json
$ids=@($plan|ForEach-Object {$_.candidate})
$ids[0]='T01'
$route=$ids -join '/'
if($route -notin 'T01/S06/S05/T04','T01/T04/S05/T03/T05','T01/T02/S05/T04/T05'){throw "Unsupported route $route"}
}
$rows=$Content.Split(';')
if($rows.Count -ne $ids.Count){throw "Expected $($ids.Count) pages"}
$parts=@{}
function Read-Zip($file){
 $z=[IO.Compression.ZipFile]::OpenRead($file)
 try{foreach($e in $z.Entries){
  $a=$e.Open();$m=[IO.MemoryStream]::new()
  try{$a.CopyTo($m);$parts[$e.FullName]=$m.ToArray()}finally{$a.Dispose();$m.Dispose()}
 }}finally{$z.Dispose()}
}
Read-Zip (Join-Path $root 'text5.pptx')
Read-Zip (Join-Path $root 'flow-parts.zip')
$enc=[Text.UTF8Encoding]::new($false)
function XmlPart($key){$x=[xml]::new();$x.PreserveWhitespace=$true;$x.LoadXml($enc.GetString($parts[$key]).TrimStart([char]65279));return $x}
$out=$parts.Clone()
foreach($k in $parts.Keys){
 if($k -match '^image\d+\.'){ $out["ppt/media/flow-$k"]=$parts[$k] }
 if(!$k.Contains('/') -and $k -ne '[Content_Types].xml'){$out.Remove($k)}
}
$cover=$rows[0].Split('|')
$topicCount=$ids.Count-1-[int]($ids[-1] -eq 'T05')
if($cover.Count -ne ($topicCount+2)){throw "Cover needs two title fields and $topicCount topics in body order"}
if(!$NoCover -and (!$cover[0].Trim() -or !$cover[1].Trim())){throw 'Missing cover title or subtitle'}
for($topicIndex=2;$topicIndex -lt $cover.Count;$topicIndex++){
 if(!$cover[$topicIndex].Trim()){throw "Missing topic for body page $($topicIndex-1)"}
}
if($NoCover -and !$Sequence){throw 'NoCover requires manuscript'}
$transition=0
if($ComparisonGroups -and $ComparisonGroups.Count -ne $topicCount){throw 'Comparison groups must correspond to body pages'}
$rhythm=@()
$alerts=@()
$offset=[int]$NoCover.IsPresent
for($i=1+$offset;$i -le $ids.Count;$i++){
 $pos=$i-$offset
 $id=$ids[$i-1];$parallel=$id -eq "P05";if($parallel){$id="S05"};$n=[int]$id.Substring(1);$v=$rows[$i-1].Split('|')
 $src="ppt/slides/slide$n.xml";$rel="ppt/slides/_rels/slide$n.xml.rels"
 $map=@{page=('{0:D2}' -f $pos)}
 switch($id){
 S02 {
  $src='2.xml';$rel='2.rels'
  $keys='f4 f5 f7 f8 f9 f10 u10 f11 f12 u12 f13 f14 u14 f15'
  $limits=20,36,6,12,60,6,4,15,6,4,15,6,4,15
  $catalog=Join-Path $root '../assets'
  $match=@(Get-Content -LiteralPath "$catalog/catalog.json" -Raw -Encoding UTF8|ConvertFrom-Json|ForEach-Object {$_}|Where-Object {$_.name -eq $v[3]})
  if($match.Count -ne 1 -or $match[0].file -notmatch '^(agv|image[0-9]+)\.png$' -or $match[0].file -eq 'studio.png'){throw "No exact product asset for $($v[3])"}
  $asset=Join-Path $catalog $match[0].file
  if($match[0].file -eq 'agv.png'){
   $out["ppt/media/product$i.png"]=[IO.File]::ReadAllBytes((Get-Item -LiteralPath $asset).FullName)
  }else{
   $salesZip=[IO.Compression.ZipFile]::OpenRead((Join-Path $root 'sales.pptx'))
   try{
    $entry=$salesZip.GetEntry("ppt/media/"+$match[0].file)
    if(!$entry){throw 'Missing model image'}
    $stream=$entry.Open();$memory=New-Object IO.MemoryStream
    try{$stream.CopyTo($memory);$out["ppt/media/product$i.png"]=$memory.ToArray()}finally{$memory.Dispose();$stream.Dispose()}
   }finally{$salesZip.Dispose()}
  }
 }
 T01 {if($v.Count -ne 5){$v=@($v[0],$v[1],'-','-','-')};$keys='title subtitle topic1 topic2 topic3';$limits=7,7,5,5,5}
 T02 {$keys='point1 point2 point3 point4 point5';$limits=@(14)*5;$map.title=$cover[0];if($cover[2].Length -ne 2){throw 'Topic1 requires 2 characters'};$map.left=$cover[2][0];$map.right=$cover[2][1]}
 T03 {$keys='line1 line2 line3 line4 line5';$limits=@(29)*5;$map.section=$cover[$i]}
 T04 {$keys='heading source tag name metric label key1 body1 key2 body2 key3 body3';$limits=18,30,8,10,5,6,5,28,5,28,5,28}
 T05 {$v=@('智造空间、驱动效率、赋能未来');$keys='closing';$limits=@(14)}
 S05 {$src=if($parallel -or (!$Sequence -and $route.Contains('T03'))){'dual.xml'}else{'5.xml'};$rel='5.rels';$keys='f0 f1 f3 f4 f6 f7 f8 f9 f10 f12 f13 f14 f15 f16 f18 f19 f20 f21 f22';$limits=@(18,36,18,46)+@(9,8,34,8,34)*3}
 S06 {$src='6.xml';$rel='6.rels';$keys='f0 f1 f3 f4 f5 f6 f7 f8 f9 f10 f11 f12 f13 f14 f16 f17 f18 f19 f20 f21 f22';$limits=18,36,18,46,2,1,8,32,2,2,8,32,1,2,8,32,6,44,6,44,40}
 }
 if($id -eq 'T04' -and $v.Count -eq 11){
  $keys='heading source tag name label key1 body1 key2 body2 key3 body3'
  $limits=18,30,6,10,36,5,28,5,28,5,28
 }
 if($English){$limits=@($limits|ForEach-Object {[math]::Ceiling($_*1.6)})}
 $fields=$keys.Split(' ')
 if($v.Count -ne $fields.Count){throw "Page $i $id needs $($fields.Count) fields, got $($v.Count)"}
 for($j=0;$j -lt $v.Count;$j++){
  $t=$v[$j].Trim()
  if(!$t -or $t.Length -gt $limits[$j] -or $t -match '[{}\x00-\x1F]'){throw "Page $i field $($j+1) required, max $($limits[$j]): $t"}
  if($id -eq 'S02' -and $fields[$j] -match '^u'){$t=[char]160+$t}
  $map[$fields[$j]]=$t
 }
 if($id -notin 'T01','T05'){
  # A text-capacity proxy, not an estimate of rendered area.
  $used=0;$capacity=0
  for($f=0;$f -lt $fields.Count;$f++){
   if($id -in 'S02','S05','S06','T04' -and $f -lt 2){continue}
   $used+=$v[$f].Trim().Length
   $capacity+=$limits[$f]
  }
  $group=if($ComparisonGroups){([string]$ComparisonGroups[$i-2]).Trim()}else{''}
  $family=if($id -eq 'S05'){'columns'}else{$id}
  $rhythm+=[pscustomobject]@{page=$pos;family=$family;group=$group;load=[int][Math]::Round(100*$used/$capacity)}
 }
 if($id -eq 'S06' -and !$Sequence){
  if($v[4] -notmatch '^\d+$' -or $v[8] -notmatch '^\d+$' -or $v[12] -notmatch '^\d+$' -or [int]$v[4] -ne ([int]$v[8]+[int]$v[12])){throw 'Check total and subtotals'}
 }
 $numbered=$false
 $doc=XmlPart $src
 if($id -eq 'T04' -and $v.Count -eq 11){
  $shapes=$doc.SelectNodes("//*[local-name()='sp']")
  $body=$shapes[7]
  [void]$shapes[6].ParentNode.RemoveChild($shapes[6])
  $body.SelectSingleNode(".//*[local-name()='off']").SetAttribute('y',[string](312*9525))
  $size=$body.SelectSingleNode(".//*[local-name()='ext' and @cx]")
  $size.SetAttribute('cx',[string](376*9525));$size.SetAttribute('cy',[string](96*9525))
  $bp=$body.SelectSingleNode(".//*[local-name()='bodyPr']")
  $bp.SetAttribute('wrap','square');$bp.SetAttribute('anchor','t')
  $pp=$body.SelectSingleNode(".//*[local-name()='pPr']")
  if($English){$pp.SetAttribute('algn','l')}else{$pp.SetAttribute('algn','just')}
  $pp.InnerXml='<a:lnSpc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:spcPts val="2400"/></a:lnSpc>'
 }

 if($id -eq 'T01' -and $cover.Count -ne 5){
  $sp=@($doc.SelectNodes("//*[local-name()='sp']"))
  foreach($index in 1,4,7){$g=$sp[$index].ParentNode;[void]$g.ParentNode.RemoveChild($g)}
  foreach($index in 10,11){[void]$sp[$index].ParentNode.RemoveChild($sp[$index])}
 }
 foreach($node in $doc.SelectNodes("//*[local-name()='creationId' and @val]")){$node.SetAttribute('val',[string](501000+$i))}
 if($Sequence -and $id -eq 'S06'){
  $sh=$doc.SelectNodes("//*[local-name()='sp']")
  foreach($pair in @(@(5,6,4),@(9,10,8))){
   if($v[$pair[2]].Length -eq 1){
    $off=$sh[$pair[1]].SelectSingleNode(".//*[local-name()='off']")
    $off.SetAttribute('x',[string]([int]$off.GetAttribute('x')-27*9525))
   }
  }
 }
 if($English){
  foreach($pp in $doc.SelectNodes("//*[local-name()='pPr' and @algn='just']")){$pp.SetAttribute('algn','l')}
  foreach($txt in $doc.SelectNodes("//*[local-name()='t']")){
   if($txt.InnerText -eq '深圳怡丰自动化科技有限公司'){$txt.InnerText=''}
  }
 }

 foreach($a in $doc.SelectNodes("//*[local-name()='t']")){
  if($a.InnerText -match '^\{\{(\w+)\}\}$'){
   if(!$map.ContainsKey($Matches[1])){throw "Missing $($Matches[1])"}
   $a.InnerText=[string]$map[$Matches[1]]
  }elseif($id -eq 'T04' -and $a.InnerText -eq '04'){$a.InnerText=$map.page}
  elseif($id -eq 'T03' -and $a.InnerText -eq '02' -and !$numbered){$a.InnerText=('{0:D2}' -f (++$transition));$numbered=$true}
 }
 $out["ppt/slides/slide$pos.xml"]=$enc.GetBytes($doc.OuterXml)
 $out["ppt/slides/_rels/slide$pos.xml.rels"]=$parts[$rel]
 if($id -eq 'S02'){$out["ppt/slides/_rels/slide$pos.xml.rels"]=$enc.GetBytes($enc.GetString($parts[$rel]).Replace('product.png',"product$i.png"))}
}
# Group adjacent pages, including S05/P05 which share the same geometry.
for($start=0;$start -lt $rhythm.Count;){
 $first=$rhythm[$start];$end=$start+1;$comparison=!!$first.group
 while($end -lt $rhythm.Count -and $rhythm[$end].family -eq $first.family){
  if($rhythm[$end].group -ne $first.group){$comparison=$false}
  $end++
 }
 if($end-$start -ge 3 -and !$comparison){
  $tip=if($first.family -eq 'S02'){'同类产品对照保留锚点，检查型号与配图。'}else{'检查中间页是否需要先讲结论。保留真实流程或并列关系。'}
  $alerts+="第 $($first.page)–$($rhythm[$end-1].page) 页连续同构。$tip"
 }
 $start=$end
}
for($k=1;$k -lt $rhythm.Count;$k++){
 $prev=$rhythm[$k-1];$cur=$rhythm[$k]
 if($prev.group -and $prev.group -eq $cur.group -and $prev.family -ne $cur.family){
  $alerts+="第 $($prev.page)–$($cur.page) 页属于同一对照组，版式不同，请核对比较项位置和顺序。"
 }
 if($prev.family -eq $cur.family -and [Math]::Abs($prev.load-$cur.load) -ge 40){
  $alerts+="第 $($prev.page)–$($cur.page) 页文字容量占比从 $($prev.load)% 变为 $($cur.load)%。请看实际换行与留白，勿删减业务条件。"
 }
}
if($NoCover){$ids=@($ids[1..($ids.Count-1)]);$route=$ids -join '/'}
if($PlanOnly){
 if($ExpectedPages -and $ExpectedPages -ne $ids.Count){throw "Expected $ExpectedPages pages, planned $($ids.Count)"}
 [ordered]@{status='PLAN_ONLY';pages=$ids.Count;route=$route;body=@($rhythm);layoutHints=$alerts;requiredTextChecked=$false;reviewed=$false}|ConvertTo-Json -Depth 4 -Compress
 return
}
$types=XmlPart '[Content_Types].xml'
$pres=XmlPart 'ppt/presentation.xml'
$rels=XmlPart 'ppt/_rels/presentation.xml.rels'
$list=$pres.SelectSingleNode("//*[local-name()='sldIdLst']")
$ref=$list.FirstChild.CloneNode($true)
$list.RemoveAll()
$refRel=$rels.SelectSingleNode("//*[@Target='slides/slide1.xml']").CloneNode($true)
$refType=$types.SelectSingleNode("//*[@PartName='/ppt/slides/slide1.xml']").CloneNode($true)
foreach($node in @($rels.DocumentElement.ChildNodes)){if($node.Target -match '^slides/slide\d+\.xml$'){[void]$rels.DocumentElement.RemoveChild($node)}}
foreach($node in @($types.DocumentElement.ChildNodes)){if($node.PartName -match '^/ppt/slides/slide\d+\.xml$'){[void]$types.DocumentElement.RemoveChild($node)}}
foreach($k in @($out.Keys)){if($k -match '^ppt/slides/(_rels/)?slide(\d+)\.xml(.rels)?$' -and [int]$Matches[2] -gt $ids.Count){$out.Remove($k)}}
foreach($p in 1..$ids.Count){
 $r=$refRel.CloneNode($true);$r.Id="rIdBody$p";$r.Target="slides/slide$p.xml";[void]$rels.DocumentElement.AppendChild($r)
 $a=$ref.CloneNode($true);$a.SetAttribute('id',[string](300+$p));$a.GetAttributeNode('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships').Value="rIdBody$p";[void]$list.AppendChild($a)
 $o=$refType.CloneNode($true);$o.PartName="/ppt/slides/slide$p.xml";[void]$types.DocumentElement.AppendChild($o)
}
$out['ppt/presentation.xml']=$enc.GetBytes($pres.OuterXml)
$out['ppt/_rels/presentation.xml.rels']=$enc.GetBytes($rels.OuterXml)
$props=XmlPart 'docProps/app.xml'
foreach($node in @($props.SelectNodes("//*[local-name()='TitlesOfParts' or local-name()='HeadingPairs']"))){[void]$node.ParentNode.RemoveChild($node)}
$props.DocumentElement.Slides=[string]$ids.Count
$out['docProps/app.xml']=$enc.GetBytes($props.OuterXml)
if(!$types.SelectSingleNode("//*[@Extension='svg']")){
 $svg=$types.CreateElement("Default",$types.DocumentElement.NamespaceURI)
 $svg.SetAttribute('Extension','svg');$svg.SetAttribute('ContentType','image/svg+xml')
 [void]$types.DocumentElement.PrependChild($svg)
}
if($ids[1] -ne 'T02'){
 $node=$types.SelectSingleNode("//*[@PartName='/ppt/notesSlides/notesSlide2.xml']")
 if($node){[void]$node.ParentNode.RemoveChild($node)}
 $out.Remove('ppt/notesSlides/notesSlide2.xml');$out.Remove('ppt/notesSlides/_rels/notesSlide2.xml.rels')
}
$out['[Content_Types].xml']=$enc.GetBytes($types.OuterXml)
$tmp=Join-Path (Split-Path $dest) ([guid]::NewGuid().ToString()+'.tmp')
try{
 $z=[IO.Compression.ZipFile]::Open($tmp,'Create')
 try{foreach($k in $out.Keys){
  $stream=$z.CreateEntry($k).Open()
  try{$stream.Write($out[$k],0,$out[$k].Length)}finally{$stream.Dispose()}
 }}finally{$z.Dispose()}
 # Validate the saved package before exposing a draft.
 $archive=[IO.Compression.ZipFile]::OpenRead($tmp)
 try{
  function Read-ComposedPart($name){
   $part=$archive.GetEntry($name)
   if(!$part){throw "Missing package part: $name"}
   $stream=$part.Open()
   try{$xml=[xml]::new();$xml.XmlResolver=$null;$xml.Load($stream);return $xml}finally{$stream.Dispose()}
  }
  $deck=Read-ComposedPart 'ppt/presentation.xml'
  $orderedSlides=$deck.SelectNodes("//*[local-name()='sldIdLst']/*[local-name()='sldId']")
  $slideCount=$orderedSlides.Count
  $savedRels=Read-ComposedPart 'ppt/_rels/presentation.xml.rels'
  $byId=@{}
  foreach($link in $savedRels.DocumentElement.ChildNodes){
   if($link.NodeType -ne 'Element'){continue}
   $rid=$link.GetAttribute('Id')
   if(!$rid -or $byId.ContainsKey($rid)){throw 'Missing or duplicate relationship ID in presentation'}
   $byId[$rid]=$link
  }
  if($slideCount -ne $ids.Count -or ($ExpectedPages -and $slideCount -ne $ExpectedPages)){
   throw "Page count mismatch: output $slideCount, planned $($ids.Count), requested $ExpectedPages. Replan without dropping content."
  }
  if($RequiredText.Count -gt 0){. "$PSScriptRoot/body-text.ps1"}
  $body=foreach($n in 1..$slideCount){
   $rid=$orderedSlides.Item($n-1).GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
   $link=$byId[$rid]
   if(!$link -or $link.GetAttribute('Type') -notmatch '/slide$' -or $link.GetAttribute('TargetMode') -eq 'External' -or $link.GetAttribute('Target') -cne "slides/slide$n.xml"){
    throw "Unexpected presentation order or broken slide relationship on page $n"
   }
   $page=Read-ComposedPart ("ppt/"+$link.GetAttribute('Target'))
   if($page.DocumentElement.GetAttribute('show') -in '0','false','off'){throw "Unexpected hidden slide on page $n"}
   if($ids[$n-1] -in 'T01','T05'){continue}
   if($RequiredText.Count -gt 0){Get-YeeFungBodyParagraph $page}
  }
  for($i=0;$i -lt $RequiredText.Count;$i++){
   $term=$RequiredText[$i]
   if([string]::IsNullOrWhiteSpace($term) -or !($body|Where-Object {$_.Contains($term)})){
    throw "Missing mandatory text #$($i+1) in body slides"
   }
  }
 }finally{$archive.Dispose()}
 [IO.File]::Move($tmp,$dest)
 [ordered]@{status='DRAFT_OK';file=$dest;pages=$slideCount;route=$route;layoutHints=$alerts;requiredTextChecked=($RequiredText.Count -gt 0);reviewed=$false}|ConvertTo-Json -Compress
}finally{if([IO.File]::Exists($tmp)){[IO.File]::Delete($tmp)}}
