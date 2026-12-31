param([Parameter(Mandatory)][string]$Data,[Parameter(Mandatory)][string]$Output,[switch]$About,[ValidateSet(0,4,5)][int]$BriefPages=0)
$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
Add-Type -AssemblyName System.IO.Compression.FileSystem
$pages=if($About){6}else{5}
$source=Join-Path $PSScriptRoot $(if($About){'../templates/text5-about.pptx'}else{'../templates/text5.pptx'})
if([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([IO.File]::ReadAllBytes($source))).Replace("-","") -ne $(if($About){'ad293b751ad386a49e3d2f99df28eabd347a51179062dc36496e88cc1187c6e8'}else{'85a7725b42c53f4808b715a18d652bb5b39ce0c3a758132cb5e3e7744d6ac439'})){throw 'Unverified template version'}
$target=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if([IO.Path]::GetExtension($target) -ne '.pptx' -or (Test-Path -LiteralPath $target)){throw 'Choose a new .pptx path'}
$values=Get-Content -LiteralPath $Data -Raw -Encoding UTF8 | ConvertFrom-Json
$limits=@{}
$spec=Get-Content -LiteralPath (Join-Path $PSScriptRoot '../catalog/templates.json') -Raw -Encoding UTF8 | ConvertFrom-Json
foreach($field in $spec.limits.PSObject.Properties){$limits[$field.Name]=$field.Value}
if($BriefPages){
 if($About){throw 'BriefPages cannot include About'}
 $pages=$BriefPages
 $focus=$null -ne $values.PSObject.Properties['heading']
 if(!$focus){
 foreach($key in @('heading','source','tag','name','metric','label','key1','body1','key2','body2','key3','body3')){$limits.Remove($key)}

 $limits['action']=5
 foreach($i in 1..5){$limits["step$i"]=29}}
 if($pages -eq 4){$limits.Remove('closing')}
}
if($limits.ContainsKey('closing')){$values | Add-Member -Force NoteProperty closing '智造空间、驱动效率、赋能未来'}
$errorsList=@()
foreach($key in $limits.Keys){
 $prop=$values.PSObject.Properties[$key]
 if(!$prop -or $prop.Value -isnot [string] -or !$prop.Value.Trim()){$errorsList+="missing text $key";continue}
 $v=$prop.Value
 if($v.Length -gt $limits[$key] -or $v -match '[\x00-\x1f{}]' -or $v -ne $v.Trim()){$errorsList+="$key length $($v.Length), max $($limits[$key]); use plain single-line text"}
}
foreach($k in $values.PSObject.Properties.Name){if(!$limits.ContainsKey($k)){$errorsList+="unknown $k"}}
if($BriefPages -and $errorsList.Count){throw ($errorsList -join ", ")}
if($errorsList.Count){[Console]::Error.WriteLine(($errorsList -join ', '));exit 1}
$tmp=Join-Path (Split-Path -Parent $target) ([guid]::NewGuid().ToString()+'.tmp')
try{
 [IO.File]::Copy($source,$tmp)
 $zip=[IO.Compression.ZipFile]::Open($tmp,'Update')
 $seen=@{}
 $texts=@{}
 try{
  if($BriefPages){
   function Read-PartXml($path){
    $stream=$zip.GetEntry($path).Open()
    try{$xml=New-Object Xml.XmlDocument;$xml.PreserveWhitespace=$true;$xml.Load($stream);return $xml}finally{$stream.Dispose()}
   }
   function Write-PartXml($path,$xml){
    $stream=$zip.GetEntry($path).Open()
    try{$stream.SetLength(0);$xml.Save($stream)}finally{$stream.Dispose()}
   }
   if(!$focus){$copy=Read-PartXml 'ppt/slides/slide3.xml'
   foreach($t in $copy.SelectNodes("//*[local-name()='t']")){
    $t.InnerText=$t.InnerText.Replace('{{section}}','{{action}}').Replace('{{line','{{step')
   }
   $copy.SelectSingleNode("//*[local-name()='t']").InnerText='03'
   Write-PartXml 'ppt/slides/slide4.xml' $copy
   Write-PartXml 'ppt/slides/_rels/slide4.xml.rels' (Read-PartXml 'ppt/slides/_rels/slide3.xml.rels')}
   if($pages -eq 4){
    foreach($path in @('ppt/presentation.xml','ppt/_rels/presentation.xml.rels','[Content_Types].xml')){
     $xml=Read-PartXml $path
     $node=$xml.SelectSingleNode("//*[local-name()='sldIdLst']/*[last()] | //*[@Target='slides/slide5.xml'] | //*[@PartName='/ppt/slides/slide5.xml']")
     [void]$node.ParentNode.RemoveChild($node)
     Write-PartXml $path $xml
    }
    $zip.GetEntry('ppt/slides/slide5.xml').Delete()
    $zip.GetEntry('ppt/slides/_rels/slide5.xml.rels').Delete()
   }
  }
  foreach($i in 1..$pages){
   $part=$zip.GetEntry("ppt/slides/slide$i.xml")
   $stream=$part.Open()
   try{
    $doc=New-Object Xml.XmlDocument
    $doc.PreserveWhitespace=$true
    $doc.Load($stream)
    if($i -eq 2){
     foreach($key in 'left','right'){
      $title=$doc.SelectSingleNode("//*[local-name()='t' and text()='{{$key}}']/ancestor::*[local-name()='sp'][1]")
      $off=$title.SelectSingleNode("./*[local-name()='spPr']/*[local-name()='xfrm']/*[local-name()='off']")
      $off.SetAttribute('x',$(if($key -eq 'left'){'1038225'}else{'1762125'}))
      $off.SetAttribute('y','2857500')
     }
    }
    foreach($node in $doc.SelectNodes("//*[local-name()='t']")){
     if($node.InnerText -match '\{\{(\w+)\}\}'){
      $key=$Matches[1]
      $node.InnerText=$node.InnerText.Replace($Matches[0],$values.$key)
      $seen[$key]=$true
     }
    }
    if($doc.OuterXml.Contains('{{')){throw "Unresolved field on page $i"}
    $texts[$i]=$doc.DocumentElement.InnerText
    $stream.Position=0
    $stream.SetLength(0)
    $doc.Save($stream)
   }finally{$stream.Dispose()}
  }
 }finally{$zip.Dispose()}
 if($seen.Count -ne $limits.Count){throw "Template mismatch: $($seen.Keys -join ',')"}
 $zip=[IO.Compression.ZipFile]::OpenRead($tmp)
 try{
  if(@($zip.Entries | Where-Object FullName -Match '^ppt/slides/slide\d+\.xml$').Count -ne $pages){throw 'Invalid slide count'}
  foreach($i in 1..$pages){
   $reader=New-Object IO.StreamReader($zip.GetEntry("ppt/slides/slide$i.xml").Open())
   try{$xml=[xml]$reader.ReadToEnd()}finally{$reader.Dispose()}
   if($xml.DocumentElement.InnerText -cne $texts[$i]){throw "Readback failed on page $i"}
  }
 }finally{$zip.Dispose()}
 [IO.File]::Move($tmp,$target)
 [ordered]@{status='DRAFT_OK';file=$target;pages=$pages;visualReview=$false;businessReview=$false}|ConvertTo-Json -Compress
}finally{if([IO.File]::Exists($tmp)){[IO.File]::Delete($tmp)}}





