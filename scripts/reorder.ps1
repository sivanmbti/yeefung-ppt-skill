param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Order,[Parameter(Mandatory)][string]$Output)
# Reorder only complete employee draft decks. All indices refer to displayed order.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$src=(Get-Item -LiteralPath $Source).FullName
$dest=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if($src -notmatch '\.pptx$' -or $dest -notmatch '\.pptx$' -or (Test-Path -LiteralPath $dest)){throw 'Use a new PPTX output'}
$temp=Join-Path (Split-Path -Parent $dest) ([guid]::NewGuid().ToString()+'.tmp')
function Read-PartXml($name){
 $stream=$zip.GetEntry($name).Open()
 try{$doc=New-Object Xml.XmlDocument;$doc.PreserveWhitespace=$true;$doc.XmlResolver=$null;$doc.Load($stream);return $doc}finally{$stream.Dispose()}
}
function Write-PartXml($name,$doc){
 $stream=$zip.GetEntry($name).Open()
 try{$stream.SetLength(0);$doc.Save($stream)}finally{$stream.Dispose()}
}
try{
 [IO.File]::Copy($src,$temp)
 $zip=[IO.Compression.ZipFile]::Open($temp,'Update')
 try{
  $main='ppt/presentation.xml'
  $pres=Read-PartXml $main
  if($pres.SelectSingleNode("//*[local-name()='sectionLst' or local-name()='custShowLst']")){throw 'Unsupported sections or custom shows'}
  $list=$pres.SelectSingleNode("/*/*[local-name()='sldIdLst']")
  $ids=@($list.SelectNodes("*"))
  $count=$ids.Count
  if($count -notin 5,6 -or $Order -notmatch '^[1-6](,[1-6])+$'){throw 'Unsupported draft or order'}
  $seq=[int[]]($Order.Split(','))
  if(($seq|Sort-Object) -join ',' -ne ((1..$count) -join ',') -or $seq[0] -ne 1 -or $seq[-1] -ne $count){throw 'Keep all slides, cover first and closing last'}
  $map=@{}
  $rels=Read-PartXml 'ppt/_rels/presentation.xml.rels'
  foreach($rel in $rels.DocumentElement.ChildNodes){$map[$rel.Id]=$rel.Target}
  $checks=@{}
  $used=@{}
  for($i=0;$i -lt $count;$i++){
   $old=$seq[$i]
   $id=$ids[$old-1]
   $null=$list.AppendChild($id)
   $path='ppt/'+$map[$id.GetAttribute('r:id')]
   if($path -notmatch '^ppt/slides/slide\d+\.xml$'){throw 'Unknown relationship'}
   $doc=Read-PartXml $path
   if($doc.SelectSingleNode("//*[local-name()='hlinkClick' or local-name()='hlinkHover']")){throw 'Linked slides need separate review'}
   $sp=$doc.SelectNodes("//*[local-name()='sp']")
   $names=@($sp|ForEach-Object {$_.SelectSingleNode(".//*[local-name()='cNvPr']").GetAttribute('name')})
   if($i -eq 0){if('YF-17' -notin $names){throw 'Unrecognized cover'};continue}
   if($i -eq ($count-1)){if('YF-4' -notin $names){throw 'Unrecognized ending'};continue}
   $role=if('YF-103' -in $names){'YF-103'}elseif('页码' -in $names){'页码'}elseif('YF-29' -in $names -and 'YF-52' -in $names){'section'}elseif('YF-12' -in $names -and 'YF-9' -in $names){'YF-8'}else{throw 'Unknown layout'}
   if($used[$role]){throw 'Duplicate layout'}
   $used[$role]=$true
   if($role -eq 'section'){continue}
   $xpath="//*[local-name()='sp'][.//*[local-name()='cNvPr' and @name='$role']]//*[local-name()='t']"
   $nodes=$doc.SelectNodes($xpath)
   if($nodes.Count -ne 1 -or $nodes[0].InnerText -ne ('{0:D2}' -f $old)){throw "Unexpected footer $path"}
   $nodes[0].InnerText='{0:D2}' -f ($i+1)
   $checks[$path]=@($xpath,$nodes[0].InnerText)
   Write-PartXml $path $doc
  }
  Write-PartXml $main $pres
 }finally{$zip.Dispose()}
 $zip=[IO.Compression.ZipFile]::OpenRead($temp)
 try{
  $after=Read-PartXml $main
  $actual=@($after.SelectNodes("/*/*[local-name()='sldIdLst']/*")|ForEach-Object {$_.GetAttribute('r:id')})
  if(($actual -join ',') -ne (($seq|ForEach-Object {$ids[$_-1].GetAttribute('r:id')}) -join ',')){throw 'Order mismatch'}
  foreach($path in $checks.Keys){
   $doc=Read-PartXml $path
   if($doc.SelectSingleNode($checks[$path][0]).InnerText -ne $checks[$path][1]){throw 'Footer mismatch'}
  }
 }finally{$zip.Dispose()}
 $report=& (Join-Path $PSScriptRoot 'check-structure.ps1') -File $temp -PassThru
 $expected=if($count -eq 5){'body,case,closing,cover,topic'}else{'about,body,case,closing,cover,topic'}
 if($report.status -ne 'STRUCTURE_OK' -or ($report.roles | Sort-Object) -join ',' -ne $expected){
  throw ("Check slide roles before reordering: " + (($report.issues + $report.review) -join ', '))
 }
 [IO.File]::Move($temp,$dest)
 [ordered]@{status='DRAFT_OK';file=$dest;pages=$count;visualReview=$false;businessReview=$false}|ConvertTo-Json -Compress
}finally{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}

