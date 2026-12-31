param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output,
      [Parameter(Mandatory)][string]$Topic,[Parameter(Mandatory)][string]$Pages)
# Append one or two editable body pages to a known text5 draft, without Office.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$src=(Get-Item -LiteralPath $Source).FullName
$dest=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if($src -notmatch '\.pptx$' -or $dest -notmatch '\.pptx$' -or (Test-Path -LiteralPath $dest)){throw 'Choose a new PPTX path'}
$rows=$Pages.Split(';')
if($rows.Count -gt 2 -or !$Topic.Trim() -or $Topic.Length -gt 5 -or ($Pages+$Topic) -match '[{}\x00-\x1F]'){throw 'Expected 1-2 pages and a topic of 1-5 characters'}
foreach($row in $rows){
    $cells=$row.Split('|')
    if($cells.Count -ne 6 -or $cells[0] -notmatch '^[一-鿿]{2}$'){throw 'Each page needs a two-character heading and five points'}
    foreach($c in $cells){if(!$c.Trim() -or $c.Length -gt 14){throw 'Use 1-14 characters per point'}}
}
$check=Join-Path $PSScriptRoot 'check-structure.ps1'
function Read-DeckXml($path){
    $stream=$zip.GetEntry($path).Open()
    try{$doc=New-Object Xml.XmlDocument;$doc.PreserveWhitespace=$true;$doc.XmlResolver=$null;$doc.Load($stream);return $doc}finally{$stream.Dispose()}
}
function Save-DeckXml($path,$doc,[switch]$NewPart){
    $entry=$zip.GetEntry($path)
    if($NewPart){
        if($entry){throw "Part already exists: $path"}
        $entry=$zip.CreateEntry($path)
    }
    $stream=$entry.Open()
    try{$stream.SetLength(0);$doc.Save($stream)}finally{$stream.Dispose()}
}
function Set-DeckText($doc,$name,$value){
    $nodes=$doc.SelectNodes("//*[local-name()='sp'][.//*[local-name()='cNvPr' and @name='$name']]//*[local-name()='t']")
    if($nodes.Count -ne 1){throw "Cannot safely edit $name"}
    $nodes[0].InnerText=$value
}
$temp=Join-Path (Split-Path -Parent $dest) ([guid]::NewGuid().ToString()+'.tmp')
try{
    [IO.File]::Copy($src,$temp)
    $r=& $check -File $temp -PassThru
    $order=$r.roles -join ','
    if($r.status -ne 'STRUCTURE_OK' -or $order -notin 'cover,body,topic,case,closing','cover,about,body,topic,case,closing','cover,body,topic,case,about,closing'){throw 'Unsupported source or already expanded'}
    $zip=[IO.Compression.ZipFile]::Open($temp,'Update')
    try{
        $main='ppt/presentation.xml'
        $relPath='ppt/_rels/presentation.xml.rels'
        $pres=Read-DeckXml $main
        $rels=Read-DeckXml $relPath
        $types=Read-DeckXml '[Content_Types].xml'
        if($pres.SelectSingleNode("//*[local-name()='sectionLst' or local-name()='custShowLst']")){throw 'Manual review required for sections or custom shows'}
        $list=$pres.SelectSingleNode("/*/*[local-name()='sldIdLst']")
        $ids=@($list.SelectNodes('*'))
        $maxId=($ids | ForEach-Object {[long]$_.GetAttribute('id')} | Measure-Object -Maximum).Maximum
        $map=@{}
        foreach($rel in $rels.DocumentElement.ChildNodes){$map[$rel.Id]=$rel}
        for($i=0;$i -lt $ids.Count;$i++){
            $rel=$map[$ids[$i].GetAttribute('r:id')]
            $path='ppt/'+$rel.Target
            if($path -notmatch '^ppt/slides/slide\d+\.xml$'){throw 'Unsupported slide path'}
            $doc=Read-DeckXml $path
            if($doc.SelectSingleNode("//*[local-name()='hlinkClick' or local-name()='hlinkHover']") -or $doc.DocumentElement.InnerText.Contains('{{')){throw 'Linked or unfilled deck'}
            switch($r.roles[$i]){
                'cover' { Set-DeckText $doc 'YF-22' $Topic; Save-DeckXml $path $doc }
                'body' {
                    $body=$doc
                    $bodyRel=$rel
                    $layout=Read-DeckXml ('ppt/slides/_rels/'+[IO.Path]::GetFileName($path)+'.rels')
                    foreach($link in @($layout.DocumentElement.SelectNodes('*'))){
                        if($link.Type -like '*/notesSlide'){$null=$layout.DocumentElement.RemoveChild($link)}
                        elseif($link.Type -notmatch '/(image|slideLayout)$' -or $link.TargetMode -eq 'External'){throw 'Unsupported body assets'}
                    }
                    if($body.SelectNodes("//*[local-name()='sp']/*[local-name()='txBody'][.//*[local-name()='t']]").Count -ne 19){throw 'Custom body requires manual editing'}
                }
                'case' {
                    $anchor=$ids[$i];$casePosition=$i+1
                    Set-DeckText $doc 'YF-8' ('{0:D2}' -f ($i+1+$rows.Count));Save-DeckXml $path $doc
                }
                'about' {
                    if($i -gt 1){Set-DeckText $doc '页码' ('{0:D2}' -f ($i+1+$rows.Count));Save-DeckXml $path $doc}
                }
            }
        }
        for($j=0;$j -lt $rows.Count;$j++){
            $cells=$rows[$j].Split('|')
            $copy=$body.CloneNode($true)
            Set-DeckText $copy 'YF-11' $cells[0].Substring(0,1)
            Set-DeckText $copy 'YF-14' $cells[0].Substring(1)
            Set-DeckText $copy 'YF-103' ('{0:D2}' -f ($casePosition+$j))
            $keys=24,31,37,43,49
            for($k=0;$k -lt 5;$k++){Set-DeckText $copy ('YF-'+$keys[$k]) $cells[$k+1]}
            foreach($node in $copy.SelectNodes("//*[local-name()='creationId']")){
                if($node.HasAttribute('id')){$node.SetAttribute('id',[guid]::NewGuid().ToString('B').ToUpper())}
                if($node.HasAttribute('val')){$node.SetAttribute('val',[string](Get-Random -Minimum 1 -Maximum 2147483647))}
            }
            $file='slide'+($ids.Count+$j+1)+'.xml'
            Save-DeckXml "ppt/slides/$file" $copy -NewPart
            Save-DeckXml "ppt/slides/_rels/$file.rels" $layout -NewPart
            $link=$bodyRel.CloneNode($true)
            $rid='rIdYF'+[guid]::NewGuid().ToString('N')
            $link.SetAttribute('Id',$rid);$link.SetAttribute('Target',"slides/$file")
            $null=$rels.DocumentElement.AppendChild($link)
            $id=$anchor.CloneNode($true)
            $id.SetAttribute('id',[string]($maxId+1+$j));$id.SetAttribute('r:id',$rid)
            $null=$list.InsertBefore($id,$anchor)
            $type=$types.CreateElement('Override',$types.DocumentElement.NamespaceURI)
            $type.SetAttribute('PartName',"/ppt/slides/$file")
            $type.SetAttribute('ContentType','application/vnd.openxmlformats-officedocument.presentationml.slide+xml')
            $null=$types.DocumentElement.AppendChild($type)
        }
        Save-DeckXml $main $pres
        Save-DeckXml $relPath $rels
        Save-DeckXml '[Content_Types].xml' $types
    }finally{$zip.Dispose()}
    $after=& $check -File $temp -ExpectedTopic2 $Topic -PassThru
    if($after.status -ne 'STRUCTURE_OK' -or $after.pages -ne ($ids.Count+$rows.Count)){throw ('Output check failed '+($after.issues -join ','))}
    [IO.File]::Move($temp,$dest)
    [ordered]@{status='DRAFT_OK';file=$dest;pages=$after.pages;insertedPages=@($casePosition..($casePosition+$rows.Count-1));roles=$after.roles;structure=$after.status;visualReview=$false;businessReview=$false}|ConvertTo-Json -Compress
}finally{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}
