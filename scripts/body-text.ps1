# Read only body text in the fixed 1280 x 720 masters used by compose and run.
# Captions, headers, source lines and pagination in the margins cannot satisfy
# mandatory body copy. Keep distinct paragraphs separate, joining rich-text runs.
function Get-YeeFungBodyParagraph {
    param([xml]$Slide)
    $ns=[Xml.XmlNamespaceManager]::new($Slide.NameTable)
    $ns.AddNamespace('p','http://schemas.openxmlformats.org/presentationml/2006/main')
    $ns.AddNamespace('a','http://schemas.openxmlformats.org/drawingml/2006/main')
    if($Slide.DocumentElement.GetAttribute('show') -in '0','false','off'){throw 'Unexpected hidden slide'}
    foreach($shape in $Slide.SelectNodes('//p:sp[p:txBody]',$ns)){
        $props=$shape.SelectSingleNode('p:nvSpPr/p:cNvPr',$ns)
        if(!$props -or $props.GetAttribute('hidden') -in '1','true','on'){continue}
        $off=$shape.SelectSingleNode('p:spPr/a:xfrm/a:off',$ns)
        if(!$off){continue}
        $y=[double]$off.GetAttribute('y')/9525
        if($y -lt 90 -or $y -ge 670){continue}
        foreach($para in $shape.SelectNodes('p:txBody/a:p',$ns)){
            ($para.SelectNodes('.//a:t',$ns) | ForEach-Object {$_.InnerText}) -join ''
        }
    }
}
