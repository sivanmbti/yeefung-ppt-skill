param([Parameter(Mandatory)][string]$Content,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$rows=$Content.Split(';')
if($rows.Count -notin 4,5){throw 'Expected 4 or 5 pages separated by semicolons'}
$data=[ordered]@{}
function Add-Fields($row,$keys){
 $parts=$rows[$row].Split('|')
 if($parts.Count -ne $keys.Count){throw "Page $($row+1): expected $($keys.Count) fields, got $($parts.Count)"}
 for($i=0;$i -lt $parts.Count;$i++){$data[$keys[$i]]=$parts[$i].Trim()}
}
Add-Fields 0 @('title','subtitle')
Add-Fields 1 @('topic1','point1','point2','point3','point4','point5')
if($data.topic1.Length -ne 2){throw 'First topic must be two characters'}
$data.left=$data.topic1.Substring(0,1)
$data.right=$data.topic1.Substring(1)
Add-Fields 2 @('topic2','line1','line2','line3','line4','line5')
$data.section=$data.topic2
Add-Fields 3 @('topic3','tag','name','metric','label','key1','body1','key2','body2','key3','body3','source')
$data.heading=$data.topic3
if($rows.Count -eq 5){Add-Fields 4 @('closing')}
foreach($key in $data.Keys){
 if($data[$key] -match '不能承诺|不作.*承诺|不设为.*目标|不编造|不虚构|仅作现状|不写罚款'){throw "Remove editorial instruction from $key"}
}
$temp=[IO.Path]::GetTempFileName()
try{
 [IO.File]::WriteAllText($temp,($data|ConvertTo-Json -Compress))
 & "$PSScriptRoot/run.ps1" -BriefPages $rows.Count -Data $temp -Output $Output
 if($LASTEXITCODE){exit $LASTEXITCODE}
}finally{[IO.File]::Delete($temp)}
