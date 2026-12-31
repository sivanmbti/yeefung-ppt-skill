param([string]$Brief="",[string]$Assets="",[string]$Roles="",[switch]$Detailed)
$ErrorActionPreference="Stop"
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$base=Split-Path $PSScriptRoot
$lib=Get-Content "$base/references/selection.json" -Raw -Encoding UTF8|ConvertFrom-Json
$have=@($Assets.Split(',')|ForEach-Object {$_.Trim()})
$sales=Test-Path "$base/templates/sales.pptx"
$general=Test-Path "$base/templates/怡丰品牌演示-通用版-PPT静态编辑版-v1.0.pptx"
$short=Test-Path "$base/templates/text5.pptx"
if(!$Roles){
 $Roles=switch -Regex ($Brief){
 '分流|两条路径|分支去向' {'封面,现场问题,双路径,收束';break}
 '型号对照|规格差异|两款|选型|型号对比' {'封面,型号对比';break}
 '项目实景|项目实拍|多图|案例详情' {'封面,项目详情';break}
 '产品亮点|核心特性|卖点|产品特点' {'封面,产品特点';break}
 '维保|报修|(?=.*(?:工单|维修|故障))(?=.*(?:配件|上门|到场|关闭|办结))' {'封面,单期实绩,三段流程,一主三辅';break}
 '落客|分流|(?=.*(?:门诊|医院|院区))(?=.*(?:接送|下客|送人|下车))(?=.*(?:车位|停车|入口|引导))' {'封面,现场问题,双路径,五步说明,收束';break}
 '^(?:物业培训|培训|占位)$|(?=.*(?:充电位|充电车位|充电区|占位))(?=.*(?:油车|燃油车|挪车|车主|物业|移车))' {'封面,五项概览,三段流程,异常交接,收束';break}
 '选型|对比' {'封面,型号对比';break}
 '售后' {'封面,技术服务,售后保障';break}
 '案例' {'封面,项目详情';break}
 '产品介绍' {'封面,产品特点';break}
 default {'待判断'}
 }
}
$last=''
$result=foreach($role in $Roles.Split(',')){
 $r=$lib|Where-Object {$_.role -eq $role.Trim()}|Select-Object -First 1
 if(!$r){
 $adapt=@{'双路径'='S05';'单期实绩'='S06';'现场问题'='T04';'异常交接'='T04';'三段流程'='S05'}
 if($adapt.ContainsKey($role)){
  $id=$adapt[$role]
  $available=if($id.StartsWith('S')){Test-Path "$base/templates/flow-parts.zip"}else{$short}
  $family=($lib|Where-Object {$_.id -eq $id}).family
  $state=if(!$available){'缺母稿'}elseif($role -eq '双路径'){'S05 去箭头，双栏共用入口，试排'}else{'仅借结构，清空示例，待试排'}
  [ordered]@{role=$role;candidate=$id;status=$state;checkRepeat=($family -eq $last)}
  $last=$family;continue
 }
 $last='';[ordered]@{role=$role;status='待匹配，检查同类原稿或改为文字说明'};continue}
 if($Detailed -and $r.id -match '^S0[1-4]$' -and $have -contains '详版依据'){$r=$lib|Where-Object {$_.role -eq $role.Trim()}|Select-Object -Last 1}
 $missing=@($r.needs|Where-Object {$have -notcontains $_})
 if(($r.id.StartsWith('S') -and !$sales) -or ($r.id.StartsWith('G') -and !$general -and !($r.id -eq 'G18' -and $sales)) -or ($r.id.StartsWith('T') -and !$short)){$missing+='母稿'}
 $state=if($missing.Count){'缺材料，不套用'}elseif($r.id -eq 'G18' -and !$general){'按三图关系组合，需桌面增强环境'}elseif($r.id.StartsWith('T')){'试排'}else{'优先复用'}
 [ordered]@{role=$role;candidate=$r.id;status=$state;missing=$missing;checkRepeat=($last -eq $r.family)}
 $last=$r.family
}
ConvertTo-Json -InputObject @($result) -Depth 5