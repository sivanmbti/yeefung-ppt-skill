[CmdletBinding(DefaultParameterSetName='Create')]
param(
 [Parameter(Mandatory,ParameterSetName='Create')][string]$Data,
 [Parameter(Mandatory,ParameterSetName='Inline')][string]$ContentJson,
 [Parameter(ParameterSetName='Inline')][Parameter(ParameterSetName='Create')][string[]]$RequiredText,
 [Parameter(ParameterSetName='Inline')][Parameter(ParameterSetName='Create')][switch]$About,
 [Parameter(ParameterSetName='Create')][ValidateSet(0,4,5)][int]$BriefPages=0,
 [Parameter(Mandatory,ParameterSetName='Expand')][Parameter(Mandatory,ParameterSetName='Reorder')][string]$Source,
 [Parameter(Mandatory,ParameterSetName='Expand')][string]$Topic,
 [Parameter(Mandatory,ParameterSetName='Expand')][string]$Pages,
 [Parameter(Mandatory,ParameterSetName='Reorder')][string]$Order,
 [Parameter(Mandatory)][string]$Output,
 [string]$FallbackDirectory,
 [ValidateRange(1,60)][int]$TimeoutSeconds=25
)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$startedUtc=[DateTime]::UtcNow
$timer=[Diagnostics.Stopwatch]::StartNew()
$engineStart=$null
$engineEnd=$null
function Get-RunTiming {
    $end=$timer.ElapsedMilliseconds
    $before=if($null -eq $engineStart){$end}else{$engineStart}
    $after=if($null -eq $engineEnd){$end}else{$engineEnd}
    return [ordered]@{startedUtc=$startedUtc.ToString('o');finishedUtc=$startedUtc.AddMilliseconds($end).ToString('o');prepareMs=$before;engineMs=($after-$before);publishMs=($end-$after)}
}
$inline=$PSCmdlet.ParameterSetName -eq 'Inline'
$mode=if($inline){'Create'}else{$PSCmdlet.ParameterSetName}
$inlinePath=$null
$attempts=@()
$stage=$null
$reason='INPUT'
function Invoke-Engine($file,$argv,$seconds){
    $proc=New-Object Diagnostics.Process
    $proc.StartInfo.FileName=$file
    $proc.StartInfo.UseShellExecute=$false
    $proc.StartInfo.CreateNoWindow=$true
    $proc.StartInfo.RedirectStandardOutput=$true
    $proc.StartInfo.RedirectStandardError=$true
    $proc.StartInfo.StandardOutputEncoding=[Text.Encoding]::UTF8
    $proc.StartInfo.StandardErrorEncoding=[Text.Encoding]::UTF8
    $proc.StartInfo.Arguments=($argv|ForEach-Object {
        if($_ -match '["\r\n]'){throw 'Invalid argument'}
        '"'+$_+'"'
    }) -join ' '
    try{
        $null=$proc.Start()
        $stdout=$proc.StandardOutput.ReadToEndAsync()
        $stderr=$proc.StandardError.ReadToEndAsync()
        if(!$proc.WaitForExit($seconds*1000)){
            $proc.Kill()
            $null=$proc.WaitForExit(1500)
            throw 'ENGINE_TIMEOUT'
        }
        if(!$stdout.Wait(1500) -or !$stderr.Wait(1500)){throw 'PIPE_TIMEOUT'}
        if($proc.ExitCode -ne 0){throw $stderr.Result.Trim()}
        $result=$stdout.Result|ConvertFrom-Json
        if($result.status -ne 'DRAFT_OK'){throw 'ENGINE_INCOMPLETE'}
        return $result
    }finally{$proc.Dispose()}
}
try{
    $target=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
    if([IO.Path]::GetExtension($target) -ne '.pptx'){throw 'Expected a .pptx output'}
    if(Test-Path -LiteralPath $target){$reason='EXISTS';throw 'Use a new filename'}
    $inputPath=if($mode -eq 'Create'){$Data}else{$Source}
    if(!$inline){$inputPath=(Get-Item -LiteralPath $inputPath).FullName}
    $reason='OUTPUT_UNAVAILABLE'
    $folders=@([IO.Path]::GetDirectoryName($target))
    if($FallbackDirectory){$folders+=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($FallbackDirectory)}
    foreach($dir in $folders){
        if(![IO.Directory]::Exists($dir)){continue}
        $candidate=Join-Path $dir ([IO.Path]::GetFileName($target))
        if(Test-Path -LiteralPath $candidate){continue}
        try{
            $stage=(New-Item -ItemType Directory -Path (Join-Path $dir ('yf-'+[guid]::NewGuid().ToString('N'))) -ErrorAction Stop).FullName
            $target=$candidate
            break
        }catch{$stage=$null}
    }
    if(!$stage){throw 'Use an authorized writable folder or offline generator'}
    if($inline){
        $reason='INPUT'
        $parsed=ConvertFrom-Json -InputObject $ContentJson -ErrorAction Stop
        if($parsed -isnot [PSCustomObject] -or !$ContentJson.TrimStart().StartsWith('{')){throw 'Expected a JSON object'}
        $inlinePath=Join-Path $stage 'input.json'
        [IO.File]::WriteAllText($inlinePath,$ContentJson,[Text.UTF8Encoding]::new($false))
        $inputPath=$inlinePath
    }
    $reason='ENGINE'
    $engines=@('PowerShell')
    if($mode -eq 'Create'){
        $node=Get-Command node.exe -CommandType Application -ErrorAction SilentlyContinue|Select-Object -First 1
        if(!$BriefPages -and $node -and $node.Version.Major -ge 18){$engines=@('Node','PowerShell')}
    }
    $engineStart=$timer.ElapsedMilliseconds
    foreach($engine in $engines){
        $out=Join-Path $stage ($engine+'.pptx')
        $attempts+=$engine
        try{
            if($engine -eq 'Node'){
                $a=@((Join-Path $PSScriptRoot 'text5.cjs'),$inputPath,$out)
                if($About){$a+='--about'}
                $r=Invoke-Engine $node.Source $a ([math]::Min(6,$TimeoutSeconds))
            }else{
                # In-process PowerShell avoids redirected child process pipes in restricted hosts.
                $worker=[PowerShell]::Create()
                try{
                    switch($mode){
                        Create {$scriptFile='text5.ps1';$params=@{Data=$inputPath;About=[bool]$About;BriefPages=$BriefPages}}
                        Expand {$scriptFile='expand.ps1';$params=@{Source=$inputPath;Topic=$Topic;Pages=$Pages}}
                        Reorder {$scriptFile='reorder.ps1';$params=@{Source=$inputPath;Order=$Order}}
                    }
                    $params.Output=$out
                    $null=$worker.AddCommand((Join-Path $PSScriptRoot $scriptFile)).AddParameters($params)
                    $job=$worker.BeginInvoke()
                    if(!$job.AsyncWaitHandle.WaitOne($TimeoutSeconds*1000)){
                        $worker.Stop()
                        throw 'ENGINE_TIMEOUT'
                    }
                    $lines=$worker.EndInvoke($job)
                    if($worker.HadErrors){throw $worker.Streams.Error[0].ToString()}
                    $r=($lines -join '')|ConvertFrom-Json
                }finally{$worker.Dispose()}
            }
            if(!(Test-Path -LiteralPath $out) -or ($BriefPages -and $r.pages -ne $BriefPages) -or (!$BriefPages -and $r.pages -lt 5)){throw 'ENGINE_INCOMPLETE'}
            break
        }catch{
            if($engine -ne 'Node'){throw}
            if($_.Exception.Message -match '未知字段|单行|JSON.parse|SyntaxError'){$reason='INPUT';throw}
        }
    }
    $reason='OUTPUT_UNAVAILABLE'
    if($RequiredText.Count -gt 0){
        $reason='CONTENT_CHECK'
        . "$PSScriptRoot/body-text.ps1"
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $archive=[IO.Compression.ZipFile]::OpenRead($out)
        try{
            $paragraphs=foreach($entry in $archive.Entries){
                if($entry.FullName -notmatch '^ppt/slides/slide[234]\.xml$'){continue}
                $reader=[IO.StreamReader]::new($entry.Open())
                try{$doc=[xml]$reader.ReadToEnd()}finally{$reader.Dispose()}
                Get-YeeFungBodyParagraph $doc
            }
            for($i=0;$i -lt $RequiredText.Count;$i++){
                $term=$RequiredText[$i]
                if([string]::IsNullOrWhiteSpace($term) -or !($paragraphs | Where-Object { $_.Contains($term) })){
                    throw "Missing mandatory text #$($i+1)"
                }
            }
        }finally{$archive.Dispose()}
    }
    $engineEnd=$timer.ElapsedMilliseconds
    [IO.File]::Move($out,$target)
    $timing=Get-RunTiming
    [ordered]@{status='DRAFT_OK';file=$target;pages=$r.pages;insertedPages=$r.insertedPages;roles=$r.roles;structure=$r.structure;route=$attempts;timing=$timing;elapsedMs=($timing.prepareMs+$timing.engineMs+$timing.publishMs);requiredTextChecked=($RequiredText.Count -gt 0);visualReview=$false;businessReview=$false}|ConvertTo-Json -Compress
}catch{
    $message=$_.Exception.Message
    if($message -match 'TIMEOUT'){$reason='TIMEOUT'}
    if($message -match 'missing text|unknown |use plain|Expected 1-2|five points|characters per point'){$reason='INPUT'}
    $timing=Get-RunTiming
    [ordered]@{status='NOT_CREATED';reason=$reason;route=$attempts;timing=$timing;elapsedMs=($timing.prepareMs+$timing.engineMs+$timing.publishMs);detail=$message.Substring(0,[math]::Min(360,$message.Length))}|ConvertTo-Json -Compress
    exit 1
}finally{
    if($stage -and [IO.Directory]::Exists($stage)){
        if($inlinePath){[IO.File]::Delete($inlinePath)}
        foreach($item in [IO.Directory]::GetFiles($stage)){
            if([IO.Path]::GetExtension($item) -in '.tmp','.pptx'){[IO.File]::Delete($item)}
        }
        [IO.Directory]::Delete($stage,$false)
    }
}

