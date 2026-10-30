param(
    [Parameter(Mandatory=$true)][string]$ArchivePath,
    [string]$DestinationPath,
    [switch]$ReplaceHymns
)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
. (Join-Path $PSScriptRoot 'WorshipLibrary.ps1')
if($DestinationPath){$script:libraryPath=[IO.Path]::GetFullPath($DestinationPath);Read-WorshipLibrary}
if($script:libraryLoadError){throw ('기존 자료실을 읽지 못했습니다: '+$script:libraryLoadError)}

function Convert-HymnPages([string]$text){
    $pages=[Collections.Generic.List[string]]::new()
    $lines=[Collections.Generic.List[string]]::new()
    foreach($line in ($text -split '\r?\n')){
        $remaining=$line.Trim()
        if(!$remaining){
            if($lines.Count){$pages.Add(($lines -join "`r`n"));$lines.Clear()}
            continue
        }
        while($remaining.Length -gt 32){
            $cut=$remaining.LastIndexOf(' ',31,32)
            if($cut -lt 12){$cut=32}
            $lines.Add($remaining.Substring(0,$cut).Trim())
            $remaining=$remaining.Substring($cut).TrimStart()
            if($lines.Count -eq 2){$pages.Add(($lines -join "`r`n"));$lines.Clear()}
        }
        if($remaining){$lines.Add($remaining)}
        if($lines.Count -eq 2){$pages.Add(($lines -join "`r`n"));$lines.Clear()}
    }
    if($lines.Count){$pages.Add(($lines -join "`r`n"))}
    return ($pages -join "`r`n//`r`n")
}

$zip=[IO.Compression.ZipFile]::OpenRead([IO.Path]::GetFullPath($ArchivePath))
try{
    $entries=@($zip.Entries|Where-Object{ $_.Name -match '^\d+\.txt$' -and $_.FullName -notmatch '(^|/)__MACOSX/' })
    $numbers=@($entries|ForEach-Object{[int][IO.Path]::GetFileNameWithoutExtension($_.Name)})
    $missing=@(1..645|Where-Object{$_ -notin $numbers})
    $duplicate=@($numbers|Group-Object|Where-Object Count -gt 1)
    if($entries.Count -ne 645 -or $missing.Count -or $duplicate.Count -or @($numbers|Where-Object{$_ -lt 1 -or $_ -gt 645}).Count){throw '1~645장 파일 구성을 확인하세요. 누락 또는 중복 파일이 있습니다.'}
    $incoming=@(foreach($entry in ($entries|Sort-Object{[int][IO.Path]::GetFileNameWithoutExtension($_.Name)})){
        if($entry.Length -gt 1MB){throw ('파일이 너무 큽니다: '+$entry.Name)}
        $reader=[IO.StreamReader]::new($entry.Open(),[Text.UTF8Encoding]::new($false,$true),$true)
        try{$original=$reader.ReadToEnd().Trim([char]0xFEFF)}finally{$reader.Dispose()}
        $content=$original.Trim()
        $parts=$content -split '\r?\n',2
        $first=$parts[0]
        if(!$first){throw ('가사가 비어 있습니다: '+$entry.Name)}
        $number=[int][IO.Path]::GetFileNameWithoutExtension($entry.Name)
        $heading=[regex]::Match($first.Trim(),'^#?\s*(\d+)(?:[.．]\s*|\s+)(.+)$')
        $hasTitle=($heading.Success -and [int]$heading.Groups[1].Value -eq $number)
        if($first.Trim().StartsWith('#') -and !$hasTitle){throw ('제목의 장 번호가 파일명과 다릅니다: '+$entry.Name)}
        if($hasTitle){
            if($parts.Count -lt 2 -or !$parts[1].Trim()){throw ('가사가 비어 있습니다: '+$entry.Name)}
            $title=$heading.Groups[2].Value.Trim();$lyrics=$parts[1].Trim();$titleSource='TXT 제목'
        }else{
            $title=([regex]::Replace($first.Trim(),'^(?:\(\d+\)|\d+[.)])\s*','')).Trim()
            $lyrics=$content;$titleSource='첫 가사에서 만든 표시 제목'
        }
        if($title.Length -gt 60){$title=$title.Substring(0,60)+'…'}
        $body=$(if($hasTitle -or $lyrics -match '(?m)^\s*//\s*$'){$lyrics}else{Convert-HymnPages $lyrics})
        [pscustomobject]@{
            Id=[guid]::NewGuid().ToString();Kind='찬송가';Number=([int][IO.Path]::GetFileNameWithoutExtension($entry.Name)).ToString()
            Title=$title;Reference='';Version='새찬송가 (사용자 제공 TXT)';Keywords='새찬송가 찬송가'
            Body=$body;SourceBody=$lyrics;SourceFileText=$original;TitleSource=$titleSource
            SourceArchive=[IO.Path]::GetFileName($ArchivePath);SourceFile=$entry.Name
        }
    })
}finally{$zip.Dispose()}

# Preserve all existing entries. Reimporting the same hymn collection is idempotent.
$removed=0;$backup=''
if($ReplaceHymns){$removed=@($script:libraryItems|Where-Object Kind -eq '찬송가').Count;$merged=@($script:libraryItems|Where-Object Kind -ne '찬송가')}
else{$merged=@($script:libraryItems)}
$added=0;$skipped=0
foreach($entry in $incoming){
    $existing=@($merged|Where-Object{$_.Kind -eq '찬송가' -and $_.Number -eq $entry.Number -and $_.Version -notmatch '통일|구찬송'})
    if($existing.Count){$skipped++;continue}
    $merged+=@($entry);$added++
}
if($ReplaceHymns -and (Test-Path -LiteralPath $script:libraryPath)){
    $backup=$script:libraryPath+'.before-hymn-replace-'+(Get-Date -Format 'yyyyMMdd-HHmmss')+'-'+[guid]::NewGuid().ToString('N').Substring(0,6)+'.bak'
    [IO.File]::Copy($script:libraryPath,$backup,$false)
}
Save-LibraryItems $merged
[pscustomobject]@{RemovedHymns=$removed;Added=$added;PreservedExisting=$skipped;Total=$script:libraryItems.Count;MissingNumbers=$missing.Count;DuplicateNumbers=$duplicate.Count;LibraryPath=$script:libraryPath;Backup=$backup;FirstLineTitles=@($incoming|Where-Object TitleSource -ne 'TXT 제목').Count}
