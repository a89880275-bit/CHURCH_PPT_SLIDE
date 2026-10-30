param([Parameter(Mandatory=$true)][string]$ArchivePath,[string]$DestinationPath)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
. (Join-Path $PSScriptRoot 'WorshipLibrary.ps1')
if($DestinationPath){$script:libraryPath=[IO.Path]::GetFullPath($DestinationPath);Read-WorshipLibrary}
if($script:libraryLoadError){throw $script:libraryLoadError}
$books=Get-WorshipBibleBooks
$incoming=[Collections.Generic.List[object]]::new();$continuations=0;$merged=0;$coverage=0;$headings=0
$gaps=[Collections.Generic.List[string]]::new()
$zip=[IO.Compression.ZipFile]::OpenRead([IO.Path]::GetFullPath($ArchivePath))
try{
    $files=@($zip.Entries|Where-Object Name -Match '^[12]-\d+.*\.txt$'|Sort-Object Name)
    if($files.Count -ne 66){throw '성경 66권 TXT 파일을 확인하세요.'}
    $bookIds=@{}
    foreach($file in $files){
        $id=[regex]::Match($file.Name,'^([12])-(\d+)');$index=[int]$id.Groups[2].Value-1
        if($id.Groups[1].Value -eq '2'){$index+=39}
        if($index -lt 0 -or $index -ge 66 -or $bookIds.ContainsKey($index)){throw '성경 권 번호가 중복되었거나 올바르지 않습니다.'}
        $bookIds[$index]=$true;$book=$books[$index]
        $encoding=[Text.Encoding]::GetEncoding(949,[Text.EncoderFallback]::ExceptionFallback,[Text.DecoderFallback]::ExceptionFallback)
        $reader=[IO.StreamReader]::new($file.Open(),$encoding,$true)
        try{$source=$reader.ReadToEnd()}finally{$reader.Dispose()}
        $chapters=@{};$chapterSources=@{};$chapterHeadings=@{};$previous=$null;$previousChapter=0
        foreach($line in ($source -split '\r?\n'|Where-Object{$_.Trim()})){
            $record=[regex]::Match($line,'^(?<alias>[^\d\s]+)(?<chapter>\d+):(?<first>\d+)(?:-(?<last>\d+))?\s+(?<text>.+)$')
            if($record.Success){
                $chapter=[int]$record.Groups['chapter'].Value;$verse=[int]$record.Groups['first'].Value;$end=$(if($record.Groups['last'].Success){[int]$record.Groups['last'].Value}else{$verse})
                if($verse -lt 1 -or $end -lt $verse){throw ('절 번호를 확인하세요: '+$line)}
                if(!$chapters.ContainsKey($chapter)){$chapters[$chapter]=[Collections.Generic.List[object]]::new();$chapterSources[$chapter]=[Collections.Generic.List[string]]::new()}
                $v=[pscustomobject]@{Verse=$verse;EndVerse=$end;Text=$record.Groups['text'].Value}
                $chapters[$chapter].Add($v);$chapterSources[$chapter].Add($line);$previous=$v;$previousChapter=$chapter
                if($end -gt $verse){$merged++}
            }else{
                $continuation=[regex]::Match($line,'^[^\d\s]+(?<chapter>\d+):(?<text>.+)$')
                if(!$continuation.Success){throw ('읽을 수 없는 본문 행: '+$book+' '+$line)}
                $chapter=[int]$continuation.Groups['chapter'].Value;$text=$continuation.Groups['text'].Value
                if($previous -and $previousChapter -eq $chapter){$previous.Text+="`r`n"+$text;$chapterSources[$chapter].Add($line);$continuations++}
                else{$chapterHeadings[$chapter]=$text;$headings++}
            }
        }
        $chapterNumbers=@($chapters.Keys|Sort-Object)
        if(@(1..$chapterNumbers[-1]|Where-Object{$_ -notin $chapterNumbers}).Count){throw ('장이 누락되었습니다: '+$book)}
        foreach($chapter in $chapterNumbers){
            $verses=@($chapters[$chapter]);$expected=1;$chapterGaps=@()
            foreach($v in $verses){
                if($v.Verse -lt $expected){throw ("절 번호 중복: $book ${chapter}:$expected")}
                if($v.Verse -gt $expected){foreach($gap in $expected..($v.Verse-1)){$gaps.Add("$book ${chapter}:$gap");$chapterGaps+=@($gap)}}
                $coverage+=[int]$v.EndVerse-[int]$v.Verse+1;$expected=[int]$v.EndVerse+1
            }
            $incoming.Add([pscustomobject]@{Id=[guid]::NewGuid().ToString();Kind='성경말씀';Title="$book ${chapter}장";Number='';Reference="$book ${chapter}:1~$($expected-1)";Version='개역개정 4판 (사용자 제공)';Keywords=([string]$chapterHeadings[$chapter]);Body=(@($verses|ForEach-Object{Convert-WorshipBiblePage $_}) -join "`r`n//`r`n");BibleBook=$book;BibleChapter=[int]$chapter;Verses=$verses;MissingVerses=$chapterGaps;SourceBody=($chapterSources[$chapter] -join "`r`n");SourceArchive=[IO.Path]::GetFileName($ArchivePath)})
        }
    }
}finally{$zip.Dispose()}
$items=@($script:libraryItems);$added=0;$skipped=0
foreach($entry in $incoming){
    $exists=@($items|Where-Object{$_.Kind -eq '성경말씀' -and $_.BibleBook -eq $entry.BibleBook -and [int]$_.BibleChapter -eq $entry.BibleChapter -and $_.Version -eq $entry.Version})
    if($exists.Count){$skipped++}else{$items+=@($entry);$added++}
}
$backup=''
if(Test-Path -LiteralPath $script:libraryPath){$backup=$script:libraryPath+'.before-bible-import-'+(Get-Date -Format 'yyyyMMdd-HHmmss')+'.bak';[IO.File]::Copy($script:libraryPath,$backup,$false)}
Save-LibraryItems $items
[pscustomobject]@{Books=$bookIds.Count;Chapters=$incoming.Count;CoveredVerses=$coverage;MissingVerseNumbers=@($gaps);AddedChapters=$added;PreservedChapters=$skipped;ContinuationLines=$continuations;CombinedVerseRecords=$merged;ChapterHeadings=$headings;TotalLibraryItems=$items.Count;LibraryPath=$script:libraryPath;Backup=$backup}
