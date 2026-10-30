function Get-WorshipBibleBooks {
    return ('창세기 출애굽기 레위기 민수기 신명기 여호수아 사사기 룻기 사무엘상 사무엘하 열왕기상 열왕기하 역대상 역대하 에스라 느헤미야 에스더 욥기 시편 잠언 전도서 아가 이사야 예레미야 예레미야애가 에스겔 다니엘 호세아 요엘 아모스 오바댜 요나 미가 나훔 하박국 스바냐 학개 스가랴 말라기 마태복음 마가복음 누가복음 요한복음 사도행전 로마서 고린도전서 고린도후서 갈라디아서 에베소서 빌립보서 골로새서 데살로니가전서 데살로니가후서 디모데전서 디모데후서 디도서 빌레몬서 히브리서 야고보서 베드로전서 베드로후서 요한일서 요한이서 요한삼서 유다서 요한계시록' -split ' ')
}
function Convert-WorshipBiblePage($verse) {
    $label=$(if([int]$verse.EndVerse -gt [int]$verse.Verse){"$($verse.Verse)~$($verse.EndVerse)절"}else{"$($verse.Verse)절"})
    return ($label+"`r`n"+$verse.Text)
}
function Convert-WorshipBibleQuery([string]$query) {
    $query=[Net.WebUtility]::HtmlDecode(([string]$query).Normalize([Text.NormalizationForm]::FormKC))
    $query=[regex]::Replace($query,'\p{Cf}','')
    $query=[regex]::Replace($query,'(?:\s*\([^()]*\))+(?=\s*(?:\*\*)?\s*$)','')
    $query=$query.Replace('`','').Replace('**','').Trim(" `t`r`n'"+[char]34+'“”‘’')
    $query=[regex]::Replace($query,'(?:\s*\([^()]*\))+\s*$','')
    $query=[regex]::Replace($query,'\\(?=[~～〜∼:：-])','')
    $query=$query.Replace('〜','~').Replace('∼','~').Replace('˜','~').Replace('—','-').Replace('−','-')
    # A separator after the book is optional (창세:5:16, ㄷ,5,16-18).
    $query=[regex]::Replace($query,'(?<=[가-힣\u1100-\u1112])\s*[,.:]\s*(?=\d)','')
    $text=Expand-BibleQuery $query
    $text=[regex]::Replace($text,'\s','')
    $text=$text.Replace('장',':').Replace('절','').Replace('～','~').Replace('–','-').Replace('：',':')
    $text=[regex]::new('(?<=\d)[,.](?=\d)').Replace($text,':',1)
    $text=[regex]::Replace($text,'(?<=:\d{1,3})[,.:](?=\d)','~')
    return $text.TrimEnd(':','.')
}
function Get-WorshipBibleBookCandidates([string]$token) {
    $books=@(Get-WorshipBibleBooks)
    if($token -in $books){return $token}
    $expanded=(Expand-BibleQuery ($token+'1')).TrimEnd('1')
    if($expanded -in $books){return $expanded}
    foreach($book in $books){
        if($book.StartsWith($token)){ $book;continue }
        if($token -match '^[\u1100-\u1112]+$'){
            $initials=-join @($book.ToCharArray()|ForEach-Object{[char](0x1100+[int][Math]::Floor(([int]$_-0xAC00)/588))})
            if($initials.StartsWith($token)){$book}
        }
    }
}
function Resolve-WorshipBibleRange([string]$query) {
    $text=Convert-WorshipBibleQuery $query
    $pattern='^(?<book>[가-힣\u1100-\u1112]+)(?<chapter>[1-9][0-9]*)(?::(?<first>[1-9][0-9]*)(?:[~-](?<last>[1-9][0-9]*))?)?$'
    $m=[regex]::Match($text,$pattern)
    if(!$m.Success){return}
    $bookNames=@(Get-WorshipBibleBookCandidates $m.Groups['book'].Value);$chapter=[int]$m.Groups['chapter'].Value
    $chapters=@($script:libraryItems|Where-Object{$_.Kind -eq '성경말씀' -and $_.BibleBook -in $bookNames -and [int]$_.BibleChapter -eq $chapter -and $_.Verses})
    if(!$m.Groups['first'].Success){$chapters;return}
    $first=[int]$m.Groups['first'].Value;$last=$(if($m.Groups['last'].Success){[int]$m.Groups['last'].Value}else{$first})
    if($last -lt $first){return}
    foreach($entry in $chapters){
        $book=$entry.BibleBook
        $verses=@($entry.Verses|Where-Object{[int]$_.EndVerse -ge $first -and [int]$_.Verse -le $last})
        if(!$verses.Count){continue}
        $covered=@(foreach($v in $verses){[int]$v.Verse..[int]$v.EndVerse})
        if(@($first..$last|Where-Object{$_ -notin $covered}).Count){continue}
        $actualFirst=[int]$verses[0].Verse;$actualLast=[int]$verses[-1].EndVerse
        $range=$(if($actualFirst -eq $actualLast){[string]$actualFirst}else{"$actualFirst~$actualLast"})
        $mergedNote=$(if($actualFirst -lt $first -or $actualLast -gt $last){' · 원문 통합절 포함'}else{''})
        [pscustomobject]@{Id=$entry.Id+":$first-$last";Kind='성경말씀';Title="$book ${chapter}장 ${range}절$mergedNote";Number='';Reference="$book ${chapter}:$range";Version=$entry.Version;Keywords=$entry.Keywords;Body=(@($verses|ForEach-Object{Convert-WorshipBiblePage $_}) -join "`r`n//`r`n");BibleBook=$book;BibleChapter=$chapter;Verses=$verses}
    }
}
