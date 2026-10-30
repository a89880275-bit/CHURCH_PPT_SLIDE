$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'WorshipLibrary.ps1')
. (Join-Path $PSScriptRoot 'BulletinGenerator.ps1')
$examples=@('ㅊ5,16','ㅊ,5,16','ㅊ5:16','창5,16','창:5:16','창세:5:16','창세기,5,16','창세기5:16','창세기 5장 16절')
foreach($query in $examples){
    $results=@(Find-LibraryItems $query '성경말씀')
    if(!@($results|Where-Object Reference -eq '창세기 5:16').Count){throw ('Genesis example failed: '+$query+' -> '+(Convert-WorshipBibleQuery $query))}
}
$examples=@('ㄷ5,16~18','ㄷ,5,16-18','ㄷ,5,16,18','디5,16~18','딤전5,16~18','디모데전서5:16-18','디모데전서 5장 16~18절','딤전 5.16-18')
foreach($query in $examples){
    $results=@(Find-LibraryItems $query '성경말씀')
    $match=@($results|Where-Object Reference -eq '디모데전서 5:16~18')
    if($match.Count -ne 1 -or @([regex]::Split($match[0].Body,'(?m)^\s*//\s*$')).Count -ne 3){throw ('Timothy example failed: '+$query+' -> '+(Convert-WorshipBibleQuery $query))}
}
foreach($query in @('히브리서 10:19~20','히 10:19-20','히브리서 10장 19~20절')){
    if(@(Find-LibraryItems $query '성경말씀'|Where-Object Reference -eq '히브리서 10:19~20').Count -ne 1){throw ('Existing query regressed: '+$query)}
}
if(@(Resolve-WorshipBibleRange '딤전5:18-16').Count){throw 'Reversed range accepted'}
if(@(Find-LibraryItems '40' '찬송가').Count -ne 1){throw 'Hymn search regressed'}
'PASS: all screenshot examples, initial/prefix ambiguity retained, comma/colon/dot formats, ranges, prior Bible and hymn queries'
'Ambiguous initial results: '+(@(Find-LibraryItems 'ㄷ5,16~18' '성경말씀')|ForEach-Object Reference)-join ', '
foreach($query in @('베드로전서 3:16~22(신381면)','베드로전서 3:16~22 (신 381면)','벧전3,16-22(신381면)','베드로전서 3:16~22（신381면）','**베드로전서 3:16\~22(신381면)**','베드로전서 3:16~22(신381면)(참고)')){
    $found=@(Find-LibraryItems $query '성경말씀')
    if($found.Count -ne 1 -or $found[0].Reference -ne '베드로전서 3:16~22'){throw ('Trailing parentheses query failed: '+$query)}
    if((Format-BulletinScriptureRange $query) -ne '베드로전서 3장 16절 ~ 22절'){throw 'Title formatting retained page annotation'}
}
'PASS: trailing parentheses, spaces, full-width parentheses, markdown/escaped range and repeated annotations'