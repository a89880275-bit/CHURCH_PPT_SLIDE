$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$testFolder=Join-Path $PSScriptRoot 'tmp\scripture-layout';[void][IO.Directory]::CreateDirectory($testFolder)
$body='선한 양심을 가지라 이는 그리스도 안에 있는 너희의 선행을 욕하는 자들로 그 비방하는 일에 부끄러움을 당하게 하려 함이라'
$row=[pscustomobject]@{Step='성경봉독';Kind='성경봉독';RowRole='Scripture';Template='성경봉독.pptx';Text='베드로전서 3:16~17';Reference='베드로전서 3:16~17';Body=("16절`r`n"+$body+"`r`n//`r`n17절`r`n선을 행함으로 고난 받는 것이 하나님의 뜻일진대 악을 행함으로 고난 받는 것보다 나으니라")}
$service=[pscustomobject]@{Rows=@($row)}
$app=$null;$deck=$null
try{
    $path=Join-Path $testFolder 'scripture.pptx'
    $count=New-BulletinPresentation $service (Join-Path $PSScriptRoot 'templates') $path
    if($count -ne 3){throw 'Wrong slide count'}
    $app=New-Object -ComObject PowerPoint.Application
    $deck=$app.Presentations.Open($path,-1,0,0)
    $titleText=@($deck.Slides.Item(1).Shapes|Where-Object{$_.HasTextFrame -and $_.TextFrame.HasText}|ForEach-Object{$_.TextFrame.TextRange.Text})
    if('베드로전서 3장 16절 ~ 17절' -notin $titleText){throw 'Range title format missing'}
    $deck.Slides.Item(1).Export((Join-Path $testFolder 'title.png'),'PNG',1280,720)
    for($i=1;$i -le 2;$i++){
        $slide=$deck.Slides.Item($i+1)
        $texts=@($slide.Shapes | Where-Object {$_.HasTextFrame -and $_.TextFrame.HasText} | ForEach-Object {$_.TextFrame.TextRange.Text})
        $title='베드로전서 3장 '+(15+$i)+'절'
        if($title -notin $texts){throw ('Missing verse title: '+$title)}
        $content=@($texts|Where-Object{$_ -ne $title}) -join ''
        if($content -match '^\d+절'){throw 'Verse label still in body'}
        if($i -eq 1){
            if(($content -replace '\s+','') -ne ($body -replace '\s+','')){throw 'Body changed'}
            $words=$body -split ' '
            foreach($line in ($content -split '\r')){foreach($word in ($line -split ' ')){if($word -notin $words){throw ('Word split: '+$word)}}}
        }
        $slide.Export((Join-Path $testFolder ("slide-$i.png")),'PNG',1280,720)
    }
    $header=[pscustomobject]@{Step='성경봉독';Kind='성경봉독';Template='성경봉독제목.pptx';Reference=$row.Reference;Text='';Person='';Body='';RowRole='Header'}
    $plan=@(Get-BulletinPlan ([pscustomobject]@{Rows=@($header,$row)}) (Join-Path $PSScriptRoot 'templates'))
    if($plan.Count -ne 3 -or @($plan|Where-Object{[IO.Path]::GetFileName($_.File) -eq '성경봉독제목.pptx'}).Count -ne 1){throw 'Duplicate existing title or unwanted separator'}
    'PASS: per-verse titles, body only, whitespace word wrapping, automatic range title plus two verse pages, actual PowerPoint export'
}finally{if($deck){$deck.Close()};if($app){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)};$window.Close()}