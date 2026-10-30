$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$folder=Join-Path $PSScriptRoot ('tmp\blank-separators-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($folder)
try{
    $rows=@(
        [pscustomobject]@{Step='찬양 안내';Text='시험 곡';Person='';Kind='예배순서';Template='예배순서A.pptx';Body='';RowRole='Header'},
        [pscustomobject]@{Step='찬양가사';Text='시험 곡';Person='';Kind='찬양가사';Template='찬양가사.pptx';Body="가사 첫 페이지`n//`n가사 둘째 페이지";RowRole='Lyrics'},
        [pscustomobject]@{Step='예배기도';Text='';Person='시험 담당자';Kind='예배순서';Template='예배순서A.pptx';Body=''}
    )
    $service=[pscustomobject]@{Name='간지 시험';Rows=$rows}
    $plan=@(Get-BulletinPlan $service (Join-Path $PSScriptRoot 'templates'))
    if($plan.Count -ne 6 -or @($plan|Where-Object IsBlank).Count -ne 2 -or !$plan[1].IsBlank -or !$plan[4].IsBlank){throw 'Separator plan mismatch'}
    $path=Join-Path $folder '빈페이지 시험.pptx'
    $count=New-BulletinPresentation $service (Join-Path $PSScriptRoot 'templates') $path
    if($count -ne 6){throw 'Slide count mismatch'}
    $app=New-Object -ComObject PowerPoint.Application;$deck=$app.Presentations.Open($path,-1,0,0)
    try{
        foreach($n in @(2,5)){
            $slide=$deck.Slides.Item($n)
            if($slide.Shapes.Count -ne 0 -or $slide.DisplayMasterShapes -ne 0 -or $slide.Background.Fill.ForeColor.RGB -ne 16711680){throw 'Separator is not empty chroma blue'}
        }
        foreach($n in @(1,3,4,6)){if(!$deck.Slides.Item($n).Shapes.Count){throw 'Content slide unexpectedly blank'}}
    }finally{$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    'PASS: one blank between rows, none inside multi-page lyrics, no leading/trailing blanks, chroma color preserved'
}finally{$window.Close()}
