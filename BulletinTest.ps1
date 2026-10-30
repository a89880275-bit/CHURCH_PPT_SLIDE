$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$script:libraryItems=@()
$testFolder=Join-Path $PSScriptRoot ('tmp\bulletin-test-'+[guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testFolder)
try{
    $services=@(Get-BulletinServices 'C:\Users\user\Downloads\10.25+주보.hwp')
    foreach($s in $services){Write-Output ($s.Name+' '+$s.Rows.Count+' rows');foreach($r in $s.Rows){Write-Output ($r.Step+' | '+$r.Text+' | '+$r.Person+' | '+$r.Kind)}}
    if($services.Count -ne 4 -or $services[0].Rows.Count -ne 20 -or $services[1].Rows.Count -ne 21 -or $services[2].Rows.Count -ne 13){throw 'Service row counts mismatch'}
    if(@($services[1].Rows|Where-Object Person -eq '노명석 장로').Count -ne 1){throw '2nd service prayer mismatch'}
    if(@($services[0].Rows|Where-Object Person -eq '이승헌 안수집사').Count -ne 1){throw '1st service prayer mismatch'}
    if(@($services[2].Rows|Where-Object Text -match '^프랑스').Count -ne 1){throw 'Afternoon sermon mismatch'}
    $window.Show();Show-BulletinGenerator
    $script:bulletinUI.Service.ItemsSource=$services;$script:bulletinUI.Service.SelectedIndex=1
    if($script:bulletinUI.Rows.Items.Count -ne 21){throw 'Generator list mismatch'}
    $script:bulletinUI.Rows.SelectedIndex=0
    $script:bulletinUI.Text.Text='수정 확인';Save-BulletinEditor
    $script:bulletinUI.Service.SelectedIndex=0;$script:bulletinUI.Service.SelectedIndex=1
    if($services[1].Rows[0].Text -ne '수정 확인'){throw 'Service switch lost edits'}
    $services[1].Rows[0].Text='엔크리스토 찬양팀'
    foreach($service in $services){
        $path=Join-Path $testFolder ($service.Name+'.pptx')
        $count=New-BulletinPresentation $service 'C:\주내교회_슬라이드_테마' $path
        Write-Output ('GENERATED '+$path+' '+$count+' slides')
        if(!(Test-Path -LiteralPath $path) -or $count -lt $service.Rows.Count){throw 'PPT generation failed'}
    }
    $hymn=$services[1].Rows|Where-Object { $_.Kind -eq '찬송가' -and $_.RowRole -eq 'Lyrics' }|Select-Object -First 1
    $hymn.Body="가사 페이지 분리 테스트`n//`n둘째 페이지 확인"
    $withBody=Join-Path $testFolder 'body-pages.pptx'
    $bodyCount=New-BulletinPresentation $services[1] 'C:\주내교회_슬라이드_테마' $withBody
    if($bodyCount -ne @(Get-BulletinPlan $services[1] 'C:\주내교회_슬라이드_테마').Count){throw 'Body page split failed'}
    $hymn.Body=''
    $app=New-Object -ComObject PowerPoint.Application
    $deck=$app.Presentations.Open((Join-Path $testFolder '2부예배.pptx'),-1,0,0)
    try{
        $texts=@(foreach($slide in $deck.Slides){foreach($shape in $slide.Shapes){if($shape.HasTextFrame -and $shape.TextFrame.HasText){$shape.TextFrame.TextRange.Text}}}) -join "`n"
        if($texts -notmatch '스티그마' -or $texts -notmatch '노명석' -or $texts -match '\[(내용|구분|구분L)\]'){throw 'Generated replacement text mismatch'}
        $deck.Slides.Item(1).Export((Join-Path $testFolder 'order.png'),'PNG',1280,720)
        foreach($slide in $deck.Slides){if(@(foreach($shape in $slide.Shapes){if($shape.HasTextFrame){$shape.TextFrame.TextRange.Text}}) -match '스티그마'){$slide.Export((Join-Path $testFolder 'sermon.png'),'PNG',1280,720);break}}
    }finally{$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    Import-Slides (Join-Path $testFolder '2부예배.pptx') -NewTab
    $ui.Show.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $onAir=$output.Content.Source
    Import-Slides $withBody -NewTab
    if($output.Content.Source -ne $onAir -or $slides.Count -ne $bodyCount){throw 'Generated PPT import changed live output'}
    $script:bulletinWindow.UpdateLayout()
    $shot=[Windows.Media.Imaging.RenderTargetBitmap]::new(1160,850,96,96,[Windows.Media.PixelFormats]::Pbgra32)
    $shot.Render($script:bulletinWindow)
    $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new();$encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($shot))
    $stream=[IO.File]::Create((Join-Path $testFolder 'generator.png'));try{$encoder.Save($stream)}finally{$stream.Dispose()}
    'PASS: HWP parsing, separate services, editable rows, template PPT generation and text replacements'
    Write-Output ('OUTPUT '+$testFolder)
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}
