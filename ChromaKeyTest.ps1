$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$folder=Join-Path $PSScriptRoot 'templates'
$testFolder=Join-Path $PSScriptRoot ('tmp\chroma-'+[guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testFolder)
try{
    $window.Show();Show-BulletinGenerator
    $b=$script:bulletinUI
    if($script:bulletinBackground -ne '#0000FF' -or !$b.RemoveBackground.IsChecked){throw 'Default color not blue'}
    $b.Background.SelectedIndex=1
    if($script:bulletinBackground -ne '#00FF00' -or $b.ColorValue.Text -ne '#00FF00'){throw 'Color picker preset failed'}
    $b.Background.SelectedIndex=4
    if($script:bulletinBackground -or $b.RemoveBackground.IsChecked){throw 'Original mode failed'}
    $b.Background.SelectedIndex=0
    $row=[pscustomobject]@{Step='성경봉독';Text='테스트';Person='인도자';Kind='성경봉독';Template='성경봉독제목.pptx';Body='본문 색상 테스트';BodyTemplate='성경봉독.pptx';Reference='테스트 1:1';Number=''}
    $rows=[Collections.ArrayList]::new();[void]$rows.Add($row);$service=[pscustomobject]@{Name='배경 테스트';Rows=$rows}
    $sourceHash=(Get-FileHash -LiteralPath (Join-Path $folder $row.Template)).Hash
    $paths=@()
    foreach($color in @('#0000FF','#00FF00','#123456','')){
        $name=$(if($color){$color.Substring(1)}else{'original'})
        $path=Join-Path $testFolder ($name+'.pptx');$paths+=$path
        $count=New-BulletinPresentation $service $folder $path $color $true
        if($count -ne 2){throw 'Slide count changed'}
    }
    $app=New-Object -ComObject PowerPoint.Application
    try{
        foreach($path in $paths){
            $deck=$app.Presentations.Open($path,-1,0,0)
            try{
                $name=[IO.Path]::GetFileNameWithoutExtension($path)
                $expected=switch($name){'0000FF'{16711680}'00FF00'{65280}'123456'{5649426}default{-1}}
                foreach($slide in $deck.Slides){
                    if($expected -ge 0 -and $slide.Background.Fill.ForeColor.RGB -ne $expected){throw 'Generated background color mismatch'}
                    $pictures=@($slide.Shapes | Where-Object { $_.Type -eq 13 -and $_.Width -ge $deck.PageSetup.SlideWidth*0.95 -and $_.Height -ge $deck.PageSetup.SlideHeight*0.95 })
                    if(!$pictures.Count){throw 'Scripture book artwork lost'}
                    if($expected -eq -1 -and !$pictures.Count){throw 'Original background picture lost'}
                }
                if($name -eq '0000FF'){$deck.Slides.Item(1).Export((Join-Path $testFolder 'blue.png'),'PNG',1280,720);$deck.Slides.Item(2).Export((Join-Path $testFolder 'scripture.png'),'PNG',1280,720)}
            }finally{$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)}
        }
    }finally{[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    if((Get-FileHash -LiteralPath (Join-Path $folder $row.Template)).Hash -ne $sourceHash){throw 'Source template changed'}
    'PASS: blue default, green/custom/original modes, all slides colored, scripture book artwork preserved, original template preserved'
    Write-Output ('OUTPUT '+$testFolder)
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}
