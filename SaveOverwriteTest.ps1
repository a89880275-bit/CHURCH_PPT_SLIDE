$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$folder=Join-Path $PSScriptRoot ('tmp\save-overwrite-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($folder)
try{
    $services=@(Get-BulletinServices 'C:\Users\user\Downloads\10.25+주보.hwp')
    $window.Show();Show-BulletinGenerator
    $b=$script:bulletinUI;$b.Service.ItemsSource=$services;$b.Service.SelectedIndex=1
    $project=Join-Path $folder '2부예배 작업(저장).worship.json'
    Save-WorshipProject $project
    $projectHash=(Get-FileHash -LiteralPath $project).Hash
    $b.Rows.SelectedIndex=0;$b.Text.Text='덮어쓰기 검증';Save-WorshipProject $project
    if((Get-FileHash -LiteralPath ($project+'.bak')).Hash -ne $projectHash){throw 'Project backup mismatch'}
    $service=$b.Service.SelectedItem
    $ppt=Join-Path $folder '2부예배 저장(테스트).pptx'
    $count=New-BulletinPresentation $service $b.Folder.Text $ppt
    $firstHash=(Get-FileHash -LiteralPath $ppt).Hash
    $b.Text.Text='두 번째 저장 검증';Save-BulletinEditor
    $secondCount=New-BulletinPresentation $service $b.Folder.Text $ppt
    if($count -ne $secondCount -or !(Test-Path -LiteralPath ($ppt+'.bak'))){throw 'PPT overwrite failed'}
    if((Get-FileHash -LiteralPath ($ppt+'.bak')).Hash -ne $firstHash){throw 'PPT backup mismatch'}
    $app=New-Object -ComObject PowerPoint.Application
    $deck=$app.Presentations.Open($ppt,-1,0,0)
    try{
        $text=@(foreach($shape in $deck.Slides.Item(1).Shapes){if($shape.HasTextFrame -and $shape.TextFrame.HasText){$shape.TextFrame.TextRange.Text}})-join ' '
        if($text -notmatch '두 번째 저장 검증'){throw 'New content not saved'}
    }finally{$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    Write-Output ('PASS: project save/overwrite, '+$count+'-slide PPT save/overwrite, Korean/spaced paths, exact backups and saved content')
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}
