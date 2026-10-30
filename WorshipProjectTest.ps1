$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$testFolder=Join-Path $PSScriptRoot ('tmp\project-test-'+[guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testFolder)
try{
    $window.Show();Show-BulletinGenerator
    $services=@(Get-BulletinServices 'C:\Users\user\Downloads\10.25+주보.hwp')
    $b=$script:bulletinUI;$b.Service.ItemsSource=$services;$b.Service.SelectedIndex=1
    $b.Rows.SelectedIndex=4;$b.Body.Text="저장 테스트 첫 페이지`n//`n둘째 페이지"
    $b.Template.SelectedItem='예배순서B.pptx';$b.BodyTemplate.SelectedItem='찬송가B.pptx'
    $b.Background.SelectedIndex=1
    $first=Join-Path $testFolder '이번주.worship.json';$second=Join-Path $testFolder '다음주.worship.json'
    Save-WorshipProject $first
    $saved=Get-WorshipProjectJson
    if($saved -ne $script:bulletinProjectSnapshot){throw 'Save snapshot mismatch'}
    $firstHash=(Get-FileHash -LiteralPath $first).Hash
    $b.Body.Text='다른 이름으로 저장 테스트';Save-WorshipProject $second
    if((Get-FileHash -LiteralPath $first).Hash -ne $firstHash){throw 'Save-as changed original project'}
    if($script:bulletinProjectPath -ne $second){throw 'Save-as path not active'}
    $data=Read-WorshipProject $first
    Open-WorshipProjectData $data $first
    if($b.Service.Items.Count -ne 4 -or $script:bulletinBackground -ne '#00FF00'){throw 'Project settings lost'}
    $b.Rows.SelectedIndex=4
    if($b.Body.Text -notmatch '//'-or $b.Template.SelectedItem -ne '예배순서B.pptx' -or $b.BodyTemplate.SelectedItem -ne '찬송가B.pptx'){throw 'Editor roundtrip failed'}
    $b.Body.Text='기존 파일 덮어쓰기';$b.SaveProject.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if(!(Test-Path -LiteralPath ($first+'.bak')) -or (Read-WorshipProject $first).Services[1].Rows[4].Body -ne '기존 파일 덮어쓰기'){throw 'Save button or backup failed'}
    $zipPath='C:\Users\user\Documents\예배순서 저장목록.zip'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip=[IO.Compression.ZipFile]::OpenRead($zipPath)
    try{$names=@($zip.Entries|Where-Object FullName -Match '\.(npt|hpt)$'|ForEach-Object FullName)}finally{$zip.Dispose()}
    foreach($name in $names){$legacy=Read-WorshipProject $zipPath $name;if(!$legacy.Services[0].Rows.Count){throw ('Legacy import failed: '+$name)}}
    $legacy=Read-WorshipProject $zipPath '주내교회 2부1.npt'
    if($legacy.Services[0].Rows.Count -ne 21){throw 'NPT row count mismatch'}
    $lyric=$legacy.Services[0].Rows|Where-Object Kind -eq '찬송가'|Select-Object -First 1
    if($lyric.Number -ne '88' -or $lyric.Body -notmatch '//'){throw 'NPT lyrics/number lost'}
    Open-WorshipProjectData $legacy $zipPath
    if($script:bulletinProjectPath){throw 'Legacy original could be overwritten'}
    $legacySave=Join-Path $testFolder '기존예배.worship.json';Save-WorshipProject $legacySave
    $roundtrip=Read-WorshipProject $legacySave
    if($roundtrip.Services[0].Rows[4].LegacyOptions -ne '10'){throw 'Legacy options not preserved'}
    $plan=@(Get-BulletinPlan $roundtrip.Services[0] $b.Folder.Text)
    if($plan.Count -lt 40){throw 'Imported lyrics did not produce pages'}
    $sampleService=[pscustomobject]@{Name='저장본 생성';Rows=@($roundtrip.Services[0].Rows[4])}
    $count=New-BulletinPresentation $sampleService $b.Folder.Text (Join-Path $testFolder '저장본.pptx')
    if($count -ne 12){throw 'Imported hymn generation mismatch'}
    $before=$b.Service.Items.Count
    $bad=Join-Path $testFolder 'broken.worship.json';[IO.File]::WriteAllText($bad,'{"SchemaVersion":99}')
    $rejected=$false;try{Read-WorshipProject $bad|Out-Null}catch{$rejected=$true}
    if(!$rejected -or $b.Service.Items.Count -ne $before){throw 'Invalid project handling failed'}
    $script:bulletinWindow.UpdateLayout()
    $shot=[Windows.Media.Imaging.RenderTargetBitmap]::new(1160,850,96,96,[Windows.Media.PixelFormats]::Pbgra32);$shot.Render($script:bulletinWindow)
    $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new();$encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($shot))
    $stream=[IO.File]::Create((Join-Path $testFolder 'project.png'));try{$encoder.Save($stream)}finally{$stream.Dispose()}
    'PASS: project save/save-as/reopen, settings and lyrics, save button/backup, all legacy ZIP entries, legacy-to-PPT, invalid file protection'
    Write-Output ('OUTPUT '+$testFolder)
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}
