$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$folder=Join-Path $PSScriptRoot ('tmp\auto-lyrics-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($folder)
try{
    $script:libraryItems=@([pscustomobject]@{Kind='찬송가';Number='40';Title='시험';Reference='';Version='';Keywords='';Body="첫 페이지`n//`n둘째 페이지"},[pscustomobject]@{Kind='성경말씀';Number='';Title='말씀 시험';Reference='베드로전서 3:16~22';Version='시험';Keywords='';Body="성경본문 기능 시험 문장`n//`n성경본문 두 번째 시험 문장"})
    $services=@(Get-BulletinServices 'C:\Users\user\Downloads\10.25+주보.hwp')
    $expected=@(20,21,13)
    for($s=0;$s -lt 3;$s++){
        $rows=$services[$s].Rows
        if($rows.Count -ne $expected[$s]){throw 'Inserted row count mismatch'}
        for($i=0;$i -lt $rows.Count;$i++){
            if((Get-BulletinKey $rows[$i].Step) -eq '성령의임재'){
                if($rows[$i+1].Template -ne '찬송가.pptx' -or $rows[$i+1].Text -ne '주님의 성령 지금 이곳에' -or $rows[$i+1].Body -notmatch '임하소서 임하소서'){throw 'Spirit hymn insertion failed'}
            }
            if((Get-BulletinKey $rows[$i].Step) -eq '성경낭독'){
                if($rows[$i+1].RowRole -ne 'Scripture' -or $rows[$i+1].Template -ne '성경봉독.pptx' -or $rows[$i+1].Reference -ne $rows[$i].Reference){throw 'Scripture auto insertion failed'}
            }
            if((Get-BulletinKey $rows[$i].Step) -eq '신앙고백'){
                if($rows[$i].Template -ne '예배순서C.pptx' -or $rows[$i+1].Step -ne '사도신경' -or $rows[$i+1].Template -ne '사도신경.pptx' -or $rows[$i+1].Body -notmatch '나는 전능하신'){throw 'Creed auto insertion failed'}
            }
            if($rows[$i].RowRole -eq 'Header' -and (Get-BulletinKey $rows[$i].Step) -notmatch '^(신앙고백|성경낭독|성경봉독)$'){
                if($rows[$i+1].RowRole -ne 'Lyrics' -or $rows[$i+1].Text -ne $rows[$i].Text){throw 'Adjacent lyrics/title mismatch'}
                if($rows[$i].Body){throw 'Header retains duplicate lyrics'}
            }
        }
        Add-BulletinLyricRows $rows
        if($rows.Count -ne $expected[$s]){throw 'Repeated expansion duplicated rows'}
    }
    $service=$services[1];$plan=@(Get-BulletinPlan $service (Join-Path $PSScriptRoot 'templates'))
    if(@($plan|Where-Object { [IO.Path]::GetFileName($_.File) -eq '사도신경.pptx' }).Count -ne 5){throw 'Creed pagination mismatch'}
    if(@($plan|Where-Object { [IO.Path]::GetFileName($_.File) -eq '성경봉독.pptx' }).Count -ne 2){throw 'Scripture pagination mismatch'}
    $lyrics=@($plan|Where-Object{$_.Fields['[내용]'] -in @('첫 페이지','둘째 페이지')})
    if($lyrics.Count -ne 2){throw 'Missing or duplicate lyric slides'}
    $window.Show();Show-BulletinGenerator
    $b=$script:bulletinUI;$b.Service.ItemsSource=$services;$b.Service.SelectedIndex=1
    $hymnIndex=-1
    for($i=0;$i -lt $service.Rows.Count;$i++){if($service.Rows[$i].RowRole -eq 'Lyrics' -and $service.Rows[$i].Number -eq '40'){$hymnIndex=$i;break}}
    $b.Rows.SelectedIndex=$hymnIndex
    $b.Template.SelectedItem='찬송가B.pptx';Save-BulletinEditor
    Save-WorshipProject (Join-Path $folder '순서.worship.json')
    $data=Read-WorshipProject (Join-Path $folder '순서.worship.json');Open-WorshipProjectData $data
    if($b.Service.SelectedItem.Rows[$hymnIndex].RowRole -ne 'Lyrics' -or $b.Service.SelectedItem.Rows[$hymnIndex].Template -ne '찬송가B.pptx'){throw 'Roles/templates lost on save'}
    $count=New-BulletinPresentation $b.Service.SelectedItem $b.Folder.Text (Join-Path $folder '예배.pptx')
    if($count -ne $plan.Count){throw 'Generated slides do not match plan'}
    'PASS: automatic adjacent rows, matched titles and library lyrics, no duplicates, saved roles, PPT generation'
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}
