$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'WorshipLibrary.ps1')
. (Join-Path $PSScriptRoot 'BulletinGenerator.ps1')
$script:libraryItems=@()
foreach($name in @('10.25+주보.hwp','11.1(68-44)+주보(추수감사주일).hwp')){
    $services=@(Get-BulletinServices (Join-Path 'C:\Users\user\Downloads' $name))
    if(($services.Name -join ',') -ne '1부예배,2부예배,오후예배,수요예배'){throw ('Wrong service names: '+$name+' '+($services.Name -join ','))}
    if(!$services[1].Leader.StartsWith('오전 11:00') -or !$services[0].Leader.StartsWith('오전 9:00')){throw 'Left/right mapping changed'}
    if(@($services|Where-Object{$_.Rows.Count -lt 2}).Count){throw 'Missing service content'}
    if(@($services.Rows|Where-Object{$_.Step -match '추수감사주일|<|>'}).Count){throw 'Seasonal caption became step name'}
    if($name.StartsWith('11.1') -and !@($services[1].Rows|Where-Object Text -eq '중고등부 찬양팀').Count){throw 'Thanksgiving left-column service missing'}
}
$paragraphs=@('오전 9:00 인도: 왼쪽 목사','< 추 수 감 사 주 일 >','찬 양','왼쪽 찬양팀','축도','담임목사','오전 11:00 <추수감사주일> 인도: 오른쪽 목사','＊성령의 임재','주님의 성령 지금 이곳에','다같이','축도','담임목사','인도: 오후 목사','〈대림절〉','기원','인도자','축도','담임목사','인도: 수요 목사','기원','인도자','축도','담임목사')
$services=@(ConvertFrom-BulletinParagraphs $paragraphs)
if(($services.Name -join ',') -ne '1부예배,2부예배,오후예배,수요예배'){throw 'Synthetic mapping failed'}
if(!@($services[1].Rows|Where-Object Text -eq '왼쪽 찬양팀').Count){throw 'Names inferred from time instead of column order'}
if(@($services.Rows|Where-Object{$_.Text -match '추수감사주일|대림절|<|>'}).Count){throw 'Seasonal caption leaked into content'}
'PASS: two real HWP bulletins, seasonal captions inline/separate, fixed left/right service mapping independent of time, all four services'