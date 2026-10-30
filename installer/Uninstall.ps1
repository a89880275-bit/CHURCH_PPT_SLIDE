param([switch]$TestUninstall)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Windows.Forms
if(!$TestUninstall -and [Windows.Forms.MessageBox]::Show('프로그램을 제거할까요? 자료실, 템플릿, 작업 파일과 백업은 남겨 둡니다. 실행 중인 예배슬라이드를 먼저 종료하세요.','주내교회 예배슬라이드 제거','YesNo','Question') -ne 'Yes'){exit}
$root=[IO.Path]::GetFullPath($PSScriptRoot)
$manifest=Get-Content -LiteralPath (Join-Path $root 'installed-files.json') -Raw | ConvertFrom-Json
foreach($relative in $manifest){
    if($relative -match '^(data|templates|backup)[\\/]'){continue}
    $target=[IO.Path]::GetFullPath((Join-Path $root $relative))
    if(!$target.StartsWith($root.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase)){throw '잘못된 설치 파일 경로입니다.'}
    if(Test-Path -LiteralPath $target -PathType Leaf){Remove-Item -LiteralPath $target -Force}
}
if(!$TestUninstall){
    $links=@((Join-Path ([Environment]::GetFolderPath('Desktop')) '주내교회 예배슬라이드.lnk'),(Join-Path ([Environment]::GetFolderPath('Programs')) '주내교회 예배슬라이드\주내교회 예배슬라이드.lnk'),(Join-Path ([Environment]::GetFolderPath('Programs')) '주내교회 예배슬라이드\프로그램 제거.lnk'))
    foreach($link in $links){if(Test-Path -LiteralPath $link){Remove-Item -LiteralPath $link -Force}}
    Remove-Item -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\JunaeWorship' -ErrorAction SilentlyContinue
    [void][Windows.Forms.MessageBox]::Show("프로그램을 제거했습니다.`r`n자료실과 템플릿은 다음 폴더에 보관되어 있습니다:`r`n$root",'제거 완료','OK','Information')
}
