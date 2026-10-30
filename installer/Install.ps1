param([string]$InstallRoot = (Join-Path $env:LOCALAPPDATA 'Programs\JunaeWorship'),[switch]$TestInstall)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Windows.Forms,System.IO.Compression.FileSystem
[Windows.Forms.Application]::EnableVisualStyles()
try {
    if(!$TestInstall){
        $answer=[Windows.Forms.MessageBox]::Show("주내교회 예배슬라이드를 설치합니다.`r`n`r`n설치 위치: $InstallRoot`r`n템플릿과 현재 자료실을 함께 설치합니다.`r`n기존 자료실은 덮어쓰지 않습니다.`r`n`r`n사용하려면 Windows용 Microsoft PowerPoint가 필요합니다.`r`n실행 중인 예배슬라이드를 종료한 뒤 설치해 주세요.",'주내교회 예배슬라이드 설치','OKCancel','Information')
        if($answer -ne 'OK'){exit 0}
    }
    $InstallRoot=[IO.Path]::GetFullPath($InstallRoot)
    $stage=Join-Path $env:TEMP ('JunaeWorshipSetup-'+[guid]::NewGuid().ToString('N'))
    [IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $PSScriptRoot 'Payload.zip'),$stage)
    [void][IO.Directory]::CreateDirectory($InstallRoot)
    $backupRoot=Join-Path $InstallRoot ('backup\'+[DateTime]::Now.ToString('yyyyMMdd-HHmmss-fff'))
    foreach($source in Get-ChildItem -LiteralPath $stage -Recurse -File){
        $relative=$source.FullName.Substring($stage.Length+1)
        $target=Join-Path $InstallRoot $relative
        if($relative -eq 'data\library.json' -and (Test-Path -LiteralPath $target)){continue}
        $previousLibrary=Join-Path $env:LOCALAPPDATA 'JunaeWorship\library.json'
        if(!$TestInstall -and $relative -eq 'data\library.json' -and (Test-Path -LiteralPath $previousLibrary -PathType Leaf)){
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
            Copy-Item -LiteralPath $previousLibrary -Destination $target
            continue
        }
        if((Test-Path -LiteralPath $target) -and $relative.StartsWith('templates\')){
            if((Get-FileHash -LiteralPath $source.FullName).Hash -ne (Get-FileHash -LiteralPath $target).Hash){
                $backup=Join-Path $backupRoot $relative
                [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($backup))
                Copy-Item -LiteralPath $target -Destination $backup
            }
        }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
        Copy-Item -LiteralPath $source.FullName -Destination $target -Force
    }
    if(!$TestInstall){
        $shell=New-Object -ComObject WScript.Shell
        $menu=Join-Path ([Environment]::GetFolderPath('Programs')) '주내교회 예배슬라이드'
        [void][IO.Directory]::CreateDirectory($menu)
        $ps=Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        foreach($link in @((Join-Path ([Environment]::GetFolderPath('Desktop')) '주내교회 예배슬라이드.lnk'),(Join-Path $menu '주내교회 예배슬라이드.lnk'))){
            $shortcut=$shell.CreateShortcut($link)
            $shortcut.TargetPath=$ps
            $shortcut.Arguments='-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "'+(Join-Path $InstallRoot 'WorshipPresenter.ps1')+'"'
            $shortcut.WorkingDirectory=$InstallRoot
            $shortcut.Description='주내교회 예배슬라이드'
            $shortcut.Save()
        }
        $shortcut=$shell.CreateShortcut((Join-Path $menu '프로그램 제거.lnk'))
        $shortcut.TargetPath=$ps
        $shortcut.Arguments='-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "'+(Join-Path $InstallRoot 'Uninstall.ps1')+'"'
        $shortcut.WorkingDirectory=$InstallRoot;$shortcut.Save()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
        $key='HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\JunaeWorship'
        [void](New-Item -Path $key -Force)
        $values=@{DisplayName='주내교회 예배슬라이드';DisplayVersion='1.0.0';Publisher='주내교회';InstallLocation=$InstallRoot;UninstallString=('"'+$ps+'" -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "'+(Join-Path $InstallRoot 'Uninstall.ps1')+'"');NoModify=1;NoRepair=1}
        foreach($name in $values.Keys){Set-ItemProperty -LiteralPath $key -Name $name -Value $values[$name]}
        $message="설치했습니다. 바탕화면의 바로가기로 실행하세요.`r`n`r`nPowerPoint가 필요하며, 보조 모니터는 Windows 디스플레이 설정에서 확장으로 연결하세요."
        [void][Windows.Forms.MessageBox]::Show($message,'설치 완료','OK','Information')
    }
    Write-Output "설치 완료: $InstallRoot"
}catch{
    if(!$TestInstall){[void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'설치 오류','OK','Error')}
    throw
}finally{
    if($stage -and (Test-Path -LiteralPath $stage)){
        $resolved=[IO.Path]::GetFullPath($stage)
        $tempPrefix=[IO.Path]::GetFullPath($env:TEMP).TrimEnd('\')+'\'
        if($resolved.StartsWith($tempPrefix,[StringComparison]::OrdinalIgnoreCase) -and [IO.Path]::GetFileName($resolved).StartsWith('JunaeWorshipSetup-')){Remove-Item -LiteralPath $resolved -Recurse -Force}
    }
}
