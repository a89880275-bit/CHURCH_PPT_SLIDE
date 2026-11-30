param([switch]$Zip)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$test=Join-Path $root ('tmp\installer-test-'+[guid]::NewGuid().ToString('N'))
$package=Join-Path $test 'package'
$installed=Join-Path $test '설치 확인'
[void][IO.Directory]::CreateDirectory($package)
$exe=Join-Path $root 'dist\JunaeWorship-Setup-1.0.0.exe'
if($Zip){
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $root 'dist\JunaeWorship-Setup-1.0.0.zip'),$package)
}else{
$assembly=[Reflection.Assembly]::LoadFile($exe)
foreach($name in @('Install.ps1','Payload.zip')){
    $input=$assembly.GetManifestResourceStream($name)
    $output=[IO.File]::Create((Join-Path $package $name))
    try{$input.CopyTo($output)}finally{$input.Dispose();$output.Dispose()}
}
}
& (Join-Path $package 'Install.ps1') -InstallRoot $installed -TestInstall
$data=Join-Path $installed 'data\library.json'
if(([IO.File]::ReadAllText($data)|ConvertFrom-Json).Items.Count -ne 1834){throw 'Library record count mismatch'}
if(@(Get-ChildItem -LiteralPath (Join-Path $installed 'templates') -Filter '*.pptx').Count -ne 35){throw 'Template count mismatch'}
$loadTest=Join-Path $package 'LoadTest.ps1'
$loadCode=@'
param([string]$InstallDir)
$ErrorActionPreference='Stop'
$source=[IO.File]::ReadAllText((Join-Path $InstallDir 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$source=$source.Replace('$PSScriptRoot',("'"+$InstallDir.Replace("'","''")+"'"))
. ([scriptblock]::Create($source))
try{
    if($script:libraryItems.Count -ne 1834 -or $window.WindowState -ne 'Maximized'){throw 'Installed app startup failed'}
    if(!(Test-Path -LiteralPath (Join-Path $InstallDir 'GenerationProgress.cs'))){throw 'Missing progress helper'}
}finally{$window.Close()}
'@
[IO.File]::WriteAllText($loadTest,$loadCode,[Text.UTF8Encoding]::new($true))
& powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $loadTest -InstallDir $installed
if($LASTEXITCODE -ne 0){throw 'Installed app load failed'}
$before=(Get-FileHash -LiteralPath $data).Hash
$template=Join-Path $installed 'templates\찬송가.pptx'
[IO.File]::AppendAllText($template,'test-change')
$changed=(Get-FileHash -LiteralPath $template).Hash
$custom=Join-Path $installed '사용자작업.worship.json';[IO.File]::WriteAllText($custom,'keep')
& (Join-Path $package 'Install.ps1') -InstallRoot $installed -TestInstall
if((Get-FileHash -LiteralPath $data).Hash -ne $before){throw 'Existing library overwritten'}
$backups=@(Get-ChildItem -LiteralPath (Join-Path $installed 'backup') -Recurse -Filter '찬송가.pptx')
if($backups.Count -ne 1 -or (Get-FileHash -LiteralPath $backups[0].FullName).Hash -ne $changed){throw 'Modified template backup missing'}
& (Join-Path $installed 'Uninstall.ps1') -TestUninstall
if(!(Test-Path -LiteralPath $data) -or !(Test-Path -LiteralPath $template) -or !(Test-Path -LiteralPath $custom)){throw 'User files removed'}
if(Test-Path -LiteralPath (Join-Path $installed 'WorshipPresenter.ps1')){throw 'Program not removed'}
'PASS: embedded EXE payload, Korean install path, 35 templates, 1834 library records, installed app load, reinstall data preservation, template backup, uninstall user-data preservation'
