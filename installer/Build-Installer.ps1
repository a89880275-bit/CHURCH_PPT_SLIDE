param([string]$Version='1.0.0')
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$root=Split-Path $PSScriptRoot -Parent
$build=Join-Path $env:TEMP ('JunaeWorshipBuild-'+[guid]::NewGuid().ToString('N'))
$payload=Join-Path $build 'payload'
$package=Join-Path $build 'package'
$dist=Join-Path $root 'dist'
foreach($dir in @($payload,$package,$dist)){[void][IO.Directory]::CreateDirectory($dir)}
$files=@('Start-Worship.bat','WorshipPresenter.ps1','WorshipTheme.ps1','WorshipTheme.xaml','WorshipLibrary.ps1','QuickSend.ps1','WorshipBible.ps1','BulletinGenerator.ps1','WorshipProject.ps1','GenerationProgress.cs','HwpTextReader.cs','Import-BibleArchive.ps1','Import-HymnArchive.ps1','README.md')
foreach($file in $files){Copy-Item -LiteralPath (Join-Path $root $file) -Destination $payload}
foreach($dir in @('assets','templates')){Copy-Item -LiteralPath (Join-Path $root $dir) -Destination $payload -Recurse}
[void][IO.Directory]::CreateDirectory((Join-Path $payload 'data'))
Copy-Item -LiteralPath (Join-Path $root 'data\library.json') -Destination (Join-Path $payload 'data\library.json')
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Uninstall.ps1') -Destination $payload
$manifest=@(Get-ChildItem -LiteralPath $payload -File -Recurse | ForEach-Object {$_.FullName.Substring($payload.Length+1)})+@('installed-files.json')
[IO.File]::WriteAllText((Join-Path $payload 'installed-files.json'),(ConvertTo-Json -InputObject $manifest),[Text.UTF8Encoding]::new($true))
[IO.Compression.ZipFile]::CreateFromDirectory($payload,(Join-Path $package 'Payload.zip'),[IO.Compression.CompressionLevel]::Optimal,$false)
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Install.ps1') -Destination $package
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Install.cmd') -Destination $package
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'ZIP-설치안내.txt') -Destination (Join-Path $package '설치안내.txt')
$zipOutput=Join-Path $dist "JunaeWorship-Setup-$Version.zip"
if(Test-Path -LiteralPath $zipOutput){Remove-Item -LiteralPath $zipOutput -Force}
[IO.Compression.ZipFile]::CreateFromDirectory($package,$zipOutput,[IO.Compression.CompressionLevel]::Optimal,$false)
[IO.File]::WriteAllText(($zipOutput+'.sha256'),((Get-FileHash -LiteralPath $zipOutput -Algorithm SHA256).Hash+'  '+[IO.Path]::GetFileName($zipOutput)+"`r`n"))
$output=Join-Path $dist "JunaeWorship-Setup-$Version.exe"
$builtOutput=Join-Path $build 'Setup.exe'
$compiler=Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if(!(Test-Path -LiteralPath $compiler)){$compiler=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'}
& $compiler /nologo /target:winexe /platform:anycpu /optimize+ /reference:System.Windows.Forms.dll (('/out:'+ $builtOutput)) (('/resource:'+(Join-Path $package 'Payload.zip')+',Payload.zip')) (('/resource:'+(Join-Path $package 'Install.ps1')+',Install.ps1')) (Join-Path $PSScriptRoot 'Bootstrapper.cs')
if($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $builtOutput)){throw '설치파일 컴파일 실패'}
Copy-Item -LiteralPath $builtOutput -Destination $output -Force
$hash=(Get-FileHash -LiteralPath $output -Algorithm SHA256).Hash
[IO.File]::WriteAllText(($output+'.sha256'),($hash+'  '+[IO.Path]::GetFileName($output)+"`r`n"))
[pscustomobject]@{Installer=$output;Bytes=(Get-Item -LiteralPath $output).Length;SHA256=$hash;TestPackage=$package}
