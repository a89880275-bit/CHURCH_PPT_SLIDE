$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$script:libraryPath=Join-Path $PSScriptRoot ('tmp\library-template-'+[guid]::NewGuid().ToString('N')+'\library.json')
try{
    $window.Show();Show-WorshipLibrary
    $entry=[pscustomobject]@{Id='test';Kind='성경말씀';Title='히브리서 10:19~20';Number='';Reference='히브리서 10:19~20';Version='테스트';Keywords='';Body="19절`r`n첫 번째 말씀 확인 문장입니다.`r`n//`r`n20절`r`n두 번째 말씀 확인 문장입니다."}
    Set-LibraryEditor $entry
    $lib=$script:libraryUI
    $lib.OpenTab.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if($script:libraryWindow){throw ('Preview did not close: '+$lib.Message.Text)}
    if($script:slides.Count -ne 3 -or $script:output){throw 'Bible preview count/output mismatch'}
    $file=Get-ChildItem -LiteralPath $script:cache -Recurse -Filter slides.pptx | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip=[IO.Compression.ZipFile]::OpenRead($file.FullName)
    try{
        foreach($i in 1..2){
            $r=[IO.StreamReader]::new($zip.GetEntry(("ppt/slides/slide"+($i+1)+".xml")).Open());[xml]$xml=$r.ReadToEnd();$r.Dispose()
            $texts=@($xml.GetElementsByTagName('a:t')|ForEach-Object InnerText)
            if(!(($texts -join '').Contains('히브리서 10장 '+(18+$i)+'절'))){throw 'Bible per-verse title missing'}
            if(@($xml.GetElementsByTagName('p:pic')).Count -lt 1){throw 'Bible template artwork missing'}
        }
    }finally{$zip.Dispose()}
    Show-WorshipLibrary;Set-LibraryEditor $entry;$lib=$script:libraryUI
    $lib.Broadcast.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if($script:libraryWindow -or !$script:output -or $script:liveDocument -ne $script:activeDocument){throw ('Broadcast failed: '+$lib.Message.Text)}
    'PASS: Bible template artwork, per-verse headings, multi-page preview, library closes after preview/broadcast, live output'
}finally{if($script:libraryWindow){$script:libraryWindow.Close()};$window.Close()}