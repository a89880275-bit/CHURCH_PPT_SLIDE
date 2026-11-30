$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
try{
    if($ui.DeleteTab.IsEnabled){throw 'Delete enabled without tabs'}
    $bitmap=[Windows.Media.Imaging.WriteableBitmap]::new(16,9,96,96,[Windows.Media.PixelFormats]::Bgra32,$null);$bitmap.Freeze()
    foreach($n in 1..3){[void]$script:documents.Add([pscustomobject]@{Name="Tab $n";Source="C:\test$n.pptx";Slides=@([pscustomobject]@{Image=$bitmap});Current=0})}
    Select-Document $script:documents[1];Rebuild-Tabs
    $live=$script:activeDocument
    $script:liveImage=$bitmap;$script:liveDocument=$live
    $script:output=[Windows.Window]::new();$script:output.Content=[Windows.Controls.Image]::new();Render-LiveOutput
    $ui.DeleteTab.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if($script:documents.Count -ne 2 -or $script:activeDocument.Name -ne 'Tab 3'){throw 'Middle tab delete/next selection failed'}
    if($script:liveDocument -ne $live -or $script:output.Content.Source -ne $bitmap){throw 'Deleting live tab changed output'}
    $ui.DeleteTab.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if($script:activeDocument.Name -ne 'Tab 1'){throw 'Last tab did not select previous'}
    $ui.DeleteTab.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if($script:documents.Count -or $script:slides.Count -or $script:activeDocument -or $script:current -ne -1 -or $ui.DeleteTab.IsEnabled -or $ui.Preview.Source){throw 'Final tab cleanup failed'}
    if($script:output.Content.Source -ne $bitmap){throw 'Final tab deletion changed live output'}
    Remove-ActiveTab
    'PASS: delete button, middle/last/final tab selection, empty state, disabled button, live output preserved'
}finally{$window.Close()}