$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$folder=Join-Path $PSScriptRoot 'tmp\ui-redesign'
[void][IO.Directory]::CreateDirectory($folder)
function Save-WindowImage($target,[string]$name){
    $target.UpdateLayout()
    $bitmap=[Windows.Media.Imaging.RenderTargetBitmap]::new([int]$target.ActualWidth,[int]$target.ActualHeight,96,96,[Windows.Media.PixelFormats]::Pbgra32)
    $bitmap.Render($target)
    $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new();$encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream=[IO.File]::Create((Join-Path $folder $name));try{$encoder.Save($stream)}finally{$stream.Dispose()}
}
try{
    $window.WindowState='Normal'
    $window.Show()
    foreach($name in @('Open','OpenImages','OpenVideos','QuickSend','Bulletin','Library','ReloadOne','ReloadRange','ReloadAll')){
        $button=$ui[$name]
        if($button.Content -isnot [Windows.Controls.Viewbox] -or $button.Width -ne 52 -or $button.Height -ne 48){throw ('Toolbar icon mismatch: '+$name)}
        if(!$button.ToolTip -or $button.Parent.Children[1] -isnot [Windows.Controls.TextBlock]){throw ('Missing toolbar caption: '+$name)}
    }
    Save-WindowImage $window 'main-empty.png'
    $hymn=@(Find-LibraryItems '40' '찬송가')[0]
    Open-LibraryEntry $hymn
    Open-LibraryEntry (@(Find-LibraryItems '히브리서 10:19~20' '성경말씀')[0])
    $ui.Tabs.SelectedIndex=0
    Save-WindowImage $window 'main-1280.png'
    $window.Width=980;$window.Height=650
    Save-WindowImage $window 'main-980.png'
    $window.Width=1280;$window.Height=840
    Show-WorshipLibrary
    $l=$script:libraryUI;$l.Filter.SelectedItem='성경말씀';$l.Search.Text='히브리서 10:19~20';$l.SearchButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent));$l.Results.SelectedIndex=0
    Save-WindowImage $script:libraryWindow 'library-1120.png'
    $script:libraryWindow.Width=960;$script:libraryWindow.Height=720
    Save-WindowImage $script:libraryWindow 'library-960.png'
    $services=@(Get-BulletinServices 'C:\Users\user\Downloads\10.25+주보.hwp')
    Show-BulletinGenerator
    $b=$script:bulletinUI;$b.Service.ItemsSource=$services;$b.Service.SelectedIndex=1
    $scriptureIndex=0
    for($i=0;$i -lt $b.Service.SelectedItem.Rows.Count;$i++){if($b.Service.SelectedItem.Rows[$i].RowRole -eq 'Scripture'){$scriptureIndex=$i;break}}
    $b.Rows.SelectedIndex=$scriptureIndex
    Save-WindowImage $script:bulletinWindow 'generator-1160.png'
    $script:bulletinWindow.Width=1000;$script:bulletinWindow.Height=760
    Save-WindowImage $script:bulletinWindow 'generator-1000.png'
    if($l.Results.Items.Count -ne 1 -or $l.Reference.Text -ne '히브리서 10:19~20'){throw 'Library bindings failed'}
    if($b.Service.Items.Count -ne 4 -or $b.Template.SelectedItem -ne '성경봉독.pptx'){throw 'Generator bindings failed'}
    $script:bulletinWindow.Width=1160;$script:bulletinWindow.Height=850;$script:bulletinWindow.UpdateLayout()
    $b.Service.ApplyTemplate()
    $popup=$b.Service.Template.FindName('PART_Popup',$b.Service)
    $b.Service.IsDropDownOpen=$true;$popup.Child.UpdateLayout()
    if(!$popup.IsOpen -or $popup.Child.Background.ToString() -ne '#FF1E2D40'){throw 'Dark combo popup failed'}
    $b.Service.IsDropDownOpen=$false
    $window.Width=1280;$window.Height=840;$window.UpdateLayout()
    $slider=$ui.PreviewZoom;$slider.ApplyTemplate();$track=$slider.Template.FindName('PART_Track',$slider)
    $before=$slider.Value
    $track.Thumb.RaiseEvent([Windows.Controls.Primitives.DragDeltaEventArgs]::new(20,0))
    if($slider.Value -le $before){throw 'Themed slider drag failed'}
    $slider.Value=130
    Save-WindowImage $window 'main-1280.png'
    $b.Step.Focus()|Out-Null
    $script:bulletinWindow.UpdateLayout()
    $outline=$b.Step.Template.FindName('Box',$b.Step)
    if(!$outline){throw 'Text box template content missing'}
    'PASS: shared WPF theme, six window sizes, named/data bindings, dark combo popup, slider drag, text box template'
    Write-Output ('RENDERS '+$folder)
}finally{
    $script:bulletinIgnoreUnsavedPrompt=$true
    if($script:libraryWindow){$script:libraryWindow.Close()}
    if($script:bulletinWindow){$script:bulletinWindow.Close()}
    $window.Close()
}
