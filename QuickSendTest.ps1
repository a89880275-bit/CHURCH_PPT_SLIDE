$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
function Click($button) {
    $button.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
}
function Search-ByEnter($panel) {
    $event=[Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,[Windows.PresentationSource]::FromVisual($script:quickSendWindow),0,[Windows.Input.Key]::Return)
    $event.RoutedEvent=[Windows.Input.Keyboard]::KeyDownEvent
    $panel.Query.RaiseEvent($event)
}
$libraryHash=(Get-FileHash -LiteralPath $script:libraryPath).Hash
$originalRenderer=(Get-Item Function:\New-LibrarySlides).ScriptBlock
try {
    $window.Show()
    Click $ui.QuickSend
    if(!$script:quickSendWindow.IsVisible -or $script:quickSendUI.Send.IsEnabled){throw 'Card initial state'}
    $h=$script:quickSendUI.Hymn
    $h.Query.Text='40'
    if($h.Results.Items.Count){throw 'Search ran while typing'}
    Search-ByEnter $h
    if(!$h.Entry -or !$script:quickSendUI.Send.IsEnabled -or $script:output){throw ('Hymn lookup failed: '+$h.Message.Text)}
    $h.Body.Text='빠른송출 기능 확인 문장'
    $script:quickSendUI.Tabs.SelectedIndex=1
    $b=$script:quickSendUI.Scripture
    $b.Query.Text='ㄷ5,16~18'
    Click $b.Search
    if($b.Results.Items.Count -lt 2 -or $b.Entry -or $script:quickSendUI.Send.IsEnabled){throw 'Ambiguous results were auto-applied'}
    $b.Results.SelectedItem=@($b.Results.Items|Where-Object{$_.Tag.Reference -eq '디모데전서 5:16~18'})[0]
    if($b.Entry.Reference -ne '디모데전서 5:16~18' -or !$script:quickSendUI.Send.IsEnabled){throw 'Explicit selection failed'}
    $script:quickSendUI.Tabs.SelectedIndex=0
    if($h.Body.Text -ne '빠른송출 기능 확인 문장' -or !$script:quickSendUI.Send.IsEnabled){throw 'Tab draft lost'}
    Click $script:quickSendUI.Send
    if($script:quickSendWindow -or !$script:output -or $script:liveDocument.Entry.Kind -ne '찬송가'){throw 'Hymn direct output failed'}
    $pixel=New-Object byte[] 4
    $script:liveImage.CopyPixels([Windows.Int32Rect]::new(0,0,1,1),$pixel,4,0)
    if($pixel[0] -ne 255 -or $pixel[1] -ne 0 -or $pixel[2] -ne 0){throw 'Hymn is not chroma blue'}
    $onAir=$script:liveImage
    Click $ui.QuickSend
    $script:quickSendUI.Tabs.SelectedIndex=1
    $b=$script:quickSendUI.Scripture
    $b.Query.Text='히브리서 10:19~20(신381면)'
    Click $b.Search
    if($script:liveImage -ne $onAir -or !$b.Entry){throw 'Search changed output'}
    $script:black=$true;Render-LiveOutput
    $before=$script:documents.Count
    Set-Item Function:\New-LibrarySlides -Value {param($entry) throw 'Injected template error'}
    Click $script:quickSendUI.Send
    Set-Item Function:\New-LibrarySlides -Value $originalRenderer
    if(!$script:quickSendWindow.IsVisible -or !$script:quickSendWindow.IsEnabled -or $script:quickSendBusy -or $script:documents.Count -ne $before -or !$script:black -or $script:liveImage -ne $onAir){throw 'Failed send did not recover cleanly'}
    Click $script:quickSendUI.Send
    if($script:quickSendWindow -or $script:black -or $script:liveDocument.Entry.Reference -ne '히브리서 10:19~20' -or $script:slides.Count -ne 3){throw 'Scripture direct output failed'}
    if($script:liveImage -eq $onAir){throw 'Output not switched'}
    Click $ui.QuickSend
    $h=$script:quickSendUI.Hymn
    $h.Query.Text='999999'
    Click $h.Search
    if($h.Entry -or $script:quickSendUI.Send.IsEnabled){throw 'Empty search send enabled'}
    $script:quickSendWindow.Close()
    if((Get-FileHash -LiteralPath $script:libraryPath).Hash -ne $libraryHash){throw 'Library was modified'}
    'PASS: fast search and explicit multiple choice, per-tab drafts, real hymn/bible templates, blue background, direct output, blackout release, error recovery, library unchanged'
} finally {
    Set-Item Function:\New-LibrarySlides -Value $originalRenderer
    if($script:quickSendWindow){$script:quickSendBusy=$false;$script:quickSendWindow.Close()}
    $window.Close()
}