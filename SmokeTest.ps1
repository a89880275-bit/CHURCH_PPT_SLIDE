$ErrorActionPreference = 'Stop'
$code = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1'))
$code = $code.Replace('[void]$window.ShowDialog()', '')
$code = $code.Replace('$PSScriptRoot', ("'" + $PSScriptRoot.Replace("'", "''") + "'"))
. ([scriptblock]::Create($code))
$appTest = New-Object -ComObject PowerPoint.Application
$deckTest = $appTest.Presentations.Add(0)
try {
    foreach ($n in 1..3) { $s = $deckTest.Slides.Add($n, 12); $shape = $s.Shapes.AddTextbox(1, 50, 50, 600, 100); $shape.TextFrame.TextRange.Text = "Test Slide $n" }
    $testPath = Join-Path $script:cache 'test.pptx'
    $deckTest.SaveAs($testPath, 24)
    $deckTest.Close()
    Import-Slides $testPath
    if ($slides.Count -ne 3 -or $ui.Slides.Items.Count -ne 3) { throw 'Import count mismatch' }
    $ui.Slides.SelectedIndex = 1
    if ($current -ne 1) { throw 'Selection mismatch' }
    Import-Slides $testPath @(2)
    if ($current -ne 1 -or !$ui.Preview.Source) { throw 'Reload mismatch' }
    $firstDocument = $script:activeDocument
    $firstImage = $slides[0].Image
    $secondPath = Join-Path $script:cache 'second.pptx'
    Copy-Item -LiteralPath $testPath -Destination $secondPath
    Import-Slides $secondPath -NewTab
    if ($documents.Count -ne 2 -or $ui.Tabs.Items.Count -ne 2 -or $current -ne 0) { throw 'New tab failed' }
    $secondDocument = $script:activeDocument
    # Exercise the actual modal dialog and its nested WPF event handlers.
    $window.Show()
    $renameTimer = New-Object Windows.Threading.DispatcherTimer
    $renameTimer.Interval = [TimeSpan]::FromMilliseconds(250)
    $renameTimer.Add_Tick({
        param($sender, $eventArgs)
        $sender.Stop()
        $renameDialog = @($window.OwnedWindows)[0]
        $renameBox = $renameDialog.Content.Children[1]
        $renameBox.Text = 'Sunday Worship'
        $renameDialog.Content.Children[2].RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    })
    $renameTimer.Start()
    $ui.RenameTab.RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    if ($ui.Tabs.SelectedItem.Content -ne 'Sunday Worship' -or $source -ne $secondPath) { throw 'Rename failed' }
    Move-Tab -1
    if ($documents[0] -ne $secondDocument -or $activeDocument -ne $secondDocument) { throw 'Move left failed' }
    Move-Tab 1
    if ($documents[1] -ne $secondDocument) { throw 'Move right failed' }
    $ui.Tabs.SelectedIndex = 0
    if ($activeDocument -ne $firstDocument -or $current -ne 1 -or $source -ne $testPath) { throw 'Tab selection restore failed' }
    if ($slides[0].Image -ne $firstImage) { throw 'First tab cache was overwritten' }
    Import-Slides $testPath
    if ($documents.Count -ne 2 -or $current -ne 1) { throw 'Full reload must keep tabs' }
    $ui.Tabs.SelectedIndex = 1
    if ($activeDocument.Name -ne 'Sunday Worship' -or $current -ne 0) { throw 'Second tab state lost' }
    Import-Slides $secondPath @(2)
    if ($documents.Count -ne 2 -or $activeDocument.Name -ne 'Sunday Worship') { throw 'Partial reload must keep tab name' }
    $ui.Show.RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    if (!$script:output -or !$script:output.IsVisible) { throw 'Output window failed' }
    $onAir = $script:output.Content.Source
    $ui.Tabs.SelectedIndex = 0
    if ($script:output.Content.Source -ne $onAir -or $ui.Preview.Source -ne $slides[$current].Image) { throw 'Tab switch changed live output or failed preview' }
    $ui.Black.RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    if ($script:output.Content.Source) { throw 'Blackout failed' }
    $ui.Black.RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    if ($script:output.Content.Source -ne $onAir) { throw 'Blackout restored preview instead of live slide' }
    Handle-Key ([pscustomobject]@{ Key = 'Right'; Handled = $false })
    if ($script:output.Content.Source -ne $slides[$current].Image -or $liveDocument -ne $firstDocument) { throw 'Arrow selection failed to broadcast' }
    $onAir = $script:output.Content.Source
    Import-Slides $secondPath -NewTab
    if ($script:output.Content.Source -ne $onAir) { throw 'Opening new tab changed live output' }
    $window.UpdateLayout()
    $click = New-Object Windows.Input.MouseButtonEventArgs([Windows.Input.Mouse]::PrimaryDevice, 0, [Windows.Input.MouseButton]::Left)
    $click.RoutedEvent = [Windows.UIElement]::PreviewMouseLeftButtonUpEvent
    $click.Source = $ui.Slides.SelectedItem
    $ui.Slides.RaiseEvent($click)
    if ($script:output.Content.Source -ne $slides[$current].Image -or $liveDocument -ne $activeDocument) { throw 'Clicking remembered selection failed to broadcast' }
    $onAir = $script:output.Content.Source
    $imageA = Join-Path $script:cache 'photo-a.png'
    $imageB = Join-Path $script:cache 'photo-b.png'
    Copy-Item -LiteralPath $slides[0].Image.UriSource.LocalPath -Destination $imageA
    Copy-Item -LiteralPath $slides[1].Image.UriSource.LocalPath -Destination $imageB
    Import-Images @($imageA, $imageB) -NewTab
    if ($activeDocument.Kind -ne 'Images' -or $slides.Count -ne 2 -or $output.Content.Source -ne $onAir) { throw 'Image tab import changed output or lost images' }
    $ui.Slides.SelectedIndex = 1
    if ($output.Content.Source -ne $slides[1].Image) { throw 'Image broadcast failed' }
    $oldImage = $slides[1].Image
    Reload-ActiveDocument @(2)
    if ($slides[1].Image -eq $oldImage -or $current -ne 1) { throw 'Image partial refresh failed' }
    Reload-ActiveDocument
    Rename-ActiveTab 'Photos'
    $ui.Tabs.SelectedIndex = 0
    if ($activeDocument -ne $firstDocument -or $slides.Count -ne 3) { throw 'PPT restore after image tab failed' }
    $ui.Tabs.SelectedIndex = $ui.Tabs.Items.Count - 1
    if ($activeDocument.Name -ne 'Photos' -or $current -ne 1) { throw 'Image tab restore failed' }
    $beforeCount = $documents.Count
    try { Import-Images @($imageA, (Join-Path $script:cache 'missing.png')) -NewTab; throw 'Missing image accepted' }
    catch { if ($_.Exception.Message -eq 'Missing image accepted') { throw } }
    if ($documents.Count -ne $beforeCount -or $activeDocument.Name -ne 'Photos') { throw 'Failed image import changed tabs' }
    Stop-Output
    'PASS: import, independent tabs, tab selection restore, rename, reorder, full/partial reload, output window'
} finally {
    $window.Close()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($appTest)
}
