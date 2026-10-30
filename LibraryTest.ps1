$ErrorActionPreference = 'Stop'
$code = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()', '')
$code = $code.Replace('$PSScriptRoot', ("'" + $PSScriptRoot.Replace("'", "''") + "'"))
. ([scriptblock]::Create($code))
$script:libraryPath = Join-Path $PSScriptRoot ('tmp\library-test-' + [guid]::NewGuid().ToString('N') + '\library.json')
$script:libraryLoadError = $null
$script:libraryItems = @()
try {
    $window.Show()
    $ui.Library.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if (!$script:libraryWindow.IsVisible) { throw 'Library window did not open' }
    $lib = $script:libraryUI
    $lib.Kind.SelectedItem = '찬송가'; $lib.Number.Text = '40'; $lib.Title.Text = '테스트 찬송'
    $lib.Version.Text = '테스트판'; $lib.Keywords.Text = '감사'
    $lib.Body.Text = "등록 테스트 첫 페이지`n//`n둘째 페이지"
    $lib.Save.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if ($libraryItems.Count -ne 1 -or !(Test-Path -LiteralPath $libraryPath)) { throw ('Save failed: ' + $lib.Message.Text) }
    $firstId = $libraryItems[0].Id
    $lib.Title.Text = '수정한 테스트 찬송'
    $lib.Save.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if ($libraryItems.Count -ne 1 -or $libraryItems[0].Title -ne $lib.Title.Text) { throw 'Edit created duplicate or lost title' }
    $lib.New.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $lib.Kind.SelectedItem = '찬송가'; $lib.Number.Text = '140'; $lib.Title.Text = '다른 번호'; $lib.Body.Text = '테스트'
    $lib.Save.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $lib.New.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $lib.Kind.SelectedItem = '성경말씀'; $lib.Title.Text = '말씀 테스트'; $lib.Reference.Text = '요한복음 3:16'; $lib.Version.Text = '테스트'; $lib.Keywords.Text = '사랑'; $lib.Body.Text = '실제 성경 인용이 아닌 기능 확인 문장입니다.'
    $lib.Save.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $lib.New.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $lib.Kind.SelectedItem = '찬양가사'; $lib.Title.Text = '새 노래 테스트'; $lib.Keywords.Text = '감사'; $lib.Body.Text = '등록한 가사 검색 확인용 문장'
    $lib.Save.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    Read-WorshipLibrary
    if ($libraryItems.Count -ne 4) { throw 'Persistence failed' }
    if (@(Find-LibraryItems '40장' '찬송가').Count -ne 1) { throw 'Hymn exact number search failed' }
    if (@(Find-LibraryItems '요 3:16' '성경말씀').Count -ne 1) { throw 'Bible abbreviation search failed' }
    if (@(Find-LibraryItems '요 31:6' '성경말씀').Count -ne 0) { throw 'Bible search conflates chapter/verse' }
    if (@(Find-LibraryItems '감사').Count -ne 2) { throw 'Keyword search failed' }
    if (@(Find-LibraryItems '가사 검색' '찬양가사').Count -ne 1) { throw 'Body search failed' }
    $lib.Filter.SelectedItem = '찬송가'; $lib.Search.Text = '40장'
    $lib.SearchButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if ($lib.Results.Items.Count -ne 1) { throw 'UI filter failed' }
    $lib.Results.SelectedIndex = 0
    if ($libraryEditId -ne $firstId) { throw 'Result selection failed' }
    $lib.OpenTab.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if ($slides.Count -ne 2 -or $activeDocument.Kind -ne 'Library') { throw ('Text pages failed: ' + $lib.Message.Text) }
    $ui.Show.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $onAir = $output.Content.Source
    if($script:libraryWindow){throw 'Library did not close after preview'}
    Show-WorshipLibrary;$lib=$script:libraryUI
    $lib.Filter.SelectedItem='찬송가'
    $lib.Search.Text = '140'
    $lib.SearchButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    $lib.Results.SelectedIndex = 0
    if ($output.Content.Source -ne $onAir) { throw 'Search/selection changed live output' }
    $lib.OpenTab.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if ($output.Content.Source -ne $onAir) { throw 'Preview tab changed live output' }
    if($script:libraryWindow){throw 'Library did not close after preview'}
    $entry=$script:activeDocument.Entry
    Show-WorshipLibrary;$lib=$script:libraryUI;Set-LibraryEditor $entry
    $lib.Broadcast.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if ($output.Content.Source -eq $onAir -or $liveDocument.Kind -ne 'Library') { throw 'Explicit broadcast failed' }
    if($script:libraryWindow){throw 'Library did not close after broadcast'}
    Show-WorshipLibrary;$lib=$script:libraryUI
    $script:libraryWindow.UpdateLayout()
    $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new(1120,810,96,96,[Windows.Media.PixelFormats]::Pbgra32)
    $bitmap.Render($script:libraryWindow)
    $encoder = [Windows.Media.Imaging.PngBitmapEncoder]::new(); $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream = [IO.File]::Create((Join-Path ([IO.Path]::GetDirectoryName($libraryPath)) 'library-preview.png'))
    try { $encoder.Save($stream) } finally { $stream.Dispose() }
    Save-LibraryItems @()
    Read-WorshipLibrary
    if ($libraryItems.Count) { throw 'Empty library reload failed' }
    [IO.File]::WriteAllText($libraryPath, '{broken')
    Read-WorshipLibrary
    if (!$libraryLoadError) { throw 'Corruption not detected' }
    $blocked = $false
    try { Save-LibraryItems @() } catch { $blocked = $true }
    if (!$blocked -or [IO.File]::ReadAllText($libraryPath) -ne '{broken') { throw 'Corrupt library overwritten' }
    'PASS: UI registration/edit, persistent data, exact hymn number, Bible abbreviation, keyword/body search, paging, preview/live separation, empty/corrupt files'
    Write-Output ('PREVIEW: ' + (Join-Path ([IO.Path]::GetDirectoryName($libraryPath)) 'library-preview.png'))
} finally { if ($script:libraryWindow) { $script:libraryWindow.Close() }; $window.Close() }
