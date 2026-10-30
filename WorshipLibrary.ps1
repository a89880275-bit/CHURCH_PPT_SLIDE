. (Join-Path $PSScriptRoot 'WorshipBible.ps1')
# Local text library. No bundled hymn, song or Bible text is required.
$portableLibrary=Join-Path $PSScriptRoot 'data\library.json'
$script:libraryPath = $(if(Test-Path -LiteralPath $portableLibrary){$portableLibrary}else{Join-Path $env:LOCALAPPDATA 'JunaeWorship\library.json'})
$script:libraryItems = @()
$script:libraryWindow = $null
$script:libraryUI = @{}
$script:libraryEditId = $null
$script:libraryLoadError = $null

function Read-WorshipLibrary {
    try {
        $loadedItems=@()
        if (Test-Path -LiteralPath $script:libraryPath) {
            $data = [IO.File]::ReadAllText($script:libraryPath) | ConvertFrom-Json
            if ($data.SchemaVersion -ne 1) { throw '지원하지 않는 자료실 파일 형식입니다.' }
            foreach ($entry in @($data.Items)) { Test-LibraryEntry $entry }
            $loadedItems = @($data.Items)
        }
        $script:libraryItems=$loadedItems
        $script:libraryLoadError = $null
    } catch { $script:libraryLoadError = $_.Exception.Message }
}
function Test-LibraryEntry($entry) {
    if ($entry.Kind -notin @('찬송가','성경말씀','찬양가사')) { throw '자료 유형을 선택하세요.' }
    if ([string]::IsNullOrWhiteSpace($entry.Title)) { throw '제목을 입력하세요.' }
    if ([string]::IsNullOrWhiteSpace($entry.Body)) { throw '본문 또는 가사를 입력하세요.' }
    if ($entry.Kind -eq '찬송가' -and $entry.Number -notmatch '^[1-9][0-9]*$') { throw '찬송가 번호를 양의 정수로 입력하세요.' }
    if ($entry.Kind -eq '성경말씀' -and [string]::IsNullOrWhiteSpace($entry.Reference)) { throw '성경 구절을 입력하세요. 예: 요한복음 3:16' }
    if ([string]::IsNullOrWhiteSpace($entry.Id)) { throw '자료 식별자가 없습니다.' }
}
function Save-LibraryItems([object[]]$items) {
    if ($script:libraryLoadError) { throw ('기존 자료를 읽지 못해 저장을 중단했습니다: ' + $script:libraryLoadError) }
    foreach ($entry in $items) { Test-LibraryEntry $entry }
    $folder = [IO.Path]::GetDirectoryName($script:libraryPath)
    [void][IO.Directory]::CreateDirectory($folder)
    $temp = $script:libraryPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    try {
        $json = [pscustomobject]@{ SchemaVersion = 1; Items = @($items) } | ConvertTo-Json -Depth 6
        [IO.File]::WriteAllText($temp, $json, [Text.UTF8Encoding]::new($false))
        if (Test-Path -LiteralPath $script:libraryPath) {
            [IO.File]::Replace($temp, $script:libraryPath, ($script:libraryPath + '.bak'))
        } else { [IO.File]::Move($temp, $script:libraryPath) }
        $script:libraryItems = @($items)
    } finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp } }
}
function Normalize-LibraryText([string]$value) {
    $value = [regex]::Replace($value.ToLowerInvariant(), '(\d+)\s*장\s*', '$1:')
    $value = [regex]::Replace($value, '(\d+)\s*절', '$1')
    return [regex]::Replace($value.Replace('：',':'), '[\s~～,，.\-–]', '')
}
function Expand-BibleQuery([string]$value) {
    # Expand common book abbreviations only before a chapter number.
    $books = '창=창세기;출=출애굽기;레=레위기;민=민수기;신=신명기;수=여호수아;삿=사사기;룻=룻기;삼상=사무엘상;삼하=사무엘하;왕상=열왕기상;왕하=열왕기하;대상=역대상;대하=역대하;스=에스라;느=느헤미야;에=에스더;욥=욥기;시=시편;잠=잠언;전=전도서;아=아가;사=이사야;렘=예레미야;애=예레미야애가;겔=에스겔;단=다니엘;호=호세아;욜=요엘;암=아모스;옵=오바댜;욘=요나;미=미가;나=나훔;합=하박국;습=스바냐;학=학개;슥=스가랴;말=말라기;마=마태복음;막=마가복음;눅=누가복음;요=요한복음;행=사도행전;롬=로마서;고전=고린도전서;고후=고린도후서;갈=갈라디아서;엡=에베소서;빌=빌립보서;골=골로새서;살전=데살로니가전서;살후=데살로니가후서;딤전=디모데전서;딤후=디모데후서;딛=디도서;몬=빌레몬서;히=히브리서;약=야고보서;벧전=베드로전서;벧후=베드로후서;요일=요한일서;요이=요한이서;요삼=요한삼서;유=유다서;계=요한계시록'
    foreach ($pair in $books.Split(';')) {
        $parts = $pair.Split('=')
        $value = [regex]::Replace($value, ('(^|\s)' + $parts[0] + '\s*(?=\d)'), ('$1' + $parts[1]))
    }
    return $value
}
function Find-LibraryItems([string]$query, [string]$kind = '전체') {
    $query=([string]$query).Normalize([Text.NormalizationForm]::FormKC)
    $query=[regex]::Replace($query,'\p{Cf}','').Trim()
    $kind=([string]$kind).Normalize([Text.NormalizationForm]::FormKC).Trim()
    if($kind -notin @('전체','찬송가','성경말씀','찬양가사')){$kind='전체'}
    # Number lookup does not depend on text tokenization or PowerShell's shared
    # automatic $Matches variable (which nested event handlers can overwrite).
    $numberText=[regex]::Replace($query,'\s','')
    if($numberText -match '^[0-9]+장?$' -and $kind -in @('전체','찬송가')){
        $wanted=0
        if(![int]::TryParse($numberText.TrimEnd([char]'장'),[ref]$wanted)){return}
        foreach($entry in $script:libraryItems){
            $entryKind=([string]$entry.Kind).Normalize([Text.NormalizationForm]::FormKC).Trim()
            $actual=0
            if($entryKind -eq '찬송가' -and [int]::TryParse(([string]$entry.Number).Trim(),[ref]$actual) -and $actual -eq $wanted){$entry}
        }
        return
    }
    if($kind -in @('전체','성경말씀')){
        $bibleResults=@(Resolve-WorshipBibleRange $query)
        if($bibleResults.Count){$bibleResults;return}
    }
    $query = Expand-BibleQuery $query
    $tokens = @($query.Trim() -split '\s+' | Where-Object { $_ })
    foreach ($entry in $script:libraryItems) {
        if ($kind -ne '전체' -and ([string]$entry.Kind).Trim() -ne $kind) { continue }
        $haystack = Normalize-LibraryText ("$($entry.Title) $($entry.Number) $($entry.Reference) $($entry.Version) $($entry.Keywords) $($entry.Body)")
        $match = $true
        foreach ($token in $tokens) {
            if ($entry.Kind -eq '찬송가' -and $token -match '^([0-9]+)장?$') {
                $tokenNumber=[regex]::Match($token,'[0-9]+').Value
                if ([int]$entry.Number -ne [int]$tokenNumber) { $match = $false; break }
            } elseif (!$haystack.Contains((Normalize-LibraryText $token))) { $match = $false; break }
        }
        if ($match) { $entry }
    }
}
function Refresh-LibraryResults {
    if (!$script:libraryWindow) { return }
    $lib = $script:libraryUI
    $lib.Results.Items.Clear()
    $selection=$lib.Filter.SelectedItem
    $filterText=$(if($selection -is [Windows.Controls.ComboBoxItem]){[string]$selection.Content}else{[string]$selection})
    $queryText=[string]$lib.Search.Text
    $lib.SearchButton.Content=$(if($filterText -eq '성경말씀'){'구절 검색'}else{'검색'})
    $results = @(Find-LibraryItems -query $queryText -kind $filterText)
    foreach ($entry in $results) {
        $item = [Windows.Controls.ListBoxItem]::new()
        $item.Content = "$($entry.Kind) · " + $(if ($entry.Kind -eq '찬송가') { "$($entry.Number)장 · " }) + $entry.Title + $(if ($entry.Reference) { " · $($entry.Reference)" }) + $(if ($entry.Version) { " [$($entry.Version)]" })
        $item.Tag = $entry; $item.Padding = '8,10'; $item.ToolTip = $entry.Keywords
        [void]$lib.Results.Items.Add($item)
    }
    $lib.Message.Text = "검색 결과 $($results.Count)건 / 등록 $($script:libraryItems.Count)건 · 검색·편집만으로 송출 화면이 바뀌지 않습니다."
    if($results.Count -gt 1 -and $queryText){$lib.Message.Text="검색 결과 $($results.Count)건 · 목록에서 원하는 성경책·구절·판본을 선택하세요."}
    elseif($results.Count -and $results[0].BibleBook -and $queryText){$lib.Message.Text="찾은 범위: $($results[0].Reference) · $($results[0].Version) · 검색 결과 $($results.Count)건"}
    elseif(!$results.Count -and $filterText -eq '성경말씀' -and $queryText){$lib.Message.Text="검색 결과 0건 · 입력 확인: $(Convert-WorshipBibleQuery $queryText) · 예: 히브리서 10:19~20"}
    if($lib.Summary){$lib.Summary.Text="등록 $($script:libraryItems.Count)건 / 표시 $($lib.Results.Items.Count)건"}
    if($lib.Location){$lib.Location.Text='자료 파일: '+$script:libraryPath}
    $lib.Results.Items.Refresh()
    try{
        $diagnostic=[pscustomobject]@{Time=(Get-Date -Format o);SourceScript=$PSCommandPath;DataPath=$script:libraryPath;Filter=$filterText;Query=$queryText;Registered=$script:libraryItems.Count;Found=$results.Count;VisibleItems=$lib.Results.Items.Count;Error=$script:libraryLoadError}
        $folder=[IO.Path]::GetDirectoryName($script:libraryPath)
        try{if(Test-Path -LiteralPath $folder){[IO.File]::WriteAllText((Join-Path $folder 'search-diagnostic.json'),($diagnostic|ConvertTo-Json),[Text.UTF8Encoding]::new($false))}}catch{
            $fallback=Join-Path $PSScriptRoot 'tmp';[void][IO.Directory]::CreateDirectory($fallback)
            [IO.File]::WriteAllText((Join-Path $fallback 'library-search-diagnostic.json'),($diagnostic|ConvertTo-Json),[Text.UTF8Encoding]::new($false))
        }
    }catch{}
    if($script:libraryLoadError){$lib.Message.Text='자료실 읽기 오류 · '+$script:libraryLoadError}
}
function Reload-LibraryView {
    Read-WorshipLibrary
    Refresh-LibraryResults
}
function Set-LibraryEditor($entry = $null) {
    $lib = $script:libraryUI
    $script:libraryEditId = $(if ($entry) { $entry.Id } else { $null })
    $lib.Kind.SelectedItem = $(if ($entry) { $entry.Kind } else { '찬양가사' })
    foreach ($field in @('Title','Number','Reference','Version','Keywords','Body')) { $lib[$field].Text = $(if ($entry) { [string]$entry.$field } else { '' }) }
    $lib.EditState.Text = $(if ($entry) { '등록 자료 편집 · 변경 후 저장하세요' } else { '새 자료 등록' })
}
function Get-LibraryEditorEntry {
    $lib = $script:libraryUI
    $entry = [pscustomobject]@{
        Id = $(if ($script:libraryEditId) { $script:libraryEditId } else { [guid]::NewGuid().ToString() })
        Kind = [string]$lib.Kind.SelectedItem; Title = $lib.Title.Text.Trim(); Number = $lib.Number.Text.Trim()
        Reference = $lib.Reference.Text.Trim(); Version = $lib.Version.Text.Trim(); Keywords = $lib.Keywords.Text.Trim(); Body = $lib.Body.Text.Trim()
    }
    Test-LibraryEntry $entry
    return $entry
}
function New-LibrarySlides($entry) {
    Test-LibraryEntry $entry
    $pages = @([regex]::Split($entry.Body, '(?m)^\s*//\s*$') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if (!$pages.Count) { throw '페이지에 표시할 본문을 입력하세요.' }
    if($entry.Kind -in @('찬송가','성경말씀')){
        $template=$(if($entry.Kind -eq '찬송가'){'찬송가.pptx'}else{'성경봉독.pptx'})
        $row=[pscustomobject]@{
            Step=$entry.Kind;Text=$entry.Title;Person='';Reference=$entry.Reference
            Kind=$(if($entry.Kind -eq '성경말씀'){'성경봉독'}else{'찬송가'})
            Template=$template;BodyTemplate=$template;Body=$entry.Body
            Number=$entry.Number;LegacyDirect=$true
            RowRole=$(if($entry.Kind -eq '성경말씀'){'Scripture'}else{'Lyrics'})
        }
        $folder=Join-Path $script:cache ('library-'+[guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory($folder)
        $path=Join-Path $folder 'slides.pptx'
        $app=$null;$deck=$null
        try{
            $window.Cursor=[Windows.Input.Cursors]::Wait
            $isHymn=$entry.Kind -eq '찬송가'
            $background=$(if($isHymn){'#0000FF'}else{''})
            [void](New-BulletinPresentation ([pscustomobject]@{Rows=@($row)}) (Join-Path $PSScriptRoot 'templates') $path $background $isHymn)
            $app=New-Object -ComObject PowerPoint.Application
            $deck=$app.Presentations.Open($path,-1,0,0)
            $height=[int][Math]::Round(1920*$deck.PageSetup.SlideHeight/$deck.PageSetup.SlideWidth)
            $result=@(for($i=1;$i -le $deck.Slides.Count;$i++){
                $file=Join-Path $folder "$i.png";$slide=$deck.Slides.Item($i)
                try{$slide.Export($file,'PNG',1920,$height)}finally{[void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide)}
                [pscustomobject]@{Image=(Read-Bitmap $file)}
            })
            return $result
        }finally{
            if($deck){$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)}
            if($app){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
            $window.Cursor=$null
        }
    }
    $culture = [Globalization.CultureInfo]::GetCultureInfo('ko-KR')
    $typeface = [Windows.Media.Typeface]::new('Malgun Gothic')
    $heading = $entry.Title + $(if ($entry.Kind -eq '찬송가') { " · $($entry.Number)장" }) + $(if ($entry.Reference) { " · $($entry.Reference)" }) + $(if ($entry.Version) { " [$($entry.Version)]" })
    $result = @(for ($index = 0; $index -lt $pages.Count; $index++) {
        $titleText = [Windows.Media.FormattedText]::new($heading,$culture,[Windows.FlowDirection]::LeftToRight,$typeface,27,[Windows.Media.Brushes]::Turquoise,1.0)
        $titleText.MaxTextWidth = 1136
        if ($titleText.Height -gt 95) { throw '제목이 너무 깁니다. 제목이나 성경 구절 표시를 줄여주세요.' }
        $size = 54
        do {
            $bodyText = [Windows.Media.FormattedText]::new($pages[$index],$culture,[Windows.FlowDirection]::LeftToRight,$typeface,$size,[Windows.Media.Brushes]::White,1.0)
            $bodyText.MaxTextWidth = 1136; $bodyText.TextAlignment = 'Center'
            if ($bodyText.Height -le 480) { break }; $size -= 2
        } while ($size -ge 30)
        if ($bodyText.Height -gt 480) { throw "본문 $($index + 1)페이지가 너무 깁니다. // 를 한 줄에 입력해 페이지를 나누세요." }
        $visual = [Windows.Media.DrawingVisual]::new(); $dc = $visual.RenderOpen()
        try {
            $dc.DrawRectangle([Windows.Media.BrushConverter]::new().ConvertFromString('#101722'),$null,[Windows.Rect]::new(0,0,1280,720))
            $dc.DrawText($titleText,[Windows.Point]::new(72,40))
            $dc.DrawLine([Windows.Media.Pen]::new([Windows.Media.Brushes]::Teal,2),[Windows.Point]::new(72,144),[Windows.Point]::new(1208,144))
            $dc.DrawText($bodyText,[Windows.Point]::new(72,(170 + (480 - $bodyText.Height) / 2)))
            $pageText = [Windows.Media.FormattedText]::new("$($index + 1) / $($pages.Count)",$culture,[Windows.FlowDirection]::LeftToRight,$typeface,20,[Windows.Media.Brushes]::LightGray,1.0)
            $dc.DrawText($pageText,[Windows.Point]::new(1160,675))
        } finally { $dc.Close() }
        $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new(1280,720,96,96,[Windows.Media.PixelFormats]::Pbgra32)
        $bitmap.Render($visual); $bitmap.Freeze()
        [pscustomobject]@{ Image = $bitmap }
    })
    return $result
}
function Open-LibraryEntry($entry) {
    # Render all pages before altering tabs or live output.
    $items = @(New-LibrarySlides $entry)
    $document = [pscustomobject]@{ Name = $entry.Title; Source = '자료실'; Kind = 'Library'; Entry = $entry; Slides = $items; Current = 0 }
    [void]$script:documents.Add($document); Select-Document $document; Rebuild-Tabs
    $ui.Status.Text = "자료실에서 열기 · $($entry.Title) · $($items.Count)장 · 페이지를 선택하면 송출됩니다"
}
function Show-WorshipLibrary {
    if ($script:libraryWindow) { Reload-LibraryView; $script:libraryWindow.Activate() | Out-Null; return }
    Read-WorshipLibrary
    [xml]$markup = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="찬송가 · 성경말씀 · 찬양가사 자료실" Width="1120" Height="810" MinWidth="960" MinHeight="720" Background="{DynamicResource AppBackground}" Foreground="{DynamicResource PrimaryText}" WindowStartupLocation="CenterOwner">
  <Grid Margin="20">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto" />
      <RowDefinition Height="*" />
      <RowDefinition Height="Auto" />
    </Grid.RowDefinitions>
    <StackPanel>
      <DockPanel>
        <Button x:Name="Reload" Content="자료 새로고침" DockPanel.Dock="Right" Margin="8,0,0,8" />
        <Button x:Name="ShowAll" Content="전체 목록" DockPanel.Dock="Right" Margin="8,0,0,8" />
        <TextBlock Text="예배 자료실" FontSize="25" FontWeight="Bold" />
      </DockPanel>
      <TextBlock x:Name="Summary" Foreground="{DynamicResource Selection}" />
      <TextBlock x:Name="Location" Foreground="{DynamicResource SecondaryText}" FontSize="11" TextTrimming="CharacterEllipsis" />
      <TextBlock Text="제목 · 찬송가 번호 · 성경 구절 · 키워드 · 본문 검색 / 입력 후 Enter 또는 검색 버튼" Foreground="{DynamicResource SecondaryText}" Margin="0,0,0,16" />
    </StackPanel>
    <Grid Grid.Row="1">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="360" />
        <ColumnDefinition Width="20" />
        <ColumnDefinition Width="*" />
      </Grid.ColumnDefinitions>
      <Border Style="{DynamicResource Card}">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="*" />
          </Grid.RowDefinitions>
          <ComboBox x:Name="Filter" />
          <DockPanel Grid.Row="1">
            <Button x:Name="SearchButton" Content="검색" DockPanel.Dock="Right" Margin="8,0,0,9" />
            <TextBox x:Name="Search" ToolTip="예: 40장, 창5,16, 창세:5:16, ㄷ5,16~18, 딤전5:16-18, 감사" />
          </DockPanel>
          <ListBox x:Name="Results" Grid.Row="2" Background="{DynamicResource SecondaryBackground}" Foreground="White" ScrollViewer.HorizontalScrollBarVisibility="Auto" />
        </Grid>
      </Border>
      <Border Style="{DynamicResource Card}" Grid.Column="2">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="*" />
            <RowDefinition Height="Auto" />
          </Grid.RowDefinitions>
          <DockPanel>
            <Button x:Name="New" Content="＋ 새 자료" DockPanel.Dock="Right" Margin="0,0,0,10" />
            <TextBlock x:Name="EditState" FontSize="16" VerticalAlignment="Center" />
          </DockPanel>
          <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*" />
              <ColumnDefinition Width="12" />
              <ColumnDefinition Width="120" />
            </Grid.ColumnDefinitions>
            <StackPanel>
              <TextBlock Text="자료 유형" />
              <ComboBox x:Name="Kind" />
            </StackPanel>
            <StackPanel Grid.Column="2">
              <TextBlock Text="찬송가 번호" />
              <TextBox x:Name="Number" />
            </StackPanel>
          </Grid>
          <StackPanel Grid.Row="2">
            <TextBlock Text="제목" />
            <TextBox x:Name="Title" />
          </StackPanel>
          <Grid Grid.Row="3">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*" />
              <ColumnDefinition Width="12" />
              <ColumnDefinition Width="160" />
            </Grid.ColumnDefinitions>
            <StackPanel>
              <TextBlock Text="성경 구절 (예: 요한복음 3:16)" />
              <TextBox x:Name="Reference" />
            </StackPanel>
            <StackPanel Grid.Column="2">
              <TextBlock Text="번역본 / 찬송가 판본" />
              <TextBox x:Name="Version" />
            </StackPanel>
          </Grid>
          <StackPanel Grid.Row="4">
            <TextBlock Text="검색 키워드 (예: 감사 위로 성탄)" />
            <TextBox x:Name="Keywords" />
            <TextBlock Text="본문 / 가사 · // 를 한 줄에 입력하면 다음 페이지" />
          </StackPanel>
          <TextBox x:Name="Body" Grid.Row="5" AcceptsReturn="True" AcceptsTab="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" MinHeight="72" />
          <WrapPanel Grid.Row="6" Margin="0,5,0,0">
            <Button x:Name="Save" Content="등록 / 수정 저장" Style="{DynamicResource PrimaryButton}" />
            <Button x:Name="Delete" Content="삭제" Style="{DynamicResource DangerButton}" />
            <Button x:Name="OpenTab" Content="미리보기 탭에 열기" />
            <Button x:Name="Broadcast" Content="지금 송출" Style="{DynamicResource PrimaryButton}" />
          </WrapPanel>
        </Grid>
      </Border>
    </Grid>
    <TextBlock x:Name="Message" Grid.Row="2" TextWrapping="Wrap" Margin="0,14,0,0" Foreground="{DynamicResource Selection}" />
  </Grid>
</Window>
'@
    $script:libraryWindow = [Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($markup))
    $script:libraryWindow.Owner = $window
    foreach ($name in @('Filter','Search','SearchButton','Results','New','EditState','Kind','Number','Title','Reference','Version','Keywords','Body','Save','Delete','OpenTab','Broadcast','Message','Reload','ShowAll','Summary','Location')) { $script:libraryUI[$name] = $script:libraryWindow.FindName($name) }
    foreach ($kind in @('전체','찬송가','성경말씀','찬양가사')) { [void]$script:libraryUI.Filter.Items.Add($kind); if ($kind -ne '전체') { [void]$script:libraryUI.Kind.Items.Add($kind) } }
    $script:libraryUI.Filter.SelectedIndex = 0
    $script:libraryUI.Search.Add_KeyUp({param($sender,$e) if($e.Key -eq 'Return' -or $e.Key -eq 'Enter'){Refresh-LibraryResults;$e.Handled=$true}})
    $script:libraryUI.SearchButton.Add_Click({Refresh-LibraryResults})
    $script:libraryUI.Reload.ToolTip=$script:libraryPath
    $script:libraryUI.Reload.Add_Click({Reload-LibraryView})
    $script:libraryUI.ShowAll.Add_Click({
        Read-WorshipLibrary
        $script:libraryUI.Search.Clear();$script:libraryUI.Filter.SelectedIndex=0
        Refresh-LibraryResults
        if($script:libraryUI.Results.Items.Count){$script:libraryUI.Results.SelectedIndex=0;$script:libraryUI.Results.ScrollIntoView($script:libraryUI.Results.SelectedItem)}
    })
    $script:libraryUI.Filter.Add_SelectionChanged({$script:libraryUI.SearchButton.Content=$(if([string]$script:libraryUI.Filter.SelectedItem -eq '성경말씀'){'구절 검색'}else{'검색'})})
    $script:libraryUI.Results.Add_SelectionChanged({ if ($script:libraryUI.Results.SelectedItem) { Set-LibraryEditor $script:libraryUI.Results.SelectedItem.Tag } })
    $script:libraryUI.New.Add_Click({ Set-LibraryEditor; $script:libraryUI.Title.Focus() | Out-Null })
    $script:libraryUI.Save.Add_Click({
        try {
            $entry = Get-LibraryEditorEntry
            $items = @($script:libraryItems | Where-Object { $_.Id -ne $entry.Id }) + @($entry)
            Save-LibraryItems $items; $script:libraryEditId = $entry.Id; Refresh-LibraryResults
            $script:libraryUI.Message.Text = '저장했습니다 · 프로그램을 다시 실행해도 유지됩니다.'
        } catch { $script:libraryUI.Message.Text = $_.Exception.Message }
    })
    $script:libraryUI.Delete.Add_Click({
        if (!$script:libraryEditId) { return }
        if ([Windows.MessageBox]::Show($script:libraryWindow,'선택한 등록 자료를 삭제할까요?','자료 삭제','YesNo','Question') -eq 'Yes') {
            try { Save-LibraryItems @($script:libraryItems | Where-Object { $_.Id -ne $script:libraryEditId }); Set-LibraryEditor; Refresh-LibraryResults }
            catch { $script:libraryUI.Message.Text = $_.Exception.Message }
        }
    })
    $script:libraryUI.OpenTab.Add_Click({
        try { Open-LibraryEntry (Get-LibraryEditorEntry); $script:libraryWindow.Close();[void]$window.Activate() }
        catch { $script:libraryUI.Message.Text = $_.Exception.Message }
    })
    $script:libraryUI.Broadcast.Add_Click({
        try {
            Open-LibraryEntry (Get-LibraryEditorEntry)
            if ($script:output) { Update-Output } else { $ui.Show.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
            $script:libraryWindow.Close();[void]$window.Activate()
        } catch { $script:libraryUI.Message.Text = $_.Exception.Message }
    })
    $script:libraryWindow.Add_Closed({ $script:libraryWindow = $null; $script:libraryUI = @{} })
    $script:libraryWindow.Add_ContentRendered({Refresh-LibraryResults})
    Set-LibraryEditor; Refresh-LibraryResults
    if ($script:libraryLoadError) { $script:libraryUI.Message.Text = '자료실 읽기 오류 · 원본 보존을 위해 저장을 중단했습니다: ' + $script:libraryLoadError }
    $script:libraryWindow.Show()
}
Read-WorshipLibrary
