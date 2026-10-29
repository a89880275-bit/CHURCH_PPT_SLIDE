$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

$script:slides = @()
$script:current = -1
$script:source = $null
$script:black = $false
$script:output = $null
$script:documents = New-Object System.Collections.ArrayList
$script:activeDocument = $null
$script:changingTabs = $false
$script:rebuildingSlides = $false
$script:liveImage = $null
$script:liveDocument = $null
$script:liveVideo = $null
$script:videoPlayer = $null
$script:videoPlaying = $false
$script:previewScale = 1.5
$script:cache = Join-Path $env:TEMP ('WorshipPresenter-' + [guid]::NewGuid())
[void][IO.Directory]::CreateDirectory($script:cache)

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="주내교회 예배슬라이드" Width="1280" Height="840" MinWidth="980" MinHeight="650" Background="#101722" Foreground="#E8EDF5" WindowStartupLocation="CenterScreen">
 <Window.Resources>
  <Style TargetType="Button"><Setter Property="Background" Value="#28374C"/><Setter Property="Foreground" Value="White"/><Setter Property="Padding" Value="14,10"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Cursor" Value="Hand"/></Style>
  <Style TargetType="TextBlock"><Setter Property="Foreground" Value="#E8EDF5"/></Style>
 </Window.Resources>
 <Grid Margin="24">
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <Grid>
   <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
   <StackPanel Orientation="Horizontal" Margin="0,0,24,0">
    <Border Width="84" Height="56" VerticalAlignment="Center" Background="#101722" Margin="0,0,14,0" ToolTip="주내교회 CI">
     <Image x:Name="ChurchLogo" Stretch="Uniform" RenderOptions.BitmapScalingMode="HighQuality"/>
    </Border>
    <StackPanel VerticalAlignment="Center"><TextBlock Text="JUNAE CHURCH" Foreground="#70C9C1" FontSize="12" FontWeight="Bold"/><TextBlock Text="주내교회 예배슬라이드" FontSize="28" FontWeight="Bold" Margin="0,5,0,0"/></StackPanel>
   </StackPanel>
   <TextBlock x:Name="FileLabel" Grid.Column="1" Text="PPT 파일을 불러와 예배를 준비하세요" HorizontalAlignment="Right" VerticalAlignment="Center" Foreground="#A8B6CA" TextTrimming="CharacterEllipsis"/>
  </Grid>
  <WrapPanel Grid.Row="1" Margin="0,24,0,20"><Button x:Name="Open" Content="＋ PPT 불러오기" Background="#227E78"/><Button x:Name="OpenImages" Content="＋ 이미지 조회" Background="#227E78"/><Button x:Name="OpenVideos" Content="＋ 동영상 조회" Background="#227E78"/><Button x:Name="ReloadOne" Content="현재 페이지 새로고침"/><Button x:Name="ReloadRange" Content="일부 페이지 새로고침"/><Button x:Name="ReloadAll" Content="전체 새로고침"/></WrapPanel>
  <Grid Grid.Row="2"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="340"/></Grid.ColumnDefinitions>
   <Grid Margin="0,0,20,0"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <StackPanel Margin="0,0,0,12">
     <ListBox x:Name="Tabs" Background="#1D2B3D" Foreground="White" BorderThickness="0" ScrollViewer.HorizontalScrollBarVisibility="Auto" ScrollViewer.VerticalScrollBarVisibility="Disabled">
      <ListBox.ItemsPanel><ItemsPanelTemplate><StackPanel Orientation="Horizontal"/></ItemsPanelTemplate></ListBox.ItemsPanel>
      <ListBox.ItemContainerStyle><Style TargetType="ListBoxItem">
       <Setter Property="Padding" Value="14,10"/><Setter Property="Margin" Value="2"/><Setter Property="Foreground" Value="#F5F8FC"/><Setter Property="Background" Value="#243349"/><Setter Property="BorderBrush" Value="Transparent"/>
       <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="5" Padding="{TemplateBinding Padding}"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
         <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#354B63"/></Trigger>
         <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="#24534F"/><Setter Property="BorderBrush" Value="#70C9C1"/><Setter Property="Foreground" Value="White"/></Trigger>
        </ControlTemplate.Triggers>
       </ControlTemplate></Setter.Value></Setter>
      </Style></ListBox.ItemContainerStyle>
     </ListBox>
     <Grid Margin="0,8,0,0">
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <StackPanel Orientation="Horizontal" VerticalAlignment="Center"><Button x:Name="RenameTab" Content="탭 이름 변경" Padding="10,6"/><Button x:Name="TabLeft" Content="← 탭 이동" Padding="10,6"/><Button x:Name="TabRight" Content="탭 이동 →" Padding="10,6"/></StackPanel>
      <Border x:Name="ZoomPanel" Grid.Column="1" Background="#1D2B3D" CornerRadius="6" Padding="8,4" Margin="8,0,0,0" MaxWidth="520" HorizontalAlignment="Stretch">
       <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBlock Text="미리보기 배율" VerticalAlignment="Center" Margin="0,0,8,0"/>
        <Slider x:Name="PreviewZoom" Grid.Column="1" Minimum="50" Maximum="200" Value="150" TickFrequency="10" SmallChange="10" LargeChange="25" IsSnapToTickEnabled="True" MinWidth="40" VerticalAlignment="Center" ToolTip="미리보기 크기 50%~200%"/>
        <TextBlock x:Name="ZoomLabel" Grid.Column="2" Text="150%" Width="40" Margin="6,0,0,0" VerticalAlignment="Center" Foreground="#70C9C1"/>
        <Button x:Name="ResetZoom" Grid.Column="3" Content="150%" ToolTip="기본 크기로 복원" Padding="7,3" Margin="0"/>
       </Grid>
      </Border>
     </Grid>
    </StackPanel>
    <TextBlock x:Name="Count" Grid.Row="1" Text="슬라이드 0장   ·   클릭 또는 방향키로 선택 / 송출" Foreground="#A8B6CA" Margin="0,0,0,12"/>
    <ListBox x:Name="Slides" Grid.Row="2" Background="#151F2E" BorderThickness="0" ScrollViewer.HorizontalScrollBarVisibility="Disabled" ScrollViewer.VerticalScrollBarVisibility="Auto" SelectionMode="Single">
     <ListBox.ItemsPanel><ItemsPanelTemplate><WrapPanel/></ItemsPanelTemplate></ListBox.ItemsPanel>
     <ListBox.ItemContainerStyle><Style TargetType="ListBoxItem"><Setter Property="Padding" Value="4"/><Setter Property="Margin" Value="6"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="2" CornerRadius="5" Padding="4"><ContentPresenter/></Border><ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter Property="BorderBrush" Value="#65D5C4"/><Setter Property="Background" Value="#234A4B"/></Trigger><Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="#6E879C"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style></ListBox.ItemContainerStyle>
    </ListBox>
   </Grid>
   <StackPanel Grid.Column="1"><TextBlock Text="현재 선택 / 송출 화면" FontSize="16" FontWeight="Bold" Margin="0,0,0,12"/><Border Background="Black" Height="191"><Image x:Name="Preview" Stretch="Uniform"/></Border><TextBlock x:Name="CurrentLabel" Text="선택된 슬라이드 없음" FontSize="16" Margin="0,14,0,24"/>
    <TextBlock Text="송출 모니터" Foreground="#A8B6CA" Margin="0,0,0,8"/><ComboBox x:Name="Monitors" Padding="8" Margin="0,0,0,14"/><WrapPanel><Button x:Name="Show" Content="전체화면 송출" Background="#227E78"/><Button x:Name="Stop" Content="송출 종료"/></WrapPanel><WrapPanel Margin="0,14,0,0"><Button x:Name="PlayVideo" Content="▶ 재생" Padding="10,8"/><Button x:Name="PauseVideo" Content="Ⅱ 일시정지" Padding="10,8"/><Button x:Name="RestartVideo" Content="처음부터" Padding="10,8"/></WrapPanel><Button x:Name="Black" Content="검은 화면  ·  B" Margin="0,14,0,0"/><TextBlock Text="← → / ↑ ↓  이전·다음 슬라이드&#10;Home / End  처음·마지막&#10;B  검은 화면 켜기·끄기&#10;Esc  송출 종료&#10;&#10;선택한 페이지는 송출 중 즉시 반영됩니다.&#10;수정한 PPT를 저장한 후 새로고침하세요." Foreground="#A8B6CA" TextWrapping="Wrap" LineHeight="24" Margin="0,20,0,0"/>
   </StackPanel>
  </Grid>
  <TextBlock x:Name="Status" Grid.Row="3" Text="준비됨 · PowerPoint 정지 이미지 송출" Foreground="#70C9C1" Margin="0,18,0,0"/>
 </Grid>
</Window>
'@
$script:window = [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader $xaml))
$window.FindName('ChurchLogo').Source = [Windows.Media.Imaging.BitmapImage]::new([uri](Join-Path $PSScriptRoot 'assets\church-ci-dark.png'))
$script:ui = @{}
foreach ($name in 'Open','OpenImages','OpenVideos','PlayVideo','PauseVideo','RestartVideo','ReloadOne','ReloadRange','ReloadAll','FileLabel','Count','Slides','Preview','CurrentLabel','Monitors','Show','Stop','Black','Status','Tabs','RenameTab','TabLeft','TabRight','PreviewZoom','ZoomLabel','ResetZoom') { $ui[$name] = $window.FindName($name) }

function Set-PreviewZoom([double]$percent) {
    $script:previewScale = [Math]::Max(50, [Math]::Min(200, $percent)) / 100.0
    $ui.ZoomLabel.Text = ('{0:0}%' -f ($script:previewScale * 100))
    foreach ($panel in $ui.Slides.Items) {
        $panel.Width = 212 * $script:previewScale
        $panel.Children[0].Width = 212 * $script:previewScale
        $panel.Children[0].Height = 120 * $script:previewScale
    }
}
$ui.PreviewZoom.Add_ValueChanged({ Set-PreviewZoom $ui.PreviewZoom.Value })
$ui.ResetZoom.Add_Click({ $ui.PreviewZoom.Value = 150 })

function Save-ActiveDocument {
    if ($script:activeDocument) {
        $script:activeDocument.Slides = $script:slides
        $script:activeDocument.Current = $script:current
    }
}
function Select-Document($document) {
    Save-ActiveDocument
    $script:activeDocument = $document
    $script:slides = $document.Slides
    $script:current = $document.Current
    $script:source = $document.Source
    $ui.FileLabel.Text = [IO.Path]::GetFileName($source)
    $ui.FileLabel.ToolTip = $source
    Rebuild-List -PreviewOnly
}
function Rebuild-Tabs {
    $script:changingTabs = $true
    try {
        $ui.Tabs.Items.Clear()
        foreach ($document in $script:documents) {
            $item = New-Object Windows.Controls.ListBoxItem
            $item.Content = $document.Name; $item.ToolTip = $document.Source; $item.Tag = $document
            [void]$ui.Tabs.Items.Add($item)
            if ($document -eq $script:activeDocument) { $ui.Tabs.SelectedItem = $item }
        }
        if ($ui.Tabs.SelectedItem) { $ui.Tabs.ScrollIntoView($ui.Tabs.SelectedItem) }
        $index = $script:documents.IndexOf($script:activeDocument)
        $ui.RenameTab.IsEnabled = $index -ge 0
        $ui.TabLeft.IsEnabled = $index -gt 0
        $ui.TabRight.IsEnabled = $index -ge 0 -and $index -lt ($script:documents.Count - 1)
    } finally { $script:changingTabs = $false }
}
function Move-Tab([int]$offset) {
    $index = $script:documents.IndexOf($script:activeDocument)
    $destination = $index + $offset
    if ($index -lt 0 -or $destination -lt 0 -or $destination -ge $script:documents.Count) { return }
    $script:documents.RemoveAt($index)
    $script:documents.Insert($destination, $script:activeDocument)
    Rebuild-Tabs
}
function Rename-ActiveTab([string]$name) {
    if (!$script:activeDocument -or [string]::IsNullOrWhiteSpace($name)) { return }
    $script:activeDocument.Name = $name.Trim()
    Rebuild-Tabs
}

function Read-Bitmap($path) {
    $bmp = New-Object Windows.Media.Imaging.BitmapImage
    $bmp.BeginInit(); $bmp.CacheOption = 'OnLoad'; $bmp.CreateOptions = 'IgnoreImageCache'; $bmp.UriSource = [uri]$path; $bmp.EndInit(); $bmp.Freeze()
    return $bmp
}
function Show-Error($err) { [void][Windows.MessageBox]::Show($window, $err.Exception.Message, '작업을 완료하지 못했습니다', 'OK', 'Error') }
function Import-Images([string[]]$paths, [int[]]$pages = @(), [switch]$NewTab) {
    if (!$paths.Count) { throw '이미지를 선택하세요.' }
    $window.Cursor = [Windows.Input.Cursors]::Wait
    try {
        $targets = @(if ($pages.Count) { $pages } else { 1..$paths.Count })
        $pending = @{}
        foreach ($p in $targets) {
            if ($p -lt 1 -or $p -gt $paths.Count) { throw '이미지 페이지 범위를 확인하세요.' }
            $pending[$p] = [pscustomobject]@{ Image = (Read-Bitmap $paths[$p - 1]) }
        }
        if ($NewTab) {
            $name = [IO.Path]::GetFileNameWithoutExtension($paths[0])
            if ($paths.Count -gt 1) { $name += " 외 $($paths.Count - 1)장" }
            $document = [pscustomobject]@{
                Name = $name; Source = $paths[0]; Kind = 'Images'; Paths = @($paths)
                Slides = @(foreach ($p in 1..$paths.Count) { $pending[$p] }); Current = 0
            }
            [void]$script:documents.Add($document)
            Select-Document $document
        } else {
            foreach ($p in $targets) { $script:slides[$p - 1] = $pending[$p] }
            Save-ActiveDocument
            Rebuild-List -PreviewOnly:($script:liveDocument -ne $script:activeDocument)
        }
        Rebuild-Tabs
        $ui.Status.Text = "이미지 불러오기 완료 · $($targets.Count)장"
    } finally { $window.Cursor = $null }
}
function Reload-ActiveDocument([int[]]$pages = @()) {
    if (!$script:activeDocument) { return }
    if ($script:activeDocument.Kind -eq 'Videos') { Import-Videos $script:activeDocument.Paths -Refresh }
    elseif ($script:activeDocument.Kind -eq 'Images') { Import-Images $script:activeDocument.Paths $pages }
    else { Import-Slides $source $pages }
}
function Import-Videos([string[]]$paths, [switch]$Refresh) {
    if (!$paths.Count) { throw '동영상 파일을 선택하세요.' }
    $items = @(foreach ($path in $paths) {
        if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw "동영상 파일을 찾을 수 없습니다: $path" }
        $drawing = New-Object Windows.Media.DrawingGroup
        $background = New-Object Windows.Media.GeometryDrawing([Windows.Media.Brushes]::Black, $null, (New-Object Windows.Media.RectangleGeometry([Windows.Rect]::new(0,0,212,120))))
        $triangle = New-Object Windows.Media.GeometryDrawing([Windows.Media.Brushes]::Turquoise, $null, ([Windows.Media.Geometry]::Parse('M 91,37 L 91,83 L 130,60 Z')))
        $drawing.Children.Add($background); $drawing.Children.Add($triangle)
        $poster = New-Object Windows.Media.DrawingImage($drawing); $poster.Freeze()
        [pscustomobject]@{ Image = $poster; VideoPath = $path }
    })
    if ($Refresh) {
        $script:slides = $items; Save-ActiveDocument; Rebuild-List -PreviewOnly
    } else {
        $name = [IO.Path]::GetFileNameWithoutExtension($paths[0])
        if ($paths.Count -gt 1) { $name += " 외 $($paths.Count - 1)개" }
        $document = [pscustomobject]@{ Name = $name; Source = $paths[0]; Kind = 'Videos'; Paths = @($paths); Slides = $items; Current = 0 }
        [void]$script:documents.Add($document); Select-Document $document
    }
    Rebuild-Tabs
    $ui.Status.Text = '동영상 준비 완료 · 항목 선택 후 전체화면 송출 · 재생 시 코덱 확인'
}
function Close-VideoPlayer {
    if ($script:videoPlayer) { $script:videoPlayer.Stop(); $script:videoPlayer.Close(); $script:videoPlayer = $null }
    $script:videoPlaying = $false
}
function Set-VideoPlayback([string]$action) {
    if (!$script:videoPlayer) { return }
    switch ($action) {
        'Play' { $script:videoPlaying = $true }
        'Pause' { $script:videoPlaying = $false }
        'Restart' { $script:videoPlayer.Position = [TimeSpan]::Zero; $script:videoPlaying = $true }
    }
    Render-LiveOutput
}
function Render-LiveOutput {
    if (!$script:output) { return }
    if ($script:liveVideo) {
        if (!$script:videoPlayer) {
            $player = New-Object Windows.Controls.MediaElement
            $player.LoadedBehavior = 'Manual'; $player.UnloadedBehavior = 'Manual'; $player.Stretch = 'Uniform'; $player.Volume = 1
            $player.Add_MediaOpened({ $ui.Status.Text = '동영상 송출 중 · 소리는 Windows 출력 장치로 재생됩니다' })
            $player.Add_MediaEnded({ $script:videoPlaying = $false; if ($script:videoPlayer) { $script:videoPlayer.Pause() }; $ui.Status.Text = '동영상 재생 완료 · 처음부터 버튼으로 다시 재생' })
            $player.Add_MediaFailed({ param($sender,$e) $script:videoPlaying = $false; $ui.Status.Text = "동영상 재생 실패 · 파일 또는 Windows 코덱을 확인하세요: $($e.ErrorException.Message)" })
            $script:videoPlayer = $player
            $script:output.Content = $player
            $player.Source = [uri]$script:liveVideo
            $script:videoPlaying = $true
        }
        $script:videoPlayer.Visibility = $(if ($black) { 'Hidden' } else { 'Visible' })
        $script:videoPlayer.IsMuted = $black
        if ($black -or !$script:videoPlaying) { $script:videoPlayer.Pause() } else { $script:videoPlayer.Play() }
    } else {
        if ($script:output.Content -isnot [Windows.Controls.Image]) {
            $image = New-Object Windows.Controls.Image; $image.Stretch = 'Uniform'; $script:output.Content = $image
        }
        $script:output.Content.Source = $(if ($black) { $null } else { $script:liveImage })
    }
}
function Update-Output([switch]$PreviewOnly) {
    if ($current -lt 0 -or $current -ge $slides.Count) { return }
    $ui.Preview.Source = $slides[$current].Image
    $ui.CurrentLabel.Text = "슬라이드 $($current + 1) / $($slides.Count)" + $(if ($black) { ' · 검은 화면' } else { '' })
    if (!$PreviewOnly) {
        $videoPath = $slides[$current].VideoPath
        if ($script:liveVideo -ne $videoPath) { Close-VideoPlayer }
        $script:liveVideo = $videoPath
        $script:liveImage = $slides[$current].Image
        $script:liveDocument = $script:activeDocument
        Render-LiveOutput
    }
}
function Rebuild-List([switch]$PreviewOnly) {
    $script:rebuildingSlides = $true
    try {
    $ui.Slides.Items.Clear()
    for ($i = 0; $i -lt $slides.Count; $i++) {
        $panel = New-Object Windows.Controls.StackPanel
        $panel.Width = 212 * $script:previewScale
        $img = New-Object Windows.Controls.Image
        $img.Width = 212 * $script:previewScale; $img.Height = 120 * $script:previewScale; $img.Stretch = 'Uniform'; $img.Source = $slides[$i].Image
        $label = New-Object Windows.Controls.TextBlock
        $label.Text = ('{0:D2}' -f ($i + 1)); $label.Margin = '4,8,0,2'; $label.Foreground = [Windows.Media.Brushes]::White
        if ($slides[$i].VideoPath) { $label.Text += ' · ' + [IO.Path]::GetFileName($slides[$i].VideoPath); $label.TextTrimming = 'CharacterEllipsis'; $panel.ToolTip = $slides[$i].VideoPath }
        [void]$panel.Children.Add($img); [void]$panel.Children.Add($label); [void]$ui.Slides.Items.Add($panel)
    }
    $ui.Count.Text = "슬라이드 $($slides.Count)장   ·   클릭 또는 방향키로 선택 / 송출"
    $ui.Slides.SelectedIndex = $script:current
    } finally { $script:rebuildingSlides = $false }
    Update-Output -PreviewOnly:$PreviewOnly
}
function Import-Slides([string]$path, [int[]]$pages = @(), [switch]$NewTab) {
    $app = $null; $deck = $null
    $window.Cursor = [Windows.Input.Cursors]::Wait
    $ui.Status.Text = 'PowerPoint에서 슬라이드를 불러오는 중…'
    try {
        # Export into a new directory, then commit only after every requested page succeeds.
        $folder = Join-Path $script:cache ([guid]::NewGuid().ToString())
        [void][IO.Directory]::CreateDirectory($folder)
        $app = New-Object -ComObject PowerPoint.Application
        $deck = $app.Presentations.Open($path, -1, 0, 0)
        $count = $deck.Slides.Count
        if ($count -lt 1) { throw 'PPT에 슬라이드가 없습니다.' }
        if ($pages.Count -and $count -ne $slides.Count) { throw '슬라이드 수가 변경되었습니다. 순서와 페이지 번호를 맞추려면 전체 새로고침을 사용하세요.' }
        $targets = $(if ($pages.Count) { $pages } else { 1..$count })
        foreach ($p in $targets) { if ($p -lt 1 -or $p -gt $count) { throw "페이지 범위를 확인하세요: $p (총 $count 장)" } }
        $pending = @{}
        $width = 1920
        $height = [int][Math]::Round($width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
        foreach ($p in $targets) {
            $file = Join-Path $folder "$p.png"
            $slide = $deck.Slides.Item($p)
            try { $slide.Export($file, 'PNG', $width, $height) } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide) }
            $pending[$p] = [pscustomobject]@{ Image = (Read-Bitmap $file) }
        }
        if ($NewTab -or !$script:activeDocument) {
            Save-ActiveDocument
            $document = [pscustomobject]@{
                Name = [IO.Path]::GetFileNameWithoutExtension($path)
                Source = $path
                Slides = @(foreach ($p in 1..$count) { $pending[$p] })
                Current = 0
            }
            [void]$script:documents.Add($document)
            Select-Document $document
        }
        elseif ($pages.Count) { foreach ($p in $targets) { $script:slides[$p - 1] = $pending[$p] } }
        else {
            $script:slides = @(foreach ($p in 1..$count) { $pending[$p] })
            $script:current = [Math]::Max(0, [Math]::Min($script:current, $count - 1))
        }
        $script:source = $path
        $ui.FileLabel.Text = [IO.Path]::GetFileName($path)
        $ui.FileLabel.ToolTip = $path
        Save-ActiveDocument
        Rebuild-Tabs
        Rebuild-List -PreviewOnly:($NewTab -or $script:liveDocument -ne $script:activeDocument)
        $ui.Status.Text = "불러오기 완료 · $($targets.Count)장 · $(Get-Date -Format 'HH:mm:ss')"
    } finally {
        if ($deck) { $deck.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck) }
        # Do not Quit: PowerPoint may share an existing user session.
        if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
        $window.Cursor = $null
    }
}
function Stop-Output { Close-VideoPlayer; if ($script:output) { $script:output.Close(); $script:output = $null }; $ui.Status.Text = '송출 종료' }
function Handle-Key($e) {
    if ($e.Key -eq 'Escape') { Stop-Output; $e.Handled = $true; return }
    if ($e.Key -eq 'B') { $script:black = !$script:black; Update-Output -PreviewOnly; Render-LiveOutput; $e.Handled = $true; return }
    if (!$slides.Count) { return }
    $next = $current
    switch ($e.Key.ToString()) {
        'Right' { $next++ } 'Down' { $next++ } 'Left' { $next-- } 'Up' { $next-- }
        'Home' { $next = 0 } 'End' { $next = $slides.Count - 1 } default { return }
    }
    $ui.Slides.SelectedIndex = [Math]::Max(0, [Math]::Min($next, $slides.Count - 1))
    Update-Output
    $ui.Slides.ScrollIntoView($ui.Slides.SelectedItem); $e.Handled = $true
}
$ui.Slides.Add_SelectionChanged({ if (!$script:rebuildingSlides -and $ui.Slides.SelectedIndex -ge 0) { $script:current = $ui.Slides.SelectedIndex; Update-Output } })
$ui.Slides.Add_PreviewMouseLeftButtonUp({
    param($sender, $e)
    $item = [Windows.Controls.ItemsControl]::ContainerFromElement($ui.Slides, $e.OriginalSource)
    if ($item -is [Windows.Controls.ListBoxItem]) {
        $ui.Slides.SelectedItem = $item.Content
        Update-Output
    }
})
$window.Add_PreviewKeyDown({ param($sender,$e) if (!$ui.Monitors.IsKeyboardFocusWithin -and !$ui.Tabs.IsKeyboardFocusWithin) { Handle-Key $e } })
$ui.Tabs.Add_SelectionChanged({
    if (!$script:changingTabs -and $ui.Tabs.SelectedItem) {
        Select-Document $ui.Tabs.SelectedItem.Tag
        Rebuild-Tabs
        $ui.Slides.Focus() | Out-Null
    }
})
$ui.TabLeft.Add_Click({ Move-Tab -1 })
$ui.TabRight.Add_Click({ Move-Tab 1 })
$ui.RenameTab.Add_Click({
    if (!$script:activeDocument) { return }
    $dlg = New-Object Windows.Window
    $dlg.Title = '탭 이름 변경'; $dlg.Width = 420; $dlg.Height = 190; $dlg.Owner = $window; $dlg.WindowStartupLocation = 'CenterOwner'; $dlg.ResizeMode = 'NoResize'
    $stack = New-Object Windows.Controls.StackPanel; $stack.Margin = 20
    $label = New-Object Windows.Controls.TextBlock; $label.Text = '탭에 표시할 이름 (원본 파일 이름은 유지됩니다)'; $label.Foreground = [Windows.Media.Brushes]::Black
    $textBox = New-Object Windows.Controls.TextBox; $textBox.Margin = '0,12,0,12'; $textBox.Text = $script:activeDocument.Name
    $ok = New-Object Windows.Controls.Button; $ok.Content = '이름 변경'; $ok.IsDefault = $true
    $ok.Add_Click({ if (![string]::IsNullOrWhiteSpace($textBox.Text)) { $dlg.DialogResult = $true } })
    [void]$stack.Children.Add($label); [void]$stack.Children.Add($textBox); [void]$stack.Children.Add($ok); $dlg.Content = $stack
    $dlg.Add_ContentRendered({ $textBox.Focus() | Out-Null; $textBox.SelectAll() })
    if ($dlg.ShowDialog()) { Rename-ActiveTab $textBox.Text }
})
$ui.Open.Add_Click({
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Filter = 'PowerPoint 파일|*.pptx;*.ppt;*.ppsx;*.pps|모든 파일|*.*'
    if ($dialog.ShowDialog($window)) { try { Import-Slides $dialog.FileName -NewTab } catch { Show-Error $_; $ui.Status.Text = '불러오기 실패 · 기존 화면 유지' } }
})
$ui.OpenImages.Add_Click({
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Title = '이미지 조회 · 여러 장 선택 가능'
    $dialog.Filter = '이미지 파일|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff|모든 파일|*.*'
    $dialog.Multiselect = $true
    if ($dialog.ShowDialog($window)) {
        try { Import-Images $dialog.FileNames -NewTab }
        catch { Show-Error $_; $ui.Status.Text = '이미지 불러오기 실패 · 기존 화면 유지' }
    }
})
$ui.OpenVideos.Add_Click({
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Title = '동영상 조회 · 여러 파일 선택 가능'
    $dialog.Filter = '동영상 파일|*.mp4;*.wmv;*.avi;*.mov;*.m4v;*.mpeg;*.mpg|모든 파일|*.*'
    $dialog.Multiselect = $true
    if ($dialog.ShowDialog($window)) {
        try { Import-Videos $dialog.FileNames }
        catch { Show-Error $_; $ui.Status.Text = '동영상 불러오기 실패 · 기존 화면 유지' }
    }
})
$ui.PlayVideo.Add_Click({ Set-VideoPlayback 'Play' })
$ui.PauseVideo.Add_Click({ Set-VideoPlayback 'Pause' })
$ui.RestartVideo.Add_Click({ Set-VideoPlayback 'Restart' })
$ui.ReloadAll.Add_Click({ if ($source) { try { Reload-ActiveDocument } catch { Show-Error $_ } } })
$ui.ReloadOne.Add_Click({ if ($source -and $current -ge 0) { try { Reload-ActiveDocument @($current + 1) } catch { Show-Error $_ } } })
$ui.ReloadRange.Add_Click({
    if (!$source) { return }
    $dlg = New-Object Windows.Window
    $dlg.Title = '일부 페이지 새로고침'; $dlg.Width = 420; $dlg.Height = 190; $dlg.Owner = $window; $dlg.WindowStartupLocation = 'CenterOwner'; $dlg.ResizeMode = 'NoResize'
    $stack = New-Object Windows.Controls.StackPanel; $stack.Margin = 20
    $label = New-Object Windows.Controls.TextBlock; $label.Text = '페이지 번호를 입력하세요. 예: 1,3,5-8'; $label.Foreground = [Windows.Media.Brushes]::Black
    $textBox = New-Object Windows.Controls.TextBox; $textBox.Margin = '0,12,0,12'; $textBox.Text = ($current + 1).ToString()
    $ok = New-Object Windows.Controls.Button; $ok.Content = '새로고침'; $ok.IsDefault = $true
    $ok.Add_Click({ $dlg.DialogResult = $true })
    [void]$stack.Children.Add($label); [void]$stack.Children.Add($textBox); [void]$stack.Children.Add($ok); $dlg.Content = $stack
    if ($dlg.ShowDialog()) {
        try {
            $numbers = @(foreach ($part in $textBox.Text.Split(',')) {
                if ($part.Trim() -match '^(\d+)\s*-\s*(\d+)$') {
                    $a = [int]$Matches[1]; $b = [int]$Matches[2]
                    if ($a -lt 1 -or $b -lt $a -or $b -gt $slides.Count) { throw '페이지 범위를 확인하세요.' }; $a..$b
                } elseif ($part.Trim() -match '^\d+$') { [int]$part.Trim() } else { throw '입력 형식: 1,3,5-8' }
            }) | Sort-Object -Unique
            if (!$numbers.Count) { throw '페이지 번호를 입력하세요.' }
            Reload-ActiveDocument $numbers
        } catch { Show-Error $_ }
    }
})
function Refresh-Monitors {
    $ui.Monitors.Items.Clear()
    $script:screens = @([Windows.Forms.Screen]::AllScreens)
    for ($i = 0; $i -lt $screens.Count; $i++) {
        $s = $screens[$i]
        [void]$ui.Monitors.Items.Add("모니터 $($i + 1) · $($s.Bounds.Width)×$($s.Bounds.Height)" + $(if ($s.Primary) { ' (주 모니터)' } else { '' }))
    }
    $secondary = @($screens | Where-Object { !$_.Primary })
    $ui.Monitors.SelectedIndex = $(if ($secondary.Count) { [array]::IndexOf($screens, $secondary[0]) } else { 0 })
}
$ui.Show.Add_Click({
    if (!$slides.Count) { return }
    try {
        $chosen = $ui.Monitors.SelectedIndex
        $available = @([Windows.Forms.Screen]::AllScreens)
        if ($chosen -lt 0 -or $chosen -ge $screens.Count) { throw '송출 모니터를 선택하세요.' }
        $device = $screens[$chosen].DeviceName
        $target = $available | Where-Object DeviceName -eq $device | Select-Object -First 1
        if (!$target) { Refresh-Monitors; throw '모니터 연결이 변경되었습니다. 송출 모니터를 다시 선택하세요.' }
        Stop-Output
        $script:output = New-Object Windows.Window
        $output.Title = '예배 송출'; $output.WindowStyle = 'None'; $output.ResizeMode = 'NoResize'; $output.Background = [Windows.Media.Brushes]::Black; $output.Topmost = $true
        $output.ShowInTaskbar = $false; $output.WindowStartupLocation = 'Manual'
        $image = New-Object Windows.Controls.Image; $image.Stretch = 'Uniform'; $output.Content = $image
        $output.Add_PreviewKeyDown({ param($sender,$e) Handle-Key $e })
        $output.Show()
        # Native pixel coordinates remain accurate with mixed DPI monitors.
        $handle = (New-Object Windows.Interop.WindowInteropHelper $output).Handle
        $bounds = $target.Bounds
        [void][WorshipNative]::SetWindowPos($handle, [IntPtr](-1), $bounds.X, $bounds.Y, $bounds.Width, $bounds.Height, 0x0040)
        Update-Output
        $window.Activate() | Out-Null
        $ui.Status.Text = "송출 중 · $($ui.Monitors.SelectedItem)"
    } catch { Show-Error $_ }
})
$ui.Stop.Add_Click({ Stop-Output })
$ui.Black.Add_Click({ $script:black = !$script:black; Update-Output -PreviewOnly; Render-LiveOutput })
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class WorshipNative {
 [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
}
'@
Refresh-Monitors
Rebuild-Tabs
$window.Add_Closed({ Stop-Output; if (Test-Path -LiteralPath $script:cache) { Remove-Item -LiteralPath $script:cache -Recurse -Force -ErrorAction SilentlyContinue } })
[void]$window.ShowDialog()
