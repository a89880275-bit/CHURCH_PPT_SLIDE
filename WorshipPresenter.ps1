$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms
. (Join-Path $PSScriptRoot 'WorshipTheme.ps1')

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
$script:standbyVideo = $null
$script:videoPlayer = $null
$script:videoPlaying = $false
$script:previewScale = 1.3
$script:cache = Join-Path $env:TEMP ('WorshipPresenter-' + [guid]::NewGuid())
[void][IO.Directory]::CreateDirectory($script:cache)

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="주내교회 예배슬라이드" WindowState="Maximized" Width="1280" Height="840" MinWidth="980" MinHeight="650" Background="{DynamicResource AppBackground}" Foreground="{DynamicResource PrimaryText}" WindowStartupLocation="CenterScreen">
 <Window.Resources>
  <Style x:Key="OutputIcon" TargetType="Button" BasedOn="{StaticResource CompactButton}">
   <Setter Property="Width" Value="44"/><Setter Property="Height" Value="42"/><Setter Property="Padding" Value="9"/><Setter Property="Margin" Value="0"/><Setter Property="HorizontalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="ToolButton" TargetType="Button" BasedOn="{StaticResource OutputIcon}">
   <Setter Property="Width" Value="52"/><Setter Property="Height" Value="48"/><Setter Property="Padding" Value="10"/>
  </Style>
  <Style x:Key="ToolCaption" TargetType="TextBlock">
   <Setter Property="FontSize" Value="11"/><Setter Property="Foreground" Value="{DynamicResource SecondaryText}"/>
   <Setter Property="TextAlignment" Value="Center"/><Setter Property="Margin" Value="0,4,0,0"/>
   <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Height" Value="18"/>
  </Style>
 </Window.Resources>
 <Grid Margin="16,10,16,10">
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <Border Background="{DynamicResource HeaderBackground}" CornerRadius="12" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="0,0,0,1" Padding="12,8">
   <Grid x:Name="Header">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <StackPanel x:Name="BrandPanel" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,16,0">
     <Image x:Name="ChurchLogo" Width="52" Height="40" Margin="0,0,10,0" Stretch="Uniform" RenderOptions.BitmapScalingMode="HighQuality" ToolTip="주내교회 CI"/>
     <StackPanel VerticalAlignment="Center">
      <TextBlock Text="JUNAE CHURCH" Foreground="{DynamicResource Selection}" FontSize="11" FontWeight="SemiBold"/>
      <TextBlock Text="주내교회 예배슬라이드" FontSize="20" FontWeight="Bold" Margin="0,2,0,0"/>
     </StackPanel>
    </StackPanel>
    <Viewbox x:Name="ToolbarView" Grid.Column="1" Stretch="Uniform" StretchDirection="DownOnly" HorizontalAlignment="Stretch" VerticalAlignment="Center" Margin="0,0,12,0"><UniformGrid x:Name="MainToolbar" Columns="9" Rows="1" Width="720">
      <StackPanel>
       <Button x:Name="Open" Style="{StaticResource ToolButton}" ToolTip="PPT 불러오기" AutomationProperties.Name="PPT 불러오기" Background="{DynamicResource Accent}" Tag="primary">
        <Viewbox Width="26" Height="26"><Path Data="M 2,5 L 9,5 11,8 22,8 22,20 2,20 Z M 2,8 L 11,8" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="PPT 불러오기"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="OpenImages" Style="{StaticResource ToolButton}" ToolTip="이미지 조회" AutomationProperties.Name="이미지 조회">
        <Viewbox Width="26" Height="26"><Path Data="M 3,3 L 21,3 21,21 3,21 Z M 3,17 L 9,11 14,16 17,13 21,17 M 14,7 L 16,7" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="이미지 조회"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="OpenVideos" Style="{StaticResource ToolButton}" ToolTip="동영상 조회" AutomationProperties.Name="동영상 조회">
        <Viewbox Width="26" Height="26"><Path Data="M 3,3 L 21,3 21,21 3,21 Z M 10,8 L 17,12 10,16 Z" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="동영상 조회"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="QuickSend" Style="{StaticResource ToolButton}" ToolTip="빠른송출 · 찬송가·말씀봉독 검색 후 송출" AutomationProperties.Name="빠른송출 · 찬송가·말씀봉독 검색 후 송출" Background="{DynamicResource Accent}" Tag="primary">
        <Viewbox Width="26" Height="26"><Path Data="M 13,1 L 4,13 11,13 9,23 20,9 13,9 Z" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="빠른송출"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="Bulletin" Style="{StaticResource ToolButton}" ToolTip="PPT 생성" AutomationProperties.Name="PPT 생성">
        <Viewbox Width="26" Height="26"><Path Data="M 3,2 L 15,2 20,7 20,13 M 3,2 L 3,22 12,22 M 15,2 L 15,7 20,7 M 13,18 L 23,18 M 18,13 L 18,23" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="PPT 생성"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="Library" Style="{StaticResource ToolButton}" ToolTip="자료실 / 검색" AutomationProperties.Name="자료실 / 검색">
        <Viewbox Width="26" Height="26"><Path Data="M 2,4 L 9,4 12,7 15,4 22,4 22,14 M 2,4 L 2,19 9,19 12,22 M 12,7 L 12,13 M 19,13 A 4,4 0 1 0 19,21 A 4,4 0 1 0 19,13 M 22,20 L 25,24" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="자료실 / 검색"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="ReloadOne" Style="{StaticResource ToolButton}" ToolTip="현재새로고침" AutomationProperties.Name="현재새로고침">
        <Viewbox Width="26" Height="26"><Path Data="M 4,2 L 14,2 20,8 20,22 4,22 Z M 14,2 L 14,8 20,8 M 15,13 A 4,4 0 1 0 16,18 M 15,10 L 15,14 11,14" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="현재새로고침"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="ReloadRange" Style="{StaticResource ToolButton}" ToolTip="일부새로고침" AutomationProperties.Name="일부새로고침">
        <Viewbox Width="26" Height="26"><Path Data="M 2,6 L 2,23 16,23 M 6,2 L 17,2 22,7 22,19 6,19 Z M 17,2 L 17,7 22,7 M 17,10 A 4,4 0 1 0 18,15 M 17,8 L 17,11 14,11" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="일부새로고침"/>
      </StackPanel>
      <StackPanel>
       <Button x:Name="ReloadAll" Style="{StaticResource ToolButton}" ToolTip="전체새로고침" AutomationProperties.Name="전체새로고침">
        <Viewbox Width="26" Height="26"><Path Data="M 20,7 A 9,9 0 0 0 4,6 M 4,1 L 4,7 10,7 M 4,17 A 9,9 0 0 0 20,18 M 20,23 L 20,17 14,17" Stroke="White" StrokeThickness="1.7" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Fill="Transparent"/></Viewbox>
       </Button>
       <TextBlock Style="{StaticResource ToolCaption}" Text="전체새로고침"/>
      </StackPanel>
     </UniformGrid></Viewbox>
    <Grid x:Name="OutputControls" Grid.Column="2" Width="460" VerticalAlignment="Center">
     <Grid.ColumnDefinitions><ColumnDefinition Width="152"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
     <StackPanel Margin="0,0,12,0" VerticalAlignment="Center">
      <Border Background="Black" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="1" CornerRadius="6" Width="140" Height="79" ClipToBounds="True" ToolTip="선택한 슬라이드 미리보기">
       <Image x:Name="Preview" Stretch="Uniform"/>
      </Border>
      <TextBlock x:Name="CurrentLabel" Text="선택된 슬라이드 없음" FontSize="11" Foreground="{DynamicResource SecondaryText}" TextTrimming="CharacterEllipsis" HorizontalAlignment="Center" Margin="0,4,0,0"/>
     </StackPanel>
     <Grid Grid.Column="1">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <Grid Margin="0,0,0,6">
       <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="124"/></Grid.ColumnDefinitions>
       <TextBlock x:Name="OutputState" Text="● 송출 종료입니다." FontSize="12" Foreground="{DynamicResource SecondaryText}" FontWeight="SemiBold" VerticalAlignment="Center" TextWrapping="Wrap" Margin="0,0,8,0"/>
       <ComboBox x:Name="Monitors" Grid.Column="1" ToolTip="송출 모니터 선택" AutomationProperties.Name="송출 모니터 선택" Margin="0" MinHeight="30" Padding="6,4" FontSize="11"/>
      </Grid>
      <UniformGrid Grid.Row="1" Columns="6" Rows="1">
       <StackPanel>
        <Button x:Name="Show" Style="{StaticResource OutputIcon}" Background="{DynamicResource Accent}" Tag="primary" ToolTip="전체화면 송출" AutomationProperties.Name="전체화면 송출"><Viewbox Width="22" Height="22"><Path Data="M 2,8 L 2,2 8,2 M 16,2 L 22,2 22,8 M 22,16 L 22,22 16,22 M 8,22 L 2,22 2,16 M 2,2 L 9,9 M 22,2 L 15,9 M 22,22 L 15,15 M 2,22 L 9,15" Stroke="White" StrokeThickness="1.8"/></Viewbox></Button>
        <TextBlock Text="송출" FontSize="10" HorizontalAlignment="Center" Margin="0,3,0,0"/>
       </StackPanel>
       <StackPanel>
        <Button x:Name="Stop" Style="{StaticResource OutputIcon}" Background="#4B303D" ToolTip="송출 종료 · Esc" AutomationProperties.Name="송출 종료"><Rectangle Width="15" Height="15" Fill="White" RadiusX="1" RadiusY="1"/></Button>
        <TextBlock Text="종료" FontSize="10" HorizontalAlignment="Center" Margin="0,3,0,0"/>
       </StackPanel>
       <StackPanel>
        <Button x:Name="Black" Style="{StaticResource OutputIcon}" Background="{DynamicResource AppBackground}" ToolTip="검은 화면 전환 · B" AutomationProperties.Name="검은 화면"><Rectangle Width="19" Height="13" Fill="Black" Stroke="White" StrokeThickness="1.5"/></Button>
        <TextBlock Text="검은 화면" FontSize="10" HorizontalAlignment="Center" Margin="0,3,0,0"/>
       </StackPanel>
       <StackPanel>
        <Button x:Name="PlayVideo" Style="{StaticResource OutputIcon}" ToolTip="동영상 재생" AutomationProperties.Name="동영상 재생"><Path Data="M 1,0 L 1,18 15,9 Z" Width="15" Height="18" Stroke="White" StrokeThickness="1.5" Fill="Transparent"/></Button>
        <TextBlock Text="재생" FontSize="10" HorizontalAlignment="Center" Margin="0,3,0,0"/>
       </StackPanel>
       <StackPanel>
        <Button x:Name="PauseVideo" Style="{StaticResource OutputIcon}" ToolTip="동영상 일시정지" AutomationProperties.Name="동영상 일시정지"><Path Data="M 3,0 L 3,17 M 12,0 L 12,17" Width="15" Height="17" Stroke="White" StrokeThickness="3"/></Button>
        <TextBlock Text="일시정지" FontSize="10" HorizontalAlignment="Center" Margin="0,3,0,0"/>
       </StackPanel>
       <StackPanel>
        <Button x:Name="RestartVideo" Style="{StaticResource OutputIcon}" Margin="0" ToolTip="동영상 처음부터" AutomationProperties.Name="동영상 처음부터"><Viewbox Width="22" Height="22"><Path Data="M 20,7 A 9,9 0 1 0 21,16 M 20,1 L 20,8 13,8" Stroke="White" StrokeThickness="1.8" StrokeLineJoin="Round"/></Viewbox></Button>
        <TextBlock Text="처음부터" FontSize="10" HorizontalAlignment="Center" Margin="0,3,0,0"/>
       </StackPanel>
      </UniformGrid>
     </Grid>
    </Grid>
   </Grid>
  </Border>
  <Border x:Name="SlidesPanel" Grid.Row="1" Style="{DynamicResource Card}" Padding="12" Margin="0,10,0,0">
   <Grid><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
     <ListBox x:Name="Tabs" BorderThickness="0" Padding="0" Background="Transparent" ScrollViewer.HorizontalScrollBarVisibility="Auto" ScrollViewer.VerticalScrollBarVisibility="Disabled" MinHeight="4" Margin="0,0,0,12">
      <ListBox.ItemsPanel><ItemsPanelTemplate><StackPanel Orientation="Horizontal"/></ItemsPanelTemplate></ListBox.ItemsPanel>
      <ListBox.ItemContainerStyle><Style TargetType="ListBoxItem" BasedOn="{StaticResource {x:Type ListBoxItem}}"><Setter Property="Padding" Value="12,8"/><Setter Property="Margin" Value="0,0,6,0"/><Setter Property="Background" Value="{DynamicResource SecondaryBackground}"/></Style></ListBox.ItemContainerStyle>
     </ListBox>
     <Grid Grid.Row="1" Margin="0,0,0,14">
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <StackPanel Orientation="Horizontal" VerticalAlignment="Center"><Button x:Name="RenameTab" Style="{DynamicResource CompactButton}" Content="탭 이름 변경"/><Button x:Name="TabLeft" Style="{DynamicResource CompactButton}" Content="← 탭 이동"/><Button x:Name="TabRight" Style="{DynamicResource CompactButton}" Content="탭 이동 →"/><Button x:Name="DeleteTab" Style="{DynamicResource CompactButton}" Content="탭 삭제" ToolTip="선택한 탭만 닫습니다. 원본 파일과 현재 송출 화면은 유지됩니다." Margin="0"/></StackPanel>
      <Border x:Name="ZoomPanel" Grid.Column="1" Background="{DynamicResource SecondaryBackground}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="1" CornerRadius="8" Padding="10,3" Margin="12,0,0,0" MaxWidth="520" HorizontalAlignment="Right">
       <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBlock Text="미리보기 배율" FontSize="12" VerticalAlignment="Center" Margin="0,0,8,0" Foreground="{DynamicResource SecondaryText}"/>
        <Slider x:Name="PreviewZoom" Grid.Column="1" Minimum="50" Maximum="200" Value="130" TickFrequency="10" SmallChange="10" LargeChange="25" IsSnapToTickEnabled="True" MinWidth="24" VerticalAlignment="Center" ToolTip="미리보기 크기 50%~200%"/>
        <TextBlock x:Name="ZoomLabel" Grid.Column="2" Text="130%" FontSize="12" Width="38" Margin="8,0,0,0" VerticalAlignment="Center" Foreground="{DynamicResource Selection}"/>
        <Button x:Name="ResetZoom" Grid.Column="3" Style="{DynamicResource CompactButton}" Content="130%" ToolTip="기본 크기로 복원" Padding="7,3" MinHeight="26" Margin="0"/>
       </Grid>
      </Border>
     </Grid>
     <DockPanel Grid.Row="2" Margin="0,0,0,10"><TextBlock Text="슬라이드" Style="{DynamicResource SectionTitle}"/><TextBlock x:Name="Count" Text="슬라이드 0장 · 클릭 또는 방향키로 선택 / 송출" Style="{DynamicResource Caption}" HorizontalAlignment="Right" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" Margin="12,0,0,0"/></DockPanel>
     <ListBox x:Name="Slides" Style="{DynamicResource SlideList}" Grid.Row="3" Background="{DynamicResource HeaderBackground}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="1" Padding="4" ScrollViewer.HorizontalScrollBarVisibility="Disabled" ScrollViewer.VerticalScrollBarVisibility="Auto" SelectionMode="Single">
      <ListBox.ItemsPanel><ItemsPanelTemplate><WrapPanel/></ItemsPanelTemplate></ListBox.ItemsPanel>
      <ListBox.ItemContainerStyle><Style TargetType="ListBoxItem" BasedOn="{StaticResource {x:Type ListBoxItem}}"><Setter Property="Padding" Value="6"/><Setter Property="Margin" Value="5"/><Setter Property="Background" Value="{DynamicResource PanelBackground}"/></Style></ListBox.ItemContainerStyle>
     </ListBox>
   </Grid>
  </Border>
  <Border Grid.Row="2" Background="{DynamicResource HeaderBackground}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="1" CornerRadius="8" Padding="10,6" Margin="0,8,0,0">
   <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="150"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <TextBlock x:Name="Status" Text="준비됨 · PowerPoint 정지 이미지 송출" FontSize="11" Foreground="{DynamicResource SecondaryText}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
    <TextBlock x:Name="FileLabel" Grid.Column="1" Text="파일을 불러와 주세요" FontSize="11" Foreground="{DynamicResource MutedText}" TextTrimming="CharacterEllipsis" Margin="10,0" VerticalAlignment="Center"/>
    <TextBlock Grid.Column="2" Text="← → 이동   B 검은 화면   Esc 송출 종료" FontSize="11" Foreground="{DynamicResource MutedText}" VerticalAlignment="Center"/>
   </Grid>
  </Border>
 </Grid>
</Window>

'@
$script:window = [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader $xaml))
$window.FindName('ChurchLogo').Source = [Windows.Media.Imaging.BitmapImage]::new([uri](Join-Path $PSScriptRoot 'assets\church-ci-dark.png'))
$script:ui = @{}
foreach ($name in 'Open','OpenImages','OpenVideos','QuickSend','Library','Bulletin','PlayVideo','PauseVideo','RestartVideo','ReloadOne','ReloadRange','ReloadAll','FileLabel','Count','Slides','Preview','CurrentLabel','OutputState','Monitors','Show','Stop','Black','Status','Tabs','RenameTab','TabLeft','TabRight','DeleteTab','PreviewZoom','ZoomLabel','ResetZoom') { $ui[$name] = $window.FindName($name) }

function Set-PreviewZoom([double]$percent) {
    $script:previewScale = [Math]::Max(50, [Math]::Min(200, $percent)) / 100.0
    $ui.ZoomLabel.Text = ('{0:0}%' -f ($script:previewScale * 100))
    foreach ($panel in $ui.Slides.Items) {
        $panel.Width = 212 * $script:previewScale
        $panel.Children[0].Width = 212 * $script:previewScale
        $panel.Children[0].Height = 120 * $script:previewScale
    }
}
# Keep the title and tools together, and use the full header width.
$window.FindName('Header').Add_SizeChanged({
    $header=$window.FindName('Header')
    $brand=$window.FindName('BrandPanel')
    $toolbar=$window.FindName('ToolbarView')
    $buttons=$window.FindName('MainToolbar')
    $outputControls=$window.FindName('OutputControls')
    $fitsOneBand=$header.ActualWidth -ge ($brand.DesiredSize.Width+720+472)
    if($fitsOneBand){
        $header.ColumnDefinitions[2].Width=[Windows.GridLength]::Auto
        [Windows.Controls.Grid]::SetRow($outputControls,0)
        [Windows.Controls.Grid]::SetColumn($outputControls,2)
        [Windows.Controls.Grid]::SetColumnSpan($outputControls,1)
        $outputControls.Width=460
        $outputControls.Margin=[Windows.Thickness]::new(0)
        $available=$header.ActualWidth-$brand.DesiredSize.Width-472
    }else{
        $header.ColumnDefinitions[2].Width=[Windows.GridLength]::new(0)
        [Windows.Controls.Grid]::SetRow($outputControls,1)
        [Windows.Controls.Grid]::SetColumn($outputControls,0)
        [Windows.Controls.Grid]::SetColumnSpan($outputControls,3)
        $outputControls.Width=[double]::NaN
        $outputControls.Margin=[Windows.Thickness]::new(0,6,0,0)
        $available=$header.ActualWidth-$brand.DesiredSize.Width-12
    }
    $buttons.Width=[Math]::Max(720,$available)
})
$ui.PreviewZoom.Add_ValueChanged({ Set-PreviewZoom $ui.PreviewZoom.Value })
$ui.ResetZoom.Add_Click({ $ui.PreviewZoom.Value = 130 })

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
        $ui.DeleteTab.IsEnabled = $index -ge 0
        $ui.RenameTab.IsEnabled = $index -ge 0
        $ui.TabLeft.IsEnabled = $index -gt 0
        $ui.TabRight.IsEnabled = $index -ge 0 -and $index -lt ($script:documents.Count - 1)
    } finally { $script:changingTabs = $false }
}
function Remove-ActiveTab {
    $index=$script:documents.IndexOf($script:activeDocument)
    if($index -lt 0){return}
    $name=$script:activeDocument.Name
    Save-ActiveDocument
    $script:documents.RemoveAt($index)
    if ($script:standbyVideo -and !($script:documents | Where-Object { $_.Paths -contains $script:standbyVideo.Source.LocalPath })) { Clear-StandbyVideo }
    $script:activeDocument=$null
    if($script:documents.Count){
        Select-Document $script:documents[[Math]::Min($index,$script:documents.Count-1)]
    }else{
        $script:slides=@();$script:current=-1;$script:source=$null
        $ui.Preview.Source=$null;$ui.CurrentLabel.Text='선택된 슬라이드 없음'
        $ui.FileLabel.Text='파일을 불러와 주세요';$ui.FileLabel.ToolTip=$null
        Rebuild-List -PreviewOnly
    }
    Rebuild-Tabs
    $ui.Status.Text="탭 삭제 · $name · 원본 파일과 현재 송출 화면은 유지됩니다"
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
    if ($script:activeDocument.Kind -eq 'Library') {
        $script:slides = @(New-LibrarySlides $script:activeDocument.Entry); Save-ActiveDocument; Rebuild-List -PreviewOnly
    }
    elseif ($script:activeDocument.Kind -eq 'Videos') { Import-Videos $script:activeDocument.Paths -Refresh }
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
    Prepare-Video $items[$current].VideoPath
    $ui.Status.Text = '동영상 목록 준비 완료 · 항목 선택 후 전체화면 송출'
}
function Clear-StandbyVideo {
    $old = $script:standbyVideo
    $script:standbyVideo = $null
    if ($old) { $old.Close() }
}
function New-VideoElement {
    $media = New-Object Windows.Controls.MediaElement
    $media.LoadedBehavior = 'Manual'
    $media.UnloadedBehavior = 'Manual'
    $media.Stretch = 'Uniform'
    $media.Volume = 1
    $media.IsMuted = $true
    $media.ScrubbingEnabled = $true
    $media.Add_MediaOpened({
        param($sender,$e)
        if ($sender -eq $script:videoPlayer) { $ui.Status.Text = '동영상 송출 중 · 소리는 Windows 출력 장치로 재생됩니다' }
    })
    $media.Add_MediaEnded({
        param($sender,$e)
        $sender.Tag = 'Ended'
        if ($sender -ne $script:videoPlayer) { return }
        $script:videoPlaying = $false
        $sender.Pause()
        $ui.Status.Text = '동영상 재생 완료 · 처음부터 버튼으로 다시 재생'
    })
    $media.Add_MediaFailed({
        param($sender,$e)
        if ($sender -eq $script:standbyVideo) { Clear-StandbyVideo; return }
        if ($sender -ne $script:videoPlayer) { return }
        $sender.Tag = 'Failed'
        $script:videoPlaying = $false
        $ui.Status.Text = "동영상 재생 실패 · 파일 또는 Windows 코덱을 확인하세요: $($e.ErrorException.Message)"
    })
    return $media
}
function Prepare-Video([string]$path) {
    if (!$path -or ($script:videoPlayer -and $script:liveVideo -eq $path)) { return }
    if ($script:standbyVideo -and $script:standbyVideo.Source.LocalPath -eq $path) { return }
    Clear-StandbyVideo
    try {
        $script:standbyVideo = New-VideoElement
        $script:standbyVideo.Source = [uri]$path
        $script:standbyVideo.Pause()
    } catch { Clear-StandbyVideo }
}
function Suspend-LiveVideo {
    $media = $script:videoPlayer
    if (!$media) { return }
    $media.IsMuted = $true
    $media.Pause()
    if ($media.Tag -or !($script:documents | Where-Object { $_.Paths -contains $script:liveVideo })) {
        Close-VideoPlayer
        return
    }
    Clear-StandbyVideo
    $script:standbyVideo = $media
    $script:videoPlayer = $null
    $script:videoPlaying = $false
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
        'Restart' { $script:videoPlayer.Tag = $null; $script:videoPlayer.Position = [TimeSpan]::Zero; $script:videoPlaying = $true }
    }
    Render-LiveOutput
}
function Update-OutputState {
    if (!$script:output -or !$script:output.IsVisible) {
        $ui.OutputState.Text = '● 송출 종료입니다.'
        $ui.OutputState.Foreground = $window.FindResource('SecondaryText')
    } elseif ($script:black) {
        $ui.OutputState.Text = '● 검은 화면 적용 중입니다.'
        $ui.OutputState.Foreground = [Windows.Media.Brushes]::Khaki
    } else {
        $ui.OutputState.Text = '● 송출 중입니다.'
        $ui.OutputState.Foreground = $window.FindResource('Selection')
    }
}
function Render-LiveOutput {
    Update-OutputState
    if (!$script:output) { return }
    if ($script:liveVideo) {
        if (!$script:videoPlayer) {
            if ($script:standbyVideo -and $script:standbyVideo.Source.LocalPath -eq $script:liveVideo) {
                $script:videoPlayer = $script:standbyVideo
                $script:standbyVideo = $null
                $ui.Status.Text = '동영상 송출 중 · 소리는 Windows 출력 장치로 재생됩니다'
            } else {
                $script:videoPlayer = New-VideoElement
                $script:videoPlayer.Source = [uri]$script:liveVideo
            }
            $script:output.Content = $script:videoPlayer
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
        if ($script:liveVideo -ne $videoPath) {
            if ($videoPath) { Close-VideoPlayer } else { Suspend-LiveVideo }
        }
        if (!$script:output -and $videoPath) { Prepare-Video $videoPath }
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
    $app = $null; $deck = $null; $loadingProgress = $null
    $wasEnabled = $window.IsEnabled
    $window.Cursor = [Windows.Input.Cursors]::Wait
    $ui.Status.Text = 'PowerPoint에서 슬라이드를 불러오는 중…'
    try {
        if (!('WorshipGenerationProgress' -as [type])) {
            Add-Type -Path (Join-Path $PSScriptRoot 'GenerationProgress.cs') -ReferencedAssemblies @('System', 'WindowsBase', 'PresentationCore', 'PresentationFramework', 'System.Xaml')
        }
        $ownerHandle = [Windows.Interop.WindowInteropHelper]::new($window).Handle
        $loadingProgress = [WorshipGenerationProgress]::new(
            $ownerHandle,
            ($window.Left + ($window.ActualWidth - 380) / 2),
            ($window.Top + ($window.ActualHeight - 170) / 2),
            'PPT 불러오는 중…',
            ('파일 여는 중 · ' + [IO.Path]::GetFileName($path))
        )
        $window.IsEnabled = $false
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
        $completed = 0
        $loadingProgress.Report("슬라이드 변환 중 · 0 / $($targets.Count)장", 0, $targets.Count)
        $pending = @{}
        $width = 1920
        $height = [int][Math]::Round($width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
        foreach ($p in $targets) {
            $file = Join-Path $folder "$p.png"
            $slide = $deck.Slides.Item($p)
            try { $slide.Export($file, 'PNG', $width, $height) } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide) }
            $pending[$p] = [pscustomobject]@{ Image = (Read-Bitmap $file) }
            $completed++
            $loadingProgress.Report("슬라이드 변환 중 · $completed / $($targets.Count)장", $completed, $targets.Count)
        }
        $loadingProgress.Report('미리보기를 준비하는 중…', 0, 0)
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
        try {
            if ($deck) {
                try { $deck.Close() } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck) }
            }
        } finally {
            try {
                # Do not Quit: PowerPoint may share an existing user session.
                if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
            } finally {
                try {
                    if ($loadingProgress) { $loadingProgress.Dispose() }
                } finally {
                    $window.IsEnabled = $wasEnabled
                    $window.Cursor = $null
                }
            }
        }
    }
}
function Stop-Output { Clear-StandbyVideo; Close-VideoPlayer; if ($script:output) { $script:output.Close(); $script:output = $null }; Update-OutputState; $ui.Status.Text = '송출 종료' }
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
$ui.DeleteTab.Add_Click({ Remove-ActiveTab })
$ui.RenameTab.Add_Click({
    if (!$script:activeDocument) { return }
    $dlg = New-Object Windows.Window
    $dlg.Title = '탭 이름 변경'; $dlg.Width = 420; $dlg.Height = 220; $dlg.Owner = $window; $dlg.WindowStartupLocation = 'CenterOwner'; $dlg.ResizeMode = 'NoResize'
    $stack = New-Object Windows.Controls.StackPanel; $stack.Margin = 20
    $label = New-Object Windows.Controls.TextBlock; $label.Text = '탭에 표시할 이름 (원본 파일 이름은 유지됩니다)'; $label.Foreground = $window.FindResource('SecondaryText')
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
    $dlg.Title = '일부 페이지 새로고침'; $dlg.Width = 420; $dlg.Height = 220; $dlg.Owner = $window; $dlg.WindowStartupLocation = 'CenterOwner'; $dlg.ResizeMode = 'NoResize'
    $stack = New-Object Windows.Controls.StackPanel; $stack.Margin = 20
    $label = New-Object Windows.Controls.TextBlock; $label.Text = '페이지 번호를 입력하세요. 예: 1,3,5-8'; $label.Foreground = $window.FindResource('SecondaryText')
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
        # Replacing the output window must not discard the prepared media.
        if ($script:output) {
            $previous = $script:output
            Suspend-LiveVideo
            $previous.Content = $null
            $script:output = $null
            $previous.Close()
        }
        $script:output = New-Object Windows.Window
        $output.Title = '예배 송출'; $output.WindowStyle = 'None'; $output.ResizeMode = 'NoResize'; $output.Background = [Windows.Media.Brushes]::Black; $output.Topmost = $true
        $output.ShowInTaskbar = $false; $output.WindowStartupLocation = 'Manual'
        $image = New-Object Windows.Controls.Image; $image.Stretch = 'Uniform'; $output.Content = $image
        $output.Add_PreviewKeyDown({ param($sender,$e) Handle-Key $e })
        $output.Add_Closed({
            param($sender,$e)
            if ($script:output -eq $sender) {
                Clear-StandbyVideo
                Close-VideoPlayer
                $script:output = $null
                Update-OutputState
            }
        })
        $output.Show()
        Update-OutputState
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
 [DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
 [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int command);
 [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
}
'@
. (Join-Path $PSScriptRoot 'WorshipLibrary.ps1')
$ui.Library.Add_Click({ Show-WorshipLibrary })
. (Join-Path $PSScriptRoot 'BulletinGenerator.ps1')
$ui.Bulletin.Add_Click({ Show-BulletinGenerator })
. (Join-Path $PSScriptRoot 'QuickSend.ps1')
$ui.QuickSend.Add_Click({ Show-QuickSend })
Refresh-Monitors
Rebuild-Tabs
$window.Add_Closed({ Stop-Output; if (Test-Path -LiteralPath $script:cache) { Remove-Item -LiteralPath $script:cache -Recurse -Force -ErrorAction SilentlyContinue } })
# Hide the launcher console after the operator window is ready.
$window.Add_ContentRendered({
    $consoleHandle=[WorshipNative]::GetConsoleWindow()
    if($consoleHandle -ne [IntPtr]::Zero){
        [void][WorshipNative]::ShowWindow($consoleHandle,0)
    }
    [void]$window.Activate()
})
[void]$window.ShowDialog()
