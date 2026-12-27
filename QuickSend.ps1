$script:quickSendWindow = $null
$script:quickSendUI = @{}
$script:quickSendBusy = $false

function Get-QuickSendPanel {
    if ($script:quickSendUI.Tabs.SelectedItem) {
        return $script:quickSendUI[$script:quickSendUI.Tabs.SelectedItem.Tag]
    }
}

function Update-QuickSendReady {
    if (!$script:quickSendUI.Send) { return }
    $panel = Get-QuickSendPanel
    $script:quickSendUI.Send.IsEnabled = !$script:quickSendBusy -and $panel -and $panel.Entry -and ![string]::IsNullOrWhiteSpace($panel.Body.Text)
}

function Select-QuickSendResult($panel) {
    $panel.Entry = $null
    $panel.Summary.Text = ''
    $panel.Body.Clear()
    $panel.BodyField.Visibility = 'Collapsed'
    $panel.Empty.Visibility = 'Visible'
    if ($panel.Results.SelectedItem) {
        $panel.Entry = $panel.Results.SelectedItem.Tag
        $panel.Summary.Text = [string]$panel.Results.SelectedItem.Content
        $panel.Body.Text = $panel.Entry.Body
        $panel.BodyField.Visibility = 'Visible'
        $panel.Empty.Visibility = 'Collapsed'
    }
    Update-QuickSendReady
}

function Search-QuickSend($panel) {
    $panel.Results.Items.Clear()
    $panel.Results.Visibility = 'Collapsed'
    Select-QuickSendResult $panel
    try {
        if ([string]::IsNullOrWhiteSpace($panel.Query.Text)) {
            throw '검색어를 입력하세요.'
        }
        if ($script:libraryLoadError) {
            throw ('자료실 읽기 오류 · ' + $script:libraryLoadError)
        }
        $results = @(Find-LibraryItems $panel.Query.Text $panel.Kind)
        foreach ($entry in $results) {
            $item = [Windows.Controls.ListBoxItem]::new()
            $item.Tag = $entry
            $item.Content = $(if ($entry.Kind -eq '찬송가') {
                $entry.Number + '장 · ' + $entry.Title
            } else {
                Format-BulletinScriptureRange $entry.Reference
            }) + $(if ($entry.Version) { ' [' + $entry.Version + ']' })
            [void]$panel.Results.Items.Add($item)
        }
        if ($results.Count -eq 1) {
            $panel.Results.SelectedIndex = 0
            $panel.Message.Text = '본문을 확인한 뒤 송출하세요.'
        } elseif ($results.Count -gt 1) {
            $panel.Results.Visibility = 'Visible'
            $panel.Message.Text = "검색 $($results.Count)건 · 목록에서 자료를 선택하세요."
        } else {
            $panel.Message.Text = '검색 결과가 없습니다. 번호·제목·성경 구절을 확인하세요.'
        }
    } catch {
        $panel.Message.Text = $_.Exception.Message
    }
}

function Send-QuickSend {
    if ($script:quickSendBusy) { return }
    $panel = Get-QuickSendPanel
    if (!$panel.Entry -or [string]::IsNullOrWhiteSpace($panel.Body.Text)) { return }
    $entry = [pscustomobject]@{
        Id = $panel.Entry.Id
        Kind = $panel.Kind
        Title = $panel.Entry.Title
        Number = $panel.Entry.Number
        Reference = $panel.Entry.Reference
        Version = $panel.Entry.Version
        Keywords = $panel.Entry.Keywords
        Body = $panel.Body.Text.Trim()
    }
    $progress = $null
    $sent = $false
    $previousBlack = $script:black
    $script:quickSendBusy = $true
    $script:quickSendWindow.IsEnabled = $false
    Update-QuickSendReady
    try {
        Test-LibraryEntry $entry
        if (!('WorshipGenerationProgress' -as [type])) {
            Add-Type -Path (Join-Path $PSScriptRoot 'GenerationProgress.cs') -ReferencedAssemblies @('System', 'WindowsBase', 'PresentationCore', 'PresentationFramework', 'System.Xaml')
        }
        $card = $script:quickSendWindow
        $handle = [Windows.Interop.WindowInteropHelper]::new($card).Handle
        $progress = [WorshipGenerationProgress]::new(
            $handle,
            ($card.Left + ($card.ActualWidth - 380) / 2),
            ($card.Top + ($card.ActualHeight - 170) / 2),
            '송출 준비 중…',
            '템플릿으로 슬라이드를 만들고 있습니다.'
        )
        Open-LibraryEntry $entry
        $script:black = $false
        if ($script:output -and $script:output.IsVisible) {
            Update-Output
        } else {
            $ui.Show.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
        }
        if (!$script:output -or !$script:output.IsVisible) {
            throw '송출 창을 열지 못했습니다. 메인 화면의 송출 모니터를 확인하세요.'
        }
        $ui.Status.Text = '빠른송출 · ' + $entry.Title + ' · 방향키로 페이지 이동'
        $sent = $true
    } catch {
        $script:black = $previousBlack
        Render-LiveOutput
        $panel.Message.Text = $_.Exception.Message
    } finally {
        try {
            if ($progress) { $progress.Dispose() }
        } finally {
            $script:quickSendBusy = $false
            $script:quickSendWindow.IsEnabled = $true
            Update-QuickSendReady
        }
    }
    if ($sent) {
        $script:quickSendWindow.Close()
        [void]$window.Activate()
    }
}

function Show-QuickSend {
    if ($script:quickSendWindow) {
        [void]$script:quickSendWindow.Activate()
        [void](Get-QuickSendPanel).Query.Focus()
        return
    }
    $form = @'
<Grid Margin="0,16,0,0">
 <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
 <TextBlock Text="__LABEL__" FontWeight="SemiBold" Margin="0,0,0,8"/>
 <Grid Grid.Row="1">
  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
  <TextBox x:Name="__P__Query" ToolTip="__EXAMPLE__" FontSize="16" Padding="12,10" Margin="0,0,8,0"/>
  <Button x:Name="__P__Search" Grid.Column="1" Content="검색" Margin="0" Padding="20,9"/>
 </Grid>
 <TextBlock x:Name="__P__Message" Grid.Row="2" Text="__EXAMPLE__" Foreground="{DynamicResource SecondaryText}" FontSize="12" TextWrapping="Wrap" Margin="0,10,0,12"/>
 <ListBox x:Name="__P__Results" Grid.Row="3" MaxHeight="150" Visibility="Collapsed" Margin="0,0,0,12"/>
 <TextBlock x:Name="__P__Empty" Grid.Row="4" Text="검색한 자료의 본문이 여기에 표시됩니다." Foreground="{DynamicResource MutedText}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
 <Grid x:Name="__P__BodyField" Grid.Row="4" Visibility="Collapsed">
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
  <TextBlock x:Name="__P__Summary" FontSize="16" FontWeight="SemiBold" Foreground="{DynamicResource Selection}" TextWrapping="Wrap" Margin="0,0,0,8"/>
  <TextBlock Grid.Row="1" Text="__BODY__ · // 를 한 줄에 입력하면 다음 페이지" FontSize="12" Foreground="{DynamicResource SecondaryText}" Margin="0,0,0,8"/>
  <TextBox x:Name="__P__Body" Grid.Row="2" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" FontSize="15" Margin="0"/>
 </Grid>
</Grid>
'@
    $hymnForm = $form.Replace('__P__', 'Hymn').Replace('__LABEL__', '찬송가 번호 또는 제목').Replace('__EXAMPLE__', '예) 40, 40장, 곡 제목 · Enter로 검색').Replace('__BODY__', '찬송가 가사')
    $scriptureForm = $form.Replace('__P__', 'Scripture').Replace('__LABEL__', '성경 구절 또는 키워드').Replace('__EXAMPLE__', '예) 히브리서 10:19~20, 벧전 3:16~22 · Enter로 검색').Replace('__BODY__', '말씀 본문')
    [xml]$markup = (@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="빠른송출" Width="720" Height="700" MinWidth="600" MinHeight="520" WindowStartupLocation="CenterOwner" ShowInTaskbar="False" Background="{DynamicResource AppBackground}" Foreground="{DynamicResource PrimaryText}">
 <Window.Resources>
  <Style TargetType="TabItem">
   <Setter Property="Foreground" Value="{DynamicResource SecondaryText}"/><Setter Property="Background" Value="{DynamicResource SecondaryBackground}"/><Setter Property="Padding" Value="24,11"/><Setter Property="FontSize" Value="16"/><Setter Property="FontWeight" Value="SemiBold"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabItem"><Border x:Name="Surface" Background="{TemplateBinding Background}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="1" CornerRadius="8" Padding="{TemplateBinding Padding}" Margin="0,0,8,0"><ContentPresenter ContentSource="Header"/></Border><ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Surface" Property="Background" Value="{DynamicResource Accent}"/><Setter TargetName="Surface" Property="BorderBrush" Value="{DynamicResource Selection}"/><Setter Property="Foreground" Value="White"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Surface" Property="BorderBrush" Value="White"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
 </Window.Resources>
 <Grid Margin="24">
  <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <TabControl x:Name="KindTabs" Background="Transparent" BorderThickness="0" Padding="0">
   <TabControl.Template><ControlTemplate TargetType="TabControl"><Grid><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions><TabPanel IsItemsHost="True"/><ContentPresenter x:Name="PART_SelectedContentHost" Grid.Row="1" ContentSource="SelectedContent"/></Grid></ControlTemplate></TabControl.Template>
   <TabItem Header="찬송가" Tag="Hymn">__HYMN__</TabItem>
   <TabItem Header="말씀봉독" Tag="Scripture">__SCRIPTURE__</TabItem>
  </TabControl>
  <Grid Grid.Row="1" Margin="0,18,0,0">
   <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
   <TextBlock Text="Enter 검색 · Ctrl+Enter 송출" FontSize="12" Foreground="{DynamicResource MutedText}" VerticalAlignment="Center"/>
   <Button x:Name="CloseCard" Grid.Column="1" Content="닫기"/>
   <Button x:Name="SendNow" Grid.Column="2" Content="▶ 송출" Style="{DynamicResource PrimaryButton}" IsEnabled="False" Padding="24,10" Margin="0"/>
  </Grid>
 </Grid>
</Window>
'@).Replace('__HYMN__', $hymnForm).Replace('__SCRIPTURE__', $scriptureForm)
    $script:quickSendWindow = [Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($markup))
    $script:quickSendWindow.Owner = $window
    $script:quickSendWindow.Height = [Math]::Min(700, [Windows.SystemParameters]::WorkArea.Height - 32)
    $script:quickSendUI = @{
        Tabs = $script:quickSendWindow.FindName('KindTabs')
        Send = $script:quickSendWindow.FindName('SendNow')
    }
    foreach ($prefix in @('Hymn', 'Scripture')) {
        $panel = @{ Kind = $(if ($prefix -eq 'Hymn') { '찬송가' } else { '성경말씀' }); Entry = $null }
        foreach ($name in @('Query','Search','Message','Results','Empty','BodyField','Summary','Body')) {
            $panel[$name] = $script:quickSendWindow.FindName($prefix + $name)
        }
        $script:quickSendUI[$prefix] = $panel
        $panel.Search.Tag = $prefix
        $panel.Query.Tag = $prefix
        $panel.Results.Tag = $prefix
        $panel.Search.Add_Click({ param($sender,$e) Search-QuickSend $script:quickSendUI[$sender.Tag] })
        $panel.Query.Add_KeyDown({
            param($sender,$e)
            if ($e.Key -eq 'Return') {
                $e.Handled = $true
                Search-QuickSend $script:quickSendUI[$sender.Tag]
            }
        })
        $panel.Query.Add_TextChanged({
            param($sender,$e)
            $currentPanel = $script:quickSendUI[$sender.Tag]
            $currentPanel.Results.Items.Clear()
            $currentPanel.Results.Visibility = 'Collapsed'
            Select-QuickSendResult $currentPanel
            $currentPanel.Message.Text = 'Enter 또는 검색 버튼을 눌러 검색하세요.'
        })
        $panel.Results.Add_SelectionChanged({ param($sender,$e) Select-QuickSendResult $script:quickSendUI[$sender.Tag] })
        $panel.Body.Add_TextChanged({ Update-QuickSendReady })
    }
    $script:quickSendUI.Tabs.SelectedIndex = 0
    $script:quickSendUI.Tabs.Add_SelectionChanged({
        param($sender,$e)
        if ($e.OriginalSource -eq $script:quickSendUI.Tabs) {
            Update-QuickSendReady
            [void](Get-QuickSendPanel).Query.Focus()
        }
    })
    $script:quickSendUI.Send.Add_Click({ Send-QuickSend })
    $script:quickSendWindow.FindName('CloseCard').Add_Click({ $script:quickSendWindow.Close() })
    $script:quickSendWindow.Add_ContentRendered({ [void](Get-QuickSendPanel).Query.Focus() })
    $script:quickSendWindow.Add_PreviewKeyDown({
        param($sender,$e)
        if ($e.Key -eq 'Escape') {
            $e.Handled = $true
            $script:quickSendWindow.Close()
        } elseif ($e.Key -eq 'Return' -and ([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Control)) {
            $e.Handled = $true
            if ($script:quickSendUI.Send.IsEnabled) { Send-QuickSend }
        }
    })
    $script:quickSendWindow.Add_Closing({ param($sender,$e) if ($script:quickSendBusy) { $e.Cancel = $true } })
    $script:quickSendWindow.Add_Closed({ $script:quickSendWindow = $null; $script:quickSendUI = @{} })
    $script:quickSendWindow.Show()
}
