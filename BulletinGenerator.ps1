. (Join-Path $PSScriptRoot 'WorshipProject.ps1')
$script:bulletinWindow = $null
$script:bulletinUI = @{}
$script:bulletinServices = @()
$script:bulletinRow = $null
$script:bulletinLoading = $false
$script:bulletinSource = ''
$script:bulletinBackground = '#0000FF'

function Set-BulletinBackground($slide,[string]$color,[bool]$removeArtwork=$true,[bool]$preservePictures=$false) {
    if([string]::IsNullOrWhiteSpace($color)){return}
    if($color -notmatch '^#[0-9A-Fa-f]{6}$'){throw '배경색은 #RRGGBB 형식이어야 합니다.'}
    $r=[Convert]::ToInt32($color.Substring(1,2),16);$g=[Convert]::ToInt32($color.Substring(3,2),16);$b=[Convert]::ToInt32($color.Substring(5,2),16)
    $slide.FollowMasterBackground=0
    $slide.Background.Fill.Solid()
    $slide.Background.Fill.ForeColor.RGB=($r + 256*$g + 65536*$b)
    $slide.Background.Fill.Transparency=0
    if($removeArtwork){
        $width=$slide.Parent.PageSetup.SlideWidth;$height=$slide.Parent.PageSetup.SlideHeight
        for($i=$slide.Shapes.Count;$i -ge 1;$i--){
            $shape=$slide.Shapes.Item($i)
            try{
                $full=($shape.Left -le $width*0.025 -and $shape.Top -le $height*0.025 -and ($shape.Left+$shape.Width) -ge $width*0.975 -and ($shape.Top+$shape.Height) -ge $height*0.975)
                if($full -and $shape.Type -in @(1,11,13) -and !($preservePictures -and $shape.Type -in @(11,13)) -and !($shape.HasTextFrame -and $shape.TextFrame.HasText)){$shape.Delete()}
            }finally{[void][Runtime.InteropServices.Marshal]::ReleaseComObject($shape)}
        }
    }
}

function Update-BulletinTemplates {
    $b=$script:bulletinUI
    if(!$b.Template -or !$b.Folder){return}
    $previous=$script:bulletinLoading;$script:bulletinLoading=$true
    try {
        $title=$(if($script:bulletinRow){$script:bulletinRow.Template}else{[string]$b.Template.SelectedItem})
        $body=$(if($script:bulletinRow){$script:bulletinRow.BodyTemplate}else{[string]$b.BodyTemplate.SelectedItem})
        $files=@(if(Test-Path -LiteralPath $b.Folder.Text -PathType Container){Get-ChildItem -LiteralPath $b.Folder.Text -Filter '*.pptx' -File | Where-Object Name -NotLike '~$*' | Sort-Object Name | ForEach-Object Name})
        foreach($control in @($b.Template,$b.BodyTemplate)){
            $control.Items.Clear();foreach($file in $files){[void]$control.Items.Add($file)}
        }
        $b.Template.SelectedItem=$title;$b.BodyTemplate.SelectedItem=$body
        $b.TemplateCount.Text="템플릿 $($files.Count)개 · 선택한 폴더의 PPT 목록"
        if(!$files.Count){$b.TemplateCount.Text='템플릿 없음 · PPT 파일이 있는 폴더를 선택하세요.'}
    } finally {$script:bulletinLoading=$previous}
}
function Get-BulletinBodyTemplate([string]$kind){
    switch($kind){'성경봉독'{'성경봉독.pptx'} '찬송가'{'찬송가.pptx'} '찬양가사'{'찬양가사.pptx'} default{'찬양가사.pptx'}}
}

function Get-BulletinKey([string]$text) { return [regex]::Replace($text, '[\s＊*·ㆍ]', '') }
function Get-BulletinServices([string]$path) {
    if (!('WorshipHwpReader' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'HwpTextReader.cs') }
    $paragraphs = [WorshipHwpReader]::ReadParagraphs($path)
    return @(ConvertFrom-BulletinParagraphs $paragraphs)
}
function ConvertFrom-BulletinParagraphs([string[]]$paragraphs) {
    $starts = @()
    for ($i=0; $i -lt $paragraphs.Count; $i++) {
        if ($paragraphs[$i] -match '^(오전\s*\d{1,2}:\d{2}.*인도\s*[:：]|인도\s*[:：])') {
            # Service anchors must be followed by a liturgy label, not staff/announcements.
            $next=$i+1
            # Seasonal captions can occupy their own paragraph before the first step.
            while($next -lt $paragraphs.Count -and $paragraphs[$next] -match '^\s*[<＜〈《][^>＞〉》]*[>＞〉》]\s*$'){$next++}
            if ($next -lt $paragraphs.Count -and (Get-BulletinKey $paragraphs[$next]) -match '^(찬양|성령의임재|기원)$') { $starts += $i }
        }
    }
    if ($starts.Count -lt 3) { throw '왼쪽 2부예배와 오른쪽 1부예배·오후예배의 시작 위치를 확인하지 못했습니다. 이 주보 양식은 자동 인식되지 않습니다.' }
    $labels = @('찬양','성령의임재','예배의부름','신앙고백','감사의찬송','예배기도','성경낭독','성경봉독','봉헌','말씀선포','말씀','(결단)파송찬양','파송찬양','순종의기도','축도','새가족소개및광고','참회의기도','사죄의선언','찬송','기원','교회소식')
    $services = @(for ($s=0; $s -lt [Math]::Min(4,$starts.Count); $s++) {
        $start=$starts[$s]; $end=$(if($s+1 -lt $starts.Count){$starts[$s+1]}else{$paragraphs.Count})
        # This bulletin stores the left column first, then the right column top to bottom.
        $name = @('2부예배','1부예배','오후예배','수요예배')[$s]
        $rows = [Collections.ArrayList]::new(); $row=$null
        for ($i=$start+1; $i -lt $end; $i++) {
            $text=$paragraphs[$i]; $key=Get-BulletinKey $text
            if($text -match '^\s*[<＜〈《][^>＞〉》]*[>＞〉》]\s*$'){continue}
            if ($text -match '^(◈|한 주간 삶의 적용|설교요약 노트)') { break }
            if ($labels -contains $key) {
                $row=[pscustomobject]@{ Step=([regex]::Replace($text,'[＊*]','').Trim() -replace '\s+',' '); Text=''; Person=''; Kind='예배순서'; Template='예배순서A.pptx'; Body=''; Reference=''; Number=''; Values=[Collections.ArrayList]::new() }
                [void]$rows.Add($row)
            } elseif ($row) {
                if((Get-BulletinKey $row.Step) -eq '축도' -and $row.Values.Count -ge 1){break}
                [void]$row.Values.Add($text)
            }
        }
        $reference=''
        foreach ($r in $rows) {
            $key=Get-BulletinKey $r.Step
            $values=@($r.Values)
            if ($values.Count -gt 1) { $r.Text=($values[0..($values.Count-2)] -join ' '); $r.Person=$values[-1] }
            elseif ($values.Count) {
                if ($key -match '^(예배기도|봉헌|축도|기원|순종의기도|참회의기도|교회소식|새가족소개및광고|신앙고백)$') { $r.Person=$values[0] } else { $r.Text=$values[0] }
            }
            if ($key -match '^성경(낭독|봉독)$') { $r.Kind='성경봉독'; $r.Template='성경봉독제목.pptx'; $r.Reference=($r.Text -replace '\(.*?\)','').Trim(); $reference=$r.Reference }
            elseif ($key -match '^(말씀선포|말씀)$') { $r.Kind='설교제목'; $r.Template='설교제목.pptx'; $r.Reference=$reference }
            elseif ($key -eq '신앙고백') { $r.Kind='고정템플릿'; $r.Template='사도신경.pptx' }
            elseif ($r.Person -match '찬양대') { $r.Kind='성가대제목'; $r.Template='성가대제목.pptx' }
            elseif ($r.Text -match '(\d+)장') { $r.Kind='찬송가'; $r.Number=$Matches[1] }
            elseif ($key -match '찬양|성령의임재') { $r.Kind='찬양가사' }
            Connect-BulletinLibrary $r
        }
        Add-BulletinLyricRows $rows
        [pscustomobject]@{ Name=$name; Leader=$paragraphs[$start]; Rows=$rows }
    })
    return @($services | Sort-Object { switch($_.Name){'1부예배'{1} '2부예배'{2} '오후예배'{3} '수요예배'{4}} })
}
function Add-BulletinLyricRows($rows) {
    for($i=0;$i -lt $rows.Count;$i++){
        $row=$rows[$i];$key=Get-BulletinKey $row.Step
        if($row.RowRole){continue}
        if($key -eq '성령의임재'){
            $child=[pscustomobject]@{Step='찬송가';Text='주님의 성령 지금 이곳에';Person='';Kind='찬송가';Template='찬송가.pptx';BodyTemplate='찬송가.pptx';Body=$row.Body;Reference='';Number='';RowRole='Lyrics'}
            if(!$child.Body){Connect-BulletinLibrary $child}
            if(!$child.Body){$child.Body="주님의 성령 지금 이곳에`r`n임하소서 임하소서`r`n//`r`n할렐루야 할렐루야`r`n할렐루야 할렐루야"}
            $row|Add-Member -NotePropertyName RowRole -NotePropertyValue 'Header'
            $row.Kind='예배순서';$row.Template='예배순서A.pptx';$row.Body=''
            $rows.Insert($i+1,$child);$i++;continue
        }
        if($key -match '^성경(낭독|봉독)$'){
            $child=[pscustomobject]@{Step='성경봉독';Text=$row.Reference;Person='';Kind='성경봉독';Template='성경봉독.pptx';BodyTemplate='성경봉독.pptx';Body=$row.Body;Reference=$row.Reference;Number='';RowRole='Scripture'}
            if(!$child.Body){Connect-BulletinLibrary $child}
            $row|Add-Member -NotePropertyName RowRole -NotePropertyValue 'Header'
            $row.Kind='예배순서';$row.Template='예배순서A.pptx';$row.Body=''
            $rows.Insert($i+1,$child);$i++;continue
        }
        if($key -eq '신앙고백'){
            $creed=@'
나는 전능하신 아버지 하나님, 천지의 창조주를 믿습니다.
나는 그의 유일하신 아들, 우리 주 예수그리스도를 믿습니다.
//
그는 성령으로 잉태되어 동정녀 마리아에게서 나시고,
본디오 빌라도에게 고난을 받아 십자가에 못 박혀 죽으시고,
//
장사된 지 사흘 만에 죽은 자 가운데서 다시 살아나셨으며,
하늘에 오르시어 전능하신 아버지 하나님 우편에 앉아 계시다가,
//
거기로부터 살아 있는 자와 죽은 자를 심판하러 오십니다.
나는 성령을 믿으며, 거룩한 공교회와 성도의 교제와
//
죄를 용서받는 것과 몸의 부활과 영생을 믿습니다. 아멘.
'@
            $child=[pscustomobject]@{Step='사도신경';Text='사도신경';Person='';Kind='고정템플릿';Template='사도신경.pptx';BodyTemplate='사도신경.pptx';Body=$creed;Reference='사도신경';Number='';RowRole='FixedText';LegacyDirect=$true}
            $row|Add-Member -NotePropertyName RowRole -NotePropertyValue 'Header'
            $row.Kind='예배순서';$row.Template='예배순서C.pptx';$row.Body='';$row.Text=''
            $rows.Insert($i+1,$child);$i++;continue
        }
        if($key -notmatch '찬양|찬송'){continue}
        $kind=$(if($key -match '찬송'){'찬송가'}else{'찬양가사'})
        $title=$(if($row.Text){$row.Text}else{$row.Person})
        $hymns=@(if($kind -eq '찬송가'){[regex]::Matches($row.Text,'(?<number>\d+)장(?:\([^)]*\))?')})
        $choices=@(if($hymns.Count -gt 1){foreach($hymn in $hymns){[pscustomobject]@{Title=$hymn.Value;Number=$hymn.Groups['number'].Value;Body=''}}}else{[pscustomobject]@{Title=$title;Number=$row.Number;Body=$row.Body}})
        $row|Add-Member -NotePropertyName RowRole -NotePropertyValue 'Header'
        $row.Body=''
        foreach($choice in $choices){
            $child=[pscustomobject]@{Step=$kind;Text=$choice.Title;Person=$row.Person;Kind=$kind;Template=$kind+'.pptx';BodyTemplate=$kind+'.pptx';Body=$choice.Body;Reference='';Number=$choice.Number;RowRole='Lyrics'}
            if(!$child.Body){Connect-BulletinLibrary $child}
            $rows.Insert($i+1,$child);$i++
        }
    }
}
function Select-BulletinLibraryMatch($entries) {
    [xml]$markup=@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="검색 결과 선택" Width="700" Height="540" MinWidth="560" MinHeight="440" WindowStartupLocation="CenterOwner" Background="{DynamicResource AppBackground}" Foreground="{DynamicResource PrimaryText}">
 <Grid Margin="20">
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="140"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <TextBlock Text="검색 결과가 여러 건입니다. 적용할 자료를 선택하세요." Margin="0,0,0,12"/>
  <ListBox x:Name="Results" Grid.Row="1"/>
  <TextBox x:Name="Preview" Grid.Row="2" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" Margin="0,12,0,12"/>
  <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right">
   <Button Content="취소" IsCancel="True"/><Button x:Name="Apply" Content="선택 자료 적용" IsEnabled="False" Style="{DynamicResource PrimaryButton}"/>
  </StackPanel>
 </Grid>
</Window>
'@
    $picker=[Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($markup));$picker.Owner=$script:bulletinWindow
    $results=$picker.FindName('Results');$preview=$picker.FindName('Preview');$apply=$picker.FindName('Apply')
    foreach($entry in $entries){
        $item=[Windows.Controls.ListBoxItem]::new();$item.Tag=$entry
        $item.Content=$entry.Title+$(if($entry.Reference){' · '+$entry.Reference}else{''})+$(if($entry.Number){' · '+$entry.Number+'장'}else{''})+$(if($entry.Version){' ['+$entry.Version+']'}else{''})
        [void]$results.Items.Add($item)
    }
    $results.Add_SelectionChanged({$apply.IsEnabled=$null -ne $results.SelectedItem;if($results.SelectedItem){$preview.Text=$results.SelectedItem.Tag.Body}})
    $apply.Add_Click({if($results.SelectedItem){$picker.DialogResult=$true}})
    if($picker.ShowDialog()){return $results.SelectedItem.Tag}
}
function Connect-BulletinLibrary($row,[switch]$Choose) {
    $kind = switch ($row.Kind) { '찬송가' {'찬송가'} '찬양가사' {'찬양가사'} '성경봉독' {'성경말씀'} default {return} }
    $query = $(if ($row.Kind -eq '찬송가' -and $row.Number) {$row.Number+'장'} elseif ($row.Kind -eq '성경봉독') {$row.Reference} else {$row.Text})
    if (!$query) { return }
    $matchesFound = @(Find-LibraryItems $query $kind)
    # Never silently choose among different translations or hymn editions.
    $selected=$null
    if($matchesFound.Count -eq 1){$selected=$matchesFound[0]}
    elseif($Choose -and $matchesFound.Count -gt 1){$selected=Select-BulletinLibraryMatch $matchesFound}
    if($selected){
        $row.Body=$selected.Body
        if($Choose -and $row.Kind -eq '성경봉독'){$row.Reference=$selected.Reference}
    }
    if($Choose){$script:bulletinUI.Message.Text=$(if($selected){'자료를 연결했습니다 · '+$selected.Title}elseif($matchesFound.Count){'자료 선택을 취소했습니다. 기존 본문을 유지합니다.'}else{'검색 결과 0건입니다. 제목·번호·성경 범위를 확인하세요.'})}
}
function Save-BulletinEditor {
    if (!$script:bulletinRow -or $script:bulletinLoading) { return }
    $b=$script:bulletinUI
    foreach($field in @('Step','Text','Person','Reference','Body')) { $script:bulletinRow.$field=$b[$field].Text }
    if($b.Template.SelectedItem){$script:bulletinRow.Template=[string]$b.Template.SelectedItem}
    if($b.BodyTemplate.SelectedItem){$script:bulletinRow.BodyTemplate=[string]$b.BodyTemplate.SelectedItem}
    if($script:bulletinRow.RowRole -eq 'ManualOrder'){$script:bulletinRow.Kind='예배순서';return}
    if($script:bulletinRow.RowRole -eq 'Header' -and $script:bulletinRow.Template -match '^예배순서'){$script:bulletinRow.Kind='예배순서';return}
    if(!$script:bulletinRow.LegacyDirect -and $script:bulletinRow.RowRole -ne 'Lyrics'){
        $row=$script:bulletinRow;$template=[IO.Path]::GetFileNameWithoutExtension($row.Template)
        switch -Regex($template){
            '^설교(제목|주제|소제목)$' {$row.Kind='설교제목';break}
            '^(성가대|특별찬양)제목$' {$row.Kind='성가대제목';break}
            '^성경봉독제목$' {$row.Kind='성경봉독';break}
            '^(사도신경|주기도문|교독문)$' {$row.Kind='고정템플릿';break}
            default {
                $key=Get-BulletinKey $row.Step
                if($key -match '^성경(낭독|봉독)$'){$row.Kind='성경봉독'}
                elseif($row.Text -match '(\d+)장'){$row.Kind='찬송가';$row.Number=$Matches[1]}
                elseif($row.Body -or $key -match '찬양|성령의임재'){$row.Kind='찬양가사'}
                else{$row.Kind='예배순서'}
            }
        }
    }
}
function Update-BulletinInputEmphasis($controls,[string]$template,$row=$null,[switch]$Draft) {
    $name=[IO.Path]::GetFileNameWithoutExtension($template)
    $titleField=$(if($Draft){'TitleText'}else{'Text'})
    $active=@('Step',$titleField)
    $bodyOnly=$false
    if($name -in @('배경','프롤로그','에필로그')){
        $active=@('Step')
    }elseif($name -eq '찬송가제목' -and !$Draft -and $row -and !$row.LegacyDirect -and $row.RowRole -ne 'Lyrics'){
        $active=@('Step',$titleField,'Person')
    }elseif($name -eq '찬송가제목'){
        $active=@('Step',$titleField,'Body')
        $bodyOnly=$true
    }elseif($name -match '^(찬송가|찬양가사)' -or ($row -and $row.RowRole -eq 'Lyrics')){
        $active=@('Step','Body')
        $bodyOnly=$true
    }elseif($name -match '^성경봉독' -and $name -notmatch '제목'){
        $active=@('Step','Reference','Body')
        $bodyOnly=$true
    }elseif($name -eq '성경봉독제목'){
        $active=@('Step','Reference')
    }elseif($name -eq '설교소제목'){
        $active=@('Step','Reference')
    }elseif($name -match '^설교'){
        $active=@('Step',$titleField,'Reference')
    }elseif($name -eq '특별찬양제목'){
        $active=@('Step',$titleField)
    }elseif($name -eq '성가대제목'){
        $active=@('Step',$titleField,'Person')
    }elseif($name -match '^(사도신경|주기도문|교독문)$'){
        $active=@('Step')
        if($row -and $row.LegacyDirect -and $row.Body){$active+=@('Reference','Body')}
    }
    $hasSeparateBody=!$Draft -and $row -and $row.RowRole -ne 'Header' -and !$bodyOnly -and !$row.LegacyDirect -and $row.Kind -in @('찬송가','찬양가사','성경봉독')
    if($hasSeparateBody){
        $active+=@('Body')
        if($row.Kind -eq '성경봉독'){$active+=@('Reference')}
    }
    if($row -and $row.RowRole -eq 'Header'){$active=@($active|Where-Object{$_ -ne 'Body'})}
    # Older order rows can use the person as the displayed description.
    if($name -like '예배순서*' -and $row -and $row.Person -and !$row.Text){$active+=@('Person')}
    if(!$Draft -and !$row){$active=@()}
    foreach($field in @('Step',$titleField,'Person','Reference','Body')){
        $visible=$field -in $active
        $visibility=$(if($visible){'Visible'}else{'Collapsed'})
        $group=$controls[$field+'Field']
        if($group){$group.Visibility=$visibility}
        $input=$controls[$field]
        $label=$controls[$field+'Label']
        if($input){
            $input.Visibility=$visibility
            $input.Opacity=1.0
        }
        if($label){
            if(!$label.Tag){$label.Tag=$label.Text}
            $label.Text=[string]$label.Tag
            $label.Visibility=$visibility
            $label.Opacity=1.0
        }
    }
    if($controls.BodyTemplateField){$controls.BodyTemplateField.Visibility=$(if($hasSeparateBody){'Visible'}else{'Collapsed'})}
    if($controls.SearchPanel){$controls.SearchPanel.Visibility=$(if('Body' -in $active){'Visible'}else{'Collapsed'})}
    if($controls.Lookup){$controls.Lookup.Visibility=$(if('Body' -in $active -and $row.Kind -in @('찬송가','찬양가사','성경봉독')){'Visible'}else{'Collapsed'})}
}
function Add-BulletinTemplateRow {
    Save-BulletinEditor
    [xml]$markup=@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="템플릿으로 순서 추가" Width="720" Height="850" MinWidth="600" MinHeight="620" WindowStartupLocation="CenterOwner" Background="{DynamicResource AppBackground}" Foreground="{DynamicResource PrimaryText}">
 <Grid Margin="20">
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <TextBlock Text="템플릿을 선택하고 내용을 입력하세요" FontSize="20" FontWeight="SemiBold" Margin="0,0,0,16"/>
  <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto">
   <StackPanel Margin="0,0,8,0">
    <TextBlock Text="사용할 PPT 템플릿"/><ComboBox x:Name="Template" MaxDropDownHeight="260" IsTextSearchEnabled="True"/>
    <Border x:Name="SearchPanel" Style="{DynamicResource Card}" Margin="0,8,0,12" Padding="12">
     <StackPanel>
      <TextBlock Text="자료실에서 가사 / 말씀 검색" FontWeight="SemiBold"/>
      <Grid>
       <Grid.ColumnDefinitions><ColumnDefinition Width="110"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
       <ComboBox x:Name="SearchKind" Margin="0,0,8,8"/>
       <TextBox x:Name="SearchQuery" Grid.Column="1" Margin="0,0,8,8" ToolTip="찬송가: 40, 40장, 제목 / 성경: 히브리서 10:19~20, 창5,16, ㄷ5,16~18, 딤전5:16-18"/>
       <Button x:Name="SearchButton" Grid.Column="2" Content="검색"/>
      </Grid>
      <ListBox x:Name="SearchResults" MaxHeight="160" MinHeight="36" Visibility="Collapsed"/>
      <DockPanel Margin="0,8,0,0">
       <Button x:Name="UseResult" Content="선택 자료 적용" IsEnabled="False" DockPanel.Dock="Right" Margin="8,0,0,0"/>
       <TextBlock x:Name="SearchStatus" Text="검색어 입력 후 Enter 또는 검색을 누르세요." FontSize="12" TextWrapping="Wrap" VerticalAlignment="Center"/>
      </DockPanel>
     </StackPanel>
    </Border>
    <StackPanel x:Name="StepField">
     <TextBlock x:Name="StepLabel" Text="순서명"/><TextBox x:Name="Step"/></StackPanel>
    <StackPanel x:Name="TitleTextField">
     <TextBlock x:Name="TitleTextLabel" Text="내용 / 곡 제목"/><TextBox x:Name="TitleText"/></StackPanel>
    <StackPanel x:Name="PersonField">
     <TextBlock x:Name="PersonLabel" Text="담당자 / 성가대"/><TextBox x:Name="Person"/></StackPanel>
    <StackPanel x:Name="ReferenceField">
     <TextBlock x:Name="ReferenceLabel" Text="성경 구절 (예: 히브리서 10:19~20)"/><TextBox x:Name="Reference"/></StackPanel>
    <StackPanel x:Name="BodyField">
     <TextBlock x:Name="BodyLabel" Text="가사 / 말씀 본문 · // 를 단독 줄에 입력하면 다음 페이지" TextWrapping="Wrap"/>
    <TextBox x:Name="Body" AcceptsReturn="True" TextWrapping="Wrap" Height="170" VerticalScrollBarVisibility="Auto"/></StackPanel>
   </StackPanel>
  </ScrollViewer>
  <TextBlock x:Name="Error" Grid.Row="2" Foreground="{DynamicResource Danger}" TextWrapping="Wrap" Margin="0,10,0,8"/>
  <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right">
   <Button x:Name="Cancel" Content="취소" IsCancel="True"/>
   <Button x:Name="Commit" Content="순서 추가" Style="{DynamicResource PrimaryButton}"/>
  </StackPanel>
 </Grid>
</Window>
'@
    $dialog=[Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($markup))
    $dialog.Owner=$script:bulletinWindow
    $controls=@{};foreach($name in @('Template','Step','TitleText','Person','Reference','Body','Error','Commit','Cancel','SearchKind','SearchQuery','SearchButton','SearchResults','UseResult','SearchStatus','StepLabel','TitleTextLabel','PersonLabel','ReferenceLabel','BodyLabel','StepField','TitleTextField','PersonField','ReferenceField','BodyField','SearchPanel')){$controls[$name]=$dialog.FindName($name)}
    Read-WorshipLibrary
    foreach($kind in @('찬송가','성경말씀','찬양가사')){[void]$controls.SearchKind.Items.Add($kind)}
    $controls.SearchKind.SelectedIndex=0
    $searchAction={
        try{
            $controls.SearchResults.Items.Clear()
            $controls.SearchResults.Visibility='Collapsed'
            if(!$controls.SearchQuery.Text.Trim()){$controls.SearchStatus.Text='검색어를 입력하세요.';return}
            $results=@(Find-LibraryItems $controls.SearchQuery.Text ([string]$controls.SearchKind.SelectedItem))
            foreach($entry in $results){
                $item=[Windows.Controls.ListBoxItem]::new();$item.Tag=$entry
                $item.Content=$(if($entry.Kind -eq '찬송가'){$entry.Number+'장 · '}else{''})+$entry.Title+$(if($entry.Reference){' · '+$entry.Reference}else{''})+$(if($entry.Version){' ['+$entry.Version+']'}else{''})
                $item.ToolTip=$entry.Body
                [void]$controls.SearchResults.Items.Add($item)
            }
            $controls.SearchResults.Visibility=$(if($results.Count){'Visible'}else{'Collapsed'})
            $controls.SearchStatus.Text="검색 $($results.Count)건 · 선택 후 적용하세요."
            if($script:libraryLoadError){$controls.SearchStatus.Text='자료실 읽기 오류: '+$script:libraryLoadError}
            if($results.Count -eq 1){$controls.SearchResults.SelectedIndex=0}
        }catch{$controls.SearchStatus.Text=$_.Exception.Message}
    }
    $controls.SearchButton.Add_Click({& $searchAction})
    $controls.SearchResults.Add_SelectionChanged({$controls.UseResult.IsEnabled=$null -ne $controls.SearchResults.SelectedItem})
    $controls.SearchResults.Add_MouseDoubleClick({if($controls.SearchResults.SelectedItem){$controls.UseResult.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))}})
    $controls.SearchQuery.Add_KeyDown({param($sender,$e) if($e.Key -eq 'Return'){$e.Handled=$true;& $searchAction}})
    $controls.SearchKind.Add_SelectionChanged({$controls.SearchResults.Items.Clear();$controls.SearchResults.Visibility='Collapsed';$controls.SearchStatus.Text='검색어 입력 후 Enter 또는 검색을 누르세요.'})
    $controls.UseResult.Add_Click({
        try{
            if(!$controls.SearchResults.SelectedItem){throw '검색 결과에서 자료를 선택하세요.'}
            $entry=$controls.SearchResults.SelectedItem.Tag
            $template=switch($entry.Kind){'찬송가'{'찬송가.pptx'} '성경말씀'{'성경봉독.pptx'} default{'찬양가사.pptx'}}
            if($template -notin $files){throw "템플릿 폴더에 $template 파일이 없습니다."}
            $controls.Template.SelectedItem=$template
            $controls.TitleText.Text=$(if($entry.Kind -eq '찬송가'){$entry.Number+'장 '+$entry.Title}else{$entry.Title})
            $controls.Reference.Text=$entry.Reference
            $controls.Body.Text=$entry.Body
            $controls.Error.Text=''
            $controls.SearchStatus.Text='제목과 본문을 적용했습니다. 확인 후 순서 추가를 누르세요.'
        }catch{$controls.Error.Text=$_.Exception.Message}
    })
    $files=@(Get-ChildItem -LiteralPath $script:bulletinUI.Folder.Text -Filter '*.pptx' -File | Where-Object Name -NotLike '~$*' | Sort-Object Name | ForEach-Object Name)
    foreach($file in $files){[void]$controls.Template.Items.Add($file)}
    $controls.Template.Add_SelectionChanged({
        $name=[IO.Path]::GetFileNameWithoutExtension([string]$controls.Template.SelectedItem)
        $controls.Step.Text=$(if($name -like '예배순서*'){'새 순서'}else{$name})
        if($name -like '찬송가*'){$controls.SearchKind.SelectedItem='찬송가'}
        elseif($name -like '성경봉독*'){$controls.SearchKind.SelectedItem='성경말씀'}
        elseif($name -like '찬양가사*'){$controls.SearchKind.SelectedItem='찬양가사'}
        Update-BulletinInputEmphasis $controls ([string]$controls.Template.SelectedItem) -Draft
    })
    if('예배순서A.pptx' -in $files){$controls.Template.SelectedItem='예배순서A.pptx'}elseif($files.Count){$controls.Template.SelectedIndex=0}
    $controls.Commit.Add_Click({
        try{
            $template=[string]$controls.Template.SelectedItem
            if(!$template){throw 'PPT 템플릿을 선택하세요.'}
            if(!$controls.Step.Text.Trim()){throw '순서명을 입력하세요.'}
            $name=[IO.Path]::GetFileNameWithoutExtension($template)
            $kind=switch -Regex($name){'^성경봉독(?!제목)'{'성경봉독';break} '^찬송가'{'찬송가';break} '^찬양가사'{'찬양가사';break} default{'예배순서'}}
            $direct=$kind -in @('찬송가','찬양가사','성경봉독')
            if($direct -and !$controls.Body.Text.Trim()){throw '가사 또는 말씀 본문을 입력하세요. // 로 페이지를 나눌 수 있습니다.'}
            $row=[pscustomobject]@{
                Step=$controls.Step.Text.Trim();Text=$controls.TitleText.Text.Trim();Person=$controls.Person.Text.Trim()
                Kind=$kind;Template=$template;BodyTemplate=$template;Body=$controls.Body.Text.Trim()
                Reference=$controls.Reference.Text.Trim();Number=([regex]::Match($controls.TitleText.Text,'\d+(?=장)')).Value
                LegacyDirect=$direct;RowRole=$(if($kind -eq '성경봉독'){'Scripture'}elseif($direct){'Lyrics'}else{'ManualOrder'})
            }
            if($kind -eq '성경봉독' -and !$row.Reference){$row.Reference=$row.Text}
            $service=$script:bulletinUI.Service.SelectedItem
            if(!$service){
                $service=[pscustomobject]@{Name='새 예배';Leader='';Rows=[Collections.ArrayList]::new()}
                $script:bulletinServices=@($service);$script:bulletinSource=''
                $script:bulletinProjectPath=$null;$script:bulletinProjectSnapshot=$null
                $script:bulletinUI.Service.ItemsSource=$script:bulletinServices;$script:bulletinUI.Service.SelectedIndex=0
                $script:bulletinUI.File.Text='새 예배'
            }
            [void]$service.Rows.Add($row)
            Refresh-BulletinRows;$script:bulletinUI.Rows.SelectedIndex=$service.Rows.Count-1
            $script:bulletinUI.Message.Text="추가했습니다 · $template · 목록에 이 항목 하나만 두면 해당 PPT만 생성합니다."
            $dialog.DialogResult=$true
        }catch{$controls.Error.Text=$_.Exception.Message}
    })
    [void]$dialog.ShowDialog()
}
function Select-BulletinRow($row) {
    Save-BulletinEditor
    $script:bulletinRow=$row; $script:bulletinLoading=$true
    try {
        $b=$script:bulletinUI
        foreach($field in @('Step','Text','Person','Reference','Body')) { $b[$field].Text=$(if($row){[string]$row.$field}else{''}) }
        if($row){
            if(!$row.PSObject.Properties['BodyTemplate']){$row|Add-Member -NotePropertyName BodyTemplate -NotePropertyValue (Get-BulletinBodyTemplate $row.Kind)}
            $b.Template.SelectedItem=$row.Template;$b.BodyTemplate.SelectedItem=$row.BodyTemplate
        }else{$b.Template.SelectedIndex=-1;$b.BodyTemplate.SelectedIndex=-1}
        $b.Body.IsEnabled=(!$row -or $row.RowRole -ne 'Header')
        $b.Lookup.IsEnabled=(!$row -or $row.RowRole -ne 'Header')
        $b.Body.ToolTip=$(if($row -and $row.RowRole -eq 'Header'){'본문·가사는 바로 아래 자동 삽입된 항목에서 편집하세요.'}else{'// 를 단독 줄에 입력하면 페이지를 나눕니다.'})
    } finally {$script:bulletinLoading=$false}
    Update-BulletinInputEmphasis $b ([string]$b.Template.SelectedItem) $row
}
function Refresh-BulletinRows {
    $b=$script:bulletinUI; $b.Rows.Items.Clear()
    $service=$b.Service.SelectedItem
    if (!$service) { return }
    foreach($row in $service.Rows) {
        $item=[Windows.Controls.ListBoxItem]::new();$item.Tag=$row;$item.Padding='6,8'
        $warning=$(if($row.RowRole -ne 'Header' -and $row.Kind -in @('찬송가','찬양가사','성경봉독') -and !$row.Body){' · 본문 미등록'}else{''})
        $scriptureRangeTitle=$row.Kind -eq '성경봉독' -and $row.Reference -and $row.Step -eq $row.Reference.Trim()
        $item.Content=$(if($scriptureRangeTitle){$row.Step}else{$row.Step+' · '+$row.Text})+$warning
        [void]$b.Rows.Items.Add($item)
        if($row -eq $script:bulletinRow){$b.Rows.SelectedItem=$item}
    }
}
function Get-BulletinScriptureFields([string]$page,[string]$reference) {
    $title=$reference;$body=$page.Trim()
    $bookChapter=[regex]::Match($reference,'^(?<book>[가-힣]+)\s*(?<chapter>\d+)\s*(?:장|:)')
    $verse=[regex]::Match($body,'\A\s*(?<verse>\d+(?:\s*[~–-]\s*\d+)?)\s*절\s*(?:\r?\n|\r)')
    if($verse.Success -and $bookChapter.Success){
        $title=$bookChapter.Groups['book'].Value+' '+$bookChapter.Groups['chapter'].Value+'장 '+$verse.Groups['verse'].Value+'절'
        $body=$body.Substring($verse.Length).Trim()
    }else{
        $heading=[regex]::Match($body,'\A\s*(?<book>[가-힣]+)\s*(?<chapter>\d+)\s*(?:장\s*|:\s*)(?<verse>\d+(?:\s*[~–-]\s*\d+)?)\s*절?\s*(?:\r?\n|\r)')
        if($heading.Success){
            $title=$heading.Groups['book'].Value+' '+$heading.Groups['chapter'].Value+'장 '+$heading.Groups['verse'].Value+'절'
            $body=$body.Substring($heading.Length).Trim()
        }elseif($bookChapter.Success -and $reference -match '(?:장|:)\s*\d+'){
            $title=$reference -replace ':','장 '
            if($title -notmatch '절$'){$title+='절'}
        }
    }
    return @{'[내용]'=$body;'[구분]'=$title;'[구분L]'=$title;'__ScriptureBody'=$true}
}

function Set-BulletinWordLines($shape,[string]$text) {
    $width=$shape.Width-$shape.TextFrame.MarginLeft-$shape.TextFrame.MarginRight
    $copy=$shape.Duplicate();$measure=$copy.Item(1)
    try{
        $measure.TextFrame.WordWrap=0;$measure.TextFrame.AutoSize=0
        $lines=[Collections.Generic.List[string]]::new()
        foreach($paragraph in [regex]::Split($text,'\r\n|\r|\n')){
            $line=''
            foreach($word in @([regex]::Split($paragraph.Trim(),'\s+')|Where-Object{$_})){
                $candidate=$(if($line){$line+' '+$word}else{$word})
                $measure.TextFrame.TextRange.Text=$candidate
                if($line -and $measure.TextFrame.TextRange.BoundWidth -gt $width-2){$lines.Add($line);$line=$word}else{$line=$candidate}
            }
            $lines.Add($line)
        }
        $shape.TextFrame.WordWrap=0
        $shape.TextFrame.TextRange.Text=($lines -join "`r")
    }finally{$measure.Delete();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($measure);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($copy)}
}

function Set-BulletinShapeText($shapes,$fields) {
    foreach($shape in $shapes) {
        if($shape.Type -eq 6){Set-BulletinShapeText $shape.GroupItems $fields;continue}
        if(!$shape.HasTextFrame -or !$shape.TextFrame.HasText){continue}
        $changed=$false
        $scriptureBody=$fields.ContainsKey('__ScriptureBody') -and $shape.TextFrame.TextRange.Text.Contains('[내용]')
        if($fields.ContainsKey('__ScriptureBody') -and $shape.TextFrame.TextRange.Text.Contains('[구분]')){
            $center=$shape.Left+$shape.Width/2
            $shape.Width=$shape.Parent.Parent.PageSetup.SlideWidth*0.92
            $shape.Left=$center-$shape.Width/2
        }
        foreach($key in $fields.Keys) {
            if($shape.TextFrame.TextRange.Text.Contains($key)) {
                $replacement=[string]$fields[$key]
                $range=$shape.TextFrame.TextRange.Replace($key,$replacement,0,0,0)
                if($range){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($range)}
                $changed=$true
            }
        }
        if($changed) {
            $available=$shape.Height-$shape.TextFrame.MarginTop-$shape.TextFrame.MarginBottom
            if($scriptureBody){Set-BulletinWordLines $shape $fields['[내용]']}
            while(($shape.TextFrame.TextRange.BoundHeight -gt $available+3 -or ($scriptureBody -and $shape.TextFrame.TextRange.BoundWidth -gt $shape.Width-$shape.TextFrame.MarginLeft-$shape.TextFrame.MarginRight)) -and $shape.TextFrame.TextRange.Font.Size -gt 26){
                $shape.TextFrame.TextRange.Font.Size-=2
                if($scriptureBody){Set-BulletinWordLines $shape $fields['[내용]']}
            }
            if($shape.TextFrame.TextRange.BoundHeight -gt $available+3){throw '템플릿의 텍스트가 넘칩니다. 내용을 줄이거나 // 로 페이지를 나누세요.'}
            if($scriptureBody -and $shape.TextFrame.TextRange.BoundWidth -gt $shape.Width-$shape.TextFrame.MarginLeft-$shape.TextFrame.MarginRight+3){throw '띄어쓰기 없는 단어가 너무 깁니다. 본문에 띄어쓰기를 넣거나 // 로 페이지를 나누세요.'}
        }
    }
}
function Format-BulletinScriptureRange([string]$reference) {
    $normalized=Convert-WorshipBibleQuery $reference
    $match=[regex]::Match($normalized,'^(?<book>[가-힣]+)(?<chapter>\d+)(?::(?<first>\d+)(?:[~-](?<last>\d+))?)?$')
    if(!$match.Success){return $reference}
    $books=@(Get-WorshipBibleBookCandidates $match.Groups['book'].Value)
    $book=$(if($books.Count -eq 1){$books[0]}else{$match.Groups['book'].Value})
    $text=$book+' '+$match.Groups['chapter'].Value+'장'
    if($match.Groups['first'].Success){$text+=' '+$match.Groups['first'].Value+'절'}
    if($match.Groups['last'].Success){$text+=' ~ '+$match.Groups['last'].Value+'절'}
    return $text
}
function Get-BulletinPlan($service,[string]$folder) {
    $plan=[Collections.ArrayList]::new()
    foreach($row in $service.Rows) {
        if([string]::IsNullOrWhiteSpace($row.Step)){throw '순서명이 비어 있습니다.'}
        $file=Join-Path $folder $row.Template
        if(!(Test-Path -LiteralPath $file -PathType Leaf)){throw "템플릿을 찾을 수 없습니다: $file"}
        if($row.RowRole -in @('Lyrics','Scripture') -and !$row.Body){continue}
        if(($row.LegacyDirect -or $row.RowRole -in @('Lyrics','Scripture')) -and $row.Body){
            $bodyFile=Join-Path $folder $(if($row.RowRole -in @('Lyrics','Scripture')){$row.Template}elseif($row.BodyTemplate){$row.BodyTemplate}else{$row.Template})
            if(!(Test-Path -LiteralPath $bodyFile)){throw "본문 템플릿을 찾을 수 없습니다: $bodyFile"}
            foreach($page in @([regex]::Split($row.Body,'(?m)^\s*//\s*$')|ForEach-Object{$_.Trim()}|Where-Object{$_})){
                [void]$plan.Add([pscustomobject]@{File=$bodyFile;Fields=$(if($row.Kind -eq '성경봉독'){Get-BulletinScriptureFields $page $row.Reference}else{@{'[내용]'=$page;'[구분]'=$row.Text;'[구분L]'=$row.Reference}});AllSlides=$false;Row=$row})
            }
            continue
        }
        $description=$row.Step+$(if($row.Text){' / '+$row.Text}elseif($row.Person){' / '+$row.Person})
        $fields=@{'[내용]'=$description;'[구분]'=$row.Person;'[구분L]'=$row.Reference}
        switch($row.Kind){
            '설교제목' {$fields['[구분]']=$row.Text;$fields['[내용]']=$row.Reference}
            '성가대제목' {$fields['[내용]']=$row.Text;$fields['[구분]']=$row.Person}
            '성경봉독' {$fields['[내용]']=Format-BulletinScriptureRange $row.Reference;$fields['[구분]']=$fields['[내용]']}
        }
        [void]$plan.Add([pscustomobject]@{File=$file;Fields=$fields;AllSlides=($row.Kind -eq '고정템플릿');Row=$row})
        if($row.RowRole -ne 'Header' -and $row.Body -and $row.Kind -in @('찬송가','찬양가사','성경봉독')) {
            $bodyTemplate=$(if($row.BodyTemplate){$row.BodyTemplate}else{Get-BulletinBodyTemplate $row.Kind})
            $bodyFile=Join-Path $folder $bodyTemplate
            if(!(Test-Path -LiteralPath $bodyFile)){throw "본문 템플릿을 찾을 수 없습니다: $bodyFile"}
            foreach($page in @([regex]::Split($row.Body,'(?m)^\s*//\s*$')|ForEach-Object{$_.Trim()}|Where-Object{$_})) {
                [void]$plan.Add([pscustomobject]@{File=$bodyFile;Fields=$(if($row.Kind -eq '성경봉독'){Get-BulletinScriptureFields $page $row.Reference}else{@{'[내용]'=$page;'[구분]'=$row.Reference;'[구분L]'=$row.Reference}});AllSlides=$false;Row=$row})
            }
        }
    }
    if(!$plan.Count){throw '생성할 예배 순서가 없습니다.'}
    $withTitles=[Collections.ArrayList]::new()
    foreach($part in $plan){
        if($part.Fields.ContainsKey('__ScriptureBody')){
            $previous=$(if($withTitles.Count){$withTitles[$withTitles.Count-1]}else{$null})
            $sameBody=$previous -and $previous.Fields.ContainsKey('__ScriptureBody') -and [object]::ReferenceEquals($previous.Row,$part.Row)
            if(!$sameBody){
                $range=Format-BulletinScriptureRange $part.Row.Reference
                $hasTitle=$previous -and [IO.Path]::GetFileName($previous.File) -eq '성경봉독제목.pptx' -and (Format-BulletinScriptureRange $previous.Row.Reference) -eq $range
                if($hasTitle){$previous.Row=$part.Row}
                else{
                    $titleFile=Join-Path $folder '성경봉독제목.pptx'
                    if(!(Test-Path -LiteralPath $titleFile -PathType Leaf)){throw "템플릿을 찾을 수 없습니다: $titleFile"}
                    [void]$withTitles.Add([pscustomobject]@{File=$titleFile;Fields=@{'[내용]'=$range;'[구분]'='성경봉독';'[구분L]'=$range};AllSlides=$false;Row=$part.Row})
                }
            }
        }
        [void]$withTitles.Add($part)
    }
    $spaced=[Collections.ArrayList]::new();$previousRow=$null
    foreach($part in $withTitles){
        if($previousRow -and ![object]::ReferenceEquals($previousRow,$part.Row)){
            [void]$spaced.Add([pscustomobject]@{File='';Fields=@{};AllSlides=$false;IsBlank=$true})
        }
        [void]$spaced.Add($part);$previousRow=$part.Row
    }
    return $spaced
}
function New-BulletinPresentation($service,[string]$folder,[string]$destination,[string]$backgroundColor='#0000FF',[bool]$removeBackgroundArtwork=$true) {
    $destination=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
    if([IO.Path]::GetExtension($destination) -ine '.pptx'){throw '생성 파일은 .pptx 확장자로 저장하세요.'}
    $plan=@(Get-BulletinPlan $service $folder)
    foreach($part in $plan){if(!$part.IsBlank -and [IO.Path]::GetFullPath($destination) -eq [IO.Path]::GetFullPath($part.File)){throw '템플릿 원본에는 저장할 수 없습니다.'}}
    $app=$null;$deck=$null;$templates=@{};$designs=@{}
    $temp=Join-Path ([IO.Path]::GetDirectoryName($destination)) ('.worship-'+[guid]::NewGuid().ToString('N')+'.pptx')
    try {
        $app=New-Object -ComObject PowerPoint.Application
        $deck=$app.Presentations.Add(0)
        foreach($part in $plan) {
            if($part.IsBlank){
                $background=$deck.Slides.Item($deck.Slides.Count).Background.Fill.ForeColor.RGB
                $blank=$deck.Slides.Add($deck.Slides.Count+1,12)
                try{
                    $blank.DisplayMasterShapes=0;$blank.FollowMasterBackground=0
                    $blank.Background.Fill.Solid();$blank.Background.Fill.ForeColor.RGB=$background
                    Set-BulletinBackground $blank $backgroundColor $false
                }finally{[void][Runtime.InteropServices.Marshal]::ReleaseComObject($blank)}
                continue
            }
            if(!$templates.ContainsKey($part.File)){
                $sourceDeck=$app.Presentations.Open($part.File,-1,0,0);$templates[$part.File]=$sourceDeck
                if($templates.Count -eq 1){$deck.PageSetup.SlideWidth=$sourceDeck.PageSetup.SlideWidth;$deck.PageSetup.SlideHeight=$sourceDeck.PageSetup.SlideHeight}
                elseif([Math]::Abs($deck.PageSetup.SlideWidth-$sourceDeck.PageSetup.SlideWidth) -gt 1 -or [Math]::Abs($deck.PageSetup.SlideHeight-$sourceDeck.PageSetup.SlideHeight) -gt 1){throw '템플릿 화면 비율이 서로 다릅니다.'}
                $designs[$part.File]=$deck.Designs.Clone($sourceDeck.Slides.Item(1).Design,-1)
            }
            $sourceDeck=$templates[$part.File]
            $first=$deck.Slides.Count+1;$last=$(if($part.AllSlides){$sourceDeck.Slides.Count}else{1})
            [void]$deck.Slides.InsertFromFile($part.File,$deck.Slides.Count,1,$last)
            for($index=$first;$index -le $deck.Slides.Count;$index++){
                $slide=$deck.Slides.Item($index)
                try{$slide.Design=$designs[$part.File];Set-BulletinShapeText $slide.Shapes $part.Fields;Set-BulletinBackground $slide $backgroundColor $removeBackgroundArtwork ([IO.Path]::GetFileNameWithoutExtension($part.File) -like '성경봉독*')}
                finally{[void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide)}
            }
        }
        $count=$deck.Slides.Count;$deck.SaveAs($temp,24);$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck);$deck=$null
        # Windows PowerShell 5.1 binds $null to an empty string for this .NET
        # overload, which produces an invalid backup path. Use a real backup.
        if(Test-Path -LiteralPath $destination){[IO.File]::Replace($temp,$destination,($destination+'.bak'))}else{[IO.File]::Move($temp,$destination)}
        return $count
    } finally {
        if($deck){try{$deck.Close()}catch{};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)}
        foreach($sourceDeck in $templates.Values){try{$sourceDeck.Close()}catch{};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($sourceDeck)}
        if($app){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
        if(Test-Path -LiteralPath $temp){Remove-Item -LiteralPath $temp}
    }
}
function Show-BulletinGenerator {
    if($script:bulletinWindow){$script:bulletinWindow.Activate()|Out-Null;return}
    [xml]$markup=@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="PPT생성" Width="1160" Height="850" MinWidth="1000" MinHeight="760" Background="{DynamicResource AppBackground}" Foreground="{DynamicResource PrimaryText}" WindowStartupLocation="CenterOwner">
  <Grid Margin="20">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto" />
      <RowDefinition Height="Auto" />
      <RowDefinition Height="Auto" />
      <RowDefinition Height="*" />
      <RowDefinition Height="Auto" />
    </Grid.RowDefinitions>
    <StackPanel>
      <TextBlock Text="PPT생성" FontSize="25" FontWeight="Bold" />
      <TextBlock Text="새 예배 · 주보 또는 저장 파일 불러오기 → 순서 편집 → 작업 저장 및 PPT 생성" Foreground="{DynamicResource SecondaryText}" />
    </StackPanel>
    <DockPanel Grid.Row="1" Margin="0,12,0,0">
      <StackPanel Orientation="Horizontal" DockPanel.Dock="Left">
        <Button x:Name="NewProject" Content="새 예배" />
        <Button x:Name="Load" Content="주보 HWP" Style="{DynamicResource PrimaryButton}" />
        <Button x:Name="OpenProject" Content="작업 불러오기" />
        <Button x:Name="SaveProject" Content="저장" />
        <Button x:Name="SaveProjectAs" Content="다른 이름으로 저장" />
      </StackPanel>
      <TextBlock x:Name="File" Text="새 예배 또는 파일을 선택하세요" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" />
    </DockPanel>
    <Grid Grid.Row="2" Margin="0,14,0,6">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="260" />
        <ColumnDefinition Width="16" />
        <ColumnDefinition Width="*" />
        <ColumnDefinition Width="Auto" />
      </Grid.ColumnDefinitions>
      <ComboBox x:Name="Service">
        <ComboBox.ItemTemplate>
          <DataTemplate>
            <TextBlock Text="{Binding Name}" />
          </DataTemplate>
        </ComboBox.ItemTemplate>
      </ComboBox>
      <TextBox x:Name="Folder" Grid.Column="2" ToolTip="예배순서A, 찬송가, 성경봉독 등 템플릿이 들어 있는 폴더" />
      <Button x:Name="Browse" Grid.Column="3" Content="템플릿 폴더" Margin="8,0,0,8" />
    </Grid>
    <Grid Grid.Row="3">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="350" />
        <ColumnDefinition Width="20" />
        <ColumnDefinition Width="*" />
      </Grid.ColumnDefinitions>
      <Border Style="{DynamicResource Card}">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="*" />
            <RowDefinition Height="Auto" />
          </Grid.RowDefinitions>
          <ListBox x:Name="Rows" Background="{DynamicResource SecondaryBackground}" Foreground="White" ScrollViewer.HorizontalScrollBarVisibility="Auto" />
          <WrapPanel Grid.Row="1" Margin="0,10,0,0">
            <Button x:Name="Up" Content="↑" />
            <Button x:Name="Down" Content="↓" />
            <Button x:Name="Add" Content="순서 추가" ToolTip="템플릿을 선택하고 내용을 입력해 추가합니다. 주보 없이도 사용할 수 있습니다." />
            <Button x:Name="Remove" Content="삭제" Style="{DynamicResource DangerButton}" />
          </WrapPanel>
        </Grid>
      </Border>
      <Border Style="{DynamicResource Card}" Grid.Column="2">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="*" />
            <RowDefinition Height="Auto" />
          </Grid.RowDefinitions>
          <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="0,0,5,0">
            <StackPanel>
              <TextBlock Text="사용할 PPT 템플릿" />
              <ComboBox x:Name="Template" IsTextSearchEnabled="True" MaxDropDownHeight="320" />
              <TextBlock x:Name="TemplateCount" Foreground="{DynamicResource SecondaryText}" FontSize="11" Margin="0,0,0,10" />
              <StackPanel x:Name="StepField">
                <TextBlock x:Name="StepLabel" Text="순서명" />
                <TextBox x:Name="Step" />
              </StackPanel>
              <StackPanel x:Name="TextField">
                <TextBlock x:Name="TextLabel" Text="내용 / 곡 제목 / 설교 제목" />
                <TextBox x:Name="Text" />
              </StackPanel>
              <StackPanel x:Name="PersonField">
                <TextBlock x:Name="PersonLabel" Text="담당자 / 성가대" />
                <TextBox x:Name="Person" />
              </StackPanel>
              <StackPanel x:Name="ReferenceField">
                <TextBlock x:Name="ReferenceLabel" Text="성경 범위 / 설교 본문" />
                <TextBox x:Name="Reference" />
              </StackPanel>
              <StackPanel x:Name="BodyTemplateField">
                <TextBlock Text="가사 / 성경본문 템플릿" />
                <ComboBox x:Name="BodyTemplate" IsTextSearchEnabled="True" MaxDropDownHeight="320" />
              </StackPanel>
              <StackPanel x:Name="BodyField">
                <TextBlock x:Name="BodyLabel" Text="가사 / 말씀 본문 · // 를 한 줄에 입력해 페이지 구분" TextWrapping="Wrap" />
                <TextBox x:Name="Body" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" MinHeight="100" Height="180" />
              </StackPanel>
            </StackPanel>
          </ScrollViewer>
          <WrapPanel Grid.Row="1" Margin="0,12,0,0">
            <Button x:Name="Apply" Content="순서에 반영" />
            <Button x:Name="Lookup" Content="자료실 다시 연결" />
          </WrapPanel>
        </Grid>
      </Border>
    </Grid>
    <StackPanel Grid.Row="4" Margin="0,12,0,0">
      <WrapPanel Margin="0,0,0,10">
        <TextBlock Text="크로마키 배경색" VerticalAlignment="Center" Margin="0,0,12,0" />
        <ComboBox x:Name="Background" Width="180" Margin="0,0,10,0" />
        <Button x:Name="PickColor" Content="색상 선택" />
        <Border x:Name="ColorSwatch" Width="28" Height="24" BorderBrush="{DynamicResource SecondaryText}" BorderThickness="1" Margin="0,0,8,0" />
        <TextBlock x:Name="ColorValue" VerticalAlignment="Center" Margin="0,0,16,0" />
        <CheckBox x:Name="RemoveBackground" Content="전체 화면 배경그림 제외" IsChecked="True" Foreground="White" VerticalAlignment="Center" ToolTip="생성본에서 화면 전체를 덮는 그림·빈 도형만 제외합니다. 템플릿 원본은 유지됩니다." />
      </WrapPanel>
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*" />
          <ColumnDefinition Width="Auto" />
        </Grid.ColumnDefinitions>
        <TextBlock x:Name="Message" TextWrapping="Wrap" Foreground="{DynamicResource Selection}" Text="자동 인식 결과를 확인한 뒤 생성하세요. 원본 HWP와 템플릿은 수정하지 않습니다." />
        <Button x:Name="Generate" Grid.Column="1" Content="선택 예배 PPT 생성" Margin="16,0,0,0" Style="{DynamicResource PrimaryButton}" />
      </Grid>
    </StackPanel>
  </Grid>
</Window>
'@
    $script:bulletinWindow=[Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($markup));$script:bulletinWindow.Owner=$window
    foreach($name in @('Load','File','Service','Folder','Browse','Rows','Up','Down','Add','Remove','Step','Text','Person','Reference','Template','BodyTemplate','TemplateCount','Body','Apply','Lookup','Message','Generate','Background','PickColor','ColorSwatch','ColorValue','RemoveBackground','NewProject','OpenProject','SaveProject','SaveProjectAs','StepLabel','TextLabel','PersonLabel','ReferenceLabel','BodyLabel','StepField','TextField','PersonField','ReferenceField','BodyField','BodyTemplateField')){$script:bulletinUI[$name]=$script:bulletinWindow.FindName($name)}
    $b=$script:bulletinUI
    foreach($option in @(@('파랑','#0000FF'),@('초록','#00FF00'),@('검정','#000000'),@('흰색','#FFFFFF'),@('템플릿 원본 유지',''),@('사용자 지정','custom'))){
        $item=[Windows.Controls.ComboBoxItem]::new();$item.Content=$option[0];$item.Tag=$option[1];[void]$b.Background.Items.Add($item)
    }
    $b.Background.Add_SelectionChanged({
        $value=[string]$script:bulletinUI.Background.SelectedItem.Tag
        if($value -ne 'custom'){$script:bulletinBackground=$value}
        Update-BulletinColorPreview
    })
    $b.Background.SelectedIndex=0
    $b.PickColor.Add_Click({
        $dialog=[Windows.Forms.ColorDialog]::new();$dialog.FullOpen=$true
        if($script:bulletinBackground){$dialog.Color=[Drawing.ColorTranslator]::FromHtml($script:bulletinBackground)}
        if($dialog.ShowDialog() -eq 'OK'){
            $script:bulletinBackground=('#{0:X2}{1:X2}{2:X2}' -f $dialog.Color.R,$dialog.Color.G,$dialog.Color.B)
            $script:bulletinUI.Background.SelectedIndex=5;Update-BulletinColorPreview
        }
        $dialog.Dispose()
    })
    $bundled=Join-Path $PSScriptRoot 'templates'
    $b.Folder.Text=$(if(Test-Path -LiteralPath $bundled -PathType Container){$bundled}else{'C:\주내교회_슬라이드_테마'})
    Update-BulletinTemplates
    $b.Folder.Add_TextChanged({Update-BulletinTemplates})
    $b.Template.Add_SelectionChanged({if(!$script:bulletinLoading -and $script:bulletinRow -and $script:bulletinUI.Template.SelectedItem){$script:bulletinRow.Template=[string]$script:bulletinUI.Template.SelectedItem};Update-BulletinInputEmphasis $script:bulletinUI ([string]$script:bulletinUI.Template.SelectedItem) $script:bulletinRow})
    $b.BodyTemplate.Add_SelectionChanged({if(!$script:bulletinLoading -and $script:bulletinRow -and $script:bulletinUI.BodyTemplate.SelectedItem){$script:bulletinRow.BodyTemplate=[string]$script:bulletinUI.BodyTemplate.SelectedItem}})

    $b.Load.Add_Click({
        $dialog=[Microsoft.Win32.OpenFileDialog]::new();$dialog.Filter='한글 HWP 파일|*.hwp'
        if($dialog.ShowDialog($script:bulletinWindow) -and (Confirm-WorshipProjectReplace)){
            try{
                $services=@(Get-BulletinServices $dialog.FileName)
                $script:bulletinRow=$null;$script:bulletinServices=$services;$script:bulletinSource=$dialog.FileName
                $script:bulletinProjectPath=$null;$script:bulletinProjectSnapshot=$null
                $script:bulletinUI.Service.ItemsSource=$services;$script:bulletinUI.Service.SelectedIndex=0
                $script:bulletinUI.File.Text=[IO.Path]::GetFileName($dialog.FileName)
                $script:bulletinUI.Message.Text="예배 $($services.Count)개를 불러왔습니다. 예배명은 1부예배·2부예배·오후예배·수요예배로 구분합니다. 순서·본문을 확인하세요."
            }catch{$script:bulletinUI.Message.Text=$_.Exception.Message}
        }
    })
    $b.Service.Add_SelectionChanged({Save-BulletinEditor;$script:bulletinRow=$null;Refresh-BulletinRows;if($script:bulletinUI.Rows.Items.Count){$script:bulletinUI.Rows.SelectedIndex=0}})
    $b.NewProject.Add_Click({
        if(!(Confirm-WorshipProjectReplace)){return}
        $data=[pscustomobject]@{Format='JunaeWorshipProject';SchemaVersion=1;Source='';TemplateFolder=$script:bulletinUI.Folder.Text;BackgroundColor=$script:bulletinBackground;RemoveBackground=[bool]$script:bulletinUI.RemoveBackground.IsChecked;SelectedServiceIndex=0;Services=@([pscustomobject]@{Name='새 예배';Leader='';Rows=@()})}
        Open-WorshipProjectData $data;Select-BulletinRow $null
        $script:bulletinUI.Message.Text='새 예배입니다. 순서 추가에서 템플릿과 내용을 입력하세요.'
    })
    $b.SaveProject.Add_Click({[void](Invoke-WorshipProjectSave)})
    $b.SaveProjectAs.Add_Click({[void](Invoke-WorshipProjectSave -SaveAs)})
    $b.OpenProject.Add_Click({
        $dialog=[Microsoft.Win32.OpenFileDialog]::new();$dialog.Filter='예배순서 작업 파일|*.worship.json;*.npt;*.hpt;*.zip|작업 저장 파일|*.worship.json|기존 NPT/HPT|*.npt;*.hpt|예배순서 목록 ZIP|*.zip'
        if($dialog.ShowDialog($script:bulletinWindow)){
            try{
                $entry='';if([IO.Path]::GetExtension($dialog.FileName) -ieq '.zip'){$entry=Select-WorshipArchiveEntry $dialog.FileName;if(!$entry){return}}
                $data=Read-WorshipProject $dialog.FileName $entry
                if(Confirm-WorshipProjectReplace){Open-WorshipProjectData $data $dialog.FileName}
            }catch{$script:bulletinUI.Message.Text=$_.Exception.Message}
        }
    })
    $b.Rows.Add_SelectionChanged({if($script:bulletinUI.Rows.SelectedItem){Select-BulletinRow $script:bulletinUI.Rows.SelectedItem.Tag}})
    $b.Apply.Add_Click({
        Save-BulletinEditor
        if($script:bulletinRow -and $script:bulletinRow.Kind -eq '성경봉독' -and ![string]::IsNullOrWhiteSpace($script:bulletinRow.Reference)){
            $script:bulletinRow.Step=$script:bulletinRow.Reference.Trim()
            $script:bulletinUI.Step.Text=$script:bulletinRow.Step
        }
        Refresh-BulletinRows
    })
    $b.Lookup.Add_Click({Save-BulletinEditor;if($script:bulletinRow){$script:bulletinRow.Number=([regex]::Match($script:bulletinRow.Text,'\d+(?=장)')).Value;Connect-BulletinLibrary $script:bulletinRow -Choose;$script:bulletinUI.Body.Text=$script:bulletinRow.Body;$script:bulletinUI.Reference.Text=$script:bulletinRow.Reference}})
    $b.Browse.Add_Click({$dialog=[Windows.Forms.FolderBrowserDialog]::new();if($dialog.ShowDialog() -eq 'OK'){$script:bulletinUI.Folder.Text=$dialog.SelectedPath};$dialog.Dispose()})
    $b.Add.Add_Click({try{Add-BulletinTemplateRow}catch{$script:bulletinUI.Message.Text=$_.Exception.Message}})
    $b.Remove.Add_Click({$service=$script:bulletinUI.Service.SelectedItem;if($service -and $script:bulletinRow){$service.Rows.Remove($script:bulletinRow);$script:bulletinRow=$null;Select-BulletinRow $null;Refresh-BulletinRows}})
    $b.Up.Add_Click({Move-BulletinRow -1});$b.Down.Add_Click({Move-BulletinRow 1})
    $b.Generate.Add_Click({
        $generationProgress=$null
        try{
            Save-BulletinEditor;$service=$script:bulletinUI.Service.SelectedItem;if(!$service){throw '주보를 불러오고 예배를 선택하세요.'}
            $missing=@($service.Rows|Where-Object{$_.RowRole -ne 'Header' -and $_.Kind -in @('찬송가','찬양가사','성경봉독') -and !$_.Body})
            if($missing.Count -and [Windows.MessageBox]::Show($script:bulletinWindow,"본문 미등록 $($missing.Count)개: $((@($missing|ForEach-Object Step)) -join ', ')`n이 항목은 안내·제목만 생성합니다. 계속할까요?",'본문 확인','YesNo','Question') -ne 'Yes'){return}
            [void](Get-BulletinPlan $service $script:bulletinUI.Folder.Text)
            $dialog=[Microsoft.Win32.SaveFileDialog]::new();$dialog.Filter='PowerPoint|*.pptx';$dialog.FileName=(Get-Date -Format 'yyyyMMdd')+'_'+$service.Name+'.pptx'
            if($dialog.ShowDialog($script:bulletinWindow)){
                if(!(Invoke-WorshipProjectSave)){return}
                if(!('WorshipGenerationProgress' -as [type])){
                    Add-Type -Path (Join-Path $PSScriptRoot 'GenerationProgress.cs') -ReferencedAssemblies @('System', 'WindowsBase', 'PresentationCore', 'PresentationFramework', 'System.Xaml')
                }
                $ownerHandle=[Windows.Interop.WindowInteropHelper]::new($script:bulletinWindow).Handle
                $generationProgress=[WorshipGenerationProgress]::new($ownerHandle,($script:bulletinWindow.Left+($script:bulletinWindow.ActualWidth-380)/2),($script:bulletinWindow.Top+($script:bulletinWindow.ActualHeight-170)/2))
                $script:bulletinWindow.IsEnabled=$false
                $script:bulletinWindow.Cursor=[Windows.Input.Cursors]::Wait
                $count=New-BulletinPresentation $service $script:bulletinUI.Folder.Text $dialog.FileName $script:bulletinBackground ([bool]$script:bulletinUI.RemoveBackground.IsChecked)
                Import-Slides $dialog.FileName -NewTab
                $script:bulletinUI.Message.Text="생성 완료 · $count 장 · $($dialog.FileName) · 미리보기 탭에서 확인하세요."
            }
        }catch{$script:bulletinUI.Message.Text=$_.Exception.Message}finally{if($generationProgress){$generationProgress.Dispose()};if($script:bulletinWindow){$script:bulletinWindow.Cursor=$null;$script:bulletinWindow.IsEnabled=$true}}
    })
    $script:bulletinWindow.Add_Closing({param($sender,$e) try{if(!(Confirm-WorshipProjectReplace)){$e.Cancel=$true}}catch{$e.Cancel=$true;$script:bulletinUI.Message.Text=$_.Exception.Message}})
    $script:bulletinWindow.Add_Closed({$script:bulletinWindow=$null;$script:bulletinUI=@{};$script:bulletinRow=$null;$script:bulletinProjectPath=$null;$script:bulletinProjectSnapshot=$null})
    $script:bulletinWindow.Show()
}
function Move-BulletinRow([int]$offset){
    Save-BulletinEditor;$service=$script:bulletinUI.Service.SelectedItem;if(!$service -or !$script:bulletinRow){return}
    $index=$service.Rows.IndexOf($script:bulletinRow);$next=$index+$offset;if($next -lt 0 -or $next -ge $service.Rows.Count){return}
    $row=$script:bulletinRow;$service.Rows.RemoveAt($index);$service.Rows.Insert($next,$row);Refresh-BulletinRows;$script:bulletinUI.Rows.SelectedIndex=$next
}
function Update-BulletinColorPreview {
    $b=$script:bulletinUI
    if($script:bulletinBackground){$b.ColorSwatch.Background=[Windows.Media.BrushConverter]::new().ConvertFromString($script:bulletinBackground);$b.ColorValue.Text=$script:bulletinBackground}
    else{$b.ColorSwatch.Background=[Windows.Media.Brushes]::Transparent;$b.ColorValue.Text='원본';$b.RemoveBackground.IsChecked=$false}
}
