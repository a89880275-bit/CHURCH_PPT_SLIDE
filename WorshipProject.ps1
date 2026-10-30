$script:bulletinProjectPath=$null
$script:bulletinProjectSnapshot=$null
$script:bulletinIgnoreUnsavedPrompt=$false

function Get-WorshipProject {
    Save-BulletinEditor
    $b=$script:bulletinUI
    $services=@(foreach($service in $b.Service.Items){
        $rows=@(foreach($row in $service.Rows){
            $record=[ordered]@{}
            foreach($field in @('Step','Text','Person','Kind','Template','BodyTemplate','Body','Reference','Number','RowRole','LegacyDirect','LegacyOptions','LegacyExtra')){$record[$field]=$row.$field}
            [pscustomobject]$record
        })
        [pscustomobject]@{Name=$service.Name;Leader=$service.Leader;Rows=$rows}
    })
    if(!$services.Count){throw '저장할 예배순서가 없습니다.'}
    return [pscustomobject]@{Format='JunaeWorshipProject';SchemaVersion=1;Source=$script:bulletinSource;TemplateFolder=$b.Folder.Text;BackgroundColor=$script:bulletinBackground;RemoveBackground=[bool]$b.RemoveBackground.IsChecked;SelectedServiceIndex=$b.Service.SelectedIndex;Services=$services}
}
function Get-WorshipProjectJson { return (Get-WorshipProject | ConvertTo-Json -Depth 12) }
function Save-WorshipProject([string]$path) {
    $path=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
    if($path -notmatch '\.worship\.json$'){throw '예배 작업 파일은 .worship.json 형식으로 저장하세요.'}
    $json=Get-WorshipProjectJson
    $folder=[IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($path))
    if(!(Test-Path -LiteralPath $folder -PathType Container)){throw '저장 폴더가 없습니다.'}
    $temp=Join-Path $folder ('.worship-save-'+[guid]::NewGuid().ToString('N')+'.tmp')
    try{
        [IO.File]::WriteAllText($temp,$json,[Text.UTF8Encoding]::new($false))
        if(Test-Path -LiteralPath $path){[IO.File]::Replace($temp,$path,($path+'.bak'))}else{[IO.File]::Move($temp,$path)}
        $script:bulletinProjectPath=[IO.Path]::GetFullPath($path);$script:bulletinProjectSnapshot=$json
        $script:bulletinUI.File.Text=[IO.Path]::GetFileName($path)
        $script:bulletinUI.File.ToolTip=$script:bulletinProjectPath
        $script:bulletinWindow.Title='PPT생성 · '+[IO.Path]::GetFileName($path)
        $script:bulletinUI.Message.Text='작업 저장 완료 · '+$path
    }finally{if(Test-Path -LiteralPath $temp){Remove-Item -LiteralPath $temp}}
}
function Invoke-WorshipProjectSave([switch]$SaveAs) {
    try{
        $path=$script:bulletinProjectPath
        if($SaveAs -or !$path){
            [void](Get-WorshipProject)
            $dialog=[Microsoft.Win32.SaveFileDialog]::new();$dialog.Filter='예배순서 작업 파일|*.worship.json';$dialog.DefaultExt='.worship.json'
            $dialog.FileName=$(if($path){[IO.Path]::GetFileName($path)}elseif($script:bulletinUI.Service.SelectedItem){$script:bulletinUI.Service.SelectedItem.Name+'.worship.json'}else{'예배순서.worship.json'})
            if(!$dialog.ShowDialog($script:bulletinWindow)){return $false};$path=$dialog.FileName
            if($path -notmatch '\.worship\.json$'){$path+='.worship.json';if((Test-Path -LiteralPath $path) -and [Windows.MessageBox]::Show($script:bulletinWindow,'같은 이름의 작업 파일을 덮어쓸까요?','작업 저장','YesNo') -ne 'Yes'){return $false}}
        }
        Save-WorshipProject $path
        return $true
    }catch{$script:bulletinUI.Message.Text=$_.Exception.Message;return $false}
}
function Confirm-WorshipProjectReplace {
    if($script:bulletinIgnoreUnsavedPrompt -or !$script:bulletinUI.Service.Items.Count){return $true}
    if((Get-WorshipProjectJson) -eq $script:bulletinProjectSnapshot){return $true}
    $answer=[Windows.MessageBox]::Show($script:bulletinWindow,'변경한 예배순서를 저장할까요?','작업 저장','YesNoCancel','Question')
    if($answer -eq 'Cancel'){return $false}
    if($answer -eq 'Yes'){return (Invoke-WorshipProjectSave)}
    return $true
}
function Convert-LegacyWorshipProject([string]$text,[string]$name) {
    # Old NPT documents use an undeclared p: prefix. Disable namespace processing,
    # but explicitly prohibit DTDs and external entities.
    $reader=[Xml.XmlTextReader]::new([IO.StringReader]::new($text));$reader.Namespaces=$false;$reader.DtdProcessing='Prohibit';$reader.XmlResolver=$null
    $xml=[Xml.XmlDocument]::new();$xml.XmlResolver=$null
    try{$xml.Load($reader)}finally{$reader.Dispose()}
    if($xml.DocumentElement.LocalName -notin @('p:lst','lst')){throw '지원하지 않는 NPT/HPT 문서 구조입니다.'}
    $rows=[Collections.ArrayList]::new()
    foreach($node in $xml.DocumentElement.ChildNodes){
        if($node -isnot [Xml.XmlElement]){continue}
        $template=$node.GetAttribute('name');if(!$template){throw '템플릿 이름이 없는 항목입니다.'}
        if($template -match '[\\/:]' -or $template -match '^\.'){throw '잘못된 템플릿 이름입니다.'}
        $sp=[string]$node['p:sp'].InnerText;$tx=[string]$node['p:tx'].InnerText
        $row=[pscustomobject]@{Step=$template;Text=$sp;Person='';Kind='예배순서';Template=$template+'.pptx';BodyTemplate=$template+'.pptx';Body=$tx;Reference='';Number=[string]$node['p:ext'].InnerText;LegacyDirect=$true;LegacyOptions=[string]$node['p:opt'].InnerText;LegacyExtra=[string]$node['p:ext'].InnerText}
        switch -Regex($template){
            '^예배순서' {$row.Step=$sp;$row.Text=''}
            '^설교(제목|주제|소제목)$' {$row.Kind='설교제목';$row.Reference=$tx;$row.Body=''}
            '^(성가대|특별찬양)제목$' {$row.Kind='성가대제목';$row.Person=$sp;$row.Text=$tx;$row.Body=''}
            '^성경' {$row.Kind='성경봉독';$row.Reference=$sp}
            '^찬송가' {$row.Kind='찬송가'}
            '찬양|가사|사도신경|주기도문|교독문' {$row.Kind='찬양가사'}
        }
        [void]$rows.Add($row)
    }
    if(!$rows.Count){throw '예배순서 항목이 없습니다.'}
    return [pscustomobject]@{Format='JunaeWorshipProject';SchemaVersion=1;Source=$name;TemplateFolder='';BackgroundColor='#0000FF';RemoveBackground=$true;SelectedServiceIndex=0;Services=@([pscustomobject]@{Name=[IO.Path]::GetFileNameWithoutExtension($name);Leader='';Rows=$rows})}
}
function Read-WorshipProject([string]$path,[string]$archiveEntry='') {
    $extension=[IO.Path]::GetExtension($path).ToLowerInvariant()
    if($extension -eq '.zip'){
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip=[IO.Compression.ZipFile]::OpenRead($path)
        try{
            $entry=$zip.GetEntry($archiveEntry);if(!$entry -or $entry.FullName -notmatch '\.(npt|hpt)$'){throw 'ZIP에서 불러올 NPT/HPT 파일을 선택하세요.'}
            if($entry.Length -gt 32MB){throw '작업 파일이 너무 큽니다.'}
            $reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8,$true)
            try{$text=$reader.ReadToEnd()}finally{$reader.Dispose()}
            $data=Convert-LegacyWorshipProject $text $entry.FullName
        }finally{$zip.Dispose()}
    }else{
        if((Get-Item -LiteralPath $path).Length -gt 32MB){throw '작업 파일이 너무 큽니다.'}
        $text=[IO.File]::ReadAllText($path)
        if($extension -in @('.npt','.hpt')){$data=Convert-LegacyWorshipProject $text ([IO.Path]::GetFileName($path))}
        else{$data=$text|ConvertFrom-Json}
    }
    Test-WorshipProject $data
    return $data
}
function Test-WorshipProject($data) {
    if($data.Format -ne 'JunaeWorshipProject' -or $data.SchemaVersion -ne 1){throw '지원하지 않는 예배 작업 파일입니다.'}
    if(!@($data.Services).Count){throw '저장된 예배가 없습니다.'}
    if($data.BackgroundColor -and $data.BackgroundColor -notmatch '^#[0-9a-fA-F]{6}$'){throw '저장된 배경색이 올바르지 않습니다.'}
    foreach($service in $data.Services){
        if([string]::IsNullOrWhiteSpace($service.Name)){throw '예배 이름이 비어 있습니다.'}
        foreach($row in $service.Rows){
            if([string]::IsNullOrWhiteSpace($row.Step) -or $row.Template -notmatch '\.pptx$'){throw '작업 파일의 순서명 또는 템플릿 이름을 확인하세요.'}
            foreach($file in @($row.Template,$row.BodyTemplate)){if($file -and ($file -match '[\\/:]' -or $file -match '^\.')){throw '작업 파일에는 템플릿 파일명만 사용할 수 있습니다.'}}
        }
    }
}
function Open-WorshipProjectData($data,[string]$path='') {
    Test-WorshipProject $data
    $services=@(foreach($source in $data.Services){
        $rows=[Collections.ArrayList]::new()
        foreach($entry in $source.Rows){
            $properties=@{}
            foreach($field in @('Step','Text','Person','Kind','Template','BodyTemplate','Body','Reference','Number','RowRole','LegacyOptions','LegacyExtra')){$properties[$field]=[string]$entry.$field}
            $properties.LegacyDirect=($entry.LegacyDirect -eq $true)
            [void]$rows.Add([pscustomobject]$properties)
        }
        [pscustomobject]@{Name=[string]$source.Name;Leader=[string]$source.Leader;Rows=$rows}
    })
    $script:bulletinRow=$null;$script:bulletinServices=$services;$script:bulletinSource=[string]$data.Source
    $b=$script:bulletinUI
    if($data.TemplateFolder -and (Test-Path -LiteralPath $data.TemplateFolder -PathType Container)){$b.Folder.Text=$data.TemplateFolder}
    $color=[string]$data.BackgroundColor
    $index=5;for($i=0;$i -lt 5;$i++){if([string]$b.Background.Items[$i].Tag -eq $color){$index=$i;break}}
    $b.Background.SelectedIndex=$index;$script:bulletinBackground=$color;Update-BulletinColorPreview
    $b.RemoveBackground.IsChecked=[bool]$data.RemoveBackground
    $b.Service.ItemsSource=$services;$b.Service.SelectedIndex=[Math]::Max(0,[Math]::Min([int]$data.SelectedServiceIndex,$services.Count-1))
    if(!$b.Rows.Items.Count){Select-BulletinRow $null}
    $script:bulletinProjectPath=$(if($path -match '\.worship\.json$'){$path}else{$null})
    $script:bulletinProjectSnapshot=$(if($script:bulletinProjectPath){Get-WorshipProjectJson}else{$null})
    $b.File.Text=$(if($path){[IO.Path]::GetFileName($path)}else{$data.Source})
    $script:bulletinWindow.Title='PPT생성 · '+$b.File.Text
    $b.Message.Text='예배순서를 불러왔습니다. 템플릿과 본문을 확인하세요. 기존 NPT의 특수 옵션은 원문 보관하며 일부 표시 방식은 다를 수 있습니다.'
}
function Select-WorshipArchiveEntry([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip=[IO.Compression.ZipFile]::OpenRead($path)
    try{$names=@($zip.Entries|Where-Object FullName -Match '\.(npt|hpt)$'|ForEach-Object FullName)}finally{$zip.Dispose()}
    if(!$names.Count){throw 'ZIP에 NPT/HPT 예배순서 파일이 없습니다.'}
    $dialog=[Windows.Window]::new();$dialog.Title='불러올 예배순서 선택';$dialog.Owner=$script:bulletinWindow;$dialog.Width=430;$dialog.Height=190;$dialog.WindowStartupLocation='CenterOwner'
    $panel=[Windows.Controls.StackPanel]::new();$panel.Margin=20
    $choices=[Windows.Controls.ComboBox]::new();$choices.Margin='0,0,0,16';foreach($name in $names){[void]$choices.Items.Add($name)};$choices.SelectedIndex=0
    $ok=[Windows.Controls.Button]::new();$ok.Content='불러오기';$ok.Padding='12,8';$ok.IsDefault=$true;$ok.Add_Click({$dialog.DialogResult=$true})
    [void]$panel.Children.Add($choices);[void]$panel.Children.Add($ok);$dialog.Content=$panel
    if($dialog.ShowDialog()){return [string]$choices.SelectedItem}
    return ''
}
