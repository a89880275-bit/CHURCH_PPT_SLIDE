$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
try{
    $window.Show();Show-BulletinGenerator
    foreach($kind in @('찬송가','성경말씀')){
        $script:searchTestKind=$kind;$script:searchTestError=$null
        $timer=[Windows.Threading.DispatcherTimer]::new();$timer.Interval=[TimeSpan]::FromMilliseconds(150)
        $timer.Add_Tick({
            $dialog=@([Windows.Application]::Current.Windows|Where-Object Title -eq '템플릿으로 순서 추가')|Select-Object -First 1
            if(!$dialog){return};$timer.Stop()
            try{
                $dialog.FindName('SearchKind').SelectedItem=$script:searchTestKind
                $dialog.FindName('SearchQuery').Text=$(if($script:searchTestKind -eq '찬송가'){'40'}else{'ㄷ5,16~18'})
                if($dialog.FindName('SearchResults').Items.Count){throw 'Search ran during typing'}
                if($script:searchTestKind -eq '성경말씀'){
                    $event=[Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,[Windows.PresentationSource]::FromVisual($dialog),0,[Windows.Input.Key]::Return)
                    $event.RoutedEvent=[Windows.Input.Keyboard]::KeyDownEvent
                    $dialog.FindName('SearchQuery').RaiseEvent($event)
                }else{$dialog.FindName('SearchButton').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))}
                                $found=$dialog.FindName('SearchResults')
                if($script:searchTestKind -eq '성경말씀'){
                    if($found.Items.Count -lt 2 -or $found.SelectedIndex -ne -1 -or $dialog.FindName('UseResult').IsEnabled){throw 'Ambiguous results not awaiting selection'}
                    $wanted=@($found.Items|Where-Object{$_.Tag.Reference -eq '디모데전서 5:16~18'})[0]
                    $found.SelectedItem=$wanted
                }elseif($found.Items.Count -ne 1){throw 'Hymn result mismatch'}
                if($dialog.FindName('Body').Text){throw 'Search overwrote editor before apply'}
                $dialog.FindName('UseResult').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                if(!$dialog.FindName('Body').Text){throw 'No body after apply'}
                $expected=$(if($script:searchTestKind -eq '찬송가'){'찬송가.pptx'}else{'성경봉독.pptx'})
                if($dialog.FindName('Template').SelectedItem -ne $expected){throw 'Wrong template after apply'}
                $dialog.FindName('Commit').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                if($dialog.IsVisible){throw $dialog.FindName('Error').Text}
            }catch{$script:searchTestError=$_.Exception.Message;$dialog.Close()}
        })
        $timer.Start();$script:bulletinUI.Add.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent));$timer.Stop()
        if($script:searchTestError){throw $script:searchTestError}
    }
    $rows=$script:bulletinUI.Service.SelectedItem.Rows
    if($rows.Count -ne 2 -or $rows[0].Number -ne '40' -or $rows[1].Reference -ne '디모데전서 5:16~18'){throw 'Inserted row mismatch'}
    $plan=@(Get-BulletinPlan $script:bulletinUI.Service.SelectedItem (Join-Path $PSScriptRoot 'templates'))
    if(!@($plan|Where-Object{$_.Fields['[구분]'] -eq '디모데전서 5장 16절'}).Count){throw 'Bible per-verse plan missing'}
    $candidates=@(Find-LibraryItems 'ㄷ5,16~18' '성경말씀')
    foreach($cancel in @($true,$false)){
        $script:cancelPicker=$cancel
        $timer=[Windows.Threading.DispatcherTimer]::new();$timer.Interval=[TimeSpan]::FromMilliseconds(150)
        $timer.Add_Tick({
            $picker=@([Windows.Application]::Current.Windows|Where-Object Title -eq '검색 결과 선택')|Select-Object -First 1
            if(!$picker){return};$timer.Stop()
            if($script:cancelPicker){$picker.Close();return}
            $list=$picker.FindName('Results')
            $list.SelectedItem=@($list.Items|Where-Object{$_.Tag.Reference -eq '디모데전서 5:16~18'})[0]
            $picker.FindName('Apply').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
        })
        $row=[pscustomobject]@{Kind='성경봉독';Reference='ㄷ5,16~18';Body='기존 본문';Number='';Text=''}
        $timer.Start();Connect-BulletinLibrary $row -Choose;$timer.Stop()
        if($cancel -and ($row.Body -ne '기존 본문' -or $row.Reference -ne 'ㄷ5,16~18')){throw 'Cancel changed row'}
        if(!$cancel -and ($row.Reference -ne '디모데전서 5:16~18' -or $row.Body -eq '기존 본문')){throw 'Picker selection not applied'}
    }
    'PASS: multiple-result list, explicit second-book choice, inserted reference/body, reconnect picker selection and cancel preservation'
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}