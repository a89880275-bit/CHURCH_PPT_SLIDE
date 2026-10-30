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
                $dialog.FindName('SearchQuery').Text=$(if($script:searchTestKind -eq '찬송가'){'40'}else{'히브리서 10:19~20'})
                if($dialog.FindName('SearchResults').Items.Count){throw 'Search ran during typing'}
                if($script:searchTestKind -eq '성경말씀'){
                    $event=[Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,[Windows.PresentationSource]::FromVisual($dialog),0,[Windows.Input.Key]::Return)
                    $event.RoutedEvent=[Windows.Input.Keyboard]::KeyDownEvent
                    $dialog.FindName('SearchQuery').RaiseEvent($event)
                }else{$dialog.FindName('SearchButton').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))}
                if($dialog.FindName('SearchResults').Items.Count -ne 1){throw ('Search failed: '+$dialog.FindName('SearchStatus').Text)}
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
    if($rows.Count -ne 2 -or $rows[0].Number -ne '40' -or $rows[1].Reference -ne '히브리서 10:19~20'){throw 'Inserted row mismatch'}
    $plan=@(Get-BulletinPlan $script:bulletinUI.Service.SelectedItem (Join-Path $PSScriptRoot 'templates'))
    if(!@($plan|Where-Object{$_.Fields['[구분]'] -eq '히브리서 10장 19절'}).Count){throw 'Bible per-verse plan missing'}
    'PASS: real library hymn 40, Hebrews 10:19~20, Enter/button search only, explicit apply, template/title/body/number/reference insertion'
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}