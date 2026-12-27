$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$testFolder=Join-Path $PSScriptRoot ('tmp\manual-row-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($testFolder)
try{
    $window.Show();Show-BulletinGenerator
    foreach($template in @('예배순서A.pptx','찬양가사.pptx','찬송가.pptx','성경봉독.pptx')){
        $script:bulletinRow=$null;$script:bulletinServices=@();$script:bulletinUI.Service.ItemsSource=$null
        $script:testTemplate=$template;$script:dialogError=$null
        $timer=[Windows.Threading.DispatcherTimer]::new();$timer.Interval=[TimeSpan]::FromMilliseconds(150)
        $timer.Add_Tick({
            $dialog=@([Windows.Application]::Current.Windows|Where-Object Title -eq '템플릿으로 순서 추가')|Select-Object -First 1
            if(!$dialog){return}
            $timer.Stop()
            try{
                $dialog.FindName('Template').SelectedItem=$script:testTemplate
                $dialog.FindName('Step').Text='시험 순서'
                $dialog.FindName('TitleText').Text='40장 시험 제목'
                $dialog.FindName('Person').Text='인도자'
                $dialog.FindName('Reference').Text='히브리서 10:19~20'
                $dialog.FindName('Body').Text="19절`r`n첫 페이지 확인 문장`r`n//`r`n20절`r`n둘째 페이지 확인 문장"
                if($script:testTemplate -in @('찬송가.pptx','찬양가사.pptx','성경봉독.pptx')){
                    if($dialog.FindName('BodyField').Visibility -ne 'Visible' -or $dialog.FindName('PersonField').Visibility -ne 'Collapsed'){throw 'Template field visibility mismatch'}
                    if($dialog.FindName('TitleTextField').Visibility -ne 'Collapsed'){throw 'Unused title field still visible'}
                }else{
                    if($dialog.FindName('TitleTextField').Visibility -ne 'Visible' -or $dialog.FindName('ReferenceField').Visibility -ne 'Collapsed'){throw 'Order field visibility mismatch'}
                }
                if($script:testTemplate -eq '성경봉독.pptx'){
                    $dialog.UpdateLayout()
                    $bitmap=[Windows.Media.Imaging.RenderTargetBitmap]::new(720,850,96,96,[Windows.Media.PixelFormats]::Pbgra32)
                    $bitmap.Render($dialog)
                    $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new();$encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
                    $stream=[IO.File]::Create((Join-Path $testFolder 'input-emphasis.png'));try{$encoder.Save($stream)}finally{$stream.Dispose()}
                }
                $dialog.FindName('Commit').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                if($dialog.IsVisible){throw $dialog.FindName('Error').Text}
            }catch{$script:dialogError=$_.Exception.Message;$dialog.Close()}
        })
        $timer.Start();$script:bulletinUI.Add.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent));$timer.Stop()
        if($script:dialogError){throw $script:dialogError}
        $service=$script:bulletinUI.Service.SelectedItem
        if(!$service -or $service.Rows.Count -ne 1){throw ('Row addition failed: '+$script:bulletinUI.Message.Text)}
        Save-BulletinEditor
        $plan=@(Get-BulletinPlan $service (Join-Path $PSScriptRoot 'templates'))
        $expected=$(if($template -eq '예배순서A.pptx'){1}elseif($template -eq '성경봉독.pptx'){3}else{2})
        if($plan.Count -ne $expected){throw ('Extra title or wrong count: '+$template)}
        if(@($plan|Where-Object{[IO.Path]::GetFileName($_.File) -ne $template -and !($template -eq '성경봉독.pptx' -and [IO.Path]::GetFileName($_.File) -eq '성경봉독제목.pptx')}).Count){throw 'Wrong template'}
        $count=New-BulletinPresentation $service (Join-Path $PSScriptRoot 'templates') (Join-Path $testFolder $template)
        if($count -ne $expected){throw 'PPT count mismatch'}
    }
    'PASS: template/content dialog, no-HWP auto service, all four templates, single-item PPT, multi-page body without extra title slides'
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}