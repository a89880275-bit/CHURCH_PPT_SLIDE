$ErrorActionPreference='Stop'
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()','')
$code=$code.Replace('$PSScriptRoot',("'"+$PSScriptRoot.Replace("'","''")+"'"))
. ([scriptblock]::Create($code))
$testFolder=Join-Path $PSScriptRoot ('tmp\template-picker-'+[guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testFolder)
try{
    $window.Show();Show-BulletinGenerator
    $b=$script:bulletinUI
    if($b.Template -isnot [Windows.Controls.ComboBox] -or $b.Template.Items.Count -ne 35 -or $b.BodyTemplate.Items.Count -ne 35){throw 'Template list mismatch'}
    $row=[pscustomobject]@{Step='찬송';Text='40장';Person='다같이';Kind='찬송가';Template='예배순서A.pptx';Body="첫 페이지 확인`n//`n둘째 페이지 확인";Reference='';Number='40'}
    $rows=[Collections.ArrayList]::new();[void]$rows.Add($row)
    $service=[pscustomobject]@{Name='템플릿 선택 시험';Rows=$rows}
    $b.Service.ItemsSource=@($service);$b.Service.SelectedIndex=0
    if($b.Template.SelectedItem -ne '예배순서A.pptx' -or $b.BodyTemplate.SelectedItem -ne '찬송가.pptx'){throw 'Default selection mismatch'}
    $b.Template.SelectedItem='예배순서C.pptx';$b.BodyTemplate.SelectedItem='찬송가B.pptx'
    if($row.Template -ne '예배순서C.pptx' -or $row.BodyTemplate -ne '찬송가B.pptx'){throw 'Selection not applied'}
    $b.Apply.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    if($b.Template.SelectedItem -ne '예배순서C.pptx'){throw 'Selection lost after apply'}
    $plan=@(Get-BulletinPlan $service $b.Folder.Text)
    if($plan.Count -ne 3 -or [IO.Path]::GetFileName($plan[0].File) -ne '예배순서C.pptx' -or [IO.Path]::GetFileName($plan[1].File) -ne '찬송가B.pptx'){throw 'Plan ignored template selection'}
    $originalFolder=$b.Folder.Text
    $b.Folder.Text=$testFolder
    if($b.Template.Items.Count -ne 0 -or $row.Template -ne '예배순서C.pptx'){throw 'Folder refresh changed saved selection'}
    $b.Folder.Text=$originalFolder
    if($b.Template.SelectedItem -ne '예배순서C.pptx' -or $b.BodyTemplate.SelectedItem -ne '찬송가B.pptx'){throw 'Folder restore lost selection'}
    $count=New-BulletinPresentation $service $b.Folder.Text (Join-Path $testFolder 'selected-templates.pptx')
    if($count -ne 3){throw 'Selected templates generation failed'}
    $script:bulletinWindow.UpdateLayout()
    $shot=[Windows.Media.Imaging.RenderTargetBitmap]::new(1160,850,96,96,[Windows.Media.PixelFormats]::Pbgra32);$shot.Render($script:bulletinWindow)
    $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new();$encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($shot))
    $stream=[IO.File]::Create((Join-Path $testFolder 'picker.png'));try{$encoder.Save($stream)}finally{$stream.Dispose()}
    'PASS: 35 templates, independent title/body selection, apply persistence, folder refresh, selected-template PPT generation'
    Write-Output ('OUTPUT '+$testFolder)
}finally{$script:bulletinIgnoreUnsavedPrompt=$true;if($script:bulletinWindow){$script:bulletinWindow.Close()};$window.Close()}
