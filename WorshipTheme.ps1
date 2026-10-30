# Presentation-only resources shared by every WPF window.
if (![Windows.Application]::Current) {
    $themeApplication = [Windows.Application]::new()
    $themeApplication.ShutdownMode = 'OnExplicitShutdown'
}
if (![Windows.Application]::Current.Resources.Contains('WorshipThemeLoaded')) {
    $themeStream = [IO.File]::OpenRead((Join-Path $PSScriptRoot 'WorshipTheme.xaml'))
    try { $themeResources = [Windows.Markup.XamlReader]::Load($themeStream) }
    finally { $themeStream.Dispose() }
    [Windows.Application]::Current.Resources.MergedDictionaries.Add($themeResources)
}
