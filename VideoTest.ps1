$ErrorActionPreference = 'Stop'
$code = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WorshipPresenter.ps1')).Replace('[void]$window.ShowDialog()', '')
$code = $code.Replace('$PSScriptRoot', ("'" + $PSScriptRoot.Replace("'", "''") + "'"))
. ([scriptblock]::Create($code))
Add-Type @"
using System;
using System.IO;
public static class TestAvi {
 static void Four(BinaryWriter w, string s) { w.Write(System.Text.Encoding.ASCII.GetBytes(s)); }
 static long Begin(BinaryWriter w,string tag) { Four(w,tag); long p=w.BaseStream.Position; w.Write(0); return p; }
 static void End(BinaryWriter w,long p) { long e=w.BaseStream.Position; w.BaseStream.Position=p; w.Write((int)(e-p-4)); w.BaseStream.Position=e; if((e&1)!=0)w.Write((byte)0); }
 public static void Write(string path) {
 using(var w=new BinaryWriter(File.Create(path))) {
 long riff=Begin(w,"RIFF"); Four(w,"AVI ");
 long hdrl=Begin(w,"LIST"); Four(w,"hdrl");
 long avih=Begin(w,"avih");
 foreach(int x in new int[]{100000,92160,0,0,40,0,1,9216,64,48,0,0,0,0})w.Write(x);
 End(w,avih);
 long strl=Begin(w,"LIST"); Four(w,"strl");
 long strh=Begin(w,"strh"); Four(w,"vids"); Four(w,"DIB ");
 w.Write(0);w.Write((short)0);w.Write((short)0);
 foreach(int x in new int[]{0,1,10,0,40,9216,-1,0})w.Write(x);
 w.Write((short)0);w.Write((short)0);w.Write((short)64);w.Write((short)48);End(w,strh);
 long strf=Begin(w,"strf");w.Write(40);w.Write(64);w.Write(48);w.Write((short)1);w.Write((short)24);
 foreach(int x in new int[]{0,9216,0,0,0,0})w.Write(x);End(w,strf);End(w,strl);End(w,hdrl);
 long movi=Begin(w,"LIST");Four(w,"movi");
 for(int f=0;f<40;f++){long c=Begin(w,"00db");for(int p=0;p<3072;p++){w.Write((byte)(f*6));w.Write((byte)120);w.Write((byte)200);}End(w,c);}
 End(w,movi);End(w,riff);
 }
 }
}
"@
try {
    $path = Join-Path $script:cache 'playback.avi'
    [TestAvi]::Write($path)
    Import-Videos @($path)
    if ($activeDocument.Kind -ne 'Videos' -or $slides.Count -ne 1 -or $output) { throw 'Video import failed' }
    $window.Show()
    $ui.Show.RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    if (!$videoPlayer -or $output.Content -isnot [Windows.Controls.MediaElement]) { throw 'Video output not created' }
    $frame = New-Object Windows.Threading.DispatcherFrame
    $timer = New-Object Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromSeconds(2)
    $timer.Add_Tick({ param($sender,$e) $sender.Stop(); $frame.Continue = $false })
    $timer.Start()
    [Windows.Threading.Dispatcher]::PushFrame($frame)
    if (!$videoPlayer.NaturalDuration.HasTimeSpan -or !$videoPlayer.HasVideo -or $videoPlayer.Position.TotalSeconds -le 0) { throw "Video did not decode/play: $($ui.Status.Text)" }
    Set-VideoPlayback 'Pause'
    if ($videoPlaying) { throw 'Pause failed' }
    Set-VideoPlayback 'Restart'
    if (!$videoPlaying -or $videoPlayer.Position.TotalSeconds -gt 1) { throw 'Restart failed' }
    $player = $videoPlayer
    Import-Videos @($path)
    if ($videoPlayer -ne $player) { throw 'Tab import interrupted playback' }
    $ui.Black.RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    if (!$videoPlayer.IsMuted -or $videoPlayer.Visibility -ne 'Hidden') { throw 'Video blackout failed' }
    $ui.Black.RaiseEvent((New-Object Windows.RoutedEventArgs([Windows.Controls.Button]::ClickEvent)))
    if ($videoPlayer.IsMuted -or $videoPlayer.Visibility -ne 'Visible') { throw 'Video blackout restore failed' }
    $image = Join-Path $script:cache 'still.png'
    $encoder = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $bitmap = [Windows.Media.Imaging.BitmapSource]::Create(1,1,96,96,[Windows.Media.PixelFormats]::Bgr24,$null,[byte[]]@(0,0,255,0),4)
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream = [IO.File]::Create($image)
    try { $encoder.Save($stream) } finally { $stream.Dispose() }
    Import-Images @($image) -NewTab
    Update-Output
    if ($videoPlayer -or $output.Content -isnot [Windows.Controls.Image]) { throw 'Video-to-image switch failed' }
    'PASS: generated AVI decoded and played, pause, restart, tab preservation, blackout, image transition'
} finally {

    $window.Close()

}
