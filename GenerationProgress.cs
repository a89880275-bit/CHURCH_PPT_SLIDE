using System;
using System.ComponentModel;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;

// An independent STA dispatcher keeps the animation moving during Office COM calls.
public sealed class WorshipGenerationProgress : IDisposable
{
    private Window window;
    private Thread thread;
    private bool finished;
    private Exception failure;
    private ProgressBar progressBar;
    private TextBlock detail;
    private readonly ManualResetEvent ready = new ManualResetEvent(false);

    public WorshipGenerationProgress(IntPtr owner, double left, double top)
        : this(owner, left, top, "PPT 생성 중…", "슬라이드를 만들고 미리보기를 준비하고 있습니다.")
    {
    }

    public WorshipGenerationProgress(IntPtr owner, double left, double top, string title, string message)
    {
        thread = new Thread(() => {
            try {
                window = new Window {
                    Title = title, Width = 380, Height = 170,
                    ResizeMode = ResizeMode.NoResize, WindowStyle = WindowStyle.None,
                    ShowInTaskbar = false, Left = left, Top = top,
                    Background = new SolidColorBrush(Color.FromRgb(25,37,54))
                };
                new WindowInteropHelper(window).Owner = owner;
                var panel = new StackPanel { Margin = new Thickness(28) };
                panel.Children.Add(new TextBlock {
                    Text = title, FontSize = 20, FontWeight = FontWeights.SemiBold,
                    Foreground = Brushes.White, Margin = new Thickness(0,0,0,12)
                });
                progressBar = new ProgressBar {
                    IsIndeterminate = true, Height = 6,
                    Foreground = new SolidColorBrush(Color.FromRgb(24,166,160))
                };
                panel.Children.Add(progressBar);
                detail = new TextBlock {
                    Text = message, FontSize = 12,
                    Foreground = new SolidColorBrush(Color.FromRgb(163,180,200)),
                    TextTrimming = TextTrimming.CharacterEllipsis,
                    Margin = new Thickness(0,12,0,0)
                };
                panel.Children.Add(detail);
                window.Content = panel;
                window.Closing += (s,e) => { if (!finished) e.Cancel = true; };
                window.Closed += (s,e) => Dispatcher.CurrentDispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
                window.Show();
                ready.Set();
                Dispatcher.Run();
            } catch (Exception ex) { failure = ex; ready.Set(); }
        });
        thread.IsBackground = true;
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        ready.WaitOne();
        if (failure != null) throw new InvalidOperationException("진행 표시 창을 열지 못했습니다.", failure);
    }

    public void Report(string message, int completed, int total)
    {
        if (window == null || window.Dispatcher.HasShutdownStarted) return;
        window.Dispatcher.BeginInvoke(new Action(() => {
            detail.Text = message;
            progressBar.IsIndeterminate = total <= 0;
            if (total > 0) {
                progressBar.Maximum = total;
                progressBar.Value = Math.Max(0, Math.Min(completed, total));
            }
        }));
    }

    public void Dispose()
    {
        if (window != null && !window.Dispatcher.HasShutdownStarted)
            window.Dispatcher.Invoke(new Action(() => { finished = true; window.Close(); }));
        thread.Join(2000);
        ready.Dispose();
    }
}
