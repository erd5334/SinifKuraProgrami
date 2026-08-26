using MahApps.Metro.Controls;
using System.Linq;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Controls;
using System;
using System.IO;
using System.Windows.Media.Imaging;

namespace SinifKuraProgrami;

public partial class SpectatorWindow : MetroWindow
{
    public SpectatorWindow(SchoolSettings? settings = null)
    {
        InitializeComponent();
        SetSchoolSettings(settings ?? SchoolSettings.Load());
        txtDrawn.Visibility = Visibility.Collapsed;
        txtRemaining.Visibility = Visibility.Collapsed;
        TryLoadLogo();
    }

    public void SetSchoolSettings(SchoolSettings settings)
    {
        txtWelcome.Text = settings.GetEffectiveWelcomeMessage();
    }

    public void ShowOnTargetMonitor(int screenIndex)
    {
        try
        {
            var screens = System.Windows.Forms.Screen.AllScreens;
            if (screens.Length == 0)
            {
                this.Show();
                return;
            }

            System.Windows.Forms.Screen target = screens[0];
            if (screenIndex >= 0 && screenIndex < screens.Length)
            {
                target = screens[screenIndex];
            }
            else if (screens.Length > 1)
            {
                // Auto: pick first non-primary screen
                foreach (var screen in screens)
                {
                    if (!screen.Primary)
                    {
                        target = screen;
                        break;
                    }
                }
            }

            var workingArea = target.WorkingArea;

            // Get current DPI scaling factors from the main window (which is already loaded)
            double dpiScaleX = 1.0;
            double dpiScaleY = 1.0;

            var mainWindow = System.Windows.Application.Current.MainWindow;
            if (mainWindow != null)
            {
                var dpi = VisualTreeHelper.GetDpi(mainWindow);
                dpiScaleX = dpi.DpiScaleX;
                dpiScaleY = dpi.DpiScaleY;
            }

            // Set coordinates in logical (DIP) units by dividing physical pixels by DPI scale
            this.WindowStartupLocation = WindowStartupLocation.Manual;
            this.Left = workingArea.Left / dpiScaleX;
            this.Top = workingArea.Top / dpiScaleY;
            this.Width = workingArea.Width / dpiScaleX;
            this.Height = workingArea.Height / dpiScaleY;

            this.WindowStyle = WindowStyle.None;
            this.Topmost = true;

            // Show in Normal state first, then maximize for perfect borderless
            this.WindowState = WindowState.Normal;
            this.Show();
            this.WindowState = WindowState.Maximized;
        }
        catch (Exception)
        {
            this.Show();
        }
    }
    private void TryLoadLogo()
    {
        string[] resourcePaths = { "pack://application:,,,/Assets/logo.png", "pack://application:,,,/logo.png" };
        foreach (var uriStr in resourcePaths)
        {
            try
            {
                var resourceUri = new Uri(uriStr, UriKind.Absolute);
                var streamInfo = Application.GetResourceStream(resourceUri);
                if (streamInfo != null)
                {
                    var bmp = new BitmapImage();
                    bmp.BeginInit();
                    bmp.StreamSource = streamInfo.Stream;
                    bmp.CacheOption = BitmapCacheOption.OnLoad;
                    bmp.EndInit();
                    logoImage.Source = bmp;
                    logoImage.Visibility = Visibility.Visible;
                    return;
                }
            }
            catch { }
        }

        string[] filePaths = {
            System.IO.Path.Combine(AppContext.BaseDirectory, "Assets", "logo.png"),
            System.IO.Path.Combine(AppContext.BaseDirectory, "logo.png")
        };
        foreach (var path in filePaths)
        {
            try
            {
                if (File.Exists(path))
                {
                    var bmp = new BitmapImage();
                    bmp.BeginInit();
                    bmp.UriSource = new Uri(path, UriKind.Absolute);
                    bmp.CacheOption = BitmapCacheOption.OnLoad;
                    bmp.EndInit();
                    logoImage.Source = bmp;
                    logoImage.Visibility = Visibility.Visible;
                    return;
                }
            }
            catch { }
        }

        logoImage.Visibility = Visibility.Collapsed;
    }

    public void UpdateLive(string message, int drawn, int remaining)
    {
        txtLive.Text = message;
        txtDrawn.Text = drawn.ToString();
        txtRemaining.Text = remaining.ToString();
    }

    public void TriggerConfetti()
    {
        var canvas = (Canvas)FindName("confettiLayerSpectator");
        if (canvas == null) return;
        var rnd = new System.Random();
        for (int i = 0; i < 40; i++)
        {
            var rect = new System.Windows.Shapes.Rectangle
            {
                Width = 8,
                Height = 14,
                Fill = new SolidColorBrush(Color.FromRgb((byte)rnd.Next(50, 255), (byte)rnd.Next(50, 255), (byte)rnd.Next(50, 255)))
            };
            Canvas.SetLeft(rect, rnd.Next(0, (int)ActualWidth - 20));
            Canvas.SetTop(rect, -20);
            canvas.Children.Add(rect);

            var drop = new DoubleAnimation { From = -20, To = ActualHeight + 50, Duration = TimeSpan.FromMilliseconds(2000 + rnd.Next(1000)), EasingFunction = new QuadraticEase { EasingMode = EasingMode.EaseIn } };
            var fade = new DoubleAnimation { From = 1.0, To = 0.0, BeginTime = TimeSpan.FromMilliseconds(1800), Duration = TimeSpan.FromMilliseconds(800) };
            rect.BeginAnimation(Canvas.TopProperty, drop);
            rect.BeginAnimation(UIElement.OpacityProperty, fade);
        }
        var cleanup = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(3.5) };
        cleanup.Tick += (s, e) => { canvas.Children.Clear(); ((System.Windows.Threading.DispatcherTimer)s!).Stop(); };
        cleanup.Start();
    }

    public void ShowWelcome()
    {
        txtWelcome.Visibility = Visibility.Visible;
        statsPanel.Visibility = Visibility.Collapsed;
        if (classSummaryList != null) classSummaryList.Visibility = Visibility.Collapsed;
    }

    public void ShowStats(int total, int male, int female, string[] classNames)
    {
        statsPanel.Visibility = Visibility.Visible;
        txtTotal.Text = total.ToString();
        txtMale.Text = male.ToString();
        txtFemale.Text = female.ToString();
        // sınıf listesi üst bilgilendirme metnine yazılmıyor artık, canlı özetler kullanılıyor
    }

    public void ShowClassSummaries(System.Collections.IEnumerable items)
    {
        if (classSummaryList == null) return;
        classSummaryList.ItemsSource = items;
        classSummaryList.Visibility = Visibility.Visible;
        txtWelcome.Visibility = Visibility.Collapsed;
        statsPanel.Visibility = Visibility.Collapsed;
    }
}


