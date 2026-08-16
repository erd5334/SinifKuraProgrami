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
    public SpectatorWindow()
    {
        InitializeComponent();
        txtWelcome.Text = "ÇAY İLKOKULU\n2025-2026 Eğitim Öğretim Yılı\nAnasınıfı Şube Belirleme Kurasına Hoş Geldiniz.\nKura Çekimi Birazdan Başlayacaktır.";
        txtDrawn.Visibility = Visibility.Collapsed;
        txtRemaining.Visibility = Visibility.Collapsed;
        TryLoadLogo();
    }
 private void TryLoadLogo()
    {
        try
        {
            // Önce Resource (Build Action: Resource) dene
            var resourceUri = new Uri("pack://application:,,,/Assets/logo.png", UriKind.Absolute);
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
        catch { /* ignore */ }

        try
        {
            // Çıkış klasörü (Build Action: Content, Copy to Output: Copy always/if newer)
            var path = System.IO.Path.Combine(AppContext.BaseDirectory, "Assets", "logo.png");
            if (File.Exists(path))
            {
                logoImage.Source = new BitmapImage(new Uri(path));
                logoImage.Visibility = Visibility.Visible;
                return;
            }
        }
        catch { /* ignore */ }

        // Bulunamazsa gizle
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


