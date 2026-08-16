using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using ClosedXML.Excel;
using System.Collections.Specialized;
using System.Text.Json;
using System.IO;
using System.Windows.Media;
using System.Windows.Media.Animation;
using MahApps.Metro.Controls;
using ControlzEx.Theming;
using QRCoder;
using System.Printing;
using System.Windows.Media.Imaging;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using QuestPDF.Drawing;
using Xceed.Words.NET;
using Xceed.Document.NET;
using Font = Xceed.Document.NET.Font;
using Run = Xceed.Document.NET.Run;
using Paragraph = Xceed.Document.NET.Paragraph;
using MediaColor = System.Windows.Media.Color;
using System.Data;


namespace SinifKuraProgrami;

public enum Gender
{
    Unknown = 0,
    Male = 1,
    Female = 2
}

public sealed class Student
{
    public string Tc { get; set; } = string.Empty;
    public string FullName { get; set; } = string.Empty;
    public Gender Gender { get; set; } = Gender.Unknown;
    public int AgeMonths { get; set; }

    public string GenderText => Gender switch
    {
        Gender.Male => "Erkek",
        Gender.Female => "Kız",
        _ => "-"
    };
}

public sealed class ClassGroup : INotifyPropertyChanged
{
    public string Name { get; set; } = string.Empty;
    public string TeacherName { get; set; } = string.Empty;
    public ObservableCollection<Student> Members { get; } = new();

    public double AverageAgeMonths => Members.Count == 0 ? 0 : Members.Average(s => s.AgeMonths);
    public int MaleCount => Members.Count(s => s.Gender == Gender.Male);
    public int FemaleCount => Members.Count(s => s.Gender == Gender.Female);

    public event PropertyChangedEventHandler? PropertyChanged;

    public ClassGroup()
    {
        Members.CollectionChanged += OnMembersChanged;
    }

    private void OnMembersChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        // Üyeler değiştiğinde türetilmiş özellikleri bildir
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(AverageAgeMonths)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(MaleCount)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(FemaleCount)));
    }
}

// Kural modelleri
public sealed class PinRule
{
    public string Tc { get; set; } = string.Empty;
    public string ClassName { get; set; } = string.Empty;
}

public sealed class GroupLimitRule
{
    public string Name { get; set; } = string.Empty; // Açıklama amaçlı
    public List<string> Tcs { get; set; } = new();
    public int MaxPerClass { get; set; } = 1;
}

public sealed class PreferenceRule
{
    public string Tc { get; set; } = string.Empty;
    public string? PreferClass { get; set; }
    public List<string>? AvoidClasses { get; set; }
    public double Weight { get; set; } = 2.0; // puanlama ağırlığı
    // UI kolaylığı için
    public string AvoidComma
    {
        get => AvoidClasses == null ? string.Empty : string.Join(",", AvoidClasses);
        set => AvoidClasses = string.IsNullOrWhiteSpace(value) ? new List<string>() : value.Split(',').Select(s => s.Trim()).Where(s => s.Length > 0).ToList();
    }
}

public sealed class ConstraintConfig
{
    public List<PinRule> Pins { get; set; } = new();
    public List<GroupLimitRule> GroupLimits { get; set; } = new();
    public List<PreferenceRule> Preferences { get; set; } = new();
    public List<List<string>> Siblings { get; set; } = new(); // aynı listedekiler aynı sınıfa düşmesin
}

/// <summary>
/// Interaction logic for MainWindow.xaml
/// </summary>
public partial class MainWindow : MetroWindow, INotifyPropertyChanged
{
    private readonly Random _random = new();
    private readonly DispatcherTimer _drawTimer;

    // XAML kontrolleri için referanslar (auto-generated alanlara bağlı kalmamak için)
    private DatePicker? _dpReferenceDate;
    private Button? _btnStart;
    private Button? _btnStop;
    private TextBlock? _txtLiveDisplay;
    private TextBox? _txtClassNames;

    public ObservableCollection<Student> Students { get; } = new();
    public ObservableCollection<ClassGroup> Classes { get; } = new();
    public ObservableCollection<Student> DrawnStudents { get; } = new();

    // Öğrenci sayıları (başlık için)
    public int TotalStudents => Students.Count;
    public int TotalMaleStudents => Students.Count(s => s.Gender == Gender.Male);
    public int TotalFemaleStudents => Students.Count(s => s.Gender == Gender.Female);

    // Kurallar
    private ConstraintConfig? _constraints;
    private string? _lastImportDirectory;

    // Ayarlar paneli state
    private bool _isSettingsOpen;
    public bool IsSettingsOpen
    {
        get => _isSettingsOpen;
        set
        {
            _isSettingsOpen = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsSettingsOpen)));
        }
    }

    // Sunum modu
    private bool _isPresentation;
    public bool IsPresentation
    {
        get => _isPresentation;
        set
        {
            _isPresentation = value;
            var bg = _isPresentation ? new SolidColorBrush(MediaColor.FromRgb(17,24,39)) : new SolidColorBrush(MediaColor.FromRgb(248,249,251));
            Background = bg;
            if (_txtLiveDisplay != null)
            {
                _txtLiveDisplay.Foreground = _isPresentation ? Brushes.White : (Brush)new BrushConverter().ConvertFromString("#1F6FEB")!;
            }
        }
    }

    private CheckBox? _chkConfetti;
    public bool UseConfetti => _chkConfetti?.IsChecked ?? false;

    // Responsive: kompakt mod
    private bool _isCompact;
    public bool IsCompact
    {
        get => _isCompact;
        set { _isCompact = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsCompact))); }
    }

    private readonly SchoolSettings _schoolSettings = SchoolSettings.Load();
    public ObservableCollection<TeacherInfo> EditableTeachers { get; private set; } = new();

    // Okul ayarları için property'ler
    public string SchoolName
    {
        get => _schoolSettings.SchoolName;
        set { _schoolSettings.SchoolName = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(SchoolName))); }
    }

    public string PrincipalName
    {
        get => _schoolSettings.PrincipalName;
        set { _schoolSettings.PrincipalName = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(PrincipalName))); }
    }

    public string TeacherTitle
    {
        get => _schoolSettings.TeacherTitle;
        set { _schoolSettings.TeacherTitle = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(TeacherTitle))); }
    }

    public string MeetingLocation
    {
        get => _schoolSettings.MeetingLocation;
        set { _schoolSettings.MeetingLocation = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(MeetingLocation))); }
    }

    public int DefaultMeetingDaysAfter
    {
        get => _schoolSettings.DefaultMeetingDaysAfter;
        set { _schoolSettings.DefaultMeetingDaysAfter = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(DefaultMeetingDaysAfter))); }
    }

    public string DefaultTemplateName
    {
        get => _schoolSettings.DefaultTemplateName;
        set { _schoolSettings.DefaultTemplateName = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(DefaultTemplateName))); }
    }

    // Seyirci penceresi
    private SpectatorWindow? _spectator;
    private bool _isCountingDown;
    private System.Threading.CancellationTokenSource? _countdownCts;
    private string? _lastAssignedClassName;

    private bool _isDrawing;
    public bool IsDrawing
    {
        get => _isDrawing;
        set
        {
            _isDrawing = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsDrawing)));
            if (_isDrawing) IsSettingsOpen = false; // çekilişte ayarları gizle
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    public MainWindow()
    {
        InitializeComponent();

        // Öğretmen listesini yükle
        if (_schoolSettings.Teachers != null)
        {
            foreach (var teacher in _schoolSettings.Teachers)
            {
                EditableTeachers.Add(teacher);
            }
        }

        // 5 saniyede bir kura (varsayılan)
        _drawTimer = new DispatcherTimer
        {
            Interval = TimeSpan.FromSeconds(5),
        };
        _drawTimer.Tick += (s, e) => DrawOne();

        // XAML elemanlarını bul ve başlat
        _dpReferenceDate = (DatePicker)FindName("dpReferenceDate");
        _btnStart = (Button)FindName("btnStart");
        _btnStop = (Button)FindName("btnStop");
        _txtLiveDisplay = (TextBlock)FindName("txtLiveDisplay");
        _txtClassNames = (TextBox)FindName("txtClassNames");
        _chkConfetti = (CheckBox)FindName("chkConfetti");
        if (_txtClassNames != null && string.IsNullOrWhiteSpace(_txtClassNames.Text))
        {
            _txtClassNames.Text = "Anasınıfı A,Anasınıfı B,Anasınıfı C,Anasınıfı D";
        }
        var txtInterval = (TextBox)FindName("txtIntervalSeconds");
        if (txtInterval != null && int.TryParse(txtInterval.Text, out var sec) && sec > 0)
        {
            _drawTimer.Interval = TimeSpan.FromSeconds(sec);
        }

        if (_dpReferenceDate != null)
        {
            _dpReferenceDate.SelectedDate = new DateTime(2025,09,30);
        }

        // Tema seçimlerini varsayılanla başlat
        var baseCmb = (ComboBox?)FindName("cmbBaseTheme");
        var accentCmb = (ComboBox?)FindName("cmbAccent");
        if (baseCmb != null && baseCmb.SelectedIndex < 0) baseCmb.SelectedIndex = 0; // Light
        if (accentCmb != null && accentCmb.SelectedIndex < 0) accentCmb.SelectedIndex = 0; // Blue

        // Öğrenci listesi değiştikçe üst başlık sayıları ve seyirci ekranı güncellensin
        Students.CollectionChanged += (_, __) => { NotifyStudentCountsChanged(); UpdateSpectatorStats(); };
        // Sınıf listesi değiştikçe de seyirci ekranı güncellensin
        Classes.CollectionChanged += (_, __) => { UpdateSpectatorStats(); };

        // Düzenlenebilir tercih listesi init
        EditablePreferences = new ObservableCollection<PreferenceRule>();

        // Responsive: genişliğe göre kompakt mod
        SizeChanged += (_, __) => { IsCompact = ActualWidth < 1400; };
        IsCompact = ActualWidth < 1400;

        LoadLetterTemplates();
    }

    private void NotifyStudentCountsChanged()
    {
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(TotalStudents)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(TotalMaleStudents)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(TotalFemaleStudents)));
    }

    private IEnumerable<string> GetConfiguredClassNames()
    {
        var raw = _txtClassNames?.Text ?? string.Empty;
        return raw
            .Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(s => s.Trim())
            .Where(s => s.Length > 0)
            .Distinct();
    }

    private void UpdateSpectatorStats()
    {
        if (_spectator == null) return;
        var total = Students.Count + Classes.SelectMany(c => c.Members).Count();
        var male = Students.Count(s => s.Gender == Gender.Male) + Classes.Sum(c => c.MaleCount);
        var female = Students.Count(s => s.Gender == Gender.Female) + Classes.Sum(c => c.FemaleCount);
        var classNames = (Classes.Any() ? Classes.Select(c => c.Name) : GetConfiguredClassNames()).ToArray();
        _spectator.ShowStats(total, male, female, classNames);
    }

    // UI için düzenlenebilir tercih listesi
    public ObservableCollection<PreferenceRule> EditablePreferences { get; private set; }
    public ObservableCollection<PinRule> EditablePins { get; private set; } = new();
    public ObservableCollection<GroupLimitRuleEditable> EditableGroupLimits { get; private set; } = new();
    public ObservableCollection<SiblingsEditable> EditableSiblings { get; private set; } = new();

    // Ağırlıklar
    public double GenderWeight { get; set; } = 1.0;
    public double AgeWeight { get; set; } = 1.0;
    public double SizeWeight { get; set; } = 0.1;
    public double PreferenceWeight { get; set; } = 2.0;

    public sealed class GroupLimitRuleEditable
    {
        public string Name { get; set; } = string.Empty;
        public string TcsComma { get; set; } = string.Empty;
        public int MaxPerClass { get; set; } = 1;
    }

    public sealed class SiblingsEditable
    {
        public string TcsComma { get; set; } = string.Empty;
    }



    public sealed class TeacherInfo
    {
        public string ClassName { get; set; } = string.Empty;
        public string TeacherName { get; set; } = string.Empty;
    }

    public sealed class SchoolSettings
    {
        public string SchoolName { get; set; } = "ÇAY İLKOKULU";
        public string PrincipalName { get; set; } = "Okul Müdürü";
        public string TeacherTitle { get; set; } = "Sınıf Öğretmeni";
        public string MeetingLocation { get; set; } = "Konferans Salonu";
        public int DefaultMeetingDaysAfter { get; set; } = 7;
        public string DefaultTemplateName { get; set; } = "Resmi";
        public ObservableCollection<TeacherInfo> Teachers { get; set; } = new()
        {
            new TeacherInfo { ClassName = "Anasınıfı A", TeacherName = "Aygün Aydın" },
            new TeacherInfo { ClassName = "Anasınıfı B", TeacherName = "Emine Barış" },
            new TeacherInfo { ClassName = "Anasınıfı C", TeacherName = "Nevin Şengül Topal" },
            new TeacherInfo { ClassName = "Anasınıfı D", TeacherName = "Vildan Hacıoğlu" }
        };

        public static SchoolSettings Load()
        {
            try
            {
                var path = System.IO.Path.Combine(AppContext.BaseDirectory, "okul_ayarlar.json");
                if (System.IO.File.Exists(path))
                {
                    var json = System.IO.File.ReadAllText(path);
                    var settings = System.Text.Json.JsonSerializer.Deserialize<SchoolSettings>(json) ?? new SchoolSettings();
                    // Öğretmen listesini ObservableCollection'a dönüştür
                    if (settings.Teachers == null)
                    {
                        settings.Teachers = new ObservableCollection<TeacherInfo>();
                    }
                    else if (settings.Teachers is not ObservableCollection<TeacherInfo>)
                    {
                        var list = settings.Teachers.ToList();
                        settings.Teachers = new ObservableCollection<TeacherInfo>(list);
                    }
                    return settings;
                }
            }
            catch { }
            return new SchoolSettings();
        }

        public void Save()
        {
            try
            {
                var path = System.IO.Path.Combine(AppContext.BaseDirectory, "okul_ayarlar.json");
                var json = System.Text.Json.JsonSerializer.Serialize(this, new System.Text.Json.JsonSerializerOptions { 
                    WriteIndented = true,
                    Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                });
                System.IO.File.WriteAllText(path, json);
            }
            catch { }
        }
    }

    public sealed class ParentLetter
    {
        public string StudentName { get; set; } = string.Empty;
        public string ParentName { get; set; } = string.Empty;
        public string ClassName { get; set; } = string.Empty;
        public int ClassSize { get; set; }
        public string TeacherName { get; set; } = string.Empty;
        public int MaleCount { get; set; }
        public int FemaleCount { get; set; }
        public double AverageAge { get; set; }
        public DateTime MeetingDate { get; set; }
        public string PrincipalName { get; set; } = string.Empty;
        public string SchoolName { get; set; } = string.Empty;

        public string GenerateContent(string templateContent)
        {
            string content = templateContent;
            
            // Değişkenleri değiştir
            content = content.Replace("{StudentName}", StudentName);
            content = content.Replace("{StudentNamePossessive}", TurkceEkHelper.Ekle(StudentName, TurkceEkTuru.Iyelik));
            content = content.Replace("{ClassName}", ClassName);
            content = content.Replace("{TeacherName}", TeacherName);
            content = content.Replace("{TeacherNamePossessive}", TurkceEkHelper.Ekle(TeacherName, TurkceEkTuru.Iyelik));
            content = content.Replace("{SchoolName}", SchoolName);
            content = content.Replace("{PrincipalName}", PrincipalName);
            content = content.Replace("{ClassSize}", ClassSize.ToString());
            content = content.Replace("{CurrentYear}", DateTime.Now.Year.ToString());
            content = content.Replace("{NextYear}", (DateTime.Now.Year + 1).ToString());
            
            return content;
        }
    }

    private void SyncEditablePreferencesFromConfig()
    {
        EditablePreferences.Clear();
        if (_constraints?.Preferences != null)
            foreach (var p in _constraints.Preferences)
                EditablePreferences.Add(new PreferenceRule { Tc = p.Tc, PreferClass = p.PreferClass, AvoidClasses = p.AvoidClasses?.ToList() ?? new List<string>(), Weight = p.Weight });

        EditablePins.Clear();
        if (_constraints?.Pins != null)
            foreach (var pin in _constraints.Pins)
                EditablePins.Add(new PinRule { Tc = pin.Tc, ClassName = pin.ClassName });

        EditableGroupLimits.Clear();
        if (_constraints?.GroupLimits != null)
            foreach (var gl in _constraints.GroupLimits)
                EditableGroupLimits.Add(new GroupLimitRuleEditable { Name = gl.Name, TcsComma = string.Join(",", gl.Tcs), MaxPerClass = gl.MaxPerClass });

        EditableSiblings.Clear();
        if (_constraints?.Siblings != null)
            foreach (var sib in _constraints.Siblings)
                EditableSiblings.Add(new SiblingsEditable { TcsComma = string.Join(",", sib) });
    }

    private void SyncConfigFromEditablePreferences()
    {
        if (_constraints == null) _constraints = new ConstraintConfig();
        _constraints.Preferences = EditablePreferences.Select(p => new PreferenceRule
        {
            Tc = p.Tc,
            PreferClass = p.PreferClass,
            AvoidClasses = p.AvoidClasses?.ToList() ?? new List<string>(),
            Weight = p.Weight
        }).ToList();

        _constraints.Pins = EditablePins.Select(p => new PinRule { Tc = p.Tc, ClassName = p.ClassName }).ToList();
        _constraints.GroupLimits = EditableGroupLimits.Select(gl => new GroupLimitRule
        {
            Name = gl.Name,
            Tcs = gl.TcsComma.Split(',').Select(s => s.Trim()).Where(s => s.Length > 0).ToList(),
            MaxPerClass = gl.MaxPerClass
        }).ToList();
        _constraints.Siblings = EditableSiblings.Select(s => s.TcsComma.Split(',').Select(x => x.Trim()).Where(x => x.Length > 0).ToList()).ToList();
    }

    private void LoadConstraints(string? preferredDirectory)
    {
        try
        {
            string? path = null;
            if (!string.IsNullOrWhiteSpace(preferredDirectory))
            {
                var p = System.IO.Path.Combine(preferredDirectory!, "kurallar.json");
                if (System.IO.File.Exists(p)) path = p;
            }
            if (path == null)
            {
                var p2 = System.IO.Path.Combine(AppContext.BaseDirectory, "kurallar.json");
                if (System.IO.File.Exists(p2)) path = p2;
            }
            if (path == null)
            {
                _constraints = null;
                SyncEditablePreferencesFromConfig();
                return;
            }

            var json = System.IO.File.ReadAllText(path);
            var cfg = System.Text.Json.JsonSerializer.Deserialize<ConstraintConfig>(json, new System.Text.Json.JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            });
            _constraints = cfg;
            SyncEditablePreferencesFromConfig();
        }
        catch
        {
            _constraints = null;
            SyncEditablePreferencesFromConfig();
        }
    }

    // Excel içe aktarım (CSV veya XLSX desteği eklenebilir)
    private void OnImportExcelClick(object sender, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.OpenFileDialog
        {
            Filter = "Excel/CSV|*.xlsx;*.xls;*.csv|Tüm Dosyalar|*.*"
        };
        if (dlg.ShowDialog() != true) return;

        try
        {
            if (dlg.FileName.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
            {
                ImportFromCsv(dlg.FileName);
            }
            else
            {
                ImportFromXlsx(dlg.FileName);
            }
            Resequence();

            _lastImportDirectory = Path.GetDirectoryName(dlg.FileName);
            LoadConstraints(_lastImportDirectory);
            SyncEditablePreferencesFromConfig();

            // Seyirci ekranını anlık güncelle
            UpdateSpectatorStats();
            _spectator?.ShowWelcome();
            if (Students.Count > 0 || Classes.Any())
            {
                UpdateSpectatorStats();
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"İçe aktarım hatası: {ex.Message}");
        }
    }

    private void ImportFromCsv(string path)
    {
        var lines = System.IO.File.ReadAllLines(path);
        Students.Clear();
        foreach (var line in lines.Skip(1)) // başlık bekleniyor
        {
            var parts = line.Split(',');
            if (parts.Length < 4) continue;
            var tc = parts[0].Trim();
            var fullName = parts[1].Trim();
            var birthDateStr = parts[2].Trim();
            var genderStr = parts[3].Trim().ToLowerInvariant();

            if (!DateTime.TryParse(birthDateStr, out var birthDate)) continue;
            var refDate = _dpReferenceDate?.SelectedDate ?? new DateTime(2025, 9, 30);
            var ageMonths = (int)Math.Floor((refDate - birthDate).TotalDays / 30.4375);

            var gender = genderStr switch
            {
                "erkek" or "e" or "m" => Gender.Male,
                "kız" or "k" or "f" => Gender.Female,
                _ => Gender.Unknown
            };

            Students.Add(new Student { Tc = tc, FullName = fullName, Gender = gender, AgeMonths = ageMonths });
        }
        NotifyStudentCountsChanged();
    }

    private void ImportFromXlsx(string path)
    {
        using var workbook = new XLWorkbook(path);
        var worksheet = workbook.Worksheets.First();
        var rows = worksheet.RowsUsed().Skip(1); // başlık satırını atla

        Students.Clear();
        foreach (var row in rows)
        {
            try
            {
                var tc = row.Cell(1).GetString().Trim();
                var fullName = row.Cell(2).GetString().Trim();
                var birthDateStr = row.Cell(3).GetString().Trim();
                var genderStr = row.Cell(4).GetString().Trim().ToLowerInvariant();

                if (!DateTime.TryParse(birthDateStr, out var birthDate)) continue;
                var refDate = _dpReferenceDate?.SelectedDate ?? new DateTime(2025, 9, 30);
                var ageMonths = (int)Math.Floor((refDate - birthDate).TotalDays / 30.4375);

                var gender = genderStr switch
                {
                    "erkek" or "e" or "m" => Gender.Male,
                    "kız" or "k" or "f" => Gender.Female,
                    _ => Gender.Unknown
                };

                Students.Add(new Student { Tc = tc, FullName = fullName, Gender = gender, AgeMonths = ageMonths });
            }
            catch (Exception)
            {
                // Hatalı satırları atla
                continue;
            }
        }
        NotifyStudentCountsChanged();
    }

    private void Resequence()
    {
        // TCKN artık dışarıdan geliyor, sıralama yapmıyoruz
    }

    private void OnIntervalChanged(object sender, TextChangedEventArgs e)
    {
        // InitializeComponent sırasında tetiklenebilir; timer henüz yoksa çık
        if (_drawTimer == null) return;

        if (sender is TextBox tb)
        {
            // Ondalık saniye desteği (0.1 ve üzeri)
            var text = tb.Text?.Trim() ?? string.Empty;
            if (double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.CurrentCulture, out var sec) && sec > 0)
            {
                _drawTimer.Interval = TimeSpan.FromSeconds(sec);
            }
            else if (double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out sec) && sec > 0)
            {
                _drawTimer.Interval = TimeSpan.FromSeconds(sec);
            }
        }
    }

    private async void OnStartClick(object sender, RoutedEventArgs e)
    {
        if (Students.Count == 0)
        {
            MessageBox.Show("Önce öğrenci listesini içe aktarın.");
            return;
        }

        if (_isCountingDown || IsDrawing)
        {
            return;
        }
        
        // Başlatmadan önce süre değerini oku (double destekli)
        var tb = (TextBox)FindName("txtIntervalSeconds");
        if (tb != null)
        {
            var text = tb.Text?.Trim() ?? string.Empty;
            if (double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.CurrentCulture, out var sec) && sec > 0)
            {
                _drawTimer.Interval = TimeSpan.FromSeconds(sec);
            }
            else if (double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out sec) && sec > 0)
            {
                _drawTimer.Interval = TimeSpan.FromSeconds(sec);
            }
        }

        BuildClassGroups();
        UpdateSpectatorStats();
        if (_btnStart != null) _btnStart.IsEnabled = false;
        if (_btnStop != null) _btnStop.IsEnabled = true;

        // Seyirci ekranında karşılama ve istatistikleri gizle
        if (_spectator != null)
        {
            _spectator.ShowClassSummaries(Classes);
        }

        // 10'dan geriye sayım
        _isCountingDown = true;
        _countdownCts = new System.Threading.CancellationTokenSource();
        var canceled = await RunCountdownAsync(int.Parse(txtIntervalSeconds.Text),_countdownCts.Token);
        _isCountingDown = false;
        if (canceled)
        {
            if (_btnStart != null) _btnStart.IsEnabled = true;
            if (_btnStop != null) _btnStop.IsEnabled = false;
            return;
        }

        IsDrawing = true;
        _drawTimer.Start();
        // Seyirci: çekiliş başladığında karşılama ve istatistik panelini gizle, sınıf özetlerini göster
        _spectator?.ShowClassSummaries(Classes);
    }

    private void OnStopClick(object sender, RoutedEventArgs e)
    {

        if (_isCountingDown)
        {
            _countdownCts?.Cancel();
        }
        IsDrawing = false;
        if (_btnStart != null) _btnStart.IsEnabled = true;
        if (_btnStop != null) _btnStop.IsEnabled = false;
        _drawTimer.Stop();
    }

    private void OnClearClick(object sender, RoutedEventArgs e)
    {
        _drawTimer.Stop();
        IsDrawing = false;
        if (_txtLiveDisplay != null) _txtLiveDisplay.Text = string.Empty;
        Students.Clear();
        Classes.Clear();
        DrawnStudents.Clear();
        if (_btnStart != null) _btnStart.IsEnabled = true;
        if (_btnStop != null) _btnStop.IsEnabled = false;
        NotifyStudentCountsChanged();
        UpdateSpectatorStats();
    }

    private void OnExportResultsClick(object sender, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter = "Excel|*.xlsx|CSV|*.csv",
            FileName = $"kura_sonuc_{DateTime.Now:yyyyMMdd_HHmm}"
        };
        if (dlg.ShowDialog() != true) return;

        try
        {
            if (dlg.FileName.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
            {
                var lines = new List<string>();
                lines.Add("Sınıf,TCKN,Ad Soyad,Cinsiyet,Ay");
                foreach (var cls in Classes)
                {
                    foreach (var s in cls.Members)
                    {
                        lines.Add($"{cls.Name},{s.Tc},{s.FullName},{s.GenderText},{s.AgeMonths}");
                    }
                    // Özet satırı
                    lines.Add($"{cls.Name},TOPLAM,,E:{cls.MaleCount} K:{cls.FemaleCount},ORT:{Math.Round(cls.AverageAgeMonths)}");
                }
                System.IO.File.WriteAllLines(dlg.FileName, lines);
            }
            else
            {
                using var workbook = new XLWorkbook();

                // Her sınıf için ayrı sayfa
                foreach (var cls in Classes)
                {
                    var ws = workbook.Worksheets.Add(cls.Name);
                    ws.Cell(1, 1).Value = "TCKN";
                    ws.Cell(1, 2).Value = "Ad Soyad";
                    ws.Cell(1, 3).Value = "Cinsiyet";
                    ws.Cell(1, 4).Value = "Ay";

                    int row = 2;
                    foreach (var s in cls.Members)
                    {
                        ws.Cell(row, 1).Value = s.Tc;
                        ws.Cell(row, 2).Value = s.FullName;
                        ws.Cell(row, 3).Value = s.GenderText;
                        ws.Cell(row, 4).Value = s.AgeMonths;
                        row++;
                    }

                    // Özet satırı
                    ws.Cell(row + 1, 1).Value = "Özet";
                    ws.Cell(row + 1, 2).Value = $"Adet: {cls.Members.Count}";
                    ws.Cell(row + 1, 3).Value = $"Erkek: {cls.MaleCount} / Kız: {cls.FemaleCount}";
                    ws.Cell(row + 1, 4).Value = $"Ort. Ay: {Math.Round(cls.AverageAgeMonths)}";

                    ws.Columns().AdjustToContents();
                }

                // Özet sayfa
                var summary = workbook.Worksheets.Add("Özet");
                summary.Cell(1, 1).Value = "Sınıf";
                summary.Cell(1, 2).Value = "Adet";
                summary.Cell(1, 3).Value = "Erkek";
                summary.Cell(1, 4).Value = "Kız";
                summary.Cell(1, 5).Value = "Ort. Ay";

                int r = 2;
                foreach (var cls in Classes)
                {
                    summary.Cell(r, 1).Value = cls.Name;
                    summary.Cell(r, 2).Value = cls.Members.Count;
                    summary.Cell(r, 3).Value = cls.MaleCount;
                    summary.Cell(r, 4).Value = cls.FemaleCount;
                    summary.Cell(r, 5).Value = Math.Round(cls.AverageAgeMonths);
                    r++;
                }
                summary.Columns().AdjustToContents();

                workbook.SaveAs(dlg.FileName);
            }
            MessageBox.Show("Dışa aktarma tamamlandı.");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Dışa aktarma hatası: {ex.Message}");
        }
    }

    private void OnShuffleClick(object sender, RoutedEventArgs e)
    {
        var shuffled = Students.OrderBy(_ => _random.Next()).ToList();
        Students.Clear();
        foreach (var s in shuffled) Students.Add(s);
        Resequence();
        UpdateSpectatorStats();
    }

    private void DrawOne()
    {
        if (Students.Count == 0)
        {
            if (_txtLiveDisplay != null)
            {
                _txtLiveDisplay.Text = "Kura Tamamlandı, Katılan Herkese Teşekkür Ederiz.";
            }
            OnStopClick(this, new RoutedEventArgs());
            return;
        }

        // Kısıtlar: cinsiyet oranı ve yaş ortalaması dengeleme
        var nextStudentIndex = _random.Next(Students.Count);
        var student = Students[nextStudentIndex];

        var target = ChooseBestClassFor(student);
        if (target == null)
        {
            // sınıf yoksa oluşturmayı dene
            BuildClassGroups();
            target = Classes.FirstOrDefault();
        }

        target?.Members.Add(student);
        DrawnStudents.Add(student);
        Students.RemoveAt(nextStudentIndex);
        if (target != null) _lastAssignedClassName = target.Name;
        Resequence();
        NotifyStudentCountsChanged();

        if (_txtLiveDisplay != null)
        {
            _txtLiveDisplay.Text = $"Adı Soyadı: {ToUpperTurkish(student.FullName)}\nYerleştirildiği Sınıf: {ToUpperTurkish(target?.Name ?? string.Empty)}";
            // Animasyonlar
            var scaleAnim = new DoubleAnimation { From = 0.9, To = 1.1, Duration = TimeSpan.FromMilliseconds(220), AutoReverse = true };
            var translateAnim = new DoubleAnimation { From = -20, To = 0, Duration = TimeSpan.FromMilliseconds(300), EasingFunction = new CubicEase { EasingMode = EasingMode.EaseOut } };
            var fadeAnim = new DoubleAnimation { From = 0.0, To = 1.0, Duration = TimeSpan.FromMilliseconds(300) };

            var transformGroup = _txtLiveDisplay.RenderTransform as TransformGroup;
            if (transformGroup == null)
            {
                transformGroup = new TransformGroup();
                transformGroup.Children.Add(new ScaleTransform(1, 1));
                transformGroup.Children.Add(new TranslateTransform(0, 0));
                _txtLiveDisplay.RenderTransform = transformGroup;
                _txtLiveDisplay.RenderTransformOrigin = new System.Windows.Point(0.5, 0.5);
            }
            var scale = transformGroup.Children.OfType<ScaleTransform>().First();
            var translate = transformGroup.Children.OfType<TranslateTransform>().First();
            scale.BeginAnimation(ScaleTransform.ScaleXProperty, scaleAnim);
            scale.BeginAnimation(ScaleTransform.ScaleYProperty, scaleAnim);
            translate.BeginAnimation(TranslateTransform.YProperty, translateAnim);
            _txtLiveDisplay.BeginAnimation(TextBlock.OpacityProperty, fadeAnim);

            // Konfeti seçili ise
            if (UseConfetti)
            {
                TriggerConfetti();
                //Ses tercihe bağlı
                //System.Media.SystemSounds.Asterisk.Play();
            }
        }

        // Seyirci penceresini güncelle
        _spectator?.UpdateLive(_txtLiveDisplay?.Text ?? string.Empty, DrawnStudents.Count, Students.Count);
        // Konfeti seçili ise seyirci ekranında da
        if (UseConfetti)
        {
            _spectator?.TriggerConfetti();
        }
        // İstatistikleri de canlı güncelle
        UpdateSpectatorStats();
        // Sınıf özetlerini de her çekilişten sonra güncelle
        _spectator?.ShowClassSummaries(Classes);

        if (Students.Count == 0)
        {
            if (_txtLiveDisplay != null)
            {
                _txtLiveDisplay.Text = "Kura Tamamlandı, Katılan Herkese Teşekkür Ederiz.";
                // basit bitiş animasyonu
                var fadeIn = new DoubleAnimation { From = 0.0, To = 1.0, Duration = TimeSpan.FromMilliseconds(600) };
                _txtLiveDisplay.BeginAnimation(TextBlock.OpacityProperty, fadeIn);
            }
            _spectator?.UpdateLive(_txtLiveDisplay?.Text ?? string.Empty, DrawnStudents.Count, Students.Count);
            // Bitişte ekstra konfeti (seçili ise)
            if (UseConfetti)
            {
                TriggerConfetti();
                _spectator?.TriggerConfetti();
            }
            OnStopClick(this, new RoutedEventArgs());
        }
    }

    private void TriggerConfetti()
    {
        var canvas = (System.Windows.Controls.Canvas)FindName("confettiLayer");
        if (canvas == null) return;
        var rnd = new Random();
        for (int i = 0; i < 30; i++)
        {
            var rect = new System.Windows.Shapes.Rectangle
            {
                Width = 6,
                Height = 12,
                Fill = new SolidColorBrush(MediaColor.FromRgb((byte)rnd.Next(50, 255), (byte)rnd.Next(50, 255), (byte)rnd.Next(50, 255)))
            };
            Canvas.SetLeft(rect, rnd.Next(0, (int)ActualWidth - 20));
            Canvas.SetTop(rect, -20);
            canvas.Children.Add(rect);

            var drop = new DoubleAnimation { From = -20, To = 120, Duration = TimeSpan.FromMilliseconds(900 + rnd.Next(600)), EasingFunction = new QuadraticEase { EasingMode = EasingMode.EaseIn } };
            var fade = new DoubleAnimation { From = 1.0, To = 0.0, BeginTime = TimeSpan.FromMilliseconds(700), Duration = TimeSpan.FromMilliseconds(400) };
            rect.BeginAnimation(Canvas.TopProperty, drop);
            rect.BeginAnimation(UIElement.OpacityProperty, fade);
        }
        // Temizleme
        var cleanup = new DispatcherTimer { Interval = TimeSpan.FromSeconds(2) };
        cleanup.Tick += (s, e) => { canvas.Children.Clear(); ((DispatcherTimer)s!).Stop(); };
        cleanup.Start();
    }

    private async System.Threading.Tasks.Task<bool> RunCountdownAsync(int seconds, System.Threading.CancellationToken token)
    {
        try
        {
            // Başlangıç mesajı
            if (_txtLiveDisplay != null)
            {
                _txtLiveDisplay.Text = "Kura Başlıyor";
                var fade = new DoubleAnimation { From = 0.0, To = 1.0, Duration = TimeSpan.FromMilliseconds(400) };
                _txtLiveDisplay.BeginAnimation(TextBlock.OpacityProperty, fade);
            }
            _spectator?.UpdateLive("Kura Başlıyor", DrawnStudents.Count, Students.Count);
            await System.Threading.Tasks.Task.Delay(5000, token);

            for (int i = seconds; i >= 1; i--)
            {
                token.ThrowIfCancellationRequested();
                string text = i.ToString();
                if (_txtLiveDisplay != null)
                {
                    _txtLiveDisplay.Text = text;
                    var scaleAnim = new DoubleAnimation { From = 0.7, To = 1.2, Duration = TimeSpan.FromMilliseconds(350), AutoReverse = true };
                    var fadeAnim = new DoubleAnimation { From = 0.0, To = 1.0, Duration = TimeSpan.FromMilliseconds(250) };
                    var transformGroup = _txtLiveDisplay.RenderTransform as TransformGroup;
                    if (transformGroup == null)
                    {
                        transformGroup = new TransformGroup();
                        transformGroup.Children.Add(new ScaleTransform(1, 1));
                        transformGroup.Children.Add(new TranslateTransform(0, 0));
                        _txtLiveDisplay.RenderTransform = transformGroup;
                        _txtLiveDisplay.RenderTransformOrigin = new System.Windows.Point(0.5, 0.5);
                    }
                    var scale = transformGroup.Children.OfType<ScaleTransform>().First();
                    scale.BeginAnimation(ScaleTransform.ScaleXProperty, scaleAnim);
                    scale.BeginAnimation(ScaleTransform.ScaleYProperty, scaleAnim);
                    _txtLiveDisplay.BeginAnimation(TextBlock.OpacityProperty, fadeAnim);
                }
                _spectator?.UpdateLive(text, DrawnStudents.Count, Students.Count);
                await System.Threading.Tasks.Task.Delay(1000, token);
            }
            return false; // iptal edilmedi
        }
        catch (System.OperationCanceledException)
        {
            return true; // iptal edildi
        }
    }

    private ClassGroup? ChooseBestClassFor(Student student)
    {
        if (Classes.Count == 0) return null;

        // Pinned kuralı
        var pin = _constraints?.Pins.FirstOrDefault(p => p.Tc == student.Tc);
        if (pin != null)
        {
            var pinned = Classes.FirstOrDefault(c => string.Equals(c.Name, pin.ClassName, StringComparison.OrdinalIgnoreCase));
            if (pinned != null) return pinned;
        }

        // Hedef: cinsiyet dağılımını koru ve yaş ortalamasını yakın tut
        var allMembers = Classes.SelectMany(c => c.Members).ToList();
        double globalAvgAge = allMembers.Count > 0 ? allMembers.Average(s => (double)s.AgeMonths) : student.AgeMonths;

        // Global cinsiyet hedefleri
        int totalMale = Classes.Sum(c => c.MaleCount) + Students.Count(s => s.Gender == Gender.Male);
        int totalFemale = Classes.Sum(c => c.FemaleCount) + Students.Count(s => s.Gender == Gender.Female);
        int classCount = Classes.Count;

        double targetMalePerClass = totalMale / (double)classCount;
        double targetFemalePerClass = totalFemale / (double)classCount;

        ClassGroup? best = null;
        double bestScore = double.NegativeInfinity;
        int bestMembersCount = int.MaxValue;
        const double eps = 1e-6;

        int startIndex = _random.Next(classCount);
        for (int step = 0; step < classCount; step++)
        {
            var cls = Classes[(startIndex + step) % classCount];

            int projectedMale = cls.MaleCount + (student.Gender == Gender.Male ? 1 : 0);
            int projectedFemale = cls.FemaleCount + (student.Gender == Gender.Female ? 1 : 0);

            double maleGap = targetMalePerClass - projectedMale;
            double femaleGap = targetFemalePerClass - projectedFemale;

            double currentAvg = cls.AverageAgeMonths;
            if (currentAvg == 0 && cls.Members.Count == 0) currentAvg = globalAvgAge;
            double projectedAvg = ((currentAvg * cls.Members.Count) + student.AgeMonths) / Math.Max(1, cls.Members.Count + 1);
            double agePenalty = -Math.Abs(projectedAvg - globalAvgAge);

            double sizeBias = -cls.Members.Count * SizeWeight; // ağırlıklı

            double genderScore = 0;
            if (student.Gender == Gender.Male) genderScore = maleGap; else if (student.Gender == Gender.Female) genderScore = femaleGap;

            double totalScore = (genderScore * GenderWeight) + (agePenalty * AgeWeight) + sizeBias;

            // Ardışık aynı sınıfı engelle: eğer bir önceki atama bu sınıfa yapıldıysa ve birden fazla sınıf varsa diskalifiye et
            if (classCount > 1 && string.Equals(cls.Name, _lastAssignedClassName, StringComparison.OrdinalIgnoreCase))
            {
                totalScore = double.NegativeInfinity;
            }

            // GroupLimit kuralları
            if (_constraints?.GroupLimits != null && _constraints.GroupLimits.Count > 0)
            {
                foreach (var gl in _constraints.GroupLimits)
                {
                    if (gl.Tcs.Contains(student.Tc))
                    {
                        int inClass = cls.Members.Count(m => gl.Tcs.Contains(m.Tc));
                        if (inClass >= gl.MaxPerClass)
                        {
                            totalScore = double.NegativeInfinity;
                            break;
                        }
                    }
                }
            }

            // Kardeş/akraba ayrımı
            if (_constraints?.Siblings != null)
            {
                foreach (var grp in _constraints.Siblings)
                {
                    if (grp.Contains(student.Tc))
                    {
                        int inClass = cls.Members.Count(m => grp.Contains(m.Tc));
                        if (inClass > 0)
                        {
                            totalScore -= 5 * PreferenceWeight;
                        }
                    }
                }
            }

            // Tercihler
            var pref = _constraints?.Preferences.FirstOrDefault(p => p.Tc == student.Tc);
            if (pref != null)
            {
                if (!string.IsNullOrWhiteSpace(pref.PreferClass) && string.Equals(pref.PreferClass, cls.Name, StringComparison.OrdinalIgnoreCase))
                    totalScore += Math.Abs(pref.Weight) * PreferenceWeight;
                if (pref.AvoidClasses != null && pref.AvoidClasses.Any(an => string.Equals(an, cls.Name, StringComparison.OrdinalIgnoreCase)))
                    totalScore -= Math.Abs(pref.Weight) * PreferenceWeight;
            }

            if (totalScore > bestScore + eps)
            {
                bestScore = totalScore;
                best = cls;
                bestMembersCount = cls.Members.Count;
            }
            else if (Math.Abs(totalScore - bestScore) <= eps)
            {
                if (cls.Members.Count < bestMembersCount)
                {
                    best = cls;
                    bestMembersCount = cls.Members.Count;
                }
                else if (cls.Members.Count == bestMembersCount)
                {
                    if (_random.NextDouble() < 0.5)
                    {
                        best = cls;
                        bestMembersCount = cls.Members.Count;
                    }
                }
            }
        }

        return best;
    }

    private void BuildClassGroups()
    {
        Classes.Clear();
        var names = GetConfiguredClassNames().ToList();

        foreach (var n in names)
        {
            var teacherName = _schoolSettings.Teachers
                .FirstOrDefault(t => t.ClassName == n)?.TeacherName ?? string.Empty;
            Classes.Add(new ClassGroup { Name = n, TeacherName = teacherName });
        }

        if (Classes.Count == 0)
        {
            // Varsayılan sınıflar
            var defaults = new[] { "Anasınıfı A", "Anasınıfı B", "Anasınıfı C", "Anasınıfı D" };
            foreach (var dn in defaults)
            {
                var teacherName = _schoolSettings.Teachers
                    .FirstOrDefault(t => t.ClassName == dn)?.TeacherName ?? string.Empty;
                Classes.Add(new ClassGroup { Name = dn, TeacherName = teacherName });
            }
        }
    }

    private static string ToUpperTurkish(string input)
    {
        return input
            .Replace('i', 'İ')
            .Replace('ı', 'I')
            .ToUpper(new System.Globalization.CultureInfo("tr-TR"));
    }

    private void OnToggleFullscreenClick(object sender, RoutedEventArgs e)
    {
        if (WindowState == WindowState.Maximized && WindowStyle == WindowStyle.None)
        {
            WindowStyle = WindowStyle.SingleBorderWindow;
            WindowState = WindowState.Normal;
        }
        else
        {
            WindowStyle = WindowStyle.None;
            WindowState = WindowState.Maximized;
        }
    }

    private void OnToggleSettingsClick(object sender, RoutedEventArgs e)
    {
        IsSettingsOpen = !IsSettingsOpen;
    }

    private void OnOpenRulesFolderClick(object sender, RoutedEventArgs e)
    {
        try
        {
            var dir = _lastImportDirectory ?? AppContext.BaseDirectory;
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
            {
                FileName = dir,
                UseShellExecute = true
            });
        }
        catch { }
    }

    private void OnReloadRulesClick(object sender, RoutedEventArgs e)
    {
        LoadConstraints(_lastImportDirectory);
        SyncEditablePreferencesFromConfig();
        MessageBox.Show("Kurallar yeniden yüklendi.");
    }

    private void OnTogglePresentationClick(object sender, RoutedEventArgs e)
    {
        IsPresentation = !IsPresentation;
        if (_txtLiveDisplay != null)
        {
            _txtLiveDisplay.Foreground = IsPresentation ? Brushes.White : (Brush)new BrushConverter().ConvertFromString("#1F6FEB")!;
        }
    }

    private void OnToggleSpectatorClick(object sender, RoutedEventArgs e)
    {
        if (_spectator == null)
        {
            _spectator = new SpectatorWindow();
            _spectator.WindowState = WindowState.Maximized;
            _spectator.Show();
            // Kura durumuna göre ekranı hazırla
            if (IsDrawing)
            {
                _spectator.ShowClassSummaries(Classes);
            }
            else
            {
                _spectator.ShowWelcome();
                UpdateSpectatorStats();
            }
            _spectator.UpdateLive(_txtLiveDisplay?.Text ?? string.Empty, DrawnStudents.Count, Students.Count);
        }
        else
        {
            _spectator.Close();
            _spectator = null;
        }
    }

    private void OnAddPreferenceClick(object sender, RoutedEventArgs e)
    {
        var item = new PreferenceRule { Tc = string.Empty, PreferClass = string.Empty, AvoidClasses = new List<string>(), Weight = 2.0 };
        EditablePreferences.Add(item);
        // Grid odak ve yeni satıra kaydır
        var grid = (System.Windows.Controls.DataGrid)FindName("dgPrefs");
        if (grid != null)
        {
            grid.Items.MoveCurrentTo(item);
            grid.SelectedItem = item;
            grid.ScrollIntoView(item);
            grid.Focus();
            // İlk hücreye edit başlat
            grid.CurrentCell = new System.Windows.Controls.DataGridCellInfo(item, grid.Columns.First());
            grid.BeginEdit();
        }
    }

    private void OnRemovePreferenceClick(object sender, RoutedEventArgs e)
    {
        if (dgPrefs.SelectedItem is PreferenceRule pr)
        {
            EditablePreferences.Remove(pr);
        }
    }

    private void OnAddPinClick(object sender, RoutedEventArgs e)
    {
        var item = new PinRule();
        EditablePins.Add(item);
    }
    private void OnRemovePinClick(object sender, RoutedEventArgs e)
    {
        var grid = (System.Windows.Controls.DataGrid)FindName("dgPins");
        if (grid?.SelectedItem is PinRule p) EditablePins.Remove(p);
    }
    private void OnAddGroupLimitClick(object sender, RoutedEventArgs e)
    {
        EditableGroupLimits.Add(new GroupLimitRuleEditable());
    }
    private void OnRemoveGroupLimitClick(object sender, RoutedEventArgs e)
    {
        var grid = (System.Windows.Controls.DataGrid)FindName("dgGroups");
        if (grid?.SelectedItem is GroupLimitRuleEditable gl) EditableGroupLimits.Remove(gl);
    }
    private void OnAddSiblingClick(object sender, RoutedEventArgs e)
    {
        EditableSiblings.Add(new SiblingsEditable());
    }
    private void OnRemoveSiblingClick(object sender, RoutedEventArgs e)
    {
        var grid = (System.Windows.Controls.DataGrid)FindName("dgSiblings");
        if (grid?.SelectedItem is SiblingsEditable sib) EditableSiblings.Remove(sib);
    }

    private void OnSaveRulesClick(object sender, RoutedEventArgs e)
    {
        try
        {
            SyncConfigFromEditablePreferences();
            var dir = _lastImportDirectory ?? AppContext.BaseDirectory;
            var path = System.IO.Path.Combine(dir, "kurallar.json");
            var json = System.Text.Json.JsonSerializer.Serialize(_constraints, new System.Text.Json.JsonSerializerOptions { WriteIndented = true });
            System.IO.File.WriteAllText(path, json);
            MessageBox.Show($"Kaydedildi: {path}");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Kaydetme hatası: {ex.Message}");
        }
    }

    private void OnThemeSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        try
        {
            var baseCmb = (ComboBox?)FindName("cmbBaseTheme");
            var accentCmb = (ComboBox?)FindName("cmbAccent");
            if (baseCmb == null || accentCmb == null) return;

            var baseItem = baseCmb.SelectedItem as ComboBoxItem;
            var accentItem = accentCmb.SelectedItem as ComboBoxItem;
            if (baseItem == null || accentItem == null) return; // henüz seçilmemişse

            var baseTheme = baseItem.Content?.ToString();
            var accent = accentItem.Content?.ToString();
            if (string.IsNullOrWhiteSpace(baseTheme) || string.IsNullOrWhiteSpace(accent)) return;

            var theme = $"{baseTheme}.{accent}"; // örn: Light.Blue
            ThemeManager.Current.ChangeTheme(this, theme);
        }
        catch { /* ignore */ }
    }
    private void OnAddTeacherClick(object sender, RoutedEventArgs e)
    {
        var teacher = new TeacherInfo();
        EditableTeachers.Add(teacher);
        
        var grid = (DataGrid)FindName("dgTeachers");
        if (grid != null)
        {
            grid.SelectedItem = teacher;
            grid.ScrollIntoView(teacher);
            grid.Focus();
            grid.CurrentCell = new DataGridCellInfo(teacher, grid.Columns[0]);
            grid.BeginEdit();
        }
    }

    private void OnRemoveTeacherClick(object sender, RoutedEventArgs e)
    {
        var grid = (DataGrid)FindName("dgTeachers");
        if (grid?.SelectedItem is TeacherInfo teacher)
        {
            EditableTeachers.Remove(teacher);
        }
    }

    private void OnSaveSchoolSettingsClick(object sender, RoutedEventArgs e)
    {
        try
        {
            // EditableTeachers'dan _schoolSettings.Teachers'a kopyala
            _schoolSettings.Teachers = new ObservableCollection<TeacherInfo>(EditableTeachers);
            _schoolSettings.Save();
            MessageBox.Show("Okul ayarları kaydedildi.");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Ayarları kaydetme hatası: {ex.Message}");
        }
    }

    private void OnGenerateLettersClick(object sender, RoutedEventArgs e)
    {
        if (!Classes.Any())
        {
            MessageBox.Show("Önce kura çekimini tamamlayın.");
            return;
        }

        // Şablon seçimi
        var templateDlg = new Window
        {
            Title = "Mektup Şablonu",
            Width = 360,
            Height = 200,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = this,
            ResizeMode = ResizeMode.NoResize
        };

        var panel = new StackPanel { Margin = new Thickness(20) };
        var label = new TextBlock { Text = "Kullanılacak şablon:",Foreground = Brushes.White, Margin = new Thickness(0, 0, 0, 10) };
        var combo = new ComboBox { Margin = new Thickness(0, 0, 0, 20) };
        
        foreach (var template in _letterTemplates.Templates)
        {
            combo.Items.Add(new ComboBoxItem { Content = template.Name, Tag = template });
        }
        combo.SelectedIndex = 0;

        var btnPanel = new StackPanel { Orientation = System.Windows.Controls.Orientation.Horizontal, HorizontalAlignment = System.Windows.HorizontalAlignment.Right };
        var editBtn = new Button { Content = "Şablonları Düzenle", Width = 120, Height = 30, Margin = new Thickness(0, 0, 10, 0) };
        var okBtn = new Button { Content = "Tamam", Width = 80, Height = 30, Margin = new Thickness(0, 0, 10, 0) };
        var cancelBtn = new Button { Content = "İptal", Width = 80, Height = 30 };

        editBtn.Click += (s, e) => { 
            ShowTemplateEditor(); 
            combo.Items.Clear();
            foreach (var template in _letterTemplates.Templates)
            {
                combo.Items.Add(new ComboBoxItem { Content = template.Name, Tag = template });
            }
            combo.SelectedIndex = 0;
        };
        okBtn.Click += (s, e) => { templateDlg.DialogResult = true; };
        cancelBtn.Click += (s, e) => { templateDlg.DialogResult = false; };

        btnPanel.Children.Add(editBtn);
        btnPanel.Children.Add(okBtn);
        btnPanel.Children.Add(cancelBtn);
        panel.Children.Add(label);
        panel.Children.Add(combo);
        panel.Children.Add(btnPanel);
        templateDlg.Content = panel;

        if (templateDlg.ShowDialog() != true) return;

        var selectedItem = combo.SelectedItem as ComboBoxItem;
        if (selectedItem?.Tag is not LetterTemplate selectedTemplate)
        {
            selectedTemplate = _letterTemplates.Templates.FirstOrDefault() ?? new LetterTemplate { Name = "Varsayılan", Content = "Sayın {StudentNamePossessive} Velisi,\n\nÖğrenciniz {StudentName} {ClassName} sınıfına yerleştirilmiştir.\n\n{SchoolName} Müdürlüğü" };
        }

        // Format seçimi
        var formatDlg = new Window
        {
            Title = "Dosya Formatı",
            Width = 300,
            Height = 200,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = this,
            ResizeMode = ResizeMode.NoResize
        };

        var formatPanel = new StackPanel { Margin = new Thickness(20) };
        var formatLabel = new TextBlock { Text = "Kaydetme formatı:",Foreground = Brushes.White, Margin = new Thickness(0, 0, 0, 10) };
        var formatCombo = new ComboBox { Margin = new Thickness(0, 0, 0, 20) };
        formatCombo.Items.Add(new ComboBoxItem { Content = "PDF Dosyası", Tag = "pdf" });
        formatCombo.Items.Add(new ComboBoxItem { Content = "JPG Resmi", Tag = "jpg" });
        formatCombo.SelectedIndex = 0;

        var formatBtnPanel = new StackPanel { Orientation = System.Windows.Controls.Orientation.Horizontal, HorizontalAlignment = System.Windows.HorizontalAlignment.Right };
        var formatOkBtn = new Button { Content = "Tamam", Width = 80, Height = 30, Margin = new Thickness(0, 0, 10, 0) };
        var formatCancelBtn = new Button { Content = "İptal", Width = 80, Height = 30 };

        formatOkBtn.Click += (s, e) => { formatDlg.DialogResult = true; };
        formatCancelBtn.Click += (s, e) => { formatDlg.DialogResult = false; };

        formatBtnPanel.Children.Add(formatOkBtn);
        formatBtnPanel.Children.Add(formatCancelBtn);
        formatPanel.Children.Add(formatLabel);
        formatPanel.Children.Add(formatCombo);
        formatPanel.Children.Add(formatBtnPanel);
        formatDlg.Content = formatPanel;

        if (formatDlg.ShowDialog() != true) return;

        var formatSelectedItem = formatCombo.SelectedItem as ComboBoxItem;
        var selectedFormat = formatSelectedItem?.Tag?.ToString() ?? "pdf";

        // Sayfa yönlendirmesi seçimi
        var orientationDlg = new Window
        {
            Title = "Sayfa Yönlendirmesi",
            Width = 300,
            Height = 200,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = this,
            ResizeMode = ResizeMode.NoResize
        };

        var orientationPanel = new StackPanel { Margin = new Thickness(20) };
        var orientationLabel = new TextBlock { Text = "Sayfa yönlendirmesi:",Foreground = Brushes.White, Margin = new Thickness(0, 0, 0, 10) };
        var orientationCombo = new ComboBox { Margin = new Thickness(0, 0, 0, 20) };
        orientationCombo.Items.Add(new ComboBoxItem { Content = "Dikey (Portrait)", Tag = "portrait" });
        orientationCombo.Items.Add(new ComboBoxItem { Content = "Yatay (Landscape)", Tag = "landscape" });
        orientationCombo.SelectedIndex = 0;

        var orientationBtnPanel = new StackPanel { Orientation = System.Windows.Controls.Orientation.Horizontal, HorizontalAlignment = System.Windows.HorizontalAlignment.Right };
        var orientationOkBtn = new Button { Content = "Tamam", Width = 80, Height = 30, Margin = new Thickness(0, 0, 10, 0) };
        var orientationCancelBtn = new Button { Content = "İptal", Width = 80, Height = 30 };

        orientationOkBtn.Click += (s, e) => { orientationDlg.DialogResult = true; };
        orientationCancelBtn.Click += (s, e) => { orientationDlg.DialogResult = false; };

        orientationBtnPanel.Children.Add(orientationOkBtn);
        orientationBtnPanel.Children.Add(orientationCancelBtn);
        orientationPanel.Children.Add(orientationLabel);
        orientationPanel.Children.Add(orientationCombo);
        orientationPanel.Children.Add(orientationBtnPanel);
        orientationDlg.Content = orientationPanel;

        if (orientationDlg.ShowDialog() != true) return;

        var orientationSelectedItem = orientationCombo.SelectedItem as ComboBoxItem;
        var selectedOrientation = orientationSelectedItem?.Tag?.ToString() ?? "portrait";

        // Klasör seçimi
        var folderDlg = new Microsoft.Win32.OpenFolderDialog
        {
            Title = "Veli mektuplarının kaydedileceği klasörü seçin"
        };
        
        if (folderDlg.ShowDialog() != true) return;

        try
        {
            var meetingDate = DateTime.Now.AddDays(_schoolSettings.DefaultMeetingDaysAfter).Date;
            var logoPath = System.IO.Path.Combine(AppContext.BaseDirectory, "logo.png");
            var outputFolder = folderDlg.FolderName;
            var createdFiles = new List<string>();

            QuestPDF.Settings.License = LicenseType.Community;

            foreach (var cls in Classes)
            {
                foreach (var student in cls.Members)
                {
                    // Dosya adını oluştur (öğrenci adı soyadı.pdf/jpg)
                    var fileExtension = selectedFormat == "jpg" ? ".jpg" : ".pdf";
                    var fileName = $"{student.FullName}{fileExtension}";
                    var filePath = System.IO.Path.Combine(outputFolder, fileName);
                    
                    // Aynı isimde dosya varsa numara ekle
                    var counter = 1;
                    while (System.IO.File.Exists(filePath))
                    {
                        fileName = $"{student.FullName} ({counter}){fileExtension}";
                        filePath = System.IO.Path.Combine(outputFolder, fileName);
                        counter++;
                    }

                    // Her öğrenci için ayrı dosya oluştur
                    var document = QuestPDF.Fluent.Document.Create(container =>
                    {
                        container.Page(page =>
                        {
                            // Sayfa yönlendirmesine göre boyut ayarla
                            if (selectedOrientation == "landscape")
                            {
                                page.Size(PageSizes.A5.Landscape());
                            }
                            else
                            {
                                page.Size(PageSizes.A5);
                            }
                            page.Margin(30);
                            page.DefaultTextStyle(x => x.FontSize(11));

                            page.Content().Column(col =>
                            {
                                // Logo ve başlık
                                if (System.IO.File.Exists(logoPath))
                                {
                                    col.Item().AlignCenter().Height(120).Image(logoPath);
                                }

                                // Mektup içeriği
                                var letter = new ParentLetter
                                {
                                    StudentName = student.FullName,
                                    ParentName = $"{student.FullName} Velisi", // Veli adı bilinmediği için
                                    ClassName = cls.Name,
                                    ClassSize = cls.Members.Count,
                                    TeacherName = _schoolSettings.Teachers.FirstOrDefault(t => t.ClassName == cls.Name)?.TeacherName ?? _schoolSettings.TeacherTitle,
                                    MaleCount = cls.MaleCount,
                                    FemaleCount = cls.FemaleCount,
                                    AverageAge = cls.AverageAgeMonths,
                                    MeetingDate = meetingDate,
                                    PrincipalName = _schoolSettings.PrincipalName,
                                    SchoolName = _schoolSettings.SchoolName
                                };

                                col.Item().PaddingVertical(20).Text(letter.GenerateContent(selectedTemplate.Content));
                            });
                        });
                    });

                    if (selectedFormat == "jpg")
                    {
                        // JPG olarak kaydet
                        // QuestPDF'in GenerateImages metodu ile JPG formatında resim oluştur
                        var imageBytes = document.GenerateImages(new ImageGenerationSettings
                        {
                            RasterDpi = 600
                        });
                        
                        // İlk sayfayı al (her öğrenci mektubu tek sayfa)
                        var imageBytesArray = imageBytes.ToArray();
                        if (imageBytesArray.Length > 0)
                        {
                            System.IO.File.WriteAllBytes(filePath, imageBytesArray[0]);
                        }
                    }
                    else
                    {
                        // PDF olarak kaydet
                        document.GeneratePdf(filePath);
                    }
                    
                    createdFiles.Add(fileName);
                }
            }

            MessageBox.Show($"{createdFiles.Count} adet veli mektubu oluşturuldu.\nKlasör: {outputFolder}");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Mektup oluşturma hatası: {ex.Message}");
        }
    }

    private void OnPrintPdfClick(object sender, RoutedEventArgs e)
    {
        var orgName = "ÇAY İLKOKULU";
        var logoPath = System.IO.Path.Combine(AppContext.BaseDirectory, "logo.png");

        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter = "PDF|*.pdf",
            FileName = $"kura_sonuc_{DateTime.Now:yyyyMMdd_HHmm}.pdf"
        };
        if (dlg.ShowDialog() != true) return;

        QuestPDF.Settings.License = LicenseType.Community;
                        var document = QuestPDF.Fluent.Document.Create(container =>
        {
            foreach (var cls in Classes)
            {
                container.Page(page =>
                {
                    page.Size(PageSizes.A4);
                    page.Margin(30);
                    page.DefaultTextStyle(x => x.FontSize(11));
                    page.Content().Column(col =>
                    {
                        col.Spacing(8);
                        if (System.IO.File.Exists(logoPath))
                            col.Item().AlignCenter().Width(90).Image(logoPath);
                        if (!string.IsNullOrWhiteSpace(orgName))
                            col.Item().AlignCenter().Text(orgName).SemiBold().FontSize(16);
                        col.Item().AlignCenter().Text($"{cls.Name} Kura Sonuçları").Bold().FontSize(18);
                        col.Item().AlignCenter().Text($"Adet: {cls.Members.Count}  Erkek: {cls.MaleCount}  Kız: {cls.FemaleCount}  Ort. Ay: {Math.Round(cls.AverageAgeMonths)}");

                        col.Item().AlignCenter().Table(t =>
                        {
                            t.ColumnsDefinition(c =>
                            {
                                c.RelativeColumn(3);
                                c.RelativeColumn(1);
                                c.RelativeColumn(1);
                            });
                            t.Header(h =>
                            {
                                h.Cell().Element(c => c.Padding(4).BorderBottom(1).BorderColor(QuestPDF.Helpers.Colors.Grey.Medium))
                                    .Text("Ad Soyad").SemiBold();
                                h.Cell().Element(c => c.Padding(4).BorderBottom(1).BorderColor(QuestPDF.Helpers.Colors.Grey.Medium))
                                    .Text("Cinsiyet").SemiBold();
                                h.Cell().Element(c => c.Padding(4).BorderBottom(1).BorderColor(QuestPDF.Helpers.Colors.Grey.Medium))
                                    .Text("Ay").SemiBold();
                            });
                            foreach (var s in cls.Members)
                            {
                                t.Cell().Element(c => c.Padding(4).BorderBottom(0.5f).BorderColor(QuestPDF.Helpers.Colors.Grey.Lighten2))
                                    .Text(s.FullName);
                                t.Cell().Element(c => c.Padding(4).BorderBottom(0.5f).BorderColor(QuestPDF.Helpers.Colors.Grey.Lighten2))
                                    .Text(s.GenderText);
                                t.Cell().Element(c => c.Padding(4).BorderBottom(0.5f).BorderColor(QuestPDF.Helpers.Colors.Grey.Lighten2))
                                    .Text(s.AgeMonths.ToString());
                            }
                        });
                    });
                });
            }
        });

        document.GeneratePdf(dlg.FileName);
        MessageBox.Show("PDF kaydedildi.");
    }
    // Removed unused method

    public class LetterTemplate
    {
        public string Name { get; set; } = string.Empty;
        public string Content { get; set; } = string.Empty;

        public override string ToString()
        {
            return Name;
        }
    }

    public class LetterTemplates
    {
        public List<LetterTemplate> Templates { get; set; } = new List<LetterTemplate>();
    }

    private LetterTemplates _letterTemplates = new LetterTemplates();

    private void LoadLetterTemplates()
    {
        string templatePath = "letter_templates.json";
        if (System.IO.File.Exists(templatePath))
        {
            try
            {
                string json = System.IO.File.ReadAllText(templatePath);
                _letterTemplates = System.Text.Json.JsonSerializer.Deserialize<LetterTemplates>(json) ?? new LetterTemplates();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Mektup şablonları yüklenirken hata oluştu: {ex.Message}", "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                CreateDefaultTemplates();
            }
        }
        else
        {
            CreateDefaultTemplates();
            SaveLetterTemplates();
        }
    }

    private void CreateDefaultTemplates()
    {
        _letterTemplates.Templates.Clear();
        _letterTemplates.Templates.Add(new LetterTemplate
        {
            Name = "Resmi",
            Content = @"Sayın {StudentNamePossessive} Velisi,

Öğrenciniz {StudentNamePossessive} {SchoolName} {CurrentYear}/{NextYear} eğitim-öğretim yılı sınıf kura çekimi sonuçlarını sizinle paylaşmak isteriz.

Kura Sonucu:
Sınıf: {ClassName}
Sınıf Öğretmeni: {TeacherName}

Saygılarımızla,
{PrincipalName}
{SchoolName} Müdürü"
        });

        _letterTemplates.Templates.Add(new LetterTemplate
        {
            Name = "Samimi",
            Content = @"Sevgili {StudentNamePossessive} Velisi,

{StudentNamePossessive} {ClassName} sınıfına yerleştirildiğini size bildirmekten mutluluk duyarız. 

Sınıf öğretmenimiz {TeacherNamePossessive} önderliğinde, {ClassSize} arkadaşıyla birlikte keyifli bir eğitim-öğretim yılı geçireceğine inanıyoruz.

Sevgilerimizle,
{SchoolName} Ailesi"
        });

        _letterTemplates.Templates.Add(new LetterTemplate
        {
            Name = "Detaylı",
            Content = @"Sayın {StudentNamePossessive} Velisi,

{SchoolName} olarak, {CurrentYear}/{NextYear} eğitim-öğretim yılı sınıf yerleştirme sonuçlarını sizlerle paylaşıyoruz.

ÖĞRENCİ BİLGİLERİ
Ad-Soyad: {StudentName}
Yerleştirildiği Sınıf: {ClassName}
Sınıf Öğretmeni: {TeacherName}

Saygılarımızla,
{PrincipalName}
{SchoolName} Müdürü"
        });

        _letterTemplates.Templates.Add(new LetterTemplate
        {
            Name = "Kısa",
            Content = @"Sayın Veli,

Öğrenciniz {StudentName}, {ClassName} sınıfına yerleştirilmiştir.
Sınıf öğretmeni {TeacherName}

{SchoolName} Müdürlüğü"
        });
    }

    private void SaveLetterTemplates()
    {
        try
        {
            string json = System.Text.Json.JsonSerializer.Serialize(_letterTemplates, new System.Text.Json.JsonSerializerOptions { WriteIndented = true });
            System.IO.File.WriteAllText("letter_templates.json", json);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Mektup şablonları kaydedilirken hata oluştu: {ex.Message}", "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void ShowTemplateEditor()
    {
        var editorDlg = new Window
        {
            Title = "Mektup Şablonları Düzenle",
            Width = 800,
            Height = 600,
            Foreground = Brushes.White,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = this,
            ResizeMode = ResizeMode.CanResize
        };

        var mainPanel = new Grid();
        mainPanel.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        mainPanel.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        mainPanel.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        // Üst panel - şablon listesi
        var topPanel = new StackPanel { Margin = new Thickness(10) };
        var listLabel = new TextBlock { Text = "Mevcut Şablonlar:", Margin = new Thickness(0, 0, 0, 5) };
        var templateList = new ListBox { Height = 100 };
        
        foreach (var template in _letterTemplates.Templates)
        {
            templateList.Items.Add(template);
        }

        var btnPanel = new StackPanel { Orientation = System.Windows.Controls.Orientation.Horizontal, Margin = new Thickness(0, 5, 0, 0) };
        var addBtn = new Button { Content = "Yeni Şablon Ekle", Width = 120, Height = 25, Margin = new Thickness(0, 0, 5, 0) };
        var deleteBtn = new Button { Content = "Seçili Şablonu Sil", Width = 120, Height = 25, Margin = new Thickness(0, 0, 5, 0) };

        addBtn.Click += (s, e) =>
        {
            var newTemplate = new LetterTemplate { Name = "Yeni Şablon", Content = "Şablon içeriği buraya yazın..." };
            _letterTemplates.Templates.Add(newTemplate);
            templateList.Items.Add(newTemplate);
            templateList.SelectedItem = newTemplate;
        };

        deleteBtn.Click += (s, e) =>
        {
            if (templateList.SelectedItem is LetterTemplate selectedTemplate)
            {
                _letterTemplates.Templates.Remove(selectedTemplate);
                templateList.Items.Remove(selectedTemplate);
            }
        };

        btnPanel.Children.Add(addBtn);
        btnPanel.Children.Add(deleteBtn);
        topPanel.Children.Add(listLabel);
        topPanel.Children.Add(templateList);
        topPanel.Children.Add(btnPanel);

        // Orta panel - şablon düzenleme
        var middlePanel = new StackPanel { Margin = new Thickness(10) };
        var nameLabel = new TextBlock { Text = "Şablon Adı:", Margin = new Thickness(0, 0, 0, 5) };
        var nameTextBox = new TextBox { Margin = new Thickness(0, 0, 0, 10) };
        var contentLabel = new TextBlock { Text = "Şablon İçeriği:", Margin = new Thickness(0, 0, 0, 5) };
        var contentTextBox = new TextBox 
        { 
            AcceptsReturn = true,
            TextWrapping = TextWrapping.Wrap,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Margin = new Thickness(0, 0, 0, 10)
        };

        var variablesLabel = new TextBlock 
        { 
            Text = "Kullanılabilir Değişkenler:\n{StudentName}, {StudentNamePossessive}, {ClassName}, {TeacherName}, {TeacherNamePossessive}, {SchoolName}, {PrincipalName}, {ClassSize}, {CurrentYear}, {NextYear}",
            FontSize = 10,
            Foreground = System.Windows.Media.Brushes.Gray,
            TextWrapping = TextWrapping.Wrap
        };

        // Şablon seçildiğinde içeriği yükle
        templateList.SelectionChanged += (s, e) =>
        {
            if (templateList.SelectedItem is LetterTemplate selectedTemplate)
            {
                nameTextBox.Text = selectedTemplate.Name;
                contentTextBox.Text = selectedTemplate.Content;
            }
        };

        // Değişiklikleri kaydet
        nameTextBox.TextChanged += (s, e) =>
        {
            if (templateList.SelectedItem is LetterTemplate selectedTemplate)
            {
                selectedTemplate.Name = nameTextBox.Text;
                templateList.Items.Refresh();
            }
        };

        contentTextBox.TextChanged += (s, e) =>
        {
            if (templateList.SelectedItem is LetterTemplate selectedTemplate)
            {
                selectedTemplate.Content = contentTextBox.Text;
            }
        };

        middlePanel.Children.Add(nameLabel);
        middlePanel.Children.Add(nameTextBox);
        middlePanel.Children.Add(contentLabel);
        middlePanel.Children.Add(contentTextBox);
        middlePanel.Children.Add(variablesLabel);

        // Alt panel - butonlar
        var bottomPanel = new StackPanel { Orientation = System.Windows.Controls.Orientation.Horizontal, HorizontalAlignment = System.Windows.HorizontalAlignment.Right, Margin = new Thickness(10) };
        var saveBtn = new Button { Content = "Kaydet", Width = 80, Height = 30, Margin = new Thickness(0, 0, 10, 0) };
        var cancelBtn = new Button { Content = "İptal", Width = 80, Height = 30 };

        saveBtn.Click += (s, e) =>
        {
            SaveLetterTemplates();
            editorDlg.DialogResult = true;
        };

        cancelBtn.Click += (s, e) =>
        {
            // Değişiklikleri geri al
            LoadLetterTemplates();
            editorDlg.DialogResult = false;
        };

        bottomPanel.Children.Add(saveBtn);
        bottomPanel.Children.Add(cancelBtn);

        // Panel'leri Grid'e ekle
        Grid.SetRow(topPanel, 0);
        Grid.SetRow(middlePanel, 1);
        Grid.SetRow(bottomPanel, 2);

        mainPanel.Children.Add(topPanel);
        mainPanel.Children.Add(middlePanel);
        mainPanel.Children.Add(bottomPanel);

        editorDlg.Content = mainPanel;
        editorDlg.ShowDialog();
    }

}