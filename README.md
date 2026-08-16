# 🎓 Sınıf Kura ve Dağıtım Programı

Sınıf Kura ve Dağıtım Programı; okullarda (özellikle anasınıfı ve ilkokul 1. sınıflarda) öğrencilerin şubelere **adil, dengeli ve şeffaf** bir şekilde dağıtılmasını sağlayan, gelişmiş kısıt yönetim sistemi ve canlı kura görselleştirmesine sahip modern bir **WPF (Windows Presentation Foundation)** masaüstü uygulamasıdır.

Bu yazılım; manuel sınıf oluşturma süreçlerindeki adaletsizlikleri, kız-erkek öğrenci dengesizliklerini ve yaş yığılmalarını tamamen ortadan kaldırmak amacıyla geliştirilmiştir.

---

## ✨ Öne Çıkan Özellikler

*   **📊 Excel / CSV Veri Aktarımı**: Öğrenci listelerini (TC Kimlik No, Ad Soyad, Doğum Tarihi, Cinsiyet) Excel (`.xlsx`) veya `.csv` dosyalarından tek tıkla içeri aktarma.
*   **⚖️ Akıllı Dengeleme Algoritması**:
    *   **Cinsiyet Dengesi**: Sınıflardaki kız ve erkek sayılarını eşit oranda dağıtır.
    *   **Yaş Ortalaması Dengesi**: Doğum tarihlerini ay düzeyinde hesaplayarak sınıf yaş ortalamalarını birbirine yakın tutar (özellikle okul öncesi gelişim seviyeleri için kritiktir).
    *   **Sınıf Mevcudu Dengesi**: Mevcudu az olan sınıflara öncelik vererek homojen sınıf büyüklükleri sağlar.
*   **⚙️ Gelişmiş Kurallar ve Kısıt Yönetimi (`kurallar.json`)**:
    *   **Kesin Atamalar (Pins)**: Belirli öğrencileri istendiği takdirde doğrudan hedef sınıfa kilitler.
    *   **Tercih ve Kaçınma**: Öğrencilerin belirli sınıfları tercih etmesini veya belirli sınıflardan kaçınmasını sağlar (ağırlık katsayısı ayarlanabilir).
    *   **Grup Limitleri**: Belirli öğrenci gruplarının (örneğin akran/arkadaş grupları) aynı sınıfa yığılmasını engeller.
    *   **Kardeşler / Akrabalar (Siblings)**: Kardeşlerin veya aynı sınıfa gitmesi istenmeyen öğrencilerin farklı sınıflara dağıtılmasını sağlar.
*   **🖥️ Seyirci Ekranı (Spectator Mode)**: Velilerin ve izleyicilerin kura anını projeksiyon veya ikinci bir monitörden canlı olarak izleyebileceği, büyük puntolu, animasyonlu ve özel karşılama mesajlı özel bir arayüz.
*   **🎉 Görsel Efektler ve Konfeti**: Çekiliş heyecanını artırmak için canlı kura anında konfeti patlatma ve dinamik yazı animasyonları.
*   **📥 Çoklu Format Raporlama**:
    *   **Excel**: Şube bazında sınıf listeleri ve genel istatistik raporları.
    *   **PDF**: [`QuestPDF`](https://www.questpdf.com/) kütüphanesi ile üretilen, okul logolu ve QR kodlu resmi sınıf listesi çıktıları.
    *   **Veli Mektubu (Word)**: [`DocX`](https://github.com/xceedsoftware/DocX) kütüphanesi kullanarak, çekiliş sonrası velilere dağıtılacak mektupları Türkçe dil kurallarına uygun ekler (Örn: *Ali'nin*, *Hüseyin'in*, *Aygün Aydın'ın*) üreterek otomatik hazırlar.
*   **🎨 Tema Desteği**: Aydınlık (Light) ve Karanlık (Dark) mod ile MahApps.Metro tabanlı 9 farklı renk teması seçeneği.

---

## 🛠️ Kullanılan Teknolojiler

*   **Dil & Platform**: C# 12, .NET 8.0 (Windows desktop)
*   **Arayüz Tasarımı**: WPF, XAML, [`MahApps.Metro`](https://mahapps.com/) (UI & Themes)
*   **Grafik & İkonlar**: [`MahApps.Metro.IconPacks.Material`](https://github.com/MahApps/MahApps.Metro.IconPacks)
*   **Excel Kütüphanesi**: [`ClosedXML`](https://github.com/ClosedXML/ClosedXML)
*   **PDF Oluşturucu**: [`QuestPDF`](https://www.questpdf.com/)
*   **Word / Belge Yönetimi**: [`DocX`](https://github.com/xceedsoftware/DocX)
*   **Barkod & QR**: [`QRCoder`](https://github.com/codebude/QRCoder)

---

## 🚀 Kurulum ve Çalıştırma

### Gereksinimler
*   Windows 10 / 11 İşletim Sistemi
*   [.NET 8.0 SDK / Runtime](https://dotnet.microsoft.com/download/dotnet/8.0)
*   Visual Studio 2022 veya JetBrains Rider (Geliştiriciler için)

### Projeyi Çalıştırma

1.  Depoyu bilgisayarınıza klonlayın veya indirin:
    ```bash
    git clone https://github.com/erd5334/SinifKuraProgrami.git
    cd SinifKuraProgrami
    ```
2.  Bağımlılıkları geri yükleyin ve projeyi derleyin:
    ```bash
    dotnet restore
    dotnet build
    ```
3.  Uygulamayı çalıştırın:
    ```bash
    dotnet run --project SinifKuraProgrami.csproj
    ```

---

## 📂 Yapılandırma Dosyaları

Program çalışma dizininde otomatik olarak aşağıdaki JSON yapılandırma dosyalarını oluşturur ve okur:

### 1. `okul_ayarlar.json`
Okul adı, müdür adı, öğretmen bilgileri ve toplantı detayları gibi mektup/PDF şablonlarında kullanılan bilgileri saklar:
```json
{
  "SchoolName": "ÇAY İLKOKULU",
  "PrincipalName": "Okul Müdürü",
  "TeacherTitle": "Sınıf Öğretmeni",
  "MeetingLocation": "Konferans Salonu",
  "DefaultMeetingDaysAfter": 7,
  "DefaultTemplateName": "Resmi",
  "Teachers": [
    { "ClassName": "Anasınıfı A", "TeacherName": "Öğretmen 1" },
    { "ClassName": "Anasınıfı B", "TeacherName": "Öğretmen 2" }
  ]
}
```

### 2. `kurallar.json`
Kura dengelemesini özelleştiren kurallar bütünüdür. Excel dosyası ile aynı dizinde bulunursa otomatik olarak yüklenir:
```json
{
  "Pins": [
    { "Tc": "12345678901", "ClassName": "Anasınıfı A" }
  ],
  "GroupLimits": [
    { "Name": "Aynı Sınıfta Olmasınlar", "Tcs": ["11111111111", "22222222222"], "MaxPerClass": 1 }
  ],
  "Preferences": [
    { "Tc": "33333333333", "PreferClass": "Anasınıfı B", "AvoidClasses": ["Anasınıfı A"], "Weight": 2.0 }
  ],
  "Siblings": [
    ["44444444444", "55555555555"]
  ]
}
```

---

## 🤝 Katkıda Bulunma

1. Projeyi çatallayın (Fork).
2. Yeni bir özellik dalı oluşturun (`git checkout -b feature/yeniOzellik`).
3. Değişikliklerinizi kaydedin (`git commit -m 'Yeni özellik eklendi'`).
4. Dalınızı gönderin (`git push origin feature/yeniOzellik`).
5. Çekme İsteği (Pull Request) oluşturun.

---

## 📄 Lisans
Bu proje MIT Lisansı ile lisanslanmıştır. Daha fazla bilgi için `LICENSE` dosyasına göz atabilirsiniz.
