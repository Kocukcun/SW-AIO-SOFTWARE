# SW-AIO-SOFTWARE

**SolidWorks 2023–2026** uyumlu, tüm tasarım, üretim otomasyonu, antet yönetimi, malzeme/ayar dağıtımı ve AI destekli viewport render araçlarını tek çatı altında toplayan **SolidWorks Add-in** eklentisi.

## Modüller

1. **DXF Sistemi (`DxfExportCommand`)**
   - Çok gövdeli parçalardan (`.SLDPRT`) tüm panel gövdelerini otomatik tarar.
   - 1:1 ölçekli, katmanlı (`CUT_OUTER`, `CUT_INNER`, `HIDDEN_FACE_HOLES`, `HIDDEN_EDGE_HOLES`, `EDGE_DRILL_CENTER`, `TEXT_LABELS`) tek DXF dosyası üretir.
2. **Minifix & Raf Hareketli Sistemleri (`MinifixCommand`, `ShelfPinCommand`)**
   - Yüzey seçimi sırasıyla otomatik minifix/dübel ve hareketli raf pim delikleri oluşturur.
3. **Patlatma & BOM/Balon Sistemleri (`ExplodeCommand`, `BomBalloonCommand`)**
   - Montaj patlatma ve teknik resim BOM/balon otomasyonu.
4. **Antet Oluşturma Sihirbazı (`TitleBlockWizardWindow`)**
   - A3 / A4 (`NÖ_A3`, `NÖ_A4`) şablonları temel alarak firma logosu, özel özellikler (Custom Properties) ve teknik resim antetlerini tek ekrandan yönetir.
5. **RenderAISW (`RenderAiView`)**
   - SolidWorks sağ görev bölmesinde (Task Pane) aktif viewport görüntüsünü yakalar, malzeme ve ortam promptları ile AI destekli render görseli üretir.
6. **Ayar & Kütüphane Dağıtımı (`SettingsDeployService`, `UpdateService`)**
   - `.sldreg` kullanıcı ayarlarını yedekli olarak uygular, malzeme ve antet yollarını SolidWorks'e otomatik tanıtır, GitHub Releases üzerinden tek tık güncelleme kontrolü yapar.

## Proje Yapısı

```text
SW-AIO-SOFTWARE/
├── SW-AIO-SOFTWARE.sln
├── src/
│   └── SwAioSoftware.Addin/     # C# (.NET Framework 4.8, x64) SolidWorks Add-in
├── assets/
│   ├── antetler/                # NÖ_A3 & NÖ_A4 şablonları ve logo
│   └── icons/                   # Komut ve panel ikonları
├── installer/
│   └── SwAioSoftware.iss        # Inno Setup tek seferlik kurulum betiği
└── docs/
    └── ARCHITECTURE.md          # Teknik mimari ve yol haritası
```

## Derleme ve Kurulum (Windows)

- **Gereksinimler:** Visual Studio 2022 veya 2026 (`.NET desktop development` iş yükü), `.NET Framework 4.8`, SolidWorks 2023–2026 (x64).
- **Derleme:** `SW-AIO-SOFTWARE.sln` dosyasını açıp **x64 | Release** (veya Debug) olarak derleyin.
- **COM Kaydı (Geliştirme):** Yönetici (Administrator) komut satırında:
  ```bat
  %windir%\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe /codebase "SwAioSoftware.Addin.dll"
  ```
- **Son Kullanıcı Kurulumu:** `installer/SwAioSoftware.iss` (Inno Setup) ile üretilen `Setup.exe` tek seferlik kurulur; sonraki güncellemeler eklenti içinden yapılır.
