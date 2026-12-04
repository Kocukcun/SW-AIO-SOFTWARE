# SW-AIO-SOFTWARE Mimari ve Yol Haritası

## Hedef Platform
- **SolidWorks Sürümleri:** 2023, 2024, 2025, 2026 (x64)
- **Çalışma Zamanı:** .NET Framework 4.8 (COM-visible `ISwAddin` + `Xarial.XCad.SolidWorks.Interops`)
- **Arayüz:** WPF (Task Pane içinde `ElementHost` + modal sihirbaz pencereleri)

## Faz Planı
1. **Faz 1 — Çekirdek İskelet (Tamamlandı):** Solution, `SwAddin.cs`, CommandManager sekmesi, Task Pane, Inno Setup betiği, `assets/antetler/`.
2. **Faz 2 — Makro Portlama:**
   - `DXF_Sistemi_PART.swp` -> `DxfExportCommand` / `DxfExportService`
   - `MinifixDowelMacro.bas` -> `MinifixCommand`
   - `ShelfPinMacro.bas` -> `ShelfPinCommand`
   - `Patlatma` & `BOM_VE_BALON` komutları
3. **Faz 3 — Antet Oluşturma Sihirbazı:**
   - `.DRWDOT` / `.slddrt` şablon açma, logo değiştirme ve `CustomPropertyManager` senkronizasyonu.
4. **Faz 4 — RenderAISW:**
   - Viewport yakalama + AI görüntü üretim API entegrasyonu + sonuç kaydetme.
5. **Faz 5 — Dağıtım & Otomatik Güncelleme:**
   - Malzeme kütüphanesi + `.sldreg` ayar dağıtımı + GitHub Releases üzerinden güncelleme.
