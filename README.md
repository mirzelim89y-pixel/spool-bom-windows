# Spool BOM (Windows) v2.0

Spool sketch PDF-lərindən (Part List + Cut List) sifariş BOM-u (Excel, bütün uzunluqlar mm) hazırlayır.

## İşlətmək
1. Python 3.10+ quraşdırın (python.org, "Add to PATH" işarələyin).
2. `run.bat` faylına iki dəfə klikləyin (kitabxanaları quraşdırır və proqramı açır).

## Xüsusiyyətlər
- Bir neçə PDF və ya bütöv qovluq; sürətli paralel oxuma (PyMuPDF + çox prosessor)
- Analizi dayandırmaq, irəliləyiş və vaxt göstəricisi
- Proqramın içində BOM önizləməsi: axtarış, tip filtri, sütuna görə sıralama, CSV export
- Spool-lar cədvəli: Part List ↔ Cut List yoxlaması (OK / CHECK), ON HOLD, TBC
- Xəbərdarlıqlar siyahısı; tünd / açıq görünüş; ayarlar yadda qalır
- Excel faylı əvvəlki kimidir (BOM, Spool detail, Spools, Check, Warnings vərəqləri, SUMIFS formulları)

## .exe yaratmaq
`build_exe.bat` → nəticə: `dist\SpoolBOM.exe`

## Fayllar
- `app.py` – interfeys (CustomTkinter)
- `spool_bom.py` – PDF oxuma, Excel yaratma, xülasə (əmr sətrindən də işləyir)
