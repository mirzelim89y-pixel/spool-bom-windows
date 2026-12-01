# Spool BOM (Windows) v2.1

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

## Yeni: Reyestr (Excel) səhifəsi (v2.1)
Sol menyudan "Reyestr (Excel)" seçin. Əvvəlcə Analiz səhifəsində PDF-ləri əlavə edin, sonra:
- Rev (məs. C01) yazın;
- istəsəniz "Mövcud reyestr" seçin: eyni SPOOL NOM olan sətirlər YENİLƏNİR (istehsal, tarix, qaynaqçı sütunları toxunulmur), yeni spoollar sona əlavə olunur;
- "Reyestr yarat" → yeni Excel faylının yeri seçilir. Cədvəldə nəticə göstərilir.

Sketch-dən oxunmayan sahələr boş qalır: Fab Dia INCH, tarixlər, qaynaqçı, test. Spool tipi (Midd.sp./Penetration) PENETRATION sətirinə görə təyin olunur, digərləri üçün Midd.sp. yazılır - yoxlayın.

Düzəliş (v2.1): Part List-də bəzi sətirlərdə təsvir ölçü sütununa çox yaxın başladığı üçün boru sətri buraxılırdı, həmçinin "SCH 80," kimi mətn miqdar kimi oxunurdu. Hər ikisi düzəldildi.

## .exe yaratmaq
`build_exe.bat` → nəticə: `dist\SpoolBOM.exe`

## Fayllar
- `app.py` – interfeys (CustomTkinter)
- `spool_bom.py` – PDF oxuma, BOM Excel yaratma, xülasə (əmr sətrindən də işləyir)
- `spool_register.py` – PDF oxunuşundan spool reyestri (48 sütun) yaradır və mövcud reyestri yeniləyir
