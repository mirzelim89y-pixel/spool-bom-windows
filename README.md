# MIRNEX (Windows) v2.2-dev

**Proqramın yaradıcısı və müəllifi:** Mirzəliyev Mirzəli  
**Xüsusi təşəkkürlər:** Elşad Əsədov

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

Sketch-dən oxunmayan faktiki istehsal sahələri (tarixlər, qaynaqçı, test) boş qalır. Spool tipi (Midd.sp./Penetration) PENETRATION sətirinə görə təyin olunur, digərləri üçün Midd.sp. yazılır - yoxlayın.

Düzəliş (v2.1): Part List-də bəzi sətirlərdə təsvir ölçü sütununa çox yaxın başladığı üçün boru sətri buraxılırdı, həmçinin "SCH 80," kimi mətn miqdar kimi oxunurdu. Hər ikisi düzəldildi.

## .exe yaratmaq
`build_exe.bat` → testlərdən sonra nəticə: `dist\MIRNEX\MIRNEX.exe` (bütöv qovluğu saxlayın).

## Fayllar
- `app.py` – interfeys (CustomTkinter)
- `spool_bom.py` – PDF oxuma, BOM Excel yaratma, xülasə (əmr sətrindən də işləyir)
- `spool_register.py` – PDF oxunuşundan spool reyestri (47 sütun) yaradır və mövcud reyestri yeniləyir

## v2.2-dev — yoxlama versiyası
- Təkrar SPOOL NOM aşkar edilərsə BOM və reyestr yaradılması dayandırılır. Reviziya və çoxsəhifəli sketch yoxlanmalıdır; proqram avtomatik seçim etmir.
- Mövcud reyestrin sütunları uyğun gəlmədikdə yeniləmə dayandırılır. Kodda 47 başlıq mövcuddur; faktiki 48 sütunlu şablon ayrıca yoxlanmalıdır.
- İkidən artıq ölçülərin məlumatı REMARKS sütununa əlavə olunur. Material üçün əvvəlki CS qəbulundan istifadə edilir və təsdiqləmə qeydi əlavə olunur.
- Oxunmayan sətirlər xəbərdarlıq yaradır; Check vərəqinin CONTROL RESULT göstəricisi xəbərdarlıqları da nəzərə alır.
- Excel əvvəl müvəqqəti fayla yazılır; uğurlu yazılışdan sonra hədəf faylı əvəz edir.
- Test: `python -m unittest discover -s tests -v`. Real sketch və reyestr şablonları ilə müqayisə, eləcə də Windows interfeys testi buraxılışdan əvvəl tələb olunur.

## Experimental System Estimator (GA + P&ID)
This is an assisted preliminary pipe takeoff, not automatic routing or fabrication sizing. Open System Estimator in the sidebar. Select a local GA PDF and a P&ID PDF. On the same GA view, enter a confirmed real-world dimension in mm and click its two endpoints; then click estimated route bends. Specify a unique segment ID, deck/view, material, OD x wall thickness from the P&ID, and any independently estimated vertical length (mm). Select the relevant P&ID page before adding the segment. Split routes at diameter/material changes; count each physical segment once. Calibrate each separate GA view even on the same page. The summary groups by material, OD and wall; Excel includes only measured routes and a source audit sheet. Selectable PDF text can suggest size pairs; outlined/scanned text requires manual confirmation. Do not interpret missing routes as zero required material. Pipe-routing and OCR automation are not implemented. No uploaded ship documents are included.

## Universal reyestr + Fabrication Dia Inch
- Yeni reyestr əvvəlki 47 sütunu saxlayır. Mövcud Excel-də başlıqlar sıra, sətir, hərf registri və tanınmış alias-lar üzrə xəritələnir; məlum olmayan/istehsal sütunlarına toxunulmur. Fab Dia və Remarks yoxdursa əlavə edilir.
- `Fab Dia INCH`: açıq `FAB DIA INCH: 12` və ya `SHOP WELD SUMMARY: 2 x DN100; 1 x 2"` kimi PDF məlumatına üstünlük verilir. DN nominal NPS ölçüsünə çevrilir (OD/25.4 deyil).
- PDF məlumatı yoxdursa istifadəçi fitting-end təxminini aktiv saxlaya bilər: dirsək 2, tee 3, reducer hər iki nominal ölçü, qaynaq flanşı 1. Bu, faktiki qaynaq xəritəsi deyil; field weld, pipe-to-pipe, fitting-to-fitting və naməlum uclar ayrıca yoxlanmalıdır. Natamam/naməlum sətirdə hesab boş saxlanılır. Təxmini nəticələr sarı, review qırmızı, PDF məlumatı yaşıl; REMARKS və MIRNEX Fab Review vərəqində mənbə/metod saxlanılır. Mövcud manual Fab dəyəri təxminlə əvəz olunmur.
- Material boru təsvirində aşkar olunan markalara əsasən yazılır. Naməlum material və örtük qiymətləri uydurulmur. PDF Rev varsa istifadə olunur, yoxdursa interfeysdə seçilən Rev qalır.
- Mövcud spool parser dəstəklədiyi PDF layout-ları ilə məhdudlaşır; faktiki spool sketch və reyestr şablonları ilə yoxlama tələb olunur.

## System Estimator — avtomatik ilkin ssenari
1. GA və P&ID PDF-i seçin, **AVTOMATİK ANALİZ ET** düyməsini basın. OCR lokal işləyir, PDF-lər göndərilmir. Hazır Windows build-ə Tesseract və English modeli əlavə olunur. Python mənbə versiyasında Tesseract ayrıca quraşdırılmalıdır.
2. GA-dan LOA/LBP/en/dərinlik, P&ID-dən OD × qalınlıq namizədləri, material və xətt tag-ları oxunur. Vektor/skan yazılar OCR edilir; OCR namizədləri təsdiqlənməlidir.
3. Frame məlumatı olduqda əsas bort xətti üçün ox boyu ssenari hesablanır. Digər təkrarsız tag-lar üçün **yalnız büdcə həssaslığı ssenarisi**: bir lokal xətt = B/2 (B/4–B). Bu fərziyyə faktiki marşrut deyil; uzununa/şaquli keçidlər, tag olmayan xətlər və OCR səhvləri tam əhatə edilmir. Ölçü və marşrut dəlili yoxdursa uzunluq boş qalır, sıfır sayılmır. Frame pitch yalnız aydın və uyğun açıq məlumatdan alınır; dəyişkən və ya bilinməyən frame spacing üçün ox boyu uzunluq boş qalır. Nəticə satınalma/istehsal miqdarı kimi istifadə edilməməlidir.
4. **Avtomatik Excel saxla** — ssenari, mənbə və fərziyyə vərəqləri. Əl ilə ölçmə əvvəlki kimi ayrıdır.

## Windows beta download
Successful builds on the `mirnex/system-estimator` development branch are automatically published as versioned pre-releases in [GitHub Releases](https://github.com/mirzelim89y-pixel/spool-bom-windows/releases). Download **MIRNEX-Windows.zip**, extract the complete MIRNEX folder, then run MIRNEX.exe. The ZIP contains the compiled application and local OCR engine; source-code ZIPs are not the Windows application. Releases remain separate from the stable main branch and are explicitly labelled beta. Review the engineering limitations before using results.

### OCR reliability update
High-resolution separate GA data-block reading, high-contrast thin-line CAD text, portrait/rotated table recognition, and validation of scanned tag dimensions against recognised schedule pairs. The program does not replace conflicting scanned sizes with guessed sizes. Schedule sizes are shown even when no length can be inferred. Empty results are explicitly reported, not treated as zero quantity. Local-run estimates remain declared planning scenarios, not measured routes.

### Line-label reread
Detected upright CAD label regions are re-rendered individually at high resolution and read in batches with a restricted OCR alphabet. A complete reread with the same tag-prefix families replaces the first-pass label; otherwise the original observation is retained. Schedule validation still excludes inconsistent sizes. This improves faint-digit recognition without assuming a particular vessel or system. It does not certify tag completeness or physical routing.
