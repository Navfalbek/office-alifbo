# Yangi Alifbo — Word, Excel va PowerPoint uchun yangi oʻzbek lotin alifbosi qoʻshimchasi

**[Özbekça](#özbekça)** · **[English](#english)**

Word (`YangiAlifbo.dotm`), Excel (`YangiAlifbo.xlam`) va PowerPoint (`YangiAlifbo.ppam`) uchun qoʻshimchalar: eski lotin
yoki kirill yozuvidagi hujjatlarni **2026-yil 21-oktyabrdagi ÖRQ-1184-son Qonun**
boʻyicha yangilangan alifboga oʻtkazadi — **formatlash, tuzilma va formulalarga
tegmasdan**.

| Eski | Yangi | Unicode |
|---|---|---|
| Gʻ gʻ | Ğ ğ | U+011E / U+011F |
| Oʻ oʻ | Ö ö | U+00D6 / U+00F6 |
| Sh sh | Ş ş | U+015E / U+015F |
| Ch ch | Ç ç | U+00C7 / U+00E7 |

`Ng ng` oʻzgarmaydi. Qonun 2027-yil 22-aprelda kuchga kiradi.

---

## Özbekça

### Nima qiladi

- **Eski lotin → Yangi**, **Kirill → Yangi**, **Yangi → Eski lotin**, **Yangi lotin → Kirill**.
- Har bir oʻzgarish *aynan oʻsha harflarni* almaştiradi (`sh` → `ş` uçun faqat 2 ta belgi),
  şuning uçun qalin/kursiv harflar, maydonlar, izohlar, şarhlar, xatçöplar, kontent
  kontrollari, rasmlar va tuzatişlar (Track Changes) buzilmaydi.
- Word: asosiy matn, barça kolontitullar (birinçi/juft sahifa ham), izohlar (snoska),
  şarhlar, matn maydonlari va şakllar, jadvallar (içma-iç ham), kontent kontrollari.
- Excel: faqat matnli kataklar (formulalarga **heç qaçon** tegmaydi), boy matnli kataklar
  `Characters()` orqali, izohlar (notes), şakllar, diagramma sarlavhalari, kolontitullar,
  maʼlumotlarni tekşiriş röyxatlari, xohişga köra varaq nomlari.
- PowerPoint: slaydlar, guruhlar, jadvallar, SmartArt, diagramma sarlavhalari, spiker
  izohlari (notes), namuna slaydlar va maketlar (master/layout). Slayd raqami va sana
  maydonlariga tegmaydi.
- Tekşiriş: qolgan eski harflar, lotin söz içidagi kirill harflari (masalan kirillça `о`),
  notöğri öxşaş belgilar (`Ș` U+0218, `ı`, birikuvçi belgilar), har xil apostroflar,
  noaniq sözlar. Bir tugma bilan tuzatiş, vaqtinçalik belgilaş, natijalar röyxati.
- Noaniq sözlarni (Chicago, ChatGPT, istisnolar, rusça matn) birma-bir körib çiqiş.
- Oldindan köriş (heç narsa özgarmaydi), hisobot (YANGI hujjat/kitobda), papkani paket
  aylantiriş (asl fayllar saqlanadi).
- Interfeys: özbekça (yangi lotin), ruscha, inglizça.

### Örnatiş

1. Word, Excel va PowerPointni yoping.
2. PowerShell'da:

   ```powershell
   powershell -ExecutionPolicy Bypass -File install.ps1
   ```

3. Word/Excel/PowerPointni oçing — lentada **Yangi alifbo** yorliği paydo böladi.

Öçiriş: `uninstall.ps1` (`-RemoveSettings` — sozlamalarni ham öçiradi).

### Makro xavfsizligi

- `install.ps1` fayllarni Word **STARTUP** va Excel/PowerPoint **AddIns** papkalariga nusxalaydi. Bu
  papkalar Office'da standart **işonçli joylar** (Trusted Locations) hisoblanadi, şuning
  uçun makrolar ogohlantiriş'siz işlaydi. Skript faylga internetdan kelgan belgisini ham
  olib taşlaydi (`Unblock-File`).
- Tarmoqda keng tarqatiş uçun qöşimçalarni **raqamli imzo** bilan imzolang (pastdagi
  inglizça böğimga qarang) va sertifikatni guruh siyosati orqali «Trusted Publishers»ga
  qöşing.

### Foydalaniş

**Yangi alifbo** yorliği:

| Guruh | Tugmalar |
|---|---|
| Aylantiriş | Hujjatni/Kitobni aylantiriş · Papkani paket aylantiriş · Yönaliş · Tanlanganni aylantiriş · Tuzatişlar bilan (Word) / Bekor qiliş (Excel) |
| Tekşiriş | Hujjatni tekşiriş · Noaniqlarni körib çiqiş · Öxşaş belgilarni tuzatiş · Belgilaşlarni olib taşlaş |
| Vositalar | Oldindan körib çiqiş · Hisobot · Apostroflarni bir xillaştiriş |
| Sozlamalar | Sozlamalar · Interfeys tili · Istisnolar · Harflar jadvali · Dastur haqida |

- **Word**: butun aylantiriş **bitta Ctrl+Z** bilan bekor qilinadi.
- **Excel**: makrolarni Excel bekor qila olmaydi, şuning uçun aylantirişdan oldin **har doim
  zaxira nusxa** (`<nom>_backup_<vaqt>.xlsx`) saqlanadi; Ctrl+Z yoki «Aylantirişni bekor
  qiliş» özgarişlarni qaytaradi.
- **PowerPoint**: Excel kabi — avval zaxira nusxa (`<nom>_backup_<vaqt>.pptx`), keyin
  «Aylantirişni bekor qiliş» tugmasi.
- Har bir aylantirişdan söng tuzilma avtomatik tekşiriladi; harflardan boşqa narsa
  özgargan bölsa, aylantiriş bekor qilinadi.
- Katta fayllar: 190 betlik Word hujjati ~36 s da, 180 ming matnli katakli Excel kitobi
  ~20 s da aylantiriladi (batafsil: inglizça «Performance» böğimi).

### Harflar jadvali va istisnolar

Barça fayllar `%APPDATA%\YangiAlifbo\` papkasida (birinçi işga tuşganda yaratiladi):

- `mapping.ini` — **yagona harflar jadvali** (eski→yangi, kirill→yangi, öxşaş belgilar,
  rus tilini aniqlaş söz röyxatlari). Kodni özgartirmasdan tuzatiş mumkin.
- `exceptions.txt` — `[NoMerge]` (s+h, c+h alohida harf: `Is|hoq*`), `[Ignore]`
  (heç qaçon aylantirilmaydigan sözlar), `[ForceConvert]`, `[ToCyrillic]` (yangi lotin →
  kirill uçun luğat: `sentner* = центнер`, `oktyabr = октябрь`).
- `settings.ini` — barça sozlamalar.

Özgartirgandan söng: Sozlamalar → «Qayta yuklaş».

---

## English

### What it does

Three add-ins (Word, Excel, PowerPoint) with one shared conversion engine:

- **Old Latin → New**, **Cyrillic → New** (1995 spelling rules adapted: `Е` → `Ye` at word
  start / after vowels / after `ъ ь`, `Ц` → `S` / `Ts`, `ъ` → tutuq, `ь` dropped, `ьо` → `yo`,
  correct Title/ALL-CAPS for `Ё Ю Я`), **New → Old Latin**, **New Latin → Cyrillic**.
- New Latin → Cyrillic: `ö ğ ş ç` → `ў ғ ш ч`, `q h x` → `қ ҳ х`, `yo yu ya` → `ё ю я`,
  `ye` → `е` (at word start / after a vowel) or `ъе` (after a consonant, `obyekt` →
  `объект`), `e` → `э` at word start / after a vowel (`ekin` → `экин`), tutuq → `ъ`
  (`maʼlumot` → `маълумот`). What letters alone cannot know (`ц`, `ь`, `ъ` in Russian
  loanwords, month names: `sentner` → `центнер`, `kompyuter` → `компьютер`, `oktyabr` →
  `октябрь`) comes from the user dictionary `[ToCyrillic]` in `exceptions.txt`. Brands
  and foreign words (`c`, `w`, `sh`, `th`, `ph`, inner capitals), Roman numerals (`XXI`),
  codes, URLs and e-mails stay Latin.
- Every apostrophe variant after o/g is accepted (`ʻ ‘ ' ` ’ ʼ ´`).
- `Sh/SH` → `Ş`, `sh/sH` → `ş`; ALL-CAPS words stay ALL-CAPS (`TOSHKENT` → `TOŞKENT`).
- Never converted: URLs, e-mails, file paths, hashtags, @mentions, domain/file names,
  codes and identifiers (`SH-102`, `A12B`; setting), foreign-looking words (`c` without `h`,
  `w`, `sch tch chr th ph ea ee oo ou ae`, inner capitals, non-Uzbek letters) — these are
  listed for **Review** instead —, words in the ignore list, Russian paragraphs (Cyrillic
  direction; detected by Uzbek letters, Russian function words and endings), text whose
  Word language tag is English/Russian *when that tag is not simply the document's
  default* (see below).
- Optional tutuq normalisation (default `ʼ` U+02BC).

### Document safety (the most important requirement)

**Word**

- `.Text` is never assigned to anything larger than the exact characters being replaced.
  A story's text is mapped to document positions segment by segment; field codes, field
  and content-control marks, comment marks, floating-shape anchors, tracked deletions and
  equations are excluded; every segment is verified to map 1:1. Before each replacement
  the characters in the document are compared with the expected old text.
- Covers the main text, all headers/footers of all sections (first/even page too),
  footnotes, endnotes, comments (setting), text boxes and shapes (incl. grouped and
  header shapes), tables (nested), content controls.
- Field codes, hyperlink addresses, bookmark names, styles, equations and OLE objects are
  never modified; field *results* (e.g. hyperlink display text) are converted.
- Letters inside tracked insertions are left alone (they would split the revision); the
  report lists them. Track Changes state is preserved; optional "Convert with Track
  Changes".
- One `Application.UndoRecord` → one Ctrl+Z undoes everything.
- Automatic verification (paragraphs, sections, tables/rows/cells, fields + all field codes,
  hyperlinks, bookmarks, comments, notes, inline shapes, shapes, content controls,
  equations, paragraph styles, and the exact length change of every processed story).
  Any difference → the conversion is undone.

**Excel**

- Only constant text cells. Formulas, numbers, dates, booleans and errors are never touched;
  text inside formulas is listed in the report.
- Rich-text cells are edited with `Characters(start, len)`; plain cells keep their `'`
  prefix and can never turn into numbers/dates/formulas (every write is read back).
- Optional (settings): sheet names (31 chars, unique, warning about formula updates),
  notes, shapes, chart / axis titles and custom data labels, headers/footers (format codes
  such as `&P`, `&"Arial,Bold"` are protected), validation lists.
- Never changed: number formats, widths, merged cells, conditional formatting, names,
  ListObject headers (default), pivot tables, protected sheets (skipped and reported).
- A backup copy is always saved first; the add-in also keeps its own undo log
  (Ctrl+Z / "Undo last conversion").
- Automatic verification: sheet count, used ranges, every formula byte-for-byte, merged
  areas, objects, protection, defined names, number formats of changed cells.

**PowerPoint**

- Slides, grouped shapes, tables, SmartArt, chart / axis titles, speaker notes (setting),
  slide masters and layouts (setting). Slide-number and date placeholders (fields) are not
  touched; comments are reported, not changed.
- Every edit goes through `TextRange2.Characters(start, len)`, so run formatting stays;
  each shape's text is read back and restored if it differs.
- A backup copy is saved first (`SaveCopyAs`), plus the add-in's own undo log ("Undo last
  conversion").
- Automatic verification: slides and layouts, shapes (id/type/name), group members, table
  sizes, SmartArt nodes, charts, paragraph counts, hyperlink addresses, comments, notes,
  masters and layouts.
- Language tags are handled like in Word (below), with the presentation's dominant
  language.

**Word language tags.** Uzbek text is very often tagged English or Russian (keyboard /
proofing default), so a tag is honoured only when it is *not* the dominant language of the
document or of the current story, and only when its script matches the text being
converted (a Russian tag on Latin text means nothing). A paragraph that is clearly Uzbek
is converted anyway (setting).

### Install

Close Word, Excel and PowerPoint, then:

```powershell
powershell -ExecutionPolicy Bypass -File install.ps1
```

- Word: `dist\YangiAlifbo.dotm` → `%APPDATA%\Microsoft\Word\STARTUP`
- Excel: `dist\YangiAlifbo.xlam` → `%APPDATA%\Microsoft\AddIns`, registered so that Excel
  loads it at start.
- PowerPoint: `dist\YangiAlifbo.ppam` → `%APPDATA%\Microsoft\AddIns`, registered
  (`HKCU\...\PowerPoint\AddIns\YangiAlifbo`, AutoLoad) so that PowerPoint loads it at start.

Only one app: `install.ps1 -WordOnly` / `-ExcelOnly` / `-PowerPointOnly`.

Both folders are default **Trusted Locations**, so no macro prompt appears. Uninstall:
`uninstall.ps1` (`-RemoveSettings` also deletes `%APPDATA%\YangiAlifbo`).

### Macro security and code signing (office-wide deployment)

1. Obtain a code-signing certificate (enterprise CA or commercial). For a test, run
   `SelfCert.exe` from the Office folder.
2. Open the add-in (`dist\YangiAlifbo.dotm` in Word / `.xlam` in Excel; for PowerPoint sign
   `build	mp\YangiAlifbo_pp.pptm` and save it again as `.ppam`), press Alt+F11,
   **Tools → Digital Signature… → Choose**, save.
3. Deploy the certificate to the users' **Trusted Publishers** store (Group Policy), and set
   the macro policy "Disable all macros except digitally signed macros".
4. Re-sign after every rebuild (the build produces unsigned files).

### Usage

Ribbon tab **Yangi alifbo**:

- **Convert**: Convert document / workbook / presentation · Batch convert folder (`.docx
  .doc .docm .xlsx .xls .xlsm .pptx .ppt .pptm`, subfolders, save with suffix or into a folder, never overwrite
  originals unless explicitly chosen — then a backup is made first; progress + Cancel) ·
  Direction · Convert selection · With Track Changes (Word) / Undo last conversion (Excel,
  PowerPoint).
- **Check**: Check document (nothing is changed; results list — click to jump) · Review
  ambiguous (Convert / Skip / Convert all / Skip all / Add to exceptions) · Fix look-alikes ·
  Remove highlights (Word, Excel; PowerPoint has no highlight, the results list selects the
  text instead).
- **Tools**: Preview (dry run, counts by rule) · Conversion report (a NEW document /
  workbook: summary, counts per rule, changed words before→after, ambiguous words,
  skipped items and why, files) · Normalize apostrophes.
- **Settings**: settings dialog · UI language (Uzbek new Latin / Russian / English) · edit
  exceptions · edit mapping table · about.

### Configuration files (`%APPDATA%\YangiAlifbo\`, UTF-8, created on first run)

| File | Content |
|---|---|
| `mapping.ini` | **the one letter-mapping table**: apostrophe variants, old→new, new→old, Cyrillic→new (with context rules), Russian/Uzbek detection lists, homoglyphs, look-alikes, foreign markers |
| `exceptions.txt` | `[NoMerge]` (s+h / c+h are two letters; `\|` marks the split, `*` = any ending), `[Ignore]`, `[ForceConvert]`, `[ToCyrillic]` (New Latin → Cyrillic dictionary: `sentner* = центнер`) |
| `settings.ini` | all options (also through the Settings dialog); `DebugLog=1` writes `debug.log` |

After editing: Settings → **Reload** (or restart Office). The defaults live in the repo in
`config\` and are compiled into the add-ins.

### Build from source

All source is plain text in git; the binaries are generated:

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1 -AllowVbomTemporarily
```

1. `tools\gen-embedded.ps1` turns `config\*.ini`, `config\exceptions.txt` and
   `src\shared\lang.tsv` (UTF-8) into `src\shared\modEmbedded.bas` with `\uXXXX`
   escapes — the VBA source stays pure ASCII (the VBA editor is not Unicode-safe).
2. Word, Excel and PowerPoint are automated: a blank `.dotm` / `.xlam` / `.pptm` → `.ppam` is created, every module, class
   and form is imported, the file is saved.
3. `customUI/customUI14.xml` and its relationship are injected into the package.
4. The 347 corpus tests run in all three add-ins (`-SkipWord`, `-SkipExcel`,
   `-SkipPowerPoint` build a subset). PowerPoint must be closed: it runs only once per
   user, and the build would otherwise use your open window.

Building needs **"Trust access to the VBA project object model"** (File → Options → Trust
Center → Trust Center Settings → Macro Settings). `-AllowVbomTemporarily` switches it on for
the build only and removes it afterwards. `tools\dev-check.ps1 -App Word|Excel|PowerPoint` additionally
runs *Debug → Compile* and reports the first compile error with its module.

**Manual build** (if automation is not possible): create a blank macro-enabled template /
add-in, import `src\shared\*.bas` + `src\word\*.bas` (or `src\excel\*.bas`, `*.cls`), insert
four UserForms named `frmSettings`, `frmResults`, `frmReview`, `frmBatch` and paste the code
of `src\shared\forms\<name>.form.vba` (controls are created at run time), for Excel paste
`src\excel\ThisWorkbook.vba` into *ThisWorkbook*, save, then add
`src\ribbon\word_customUI14.xml` / `excel_customUI14.xml` with the Office RibbonX Editor
as `customUI14.xml`.

### Tests

- `tests\corpus.txt` — 347 cases (`input<TAB>expected`, sections per direction / mode):
  every apostrophe variant, all case forms, punctuation and quotes, `ng`, tutuq words,
  exceptions, foreign words, names, URLs, e-mails, paths, codes, Cyrillic `Е`/`Ц`/`ъ`/`ь`
  rules, Russian sentences, New Latin → Cyrillic (`ё ю я е э ъ`, dictionary, Roman
  numerals, brands), homoglyphs, look-alikes, apostrophe normalisation, option variants. Run with `modTests.RunAllTests` (Alt+F8) or by the build.
- `tests\make-samples.ps1` creates `sample.docx` / `sample.xlsx` / `sample.pptx` / `check.docx` that
  exercise every safety rule; `tests\run-integration.ps1` converts them through the built
  add-ins and checks structure, text and formatting independently.
- `tests\make-bigsamples.ps1` builds large files (`big.docx`, ~190 pages; `big.xlsx`,
  180k text cells + 180k formulas); `tests\benchmark.ps1 [-Direction n] [-Source name]`
  times a conversion through the batch API (verification included).

### Performance (large files)

Measured with `tests\benchmark.ps1` (Office 365, one laptop core; whole conversion
including the structural verification):

| File | Direction | Changes | Before | Now |
|---|---|---:|---:|---:|
| `big.docx`, 190 pages | Old Latin → New | 41,102 | 1,249 s | 36 s |
| `big_d1.docx`, 190 pages | New Latin → Cyrillic | 399,912 | ~1,067 s | 105 s |
| `big.xlsx`, 180k text cells | Old Latin → New | | 92 s | 20 s |
| `big_d1.xlsx` | New Latin → Cyrillic | ~1.7M letters | | 36 s |

What made the difference:

- Engine: candidates are found with `InStr` and only the chunks around them are
  analysed; segment and paragraph lookups are binary searches; long strings are built
  with arrays + `Join` (string `&` in a loop is quadratic in VBA).
- Word: one reusable work range per story (three COM calls per edit); contiguous letters
  of a word are replaced at once when the paragraph's formatting is uniform; Review
  items keep text positions during the conversion and get their `Range` afterwards —
  thousands of live `Range` objects made every edit slower (Word updates each of them);
  spelling/grammar-as-you-type and background pagination are paused during the pass.
- Excel: plain-text areas skip the per-cell rich-text check; one read-back per cell;
  formulas are read per area (`Range.Formula` array) for the verification snapshot.

Set `DebugLog=1` in `settings.ini` to get per-story timings in
`%APPDATA%\YangiAlifbo\debug.log`.

### Project structure

```
config/            mapping.ini, exceptions.txt, settings.ini   (defaults, UTF-8)
src/shared/        modChars, modConverter (engine), modSettings, modLang, modReport,
                   modResults, modTests, modRibbon, modBatch, modEmbedded (generated),
                   lang.tsv, forms/*.form.vba
src/word/          modWordMain, modWordStories, modWordVerify
src/excel/         modExcelMain, modExcelScan, modExcelVerify, clsAppEvents.cls, ThisWorkbook.vba
src/powerpoint/    modPptMain, modPptScan, modPptVerify
src/ribbon/        word_customUI14.xml, excel_customUI14.xml, ppt_customUI14.xml
build/build.ps1    tools/gen-embedded.ps1, tools/dev-check.ps1
tests/             corpus.txt, make-samples.ps1, run-integration.ps1,
                   make-bigsamples.ps1, benchmark.ps1
dist/              YangiAlifbo.dotm, YangiAlifbo.xlam, YangiAlifbo.ppam
install.ps1, uninstall.ps1
```

### Known limitations

- New Latin → Cyrillic is rule-based: Russian loanwords with `ц`/`ь`/`ъ` that are not in
  the `[ToCyrillic]` dictionary come out letter by letter (`stansiya` is in the list,
  an unlisted `kvitansiya` gives `квитансия`). Add such words to the dictionary.
- Word language tags are heuristic (see above). Foreign-word detection is heuristic; the
  ignore list and the Review dialog cover the rest.
- Excel threaded comments (Microsoft 365) are reported, not changed. Pivot tables are
  skipped. Review in Excel covers cells.
- PowerPoint: comments, slide-number/date fields, text in pictures and embedded OLE
  objects are not changed; there is no colour highlighting of findings. Chart data labels
  and legends in PowerPoint charts are not converted.
- Letters inside tracked insertions are not converted (accept/reject first, then convert).
- Requires desktop Office 2013+ for Windows (32/64-bit; no `Declare` statements are used).
