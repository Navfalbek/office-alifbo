# Build prompt: "Yangi Alifbo" — Word & Excel add-ins for the new Uzbek Latin alphabet

## 1. Context

Uzbekistan updated its Latin-based alphabet (Law OʻRQ-1184, signed 21 October 2026; takes effect ~6 months later). The alphabet becomes 28 letters + one apostrophe (tutuq belgisi). Four letters change:

| Current (old Latin) | New | Unicode (upper / lower) |
|---|---|---|
| Gʻ gʻ | Ğ ğ | U+011E / U+011F |
| Oʻ oʻ | Ö ö | U+00D6 / U+00F6 |
| Sh sh | Ş ş | U+015E / U+015F |
| Ch ch | Ç ç | U+00C7 / U+00E7 |

`Ng ng` stays as is. All other letters are unchanged.

I work at a government statistics office. We have thousands of Word reports and Excel tables in old Latin and in Cyrillic that must be converted to the new alphabet **without damaging the documents in any way**.

> Before coding, check the official law text on lex.uz (OʻRQ-1184) if you can. Keep the whole letter mapping in **one config table** so it can be corrected later without touching logic.

## 2. What to build

Two add-ins with a shared conversion engine:

1. **Word add-in**: `YangiAlifbo.dotm` (loads from the Word STARTUP folder)
2. **Excel add-in**: `YangiAlifbo.xlam`

Technology: **VBA + RibbonX (customUI14.xml)**. Desktop Office for Windows, Office 2013 and newer, both 32-bit and 64-bit (use `PtrSafe`/`LongPtr` if any `Declare` is needed). No internet, no external DLLs, no installers needed by end users.

Each add-in gets its **own ribbon tab** named **"Yangi alifbo"** that looks native (built-in `imageMso` icons, large and small buttons, grouped logically).

## 3. Conversion directions

The engine must support:

1. **Old Latin → New Latin** (main use case)
2. **Cyrillic → New Latin**
3. **New Latin → Old Latin** (reverse, for compatibility)
4. (optional, later) **New Latin → Cyrillic**

### 3.1 Old Latin → New Latin rules

- **Apostrophe variants**: after `O/o` and `G/g`, treat ALL of these as the modifier sign: `ʻ` U+02BB, `‘` U+2018, `'` U+0027, `` ` `` U+0060, `’` U+2019, `ʼ` U+02BC, `´` U+00B4. So `o'`, `oʻ`, `o‘`, `o’`, `o``…` → `ö`.
- **Case**: `Sh`→`Ş`, `SH`→`Ş`, `sh`→`ş`, `sH`→`ş` (treat as lowercase), same for Ch. For all-caps words (`TOSHKENT`), output all-caps (`TOŞKENT`).
- **s+h / c+h that are NOT digraphs**: in standard spelling these are separated by the tutuq sign (`Isʼhoq`, `asʼhob`), so they're safe. But real documents often lack the tutuq. Keep an **exceptions dictionary** (user-editable) for words where `sh`/`ch` must not be merged.
- **Do not convert**:
  - URLs, email addresses, file paths, hashtags, @mentions
  - Text that is clearly foreign (English/Russian words in Latin script, such as `Chicago`, `ChatGPT`, `Michael`, `Schmidt`, `technical`). Use: (a) an exceptions/ignore list, (b) a heuristic. Words containing letters that don't exist in Uzbek Latin (`c` not followed by `h`, `w`) or typical foreign letter clusters (`sch`, `tch`, `chr`, `th`, `ph`) are flagged for review, not auto-converted.
  - Codes and identifiers (mixed letters+digits like `SH-102`, classification codes, SKU-like strings). Make this a setting, default = skip.
  - Text whose Word language tag is set to English or Russian (setting, default ON).
- **Tutuq normalization** (optional setting): after conversion, any remaining apostrophe *between two letters* is the tutuq sign. Normalize it to one configured character (default U+02BC `ʼ`, configurable).

### 3.2 Cyrillic → New Latin rules (based on the 1995 spelling rules, adapted to new letters)

- `Ш`→`Ş`, `Ч`→`Ç`, `Ў`→`Ö`, `Ғ`→`Ğ`, `Қ`→`Q`, `Ҳ`→`H`, `Х`→`X`, `Ж`→`J`, `Й`→`Y`, `Ё`→`Yo`, `Ю`→`Yu`, `Я`→`Ya`, `Ъ`→tutuq, `Ь`→(omit)
- `Е`: at word start and after a vowel, `Ъ` or `Ь` → `Ye`; otherwise → `E`
- `Ц`: at word start and after a consonant → `S`; after a vowel → `Ts`
- Correct case handling for multi-letter outputs: `Ё` at the start of a Title-case word → `Yo`; in an ALL-CAPS word → `YO`.
- **Russian text must not be transliterated.** Many of our documents are mixed Uzbek/Russian. Detect Russian paragraphs/cells: use the Word language tag first. Fallback heuristic: text with Cyrillic and *no* Uzbek-specific letters (`ў қ ғ ҳ`) plus common Russian function words (`и, в, на, по, для, что, с, от, года`) is "probably Russian". Then follow the user's choice: skip / convert / ask.

### 3.3 Engine design

- One pure-VBA module `modConverter.bas`, **identical in both add-ins**: string in, string out, plus a list of "change records" (position, old, new, rule id, confidence).
- **Never put non-ASCII characters literally in VBA source.** The VBA editor is not Unicode-safe. Build every special character with `ChrW(&H...)` constants in `modChars.bas`.
- Mapping tables, exception lists and settings stored in a plain UTF-8 text/INI file under `%APPDATA%\YangiAlifbo\`, created with defaults on first run. Read it with `ADODB.Stream` (UTF-8 safe).
- Return a confidence level per change: `Certain` / `Ambiguous` (exceptions, foreign-looking words, possible Russian).

## 4. DOCUMENT SAFETY: the most important requirement

The converted file must be **identical to the original except for the changed letters**. Formatting, structure and metadata must not change.

### Word
- **Never** assign `.Text` to a paragraph, cell or range larger than the exact characters being replaced. Doing so destroys formatting, fields, comments, bookmarks, footnote references, content controls, images and tracked changes.
- Replace **only the exact characters** (for example, a 2-character `Range` for `sh` → 1-character `ş`). Prefer `Range.Find` with `Replace` (`MatchCase`, and wildcards where needed) or targeted `Range` operations. Process from the end of a story to the start so positions stay valid.
- Cover **all story ranges**: main text, headers/footers (all sections, first page/even page), footnotes, endnotes, text boxes and shapes (including grouped shapes and shapes inside headers), tables (nested too), comments (setting), content controls.
- **Do not modify**: field codes (only displayed results, and only via the field result range; skip TOC/REF/HYPERLINK code text), hyperlink addresses, bookmark names, style names, document properties (unless setting), equations, embedded OLE objects.
- Keep the document's Track Changes state as it was. Add an option **"Convert with Track Changes"** so the user can review every change with Word's normal Accept/Reject.
- Wrap the whole conversion in one `Application.UndoRecord` (Word 2010+), so **one Ctrl+Z undoes everything**.
- Turn off `ScreenUpdating` during work and restore everything in an error handler, even on failure.

### Excel
- Convert **only constant text cells** (`SpecialCells(xlCellTypeConstants, xlTextValues)`). Never touch formulas, numbers, dates, booleans or errors.
- Text inside formulas (`="Toshkent"`): skip by default, and list them in the report.
- **Rich-text cells** (mixed formatting inside one cell): use `Characters(start, len)` so per-character formatting is preserved. Never write `.Value` on them.
- Also cover (each a setting): sheet names (check the 31-character limit and duplicates; warn that references using the old name will be updated by Excel automatically), comments/notes, shapes and text boxes, chart titles/axis titles/data labels, headers/footers, data validation lists.
- **Never change**: number formats, column widths, merged cells, conditional formatting, named ranges, table (ListObject) structure, pivot tables (skip pivot caches and warn), protected sheets (skip and report; never remove protection).
- Excel can't undo a macro, so **always create a backup copy** before converting (`<name>_backup_<timestamp>.xlsx` next to the file, or in a configured folder). The same backup option applies in Word, default ON for batch mode.

### Verification after each conversion (automatic)
Compare before/after and abort/restore if anything structural differs:
- Word: counts of paragraphs, tables, rows/cells, sections, fields, hyperlinks, bookmarks, comments, footnotes, endnotes, inline shapes, shapes, content controls; set of styles used.
- Excel: sheet count, used-range addresses, formula count and formula text (must be identical), merged areas, number formats of changed cells.

## 5. Features & ribbon layout

Tab **"Yangi alifbo"** (label text built with `ChrW`, so either write it in the new alphabet or use a plain label; make UI language switchable: Uzbek (new Latin) / Russian / English).

**Group: Aylantirish (Convert)**
- Direction dropdown: Old Latin → New / Cyrillic → New / New → Old
- **Convert selection**
- **Convert whole document / workbook**
- **Batch convert folder**: pick a folder, optionally with subfolders, convert all .docx/.doc/.xlsx/.xls files, save as new files (suffix or output folder; never overwrite originals by default), with a progress indicator and cancel button.

**Group: Tekshirish (Check)**
- **Check document**: scan WITHOUT changing anything and report:
  - remaining old-alphabet forms (`oʻ`, `gʻ`, `sh`, `ch` and all apostrophe variants)
  - Cyrillic letters inside Latin words (homoglyphs such as Cyrillic `о`, `а`, `е` mixed into Latin text). This is a very common hidden error.
  - wrong look-alike characters (Romanian `Ș` U+0218 instead of `Ş` U+015E; combining cedilla sequences instead of precomposed letters). Offer one-click fix.
  - inconsistent apostrophes/tutuq characters
  - words flagged as ambiguous (foreign, exceptions)
- Highlight findings (Word: temporary highlight, removable with one button. Excel: temporary cell fill, removable), or list them in a results form where clicking an item jumps to it.
- **Review ambiguous**: a dialog that goes through ambiguous words one by one: *Convert / Skip / Convert all / Skip all / Add to exceptions*.

**Group: Vositalar (Tools)**
- **Preview (dry run)**: shows how many changes would be made, by type, without modifying anything
- **Normalize apostrophes** only
- **Conversion report**: after each run, a summary (counts per rule, list of changed words with before→after, skipped items and why). Word: new document. Excel: new sheet in a new workbook. Never insert into the user's file.
- **Remove highlights**

**Group: Sozlamalar (Settings)**
- Settings form (all options above, saved to the INI file)
- **Edit exceptions**: opens the exceptions file
- About / version

## 6. Project structure

```
/src
  /shared        modChars.bas, modConverter.bas, modSettings.bas, modReport.bas, modTests.bas
  /word          modWordMain.bas, modWordStories.bas, frmReview.frm/.frx, frmResults.frm, frmSettings.frm
  /excel         modExcelMain.bas, modExcelScan.bas, (same forms adapted)
  /ribbon        word_customUI14.xml, excel_customUI14.xml, icons (if custom)
/build           build.ps1
/tests           corpus.txt (input<TAB>expected per line), sample .docx/.xlsx files
/dist            YangiAlifbo.dotm, YangiAlifbo.xlam
install.ps1, uninstall.ps1, README.md (Uzbek + English)
```

### Build process (`build.ps1`)
Keep all source as text files in git. The binary add-ins are generated:
1. Use Office COM automation (Word/Excel must be installed. It needs "Trust access to the VBA project object model" enabled, so document how to enable it) to create a blank .dotm/.xlam, import all modules and forms, then save.
2. Inject the RibbonX XML into the saved file as a zip: add `customUI/customUI14.xml`, the relationship in `_rels/.rels`, and images if any.
3. Output to `/dist` and print the version.

If COM automation isn't possible in your environment, write the source files anyway and give me exact manual steps (import modules in the VBA editor + Office RibbonX Editor).

### Installation (`install.ps1` + README)
- Word: copy the .dotm to `%APPDATA%\Microsoft\Word\STARTUP`
- Excel: copy the .xlam to `%APPDATA%\Microsoft\AddIns` and register it so it loads automatically
- Explain macro security: Trusted Locations, and optional code signing with a certificate for wider office deployment
- An uninstall script

## 7. Testing

- `modTests.RunAllTests` runs the converter against `tests/corpus.txt` and prints pass/fail. Include at least 150 cases: every apostrophe variant, upper/lower/title/all-caps, words at sentence start/end, next to punctuation and quotes, `ng`, tutuq words, foreign words, names, URLs, emails, codes, Cyrillic `Е`/`Ц` rules, Russian sentences that must be skipped, mixed-script homoglyph words.
- Sample test documents that exercise every safety rule: Word with styles, multi-section headers/footers, footnotes, tables (nested, merged), text boxes, comments, tracked changes, fields (TOC, page numbers), hyperlinks, images, content controls. Excel with formulas, rich-text cells, merged cells, multiple sheets, protected sheet, charts, notes, a pivot table, a ListObject.
- Automated before/after structural comparison (section 4) on all samples must pass.

## 8. Work plan

Work in phases and show me results after each:

1. Converter engine + test corpus (pure string functions, all tests passing)
2. Word add-in: convert selection/document with full story coverage + safety verification + undo
3. Word: Check, highlights, Review dialog, report
4. Excel add-in: same feature set
5. Batch folder conversion (both)
6. Settings, UI languages, build script, installer, README

Before you start, ask me anything you need: my Office version and bitness, whether our PCs allow macros, the preferred tutuq character, and whether output files should overwrite or be saved as copies.

## 9. Acceptance criteria

- Converting any sample document changes **only letters**, and the structural comparison shows zero differences.
- One Ctrl+Z reverts a Word conversion. Excel always has a backup.
- Formulas in Excel are byte-for-byte unchanged.
- Russian text and foreign words are not corrupted.
- The "Check" function finds every remaining old form and homoglyph in the test files.
- Works offline on Office 2013–365, 32- and 64-bit Windows.
- Code is commented, modular, and the mapping/exceptions can be changed without editing code.
