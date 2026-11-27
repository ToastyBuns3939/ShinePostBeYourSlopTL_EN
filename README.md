# MESG translation toolkit

Two single-file Python 3.8+ tools. `mesg_tool.py` needs nothing but Python; `bundle_tool.py` also needs `pip install lz4`
(and `pip install UnityPy` only for the optional `verify --deep`). Every table, report and manifest is an Excel
workbook (.xlsx). There is no CSV anywhere.

## Workflow
```
python mesg_tool.py   verify  TextAsset/                       # self-test: every file rebuilds byte-identical
python mesg_tool.py   extract TextAsset/ tables/               # -> tables/COM_001_ja.xlsx, ... (one workbook per game file)
   ... translate the `translation` column in tables/*.xlsx ...
python mesg_tool.py   repack  TextAsset/ tables/ patched/      # -> patched/<same file names> + repack_report.xlsx
                                                               #    add --no-pronoun-system to skip the $[僕] check (see below)
python mesg_tool.py   manifest TextAsset/ manifest.xlsx
python mesg_tool.py   check   tables/                                          # translations with more lines than the dialogue box fits
python mesg_tool.py   explain TextAsset/ tables/ OPN_ja 7 --patched patched/   # why is (or isn't) this line in the patch?

python bundle_tool.py repack  <game dir> patched/ out/ --map TextAssets.json      # put them back into the game's bundles
python bundle_tool.py verify  out/ patched/ --deep
```
`translation_xlsx.zip` is the output of the extract step (137 workbooks), so you can start straight away.
Options: `extract --no-speakers` (leave the speaker columns empty), `extract --speakers my.xlsx` (use your own speaker
table instead of the built-in one; columns `file`, `id`, `speaker`, `confidence` - `speakers_all_story_files.xlsx` has
exactly these and can be edited and fed back), `extract --fresh` (discard existing translations).
Re-running `extract` **keeps** your translations and notes (merged by id). A workbook that exists but cannot be read
(corrupt, half-synced, locked by another program) is left untouched, never overwritten.

## Progress display (every command of both tools)
`[ 37/137]  27% |######------------| COM_012_ja   200 rows, 200 speakers   ETA 3s`
One live-updating line on a terminal, one line per file when piped to a log, a summary line at the end.
`--progress {auto,bar,lines,off}` (`off` = summary only).

## The translation workbooks (one .xlsx per game file)
Each workbook has one sheet (named after the game file) with these columns:

| column | meaning |
|---|---|
| id | string id (Music_TWC_main_ja uses its `MsgIdName` key) |
| kind | `text`, `command` (script condition, locked), `codes-only` |
| speaker, speaker_confidence | inferred speaker (story files only, see below) |
| japanese | original text, real line breaks inside the cell, shaded grey. **Never read back** by repack |
| translation | empty, shaded yellow. Leave empty = keep the Japanese |
| notes | free |

The header is frozen and has filter buttons, multi-line cells wrap. Every column is text-formatted, so cells starting
with `+`, `-` or `=` (24 of them, e.g. `+$(rewardSkillPt)…`) are never turned into formulas.
* Rows are matched by `id`, not by position, so sorting or filtering is safe. Do not edit `id`, the header names or
  delete the header row. Editing `japanese` does nothing (repack reuses the original bytes).
* Works in Excel, LibreOffice and Google Sheets. In Google Drive an .xlsx normally opens in Sheets while staying an
  .xlsx (look for the ".XLSX" badge next to the title); if it ever gets converted, use File > Download > Microsoft
  Excel (.xlsx) and put the file back in `tables/`. Keep the file name (`COM_001_ja.xlsx`) - that is how repack finds it.
* Tested: all 137 workbooks match the game files cell for cell (checked with openpyxl), LibreOffice opens and re-saves
  them and the tool reads the result identically, edits made by other software repack to exactly the expected bytes.
  Excel and Google Sheets themselves could not be tested.

## Opting out of the Japanese pronoun placeholder (`$[僕]`)
`$[僕]` is the game's first-person pronoun variable (the "custom Japanese pronoun system"). By default repack insists that
a translation keeps every `$[僕]` of the Japanese line, which is why English lines with a plain "I" are rejected with
`missing: $[僕]`. To leave that system out of the translation for now:
```
python mesg_tool.py repack TextAsset/ tables/ patched/ --no-pronoun-system
```
With it, `$[僕]` may appear any number of times in a translation, including never; nothing else about the checking
changes (control codes, `$(…)` fields and the other placeholders are still enforced). The summary tells you how many
applied translations differ from the Japanese only in that token. `--ignore-token TOKEN` does the same for any other
placeholder (repeatable, exact text, e.g. `--ignore-token '$[僕]' --ignore-token '$(count)'`). Turning the system back on
later is just leaving the option out; lines that still contain `$[僕]` keep working either way.

## Dialogue box limit: at most 3 lines per cell
The dialogue box shows 3 lines, so a dialogue cell whose translation has more lines than that (a cell with 4 or more lines;
a trailing blank line counts as a line) is reported. UI and system files are exempt: they hold menu/label text, not
dialogue. The exempt files are the 28 you listed: `CharacterName_ja`, `CsAdvTitle_ja`, `Music_TWC_main_ja`, `UIAdventure_ja`,
`UIAudition_ja`, `UIBooking_ja`, `UICommon_ja`, `UICommunication_ja`, `UIContents_DLC001-004_ja`, `UIFacility_ja`,
`UIFinancialStatement_ja`, `UIFunding_ja`, `UIHistory_ja`, `UILive_ja`, `UILiveResult_ja`, `UIManagement_ja`, `UIMember_ja`,
`UIMemberViewer_ja`, `UIMemoryViewer_ja`, `UIMenu_ja`, `UIPrepare_ja`, `UIPresent_ja`, `UIQuest_ja`, `UISponsor_ja`, `UITitle_ja`
(built in, `LINE_EXEMPT` in `mesg_tool.py`). **Every other file is checked as dialogue**, including `UIRom_ja` and
`UIStoryMenu_ja`, which start with "UI" but were not on the list; the tool prints a note whenever such files are checked.
In the game's own Japanese, dialogue files never exceed 3 lines per cell (only `UIRom_ja` has longer cells, 4-9 lines),
which suggests `UIRom_ja` is UI text: `--line-exempt UIRom_ja` exempts it.
```
python mesg_tool.py check  tables/ [-o line_check.xlsx]          # tables only: list every translated cell that is too long
python mesg_tool.py repack TextAsset/ tables/ patched/            # also checks (default: applies them, reports as WARN)
python mesg_tool.py repack ... --reject-too-long                  # refuse over-long translations: the Japanese stays
python mesg_tool.py repack ... --max-lines 2 | 0 | --line-exempt UIRom_ja    # other limit / no check / more exemptions
```
`check` writes `line_check.xlsx` (file, id, speaker, lines, over by, lines in the Japanese, the translation with its line
breaks) and prints the first few. `repack` prints a `dialogue box (3 lines): N translated dialogue cells checked, M too long`
line and adds WARN rows (or ERROR rows with `--reject-too-long`) to `repack_report.xlsx`; `explain` shows the line count of
one row. Only the number of lines is checked, not how wide a line is.

## A translated line is not in the patch? (`explain` and the accounting lines)
Every `repack` ends with an accounting line that has to add up:
`accounting: 261 translated cells found in the tables = 261 applied + 0 rejected + 0 with an id that is not in the game file`.
If a line you translated is missing, one of these is the reason, and repack now says so instead of staying silent:
* **rejected** - listed as `ERROR` in `repack_report.xlsx` with the reason (missing `$[…]`/control code, script-command row,
  or too many lines when `--reject-too-long` is on).
* **id not in the game file** - the `id` cell was changed, or the row came from another file.
* **duplicate id** - a sort/paste produced two rows with the same id; only the last one is used (`WARN`).
* **cell holds only spaces** - treated as empty (`INFO`).
* **no table for that file** - the file stays Japanese; repack prints how many files have no workbook (and which, if few).
* **Japanese in the table differs from the game file** (`WARN`) - the sheet was probably sorted with only some columns selected,
  so translations moved to the wrong ids. Sort with all columns selected (or use a filter). `--require-japanese-match`
  refuses such rows instead of applying them (it also refuses rows where you deliberately edited the Japanese cell).
* **the patched folder is stale** or the later step used old files: `explain` shows it.

`python mesg_tool.py explain TextAsset/ tables/ OPN_ja 7 --no-pronoun-system --patched patched/` prints, for one line: the
Japanese, the translation cell, the locked tokens on both sides, how many sheet rows have that id, the verdict under the
options you give it, and what the file in `patched/` actually contains at that id (your translation, the Japanese, or
something else). If it says APPLIED and `patched/` holds your translation, the problem is after this step (the
`bundle_tool` step or which game file is loaded); if `patched/` still has the Japanese, repack was run without the
option or before the edit was saved. Excel only writes its changes to disk when you save the workbook.

## Locked tokens (must appear unchanged in your translation)
* `{{01:FFD6910D}}`, `{{02}}`, `{{03:1C00}}`, `{{04}}`, `{{0F:..}}`, `{{10}}`, `{{11:..}}` - binary control codes
  (01/02, 03/04, 0F/10 behave like start/end pairs of a styled span; the payload is part of the token)
* `$[僕]`, `$[…]`, `$(unitName)`, `$(count)` … - game placeholders
* `<color=#E40000>`-style rich-text tags

Repack compares the locked tokens of every translated row with the original (except tokens you opted out of, above). A row with a missing, extra or malformed
token (or start/end tokens that no longer nest) is **rejected: the Japanese is kept** and the reason is written to
`repack_report.xlsx`. `--allow-mismatch` overrides this (not recommended). Rows with `kind=command` (ODR_ja condition
lines such as `CountVocalLv(1)`, `else`) can never be translated. You may move tokens around inside a sentence; keep
line breaks as real newlines in the cell. The report also lists INFO rows whose translation has more lines than the
original (text-box overflow risk).

## Speaker labels - inferred, not read from the game
The MESG files contain **no speaker data**. Labels exist for 107 story files (25,819 rows); not for the 30 UI,
title, name and music files. `speaker_confidence` is `high` / `medium` / `low`; **treat `low` as unlabeled**.
`SYSTEM` = line with control codes (e.g. the "…のメンタル不調が解消された。" notices); `不明` = no confident speaker
(e.g. characters the model has no style data for, such as 螢). `speakers_all_story_files.xlsx` has the full list with
scores and the method per file.

| files | method | measured accuracy |
|---|---|---|
| COM_001, RAN_001 | hand-labelled (read line by line) | - |
| other COM / YEE / RAN (one idol + manager) | style model + sequence model, 5-fold by file | on the two hand-labelled scenes, held out: **77%** overall; high 93% (n=96), medium 86% (n=94), low 57% (n=108) |
| STL, REG, DIL, END, OPN, LIV, VAL, YEB, LEA, ODR (several characters) | same, with the scene's cast | on one hand-labelled scene (STL_005, 114 lines): **49%** overall; high 94% (n=16), medium 67% (n=21), low 35% (n=77). **About 76% of these rows are `low`.** REG/DIL/END were not validated |

How it works: a classifier trained on the character-by-character speech style of the single-idol scenes (each idol and the
manager speak differently), combined with cues such as who is being addressed and who is present. It only knows
manager / narration / the named idols. Third speakers (staff, fans, announcers) get forced onto one of those or 不明.
`manifest.xlsx` has a `speaker_labels` column with the confidence mix per file. The authoritative source is the game's
script/timeline data, which is not in these files.

## Getting the files out of, and back into, the game (`bundle_tool.py`)
The text files are `TextAsset`s: 132 of them sit in Unity bundles (UnityFS format 8, Unity 6000.0.28f1) and `UIRom_ja`
also sits in the plain serialized files `globalgamemanagers` and `resources.assets`. `bundle_tool.py` reads and writes all
of these. It uses your `TextAssets.json` (Name / PathID / Source) to know where everything is. `<game dir>` is the folder
that contains `romfs` (the romfs folder itself also works).
```
python bundle_tool.py unpack  <game dir> unpacked/ --rescan --expect TextAsset/   # first run scans (slow), saves unpacked/bundle_mapping.json
python mesg_tool.py   extract unpacked/ tables/
   ... translate ...
python mesg_tool.py   repack  unpacked/ tables/ patched/ [--no-pronoun-system]   # copies bundle_mapping.json into patched/
python bundle_tool.py repack  <game dir> patched/ out/                       # finds the mapping: no scan
python bundle_tool.py verify  out/ patched/ --deep        # re-read everything written (--deep: also with UnityPy)
```
* **The tool builds its own mapping file.** `unpack` saves `bundle_mapping.json` in its output folder: same layout as your
  `TextAssets.json` (Name, PathID, Source, Container, Type) plus the size of each game file. When you used `--map`, the saved
  file is your map plus anything the scan found that the map lacked. `mesg_tool.py repack` copies it next to the patched
  files, and `bundle_tool.py repack` looks for it there (then in the current folder), prints which mapping it uses and
  skips the scan completely. If it scanned itself, it saves the mapping into the patched folder so the next run is fast.
  `--map FILE` names a mapping explicitly, `--rescan` ignores a saved one (do this after a game update; the tool also warns
  when a game file's size no longer matches the mapping), `--save-mapping PATH` changes where it is written.
* **Scans are faster and `--expect` limits them.** A scan first looks at each bundle's object table and only reads a bundle
  completely when it contains TextAssets (a 25 MB texture bundle costs about 130 KB of reading). Without a mapping file,
  `--expect DIR` (or the names of the files you are repacking) limits what the scan collects to those names.
  While it works you see a live "listing files ..." line, and each bundle appears as `reading ...` until its result line
  replaces it, so a slow disk never looks like a freeze.
* `unpack` writes one raw file per TextAsset plus `unpack_manifest.xlsx` (name, source, PathID, size, SHA-1). Your
  existing `TextAsset/` folder is the same data; unpack is only needed to get the extra copies below.
* With a mapping, `--expect TextAsset/` makes the tool look for any name in that folder that the mapping does not list by
  scanning the bundles. In your mapping these six are missing: `REG_004_ja`, `REG_011_ja`, `REG_014_ja`, `UIContents_DLC002_ja`,
  `UIContents_DLC003_ja`, `UIContents_DLC004_ja` (probably in the DLC `Content2-4` bundles). `repack` does the same scan
  for any patched file whose name is not in the mapping. Scanning skips files over `--max-size` (default 8 MB).
* **Same name in several places.** `UIRom_ja` (globalgamemanagers + resources.assets) and `UIStoryMenu_ja` (DLC Content1-4)
  exist more than once. The first copy keeps the plain name. Copies with identical content are covered by that file
  (patching `UIStoryMenu_ja` patches all identical copies). A copy with different content is unpacked as
  `Name@<where>` (e.g. `UIStoryMenu_ja@Content3`) and is only touched if you supply that file; repack prints a note
  when a copy is left alone. The `@` names work as normal file names in `mesg_tool.py`.
* `out/` mirrors the game's relative paths (`out/romfs/Data/...`). For LayeredFS copy `out/romfs` to
  `atmosphere/contents/<TitleID>/romfs` (the same layout works for Ryujinx mods). `bundle_report.xlsx` lists old/new
  sizes and CRC values, `repack_manifest.xlsx` what went where.
* Without the mapping file the tool scans the folder itself: `index <dir> -o index.xlsx`, `unpack <dir> <out>` and
  `repack <dir> ... --index index.xlsx` work on any folder of bundles.
* **Scanning shows every bundle it reads.** Whenever the tool scans (no mapping file, or names missing from it) it
  first summarizes the folder (files found, bundles to read, other files ignored, bundles skipped as too large and
  their sizes), then prints one line per bundle with the full relative path, size, and either what is inside
  (`1 TextAsset: OPN_ja`, matches to the names being searched for marked `*`, or `no TextAsset (contains: Texture2D x3,
  ...)`) or the exact reason it failed (`LZMA ... not supported`, `could not parse the bundle ...`). The lines stay on
  screen even in a terminal, a final list repeats the failures, and `scan_log.xlsx` (next to the output, or
  `--scan-log PATH`) has one row per file looked at, including skipped ones: status, size, reason, object types,
  TextAssets, seconds. If an asset you expect is not found, look there first: the usual causes are a bundle over
  `--max-size` or a file that failed to parse (the log gives the reason). `--progress off` leaves the summary lines only.
* **Plain serialized files are scanned too** (`globalgamemanagers`, `resources.assets`, `level0`, `sharedassets0.assets` ...:
  files that are not bundles). Only their metadata and their TextAssets are read, so even a 500 MB `resources.assets`
  costs milliseconds and `--max-size` does not apply to them (it only limits bundles). Raw `.resS` / `.resource` data
  files are ignored on purpose (they hold no TextAssets). Repacking such a file rewrites it (all other objects are
  copied unchanged; objects behind a resized TextAsset move by a multiple of 16 bytes; bytes after the last object are
  kept). The tool checks that every other object is byte-identical afterwards. Format 22 (Unity 6000.0) only.
* **Stale mapping entries are ignored.** An entry that does not exist in its file (for example the second `UIRom_ja` in
  `TextAssets.json`, which points at `globalgamemanagers`, where the real file holds no TextAssets) is reported, skipped,
  left out of the saved `bundle_mapping.json`, and never becomes the "main copy" of a name, so the real copy keeps the
  plain file name.
* Without the mapping file the tool scans the folder itself: `index <dir> -o index.xlsx`, `unpack <dir> <out>` and
  `repack <dir> ... --index index.xlsx` work on any folder of bundles.

How it edits: only the TextAsset bytes are replaced in the serialized file; object table entries, file-size fields,
directory info, block info and the bundle header are updated to match. Objects behind a resized object are moved by a
multiple of 16 bytes so their alignment is kept. The bundle's data stream is rebuilt **in place**: bytes before, between
and after the nodes are copied as they were, and the tail keeps whatever rule the original used (padded to 16 like the
`Ounce` bundles, or ending exactly at the last node like the DLC bundles), so bundles built with different settings all
work. Before writing, the tool rebuilds the unchanged bundle and checks that its content is the same; afterwards it
re-reads what it wrote and checks that every object, and every node, that was not meant to change is byte-identical.
Modified bundles have been confirmed to load in an emulator.
If a bundle still fails with `layout self-check failed: ...`, the message lists what differs (node contents, names/flags,
offsets, block flags); send that text, it identifies the bundle variant.

**CRC.** Addressables can store a CRC-32 per bundle in its catalog and refuse a bundle that does not match. By default
(`--match-crc both`) the tool adds a few spare bytes that nothing references so a patched bundle's CRC-32 equals the
original's, for both common definitions (whole file, and the decompressed data stream). `--match-crc none` turns this
off. Plain files such as `resources.assets` have no CRC.

The new strings must also render in the game font.
