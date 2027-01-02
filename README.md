# RFQ Automation App

Automates the end-to-end RFQ (request-for-quotation) workflow for the customer's procurement portal:
read RFQ emails from Outlook → export the RFQ from the portal → fill prices/remarks from
a pricelist → import the completed file back → reply to the email with a summary → track
history and produce a monthly outlier report.

It is a set of plain Python scripts (no framework), designed to run on Windows against
Microsoft Outlook (via `pywin32`) and Microsoft Edge (via Playwright).

---

## 1. End-to-end workflow (one RFQ)

1. `main.py` scans the Outlook Inbox for emails that contain an entry link
   (`/entry?access=…`) — RFQ emails are identified by the link, not the sender address.
2. For each unprocessed email, `portal.process_rfq()` opens the link in a persistent Edge
   profile, clicks **Export** (downloads a randomly-named `.xlsx`), runs the fill, then
   clicks **Import** to upload the filled file. It never clicks **Submit** — a human
   reviews and submits on the portal. If **Import** fails (button not clickable within
   10 seconds), the email is retried on later runs, up to **3 attempts**; after the 3rd
   failure it is moved to the `RFQ Failed` folder and replied to with `Import failed`.
3. `fill_quote.py` fills each line's List Price and Remarks from the pricelist.
4. The filled file is saved as `<TRFQ>-done.xlsx` and the empty export is deleted.
5. `outlook.reply_done()` replies (Reply-All) with a short summary (quoted/flagged/
   auto-matched counts + details), keeping the original message body, and attaches the
   filled `<TRFQ>-done.xlsx`. The portal link is pinned to the very top of the reply, and
   inline image attachments are stripped so only the `.xlsx` remains.
6. `tracker.log_quote()` records every filled line in SQLite (`tracking.db`).
7. The email is moved to the `RFQ Processed` folder, and its `EntryID` is added to
   `processed.json` so it is not processed again.

The app is idempotent: re-running only processes *new* emails. `--force <TRFQ>` re-runs a
specific RFQ regardless.

### Email-list (table) RFQ (no portal link)

Some RFQs arrive as a plain HTML **table** in the email body (no portal link). The app
handles those too, via `email_rfq.py`:

1. The scheduler detects inbox emails with no entry link that contain a `<table>` (or a
   plain-text line list) and whose sender address ends in `pancoship.com`.
2. `email_rfq.parse_email_table()` reads the table (column order auto-detected from the
   header row; a header-less table is inferred from the data), falls back to
   `parse_text_lines()` for plain-text lines — either `line_no  code  name  qty [UOM]` or the
   numbered list `line_no) description – IMPA No CODE – qty UOM` (the
   `– IMPA No CODE – qty UOM` tail is optional; UOM is optional too and
   `PCE`/`SET`/`PR` are captured) — then runs the same `fill_quote` logic to quote every
   line.
3. The reply (Reply-All) contains a clean 8-column HTML table — `Line No | Stk ID | Name |
   Qty | UOM | Price | Description | IMPA` (the `Description` column carries the quote
   remark) — inline in the body, plus a `-done.xlsx` whose sheet is the customer's table
   columns with `Price`, `Description`, `IMPA` added. The `IMPA` column is the customer's
   Stk ID when present, otherwise the app's parsed/auto-matched guess.

### Screenshot (image) RFQ (no table in the body)

Some RFQs are sent as a **screenshot** pasted into the email (no table, no text list).
`image_rfq.py` handles these with the Windows built-in OCR engine (offline, no
subscription, no extra Python package):

1. `outlook.get_email_table_rfqs()` returns `kind="image"` for an email whose sender ends
   in `pancoship.com`, with no portal link, no `<table>` and no text lines, whose subject
   contains `RFQ` / `FTQ` / `QUOTATION` / `QUOTE`, that has an image attachment (≥ 2 KB)
   and an inline HTML image at least 300 px wide (a RFQ screenshot is wide; a ~200 px
   signature logo is rejected).
2. `image_rfq.lines_from_message()` saves the image attachments to a temp folder and runs
   `ocr_image.ps1`, which upscales the image 2× (System.Drawing) and calls the Windows OCR
   engine (`Windows.Media.Ocr`, via PowerShell/WinRT). OCR returns words with bounding
   boxes.
3. `image_rfq.lines_from_ocr()` groups words into rows by vertical centre and splits the
   columns by x (line no / code / description / qty / UOM) → the same line dicts as
   `email_rfq.parse_email_table()`.
4. `main.run_email_rfqs()` builds a minimal HTML table from the OCR lines
   (`email_rfq.lines_to_html_table()`) and runs the normal `process_email_rfq()` path
   (fill → reply → `-done.xlsx`).

Notes: OCR needs `powershell.exe` and Windows 10/11. It is accurate on the 2× upscaled
screenshots, but a word can lose a letter (e.g. `WELDING` → `ELDING`); a line without a
code may therefore still be flagged if its description doesn't match. A small fix map
(`OCR_FIXES` in `image_rfq.py`) handles common slips (`MI-I` → `ML`, `IOIL` → `OIL`).
If OCR yields no lines the email is not marked processed (it retries next cycle).

Use `5_Process Table Converter.bat` (or `python retry_email_rfq.py <TQ>`) to re-run one
email-list RFQ on demand (works for a table or a screenshot RFQ).

---

## 2. Setup

Requirements (Windows):

- Python 3.8+
- `pip install playwright pywin32 openpyxl`
- `playwright install` (uses the system **Microsoft Edge** channel; no separate browser
  download needed)
- Microsoft Outlook (desktop) configured with the RFQ mailbox.
- Windows PowerShell (`powershell.exe`) with the built-in Windows OCR language pack — used
  by screenshot RFQs. No extra package or subscription needed.

First run:

1. Put the pricelist `.xlsm` into `pricelist/` (set the sheet name via `sheet_name` in
   `config.txt`). Optionally put a `no_offer.xlsx` there too (IMPA codes to never quote).
2. Edit `config.txt`:
   - set `sheet_name` to the pricelist worksheet name,
   - set `portal_domain` to the portal host,
   - optionally set `check_interval_minutes` and `impa_check`.
   (`sender_email` is kept for reference only; RFQ emails are identified by their entry
   link, not the sender.)
3. Run `python main.py --dry-run` to verify it can find emails and the pricelist without
   touching anything.
4. Run `python main.py` (or double-click `2_Process Inbox.bat`) to process for real.
5. The first portal login happens in the persistent browser profile
   (`browser_profile/`); after that it stays logged in.

Pricelist / no-offer updates can also arrive by email: each scheduler cycle checks the
inbox for a `.xlsm` attachment whose name contains `pricelist_name_pattern` (default `qtn`)
or a `.xlsx` attachment whose name contains `no offer` (no-offer list), saves it into
`pricelist/`, and moves the email to the `Pricelist History` folder.

Double-click shortcuts (all run from their own folder via `%~dp0`):

| File | What it does |
|---|---|
| `1_Start Scheduler.bat` | loop forever, check inbox every N minutes |
| `2_Process Inbox.bat` | process all new emails (sends replies) |
| `3_Process Single RFQ.bat` | prompts for one TRFQ, processes only it (sends reply) |
| `4_Process Single Link.bat` | prompts for a portal URL (for emails that arrived with no link) |
| `5_Process Table Converter.bat` | prompts for an email-list RFQ, re-quotes it and replies (Reply-All by default) |
| `6_Monthly Report.bat` | generate the monthly outlier report |

---

## 3. File layout

| File | Role |
|---|---|
| `main.py` | Orchestrator / CLI. Email loop, reply, logging, idempotency. |
| `portal.py` | Playwright browser automation (export / import / process_rfq). |
| `fill_quote.py` | **The core business logic.** Pricelist parsing, description matching, quote building. |
| `email_rfq.py` | Email-list (table) RFQ parser + converter (no portal link). |
| `image_rfq.py` | Screenshot (image) RFQ OCR: image → word boxes → RFQ lines. |
| `ocr_image.ps1` | PowerShell/WinRT helper: upscales an image and runs the Windows built-in OCR (`Windows.Media.Ocr`). |
| `tracker.py` | SQLite storage + monthly Excel outlier report. |
| `outlook.py` | Outlook COM: inbox scan, link extraction, reply, pricelist/no-offer pickup. |
| `config.py` | Reads `config.txt` (paths + settings). |
| `scheduler.py` | Infinite loop: picks up pricelist/no-offer emails, processes email-list RFQs, then runs `main.run()` every N minutes. |
| `import_latest.py` | Small helper: re-import the newest `*-done.xlsx` into the portal. |
| `retry_email_rfq.py` | Re-run one email-list RFQ (table or screenshot OCR) and reply (Reply-All by default). |
| `add_impa_rows.py` | Fill a range of missing IMPA codes with Net price 0. |
| `migrate_no_offer.py` | Move net-0 placeholder rows from the pricelist into `no_offer.xlsx`. |

CLI (`python main.py`):

```
--dry-run              print what would happen, don't act
--limit N              stop after N emails
--tq A,B               only emails whose subject contains A or B
--skip X               skip emails whose subject contains X
--force Y              only re-process emails whose subject contains Y (used by Redo/Process Single)
--no-reply             don't send the reply email
--link <URL>           process one direct portal /rfq/<id> URL (no email)
```

---

## 4. Configuration (`config.txt`)

`key = value` lines; `#` comments; blank lines ignored. Path values are resolved against
the app folder if relative.

| Key | Meaning |
|---|---|
| `pricelist_dir` | folder containing the newest `*.xlsm` pricelist (and `no_offer.xlsx`) |
| `working_dir` | exports + completed `-done.xlsx` files |
| `browser_profile` | persistent Edge profile (keeps the portal logged in) |
| `reports_dir` | monthly report output |
| `db` | SQLite path (`tracking.db`) |
| `check_interval_minutes` | scheduler interval |
| `sender_email` | legacy/reference (RFQ emails are identified by entry link) |
| `sheet_name` | pricelist worksheet name (e.g. `YourSheetName`) |
| `portal_domain` | portal host (e.g. `customer.epbrowser.com`) |
| `impa_check` | `basic` (default) / `strict` / `off` — see §8 |
| `processed_folder` | Outlook folder for finished RFQ emails (default `RFQ Processed`) |
| `failed_folder` | Outlook folder for RFQ emails that failed import 3× (default `RFQ Failed`) |
| `pricelist_history_folder` | Outlook folder for emailed pricelist/no-offer files (default `Pricelist History`) |
| `pricelist_name_pattern` | substring identifying a pricelist attachment filename (default `qtn`) |

`config.py` exposes `PRICELIST_DIR`, `WORK` (alias), `PROFILE` (alias), `REPORTS_DIR`,
`DB`, `CHECK_INTERVAL_MINUTES`, `SENDER_EMAIL`, `SHEET_NAME`, `PORTAL_DOMAIN`, `IMPA_CHECK`,
`PROCESSED_FOLDER`, `FAILED_FOLDER`, `PRICELIST_HISTORY_FOLDER`, `PRICELIST_NAME_PATTERN`.

---

## 5. Pricelist format (CRITICAL — read this first)

The pricelist is an `.xlsm`; the sheet name is set via `sheet_name` in `config.txt`. Columns
(detected from the header row, so a pricelist with or without the `ALT` column both work):

- `A` = IMPA code (6 digits; occasionally a T-prefixed part code, see §12). **May be blank**
  for items not yet in the IMPA catalog (those are still matched by description and stored
  under synthetic `NOCODE_n` keys).
- `B` = Stk ID, `C` = Doc Date, `D` = **ALT** (an alternative IMPA to quote instead).
- `E` = Description, `F` = UOM, `G` = date.
- `H` = Tender price, `I` = 2025 Tender, `J` = Net price.
- `K` onward = brand columns.

When a row's `ALT` cell points to another IMPA, that row quotes the target IMPA's
description/prices/brands (e.g. `851631` → `850741`), following ALT chains; the alias keys
are marked `_alt_alias` so the description matcher skips them.

### The "shifted" brand layout (non-obvious, important)

The brand columns are **not** simple `(brand, price)` pairs. They are laid out as:

```
K = PRIMARY brand          (no price of its own here; its price is in H/I/J)
L = price of the NEXT brand
M = next brand
N = price of the NEXT brand
O = next brand
... (price always precedes the brand it belongs to)
```

Example row:

```
K='EURO-CUT', L=2.05, M='DORMER UK', N=0.4, O='COBALT', P=5.6, Q='DORMER UK COBALT'
```

parses to `brands = [("EURO-CUT", None), ("DORMER UK", 2.05), ("COBALT", 0.4), ("DORMER UK COBALT", 5.6)]`.

`load_pricelist()` returns a dict: `IMPA -> {"tender": H, "tender25": I, "net": J, "brands": [...], "desc": E}`.
Rows with a blank `A` become keys `NOCODE_1`, `NOCODE_2`, … with `"no_code": True`.

`brands` is a list of `(name, price_or_None)`; the first element is the primary and its
price is `None` (price lives in the tender/net columns).

---

## 6. Quote building — the rules (`fill_quote.quote_item`)

`quote_item(entry, name, quality, two_prices=False)` returns `(price, remark)`.

**Price selection** (`pick_price`): first non-empty of `tender25` (I) → `tender` (H) →
`net` (J).

**Cobalt filter**: unless `"COBALT"` appears in the customer description, brands containing
`COBALT` are dropped.

The remark logic runs in this order:

1. **AUTO DARK** (compact `AUTODARK` in the description) → pick the auto-dark brand(s):
   budget by default, budget + premium when quality is `good`.
2. **Stainless / non-spark** (`is_special(name)` or the item's **primary brand** is special;
   `is_special`: `STAINLESS`, `S.STEEL`, `NON-SPARK` variants, or a standalone word `SS`) →
   always two options: `PRIMARY / $alt_price ALTERNATIVE`.
3. **Explicit brand named in the description** (`brand_in_description`):
   - named an *alternative* → quote **at that brand's own price**, with the primary as the
     cheap option: `NAMED / $primary_price PRIMARY`.
   - named the *primary* → quote at tender, with the first alternative: `PRIMARY / $alt ALT`.
   - (the primary case now uses the **full brand cell**, not a truncated word).
4. **Brand mentioned but not in the pricelist** (via `RefernenceNo : CODE,`) → standard
   two options.
5. **Quality tier** (`quality` = `detect_quality(top_remarks) or detect_quality(name)`):
   - `good` → first `GOOD` brand (see sets below) **at its own price**; if none, first `AVG` brand.
   - `avg` → first `AVG` brand at its own price; if none, cheap + next-cheapest alternative.
6. **TWO PRICES** request (`two_prices`, from `detect_two_prices(top_remarks)`: matches
   `TWO PRICE` / `TWO-PRICE` / `2 PRICE` etc.) → primary + cheapest alternative.
7. **Default** → primary brand only.

Tier sets: `GOOD = {GERMANY, UK/GERMANY, BMI GERMANY, BAHCO, PYRAMEX, PRO-VISE, IMA ITALY}`,
`AVG = {FAPRO, STANLEY, TRAMONTINA, BOSCH, MAKITA, SUMAKE, SUKAKE, IRENO}`.

`tier()` uses substring matching, so brand variants (`TRAMONTINA BRAZIL`, `SUMAKE 100-500NM`,
`SUMAKE/FAPRO`, `FAPRO 1000V`) also resolve to their tier.

`detect_quality` reads the RFQ's "Remarks:" field (kept as the **last** non-empty one, since
the template has a placeholder first) and/or the item description, using whole-word matching:
`GOOD` → good; `AVG`/`AVERAGE`/`FAPRO`/`IRENO` → avg.

### Special flags written into the sheet

- **IMPA mismatch** (see §8): List Price `0`, Remark `IMPA MISMATCH @@@@@@`.
- **`(CHK UOM)`** in a description → leave blank + flag (non-standard unit of measure).

---

## 7. Description matcher (`match_by_description`)

Used for lines with no code, or when the code lookup fails. Order of preference:

1. **AUTO DARK** feature (matches the item whose brands carry `AUTO DARK`).
2. **Priority features** (`NONSPARK`, `STAINLESS`, `100V`) — if the customer wrote one, the
   candidate must also have it (hard filter). `_priority_features` reads the compact text;
   `S.STEEL` / `ST.STEEL` / `S/ STEEL` / `S STEEL` are treated as `STAINLESS`.
3. **Voltage** (`1000V`, `220V`, `110V`, …) — the candidate's voltage set must intersect
   the customer's.
4. **Category guard (hard-coded):** if the customer's word tokens include `ROPE`, the candidate
   description must also mention `ROPE`. A rope request therefore never matches a wrench,
   wheel/cut-off disc or any other non-rope item; wire-rope cutters (`CUTTER WIRE ROPE …`)
   still match.
5. **Size + word scoring** (current formula):
   - word tokens: `_meaningful_tokens(name)` minus tokens containing digit+`MM` and minus
     bare decimals (`1.2`, `4.0` are sizes, not words);
   - size tokens: `_size_tokens(name)`;
   - `overlap` = number of shared word tokens, **plus 1 extra** for each shared token in
     `HEAVY_TOKENS = {"6013", "7016", "7018"}` (AWS electrode classes count double);
   - `model_match` = a shared model code (`_model_codes`: 1–4 letters + 2–6 digits, e.g.
     `BE8040`, `RB26`; metric-thread tokens `M10`, `M14`, … are excluded) → `+100`;
   - `primary_match` = the customer's largest size (`max(sizes)` by numeric value — e.g. a
     disc's diameter) is also in the item's sizes → `+20`;
   - `size_bonus` = `20` if `primary_match` else `0`, plus `10 × size_overlap`;
   - `score = overlap + size_bonus + model_bonus`
     (`+2` when an impact-socket pair — customer has both `IMPACT` and `SOCKET` and the item
     also has both; `+2` when `STRIKING` is shared);
   - candidate gate: `model_match` **or** (`overlap ≥ 1` and `overlap + size_overlap ≥ 3`).
6. **Tie-breaks** (among equal top scores):
   - prefer `12-PT` > `6-PT`; `DEEP` only when the customer wrote `DEEP`;
   - then prefer the item whose leading words match the customer's wording.
   - if still tied → `None` (the line is flagged, never guessed).

Tokenizer normalisations (`_meaningful_tokens` / `_size_tokens`):

- `PHILLIPS` → `PHILLIP`; `ELECTRODES` → `ELECTRODE`; `DISK` → `DISC`.
- plural → singular synonyms for common supply items: `GLOVES→GLOVE`, `WELDERS→WELDER`,
  `CUTTERS→CUTTER`, `SOCKETS→SOCKET`, `WRENCHES→WRENCH`, `HAMMERS→HAMMER`,
  `SCREWDRIVERS→SCREWDRIVER`, `GRINDERS→GRINDER`, `DRILLS→DRILL`, `FILES→FILE`, `BITS→BIT`,
  `TAPS→TAP`, `RODS→ROD`, `BLADES→BLADE`, `DISCS→DISC`, `WHEELS→WHEEL`, `CHAINS→CHAIN`,
  `ROPES→ROPE`, `BELTS→BELT`, `HOSES→HOSE`, `SHEETS→SHEET`, `NUTS→NUT`, `BOLTS→BOLT`,
  `CLAMPS→CLAMP`, `VALVES→VALVE`, `PUMPS→PUMP`, `SPRINGS→SPRING`, `PLUGS→PLUG`,
  `LIGHTS→LIGHT`, `FANS→FAN`, `CHARGERS→CHARGER`, `WASHERS→WASHER`, `BRUSHES→BRUSH`,
  `TORCHES→TORCH`, `SWITCHES→SWITCH`, `HINGES→HINGE`, `GLASSES→GLASS`, `GOGGLES→GOGGLE`,
  `BATTERIES→BATTERY`, `PULLEYS→PULLEY`, `BODIES→BODY`, `KNIVES→KNIFE`, `SHEARS→SHEAR`,
  `PLIERS→PLIER` (full list in `SYNONYMS`).
- `SUS201` / `SUS304` → `STAINLESS`; `S.STEEL` / `ST.STEEL` / `S/ STEEL` / `ST STEEL` → `STAINLESS`.
- `NO.2` / `NO 2` → `NO2`; `PH2` → `NO2`; `PH2x100` → `NO2 100`.
- model numbers joined: `BE-8040` → `BE8040`, `RB-26` → `RB26` (letters + 2–6 digits).
- `AC220V` → `220V`; `E 6013:2.6` → `E6013 2.6MM`; `E6013` → `6013`.
- decimal comma → dot: `2,6` → `2.6`; a comma before exactly 3 digits is a thousands
  separator (`1,000V` → `1000V`).
- `SCREW DRIVER` → `SCREWDRIVER`; `×` / `✕` / `✖` / `⋅` → `X` for dimensions.
- inch fractions (`3/8`) protected so the slash survives; `X` concatenations split
  case-insensitively (`16MMX30MTR`, `65mmx5/8` → `65MM` + `5/8`).
- `GENERIC_WORDS` (see the set in `fill_quote.py`) are ignored: includes `ELECTRIC`,
  `PNEUMATIC`, `HYDRAULIC`, `AUTOMATIC`, `MANUAL`, `POWER`, `INDUSTRIAL`, `DIA`, `HEAD`,
  `BODY`, `SPLIETHOFF`, `GROUP`, `CATALOG`, `REF`, `SPECIAL`, `ALUM`, `BRONZE`, and common
  English stopwords. Quoted brand names, `#model` / `#grit` and `CAP.xxx` are stripped.
- The text is split at `| IMPA / | SSM / | Ref.` and at the metadata markers
  `Tender Category`, `Vessel Notes`, `Maker :` to drop catalog/metadata noise.

**Size tokens (`_size_tokens`)**:

- `14MM`, `14 MM`, `14X17MM` (ordered minXmax), ranges `10-32MM`.
- `E 6013:2.6` → `2.6MM`; for `ELECTRODE` text also bare decimals in the industry set
  `2.0 / 2.5 / 2.6 / 3.2 / 4.0 / 5.0` (e.g. `7016 -3.2` → `3.2MM`).
- X-joined dimensions without `MM`: `125X6.0X22` → 125 / 6.0 / 22 (after `×` → `X`).
- dimension labels: `OD=100 XT=2.0 X H=16MM` → `100 X 2.0 X 16MM` (also `ID=`, `DIA=`,
  `BORE=`, `THICKNESS=`, `THK=`, `TH=`, `T=`, `D=` — only when a digit follows `=`;
  `XT=` / `XH=` / `X T=` are treated as the separator `X`).
- bare space-separated dims in a `DISC`/`DISK` description: `150 1.2 22` → 150 / 1.2 / 22.
- metre lengths: `15M`, `15MTR`, `15 MTR` → `15MTR` (tape measures, ladders, chains, hoses…).
  Guarded so model codes are not caught: the number must not follow a letter/`#`
  (e.g. `#6M-6-7`, `#C1550M` are ignored) and the unit must end the token.
- decimal sizes stay one token (`2.0MM`, not `0MM`); `27X24` is normalised to `24X27`.

**Code extraction** (`extract_impa_codes`) finds the item code in a description:
6-digit numeric IMPA (with optional spaces/dashes), `IMPA…` / `IMPA CODE:…` labels,
`Part No.:TP02246` part numbers, standalone T part numbers (`TA93278`, `TP02246`, `T02250`,
`TP022465`), and spaced T part numbers (`TP 02250`) when `jex` appears in the description
or the text carries an explicit `Ref. No.` label (e.g. `Ref. No.- TP 01478`).
`999999` is skipped (placeholder). A code written with a `CO-` prefix (the customer's
internal code, e.g. `CO-683813`) is only accepted if that code itself exists in the
pricelist; otherwise it is recorded in column `L` for reference and the line falls back
to the description matcher.

---

## 8. IMPA mismatch sanity check

When a line already has an IMPA code (from the portal's Stk column or the description), the
app verifies the code's pricelist description actually matches the customer's words. The
behaviour is controlled by `impa_check` in `config.txt`:

- **`basic`** (default): flag `IMPA mismatch` (price 0, remark `IMPA MISMATCH @@@@@@`) only
  when there is **zero** word overlap **and** zero size overlap, or a **voltage mismatch**
  (the customer specified a voltage the item does not have).
- **`strict`**: also flag weak matches (≥ 4 meaningful words but fewer than
  `min(4, pricelist keyword count)` shared keywords).
- **`off`**: never flag.

The `basic` mode avoids false positives from notation differences (`12.7MM` vs `1/2"`,
`SUS201` vs `STAINLESS STEEL`, marketing copy, `1,000V` vs `1000V`, etc.).

**Battery vs mains voltage:** a battery voltage (`12, 18, 20, 21, 24, 36, 40, 48, 56, 60, 80V`
— e.g. a cordless tool) vs mains voltages (`100, 110, 120, 200, 220, 230, 240, 380, 400,
415, 440V` — e.g. the charger's input) is not a contradiction. The mismatch is not flagged
when the customer's voltages are all battery voltages and the item's voltages are all mains
voltages. Battery↔battery and mains↔mains mismatches are still flagged.

**Voltage-only fallback:** when the only problem is a voltage mismatch (not a zero-overlap
case), the app calls `match_by_description()` and if it finds a different, real IMPA it uses
that instead of flagging — the line is added to `auto_matched` for review.

---

## 9. Tracking & monthly report

`tracking.db` (SQLite) logs every filled line: RFQ reference, line id, IMPA, name, qty,
price, remark. The monthly report (`python tracker.py report`) writes an Excel file to
`reports/` and highlights outliers:

- price > 20% off the median for the same IMPA,
- first-time items,
- quantity > 3× the median for the same IMPA.

`tracking.db` is filled by the portal RFQ flow (`main.run()` and `--link`).
Email-list (table / screenshot) RFQs produce a `-done.xlsx` and a reply but are not
written to `tracking.db`. The report uses the last 30 days (`period_days=30`).

---

## 10. Scheduler

`scheduler.py` loops forever: each cycle it (1) checks the inbox for pricelist / no-offer
emails and saves their attachments into `pricelist/`, (2) processes email-list RFQs
(HTML/text table or screenshot OCR), (3) runs `main.run()` (portal RFQs), then sleeps
`check_interval_minutes` minutes and repeats. It only stops on Ctrl+C (or closing the
window). Errors are caught and logged so a transient failure doesn't stop the loop.

- Pricelist email: `.xlsm` attachment whose filename contains `pricelist_name_pattern`
  (default `qtn`) → saved into `pricelist/` (other matching `.xlsm` files are removed
  first) and the email moved to `Pricelist History`.
- No-offer email: `.xlsx` attachment with `no offer` in the filename → saved as
  `no_offer.xlsx` and the email moved to the same `Pricelist History` folder.

---

## 11. Idempotency

`processed.json` stores the set of processed email `EntryID`s. `main.run()` skips any email
already in it. `--force <TRFQ>` filters the inbox to *only* that RFQ and bypasses the
processed check (so it re-runs even if already done).

---

## 12. Known business rules / gotchas (history — don't re-derive these)

- **`999999`** is the customer's placeholder for "no IMPA code" — never treat it as a real code.
- `no_offer.xlsx` (IMPA codes to never quote) is a blacklist: any line resolving to one of
  those codes is written with **price 0** and a blank remark, and not flagged.
- T-prefixed part numbers (`TA93278`, `TP02246`, …) live in the pricelist's IMPA column and
  are extracted from descriptions (`Part No.:`, standalone, or `TP 02250` when `jex` is
  present).
- The customer **never buys** the non-pricelist items; flagging them is correct (do not add them
  to the pricelist automatically).
- "2025 tender price first, otherwise tender price, otherwise net price" is the price order.
- "first brand" is the default; description overrides: `GOOD`→good tier,
  `avg/average/fapro/ireno`→avg tier, `non-spark/stainless`→two options, explicit brand→that
  brand + a cheap option.
- A named **alternative** brand is quoted at **its own brand-column price** (not tender).
- `1000V` (and any voltage) is a **hard** requirement: quote a 1000V item when the customer
  says 1000V.
- `NO.2` / `#2` is the Phillips number and is a key differentiator for screwdrivers.
- Blank IMPA columns are intentional ("not in the IMPA catalog yet") and are still matched
  by description.
- The portal only reads List Price + Remarks on import; other columns are for the user's
  reference.
- The brand columns use the **shifted** layout (§5) — this has tripped up matching before.
- `TOWA` " / $" doubling was investigated and intentionally **left as-is** (a change was
  reverted).
- Description-matcher rules refined in use:
  - bare decimals (`1.2`, `4.0`) are sizes, not words;
  - evidence gate: `overlap + size_overlap ≥ 3` with at least 1 shared word (a model
    match bypasses the gate);
  - largest-size (diameter) match +20, each shared size +10, model code +100,
    `6013/7016/7018` double, `IMPACT`+`SOCKET` pair +2, `STRIKING` +2;
  - an exact tie returns `None` (flagged, never guessed).
- Text normalisations that fixed real missed matches: `×` → `X`, `OD=/XT=/H=` labels,
  dimension labels only when a digit follows `=`, electrode bare diameters
  (`2.0…5.0` after `ELECTRODE`), X-joined dims with no `MM`, bare disc dims
  (`150 1.2 22`), decimal comma `2,6` → `2.6`, `S.STEEL`/`ST.STEEL`/`S/STEEL` →
  `STAINLESS`, plural→singular synonyms, `DISK`→`DISC`, `RB-26`→`RB26` (2-digit models).
- Battery voltage vs mains voltage is not a mismatch (e.g. 20V cordless tool vs 110/220V
  charger input) — that exception is applied in the IMPA-mismatch check (§8). The
  description matcher itself still requires the two voltage sets to intersect.

---

## 13. Additional notes

- All the quoting logic lives in `fill_quote.py`; the other files are plumbing (plus the OCR
  handling for screenshot RFQs in `image_rfq.py` / `ocr_image.ps1`).
- The `-done.xlsx` files are filled by writing columns `I` (List Price), `K` (Remarks), and
  `L` (the parsed/matched IMPA, for reference — the Stk ID column `E` is left untouched).
  The RFQ line layout is: `C`=RFQ line id, `D`=Line number, `E`=Stk ID, `F`=Name,
  `G`=Qty, `H`=UOM, `I`=List Price, `J`=Line Total, `K`=Remarks, `L`=parsed IMPA.
- Voltages are normalised before matching: `1,000V` → `1000V`, `AC 220V` / `AC220V` → `220V`,
  and AC/DC suffix forms `1,000 AC` / `1000VAC` / `1000 V AC` / `24V DC` → `1000V` / `24V`,
  and ranges `220/240V` → `{220V, 240V}` (only mains-style `NNN/NN` ranges with a 3+ digit
  first number). Close voltages are grouped (`200–240V` → `220V`, `100–110V` → `110V`), so
  a 240V item matches a 220V request. Only plausible voltages are kept: `≥ 100V` or a
  known battery voltage (`12, 18, 20, 21, 24, 36, 40, 48, 56, 60, 80V`); alloy ratios like
  `23/14V` or `18/8V` are therefore not voltages.
- Email-list RFQs use their own output layout: the customer's table columns plus
  `Price`, `Description`, `IMPA` (`build_filled_table` / `build_clean_html_table` in
  `email_rfq.py`). Screenshot RFQs first turn the OCR lines into a minimal 5-column table
  (`Line No | Stk ID | Name | Qty | UOM`) via `email_rfq.lines_to_html_table()`.
- There are many `test_*.py` scripts in the development workspace (not included here) that
  encode the expected behavior of the matcher/quote logic — worth re-creating if you change
  `fill_quote.py`.
- The portal is reached via the configured `portal_domain` (in `config.txt`); Export/Import are text elements (`Export`,
  `Import`); Import opens a hidden `<input type=file>` (Playwright `expect_file_chooser`).
- The pricelist changes frequently (daily/hourly); the app re-reads the `.xlsm` fresh on
  every run. Maintenance helpers (included): `add_impa_rows.py` (fill a range of missing
  IMPA codes with Net price 0) and `migrate_no_offer.py` (move net-0 placeholder rows from
  the pricelist into `no_offer.xlsx`).
