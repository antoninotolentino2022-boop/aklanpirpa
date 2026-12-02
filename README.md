# PIRPA One-Encode — Schools Division of Aklan

Schools encode or upload their PIRPA Excel **once**. Every required file is generated from it, and the
district and division see the same data as it is saved.

| Generated for each school | Generated for each district | For the division |
|---|---|---|
| Quarterly Accomplishment (official Excel template, filled) | District Consolidated Performance Indicators (official template, one row per school) | Live board of all districts |
| PIRPA/MEA Presentation (division slide design, no animations) | District PIRPA/MEA Presentation | All schools' indicators in one Excel |
| M&E Tool (Enclosure 2, evident items pre-checked) | All school files in one ZIP | Backup of all records |
| Validation Checklist (KRAs + MOVs from WFP/PPAs) | M&E tool / validation per school, with PSDS notes | Quarter setup: test a new template |
| Post-PIRPA Report (drafted from the data; editable) | | |

## Architecture

```
School browser ──┐                        ┌── District browser (board refreshes every 30 s)
  (encode/upload)│   Google Apps Script   │
                 ├──► Web App (Code.gs) ◄─┤
  saved on device│   Google Sheet: Roster, Accounts, Records, Log
  first, synced  │   Google Drive: /Quarter/District/School/ generated files
                 └────────────────────────┴── Division browser
```

* **Front end** (`index.html`, `js/`): runs entirely in the browser, hosted on GitHub Pages like the MOOE portal.
  The Excel, PowerPoint and Word files are built in the browser (bundled libraries in `vendor/`, no CDN needed).
  Pages: Help, Support, Credits, About the designer (texts editable in `js/config.js`).
* **Back end** (`backend/Code.gs`): stores one JSON record per school per quarter in a Google Sheet,
  signs in schools (School ID + PIN), districts and the division (account + PIN), and files the
  submitted Excel and presentation in Drive.
* **Three layers** so new quarters don't break it:
  1. **Core data**: the KPI numbers (LRDO, CRLA, Phil-IRI, RMA, supervision, LAC, trainings, awards,
     stakeholders, MOOE, bullying cases) and narrative sections. Stored once, kept every quarter,
     which gives the quarter-to-quarter comparison automatically.
  2. **Quarter profile** (`js/schema.js → PROFILES`): which KPIs, which assessment period
     (BOSY/MOSY/EOSY), which narrative sections, which template file. A new quarter means a new profile, not new code.
  3. **Template mapper** (`js/xl.js`): reads and writes the official Excel by **labels**:
     sheet names, the "School" header, and section titles such as "F. Issues and Concerns".
     Moved rows, renamed or reordered sheets, and more school rows all work as-is.

## Accuracy: data checks and automatic corrections

Every record is checked before it can be submitted (`js/checks.js`). **To fix** items block submission; **to review** items do not.
* Impossible numbers: more tested than enrolled, more at/below the cut-off than tested, more teachers in LAC or trainings than the school has (from the school profile), grades the school does not offer, accomplishments with no target, two school heads trained.
* Copy-paste: another school's name, the wrong quarter ("2nd Quarter" in Q4; comparisons with last quarter are allowed), old years, a PIRPA date outside the quarter, numbers or characterization identical to last quarter.
* One-click fixes where safe (replace the other school's name, correct the quarter, redraft copied text).
* Template errors corrected in every generated Excel: each TOTAL row is rebuilt as a plain sum of the school rows (fixes the shifted *Trained Teachers* totals and the self-referencing *School Awards* totals), and blank BOSY/MOSY headers are labelled.

## Speed: drafted narratives and captions

`js/narrative.js` holds one generic text for all schools, filled with each school's own name, address, people, counts, dates and last-quarter comparison: KPI characterization and highlights, photo captions, and the Post-PIRPA report. It only fills empty boxes and everything stays editable. The division can change the wording in `js/config.js → narrative`.

## District report: what goes in

* **Numbers**: always all schools, summed by the system (no choosing, so nothing is missed).
* **Texts** (highlights, good practices, issues, insights): the district ticks what goes into the district Excel and presentation. Default until it chooses: each school's first highlight and first insight, all good practices and issues.
* Optional district M&E tool and district Post-PIRPA report, drafted from the consolidated data.

## Accounts

| Role | Signs in with | Can |
|---|---|---|
| School (School Head, PIRPA encoder) | School ID + own PIN | encode, submit; add or reset users of its own school |
| District (PSDS, District PIRPA Coordinator) | District name + own PIN | see and validate its schools; add users, reset PINs, turn accounts off |
| Division admin (SMME) | AKLAN + own PIN | import the roster, manage districts, see everything |
| Division viewer (SDS, ASDS, chiefs) | AKLAN + own PIN | see everything, change nothing |

PINs are 6 digits, stored hashed, shown once when created or reset, and can be changed by the owner. Six wrong tries lock the ID for 15 minutes. Every sign-in and status change is written to the **Log** sheet with the person's name. The roster is imported once from Excel/CSV (School ID, short name, full name, district, level); new schools and districts get accounts automatically, with a downloadable PIN list per district.

## Capacity, retention and clean-up (computed for 500 schools)

| Item | Per school per quarter | 500 schools per quarter | 5 quarters kept |
|---|---|---|---|
| Main record (numbers + narratives) | 10–25 KB | 5–12 MB, 500 rows | 25–60 MB, 2,500 rows |
| Photos (6, resized to 960 px) | 0.4–0.9 MB, **in Drive** | 200–450 MB | kept 2 quarters ≈ 0.9 GB |
| Archived Excel on submit | ~1.2 MB | ~600 MB | ~3 GB |
| Sheet cells used | 27 per record | ~27,000 | ~70,000 of 10,000,000 (under 1%) |

* **Storage**: a free Google account has 15 GB shared with Gmail and Drive. With photos kept 2 quarters and the
  archived Excel files, expect about 4 GB after 5 quarters. Use a dedicated Gmail account for the system
  (not a personal one), or a paid Google One plan if the Excel archive is kept longer. The generated files can always be
  regenerated from the data, so the Excel archive can be cleared any time.
* **Retention**: the sheet keeps the last **5 quarters** (current + 4 earlier, for comparisons). Older quarters are
  moved to `Drive/PIRPA One-Encode Files/Archive/PIRPA-<quarter>-records.json` (kept, not deleted). Photos older than
  2 quarters go to the Drive trash (recoverable for 30 days). Run `installMonthlyCleanup()` once; it then runs on the 1st of each month.
  Change `KEEP_QUARTERS` / `KEEP_PHOTO_QUARTERS` at the bottom of Code.gs.
* **Speed at 500 schools**: each school writes only its own row, in parallel (the lock is used only when a new row is created).
  Lists read four light columns first, then one block of rows. Typing saves to the device at once and to the server after
  4 seconds of no typing, and unchanged records are not re-sent. Google limits a script to 30 requests running at the same time;
  extra requests wait in the device queue and are retried automatically, so nothing is lost at the deadline rush.
* **If more is needed later** (e.g. the whole region): move the Records sheet to one spreadsheet per school year, or to
  Firebase/Supabase. The front end only talks to `store.js`, so the rest of the system does not change.

## What changed between Q3 and Q4 2026 (already handled)

| | Q3 2026 | Q4 2026 |
|---|---|---|
| Assessment period | BOSY | MOSY (with BOSY→MOSY comparison) |
| RMA | KPI | "Not included as KPI" (kept as reference) |
| New KPI | — | Bullying & child abuse cases acted upon (Resiliency & Well-being) |
| Narrative sheet | "Tools&Temp Before PIRPA": 6 sections (Summary, Actual Accomplishment, Top 3, Gaps, Insights, PPAs) | "Q4 Accomplishment Updated": 10 sections (Status of PIs, Summary, WFP/PPAs, Top 3, Good Practices, Issues & Concerns, Under/Over-achievement, Insights, Catch-up Plan, SIP status) |
| Rows | totals at row 28 | totals at row 23 |
| Sheet names | "Stakeholder's Participation…", "CRLA BOSY…" | "Stakeholders Participation…", "CRLA MOSY…" |

## Deploy (about 15 minutes)

1. **Back end**: create a Google Sheet (use a Gmail account, as with the MOOE pilot) → Extensions ▸ Apps Script →
   paste `backend/Code.gs` → run `setup()` once and allow access. It creates the sheets, sample Numancia
   roster with random 6-digit PINs, a district and a division account, and a Drive folder.
2. Add the other districts' schools to **Roster** (School ID, short name as written in the template, full name,
   district, ES/IS/SEC, PIN) and district accounts to **Accounts**.
3. Deploy ▸ New deployment ▸ Web app ▸ *Execute as: Me* ▸ *Who has access: Anyone* → copy the `/exec` URL.
4. **Front end**: put the URL in `js/config.js` (`backendUrl`), upload the whole folder to a GitHub repo,
   enable Pages. Share the link (for example through tinyurl, as with the MOOE portal).
5. Give each school its PIN. Without a backend URL the app runs in **demo mode** (data stays in the browser).

## Adding a new quarter

1. Put the division's new template in `templates/` (for example `Q1-2027.xlsx`).
2. Division page ▸ **Quarter setup ▸ Test a new template**: it shows which KPI sheets and narrative sections it found.
3. In `js/schema.js`, copy the last entry in `PROFILES`, then change `label`, `q`, `year`, `period`, `template`,
   `kpis`, `compareWith`, and the `sections` list (section title pattern + column letters), using what the test showed.
4. A brand-new KPI sheet = one new entry in `KPIS` (sheet name pattern, first data column, column order).
   Records from earlier quarters are untouched.

## If the system is down

Nothing is locked in. Every output is the official template file.

* **Schools**: *Generate ▸ Download all five* (works offline from the last saved data), then upload to the usual link.
  Or fill the official template in Excel as before.
* **Districts**: *Schools submitted Excel files the usual way?* ▸ drop all school files → they are read into the board
  and the consolidated template and presentation are built from them.
* Everything typed while offline is saved on the device and sent when the connection returns.

## Template issues found (corrected automatically in generated files)

* *Trained Teachers-TR Staff*: the TOTAL row was shifted (C20 = `SUM(F7:F19)`), so the dashboard's "Teachers" row showed School Head counts.
* *School Awards*: TOTAL row `C19 = SUM(C6:C19)` included itself (circular reference).
* *LPN_RMA* (Q4): second period block had no label; data rows had no school names.

---
Designed and developed by: Antoniño F. Tolentino, Head Teacher I, Camanci Sur Elementary School
