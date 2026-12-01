# OIC XMLA Collector

โปรแกรมสำหรับดึง **ข้อมูลสรุปสถิติประกันภัยจาก OIC Dashboard** ผ่าน XMLA แล้วบันทึกเป็นไฟล์ **Excel (.xlsx)** ใช้งานบน Windows ผ่าน Terminal UI ได้โดย **ดับเบิลคลิก `START_OIC.bat`** ไม่ต้องแก้ไขโค้ด Python

> ต้องมีบัญชีและสิทธิ์เข้าใช้งานเว็บไซต์ OIC ตามปกติ โปรแกรมนี้ไม่ใช่เครื่องมือข้ามขั้นตอน Login

## OpenTUI interface (three windows)

Main, Query Designer and Job Designer now share a single OpenTUI React/TypeScript source, `oic_ui.tsx`. Python owns the existing operations, credentials, checkpoints, MDX, XMLA, SQLite and Excel. The UI communicates with its own Python process over UTF-8 JSONL; it does not start a web server. Existing worker terminals remain unchanged.

### Windows installation (once)

Keep your existing Python virtual environment and dependencies. Install Bun in addition:

```powershell
winget install Oven-sh.Bun
```

Open a new terminal, enter the repository, activate your existing `.venv` if applicable, then run:

```powershell
bun --version
bun install
python oic_collector.py
```

Use a Bun version supported by OpenTUI 0.9.10 (Bun 1.3.14+ on Windows x64; Windows ARM64 requires the appropriate native package and Bun version). Do not omit optional native dependencies. The pinned direct dependencies are specified in `package.json`. A real `bun.lock` is produced by `bun install`; it has not been generated in the source-edit environment. Once generated, use `bun install --frozen-lockfile` for subsequent reproducible installations.

### Start and control

- Double-click `START_OIC.bat` or run `python oic_collector.py` (also `--cli`). The same Python launcher starts Bun and the matching Python backend automatically.
- Main → สร้างคำขอ opens Query Designer; Main → สร้างงาน opens Job Designer, both in dedicated Windows Terminal windows. Direct commands: `python oic_collector.py --designer` and `python oic_collector.py --job-designer`.
- `python oic_collector.py --job-designer --edit-job J001` opens an existing job. Scope buttons select individual cells, entire rows/columns, or all available cubes. Prepared scope remains locked.
- The main workspace has a combined catalog/inventory table, Applied/Pending lists, compact operation monitor, and activity log. Ctrl +/- is handled by the terminal; OpenTUI responds to actual terminal rows and columns. Ctrl+S requests a stop; Ctrl+Q requests a safe close.
- Query preview and job planning remain local. Refresh, verification, member discovery and extraction use the existing authentication and collection engines. STOP requests the existing graceful stop; force stop applies only to a custom query batch owned by this frontend.
- An active collection from another process is displayed/guarded rather than forcibly taken over. Stop it in its owning window before starting new work. Existing JSON files, SQLite schema, raw XML, and checkpoints are retained.
- Settings shows authentication metadata only. To replace JWT/Cookie, edit `.env` externally while all operations are stopped, then reload. Existing secrets are not sent to the renderer; the UI supports explicit clearing and changing the output directory.

### Legacy and diagnostics

Use `python oic_collector.py --legacy-ui` for the previous Textual main interface (combine with `--designer` or `--job-designer` for its designer screens). `--headless`, `--test-only`, worker commands and `START_OIC_AUTH.bat` retain their existing behavior. The remainder of this README describes the existing engine and legacy workflow; OpenTUI uses equivalent Thai action labels.

Run `bun run typecheck` after installing dependencies. Windows native rendering, Thai text width, resize, process shutdown, and end-to-end operation integration require local verification. No CI or new test files are included in this migration.

## 1. เตรียมเครื่อง (ครั้งแรกครั้งเดียว)

1. ติดตั้ง [Python 3](https://www.python.org/downloads/windows/) และเลือก **Add Python to PATH** ระหว่างติดตั้ง
2. ดาวน์โหลด Repository นี้จากปุ่ม **Code → Download ZIP** บน GitHub แล้วแตกไฟล์ลงในโฟลเดอร์ที่ต้องการ
3. เปิดโฟลเดอร์โปรแกรม พิมพ์ `powershell` ในแถบที่อยู่ของ File Explorer แล้วกด Enter
4. ติดตั้งส่วนประกอบที่ใช้เปิด Terminal UI:

   ```powershell
   python -m pip install -r requirements.txt
   ```

หากคำสั่ง `python` ไม่ทำงาน ลอง `py -3 -m pip install -r requirements.txt` แทน

## 2. เข้าเว็บไซต์ OIC และเตรียมข้อมูล Session

1. เปิด [OIC Dashboard](https://onlinewebibs.oic.or.th/) ใน Google Chrome แล้ว **Login ด้วยบัญชีที่ได้รับอนุญาต**
2. เปิดหน้ารายงาน Pivot เช่น **อุบัติเหตุและสุขภาพ (AH)**
3. กด **F12** เพื่อเปิด Developer Tools → เลือกแท็บ **Network**
4. หากไม่เห็น Request ให้กด **F5** เพื่อโหลดหน้าใหม่
5. ที่ช่องค้นหาใน Network พิมพ์ **GenToken** แล้วคลิก Request ชื่อนี้

### 2.1 คัดลอก Bearer Token

เลือกแท็บ **Preview** ของ Request `GenToken` แล้วคัดลอก **ค่าของ `d` ทั้งหมด** (JWT ที่ขึ้นต้นคล้าย `eyJ...`) ไม่ต้องคัดลอก `d:` และไม่ต้องใส่คำว่า `Bearer`

![ตำแหน่ง Bearer Token ใน GenToken Preview](docs/images/01-bearer-token.webp)

### 2.2 คัดลอก Cookie

ยังอยู่ที่ Request `GenToken` เดิม → เปิดแท็บ **Headers** → เลื่อนลงไปที่ **Request Headers** → หา **Cookie** → คัดลอก **ค่าทั้งหมด** ตั้งแต่ Cookie ตัวแรกถึงตัวสุดท้าย (รวมเครื่องหมาย `;` ระหว่างค่า) ไม่ต้องคัดลอกชื่อหัวข้อ `Cookie:`

![ตำแหน่ง Cookie ใน GenToken Request Headers](docs/images/02-cookie.webp)

> ภาพประกอบปิดบังข้อมูลจริงแล้ว ค่า Token และ Cookie ถือเป็นข้อมูลลับที่ใช้เข้าถึง Session ห้ามส่งให้ผู้อื่นหรืออัปโหลดขึ้น GitHub

## 3. สร้างไฟล์ .env

ในโฟลเดอร์เดียวกับ `oic_collector.py` ให้คัดลอก `.env.example` เป็นไฟล์ชื่อ **`.env`** โดยเปิด PowerShell แล้วรัน:

```powershell
Copy-Item .env.example .env
notepad .env
```

ใส่ค่าที่คัดลอกจากขั้นตอนก่อนหน้าเป็น **บรรทัดเดียวต่อหนึ่งตัวแปร**:

```dotenv
OIC_BEARER_TOKEN=วางค่า_d_ที่คัดลอกมา
OIC_COOKIE=วางค่า_Cookie_ทั้งบรรทัดที่คัดลอกมา
OIC_OUTPUT_DIR=output
```

กด **Ctrl+S** เพื่อบันทึกไฟล์ ตรวจสอบว่าไฟล์ชื่อ `.env` จริง ๆ ไม่ใช่ `.env.txt` **ไม่ต้องใส่ชื่อ `Cookie:` หรือ `Bearer` นำหน้าค่า**

## 4. เปิดโปรแกรมด้วยการดับเบิลคลิก

ดับเบิลคลิก **`START_OIC.bat`** ในโฟลเดอร์โปรแกรม ระบบจะค้นหา Python และเปิด **OpenTUI** ผ่าน Python Launcher (ติดตั้ง Bun และ Dependencies ตามขั้นตอนด้านบนก่อน)

> **Terminal UI เปิดได้แม้ JWT หรือ Cookie หมดอายุ** ไม่ต้องตรวจ Session ให้ผ่านก่อนจึงจะเปิดโปรแกรม

หากไม่ต้องการใช้ไฟล์ `.bat` เปิด PowerShell ในโฟลเดอร์แล้วรัน:

```powershell
python oic_collector.py
```

## 5. Five-Cube Field Catalog และ Dedicated Query Designer

หลัง Session ผ่าน Main Terminal จะค้นหา Field Catalog ของ AH/FI/MR/MI/MV แบบ AGGREGATE_FY ทีละหมวด โดยยังไม่เริ่มเก็บสถิติ

- GetStructure ให้ CAPTION และกลุ่ม มุมมอง/ข้อมูล ตาม OIC
- GET_MENUTEMPLATE_LIST กับ XMLA Metadata ให้หลักฐานจับคู่ MDX Identifier
- แสดง CAPTION ต้นฉบับทุกภาษา ไม่แปล ไม่เปลี่ยนชื่อ
- Cache อยู่ใน output/catalog/AH.json, FI.json, MR.json, MI.json, MV.json
- UNVERIFIED คือไม่มี Mapping พอใช้ส่ง Query; UNSUPPORTED คือ Calculation/Filter ที่ยังไม่รองรับ
- Discovery ไม่ใช่หลักฐานว่า XMLA Execute ผ่านทุกรายการ

กด **OPEN QUERY DESIGNER** เพื่อเปิด Textual Window แยกจาก Main Terminal โดย Main ยังทำงานต่อ

1. เลือก Insurance Category AH/FI/MR/MI/MV
2. เลื่อนดู Tree ที่แบ่ง GROUP_DIMENSION → DIMENSION → CAPTION หรือค้นหา CAPTION, DATAFIELD, DATATABLE และ MDX
3. คลิกฟิลด์ในกลุ่มมุมมอง แล้วกด A เพื่อเพิ่ม X = ROWS หรือ S เพื่อเพิ่ม Y = COLUMNS (มีปุ่ม + X / + Y)
4. คลิกฟิลด์ในกลุ่มข้อมูลเพื่อเปิด/ปิด Measure ใน VALUES; เลือกหลายรายการได้
5. เพิ่มหลายฟิลด์ต่อแกน เลือกจาก Dropdown แล้วกด ↑/↓/× เพื่อจัดลำดับหรือลบ
6. ปรับ WORKERS (เริ่มต้น 4), X CHUNK (1), Y CHUNK (20)
7. กด PREVIEW เพื่อแสดง MDX ในเครื่อง ไม่ส่ง API
8. กด APPLY SELECTION เพื่อบันทึก Query และปิด Designer; Main อ่านค่าอัตโนมัติ

กด CANCEL แล้วไม่เปลี่ยน Query เดิม ขณะพิมพ์ Search ปุ่ม A/S ทำงานเป็นตัวอักษรปกติ

เมื่อ Cache ยังเป็น PROFILE/UNVERIFIED สามารถ REFRESH CATALOGS จาก Main หรือ RELOAD CATALOG จาก Designer ได้ โดยไม่ดึงสถิติ

## 6. สามหน้าต่างระหว่าง Collection

กด START COLLECTION จาก Main หลัง Apply เท่านั้น จึงเริ่มดึงข้อมูล

| Window | Function |
|---|---|
| Main Terminal | Authentication, Query Summary, Start/Stop/Resume |
| Rich Live Monitor | Run ID, Worker/HTTP Status, Heartbeat, Chunk Summary |
| Worker Terminal | หนึ่ง Windows Terminal พร้อม N Tabs ตาม Worker Count |

**schema_version=2:** X = ROWS = MDX Axis1 และ Y = COLUMNS = MDX Axis0; Measures อยู่บน Axis1 เพื่อรักษา CellOrdinal Mapping

Run รุ่นเก่าใช้ Semantics เดิมอย่างแยกเวอร์ชัน ไม่ใช้ Raw XML/Chunk ที่ตีความแกนคนละแบบมารวมกัน

เลือกหลาย Dimensions ใช้ MDX CrossJoin จริง ซึ่งอาจหนักต่อ OIC แนะนำเริ่มทดสอบ 1 Worker ก่อนเพิ่ม Concurrency

## 7. Raw XML / Excel / Stop / Resume

~~~text
output/
  catalog/
    AH.json, FI.json, MR.json, MI.json, MV.json
  query_selection.json
  oic_parallel/
    RUN_ID/
      query_config.json
      job_plan.json
      master_manifest.json
      worker_01/
        state.json
        heartbeat.json
        manifest.json
        chunks/
          CHUNK.request.xml
          CHUNK.response.xml
      worker_02/ ...
      excel/
        selected_query.xlsx
~~~

- Raw XML ถูกบันทึกก่อน Excel
- Excel เป็น Long Format เก็บทุก X/Y Member กับ Measure ตาม CellOrdinal
- STOP ให้ Workers หยุดรับ Chunk ใหม่หลัง Request ปัจจุบัน
- ปิด Monitor ไม่หยุด Workers
- RESUME ใช้ Query Config เดิมและข้าม XML Chunk ที่ Valid แล้ว
- หากบาง Chunk ล้มเหลว Excel INFO แสดง PARTIAL

เปิด Run เดิมหรือ Export ซ้ำจาก PowerShell:

~~~powershell
python oic_parallel_collector.py --query-config "output/oic_parallel/RUN_ID/query_config.json" --launch
python oic_parallel_collector.py --query-config "output/oic_parallel/RUN_ID/query_config.json" --export-only
~~~

## 8. Manual Validation และ Troubleshooting

~~~powershell
python -m compileall -q oic_collector.py oic_query.py oic_parallel_collector.py
python -c "import oic_collector, oic_query, oic_parallel_collector; print('IMPORT OK')"
python oic_collector.py
~~~

| อาการ | แนวทาง |
|---|---|
| Portable Python Isolated Import ไม่พบ | ตรวจ python314._pth และ Project Directory ของ Interpreter ที่ใช้งานจริง |
| SESSION_EXPIRED | Login OIC ด้วยบัญชีที่ได้รับอนุญาต แล้วตั้ง Cookie ใหม่ |
| JWT Expired | กด CHECK SESSION เพื่อเรียก GenToken |
| GetStructure HTTP Error | เปิดจาก Cache แล้ว Refresh ภายหลัง |
| UNVERIFIED | มีชื่อจาก OIC แต่ยังจับคู่ MDX ที่รองรับไม่ได้ |
| UNSUPPORTED | Calculation/Display Mode ยังไม่รองรับ ห้าม Export ตัวเลขผิด |
| HTTP 500/503 | ลด CrossJoin/Chunk Size และเริ่มจาก Worker เดียว |
| Monitor STALE | ตรวจ Worker Tabs/Heartbeat |
| Excel PARTIAL | ตรวจ Worker Manifest และ Raw XML |

**ข้อจำกัด:** Live Metadata และการเปิด Windows Terminal 3 Windows ต้องตรวจด้วย Windows และ Session จริง; Offline Checks ไม่ใช่หลักฐานว่า Extract ครบทั้ง 5 Cube ทุก Combination

ห้าม Commit .env, JWT, Cookie, Headers, Session, Network Dump หรือ Raw XML; โปรแกรมไม่สร้าง Web UI/Database/Queue และไม่ควบคุม Chrome


## All-dimension collection: round-robin paged plan

The Main Collector remains the entry point. REFRESH CATALOG, CHECK VERIFIED
and REFRESH MEMBER use the existing web-only catalog and member inventory.
Use JOB DESIGNER to APPLY a configuration, then JOB PLAN to generate deterministic
round-robin jobs and exact member/year pages locally. No HTTP calls, benchmark or new member discovery are needed
for a complete compatible inventory. A previous full-first plan is preserved:
the paged preparation copies inventory within the same SQLite database.
Previously committed full-first requests do not count as completed paged requests.

Defaults for new jobs: 8 workers, 1 year and 60 members per request, all supported native
measures, 60-second collection timeout and 1-second delay. All HTTP sessions
use curl_cffi. START COLLECTION uses the worker count saved in the plan.

```powershell
python -m pip install -r requirements.txt
python oic_collector.py
# Alternatively, use the shared CLI:
python oic_parallel.py --prepare
python oic_parallel.py
python oic_parallel.py --status
python oic_parallel.py --export-only
# Optional independent CLI plan (UI job edits preserve existing preparation):
python oic_parallel.py --prepare --workers 2 --years-per-request 1 --members-per-request 20 --timeout 60 --delay 1
python oic_parallel.py --workers 2
```

During collection, workers save raw XML and SQLite checkpoints only; they
never open or write Excel. After all workers finish, or after STOP/Ctrl+C
and graceful worker shutdown, the supervisor rebuilds a single consolidated
workbook from all committed raw responses in the current preparation:

`output/oic_all_dim/excel/<preparation>/OIC_DATA_001.xlsx`

Excel contains up to 15 worksheets, one per collected category/year type
(for example AH ปีบัญชี, MV ปีรับประกัน). Each worksheet has the columns
ปี, มุมมอง, รายการ, followed only by the measures in that cube's saved
plan, using original OIC catalog captions and member captions.
Technical MDX names, request IDs and INFO sheets are not exported.
Year totals use ภาพรวม / รวมทั้งหมด. Missing member captions use the
XMLA display caption when available, otherwise ไม่ระบุ; missing field
captions fail the export rather than displaying technical identifiers.
Duplicate field captions are disambiguated by catalog folder or a suffix.
Missing values remain blank and true zero values remain zero.
Only when a sheet exceeds 1,048,575 data rows (plus its header) is the
next workbook created. All other collection behavior is unchanged. Resume retains the same plan and checkpoints; the next
export replaces the consolidated snapshot rather than appending duplicates.
`python oic_parallel.py --export-only` rebuilds it offline after workers stop.
Existing per-request Excel files from older versions are not deleted.
No new job plan, member refresh or HTTP request is needed for this export.
The original oic_parallel.py script is available in Git history at 6c17a7e;
the current CLI delegates to oic_all_dim.py instead of maintaining a second engine.


## Phase 1 — shared automatic authentication

Install dependencies using `python -m pip install -r requirements.txt` and configure
`USER` and `PASSWORD` in the local ignored .env (never commit credentials).
Chrome must be installed. START_OIC_AUTH.bat remains a manual launcher; use
AUTO AUTH in the collector instead of launching the batch while workers run.

The collector uses the existing GenToken endpoint before JWT expiry (60-second
margin), with a shared process lock and atomic .env updates. A confirmed expired
session pauses new requests and lets active HTTP requests drain. The supervisor
runs the existing oic_auth.py once and resumes from existing checkpoints.
The independent auth supervisor retries transient recovery failures automatically.
WAITING_AUTH is reserved for errors requiring user intervention; AUTO AUTH requests
an immediate eligible retry. Network errors and permission errors alone are not
reasons to repeatedly log in.
The UI reads shared credentials during collection; authentication status contains
timestamps and counters, not secrets. STOP/Ctrl+C retain the existing final Excel
export behavior. JOB PLAN remains offline.

Phase 1 does not change worker defaults, request size, scopes, plan IDs, raw XML,
or the clean Thai collection Excel. Phase 2 designer/catalog export is excluded.
Authentication needs verification against the actual OIC session and Windows Chrome.


### Independent authentication recovery

The existing collection supervisor still checks JWT expiry, refreshes via GenToken,
and controls worker claims/HTTP slots. Only when recovery is needed does it launch
`oic_auth_supervisor.py` as a separate Python process. Workers remain paused until
the child exits successfully and shared credentials are validated. The child runs
`oic_auth.py` with the same Python interpreter as the collector (no BAT pause).
Existing standalone `python oic_auth.py` and `START_OIC_AUTH.bat` remain supported;
do not launch them concurrently with an active collection.

- Transient errors retry after 60, 120, 240, then up to 300 seconds between attempts.
  Server Retry-After takes precedence. Explicit account/configuration errors and
  repeated ambiguous login failures require manual intervention (three ambiguous
  failures). A valid GenToken session is reused instead of unnecessarily logging in.
- Each supervised browser attempt has a dedicated local Chrome profile. A failed
  attempt closes its own browser/driver; the last successful browser may remain
  open until the next login. Unrelated Chrome windows are not terminated.
- `AUTH_VALIDATING`, `RELOGIN_RUNNING`, `AUTH_RETRY_WAIT` and `WAITING_AUTH` describe
  recovery; AUTO AUTH requests retry in the waiting states, without spawning a
  second login. STOP cancels recovery and preserves the normal collection shutdown.
- `output/oic_all_dim/auth_status.json` shows current status, retry time, attempt
  counts and last failure. `output/oic_all_dim/auth_recovery.log` records dated,
  rotating, credential-free diagnostic events. Supervised profiles are runtime
  data under `output/oic_all_dim/auth_profiles`; do not commit or share them.

Upgrade only after stopping the old collector and its workers. Keep the existing
`output/oic_all_dim/oic.db`, raw XML, catalog, job plan and `.env`. Open
`python oic_collector.py` and choose START COLLECT to continue the ready existing
plan; use RESUME for a previous selected-query batch. Do not regenerate the job
plan solely for this authentication update. No new database schema or dependency
is required.

Live OIC/Selenium behavior, browser cleanup on Windows, stop/resume, and unattended
recovery still require runtime verification. The supervisor does not guarantee
recovery from invalid credentials, locked accounts, or persistent server rejection.

## Phase 2 — JOB DESIGNER, job queue and catalog export

Start with `python oic_collector.py` (or the existing launcher). Stop previous
collectors and their workers before upgrading. Keep the existing database,
catalog, member inventory, raw XML, and .env; do not reset output.

1. Open **JOB DESIGNER**. Defaults for a new J are W8 / Y1 / X60 / timeout 60s /
   delay 1s. Choose all executable measures and all available cubes by default.
   The FY/UY/AY matrix supports whole-category, whole-year and individual cube
   selection. N/A means the cube is known unavailable; CATALOG REQUIRED means
   the local catalog is missing or not ready. RESET restores defaults; CANCEL
   discards edits. APPLY validates settings and saves a numbered J to PENDING JOBS.
2. Use EDIT, REMOVE, UP and DOWN to manage pending entries. Duplicate
   configurations are rejected; overlapping independent jobs require a second
   APPLY to confirm. Removing a job removes only its list entry, never collected
   data. Job configurations are stored atomically in `output/applied_jobs.json`;
   custom Q configurations retain their existing storage.
3. **JOB PLAN** prepares pending Js in order using local GETSTRUCTURE fields
   and saved member inventories. No GenToken, login, XMLA, or member discovery
   is performed. Only selected cubes are planned. Compatible complete inventory
   may be reused from multiple preparations, with one snapshot per cube. A job
   requiring a catalog or incomplete inventory stays pending. Refresh those local inputs with
   the existing catalog/member workflow when needed.
4. The APPLIED list contains ready Q and J entries. **RUN QUERIES** runs Q
   entries with the existing custom query engine. **START COLLECTION** runs
   ready Js sequentially, using each saved preparation and its own settings;
   no overlapping collection processes are created. STOP prevents the next
   job from starting. RESUME dispatches the selected Q or J to its original
   engine and saved plan. A partially failed J stops the collection queue.
   A completed J is exported again locally when selected for collection, so a
   stale SAVED status never bypasses the latest committed XML. No HTTP is needed
   for a completed plan.
5. On the first launch, a single compatible existing READY legacy preparation
   is adopted as J001 without regenerating any requests. If multiple legacy
   plans exist, choose the intended preparation in JOB DESIGNER and select
   ADOPT PLAN. An unreferenced compatible managed READY plan can also be restored
   with its original J ID; conflicting IDs are rejected. CLI can also select a preparation explicitly. Use
   `python oic_all_dim.py --status --prep-id <id>` to inspect it and
   `python oic_all_dim.py --prep-id <id>` to resume. CLI execution/export
   requires an explicit ID when more than one compatible READY plan exists.
6. To change W/X/Y/timeout/delay for an existing J, STOP and let workers and
   Excel export finish. Select J and EDIT J, APPLY, then JOB PLAN. The same
   preparation is retained. Worker count changes update round-robin assignment;
   X/Y changes replace only uncollected pages in an atomic SQLite transaction.
   COMMITTED and EMPTY rows, existing observations, and raw XML remain intact.
   Requests with a saved response or recovery-extended timeout are retained for the existing replay/retry mechanism.
   Coverage is checked per dimension job and active scopes must partition the
   original member/year/measure axes without overlap or missing coordinates.
   JOB PLAN also restores eligible transient failures using the existing retry
   policy. To recover a failed J without changing settings, EDIT J, APPLY, then
   JOB PLAN. An unsplittable RESPONSE_TIMEOUT below 120s can be requeued at 120s;
   a previously extended failed request can be retried when a higher timeout
   is explicitly selected (special recovery capped at 600s). Access, invalid
   query and source-version errors are not blindly retried. A different cube
   scope for a READY plan requires a separate J.
   If JOB PLAN is interrupted, the preparation reference and generated pages are
   retained. Run JOB PLAN again with the same settings. A changed configuration
   can replace an interrupted PREPARING plan only if it has no extraction history
   or saved responses; the old plan is retained as STALE.
7. **EXPORT CATALOG** is independent of the collection Excel. It reads local
   catalogs and compatible SQLite inventory without login or network calls.
   It writes `output/catalog/OIC_CATALOG.xlsx` (01 สรุปภาพรวม, 02 มุมมอง
   (Dimensions), 03 ข้อมูล (Measures), 04 สมาชิก (Members)).
   Includes unsupported, unverified, mapped and verified fields, Thai captions,
   parent captions, inventory counts, status colors, freeze panes and filters.
   Missing metadata is left blank or UNKNOWN; technical identifiers are not
   exported. Effective verification status is used instead of promoting a field
   from an older reported status. Unknown upstream support is distinguished from
   collector eligibility; unmapped member captions are reported. A failed or
   stopped save retains the previous workbook. If a sheet would exceed the Excel
   row limit, export fails explicitly rather than dropping rows.

The existing authentication supervisor, JWT renewal, curl_cffi transport,
member discovery, Round Robin and request split/retry engine remain in use.
Collection Excel is still generated by the supervisor after a job finishes
or is stopped, not during normal worker execution. No database schema change
or new Python dependency is required. Runtime verification on Windows with a
real saved preparation and OIC session is still necessary.
