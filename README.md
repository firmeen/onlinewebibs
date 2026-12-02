# OIC XMLA Collector

โปรแกรมเก็บข้อมูลสถิติประกันภัยจาก OIC Dashboard ครอบคลุมทุกหมวดและประเภทปีที่รองรับ พร้อม AUTO AUTH, Daily Schedule, Checkpoint Recovery และ Export Excel อัตโนมัติ

**เริ่มใช้งาน:** SETUP ครั้งแรก → START ALL → เลือกเริ่มงานหรือ Resume

หลังจากมีงานที่บันทึกไว้แล้ว ระบบสามารถเปิดและ Resume อัตโนมัติหลัง Windows Login

---

## PART 1 — INSTALLATION

### 1.1 SETUP (ครั้งแรก)

ดับเบิลคลิก **`SETUP.cmd`** ไม่ต้อง Run as Administrator โดยเครื่องต้องมี Python ที่รองรับและไฟล์โปรแกรมอยู่แล้ว

SETUP จะตรวจสอบ Python Environment, Google Chrome, Windows Terminal (`wt`), User PATH, Python Dependencies และ `.env` พร้อมติดตั้งส่วนประกอบที่จำเป็นหากยังขาด

เมื่อ Notepad เปิดขึ้น ให้กำหนดบัญชี OIC:

```dotenv
USER=your_username
PASSWORD=your_password
OIC_OUTPUT_DIR=output
```

กด Ctrl+S ปิด Notepad และกลับไปดำเนินการจนแสดง **SETUP COMPLETED SUCCESSFULLY**

SETUP จะสร้าง Shortcut สำหรับเปิดโปรแกรมหลัง Windows Login ให้ด้วย ไม่ต้องตั้งค่า Startup เอง

สามารถรัน SETUP ซ้ำได้ ระบบใช้ส่วนประกอบเดิมเมื่อพบและรักษา `.env` กับข้อมูล Collection เดิม แต่ยังตรวจสอบ/ติดตั้ง Dependencies อีกครั้ง จึงควรหยุดงานก่อนรัน SETUP ซ้ำ

**ห้ามเผยแพร่หรืออัปโหลดไฟล์ `.env` ขึ้น GitHub**

### 1.2 เลือก Launcher

| ไฟล์ | หน้าที่ |
| --- | --- |
| `START_ALL.bat` | เก็บข้อมูลทั้งหมดอัตโนมัติ (แนะนำ) |
| `START_OIC.bat` | เปิด Main Collector เพื่อเลือกและจัดการ Job เอง |
| `START_AUTO_AUTH.bat` | เปิด AUTO AUTH แยก |

สร้าง Desktop Shortcut ได้โดยคลิกขวาที่ไฟล์ → Show more options → Send to → Desktop (create shortcut)

---

## PART 2 — AUTOMATIC COLLECTION

### 2.1 เริ่มใช้งาน START ALL

ดับเบิลคลิก **`START_ALL.bat`**

```text
[1] RESUME LATEST COLLECTION
[2] START NEW COLLECTION
[0] EXIT
```

| Option | การทำงาน |
| --- | --- |
| 1 — RESUME LATEST COLLECTION | ทำงานต่อจากงานที่บันทึกไว้ |
| 2 — START NEW COLLECTION | เริ่มเก็บข้อมูลชุดใหม่ |
| 0 — EXIT | ออกจาก Launcher |

- **ครั้งแรก:** เลือก 2 เพื่อเริ่มงานใหม่
- **ครั้งถัดไป:** หากแสดง `Select option [1]:` กด Enter ได้เลย ไม่ต้องพิมพ์เลข 1
- **ข้ามเมนู:** รัน `START_ALL.bat --resume` เพื่อเลือก Resume อัตโนมัติ

### 2.2 ระบบจัดการอะไรให้บ้าง

```text
START ALL
    ↓
AUTO AUTH
    ↓
Catalog → Verify Fields → Members → Job Plan
    ↓
Collection / Workers / Live Monitor
    ↓
STOP → Save Checkpoint → Export Excel
```

ระบบใช้ Catalog, Verification, Member Inventory และ Job Plan ที่บันทึกไว้ หากยังไม่พร้อมจะเรียกขั้นตอนเตรียมข้อมูลที่จำเป็นตาม Workflow เดิม

ไม่ต้องกด REFRESH ALL, + JOB หรือ JOB PLAN เองเมื่อใช้ START ALL ปกติ หากพบข้อมูลไม่เข้ากันหรือมีข้อผิดพลาดจริง ให้ตรวจสอบสถานะใน Main Collector

---

## PART 3 — DAILY AUTOMATION & RECOVERY

### 3.1 Daily Schedule

เวลาเริ่มต้นของระบบเป็นเวลาไทย (UTC+7) ทุกวัน

![Daily Operation — AUTO AUTH 08:20, Collection 08:30–17:30, STOP and Export Excel](docs/images/04-daily-schedule.png)

| เวลา | การทำงาน |
| --- | --- |
| 08:20 | AUTO AUTH เริ่มเข้าสู่ระบบและเตรียม Cookie / JWT |
| 08:30 | START / RESUME เมื่อ Authentication พร้อม |
| 17:30 | Scheduled STOP ผ่านกระบวนการ STOP เดิม แล้ว Export Excel |
| นอกเวลา | WAITING SCHEDULE รอวันถัดไป |

AUTO AUTH มีรอบเข้าสู่ระบบทุก 20 นาทีในช่วงเวลาที่กำหนด โดยยังใช้ Retry และ Authentication Recovery เดิม

เวลา 17:30 เป็นเวลาเริ่มหยุดงาน ไม่ใช่เวลาที่ Export ต้องเสร็จทันที งานที่กำลังประมวลผลอาจต้องใช้เวลาเพื่อหยุดและบันทึกผลอย่างปลอดภัย

### 3.2 Windows Startup

SETUP สร้าง `OIC Auto Resume.lnk` ให้ใน Startup Folder ของผู้ใช้ปัจจุบัน

ตรวจสอบได้โดยกด Win+R → พิมพ์ `shell:startup`

```text
Startup/
└── OIC Auto Resume.lnk
    → START_ALL.bat --resume
```

เมื่อเข้าสู่ Windows ระบบจะเรียก Resume โดยไม่แสดงเมนู หากยังไม่มีงานเดิมจะไม่สร้าง Collection ใหม่เอง

ไม่จำเป็นต้องเปิดโปรแกรมใหม่ทุกวันหาก Main Collector ยังเปิดอยู่ แต่เครื่องต้องเปิดและไม่อยู่ใน Sleep/Hibernate เมื่อถึงเวลาทำงาน

หากไม่ต้องการให้เปิดหลัง Login ให้ลบเฉพาะ Shortcut นี้ออกจาก Startup Folder (ไม่ลบ BAT หรือข้อมูล Collection) การรัน SETUP ซ้ำจะสร้าง Shortcut ให้อีกครั้ง

### 3.3 เงื่อนไขการทำงานอัตโนมัติ

| สถานการณ์ | การทำงานของระบบ |
| --- | --- |
| เปิดก่อนเวลา 08:20 | รอช่วง Authentication และ Collection |
| เปิดระหว่างเวลาทำงาน | เริ่มหรือ Resume เมื่อ Auth พร้อม |
| Auth ยังไม่พร้อม | WAITING AUTH ไม่เริ่ม Collection ก่อนเวลาและก่อนตรวจสอบ Credentials |
| AUTO AUTH ถูกปิด | Main Collector มี Watchdog สำหรับเปิดกลับมา |
| ถึงเวลา STOP | หยุดส่ง Request ใหม่ใน Extraction ผ่าน Stop Guard และใช้ STOP Workflow เดิม |
| วันถัดไป Main Collector ยังเปิดอยู่ | Resume งานเดิมตาม Schedule เมื่อ Auth พร้อม |
| กด STOP เอง | ยกเลิก Auto Resume ตามเวลาใน Session ปัจจุบัน |
| งานเสร็จสมบูรณ์ | ไม่เริ่ม Collection ชุดใหม่เอง |

### 3.4 Recovery เมื่อโปรแกรมหรือเครื่องหยุด

| สถานการณ์ | การทำงานเมื่อ Resume |
| --- | --- |
| Scheduled STOP ระหว่าง Catalog / Verification / Members | กลับเข้าสู่ขั้นตอนที่ยังไม่พร้อม |
| Shutdown ระหว่าง Preparation | ใช้ START ALL Selection ที่บันทึกไว้และข้อมูลเตรียมงานเดิม หากมี |
| Shutdown ระหว่าง Job Plan | ใช้ Job / Preparation ที่บันทึกไว้ |
| Shutdown ระหว่าง Collection | กู้คืน Request ที่ค้างและข้าม Request ที่ Commit สำเร็จแล้ว |
| Shutdown ระหว่าง Export | สามารถสร้าง Export ใหม่จากข้อมูลที่บันทึกไว้ |
| Windows Login หลังเครื่องดับ | Startup เรียก Resume งานเดิม |
| ไม่พบงานเดิม | แจ้งว่าไม่มีงานให้ Resume ไม่เริ่มงานใหม่เอง |
| มี Collection หรือ Preparation อื่นทำงานอยู่ | Launcher ตรวจสอบ Active Run และ Lock ก่อนเปิดงาน |

Recovery ใช้ Checkpoint เดิม ไม่รับประกันว่าจะกลับมาตรง Request หรือ Field ที่กำลังทำงานในจังหวะที่เครื่องดับ ข้อมูลที่ยังไม่ได้บันทึกอาจต้องประมวลผลใหม่

> หมายเหตุ: Scheduled STOP และ Recovery ระหว่าง Preparation เป็นความสามารถที่มีในโค้ดแล้ว แต่ยังไม่ได้ยืนยันการทำงานข้ามวันและ Windows Shutdown แบบ End-to-End ทุกกรณี

### 3.5 ปรับเวลาทำงาน (ไม่จำเป็น)

หากต้องการเปลี่ยนเวลา ให้เพิ่มหรือแก้ค่าต่อไปนี้ใน `.env` ค่าเริ่มต้นใช้ได้แม้ไฟล์เดิมยังไม่มีรายการเหล่านี้

```dotenv
OIC_SCHEDULE_ENABLED=true
OIC_AUTH_START_TIME=08:20
OIC_COLLECTION_START_TIME=08:30
OIC_STOP_TIME=17:30
```

ใช้รูปแบบ HH:MM โดยเวลา Auth ต้องไม่เกินเวลา Collection และเวลา Collection ต้องก่อนเวลา STOP

ตั้ง `OIC_SCHEDULE_ENABLED=false` หากต้องการปิดการจำกัดเวลาและ Daily Schedule โดยไม่ยกเลิก Startup Shortcut

หลังแก้ไข ให้ STOP และรอ Export เสร็จ จากนั้นปิดและเปิดโปรแกรม OIC ทุกหน้าต่างใหม่เพื่อให้ใช้ค่าเดียวกัน

---

## PART 4 — MANUAL COLLECTION (ADVANCED)

สำหรับผู้ที่ต้องการเลือกหมวดหรือกำหนด Job เอง ให้เปิด **`START_OIC.bat`** และรอ AUTO AUTH พร้อม

### 4.1 เตรียมข้อมูลพื้นฐาน

กด **SETTINGS**

![SETTINGS](docs/images/01-settings.png)

กด **REFRESH ALL** เพื่อดำเนินการ REFRESH CATALOG → VERIFY FIELDS → REFRESH MEMBERS

ไม่ต้องทำซ้ำทุกครั้งหากข้อมูลเดิมยังพร้อมใช้งาน

### 4.2 สร้าง Job

1. กด **+ JOB**

   ![ADD JOB](docs/images/02-add-job.png)

2. เลือกหมวดประกันภัยและประเภทปี หรือกด SELECT ALL
3. กำหนด Request Configuration

| Configuration | Recommended |
| --- | ---: |
| Workers | 4 |
| Years per Request | 1 |
| Members per Request | 20 |
| Timeout (s) | 60 |
| Delay (s) | 1 |

4. กด APPLY → JOB PLAN
5. เมื่อสถานะ READY ให้กด START COLLECTION

### 4.3 Resume และปรับ Configuration

| ต้องการ | วิธีดำเนินการ |
| --- | --- |
| ทำ Job เดิมต่อ | เลือก Job → RESUME |
| ปรับ Configuration | STOP → รอ Export → EDIT Job เดิม → APPLY → JOB PLAN → RESUME |

ไม่ต้องสร้าง Job ใหม่หากต้องการเก็บข้อมูลต่อจากเดิม ระบบ Daily Auto Resume ใช้สำหรับ START ALL ส่วนการจัดการ Job ผ่าน START OIC ให้ควบคุมเอง โดย Collection Engine ยังใช้ Schedule Guard เมื่อเปิด Schedule

---

## PART 5 — OUTPUT & SYSTEM CONTROL

### 5.1 AUTO AUTH

เปิดพร้อม START ALL หรือ START OIC โดยอัตโนมัติ และสามารถเปิดแยกผ่าน START AUTO AUTH ได้ ระบบจัดการ Cookie, Bearer JWT และอัปเดต `.env` ผ่าน Authentication เดิม

หากปิดเฉพาะ AUTO AUTH ขณะ Main Collector เปิดอยู่ Watchdog จะพยายามเปิดกลับมา

### 5.2 หยุดหรือปิดระบบ

- **หยุดงาน:** กด STOP ใน Main Collector รอ Workers หยุดและ Export เสร็จ
- **ปิดทุกหน้าต่าง:** STOP → รอ Export → ปิด Main Collector → ปิด AUTO AUTH

AUTO AUTH เป็นโปรแกรมแยก จึงไม่ปิดตัวเองตาม Main Collector เมื่อปิด Main Collector แล้ว Watchdog จะหยุดทำงาน

### 5.3 เปิดดูผลลัพธ์

กด **OUTPUT** ใน Main Collector

![OUTPUT](docs/images/03-output.png)

ไฟล์ Excel อยู่ภายใน

```text
output/oic_all_dim/excel/
```

ระบบ Export จาก SQLite ด้วย XlsxWriter และอ่าน Raw XML เฉพาะกรณีที่จำเป็น

### 5.4 Export Excel ด้วยตนเอง

ต้องหยุด Collection ก่อน

```powershell
.\.venv\Scripts\python.exe oic_all_dim.py --export-only
```

หากไม่ได้ใช้ Virtual Environment:

```powershell
python oic_all_dim.py --export-only
```

---

## QUICK REFERENCE

| ต้องการ | วิธีดำเนินการ |
| --- | --- |
| ติดตั้งครั้งแรก | SETUP.cmd |
| เริ่มเก็บข้อมูลชุดใหม่ | START ALL → 2 |
| ทำงานเดิมต่อ | START ALL → Enter เมื่อ Default เป็น [1] |
| Resume โดยข้ามเมนู | `START_ALL.bat --resume` |
| เปิดอัตโนมัติหลัง Login | OIC Auto Resume (SETUP สร้างให้) |
| จัดการ Job เอง | START OIC |
| หยุดเก็บข้อมูล | STOP |
| เปิดดูผลลัพธ์ | OUTPUT |

## IMPORTANT NOTES

- ใช้บัญชี OIC ที่ได้รับอนุญาตเท่านั้น
- ไม่ต้อง SETUP หรือ REFRESH ALL ทุกครั้ง
- ห้ามลบฐานข้อมูลและโฟลเดอร์ `output` เดิม รวมถึงไฟล์ Selection ของ START ALL
- รอ Workers หยุดและ Export เสร็จก่อนปิดโปรแกรมตามปกติ
- ห้ามเผยแพร่ข้อมูลบัญชีและไฟล์ `.env`

---

Windows Terminal Installation Reference: [firmeen/portable](https://github.com/firmeen/portable)
