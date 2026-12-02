# OIC XMLA Collector

โปรแกรมสำหรับเก็บข้อมูลสถิติประกันภัยจาก OIC Dashboard ครอบคลุมทุกหมวดประกันภัย ทุกประเภทปี และรายการข้อมูลที่ระบบรองรับ พร้อมส่งออกผลลัพธ์เป็น Excel (.xlsx) โดยอัตโนมัติ

รองรับการทำงานต่อจากจุดเดิม (Resume Collection) และระบบเข้าสู่ระบบอัตโนมัติ (AUTO AUTH) สำหรับการเก็บข้อมูลต่อเนื่องระยะยาว

> ผู้ใช้งานต้องมีบัญชีและสิทธิ์เข้าใช้งาน OIC Dashboard ที่ได้รับอนุญาต

---

# PART 1 — SETUP

การติดตั้งและเตรียมโปรแกรมครั้งแรก ทำเพียงครั้งเดียวต่อเครื่อง

## 1.1 ติดตั้งโปรแกรม

1. ติดตั้ง [Python 3](https://www.python.org/downloads/windows/) โดยเลือก Add Python to PATH ระหว่างติดตั้ง
2. ติดตั้ง [Google Chrome](https://www.google.com/chrome/)
3. ดาวน์โหลด Repository จาก GitHub ผ่าน Code → Download ZIP
4. แตกไฟล์ลงในโฟลเดอร์ที่ต้องการ
5. เปิดโฟลเดอร์โปรแกรม พิมพ์ `powershell` ในแถบที่อยู่ของ File Explorer แล้วกด Enter
6. ติดตั้ง Dependencies ด้วยคำสั่ง

```powershell
python -m pip install -r requirements.txt
```

## 1.2 ตั้งค่าบัญชี OIC

สร้างไฟล์ `.env` ภายในโฟลเดอร์โปรแกรม โดยใช้คำสั่ง

```powershell
Copy-Item .env.example .env
notepad .env
```

กำหนดข้อมูลบัญชีดังนี้

```dotenv
USER=your_username
PASSWORD=your_password
OIC_OUTPUT_DIR=output
```

บันทึกไฟล์ด้วย Ctrl+S

หากมีไฟล์ `.env` อยู่แล้ว ให้เปิดแก้ไขไฟล์เดิมโดยไม่ต้องสร้างใหม่

ระบบ AUTO AUTH จะจัดการ Cookie และ Bearer JWT ให้อัตโนมัติ ไม่จำเป็นต้องคัดลอกข้อมูลจาก Developer Tools ด้วยตนเอง

**ห้ามเผยแพร่หรืออัปโหลดไฟล์ `.env` ขึ้น GitHub**

## 1.3 สร้าง Shortcut บน Desktop

ภายในโฟลเดอร์โปรแกรมจะมีไฟล์สำหรับเปิดใช้งานดังนี้

| ไฟล์ | หน้าที่ |
|---|---|
| `START_OIC.bat` | เปิดโปรแกรมหลักสำหรับจัดการและเก็บข้อมูล |
| `START_AUTO_AUTH.bat` | เปิดระบบ Authentication และ Watchdog แยกต่างหาก |

วิธีสร้าง Shortcut

1. คลิกขวาที่ไฟล์ `START_OIC.bat`
2. เลือก Show more options
3. เลือก Send to → Desktop (create shortcut)
4. ทำซ้ำกับไฟล์ `START_AUTO_AUTH.bat`

สามารถเปลี่ยนชื่อ Shortcut บน Desktop เป็น

- START OIC
- START AUTO AUTH

> ให้สร้าง Shortcut เท่านั้น ไม่ต้องย้ายไฟล์ `.bat` จริงออกจากโฟลเดอร์โปรแกรม

## 1.4 เตรียม Catalog และ Member Inventory

1. ดับเบิลคลิก **START OIC** บน Desktop
2. รอระบบ AUTO AUTH เข้าสู่ระบบสำเร็จ
3. กด **SETTINGS**

   ![ตำแหน่งปุ่ม SETTINGS มุมขวาบนของ Main Collector](docs/images/01-settings.png)

4. กด **REFRESH ALL**
5. รอจนการเตรียมข้อมูลเสร็จสมบูรณ์

REFRESH ALL จะดำเนินการตามลำดับโดยอัตโนมัติ

| ขั้นตอน | การทำงาน |
|---|---|
| REFRESH CATALOG | โหลดรายการข้อมูลและมุมมอง |
| VERIFY FIELDS | ตรวจสอบรายการข้อมูลที่สามารถใช้งานได้ |
| REFRESH MEMBERS | เตรียมรายการสมาชิกของแต่ละมุมมอง |

ไม่ต้องกดทั้งสามปุ่มแยกกัน

## 1.5 สร้าง Job สำหรับเก็บข้อมูลทั้งหมด

1. กด **+ JOB** ในส่วน JOB MANAGEMENT

   ![ตำแหน่งปุ่ม + JOB ใน JOB MANAGEMENT](docs/images/02-add-job.png)

2. กด **SELECT ALL** เพื่อเลือกทุกหมวดประกันภัยและทุกประเภทปีที่รองรับ
3. กำหนด Request Configuration

ค่าที่แนะนำสำหรับเริ่มต้น

| Configuration | Value |
|---|---:|
| Workers | 4 |
| Years per Request | 1 |
| Members per Request | 20 |
| Timeout (s) | 60 |
| Delay (s) | 1 |

4. กด **APPLY**
5. กลับมาที่หน้าหลัก
6. กด **JOB PLAN**
7. รอจน Job ย้ายจาก PENDING JOBS ไปอยู่ใน APPLIED และแสดงสถานะ READY

เมื่อดำเนินการครบแล้ว ถือว่าการ SETUP เสร็จสมบูรณ์

> หากเครื่องมี Catalog, Verified Fields, Member Inventory และ Job ที่พร้อมใช้งานอยู่แล้ว สามารถข้ามขั้นตอนการเตรียมข้อมูลและสร้าง Job ได้

---

# PART 2 — DAILY OPERATION

การใช้งานประจำหลังจาก SETUP เสร็จสมบูรณ์

## 2.1 เริ่มเก็บข้อมูลจาก Job ที่เตรียมไว้

1. ดับเบิลคลิก **START OIC** บน Desktop
2. ตรวจสอบว่า AUTO AUTH ทำงานตามปกติ
3. กด **START COLLECTION**

โปรแกรมจะเริ่มเก็บข้อมูลจาก Job ที่อยู่ใน APPLIED ตามลำดับ โดยใช้ Execution Plan และ Checkpoint ที่บันทึกไว้

ระหว่างเก็บข้อมูล ระบบจะเปิดหน้าต่างสำหรับแสดงสถานะการทำงานของ Collection และ Workers โดยอัตโนมัติ

## 2.2 เก็บข้อมูลต่อจากครั้งก่อน (RESUME)

กรณีเคยหยุดการเก็บข้อมูล หรือปิดโปรแกรมไปแล้วและต้องการทำงานต่อ

1. ดับเบิลคลิก **START OIC**
2. เลือก Job เดิมในรายการ APPLIED
3. กด **RESUME**

ระบบจะเก็บข้อมูลต่อจาก Checkpoint เดิม โดยไม่เก็บข้อมูลที่บันทึกสำเร็จแล้วซ้ำทั้งหมด

ไม่ต้องดำเนินการต่อไปนี้ใหม่

- REFRESH CATALOG
- VERIFY FIELDS
- REFRESH MEMBERS
- REFRESH ALL
- สร้าง Job ใหม่
- JOB PLAN

## 2.3 เริ่มเก็บข้อมูลใหม่ทั้งหมด (NEW COLLECTION)

กรณีต้องการเก็บข้อมูลชุดใหม่ตั้งแต่ต้น โดยไม่ใช้ Checkpoint ของงานก่อนหน้า

1. หากมี Collection กำลังทำงาน ให้กด **STOP**
2. รอจน Workers หยุดและ Export Excel เสร็จสมบูรณ์
3. เตรียม Execution Plan ใหม่โดยใช้ Catalog, Verified Fields และ Member Inventory เดิม
4. เริ่มเก็บข้อมูลด้วย **START COLLECTION**

**ข้อจำกัดของเวอร์ชันปัจจุบัน:** การสร้าง Collection ใหม่ด้วย Configuration เดิมยังไม่รองรับโดยตรงผ่านปุ่ม START COLLECTION เนื่องจากระบบจะใช้ Checkpoint เดิม และไม่อนุญาตให้สร้าง Job ที่มี Configuration ซ้ำกัน

ห้ามลบฐานข้อมูลหรือโฟลเดอร์ output เพื่อบังคับเริ่มเก็บข้อมูลใหม่ เพราะจะทำให้ข้อมูลและ Checkpoint เดิมสูญหาย

## 2.4 ระบบ Authentication อัตโนมัติ

เมื่อเปิด START OIC โปรแกรมจะเปิดหน้าต่าง OIC AUTO AUTH โดยอัตโนมัติ

ระบบจะดำเนินการดังนี้

- เข้าสู่ระบบ OIC ผ่าน Google Chrome
- จัดการ Cookie และ Bearer JWT
- เข้าสู่ระบบใหม่ตามรอบเวลา 20 นาที
- อัปเดตข้อมูล Authentication ใน `.env`
- Synchronize ข้อมูล Authentication กับ Main Collector
- เปิด AUTO AUTH ใหม่หาก Process หยุดทำงาน ขณะที่ Main Collector ยังเปิดอยู่

ไม่จำเป็นต้องกด AUTO AUTH ด้วยตนเองระหว่างการทำงานปกติ

หากต้องการให้ระบบ Authentication ทำงานโดยไม่เปิด Main Collector ให้ดับเบิลคลิก **START AUTO AUTH** บน Desktop และเปิดหน้าต่าง Watchdog ไว้

## 2.5 หยุดเก็บข้อมูล

1. กด **STOP** ใน Main Collector
2. รอให้ Request ที่กำลังทำงานเสร็จสิ้น
3. รอให้ Workers หยุดทั้งหมด
4. รอจน Export Excel เสร็จสมบูรณ์

จากนั้นจึงสามารถปิดโปรแกรมได้

ข้อมูลที่เก็บสำเร็จและ Checkpoint จะยังคงอยู่สำหรับการ RESUME ครั้งถัดไป

## 2.6 เปิดดูผลลัพธ์

กด **OUTPUT** ใน Main Collector เพื่อเปิดโฟลเดอร์ผลลัพธ์

![ตำแหน่งปุ่ม OUTPUT มุมขวาบนของ Main Collector](docs/images/03-output.png)

ไฟล์ Excel จากการเก็บข้อมูลทั้งหมดจะอยู่ภายใน

```text
output/oic_all_dim/excel/
```

ระบบจะสร้าง Excel เมื่อ Collection เสร็จสมบูรณ์ หรือเมื่อหยุดงานอย่างถูกต้อง

ระหว่าง Collection ระบบจะบันทึก Raw XML และ Checkpoint ลงในฐานข้อมูล SQLite โดยยังไม่สร้าง Excel ทุก Request

## 2.7 อัปเดตข้อมูลพื้นฐาน

หากต้องการอัปเดตรายการข้อมูลหรือ Member Inventory จาก OIC ให้หยุด Collection ก่อน แล้วเลือกปุ่มตามข้อมูลที่ต้องการอัปเดต

| ปุ่ม | การทำงาน |
|---|---|
| REFRESH ALL | อัปเดตข้อมูลพื้นฐานทั้งหมด |
| REFRESH CATALOG | อัปเดต Catalog เท่านั้น |
| VERIFY FIELDS | ตรวจสอบ Fields |
| REFRESH MEMBERS | อัปเดต Member Inventory |
| EXPORT CATALOG | ส่งออกรายการ Catalog เป็น Excel |

REFRESH ALL ไม่ใช่ขั้นตอนที่ต้องดำเนินการทุกวัน ให้ใช้เฉพาะตอน SETUP ครั้งแรก หรือเมื่อต้องการอัปเดตข้อมูลพื้นฐานเท่านั้น

---

# QUICK REFERENCE

| สิ่งที่ต้องการทำ | วิธีดำเนินการ |
|---|---|
| เปิดโปรแกรม | START OIC |
| เตรียมข้อมูลพื้นฐานครั้งแรก | SETTINGS → REFRESH ALL |
| สร้าง Job เก็บข้อมูลทั้งหมด | + JOB → SELECT ALL → APPLY → JOB PLAN |
| เริ่มเก็บข้อมูลจาก Job ที่พร้อม | START COLLECTION |
| เก็บข้อมูลต่อจากครั้งก่อน | เลือก Job → RESUME |
| หยุดเก็บข้อมูล | STOP |
| เปิดดูผลลัพธ์ | OUTPUT |
| เปิด Authentication แยก | START AUTO AUTH |
| อัปเดตข้อมูลพื้นฐาน | SETTINGS → REFRESH ALL |

**ข้อควรระวัง**

- ไม่ต้อง SETUP ใหม่ทุกครั้งที่เปิดโปรแกรม
- ไม่ต้อง REFRESH ALL ทุกครั้งที่เก็บข้อมูล
- ไม่ต้องสร้าง Job ใหม่เมื่อต้องการ RESUME
- ไม่ต้องเปิด START AUTO AUTH เพิ่ม หาก Main Collector ดูแล AUTO AUTH อยู่แล้ว
- ห้ามลบโฟลเดอร์ output หรือฐานข้อมูลเดิม
- ควร STOP และรอ Export Excel เสร็จก่อนปิดโปรแกรม
- ห้ามเผยแพร่ Username, Password, Cookie และ Bearer JWT
