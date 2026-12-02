# OIC XMLA Collector

โปรแกรมสำหรับเก็บข้อมูลสถิติประกันภัยจาก OIC Dashboard ครอบคลุมทุกหมวดประกันภัยและประเภทปีที่รองรับ พร้อมระบบ AUTO AUTH, Resume Collection และ Export Excel อัตโนมัติ

---

# PART 1 — SETUP

## 1.1 ติดตั้งโปรแกรม

ดับเบิลคลิก **`SETUP.cmd`**

ระบบจะดำเนินการโดยอัตโนมัติ

- ตรวจสอบ Python
- ติดตั้ง Google Chrome หากยังไม่มี
- ติดตั้ง Windows Terminal (`wt`) หากยังไม่มี
- ตั้งค่า Permanent User PATH
- ติดตั้ง Python Dependencies
- เตรียมไฟล์ `.env`

ไม่จำเป็นต้อง Run as Administrator

## 1.2 ตั้งค่าบัญชี OIC

ระบบ SETUP จะเปิดไฟล์ `.env` ผ่าน Notepad โดยอัตโนมัติ

กำหนดข้อมูลบัญชีดังนี้

```dotenv
USER=your_username
PASSWORD=your_password
OIC_OUTPUT_DIR=output
```

บันทึกด้วย Ctrl+S ปิด Notepad และกลับไปดำเนินการ SETUP ต่อจนเสร็จสมบูรณ์

**ห้ามเผยแพร่หรืออัปโหลดไฟล์ `.env` ขึ้น GitHub**

## 1.3 สร้าง Shortcut บน Desktop


| ไฟล์              | หน้าที่                                       |
| --------------------- | ---------------------------------------------------- |
| `START_ALL.bat`       | เก็บข้อมูลทั้งหมดอัตโนมัติ |
| `START_OIC.bat`       | เปิดโปรแกรมหลัก                       |
| `START_AUTO_AUTH.bat` | เปิด Authentication แยก                       |

คลิกขวาที่ไฟล์ → Show more options → Send to → Desktop (create shortcut)

---

# PART 2 — START ALL

ดับเบิลคลิก **START ALL**

```text
[1] RESUME LATEST COLLECTION
[2] START NEW COLLECTION
[0] EXIT
```


| Option                   | การทำงาน                                       |
| ------------------------ | ------------------------------------------------------ |
| RESUME LATEST COLLECTION | เก็บข้อมูลต่อจากครั้งล่าสุด |
| START NEW COLLECTION     | เริ่มเก็บข้อมูลชุดใหม่           |
| EXIT                     | ออกจากโปรแกรม                             |

ระบบจะเปิด Main Collector, AUTO AUTH, Live Monitor และ Worker Terminals โดยอัตโนมัติ

---

# PART 3 — MAIN COLLECTOR

## 3.1 เตรียมข้อมูลพื้นฐาน

1. เปิด **START OIC**
2. รอ AUTO AUTH เข้าสู่ระบบสำเร็จ
3. กด **SETTINGS**

   ![SETTINGS](docs/images/01-settings.png)
4. กด **REFRESH ALL**

ระบบจะดำเนินการ REFRESH CATALOG, VERIFY FIELDS และ REFRESH MEMBERS ตามลำดับ

## 3.2 สร้าง Job

1. กด **+ JOB**

   ![ADD JOB](docs/images/02-add-job.png)
2. เลือกหมวดประกันภัย หรือกด **SELECT ALL**
3. กำหนด Request Configuration


| Configuration       | Recommended |
| ------------------- | ----------: |
| Workers             |           4 |
| Years per Request   |           1 |
| Members per Request |          20 |
| Timeout (s)         |          60 |
| Delay (s)           |           1 |

4. กด **APPLY**
5. กด **JOB PLAN**
6. รอจนแสดงสถานะ READY
7. กด **START COLLECTION**

## 3.3 เก็บข้อมูลต่อจากครั้งก่อน

เลือก Job เดิม แล้วกด **RESUME**

ไม่จำเป็นต้อง REFRESH ALL หรือสร้าง Job ใหม่

## 3.4 ปรับ Configuration

1. กด **STOP** และรอ Export เสร็จ
2. แก้ไข Configuration ของ Job เดิม
3. กด **APPLY**
4. กด **JOB PLAN**
5. กด **RESUME**

---

# PART 4 — DAILY OPERATION

## 4.1 AUTO AUTH

ระบบ Authentication จะทำงานอัตโนมัติเมื่อเปิด START OIC หรือ START ALL

- เข้าสู่ระบบผ่าน Google Chrome
- จัดการ Cookie และ Bearer JWT
- เข้าสู่ระบบใหม่ทุก 20 นาที
- อัปเดต Authentication ใน `.env`

สามารถเปิดแยกผ่าน **START AUTO AUTH**

## 4.2 หยุดเก็บข้อมูล

กด **STOP** และรอจน Workers หยุดและ Export Excel เสร็จสมบูรณ์ ก่อนปิดโปรแกรม

ระบบจะเก็บ Checkpoint สำหรับการ RESUME ครั้งถัดไป

## 4.3 เปิดดูผลลัพธ์

กด **OUTPUT** ใน Main Collector

![OUTPUT](docs/images/03-output.png)

ไฟล์ Excel จะอยู่ภายใน

```text
output/oic_all_dim/excel/
```

ระบบ Export จาก SQLite โดยใช้ XlsxWriter และอ่าน Raw XML เฉพาะกรณีที่ข้อมูลไม่ครบ

## 4.4 Export Excel ด้วยตนเอง

```powershell
.\.venv\Scripts\python.exe oic_all_dim.py --export-only
```

หากไม่ได้ใช้ Virtual Environment

```powershell
python oic_all_dim.py --export-only
```

ต้องหยุด Collection ก่อน Export ด้วยตนเอง

---

# QUICK REFERENCE


| สิ่งที่ต้องการทำ             | วิธีดำเนินการ            |
| -------------------------------------------- | ------------------------------------- |
| ติดตั้งโปรแกรม                 | SETUP.cmd                             |
| เก็บข้อมูลทั้งหมด           | START ALL                             |
| เก็บข้อมูลทั้งหมดต่อ     | START ALL → RESUME LATEST COLLECTION |
| เริ่มเก็บข้อมูลชุดใหม่ | START ALL → START NEW COLLECTION     |
| เปิดโปรแกรมหลัก               | START OIC                             |
| อัปเดตข้อมูลพื้นฐาน       | SETTINGS → REFRESH ALL               |
| สร้าง Job                               | + JOB → APPLY → JOB PLAN            |
| เริ่มเก็บข้อมูล               | START COLLECTION                      |
| เก็บข้อมูลต่อ                   | RESUME                                |
| หยุดเก็บข้อมูล                 | STOP                                  |
| เปิดดูผลลัพธ์                   | OUTPUT                                |
| เปิด Authentication แยก               | START AUTO AUTH                       |

---

# IMPORTANT NOTES

- ไม่ต้อง SETUP หรือ REFRESH ALL ทุกครั้งที่เปิดโปรแกรม
- ไม่ต้องสร้าง Job ใหม่เมื่อต้องการ RESUME
- ห้ามลบฐานข้อมูลและโฟลเดอร์ output เดิม
- รอ Export Excel เสร็จก่อนปิดโปรแกรม
- ใช้บัญชี OIC ที่ได้รับอนุญาตเท่านั้น
- ห้ามเผยแพร่ข้อมูลบัญชีและไฟล์ `.env`

---

Windows Terminal Installation Reference: [firmeen/portable](https://github.com/firmeen/portable)
