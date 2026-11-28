# IWK Manual Generator & CCMS Web Application

ระบบเว็บแอปพลิเคชันสำหรับการสร้างคู่มือการใช้งานเครื่องจักร (Operating Manual) แบบอัตโนมัติ พร้อมระบบบำรุงรักษาเนื้อหาแบบโมดูลาร์ (Component Content Management System - CCMS) และการ Mapping ไฟล์เข้าสู่ฐานข้อมูล

---

## 🚀 วิธีติดตั้งและเปิดใช้งาน (Quick Start / Clone & Run)

### 1. ดึงโปรเจกต์ (Clone หรือ Pull):
```bash
# กรณีติดตั้งใหม่ในเครื่อง/โฟลเดอร์อื่น:
git clone https://github.com/aiprjiwk/Manaul-Tool.git
cd Manaul-Tool

# กรณีมีโฟลเดอร์เดิมอยู่แล้ว:
git pull origin main
```

### 2. เปิดใช้งานในคลิกเดียว:
เพียง **ดับเบิ้ลคลิกที่ไฟล์ `run.bat`**
- ระบบจะตรวจสอบ Python และติดตั้ง dependencies จาก `requirements.txt` ให้อัตโนมัติ
- ทำการเตรียมฐานข้อมูลโมดูลาร์จากเอกสารมาสเตอร์
- เปิดเว็บเบราว์เซอร์ไปยัง `http://127.0.0.1:8000` ให้อัตโนมัติทันที
- *(หมายเหตุ: หากต้องการเปลี่ยนพอร์ต สามารถเปิดผ่าน CMD เช่น `run.bat 8080` ได้ทันที)*

---

## 📌 คุณสมบัติเด่นของระบบ

### 1. ระบบ Generate คู่มือตาม Tag ฟังก์ชันเครื่องจักร
- **กรอกข้อมูลโครงการ:** Order No., Customer Name, Machine Model, Serial No., Document Version, Year
- **Filter ตาม Function Tags:** คลิกเลือกออปชัน เช่น `Station: Tube Infeed`, `Closure: Hot Air`, `Closure: Ultrasonic`, `Station: Dosing`, `Option: Nitrogen Purging` เพื่อเลือกโมดูลที่เกี่ยวข้องอัตโนมัติ
- **เลือก/ปลดโมดูลอิสระ:** รองรับทั้ง 12 บทมาตรฐานของ IWK
- **สร้างไฟล์ .docx และ .pdf:** รันผ่าน Word COM Engine ในคลิกเดียว

### 2. ระบบบำรุงรักษาเนื้อหาและการ Mapping ไฟล์ (Content Maintenance & Mapping)
- **อัปโหลดไฟล์ Word (.docx) เพิ่มเติม:** รองรับการอัปโหลดไฟล์สเปกใหม่ หรือคู่มือสถานีย่อย
- **ตรวจจับหัวข้ออัตโนมัติ:** แยก Heading 1, 2, 3 พร้อมสรุปเนื้อหาและตาราง
- **Mapping Interface:**
  - `🔄 Map & อัปเดตทับโมดูลเดิม`: อัปเดตเวอร์ชันหัวข้อเดิมที่มีอยู่
  - `➕ เพิ่มเป็นตัวเลือกใหม่ (New Variant)`: แทรกเป็นออปชันเสริมใต้บทที่ต้องการ พร้อมระบุแท็ก
  - `📑 สร้างเป็นบทใหม่`: สำหรับฟังก์ชันใหม่ของเครื่อง
- **จัดการแท็กฟังก์ชัน:** เพิ่ม ลบ แก้ไขสีและหมวดหมู่ของ Function Tags ได้อย่างอิสระ

---

## 📋 การรองรับมาตรฐาน 11 ข้อของ IWK Manual

1. **Template (A4):** ยึดตามแม่แบบ `IWK_Template_en1` ขอบกระดาษและระยะย่อหน้าตามมาตรฐาน
2. **Styles:** รองรับสไตล์ `Fliesstext` (Arial Unicode MS 10pt เยื้อง 85pt), `IWK HA Normal`, `TabellenKopfLinks`, `TabellenZelleLinks`
3. **Multilevel Lists:** รันเลขหัวข้ออัตโนมัติ `1 -> 1.4 -> 1.4.1 -> 1.4.1.8`
4. **Section Breaks:** ใส่ `oddPage` ทุกบทหลัก เพื่อให้บทใหม่เริ่มที่หน้าขวา (หน้าคี่) เสมอ
5. **Header & Footer สลับหน้าคู่/คี่:**
   - หน้าคี่: กล่องเลขบทสีน้ำเงินอยู่ซ้าย ข้อมูลหน้าอยู่ขวา
   - หน้าคู่: กล่องเลขบทสีน้ำเงินอยู่ขวา ข้อมูลหน้าอยู่ซ้าย
   - ท้ายกระดาษ: อัปเดต `[Order No] [Machine Model] [Customer]` พร้อมโลโก้ IWK
6. **Fields & Auto-Update:** คำนวณ `PAGE of NUMPAGES`, `STYLEREF` และสั่ง Word COM รัน `Fields.Update()` (เทียบเท่า `Ctrl+A -> F9`) ก่อนส่งมอบ ทำให้เลขหน้าถูกต้อง 100%
7. **Table of Contents:** อัปเดตทั้งสารบัญหลักทั้งเล่ม และสารบัญย่อยประจำบท
8. **Bookmarks & Cross-reference:** รักษาจุดอ้างอิงและตารางรูปภาพ
9. **Tables & Callout Boxes:** กล่องคำเตือน `WARNING` (แถบส้ม) และ `INFORMATION` (แถบน้ำเงิน)
10. **Pictures & Captions:** เก็บรูปภาพกว่า 405 รูปในคลัง Media กลาง
11. **PDF Export:** สั่ง Export เป็น PDF ผ่าน Microsoft Word โดยตรง

---

## 📂 โครงสร้างโฟลเดอร์ของโปรเจกต์

```
Manaul/
├── run.bat                          # ไฟล์ดับเบิ้ลคลิกสำหรับเริ่มใช้งาน
├── README.md                        # คู่มือการใช้งานระบบ
├── 55962_IWK FP 10...docx           # เอกสารต้นฉบับมาสเตอร์
├── app/
│   ├── main.py                      # FastAPI Web Server & API Routes
│   ├── database.py                  # ระบบฐานข้อมูล SQLite (Modules, Tags, Orders)
│   ├── parser.py                    # ตัวอ่าน/แตกบท และตัววิเคราะห์ไฟล์ Mapping
│   ├── generator.py                 # ตัวประกอบเล่ม Word และ Word COM Automation
│   └── templates/                   # หน้าเว็บ HTML UI (Bootstrap 5 + Icons)
│       ├── base.html                # Layout หลักสไตล์ IWK
│       ├── dashboard.html           # หน้าแดชบอร์ดภาพรวม
│       ├── generator.html           # หน้าสร้างคู่มือและเลือกโมดูล
│       ├── modules.html             # หน้ารายการโมดูลและค้นหา
│       ├── mapping.html             # หน้านำเข้าและ Mapping ไฟล์
│       └── tags.html                # หน้าจัดการแท็กฟังก์ชัน
└── data/
    ├── manuals.db                   # ฐานข้อมูล SQLite
    ├── master/                      # สำเนาเอกสารมาสเตอร์
    ├── output/                      # ไฟล์ .docx และ .pdf ที่ Generate ออกมา
    └── uploads/                     # ไฟล์ที่อัปโหลดเข้ามาเพื่อ Map
```
