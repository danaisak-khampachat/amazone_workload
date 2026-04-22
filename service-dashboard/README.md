# Service Dashboard

Dashboard สำหรับดูงาน Service จากข้อมูล Excel  
ฟอนต์ TH Sarabun | Dark Theme | ใช้งานได้ทันทีในเบราว์เซอร์

---

## วิธี Run (3 วิธี)

### วิธีที่ 1 — เปิดไฟล์ตรงๆ (ง่ายที่สุด)
```
ดับเบิลคลิกที่ไฟล์  service-dashboard/index.html
```
> **หมายเหตุ:** ต้องมีอินเทอร์เน็ต เพราะโหลด Library จาก CDN

---

### วิธีที่ 2 — Python HTTP Server (แนะนำ)
```bash
# เปิด Terminal แล้วเข้าไปที่โฟลเดอร์
cd /Users/danaisak/ClaudeProject/test-project/service-dashboard

# Python 3
python3 -m http.server 8080
```
จากนั้นเปิดเบราว์เซอร์ไปที่: **http://localhost:8080**

---

### วิธีที่ 3 — VS Code Live Server
1. ติดตั้ง Extension: **Live Server** (ritwickdey.liveserver)
2. คลิกขวาที่ `index.html` → **Open with Live Server**

---

## การใช้งาน

1. คลิกปุ่ม **"นำเข้า Excel"** มุมบนขวา
2. เลือกไฟล์ `.xlsx` หรือ `.xls`
3. ระบบจะแสดงข้อมูล Dashboard โดยอัตโนมัติ
4. ใช้ **Global Filters** เพื่อกรองข้อมูล แล้วกด **"กรองข้อมูล"**
5. กด **"รีเซ็ต"** เพื่อล้างตัวกรองทั้งหมด

---

## โครงสร้างคอลัมน์ Excel ที่รองรับ

| คอลัมน์ | ข้อมูล |
|---------|--------|
| **I**  | Partner Name (Team) |
| **J**  | Assigned User |
| **L**  | Project Name |
| **M**  | Category (Hardware) |
| **S**  | Project ID |
| **U**  | Lot |
| **W**  | จังหวัด |
| **X**  | Service Center |
| **Z**  | ประเภทงาน |
| **AC** | SLA Start (วันเวลาเปิดเคส) |
| **AF** | Last Stage Update (วันเวลาปิดงาน) |

> **หมายเหตุ:** แถวแรก (Row 1) ถูกถือว่าเป็น Header ข้อมูลจะเริ่มที่ Row 2

---

## Global Filters

| ตัวกรอง | แหล่งข้อมูล |
|---------|------------|
| ช่วงวันที่เปิดเคส | คอลัมน์ AC |
| Service Center (ทีม) | คอลัมน์ X (Multi-select) |
| Team (Partner) | คอลัมน์ I (Multi-select) |
| โปรเจกต์ | คอลัมน์ L (Multi-select) |
| Assigned User | คอลัมน์ J (Multi-select) |
| Lot | คอลัมน์ U (Multi-select) |

---

## Dashboard Charts

| # | Chart | ข้อมูล |
|---|-------|--------|
| 1 | แนวโน้ม Ticket รายวัน | นับจากคอลัมน์ AC + เส้นค่าเฉลี่ย 7 วัน |
| 2 | แนวโน้ม Ticket รายชั่วโมง | กระจายตาม Hour + เส้นค่าเฉลี่ย |
| 3 | จำนวน Ticket แยกตาม Lot | คอลัมน์ U |
| 4 | Ticket แยกตาม Service Center | คอลัมน์ X |
| 5 | Top 10 ปัญหา Hardware | คอลัมน์ M |
| 6 | Top 10 จังหวัดที่พบปัญหา | คอลัมน์ W |

---

## โครงสร้างโปรเจกต์

```
service-dashboard/
├── index.html          ← หน้าหลัก Dashboard
├── css/
│   └── style.css       ← Dark theme + responsive styles
├── js/
│   └── app.js          ← Logic: Excel parse, Filter, Charts
└── README.md           ← ไฟล์นี้
```

---

## Library ที่ใช้ (CDN — ไม่ต้องติดตั้ง)

| Library | วัตถุประสงค์ |
|---------|-------------|
| Chart.js 4 | แสดง Chart |
| SheetJS (xlsx) | อ่านไฟล์ Excel |
| Bootstrap 5 | Layout |
| Bootstrap Icons | Icons |
| Select2 | Multi-select dropdown |
| Flatpickr | Date range picker |
| jQuery | Select2 dependency |
