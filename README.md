# SEED RECEIVING SYSTEM

ระบบบันทึกการรับเข้าเมล็ดพันธุ์ สร้างด้วย **Google Apps Script** และบันทึกข้อมูลลง **Google Sheets**
ใช้งานได้ทั้งคอมพิวเตอร์ แทบเลต และมือถือ พร้อมพิมพ์ใบรับเข้า (Seed Receiving Form) ขนาด A4

## ความสามารถ

- **ประเภทการรับเข้า:** รับเข้าปกติ (Regular) หรือ Sample — แสดงป้าย SAMPLE บนเอกสารพิมพ์และใน History
- **รับเข้าในนาม 4 บริษัท** พร้อมโลโก้: พัลซาร์ · สุวรรณ์พิงคาร · ออร์บิ · เค็งโคโซได
- **ข้อมูลการรับเข้า:** Receiving No. (สร้างอัตโนมัติ `RCV-YYMM-0001`), Receiving Date, Supplier, Reference No., Received By
- **รายการเมล็ดพันธุ์ไม่จำกัด:** Crop, Variety, Product Code, Lot Number, Package, Quantity + หน่วย (กิโลกรัม / กรัม / เมล็ด / ซอง), Net Weight (kg), Remarks
  - เพิ่ม / คัดลอก / ลบรายการได้ทีละแถว และกด Enter เพื่อไปแถวถัดไป
  - เลือก Variety ที่เคยบันทึกแล้ว ระบบเติม Crop และ Product Code ให้อัตโนมัติ
- **สรุปยอดอัตโนมัติ:** Total Items, Total Packages, Total Quantity (แยกตามหน่วย), Total Net Weight
- **ปุ่มควบคุม:** Add Item · Save · Print A4 · Clear · History (คีย์ลัด Ctrl+S = Save, Ctrl+P = Print)
- **History:** ค้นหา กรองตามบริษัท เปิดเอกสารมาแก้ไข พิมพ์ย้อนหลัง และลบเอกสาร
- **พิมพ์ A4 แผ่นเดียวเสมอ:** แนวตั้ง ฟอนต์ Sarabun ขาว-ดำ-เทา ย่อขนาดอัตโนมัติให้พอดี 1 แผ่นโดยไม่ตัดข้อมูล ลายเซ็น Received By / Checked By อยู่ท้ายกระดาษ
- **Responsive:** คอมแสดงเป็นตาราง แทบเลตและมือถือแสดงเป็นการ์ด พร้อมแถบปุ่มด้านล่างจอ

## ไฟล์ในโปรเจกต์

| ไฟล์ | หน้าที่ |
|---|---|
| `Code.gs` | Backend: ตั้งค่าบริษัท / หน่วย, บันทึก แก้ไข ลบ อ่านประวัติจากชีต และโลโก้ (`LOGOS` ท้ายไฟล์) |
| `Index.html` | หน้าเว็บทั้งหมด: ฟอร์ม, รายการ, History, ระบบพิมพ์ A4 |
| `appsscript.json` | ไฟล์ตั้งค่า manifest (ใช้เมื่อ deploy ด้วย clasp) |
| `logos/` | ไฟล์โลโก้ต้นฉบับขนาดย่อ (ฝังไว้ใน `Code.gs` แล้ว ไม่จำเป็นต้องอัปโหลดเพิ่ม) |

## วิธีติดตั้ง

1. เปิด Google Sheet ที่จะใช้เก็บข้อมูล แล้วคัดลอก ID จาก URL
   (`https://docs.google.com/spreadsheets/d/<ID>/edit`)
2. เปิด [script.google.com](https://script.google.com) → สร้างโปรเจกต์ใหม่
3. วางเนื้อหา `Code.gs` ลงในไฟล์สคริปต์ แล้วแก้ `CONFIG.SPREADSHEET_ID` เป็น ID ของชีต
4. กด **＋ → HTML** ตั้งชื่อ `Index` (ไม่ต้องพิมพ์ .html) แล้ววางเนื้อหา `Index.html`
5. บันทึก แล้วเลือกฟังก์ชัน `getInitData` กด **Run** หนึ่งครั้ง และอนุญาตสิทธิ์
   ระบบจะสร้างแท็บ `Receiving` และ `Receiving_Items` ให้อัตโนมัติ
6. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone with a Google account** (หรือ "Anyone within <องค์กร>")
7. เปิด Web app URL ที่ได้

เมื่อแก้โค้ดภายหลัง: **Deploy → Manage deployments → ✏ Edit → Version: New version → Deploy** (URL เดิมใช้ต่อได้)

## โครงสร้างข้อมูลในชีต

**Receiving** (1 แถวต่อ 1 เลขที่เอกสาร)

`Receiving No. | Receiving Date | Supplier | Reference No. | Received By | Total Items | Total Packages | Total Net Weight (kg) | Created At | Updated At | Company | Receiving Type`

**Receiving_Items** (หลายแถวต่อ 1 เลขที่เอกสาร)

`Receiving No. | No. | Crop | Variety | Product Code | Lot Number | Package | Quantity | Net Weight (kg) | Remarks | Unit`

- เลขที่เอกสารเริ่มนับใหม่ทุกเดือนตาม Receiving Date และใช้ LockService กันเลขซ้ำเมื่อบันทึกพร้อมกัน
- แก้ไขเอกสารเดิมแล้ว Save: อัปเดตส่วนหัว และแทนที่รายการทั้งหมดของเลขที่นั้น (เลขที่ไม่เปลี่ยน)
- ลบเอกสาร: ลบทั้งแถวส่วนหัวและทุกรายการของเลขที่นั้น (กู้คืนไม่ได้)
- อย่าเปลี่ยนชื่อแท็บหรือสลับลำดับคอลัมน์ เพราะระบบอ่าน/เขียนตามตำแหน่งคอลัมน์

## การปรับแต่ง (ใน `CONFIG` ของ `Code.gs`)

- `COMPANIES` รายชื่อบริษัท (`code`, `short`, `name`, `address`, `logo`) ถ้า `logo` ว่าง จะใช้โลโก้จาก `LOGOS` ตาม `code`
- `UNITS` รายการหน่วย
- `NO_PREFIX` คำนำหน้าเลขที่เอกสาร (ค่าเริ่มต้น `RCV`)

## ข้อควรระวังเมื่อแก้ `Index.html`

ตัวโหลดหน้าเว็บของ Apps Script จะประมวลผล HTML ก่อนแสดง **ห้ามเขียนข้อความต่อไปนี้ตรงๆ ในสตริง JavaScript**:

- `//` เช่น URL `https://...` (ถูกมองเป็นคอมเมนต์ แล้วโค้ดพัง) → ใช้ `https:\/\/...`
- แท็ก `<meta>`, `<title>`, `<link>`, `</head>`, `</body>`, `</html>` → ประกอบจากชิ้นส่วน เช่น `'<' + 'meta ...' + '>'`

ถ้าหน้าเว็บโหลดแล้วไม่มีการ์ดบริษัทหรือแถวรายการ ให้ตรวจสองข้อนี้ก่อน

## การพิมพ์

ในหน้าต่างพิมพ์ให้ตั้ง Scale เป็นค่าเริ่มต้น (100%) และเลือกกระดาษ A4
บนมือถือและแทบเลต ระบบจะเปิดแท็บใหม่ที่มีแต่เอกสารแล้วเรียกหน้าต่างพิมพ์ให้ (ต้องอนุญาต pop-up)

## ลิงก์ใช้งาน

- **เปิดระบบ (GitHub Pages, ไม่มีแถบแจ้งเตือนของ Google):** https://saharatqateam.github.io/SEED-RECEIVING/
- **Web app / API (Apps Script):** https://script.google.com/macros/s/AKfycbxSer0X1dKFHqaq7ulNxLh6I8F2IHyISGCyIHf0zvjdkQIH_LKDcVEIRoBP3bM11QT6/exec

### การทำงานบน GitHub Pages

- `docs/index.html` คือไฟล์เดียวกับ `Index.html` หน้าเว็บทำงานบน GitHub Pages แล้วเรียกข้อมูลผ่าน `fetch` ไปยัง `doPost` ใน `Code.gs` (JSON API)
- ถ้าเปิดผ่าน URL ของ Apps Script ระบบจะใช้ `google.script.run` แทนให้อัตโนมัติ
- Deployment ของ Apps Script ต้องตั้ง **Who has access = Anyone** เพื่อให้หน้าเว็บภายนอกเรียก API ได้
- เมื่อแก้ `Index.html` ให้คัดลอกไปทับ `docs/index.html` ด้วย และถ้า URL ของ Web app เปลี่ยน ให้แก้ `API_URL` ใน `Index.html`
