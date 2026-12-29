# TimeStamp — ระบบบันทึก สรุป และตรวจสอบเวลาปฏิบัติงาน/วันลา (สภากาชาดไทย)

ซอร์สโค้ดหลัก (branch `main`) สำหรับการพัฒนา **TimeStamp v2** โดยยังคงฟังก์ชันเดิมจากเวอร์ชัน `checkpoint-v1-baseline` ครบ 100% และต่อยอดด้วยฐานข้อมูลกลาง **Google Sheets + Google Apps Script + Google Drive + Microsoft Teams**

## โครงสร้างโปรเจกต์
- `index.html` — หน้าเว็บหลัก
- `src/` — ซอร์สโค้ด Frontend (Vite + ES Modules)
  - `src/modules/apiClient.js` — ตัวเชื่อมต่อ Google Apps Script Web App API
  - `src/styles/main.css` — สไตล์หลัก (รวม Print A4)
- `apps-script/Code.gs` — ซอร์สโค้ดหลังบ้าน Google Apps Script (6 แท็บ + Admin Auth + PDPA + Drive Upload + MS Teams)
- `docs/SETUP_GUIDE.md` — คู่มือตั้งค่า Google Sheet, Form, Drive และ MS Teams

## คำสั่งสำหรับพัฒนา
```bash
npm install
npm run dev
npm run build
```

## Checkpoint & Branches
- `gh-pages` — เวอร์ชันใช้งานจริง (https://ooubaal.github.io/TimeStamp/)
- `checkpoint-v1-baseline` / `backup/v1-baseline` — จุดสำรองเวอร์ชันเดิมก่อนเริ่มพัฒนา v2
- `main` — สาขาพัฒนาซอร์สโค้ด v2
