# NG Label Report System

เว็บแอปพลิเคชันสำหรับสแกน Label รายงานงาน NG (Rework / Scrap) บันทึกข้อมูลลง Google Sheet และส่งออกรายงานเป็นไฟล์ Excel (`.xlsx`)

## ฟีเจอร์หลัก
- **สแกน Label ได้ทั้งกล้องมือถือ (QR Code) และเครื่องยิงสแกน USB/Bluetooth**
  - รองรับรูปแบบ `Part*Lot*QTY*Seq` เช่น `6001ZZ00134*2026122101*11200*0001`
  - ดึง `Description` อัตโนมัติจาก `Part_Master` (และจำ Part ใหม่ให้อัตโนมัติ)
- **กรอกวันที่เองได้** (`Date`) พร้อมปุ่มทางลัด `วันนี้`
- **Problem 2 ประเภท**: `Rework` และ `Scrap`
- **บันทึกลง Google Sheet** (`NG_Reports` และ `Part_Master`) ผ่าน Google Apps Script
- **ส่งออกไฟล์ Excel (`.xlsx`)** พร้อมตัวกรองตามวันที่, ประเภทปัญหา และคำค้นหา

## การเชื่อมต่อ Google Sheet
1. เปิด Google Sheet: **NG Report System**
2. ไปที่ `Extensions` > `Apps Script`
3. นำโค้ดจากไฟล์ `Code.gs` ไปวางแล้วกด Save
4. กด `Deploy` > `New deployment` > `Web app` (`Execute as: Me`, `Who has access: Anyone`)
5. นำ Web App URL ไปใส่ในปุ่ม **ตั้งค่าเชื่อม Sheet** บนหน้าเว็บ
