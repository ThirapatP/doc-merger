# DocMerger — ใส่ไฟล์ทีละช่องแล้วรวมเป็น PDF เดียว

เว็บแอปสำหรับนำไฟล์ **Excel (.xlsx, .xls, .csv), PDF และรูปภาพ (.jpg, .png, .webp)** มาใส่ลงทีละช่อง เลือก **แนวตั้ง / แนวนอน** แยกได้ทุกช่อง แล้วรวมเป็นไฟล์ PDF เดียว

ทำงานได้ 2 โหมดอัตโนมัติ:
- **โหมดเว็บออนไลน์ (GitHub Pages):** ประมวลผลในเบราว์เซอร์ 100% ไฟล์ของคุณไม่ถูกส่งออกนอกเครื่อง ปลอดภัยและใช้งานฟรี
- **โหมดรันบนเครื่อง (`start.bat`):** ใช้ LibreOffice แปลงไฟล์ Excel, Word และ PowerPoint ได้ตรงต้นฉบับ

## วิธีอัปโหลดขึ้น GitHub Pages (ไม่ต้องติดตั้ง Git)

1. เข้า https://github.com แล้วกด **New repository** (ตั้งชื่อเช่น `doc-merger`, เลือก **Public**, กด **Create repository**)
2. กดลิงก์ **uploading an existing file**
3. เปิดโฟลเดอร์ `D:\WORK\doc-merger` เลือกไฟล์ทั้งหมดแล้วลากไปวางในหน้า GitHub (รวมโฟลเดอร์ `vendor` ด้วย)
4. กดปุ่มสีเขียว **Commit changes**
5. ไปที่แท็บ **Settings** -> เมนูซ้าย **Pages** -> ตรง **Branch** เลือก `main` และ `/ (root)` -> กด **Save**
6. รอประมาณ 1–2 นาที GitHub จะ Build เสร็จและแสดงลิงก์เว็บของคุณ (`https://<ชื่อผู้ใช้>.github.io/<ชื่อ-repo>/`)
