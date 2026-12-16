# AI Smart Grouping

ระบบรับข้อมูลผู้เรียนผ่าน GitHub Pages, เก็บใน Google Sheets และให้ Gemini AI ช่วยจัดกลุ่มแบบ Balanced ผ่าน Google Apps Script

## ไฟล์ในโปรเจกต์
- `index.html` — แบบฟอร์มลงทะเบียนผู้เรียน (GitHub Pages)
- `Code.gs` — Google Apps Script backend, Gemini integration, admin API
- `Admin.html` — หน้า Admin dashboard
- `Results.html` — หน้าผลการจัดกลุ่มสำหรับผู้เรียน
- `appsscript.json` — manifest และ OAuth scopes

## ติดตั้ง/อัปเดต Google Apps Script
1. เปิด Apps Script ที่ผูกกับ Google Sheet เดิม
2. วางเนื้อหา `Code.gs` จาก repository ทับไฟล์สคริปต์หลักทั้งหมด แล้วบันทึก
3. เพิ่มไฟล์ HTML ชื่อ `Admin` แล้ววางเนื้อหาจาก `Admin.html`
4. เพิ่มไฟล์ HTML ชื่อ `Results` แล้ววางเนื้อหาจาก `Results.html`
5. เปิด Project Settings > Show "appsscript.json" manifest file แล้วแทน manifest ด้วย `appsscript.json` ใน repository
6. ตรวจสอบ Script Properties ว่ามี `GEMINI_API_KEY` อยู่แล้ว (ห้ามใส่ key ใน source code หรือ GitHub)
7. เลือกฟังก์ชัน `setAdminPassword` แล้ว Run หนึ่งครั้ง ตั้งรหัสผ่าน Admin อย่างน้อย 12 ตัวอักษร
8. เลือก `testGeminiConnection` แล้ว Run ดู Execution log; โมเดลหลักและสำรองควรได้ HTTP 200 หากบริการพร้อม
9. Deploy > Manage deployments > Edit > New version > Deploy โดยคง URL เดิม

## URL
- Admin: `<WEB_APP_URL>?page=admin`
- Public results: `<WEB_APP_URL>?page=results`
- Registration: GitHub Pages URL เดิม

## การทำงาน
- ผู้เรียนส่งข้อมูลเข้า Participants
- Admin login ด้วยรหัสผ่านที่ตั้งไว้
- กด AI จัดกลุ่มผู้เรียน: Gemini จะได้รับรหัสผู้เรียนและข้อมูลทักษะ/อุปกรณ์/อายุ/อาชีพ โดยไม่ส่งชื่อจริง
- ระบบ retry เมื่อเจอข้อผิดพลาดชั่วคราว (429/5xx) และลองโมเดลสำรอง
- ระบบตรวจสอบรหัสซ้ำ/ตกหล่น/รหัสที่ไม่มีจริง และจำนวนสมาชิกต่อกลุ่มก่อนบันทึก
- Admin ตรวจผล แล้วกดเผยแพร่
- ผู้เรียนดูผลที่ `?page=results`

## ข้อควรทราบ
- ผลจัดกลุ่มเป็นข้อเสนอจาก AI ควรให้ผู้ดูแลตรวจสอบก่อนเผยแพร่
- หากจำนวนผู้เรียนไม่ลงตัวกับจำนวนกลุ่ม ระบบจะกระจายจำนวนสมาชิกให้ต่างกันไม่เกิน 1 คน
- หากยังไม่มีผู้เรียนครบจำนวน ระบบจัดกลุ่มเท่าที่มีได้เมื่อจำนวนอย่างน้อยเท่าจำนวนกลุ่ม
- การใช้งาน Gemini อาจมีโควตา/ค่าใช้จ่าย/ข้อจำกัดตามบัญชีและ API plan
- อย่าแชร์ Gemini API Key หรือรหัสผ่าน Admin
