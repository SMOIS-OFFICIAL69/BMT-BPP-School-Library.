# ระบบบริหารจัดการห้องสมุดโรงเรียนตำรวจตระเวนชายแดนบ้านเมืองทอง

Ban Mueang Thong Border Patrol Police School Library Management System

เว็บแอปจัดการห้องสมุดที่พร้อม Deploy ขึ้น **GitHub Pages** และเชื่อมต่อฐานข้อมูลกับ **Google Sheets** ผ่าน **Google Apps Script Web App (JSON API)**

## โครงสร้างไฟล์
- `index.html` — หน้าเว็บหลัก (Frontend) พร้อมนำไปวางบน GitHub Pages
- `Code.gs` — โค้ด Backend (JSON API) สำหรับวางใน Google Apps Script ที่ผูกกับ Google Sheets
- `README.md` — คู่มือการติดตั้งและ Deploy

---

## ขั้นตอนที่ 1: เตรียม Google Sheets และ Apps Script
1. สร้าง **Google Sheets** ใหม่ (หรือเปิดไฟล์เดิมที่มีอยู่)
2. ไปที่เมนู **ส่วนขยาย (Extensions) → Apps Script**
3. นำโค้ดทั้งหมดจากไฟล์ `Code.gs` ไปวางแทนที่โค้ดเดิม แล้วกด **บันทึก (Save)**
4. *(ไม่บังคับ — ระบบสร้างให้อัตโนมัติเมื่อเปิดหน้าเว็บครั้งแรก)* สามารถเลือกฟังก์ชัน `setupDatabase` จากเมนูด้านบน แล้วกด **เรียกใช้ (Run)** ได้เช่นกัน
   - ระบบจะสร้างทั้ง 12 ชีตเป็นชื่อภาษาไทยพร้อมหัวตาราง (แถวแรกสีฟ้า ตรึงหัวตาราง) ให้อัตโนมัติ (`หนังสือ`, `ทะเบียนเล่ม`, `ประเภทสมาชิก`, `สมาชิก`, `ยืมคืน`, `การจอง`, `ค่าปรับ`, `เจ้าหน้าที่`, `ตั้งค่า`, `วันหยุด`, `ประวัติการใช้งาน`, `เข้าออกห้องสมุด`)
   - หากมีไฟล์เดิมที่ใช้ชื่อชีตภาษาอังกฤษอยู่แล้ว ระบบจะเปลี่ยนชื่อแผ่นงานเป็นภาษาไทยให้โดยอัตโนมัติและเก็บข้อมูลเดิมไว้ครบ
   - บัญชีผู้ดูแลระบบเริ่มต้น: **Username:** `admin` / **Password:** `admin1234` (ควรเปลี่ยนรหัสผ่านหรือเพิ่มบัญชีใหม่หลังใช้งานจริง)

## ขั้นตอนที่ 2: Deploy Apps Script เป็น Web App
1. กดปุ่ม **ทำให้ใช้งานได้ (Deploy) → การทำให้ใช้งานได้ใหม่ (New deployment)**
2. เลือกประเภทเป็น **เว็บแอป (Web app)**
3. ตั้งค่า:
   - **ดำเนินการในฐานะ (Execute as):** `ฉัน (Me)`
   - **ผู้ที่มีสิทธิ์เข้าถึง (Who has access):** `ทุกคน (Anyone)`
4. กด **ทำให้ใช้งานได้ (Deploy)** แล้วคัดลอก **URL ของเว็บแอป** (จะลงท้ายด้วย `/exec`)
5. *(แนะนำ)* ทดสอบเปิดลิงก์ `https://script.google.com/macros/s/XXXX/exec?action=ping` ในเบราว์เซอร์ ควรเห็น JSON:
   ```json
   {"success":true,"status":"ok","message":"ILS API Ready"}
   ```

## ขั้นตอนที่ 3: เชื่อมต่อ `index.html` กับ Google Sheets
1. เปิดไฟล์ `index.html` แล้วค้นหาบรรทัด:
   ```js
   const API_URL = '';
   ```
2. วาง URL ของ Web App (`/exec`) ลงไป เช่น:
   ```js
   const API_URL = 'https://script.google.com/macros/s/XXXX/exec';
   ```
3. บันทึกไฟล์

## ขั้นตอนที่ 4: Deploy ขึ้น GitHub Pages
1. อัปโหลดไฟล์ (`index.html`, `Code.gs`, `README.md`, `.gitignore`) ขึ้น GitHub Repository
2. ไปที่ **Settings → Pages** ของ Repository
3. ภายใต้ **Build and deployment**:
   - **Source:** `Deploy from a branch`
   - **Branch:** `main` (หรือสาขาที่ใช้) / โฟลเดอร์ `/ (root)`
4. กด **Save** และรอประมาณ 1–2 นาที เว็บจะพร้อมใช้งานที่ `https://<username>.github.io/<repo-name>/`

---

## หมายเหตุสำคัญ
- ทุกครั้งที่มีการแก้ไขโค้ด `Code.gs` ต้องกด **Deploy → Manage deployments → แก้ไข (ไอคอนดินสอ) → New version → Deploy** เพื่อให้ API อัปเดตเป็นเวอร์ชันล่าสุด
- ระบบใช้ `POST` พร้อม `Content-Type: text/plain;charset=utf-8` เพื่อหลีกเลี่ยงปัญหา CORS preflight ของ Google Apps Script
- หากเปิดใช้ไฟล์นี้ภายใน Google Apps Script โดยตรงและปล่อย `API_URL = ''` ไว้ ระบบจะสลับกลับไปใช้ `google.script.run` อัตโนมัติ
