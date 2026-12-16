# edoc — หน้า LIFF ของระบบสารบรรณ (ภาควิชาเศรษฐศาสตร์ มรภ.เชียงใหม่)

หน้าเว็บคงที่ (static) ที่ริชเมนู LINE OA `@econcmru` เปิดผ่าน LIFF
ทำหน้าที่: ยืนยันตัวตนด้วย LINE → ส่ง ID token ให้ Apps Script ตรวจ → ได้ตั๋วใช้ครั้งเดียว → เด้งเข้าเว็บสารบรรณ
หรือแสดงฟอร์มลงทะเบียน (กรอกอีเมล @g.cmru.ac.th รอแอดมินอนุมัติในชีต `LineLinks`)

> รีโปนี้ต้องเป็น **public** และ **ห้ามมีความลับ** (Channel secret, Access token ฯลฯ ไม่ใส่ในรีโปนี้)

## ไฟล์
- `index.html` — หน้า LIFF ทั้งหมด
- `config.js` — ค่า `LIFF_ID`, `API_URL`, `EMAIL_DOMAIN` (ไม่ใช่ความลับ)

## ขั้นตอนติดตั้ง
1. **GitHub Pages**: Settings → Pages → Deploy from a branch → `main` / root จะได้ `https://econcmru.github.io/econcmru/`
2. **LINE Developers**: สร้าง LINE Login channel ภายใต้ Provider เดียวกับ OA `@econcmru` แล้วเพิ่ม LIFF
   - Endpoint URL = `https://econcmru.github.io/econcmru/`
   - Size = Full, Scopes = `openid` และ `profile`
   - ตั้ง channel เป็น Published
3. **แก้ `config.js`**: ใส่ LIFF ID และลิงก์ Web app `/exec` (ลิงก์เต็มของ Deployment)
4. **Apps Script → Project Settings → Script Properties** เพิ่ม
   - `LINE_LOGIN_CHANNEL_ID` = Channel ID ของ LINE Login channel (ตัวเลข)
   - (ไม่บังคับ) `LINE_MSG_TOKEN` และ `RICHMENU_TEACHER` สำหรับผูกริชเมนูอาจารย์อัตโนมัติ
5. **ริชเมนู**: ปุ่มสารบรรณชี้ไปที่ `https://liff.line.me/<LIFF ID>`
6. **อนุมัติ**: เปิดชีต `LineLinks` ตั้งคอลัมน์ `status` เป็น `active` (ระบบจับคู่ผู้ใช้จากอีเมลที่ขอให้เอง)

## หมายเหตุ
- ถ้า Deploy Apps Script ใหม่ ให้ใช้ Manage deployments → แก้ตัวเดิม → New version เพื่อให้ `/exec` ไม่เปลี่ยน
- เข้าเว็บด้วยอีเมล + OTP จากลิงก์เว็บเดิมได้เสมอ LINE เป็นทางลัด
