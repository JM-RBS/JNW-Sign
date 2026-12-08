# JNW-Sign — เซ็นรับทราบใบส่งของ (Jaymart MOBILE)

หน้าเว็บสำหรับร้านค้า (Dealer) และพนักงาน เปิดผ่าน **GitHub Pages** (โฟลเดอร์ `docs/`)

| หน้า | ลิงก์ |
|---|---|
| ร้านค้า | `https://jm-rbs.github.io/JNW-Sign/` |
| ร้านค้า (เอกสารใบเดียว) | `https://jm-rbs.github.io/JNW-Sign/?inv=<รหัสเอกสาร>` (ปุ่ม 🔗 ในหลังบ้านคัดลอกให้) |
| หลังบ้าน (พนักงาน/Manager) | `https://jm-rbs.github.io/JNW-Sign/admin.html` |

## เปิดใช้ GitHub Pages
**Settings → Pages → Build and deployment → Source: Deploy from a branch → Branch: `main` / โฟลเดอร์ `/docs` → Save**
รอ 1–2 นาที ลิงก์ด้านบนจะใช้งานได้

> บัญชีฟรีต้องตั้ง repo เป็น Public ถึงใช้ Pages ได้ — repo นี้มีแต่ไฟล์หน้าเว็บ ไม่มีโค้ดหลังบ้าน รหัสผ่าน หรือ ID ของชีต

## หลังบ้านของข้อมูล
หน้าเว็บเรียก API ที่ Google Apps Script (เก็บไฟล์ใน Drive, อ่านชีต Cust. Dealer, ส่งอีเมล) ตั้งค่า URL ได้ที่ `docs/config.js`
โค้ดหลังบ้าน (`.gs`) **ไม่เก็บใน git** — เก็บในโปรเจกต์ Apps Script เท่านั้น

## ความปลอดภัย
- ไม่มีรหัสผ่าน/โทเค็นในไฟล์ใด ๆ ใน repo · รหัส admin อยู่ใน Script properties ของ Google (`ADMIN_PASSWORD`)
- สิทธิ์ทุกอย่างตรวจที่เซิร์ฟเวอร์ (ร้านค้าเห็นเฉพาะเอกสารของตัวเอง, ล็อกเมื่อใส่รหัสผิด 5 ครั้ง)
- ไลบรารี PDF (`docs/vendor/`) โฮสต์เอง ไม่โหลดจาก CDN
