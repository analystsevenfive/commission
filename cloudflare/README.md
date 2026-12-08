# Commission Dashboard บน Cloudflare

## โครงสร้าง

```
Google Drive (Excel คอมมิชชัน, EmpRate, Bills, Commission_History)
      │  Apps Script: Sync.gs (ทุก 10 นาที อัปโหลดเมื่อข้อมูลเปลี่ยน)
      ▼
Cloudflare KV ── snapshot.json.gz ──┐
Cloudflare D1 ── users, sessions,   ├─► Worker (/api/*) ─► Browser: index.html เดิม
                 approvals ─────────┘                       + Code.gs คำนวณใน browser
      │  Sync.gs คัดลอกสถานะอนุมัติกลับลงชีต ApproveStatus
      ▼
Google Sheet ApproveStatus (สำรอง/ดูอย่างเดียว)
```

- **กฎคอมมิชชันยังอยู่ที่ `../Code.gs` ที่เดียว** ตอน build จะตัดส่วนล็อกอิน รหัสผ่าน และตัวอ่าน Excel ออก แล้วให้ browser รันส่วนคำนวณ ผลจึงตรงกับระบบเดิม
- **UI คือ `../index.html` ไฟล์เดิม** มีตัวแปลง `web/gas-shim.js` มาแทน `google.script.run`
- Worker ไม่คำนวณอะไรเลย เพราะแพ็กเกจฟรีให้ CPU แค่ 10ms ต่อ request
- ผู้ใช้มีเฉพาะ Admin / Approver / บัญชี พนักงานทั่วไปล็อกอินไม่ได้

| โฟลเดอร์/ไฟล์ | หน้าที่ |
|---|---|
| `src/index.js` | Worker API |
| `migrations/` | โครงสร้างฐานข้อมูล D1 |
| `web/` | ตัวแปลง google.script.run และตัวจำลอง Apps Script สำหรับ browser |
| `scripts/build.mjs` | สร้าง `public/` และ `src/generated/engine.txt` จาก Code.gs + index.html |
| `apps-script/Sync.gs` | ไฟล์ที่ต้องเพิ่มเข้าโปรเจกต์ Apps Script เดิม |
| `test/` | `npm test` = เทสต์ตัวคำนวณ, `node test/e2e-local.mjs` = เทสต์ API กับ `wrangler dev` |

## Deploy ครั้งแรก

รันใน PowerShell ที่โฟลเดอร์ `cloudflare/`

1. **เชื่อมบัญชี Cloudflare**
   ```powershell
   npx wrangler login
   ```

2. **สร้างฐานข้อมูลและที่เก็บ snapshot** แล้วนำ id ที่แสดงไปใส่แทนเลข 0 ใน `wrangler.jsonc`
   ```powershell
   npx wrangler d1 create commission
   npx wrangler kv namespace create SNAPSHOTS
   ```

3. **สร้างตารางใน D1**
   ```powershell
   npm run db:migrate:remote
   ```

4. **ตั้งค่า secret 2 ตัว** คำสั่งด้านล่างสุ่มค่าให้และแสดงค่า SYNC_SECRET ไว้ใช้ในขั้นที่ 6
   ```powershell
   $sync = -join ((1..48) | ForEach-Object { '{0:x}' -f (Get-Random -Maximum 16) }); $sync
   $sync | npx wrangler secret put SYNC_SECRET
   -join ((1..48) | ForEach-Object { '{0:x}' -f (Get-Random -Maximum 16) }) | npx wrangler secret put PASSWORD_PEPPER
   ```
   > ⚠️ **ห้ามเปลี่ยน PASSWORD_PEPPER หลังใช้งานจริง** ไม่อย่างนั้นรหัสผ่านทุกบัญชีจะใช้ไม่ได้ (ถ้าเกิดขึ้น ให้ตั้งรหัสใหม่ด้วย `cfSetUser`)

5. **Deploy**
   ```powershell
   npm run deploy
   ```
   ระบบจะแสดง URL เช่น `https://commission-dashboard.<ชื่อ>.workers.dev`

6. **ตั้งค่า Apps Script** (โปรเจกต์เดิมที่มี Code.gs)
   1. สร้างไฟล์ใหม่ชื่อ `Sync` แล้ววางเนื้อหาจาก `apps-script/Sync.gs`
   2. ไปที่ Project Settings → Script Properties แล้วเพิ่ม 2 ค่า
      - `CF_BASE_URL` = URL จากขั้นที่ 5
      - `CF_SYNC_SECRET` = ค่า `$sync` จากขั้นที่ 4
   3. รันฟังก์ชันต่อไปนี้ตามลำดับ ครั้งแรกระบบจะขอสิทธิ์เชื่อมต่อภายนอก ให้กดอนุญาต
      1. `syncNow`: อัปโหลดข้อมูล (ดูขนาดและเวลาที่ใช้ได้ใน Log)
      2. `migrateUsersToCloudflare`: ย้ายบัญชี Admin/Approver/บัญชี พร้อมรหัสผ่านปัจจุบัน
      3. `migrateApprovalsToCloudflare`: ย้ายชีต ApproveStatus เข้า D1
      4. `setupCloudflareSync`: ตั้งให้ sync อัตโนมัติทุก 10 นาที
   4. ใช้ `cfStatus` ตรวจสอบได้ตลอดว่าข้อมูลล่าสุดขึ้นเมื่อไร มีผู้ใช้ใครบ้าง

7. **เปลี่ยนรหัสผ่านทุกบัญชี** เพราะรหัสเดิมเคยเขียนไว้ใน Code.gs เปลี่ยนได้จากเมนู ⚙ ในหน้าเว็บ หรือรัน `cfSetUser('รหัส', 'approver', 'รหัสใหม่')` ใน Apps Script
   - ลบบัญชีที่ไม่ใช้ด้วย `cfRemoveUser('ACC')`
   - หลังย้ายเสร็จควรลบรหัสผ่านออกจาก Code.gs ด้วย (`APPROVERS`, `ADMIN_USERS`, `ACCOUNT_USERS`)

## ช่วงรันคู่ขนาน

- **เมื่อรัน `migrateApprovalsToCloudflare` แล้ว ให้อนุมัติและแก้วันที่ส่งของในระบบใหม่เท่านั้น** เพราะสิ่งที่บันทึกในระบบใหม่จะคัดลอกกลับลงชีตให้ระบบเดิมเห็น แต่สิ่งที่บันทึกในระบบเดิมจะไม่ถูกส่งขึ้น D1
- ถ้าเผลอบันทึกในระบบเดิม ให้รัน `migrateApprovalsToCloudflare` ใหม่ ซึ่งจะเขียนทับ D1 ด้วยข้อมูลจากชีต (รอให้ sync ทุก 10 นาทีทำงานไปก่อนอย่างน้อยหนึ่งรอบ เพื่อไม่ให้รายการที่ยังไม่ได้คัดลอกกลับหาย)
- เทียบยอดหน้า Commission ของทั้งสองระบบ 1–2 งวด ถ้าตรงกันแล้วค่อยเลิกใช้ URL เดิม

## แก้ไขระบบในอนาคต

| อยากแก้ | ทำที่ | แล้วรัน |
|---|---|---|
| สูตร/กฎคอมมิชชัน | `../Code.gs` | `npm test` แล้ว `npm run deploy` (และวาง Code.gs ใน Apps Script ด้วย ถ้าแก้ส่วนที่ Sync.gs ใช้) |
| หน้าตา UI | `../index.html` | `npm run deploy` |
| อัตราคอมพนักงาน | ชีต EmpRate | ไม่ต้องทำอะไร ระบบจะ sync ภายใน 10 นาที |
| อัปเดตข้อมูลทันที | รัน `syncNow` ใน Apps Script | ผู้ใช้กดรีเฟรชหน้า |

ถ้าเพิ่มฟังก์ชันใหม่ใน Code.gs ที่หน้าเว็บเรียกผ่าน `google.script.run` ต้องเพิ่มชื่อฟังก์ชันใน `web/gas-shim.js` และ `web/engine-postlude.js` ด้วย

## ทดสอบบนเครื่อง

```powershell
npm test                                  # เทสต์ตัวคำนวณ
npm run db:migrate:local
npm run dev                               # http://127.0.0.1:8787 (ต้องมีไฟล์ .dev.vars ที่มี SYNC_SECRET และ PASSWORD_PEPPER)
node test/e2e-local.mjs                   # เทสต์ API ทั้งชุด (รันในอีกหน้าต่าง)
```

## ขีดจำกัดของแพ็กเกจฟรีที่เกี่ยวข้อง

- **KV:** เขียนได้ 1,000 ครั้งต่อวัน (sync ทุก 10 นาทีเขียนได้มากสุด 144 ครั้ง) และ snapshot หลังบีบอัดต้องไม่เกิน 25MB (`syncNow` จะแจ้งขนาดให้ดู)
- **Apps Script บัญชีฟรี:** trigger รวมกันทำงานได้ 90 นาทีต่อวัน รอบที่ข้อมูลไม่เปลี่ยนใช้เวลาเพียงไม่กี่วินาที
- **D1:** 5 ล้าน row reads ต่อวัน ผู้ใช้ 4 คนใช้ไม่ถึง
