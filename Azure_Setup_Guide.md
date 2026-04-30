# คู่มือการตั้งค่าระบบ Microsoft Teams API (Azure Portal)

ระบบนัดหมายการประชุมนี้ใช้ Microsoft Graph API ในการสร้างห้องประชุมอัตโนมัติ 
> ⚠️ **ข้อจำกัดสำคัญ:** ไมโครซอฟท์ **ไม่อนุญาต** ให้ใช้บัญชีส่วนตัว (เช่น @hotmail.com, @gmail.com) ในการสร้างลิงก์ Teams ผ่าน API คุณจำเป็นต้องใช้ **บัญชีองค์กร/โรงเรียน** หรือ **สมัคร Microsoft 365 Developer Program (ฟรี)** เพื่อสร้างอีเมลจำลองสำหรับนักพัฒนา

---

## ขั้นตอนที่ 1: การเตรียมบัญชีเพื่อเข้าใช้งาน Azure (สำคัญมาก)

**หากคุณยังไม่มีอีเมลองค์กร ให้ทำตามขั้นตอนนี้เพื่อรับอีเมลฟรี:**
1. ไปที่เว็บไซต์ [Microsoft 365 Developer Program](https://developer.microsoft.com/en-us/microsoft-365/dev-program)
2. กดปุ่ม **Join now** และล็อกอินด้วยบัญชี Microsoft ปัจจุบันของคุณ
3. กรอกข้อมูลเพื่อสร้างโปรไฟล์ Developer (ประเทศ, ชื่อบริษัทตั้งเองได้เลย)
4. เลือกระบบแบบ **Instant Sandbox**
5. สร้างชื่อแอดมินและโดเมน คุณจะได้รับอีเมลองค์กรจำลอง เช่น `admin@yourname.onmicrosoft.com`
6. นำอีเมลใหม่ที่เพิ่งได้มานี้ ไปล็อกอินเข้าที่ [Azure Portal](https://portal.azure.com/)

---

## ขั้นตอนที่ 2: การลงทะเบียน App (App Registrations)

1. เมื่อล็อกอินเข้า [Azure Portal](https://portal.azure.com/) ด้วยอีเมลระดับองค์กรแล้ว ให้ค้นหาและเข้าไปที่ **"Microsoft Entra ID"** (หรือ Azure Active Directory)
2. ที่เมนูด้านซ้าย เลือก **App registrations** -> กด **+ New registration**
3. ตั้งชื่อแอปพลิเคชัน เช่น `TeamMeetingApp`
4. ในส่วน Supported account types เลือกอันแรก **(Accounts in this organizational directory only)**
5. ในส่วน Redirect URI ให้เลือก **Web** และใส่ URL ต่อไปนี้:
   `https://oauth.pstmn.io/v1/callback` *(เราจะใช้ Postman เพื่อดึง Token ครั้งแรก)*
6. กดปุ่ม **Register**

---

## ขั้นตอนที่ 3: จดบันทึกค่า ID และสร้าง Secret Key

1. เมื่อ Register เสร็จ จะอยู่ในหน้า Overview ของแอป ให้ **คัดลอก** 2 ค่าต่อไปนี้เก็บไว้:
   - **Application (client) ID**
   - **Directory (tenant) ID**
2. ไปที่เมนูด้านซ้าย เลือก **Certificates & secrets**
3. คลิก **+ New client secret**
4. ตั้งชื่อ Description เช่น `MeetingKey` และเลือกหมดอายุตามต้องการ แล้วกด **Add**
5. **คัดลอกค่า Value** ในคอลัมน์ Value (ไม่ใช่ Secret ID) เก็บไว้ *(ข้อควรระวัง: ค่านี้จะแสดงเพียงครั้งเดียวเท่านั้น ถ้าลืมต้องสร้างใหม่)*

---

## ขั้นตอนที่ 4: ตั้งค่า API Permissions (การอนุญาตสิทธิ์)

1. ไปที่เมนูด้านซ้าย เลือก **API permissions**
2. กด **+ Add a permission** -> เลือก **Microsoft Graph** -> เลือก **Delegated permissions**
3. พิมพ์ค้นหาและ **ติ๊กถูก** ในช่องต่อไปนี้:
   - `OnlineMeetings.ReadWrite` (ใช้เพื่อสร้างห้องประชุม)
   - `offline_access` (สำคัญมาก: ใช้สำหรับขอ Refresh Token ในการต่ออายุอัตโนมัติ)
4. กด **Add permissions**
5. ⚠️ **สำคัญ:** ถ้าปุ่ม **"Grant admin consent for [ชื่อบริษัท]"** สามารถกดได้ ให้กดและยืนยันด้วยครับ

---

## ขั้นตอนที่ 5: การดึง Refresh Token (ทำครั้งเดียวผ่าน Postman)

เนื่องจากการใช้งาน API สร้างลิงก์ประชุมเป็นสิทธิ์ที่ต้องผูกกับผู้ใช้ เราจึงต้องทำ Authorization ด้วยตัวเอง 1 ครั้งเพื่อให้ได้ `Refresh Token` สำหรับนำไปใส่ใน Apps Script

const MS_TENANT_ID ='572cb086-36bb-4eef-85cb-959e0eb784b6'
const MS_CLIENT_ID ='41237ba3-4d66-474b-a783-c2467bc3ced2'
const MS_CLIENT_SECRET ='lfF8Q~-ImB~9hpVlfMpLnITQxcdxfEjWmQCDkcUx'
const MS_REFRESH_TOKEN =''


1. โหลดและเปิดโปรแกรม **Postman** สร้าง Request ใหม่ ไปที่แถบ **Authorization**
2. ตั้งค่า Type เป็น **OAuth 2.0**
3. เลื่อนลงมาตั้งค่า **Configure New Token** ดังนี้:
   - **Token Name:** Teams Token
   - **Grant Type:** Authorization Code
   - **Callback URL:** `https://oauth.pstmn.io/v1/callback`
   - **Auth URL:** `https://login.microsoftonline.com/[ใส่ Tenant ID ของคุณ]/oauth2/v2.0/authorize`
   - **Access Token URL:** `https://login.microsoftonline.com/[ใส่ Tenant ID ของคุณ]/oauth2/v2.0/token`
   - **Client ID:** `[ใส่ Client ID ของคุณ]`
   - **Client Secret:** `[ใส่ Client Secret ของคุณ]`
   - **Scope:** `offline_access OnlineMeetings.ReadWrite`
4. กดปุ่ม **Get New Access Token**
5. ระบบจะเด้งให้คุณล็อกอินอีเมล ให้ล็อกอินด้วยอีเมลองค์กร (`...onmicrosoft.com`) และกดยอมรับสิทธิ์ (Accept)
6. เมื่อได้หน้าต่าง Token กลับมา เลื่อนลงไปดูที่ **refresh_token** คัดลอกข้อความยาวๆ นั้นเก็บไว้

---

## ขั้นตอนที่ 6: นำข้อมูลทั้งหมดไปใส่ใน Google Apps Script

เปิดไฟล์โปรเจกต์ Google Apps Script ของคุณ:
1. ไปที่เมนูฟันเฟือง (ตั้งค่าโครงการ / Project Settings)
2. เลื่อนลงมาที่ **คุณสมบัติของสคริปต์ (Script Properties)**
3. กด **+ เพิ่มคุณสมบัติสคริปต์** แล้วใส่ค่าที่คุณจดไว้ทั้งหมดให้ครบถ้วน 4 ตัว ดังนี้:
   - `MS_TENANT_ID` = [ใส่ Tenant ID]
   - `MS_CLIENT_ID` = [ใส่ Client ID]
   - `MS_CLIENT_SECRET` = [ใส่ Client Secret Value]
   - `MS_REFRESH_TOKEN` = [ใส่ Refresh Token ที่ได้จาก Postman]
4. กด **บันทึกคุณสมบัติของสคริปต์**

🎉 **เสร็จสิ้น!** ตอนนี้ระบบ Google Apps Script ของคุณพร้อมที่จะสร้างลิงก์การประชุม Microsoft Teams ได้อัตโนมัติแล้วครับ
