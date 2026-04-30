// ==========================================
// การตั้งค่าเริ่มต้น (Configuration)
// ==========================================
const SPREADSHEET_ID = '1QjCqgFyvIvx-kKyqJe6aPSysoUZmtJHUmzD7I1_MMdY'; // เช่น '1A2B3C4D5E...'
const SHEET_NAME = 'Meetings'; // ชื่อ Sheet ที่ต้องการบันทึกข้อมูล
const CONTACTS_SHEET_NAME = 'Contacts'; // ชื่อ Sheet สำหรับเก็บข้อมูลรายชื่อบุคคล
const TIMEZONE = 'Asia/Bangkok';

const MS_TENANT_ID ='572cb086-36bb-4eef-85cb-959e0eb784b6'
const MS_CLIENT_ID ='41237ba3-4d66-474b-a783-c2467bc3ced2'
const MS_CLIENT_SECRET ='lfF8Q~-ImB~9hpVlfMpLnITQxcdxfEjWmQCDkcUx'
const MS_REFRESH_TOKEN =''

// ==========================================
// ส่วนที่ 1: API Endpoint (GET/POST) สำหรับ External HTML
// ==========================================
function doPost(e) {
  try {
    let data;
    // รองรับการส่งข้อมูลแบบ JSON string (text/plain เลี่ยง CORS) หรือ x-www-form-urlencoded
    if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else {
      data = e.parameter;
    }

    if (data.action === 'createMeeting') {
      const result = processMeetingRequest(data);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    } else if (data.action === 'createContact') {
      const result = createContact(data);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    return ContentService.createTextOutput(JSON.stringify({success: false, error: "Unknown action"}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({success: false, error: err.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  // ใช้สำหรับดึงข้อมูล (เช่น getMeetings)
  const action = (e && e.parameter) ? e.parameter.action : null;
  
  if (action === 'getMeetings') {
    const result = getMeetings();
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } else if (action === 'getContacts') {
    const result = getContacts();
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  return ContentService.createTextOutput(JSON.stringify({success: false, message: "API is working. Please provide valid action."}))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// ส่วนที่ 2: Logic หลัก
// ==========================================
function processMeetingRequest(data) {
  try {
    // 1. คำนวณเวลา (Timezone ตามที่ตั้งใน appsscript.json คือ Asia/Bangkok)
    const startTime = new Date(data.startDatetime);
    const endTime = new Date(startTime.getTime() + parseInt(data.duration) * 60000);
    
    // 2. สร้าง Teams Meeting ผ่าน Graph API
    const meetingResult = createTeamsMeeting(data.subject, startTime, endTime);
    
    // 3. บันทึกลง Google Sheets
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    const timestamp = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    const formattedStart = Utilities.formatDate(startTime, TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    const formattedEnd = Utilities.formatDate(endTime, TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    
    // โครงสร้าง Column: Timestamp, Subject, Start Time, End Time, Emails, Teams Link, Status
    sheet.appendRow([
      timestamp, 
      data.subject, 
      formattedStart, 
      formattedEnd, 
      data.emails, 
      meetingResult.joinWebUrl, 
      "Scheduled"
    ]);
    
    // 4. สร้าง Trigger เพื่อส่งอีเมลก่อนเริ่มประชุม 5 นาที
    const triggerTime = new Date(startTime.getTime() - 5 * 60000);
    
    if (triggerTime > new Date()) {
       // ถ้าเวลาที่จะ Trigger อยู่ในอนาคต
       const trigger = ScriptApp.newTrigger('sendReminderEmailTrigger')
         .timeBased()
         .at(triggerTime)
         .create();
         
       // เก็บข้อมูลสำหรับการส่งอีเมลไว้ใน Properties อ้างอิงด้วย Trigger ID
       const triggerData = {
         subject: data.subject,
         emails: data.emails,
         link: meetingResult.joinWebUrl,
         startTime: formattedStart
       };
       PropertiesService.getScriptProperties().setProperty('TRIGGER_' + trigger.getUniqueId(), JSON.stringify(triggerData));
    } else {
       // ถ้าใกล้อีกไม่ถึง 5 นาที จะเริ่มประชุมแล้ว ให้ส่งอีเมลทันที
       sendEmail(data.subject, data.emails, meetingResult.joinWebUrl, formattedStart);
    }
    
    return { success: true, link: meetingResult.joinWebUrl };
    
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getMeetings() {
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, data: [] };
    
    const meetings = [];
    // เริ่มจากแถวสุดท้ายไปหาแถวแรก (ไม่เอา Header) เพื่อให้รายการใหม่สุดอยู่บน
    for (let i = data.length - 1; i >= 1; i--) {
      meetings.push({
        timestamp: data[i][0],
        subject: data[i][1],
        startTime: data[i][2],
        endTime: data[i][3],
        emails: data[i][4],
        link: data[i][5],
        status: data[i][6]
      });
    }
    return { success: true, data: meetings };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

// ==========================================
// ส่วนที่ 3: Microsoft Graph API & Token Management
// ==========================================
function getMSToken() {
  const props = PropertiesService.getScriptProperties();
  const tenantId = props.getProperty('MS_TENANT_ID');
  const clientId = props.getProperty('MS_CLIENT_ID');
  const clientSecret = props.getProperty('MS_CLIENT_SECRET');
  let refreshToken = props.getProperty('MS_REFRESH_TOKEN');
  
  if (!refreshToken) {
    throw new Error("ไม่พบ Refresh Token ใน Script Properties กรุณาตั้งค่าก่อนใช้งาน");
  }

  const tokenUrl = `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`;
  
  const payload = {
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: 'refresh_token',
    refresh_token: refreshToken
  };
  
  const options = {
    method: 'post',
    payload: payload,
    muteHttpExceptions: true
  };
  
  const response = UrlFetchApp.fetch(tokenUrl, options);
  const result = JSON.parse(response.getContentText());
  
  if (result.error) {
    throw new Error("Token Refresh Error: " + result.error_description);
  }
  
  // อัปเดต Refresh Token ใหม่เก็บไว้ (บางครั้ง MS จะเปลี่ยน Refresh Token ให้ใหม่)
  if (result.refresh_token) {
    props.setProperty('MS_REFRESH_TOKEN', result.refresh_token);
  }
  
  return result.access_token;
}

function createTeamsMeeting(subject, startTime, endTime) {
  const token = getMSToken();
  const url = "https://graph.microsoft.com/v1.0/me/onlineMeetings";
  
  // Graph API ต้องการเวลามาตรฐาน UTC เสมอ
  const payload = {
    startDateTime: startTime.toISOString(),
    endDateTime: endTime.toISOString(),
    subject: subject
  };
  
  const options = {
    method: 'post',
    headers: {
      "Authorization": "Bearer " + token,
      "Content-Type": "application/json"
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  
  const response = UrlFetchApp.fetch(url, options);
  const result = JSON.parse(response.getContentText());
  
  if (response.getResponseCode() !== 201 && response.getResponseCode() !== 200) {
    throw new Error("Graph API Error: " + response.getContentText());
  }
  
  return result;
}

// ==========================================
// ส่วนที่ 4: Email System และ Trigger
// ==========================================
function sendReminderEmailTrigger(e) {
  const triggerId = e.triggerUid;
  const props = PropertiesService.getScriptProperties();
  const dataStr = props.getProperty('TRIGGER_' + triggerId);
  
  if (dataStr) {
    const data = JSON.parse(dataStr);
    
    // ส่งอีเมล
    sendEmail(data.subject, data.emails, data.link, data.startTime);
    
    // ลบข้อมูลขยะออกจาก Properties
    props.deleteProperty('TRIGGER_' + triggerId);
    
    // ลบ Trigger ตัวเองทิ้งหลังจากทำงานเสร็จ เพื่อไม่ให้รก
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getUniqueId() === triggerId) {
        ScriptApp.deleteTrigger(triggers[i]);
        break;
      }
    }
  }
}

function sendEmail(subject, emails, link, startTime) {
  // ตกแต่ง Email ให้สวยงาม
  const htmlBody = `
    <div style="font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color: #334155; max-width: 600px; margin: 0 auto; border: 1px solid #e2e8f0; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);">
      <div style="background-color: #f0f9ff; padding: 24px; text-align: center; border-bottom: 1px solid #e2e8f0;">
        <h2 style="color: #0369a1; margin: 0; font-size: 24px;">แจ้งเตือนการประชุม Teams</h2>
      </div>
      <div style="padding: 32px 24px;">
        <p style="font-size: 16px; margin-bottom: 16px;">สวัสดีครับ/ค่ะ,</p>
        <p style="font-size: 16px; margin-bottom: 8px;">การประชุม <strong>${subject}</strong> กำลังจะเริ่มขึ้นในอีก 5 นาที</p>
        <p style="font-size: 16px; color: #64748b; margin-bottom: 32px;">📅 เวลา: ${startTime} (Asia/Bangkok)</p>
        <div style="text-align: center; margin: 40px 0;">
          <a href="${link}" style="background-color: #0ea5e9; color: white; padding: 14px 28px; text-decoration: none; border-radius: 8px; font-weight: 600; font-size: 16px; display: inline-block;">เข้าร่วมการประชุม Teams</a>
        </div>
        <p style="font-size: 14px; color: #94a3b8; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 16px; margin-top: 32px;">ระบบแจ้งเตือนอัตโนมัติ</p>
      </div>
    </div>
  `;
  
  // แปลงลิสต์อีเมลที่ใช้คอมม่าคั่นให้เป็น array เพื่อลบช่องว่างส่วนเกิน
  const emailList = emails.split(',').map(e => e.trim()).join(',');
  
  GmailApp.sendEmail(emailList, `แจ้งเตือนการประชุม: ${subject}`, "กรุณาเปิดอีเมลนี้ด้วยโปรแกรมที่รองรับ HTML เพื่อดูรายละเอียด", {
    htmlBody: htmlBody
  });
}

// ==========================================
// ส่วนที่ 5: การจัดการรายชื่อบุคคล (Contacts)
// ==========================================
function createContact(data) {
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CONTACTS_SHEET_NAME);
    if (!sheet) {
      return { success: false, error: "ไม่พบ Sheet ชื่อ '" + CONTACTS_SHEET_NAME + "' กรุณาสร้าง Sheet นี้ใน Google Sheets (คอลัมน์: Timestamp, Name, Email, Position, Group)" };
    }
    const timestamp = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    sheet.appendRow([
      timestamp,
      data.name,
      data.email,
      data.position || "",
      data.group || ""
    ]);
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getContacts() {
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CONTACTS_SHEET_NAME);
    if (!sheet) {
      return { success: true, data: [] }; // คืนค่าว่างถ้ายังไม่มี Sheet
    }
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, data: [] };
    
    const contacts = [];
    // ดึงข้อมูลย้อนหลังเพื่อให้คนเพิ่มใหม่ขึ้นก่อน
    for (let i = data.length - 1; i >= 1; i--) { 
      contacts.push({
        timestamp: data[i][0],
        name: data[i][1],
        email: data[i][2],
        position: data[i][3],
        group: data[i][4]
      });
    }
    return { success: true, data: contacts };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

// ==========================================
// ส่วนที่ 6: เครื่องมือติดตั้ง (Setup)
// ==========================================
function setupSheets() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    
    // สร้างหรืออัปเดตชีต Meetings
    let meetingsSheet = ss.getSheetByName(SHEET_NAME);
    if (!meetingsSheet) {
      meetingsSheet = ss.insertSheet(SHEET_NAME);
    }
    // จัดทำ Header สำหรับ Meetings (ถ้ายังไม่มีข้อมูล)
    if (meetingsSheet.getLastRow() === 0) {
      meetingsSheet.appendRow(["Timestamp", "Subject", "Start Time", "End Time", "Emails", "Teams Link", "Status"]);
      meetingsSheet.getRange("A1:G1").setFontWeight("bold").setBackground("#f3f4f6").setHorizontalAlignment("center");
      meetingsSheet.setFrozenRows(1);
      meetingsSheet.setColumnWidth(2, 250); // Subject
      meetingsSheet.setColumnWidth(5, 300); // Emails
    }
    
    // สร้างหรืออัปเดตชีต Contacts
    let contactsSheet = ss.getSheetByName(CONTACTS_SHEET_NAME);
    if (!contactsSheet) {
      contactsSheet = ss.insertSheet(CONTACTS_SHEET_NAME);
    }
    // จัดทำ Header สำหรับ Contacts (ถ้ายังไม่มีข้อมูล)
    if (contactsSheet.getLastRow() === 0) {
      contactsSheet.appendRow(["Timestamp", "Name", "Email", "Position", "Group"]);
      contactsSheet.getRange("A1:E1").setFontWeight("bold").setBackground("#e0f2fe").setHorizontalAlignment("center");
      contactsSheet.setFrozenRows(1);
      contactsSheet.setColumnWidth(2, 200); // Name
      contactsSheet.setColumnWidth(3, 250); // Email
    }
    
    return "ติดตั้ง Sheets สำหรับ TeamMeeting สำเร็จเรียบร้อยแล้ว! (ชีต '" + SHEET_NAME + "' และ '" + CONTACTS_SHEET_NAME + "')";
  } catch(e) {
    return "เกิดข้อผิดพลาดในการตั้งค่า: " + e.message + " (กรุณาตรวจสอบว่าใส่ SPREADSHEET_ID ถูกต้องหรือไม่)";
  }
}
