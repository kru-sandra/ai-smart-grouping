// ==========================================
// AI SMART GROUPING - COMPLETE APPS SCRIPT
// Google Sheets + Registration API + Admin Dashboard
// ==========================================

const SHEET_HEADERS = {
  Participants: ["Timestamp","ParticipantID","FullName","AgeRange","PhoneSkill","ComputerSkill","AITools","AILevel","Occupation","OccupationOther","LearningGoals","GoalOther","Expectation","Concerns","Device","HelpStyle","Consent","Status"],
  Groups: ["GroupID","GroupName","Theme","MemberCount","Notes"],
  Results: ["RunID","ParticipantID","FullName","GroupID","GroupName","Reason","Published","CreatedAt"],
  Settings: ["Setting","Value","Description"]
};

function setupSmartGroupingSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.entries(SHEET_HEADERS).forEach(([name, headers]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setBackground("#5145CD")
      .setFontColor("#FFFFFF")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
    sheet.setTabColor("#5145CD");
    sheet.autoResizeColumns(1, headers.length);
  });

  const settings = ss.getSheetByName("Settings");
  if (settings.getLastRow() < 2) {
    settings.getRange(2, 1, 4, 3).setValues([
      ["GROUP_COUNT", 4, "จำนวนกลุ่มที่ต้องการ"],
      ["PARTICIPANTS_PER_GROUP", 5, "จำนวนสมาชิกเป้าหมายต่อกลุ่ม"],
      ["GROUPING_METHOD", "BALANCED", "วิธีจัดกลุ่ม"],
      ["RESULT_PUBLISHED", false, "สถานะการเผยแพร่ผล"]
    ]);
  }
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert("สร้างโครงสร้าง AI Smart Grouping เรียบร้อยแล้ว");
}

// เปิดหน้า Admin ด้วย URL: .../exec?page=admin
function doGet(e) {
  if (e && e.parameter && e.parameter.page === "admin") {
    return HtmlService.createHtmlOutputFromFile("Admin")
      .setTitle("AI Smart Grouping - Admin")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  }
  if (e && e.parameter && e.parameter.page === "results") {
    return HtmlService.createHtmlOutputFromFile("Results")
      .setTitle("ผลการจัดกลุ่มผู้เรียน - AI Smart Grouping")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  }
  return ContentService.createTextOutput(JSON.stringify({
    success: true,
    message: "AI Smart Grouping API is ready",
    version: "3.0"
  })).setMimeType(ContentService.MimeType.JSON);
}

// รับข้อมูลจากแบบฟอร์ม GitHub Pages
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("ไม่พบข้อมูลที่ส่งมาจากเว็บไซต์");
    }

    const data = JSON.parse(e.postData.contents);
    if (!data.submissionId || !data.fullName || !data.ageRange ||
        !data.occupation || !data.phoneSkill || !data.computerSkill ||
        !data.aiLevel || !data.expectation || data.consent !== true) {
      throw new Error("กรุณากรอกข้อมูลที่จำเป็นให้ครบ");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Participants");
    if (!sheet) throw new Error("ไม่พบชีต Participants");

    const props = PropertiesService.getScriptProperties();
    const key = "SUBMISSION_" + data.submissionId;
    const existingID = props.getProperty(key);
    if (existingID) {
      return jsonOutput_({success:true, duplicate:true, participantID:existingID, message:"ข้อมูลนี้ถูกบันทึกแล้ว"});
    }

    const participantID = "P" + Utilities.getUuid().substring(0,8).toUpperCase();
    const aiTools = Array.isArray(data.aiTools) ? data.aiTools.join(", ") : "";
    const learningGoals = Array.isArray(data.learningGoals) ? data.learningGoals.join(", ") : "";

    sheet.appendRow([
      new Date(), participantID, data.fullName, data.ageRange,
      data.phoneSkill, data.computerSkill, aiTools, data.aiLevel,
      data.occupation, data.occupationOther || "", learningGoals,
      data.goalOther || "", data.expectation, data.concerns || "",
      data.device || "", data.helpStyle || "", true, "NEW"
    ]);
    SpreadsheetApp.flush();
    props.setProperty(key, participantID);
    return jsonOutput_({success:true, duplicate:false, participantID:participantID, message:"บันทึกข้อมูลสำเร็จ"});
  } catch (err) {
    return jsonOutput_({success:false, message:err.message});
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ตั้งรหัสผ่านผู้ดูแล 1 ครั้งจาก Apps Script editor
function setAdminPassword() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    "ตั้งรหัสผ่าน Admin",
    "กรอกรหัสผ่านอย่างน้อย 12 ตัวอักษร (อย่าใช้รหัสผ่านบัญชี Google)",
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const password = response.getResponseText();
  if (!password || password.length < 12) {
    ui.alert("รหัสผ่านต้องมีอย่างน้อย 12 ตัวอักษร");
    return;
  }
  PropertiesService.getScriptProperties().setProperty("ADMIN_PASSWORD_HASH", hashAdminPassword_(password));
  ui.alert("ตั้งรหัสผ่าน Admin เรียบร้อยแล้ว");
}

function hashAdminPassword_(password) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function requireAdmin_(password) {
  const saved = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD_HASH");
  if (!saved) throw new Error("ยังไม่ได้ตั้งรหัสผ่าน Admin กรุณารัน setAdminPassword() ก่อน");
  if (!password || hashAdminPassword_(password) !== saved) throw new Error("รหัสผ่านผู้ดูแลไม่ถูกต้อง");
}

function adminCheckPassword(password) {
  try {
    requireAdmin_(password);
    return true;
  } catch (err) {
    return false;
  }
}

function adminGetDashboard(password) {
  requireAdmin_(password);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Participants");
  const settings = readSettings_();
  const values = sheet.getDataRange().getValues();
  const participants = values.slice(1).filter(r => r[1] && (r[16] === true || String(r[16]).toLowerCase() === "true")).map(r => ({
    timestamp: r[0] instanceof Date ? r[0].toISOString() : String(r[0] || ""),
    participantID: String(r[1] || ""),
    fullName: String(r[2] || ""),
    ageRange: String(r[3] || ""),
    phoneSkill: String(r[4] || ""),
    computerSkill: String(r[5] || ""),
    aiTools: String(r[6] || ""),
    aiLevel: String(r[7] || ""),
    occupation: String(r[8] || ""),
    occupationOther: String(r[9] || ""),
    learningGoals: String(r[10] || ""),
    goalOther: String(r[11] || ""),
    expectation: String(r[12] || ""),
    concerns: String(r[13] || ""),
    device: String(r[14] || ""),
    helpStyle: String(r[15] || ""),
    consent: String(r[16]) === "true" || r[16] === true,
    status: String(r[17] || "")
  }));

  const resultSheet = ss.getSheetByName("Results");
  const resultValues = resultSheet.getDataRange().getValues().slice(1).filter(r => r[0]);
  let latestRun = "";
  if (resultValues.length) latestRun = String(resultValues[resultValues.length - 1][0]);
  const groupsMap = {};
  resultValues.filter(r => String(r[0]) === latestRun).forEach(r => {
    const id = String(r[3]);
    if (!groupsMap[id]) groupsMap[id] = {groupID:id, groupName:String(r[4]), members:[]};
    const p = participants.find(x => x.participantID === String(r[1]));
    groupsMap[id].members.push({
      fullName:String(r[2]),
      occupation:p ? p.occupation : "",
      aiLevel:p ? p.aiLevel : ""
    });
  });

  return {
    participants: participants,
    groupCount: settings.GROUP_COUNT || 4,
    perGroup: settings.PARTICIPANTS_PER_GROUP || 5,
    groups: Object.keys(groupsMap).sort().map(k => groupsMap[k])
  };
}

function adminCreateBalancedGroups(password) {
  requireAdmin_(password);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const participantSheet = ss.getSheetByName("Participants");
    const values = participantSheet.getDataRange().getValues();
    const people = values.slice(1).filter(r => r[1])
      .map(r => ({
        id:String(r[1]), age:String(r[3] || ""), phone:String(r[4] || ""),
        computer:String(r[5] || ""), aiTools:String(r[6] || ""), ai:String(r[7] || ""),
        occupation:String(r[8] || ""), device:String(r[14] || ""),
        goals:String(r[10] || "")
      }));

    const settings = readSettings_();
    const groupCount = Number(settings.GROUP_COUNT || 4);
    const perGroup = Number(settings.PARTICIPANTS_PER_GROUP || 5);
    if (people.length < groupCount) throw new Error("จำนวนผู้เรียนยังไม่เพียงพอสำหรับจำนวนกลุ่มที่ตั้งไว้");
    if (people.length > groupCount * perGroup) throw new Error("มีผู้เรียน " + people.length + " คน เกินความจุ " + (groupCount * perGroup) + " คน กรุณาปรับจำนวนกลุ่มหรือจำนวนสมาชิกต่อกลุ่ม");
    if (!PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY")) {
      throw new Error("ยังไม่ได้ตั้งค่า Gemini API Key กรุณารัน setGeminiApiKey() ใน Apps Script ก่อน");
    }

    const aiResult = askGeminiForBalancedGroups_(people, groupCount, perGroup);
    const runId = "RUN-" + Utilities.getUuid().substring(0,8).toUpperCase();
    const groupSheet = ss.getSheetByName("Groups");
    if (groupSheet.getLastRow() > 1) groupSheet.getRange(2,1,groupSheet.getLastRow()-1,5).clearContent();
    const resultSheet = ss.getSheetByName("Results");
    const now = new Date();
    const groupRows = [];
    const resultRows = [];
    const groups = aiResult.groups.map((g,i) => {
      const members = g.memberIDs.map(id => {
        const p = people.find(x => x.id === id);
        if (!p) throw new Error("AI ส่งรหัสผู้เรียนที่ไม่มีอยู่จริง: " + id);
        return p;
      });
      return {id:"G"+(i+1),name:"กลุ่ม "+(i+1),reason:g.reason || "AI กระจายทักษะและอุปกรณ์ให้สมดุล",members:members};
    });

    groups.forEach(g => {
      groupRows.push([g.id,g.name,"AI Balanced",g.members.length,g.reason]);
      g.members.forEach(m => resultRows.push([
        runId,m.id,getParticipantName_(m.id, values),g.id,g.name,g.reason,false,now
      ]));
    });
    if (groupRows.length) groupSheet.getRange(2,1,groupRows.length,5).setValues(groupRows);
    if (resultRows.length) resultSheet.getRange(resultSheet.getLastRow()+1,1,resultRows.length,8).setValues(resultRows);
    // รอบใหม่ต้องรอผู้ดูแลอนุมัติก่อนเผยแพร่
    const settingsSheet = ss.getSheetByName("Settings");
    const settingRows = settingsSheet.getDataRange().getValues();
    for (let si=1; si<settingRows.length; si++) {
      if (String(settingRows[si][0]) === "RESULT_PUBLISHED") {
        settingsSheet.getRange(si+1,2).setValue(false);
        break;
      }
    }
    SpreadsheetApp.flush();

    return {
      runId:runId,
      groups:groups.map(g=>({
        groupID:g.id,groupName:g.name,reason:g.reason,
        members:g.members.map(m=>({
          participantID:m.id,fullName:getParticipantName_(m.id, values),
          occupation:m.occupation,aiLevel:m.ai,phoneSkill:m.phone,
          computerSkill:m.computer,device:m.device
        }))
      }))
    };
  } finally {
    lock.releaseLock();
  }
}

// เก็บ Gemini API Key ใน Script Properties ไม่แสดงบนหน้าเว็บไซต์
function setGeminiApiKey() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt("ตั้งค่า Gemini API Key", "วาง API Key จาก Google AI Studio (จะเก็บเป็น Script Property)", ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const key = response.getResponseText().trim();
  if (!key || key.length < 20) {
    ui.alert("API Key ไม่ถูกต้อง กรุณาตรวจสอบแล้วลองอีกครั้ง");
    return;
  }
  PropertiesService.getScriptProperties().setProperty("GEMINI_API_KEY", key);
  ui.alert("บันทึก Gemini API Key แล้ว");
}

function askGeminiForBalancedGroups_(people, groupCount, perGroup) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!apiKey) throw new Error("ไม่พบ Gemini API Key ใน Script Properties");

  // เริ่มจากโมเดลหลัก และมีโมเดลสำรองหากบริการหนาแน่นชั่วคราว
  const models = ["gemini-3.8-flash", "gemini-3.5-flash"];
  const roster = people.map(p => ({
    id:p.id, ageRange:p.age, phoneSkill:p.phone, computerSkill:p.computer,
    aiExperience:p.ai, aiTools:p.aiTools, occupation:p.occupation, device:p.device
  }));
  const base = Math.floor(people.length / groupCount);
  const remainder = people.length % groupCount;
  const sizeGuide = Array.from({length:groupCount}, (_,i)=>base+(i<remainder?1:0));

  const prompt = [
    "คุณเป็นผู้เชี่ยวชาญด้านการจัดกลุ่มผู้เรียนสำหรับเวิร์กช็อป AI",
    "จัดผู้เรียนทั้งหมดให้ครบทุกคน คนละหนึ่งกลุ่ม ห้ามตกหล่น ห้ามซ้ำ และห้ามสร้างรหัสใหม่",
    "จัดทั้งหมด "+groupCount+" กลุ่ม โดยจำนวนสมาชิกต้องเท่ากับจำนวนต่อกลุ่มนี้ตามลำดับ: "+sizeGuide.join(", ")+" คน",
    "เป้าหมายคือสมดุลและคละกัน ไม่ใช่แค่สุ่ม: กระจายคนเก่ง AI และมือใหม่, ผู้ใช้คอมพิวเตอร์คล่องและผู้ใช้โทรศัพท์เป็นหลัก, ผู้มีและไม่มีประสบการณ์ AI, อาชีพและช่วงอายุที่หลากหลาย",
    "พิจารณาทุกปัจจัยร่วมกัน อย่าเหมารวมความสามารถจากอายุหรืออาชีพ และอย่าให้กลุ่มใดมีผู้เรียนระดับเดียวกันกระจุกตัว",
    "ถ้าบางทักษะมีจำนวนไม่พอแบ่งครบทุกกลุ่ม ให้กระจายให้ใกล้เคียงกันที่สุด และบอกข้อจำกัดตามจริงใน reason",
    "ก่อนตอบ ให้จำลองการจัดรอบแรก ตรวจความสมดุลของทุกกลุ่ม แล้วปรับสลับสมาชิกระหว่างกลุ่มซ้ำในขั้นวิเคราะห์จนการกระจายทักษะ AI โทรศัพท์ คอมพิวเตอร์ อุปกรณ์ อายุ และอาชีพดีขึ้น โดยรักษาจำนวนสมาชิกตามที่กำหนด",
    "ตอบเป็น JSON เท่านั้น รูปแบบ {groups:[{memberIDs:[\"รหัส\"],reason:\"เหตุผลภาษาไทยสั้นๆ\"}]}",
    "ข้อมูลผู้เรียน: "+JSON.stringify(roster)
  ].join("\n");

  let lastError = "";
  for (let m=0; m<models.length; m++) {
    const url = "https://generativelanguage.googleapis.com/v1beta/models/"+models[m]+":generateContent";
    const payload = {
      contents:[{parts:[{text:prompt}]}],
      generationConfig:{temperature:0.2,responseMimeType:"application/json"}
    };
    for (let attempt=0; attempt<3; attempt++) {
      let response;
      try {
        response = UrlFetchApp.fetch(url,{
          method:"post",contentType:"application/json",
          headers:{"x-goog-api-key":apiKey},
          payload:JSON.stringify(payload),muteHttpExceptions:true
        });
      } catch (err) {
        lastError = err.message || String(err);
        if (attempt<2) Utilities.sleep(1500*Math.pow(2,attempt));
        continue;
      }
      const status = response.getResponseCode();
      const body = response.getContentText();
      if (status>=200 && status<300) {
        try {
          const envelope=JSON.parse(body);
          const raw=envelope.candidates && envelope.candidates[0] &&
            envelope.candidates[0].content && envelope.candidates[0].content.parts &&
            envelope.candidates[0].content.parts.map(p=>p.text||"").join("");
          if (!raw) throw new Error("Gemini ไม่ส่งเนื้อหาผลลัพธ์กลับมา");
          const parsed=JSON.parse(raw);
          validateAIGroups_(parsed,people,groupCount,perGroup);
          return parsed;
        } catch (err) {
          lastError = "ผลลัพธ์จาก "+models[m]+" ไม่ถูกต้อง: "+err.message;
          break;
        }
      }
      lastError = "HTTP "+status+": "+body.substring(0,350);
      // Retry only temporary overload/rate/server errors
      if ([429,500,502,503,504].indexOf(status)>=0 && attempt<2) {
        Utilities.sleep(1500*Math.pow(2,attempt));
        continue;
      }
      break;
    }
  }
  throw new Error("Gemini ยังจัดกลุ่มไม่สำเร็จหลังลองใหม่และใช้โมเดลสำรองแล้ว กรุณารอสักครู่แล้วลองอีกครั้ง รายละเอียด: "+lastError);
}

function validateAIGroups_(result, people, groupCount, perGroup) {
  if (!result || !Array.isArray(result.groups) || result.groups.length !== groupCount) {
    throw new Error("ผลจาก AI มีจำนวนกลุ่มไม่ตรงกับที่กำหนด");
  }
  const expected = new Set(people.map(p=>p.id));
  const seen = [];
  const base = Math.floor(people.length / groupCount);
  const remainder = people.length % groupCount;
  result.groups.forEach((g,i)=>{
    const requiredSize = base + (i < remainder ? 1 : 0);
    if (!Array.isArray(g.memberIDs) || g.memberIDs.length !== requiredSize) {
      throw new Error("จำนวนสมาชิกกลุ่มที่ "+(i+1)+" ไม่ตรงตามสัดส่วนที่กำหนด ("+requiredSize+" คน)");
    }
    g.memberIDs.forEach(id=>seen.push(String(id)));
  });
  if (seen.length !== expected.size || new Set(seen).size !== seen.length ||
      seen.some(id=>!expected.has(id))) {
    throw new Error("ผลจาก AI มีรหัสซ้ำ ขาดหาย หรือมีรหัสที่ไม่อยู่ในรายชื่อ");
  }
}

function getParticipantName_(id, rows) {
  const row = rows.find(r=>String(r[1])===String(id));
  return row ? String(row[2] || "") : "";
}

function adminPublishGroups(password, runId) {
  requireAdmin_(password);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Results");
  const values = sheet.getDataRange().getValues();
  let changed = 0;
  for (let i=1;i<values.length;i++) {
    if (String(values[i][0]) === String(runId)) {
      sheet.getRange(i+1,7).setValue(true);
      changed++;
    }
  }
  if (!changed) throw new Error("ไม่พบผลการจัดกลุ่มรอบนี้");
  const settings = ss.getSheetByName("Settings");
  const rows = settings.getDataRange().getValues();
  for (let i=1;i<rows.length;i++) {
    if (String(rows[i][0]) === "RESULT_PUBLISHED") {
      settings.getRange(i+1,2).setValue(true);
      break;
    }
  }
  SpreadsheetApp.flush();
  return {success:true, published:changed};
}

function readSettings_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Settings");
  const values = sheet.getDataRange().getValues();
  const out = {};
  values.slice(1).forEach(r => { if (r[0]) out[String(r[0])] = r[1]; });
  return out;
}

function levelScore_(value) {
  const s = String(value || "").toLowerCase();
  if (s.includes("คล่อง") || s.includes("สอนคนอื่น") || s.includes("เชี่ยวชาญ")) return 3;
  if (s.includes("ใช้งานได้") || s.includes("พื้นฐาน") || s.includes("ด้วยตัวเอง")) return 2;
  if (s.includes("เคย") || s.includes("ทดลอง")) return 1;
  if (s.includes("ไม่เคย") || s.includes("ต้องการคนช่วย")) return 0;
  return 1;
}


// ทดสอบการเชื่อมต่อ Gemini โดยไม่แตะข้อมูลผู้เรียน
function testGeminiConnection() {
  const key=PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if(!key) throw new Error("ไม่พบ GEMINI_API_KEY ใน Script Properties");
  const models=["gemini-3.8-flash","gemini-3.5-flash"];
  const results=[];
  models.forEach(model=>{
    const url="https://generativelanguage.googleapis.com/v1beta/models/"+model+":generateContent";
    const response=UrlFetchApp.fetch(url,{
      method:"post",contentType:"application/json",
      headers:{"x-goog-api-key":key},
      payload:JSON.stringify({contents:[{parts:[{text:"Reply with exactly OK"}]}]}),
      muteHttpExceptions:true
    });
    results.push(model+" => HTTP "+response.getResponseCode()+" "+response.getContentText().substring(0,180));
  });
  Logger.log(results.join("\n"));
}


// ส่งออกเฉพาะผลรอบล่าสุดที่ผู้ดูแลเผยแพร่แล้ว
function getPublishedGroupsPublic() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Results");
  if (!sheet) return {published:false, groups:[]};
  const rows = sheet.getDataRange().getValues().slice(1)
    .filter(r => r[0] && (r[6] === true || String(r[6]).toLowerCase() === "true"));
  if (!rows.length) return {published:false, groups:[]};
  const latestRun = String(rows[rows.length-1][0]);
  const selected = rows.filter(r => String(r[0]) === latestRun);
  const map = {};
  selected.forEach(r => {
    const id = String(r[3]);
    if (!map[id]) map[id] = {groupID:id, groupName:String(r[4]), members:[]};
    map[id].members.push({fullName:String(r[2] || "")});
  });
  return {published:true, groups:Object.keys(map).sort().map(k=>map[k])};
}
