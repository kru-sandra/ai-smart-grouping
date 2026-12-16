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
  const participants = values.slice(1).filter(r => r[1]).map(r => ({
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
    const people = values.slice(1).filter(r => r[1] && (r[16] === true || String(r[16]).toLowerCase() === "true"))
      .map(r => ({
        id:String(r[1]), name:String(r[2]), age:String(r[3]),
        phone:String(r[4]), computer:String(r[5]), ai:String(r[7]),
        occupation:String(r[8]), aiTools:String(r[6])
      }));

    const settings = readSettings_();
    const groupCount = Number(settings.GROUP_COUNT || 4);
    const perGroup = Number(settings.PARTICIPANTS_PER_GROUP || 5);
    if (people.length !== groupCount * perGroup) {
      throw new Error("ขณะนี้มีผู้เรียนที่ยินยอม " + people.length + " คน ต้องมี " + (groupCount * perGroup) + " คน จึงจะจัดกลุ่มตามเป้าหมายได้ กรุณาลบแถวข้อมูลทดสอบก่อนเปิดรับจริง");
    }

    const groups = Array.from({length:groupCount}, (_,i) => ({
      id:"G"+(i+1), name:"กลุ่ม "+(i+1), members:[], skillTotal:0, categories:{}
    }));
    const skillScore = p => levelScore_(p.phone) + levelScore_(p.computer) + levelScore_(p.ai);
    people.sort((a,b) => skillScore(b)-skillScore(a));

    people.forEach(person => {
      const dimensions = [
        ["phone", person.phone, 3],
        ["computer", person.computer, 3],
        ["ai", person.ai, 3],
        ["occupation", person.occupation, 2],
        ["age", person.age, 1]
      ];
      let chosen = null;
      let best = Infinity;
      groups.forEach(g => {
        if (g.members.length >= perGroup) return;
        let duplicatePenalty = 0;
        dimensions.forEach(([key,value,weight]) => {
          if (value && g.categories[key + "|" + value]) duplicatePenalty += weight * g.categories[key + "|" + value];
        });
        const score = g.skillTotal + duplicatePenalty * 2 + g.members.length * 0.01;
        if (score < best) { best = score; chosen = g; }
      });
      if (!chosen) throw new Error("ไม่สามารถกระจายสมาชิกลงกลุ่มได้");
      chosen.members.push(person);
      chosen.skillTotal += skillScore(person);
      dimensions.forEach(([key,value]) => {
        if (!value) return;
        const k = key + "|" + value;
        chosen.categories[k] = (chosen.categories[k] || 0) + 1;
      });
    });

    const runId = "RUN-" + Utilities.getUuid().substring(0,8).toUpperCase();
    const groupSheet = ss.getSheetByName("Groups");
    if (groupSheet.getLastRow() > 1) groupSheet.getRange(2,1,groupSheet.getLastRow()-1,5).clearContent();
    const resultSheet = ss.getSheetByName("Results");
    const now = new Date();
    const groupRows = [];
    const resultRows = [];
    groups.forEach(g => {
      groupRows.push([g.id,g.name,"คละทักษะ",g.members.length,g.members.map(m=>m.name).join(", ")]);
      g.members.forEach(m => resultRows.push([
        runId,m.id,m.name,g.id,g.name,
        "กระจายทักษะและประสบการณ์ให้หลากหลาย (Balanced)",false,now
      ]));
    });
    if (groupRows.length) groupSheet.getRange(2,1,groupRows.length,5).setValues(groupRows);
    if (resultRows.length) resultSheet.getRange(resultSheet.getLastRow()+1,1,resultRows.length,8).setValues(resultRows);
    SpreadsheetApp.flush();
    return {
      runId:runId,
      groups:groups.map(g=>({
        groupID:g.id,groupName:g.name,
        members:g.members.map(m=>({participantID:m.id,fullName:m.name,occupation:m.occupation,aiLevel:m.ai}))
      }))
    };
  } finally {
    lock.releaseLock();
  }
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
