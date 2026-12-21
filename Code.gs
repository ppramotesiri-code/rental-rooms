// ===== แอปห้องเช่า — ตัวเก็บข้อมูลใน Google Sheets =====
// รหัส PIN ตั้งจากหน้าแอปครั้งแรกที่เปิด (เก็บใน Script Properties)
// ลืมรหัส: เปิด Apps Script > การตั้งค่าโปรเจ็กต์ > ลบ property ชื่อ PIN แล้วตั้งใหม่จากหน้าแอป

// ไอดีของ Google Sheets ที่ใช้เก็บข้อมูล (เว้นว่างถ้าวางโค้ดนี้ใน Apps Script ของชีตโดยตรง)
const SHEET_ID = "";

const ROOMS = [["rs","ริมสวน",6],["md","ตึกกลาง",12],["kt","KTS",12]];

function sheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("data");
  if (!sh) {
    sh = ss.insertSheet("data");
    const rows = [["col","id","json","updated"]];
    ROOMS.forEach(([p,b,n]) => { for (let i=1;i<=n;i++) { const id = p+String(i).padStart(2,"0");
      rows.push(["rooms",id,JSON.stringify({id,building:b,name:b+" "+i,order:i,rent:0,occupied:false,tenant:"",phone:"",deposit:0,moveIn:"",moveOut:"",past:[]}),new Date()]); } });
    rows.push(["settings","main",JSON.stringify({eRate:10,wRate:10,pp:"",payee:""}),new Date()]);
    sh.getRange(1,1,rows.length,4).setValues(rows);
  }
  return sh;
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out_({error:"bad"}); }
  const props = PropertiesService.getScriptProperties();
  const given = String(req.pin || "");
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let saved = props.getProperty("PIN");
    if (!saved) {
      if (given.length < 4) return out_({error:"setpin"});
      props.setProperty("PIN", given); saved = given;
    }
    if (given !== saved) { Utilities.sleep(1500); return out_({error:"pin"}); }
    const sh = sheet_();
    if (req.action === "put") {
      if (!/^(rooms|bills|settings)$/.test(req.col) || !/^[\w-]{1,60}$/.test(req.id) || typeof req.data !== "object") return out_({error:"bad"});
      const v = sh.getDataRange().getValues();
      const vals = [req.col, req.id, JSON.stringify(req.data), new Date()];
      let row = -1;
      for (let i=1;i<v.length;i++) if (v[i][0]===req.col && v[i][1]===req.id) { row = i+1; break; }
      if (row > 0) sh.getRange(row,1,1,4).setValues([vals]); else sh.appendRow(vals);
    }
    return out_(dump_(sh));
  } finally { lock.releaseLock(); }
}

function dump_(sh) {
  const v = sh.getDataRange().getValues(), o = {rooms:[], bills:{}, settings:null};
  for (let i=1;i<v.length;i++) {
    const [c,id,j] = v[i]; let d;
    try { d = JSON.parse(j); } catch (x) { continue; }
    if (c==="rooms") o.rooms.push(Object.assign({}, d, {id}));
    else if (c==="bills") o.bills[id] = d;
    else if (c==="settings" && id==="main") o.settings = d;
  }
  return o;
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
