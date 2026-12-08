/** Lumie Lucky Draw sandbox. For synthetic HN only. Never deploy publicly. */
const ZONE = 'Asia/Bangkok';
const KEY = 'LUMIE_SANDBOX_SPREADSHEET';
const BOOK = '[TEST ONLY] Lumie Lucky Draw';
const REG = 'Lucky Draw Registration';
const DRAW = 'Lucky Draw Redeem';
const BRANCHES = ['เซ็นทรัล ปิ่นเกล้า','เดอะมอลล์ บางแค','เดอะมอลล์ บางกะปิ','ซีคอน ศรีนครินทร์','สยามสแควร์ 2','ทองหล่อ (สุขุมวิท 55)','ฟิวเจอร์ปาร์ค รังสิต'];
const PRIZES = [
  ['กำจัดขนรักแร้',50,0],['กำจัดขน Brazilian',50,0],['MPT 50 Shot',20,0],
  ['Lumie Cleansing Pad',20,0],['Lumie 2 in 1 Facial Mist',20,0],
  ['Lumie PDRN Treatment Pad',20,0],['Lumie Primer Lotion',20,0],
  ['Lumie White 1 CC ราคา 499 บาท',30,499],['V-fat 5 CC ราคา 499 บาท',20,499]
];
const REG_HEADERS = ['วันที่และเวลา (ไทย)','เลข HN','สาขา','ยอดใช้จ่ายรวม (บาท)','จำนวนสิทธิ์ทั้งหมด','จำนวนสิทธิ์ที่ใช้แล้ว','จำนวนสิทธิ์คงเหลือ','รหัสลงทะเบียน'];
const DRAW_HEADERS = ['วันที่และเวลา (ไทย)','เลข HN','สาขา','ยอดใช้จ่ายรวม (บาท)','รางวัลที่ได้รับ','ประเภทรางวัล','ราคาแลกซื้อ (บาท)','รหัสรับรางวัล','ครั้งที่','รหัสรายการ','รหัสรางวัล','รหัสคำขอ'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('TEST ONLY | Lumie Lucky Draw')
    .addMetaTag('viewport','width=device-width,initial-scale=1,viewport-fit=cover');
}

// Run manually in the editor. Trailing underscore keeps it out of the web UI's RPC.
function setupLuckyDrawTest_() {
  return locked_(() => {
    const props = PropertiesService.getScriptProperties();
    const id = props.getProperty(KEY);
    const ss = id ? book_() : SpreadsheetApp.create(BOOK);
    // Save the ID before schema setup so reruns resume the same test workbook.
    if (!id) props.setProperty(KEY, ss.getId());
    ss.setSpreadsheetTimeZone(ZONE);
    prepare_(ss, REG, REG_HEADERS);
    prepare_(ss, DRAW, DRAW_HEADERS);
    SpreadsheetApp.flush();
    Logger.log(ss.getUrl());
    return ss.getUrl();
  });
}
function book_() {
  const id = PropertiesService.getScriptProperties().getProperty(KEY);
  if (!id) {
    throw new Error('ยังไม่ได้ตั้งค่าชีตทดสอบ');
  }
  const ss = SpreadsheetApp.openById(id);
  if (ss.getName() !== BOOK) throw new Error('ชื่อไฟล์ไม่ตรงกับชีตทดสอบ');
  return ss;
}
function prepare_(ss, name, headers) {
  const s = ss.getSheetByName(name) || ss.insertSheet(name);
  if (!s.getLastRow()) s.getRange(1,1,1,headers.length).setValues([headers]);
  if (JSON.stringify(s.getRange(1,1,1,headers.length).getDisplayValues()[0]) !== JSON.stringify(headers)) {
    throw new Error('หัวตารางไม่ตรง: ' + name);
  }
  s.getRange(1,1,1,headers.length).setBackground('#FDE696').setFontColor('#535353').setFontWeight('bold');
  s.setFrozenRows(1);
  s.getRange('A2:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  s.getRange('B2:B').setNumberFormat('@');
  s.getRange('D2:D').setNumberFormat('#,##0.00');
  s.autoResizeColumns(1,headers.length);
}
function locked_(run) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(10000)) throw new Error('ระบบกำลังบันทึก กรุณาลองใหม่');
  try { return run(); }
  finally { l.releaseLock(); }
}
function rows_(s, n) {
  const count = s.getLastRow() - 1;
  return count > 0 ? s.getRange(2,1,count,n).getValues() : [];
}
function code_(date) { return Utilities.formatDate(date,ZONE,'yyMMdd'); }

function luckyDraw(input) {
  const d = input || {};
  const hn = String(d.hn || '').trim().toUpperCase();
  const amount = Number(d.amt);
  const branch = d.branch;
  const action = d.action;
  const requestId = d.requestId;
  if (!/^HNTEST[0-9]{6}$/.test(hn)) throw new Error('ใช้ HN จำลองรูปแบบ HNTEST000001 เท่านั้น');
  if (!BRANCHES.includes(branch)) throw new Error('กรุณาเลือกสาขา');
  if (!Number.isFinite(amount) || amount < 10000 || amount > 9999999 || Math.abs(amount * 100 - Math.round(amount * 100)) > 1e-6) throw new Error('กรุณาตรวจสอบยอดใช้จ่าย');
  if (!['register','spin'].includes(action)) throw new Error('ไม่พบขั้นตอนที่ต้องการ');
  if (action === 'spin' && (typeof requestId !== 'string' || !/^[0-9a-f-]{36}$/i.test(requestId))) throw new Error('รหัสคำขอไม่ถูกต้อง');
  return locked_(() => {
    const ss = book_(), reg = ss.getSheetByName(REG), draw = ss.getSheetByName(DRAW);
    if (!reg || !draw) throw new Error('ระบบยังไม่ได้เตรียมแท็บทดสอบ');
    const now = new Date(), code = code_(now) + hn;
    const regs = rows_(reg,8), results = rows_(draw,12);
    const ri = regs.findIndex(r => r[7] === code);
    const prior = regs[ri];
    const used = results.filter(r => r[7] === code).length;
    const total = Math.min(5, Math.floor(amount / 10000));
    if (prior && (prior[2] !== branch || prior[3] !== amount)) throw new Error('HN นี้ลงทะเบียนสาขาหรือยอดอื่นแล้ววันนี้ ใช้ HN จำลองตัวใหม่');
    const remaining = Math.max(0, total - used);
    const update = count => {
      reg.getRange(ri+2,6,1,2).setValues([[count,Math.max(0,total-count)]]);
      SpreadsheetApp.flush();
    };
    if (action === 'register') {
      if (!prior) {
        reg.appendRow([now,hn,branch,amount,total,used,remaining,code]);
        SpreadsheetApp.flush();
      } else if (prior[5] !== used || prior[6] !== remaining) update(used);
      return {left:remaining,code,hn};
    }
    if (!prior) throw new Error('กรุณาลงทะเบียนก่อนหมุนรางวัล');
    const response = row => {
      const i = PRIZES.findIndex(p => p[0] === row[4]);
      if (i < 0) throw new Error('ไม่พบรางวัลเดิมในรายการ');
      return {i,code,transactionId:row[9],left:Math.max(0,total-used)};
    };
    const retry = results.find(r => r[11] === requestId);
    if (retry) {
      if (retry[7] !== code) throw new Error('รหัสคำขอนี้ไม่ตรงกับการลงทะเบียน');
      update(used);
      return response(retry);
    }
    if (!remaining) throw new Error('เลข HN นี้ใช้สิทธิ์ครบแล้ว');
    const stock = PRIZES.map(p => Math.max(0,p[1] - results.filter(r => r[4] === p[0]).length));
    const sum = stock.reduce((a,b) => a+b,0);
    if (!sum) throw new Error('ของรางวัลทดสอบหมดแล้ว');
    let pos = Math.floor(Math.random() * sum);
    const i = stock.findIndex(n => (pos -= n) < 0);
    const [prize,,price] = PRIZES[i];
    const round = used+1, transactionId = code + '-' + String(round).padStart(2,'0');
    draw.appendRow([now,hn,branch,amount,prize,price?'คูปองสิทธิ์แลกซื้อ':'ของรางวัลฟรี',price,code,round,transactionId,code,requestId]);
    SpreadsheetApp.flush();
    update(round);
    return {i,code,transactionId,left:total-round};
  });
}

// Optional real-sheet smoke test; leaves clearly labeled synthetic rows for review.
function verifyLuckyDrawTest_() {
  const ss = book_();
  const hns = new Set(rows_(ss.getSheetByName(REG),8).map(r=>r[1]));
  let hn;
  do { hn = 'HNTEST' + String(Math.floor(Math.random()*1000000)).padStart(6,'0'); } while (hns.has(hn));
  const d = {hn,branch:BRANCHES[0],amt:20000};
  const reg = luckyDraw({...d,action:'register'});
  const firstPayload = {...d,action:'spin',requestId:Utilities.getUuid()};
  const first = luckyDraw(firstPayload), replay = luckyDraw(firstPayload);
  const second = luckyDraw({...firstPayload,requestId:Utilities.getUuid()});
  const draws = rows_(ss.getSheetByName(DRAW),12).filter(r=>r[7]===reg.code);
  const regs = rows_(ss.getSheetByName(REG),8).filter(r=>r[7]===reg.code);
  if (reg.left!==2 || first.left!==1 || replay.transactionId!==first.transactionId ||
      second.left!==0 || draws.length!==2 || regs.length!==1 || regs[0][6]!==0) {
    throw new Error('ตรวจสอบแถวทดสอบไม่ผ่าน: ' + hn);
  }
  Logger.log(JSON.stringify({status:'PASS',hn,registrations:regs.length,spins:draws.length,url:ss.getUrl()}));
}
