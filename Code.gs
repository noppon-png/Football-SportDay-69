/**
 * ระบบบันทึกผลการแข่งขันกีฬาฟุตบอล งานกีฬาสี โรงเรียนจอมทอง ปีการศึกษา 2569
 * Google Apps Script Backend (Code.gs)
 *
 * วิธีใช้งาน:
 * 1. สร้าง Google Sheet ใหม่ แล้วไปที่ ส่วนขยาย (Extensions) > Apps Script
 * 2. วางโค้ดนี้ลงในไฟล์ Code.gs
 * 3. สร้างไฟล์ HTML ชื่อ Index (ตัว I ใหญ่) แล้ววางโค้ดจาก Index.html
 * 4. กด "ทำให้ใช้งานได้" (Deploy) > "การทำให้ใช้งานได้รายการใหม่" > เลือก "เว็บแอป"
 *    - ดำเนินการในฐานะ: ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง: เฉพาะบัญชีโรงเรียน (ห้ามเปิด Anyone)
 */

// หากต้องการผูกกับ Google Sheet เฉพาะเจาะจง ให้ใส่ Sheet ID ที่นี่ (ปล่อยว่างไว้หากสร้าง Script จากใน Sheet โดยตรง)
const SHEET_ID = '10GDZeFUOcbxF6C5dc4yrgSgB6bxV4lTdjEPo94NVHF0';
const CACHE_KEY = 'CT_FOOTBALL_2569_STATE_V1';
const CACHE_TTL_SEC = 120;

function doGet(e) {
  const page = e && e.parameter && e.parameter.bridge === '1' ? 'Bridge' : 'Index';
  return HtmlService.createHtmlOutputFromFile(page)
    .setTitle('ระบบบันทึกผลการแข่งขันกีฬาฟุตบอล กีฬาสีโรงเรียนจอมทอง 2569')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getTargetSpreadsheet_() {
  if (SHEET_ID && SHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SHEET_ID.trim());
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheets_() {
  const ss = getTargetSpreadsheet_();
  let stateSheet = ss.getSheetByName('SystemState');
  if (!stateSheet) {
    stateSheet = ss.insertSheet('SystemState');
    stateSheet.getRange('A1:B1').setValues([['Key', 'JSON_Chunk']]);
    stateSheet.hideSheet();
  }

  let matchSheet = ss.getSheetByName('ผลการแข่งขัน');
  if (!matchSheet) {
    matchSheet = ss.insertSheet('ผลการแข่งขัน');
    matchSheet.getRange('A1:J1').setValues([[
      'คู่ที่', 'วันที่', 'เวลา', 'รอบ', 'ประเภท', 'ทีมซ้าย', 'สกอร์ซ้าย', 'สกอร์ขวา', 'ทีมขวา', 'สถานะ / ผู้ตัดสิน'
    ]]);
    matchSheet.getRange('A1:J1').setFontWeight('bold').setBackground('#d1fae5');
    matchSheet.setFrozenRows(1);
  }

  let playerSheet = ss.getSheetByName('รายชื่อนักกีฬา');
  if (!playerSheet) {
    playerSheet = ss.insertSheet('รายชื่อนักกีฬา');
    playerSheet.getRange('A1:N1').setValues([[
      'คณะสี', 'ประเภท', 'สถานะ', 'เบอร์เสื้อ', 'ชื่อ-สกุล', 'ชื่อเล่น', 'ชั้น', 'เลขที่', 'ตำแหน่ง',
      'ประตูรวม', 'Assist รวม', 'ใบเหลืองรวม', 'ใบแดงรวม', 'สถานะโทษแบน'
    ]]);
    playerSheet.getRange('A1:N1').setFontWeight('bold').setBackground('#d1fae5');
    playerSheet.setFrozenRows(1);
  }

  return { ss, stateSheet, matchSheet, playerSheet };
}

/**
 * อ่านข้อมูลสถานะทั้งหมดของระบบ (ใช้ CacheService เพื่อรองรับผู้เข้าชมจำนวนมาก)
 */
function getInitialData() {
  try { requireSchoolUser_(); const result=getInitialDataInternal_(); return result.ok ? Object.assign(result,{revision:revision_(result.state)}) : result; }
  catch(error) { return {ok:false,error:error.message}; }
}
function getInitialDataInternal_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEY);
  if (cached) {
    try {
      return { ok: true, state: JSON.parse(cached), source: 'cache' };
    } catch (e) {
      // Fall through to sheet read
    }
  }

  const { stateSheet } = ensureSheets_();
  const lastRow = stateSheet.getLastRow();
  if (lastRow < 2) {
    return { ok: true, state: null, source: 'empty' };
  }

  const rows = stateSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const chunks = rows
    .filter(r => String(r[0]).indexOf('STATE_') === 0)
    .map(r => String(r[1] || ''));

  if (chunks.length === 0) {
    return { ok: true, state: null, source: 'empty' };
  }

  const rawJson = chunks.join('');
  try {
    const parsed = JSON.parse(rawJson);
    try { if (Utilities.newBlob(rawJson).getBytes().length < 95000) cache.put(CACHE_KEY, rawJson, CACHE_TTL_SEC); } catch (_) {}
    return { ok: true, state: parsed, source: 'sheet' };
  } catch (err) {
    return { ok: false, error: 'ไม่สามารถอ่านข้อมูล JSON จากชีตได้: ' + err.message };
  }
}

/**
 * บันทึกข้อมูลสถานะทั้งหมดลง Google Sheets พร้อมอัปเดตตารางสรุปที่อ่านง่าย
 */
function saveTournamentState(stateJsonString, token, expectedRevision) {
  const lock = LockService.getScriptLock();
  try {
    requireAdmin_(token);
    if (typeof stateJsonString !== "string" || stateJsonString.length > 5000000) throw new Error("ขนาดข้อมูลไม่ถูกต้อง");
    lock.waitLock(15000);
    requireAdmin_(token);
    const parsed = JSON.parse(stateJsonString);
    validateState_(parsed);
    const { stateSheet, matchSheet, playerSheet } = ensureSheets_();
    if (revision_(readStoredState_(stateSheet)) !== expectedRevision) throw new Error("มีข้อมูลใหม่จาก Admin คนอื่น กรุณาสำรองข้อมูลและโหลดหน้าใหม่ก่อนแก้ไข");

    // 1. บันทึก JSON แบ่งเป็นก้อนละ 40,000 ตัวอักษร (รองรับข้อจำกัด 50,000 ตัวอักษร/เซลล์ของ Google Sheets)
    const CHUNK_SIZE = 40000;
    const chunkRows = [];
    for (let i = 0; i < stateJsonString.length; i += CHUNK_SIZE) {
      chunkRows.push(['STATE_' + (chunkRows.length + 1), stateJsonString.slice(i, i + CHUNK_SIZE)]);
    }

    const oldLast = stateSheet.getLastRow();
    // Write replacement before clearing surplus old rows; retain prior data if the new write fails.
    CacheService.getScriptCache().remove(CACHE_KEY);
    stateSheet.getRange(2, 1, chunkRows.length, 2).setValues(chunkRows);
    if (oldLast > chunkRows.length + 1) stateSheet.getRange(chunkRows.length + 2, 1, oldLast - chunkRows.length - 1, 2).clearContent();

    // 2. อัปเดตชีต "ผลการแข่งขัน" เพื่อให้ครูเปิดดูใน Google Sheets ได้ทันที
    syncReadableSheets_(parsed, matchSheet, playerSheet);

    // 3. อัปเดต Cache
    const cache = CacheService.getScriptCache();
    cache.remove(CACHE_KEY);
    try { if (Utilities.newBlob(stateJsonString).getBytes().length < 95000) cache.put(CACHE_KEY, stateJsonString, CACHE_TTL_SEC); } catch (_) {}

    return { ok: true, updatedAt: new Date().toISOString(), revision: revision_(parsed) };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function syncReadableSheets_(state, matchSheet, playerSheet) {
  const houseNames = {
    green: 'สีเขียว (คีรีมันตรา)',
    red: 'สีแดง (สุริยเวสน์)',
    purple: 'สีม่วง (โพธิเทวัญ)',
    blue: 'สีน้ำเงิน (วิสุทธิ์ธารา)',
    pink: 'สีชมพู (ปัทมราชินทร์)'
  };
  const divNames = {
    female: 'หญิง (รวม)',
    male_junior: 'ชาย ม.ต้น',
    male_senior: 'ชาย ม.ปลาย'
  };
  const statusNames = {
    upcoming: 'รอแข่งขัน',
    live: 'กำลังแข่งขัน',
    finished: 'จบการแข่งขัน'
  };

  // Sync Matches
  if (Array.isArray(state.matches)) {
    const mRows = state.matches.map(m => [
      m.id,
      m.date || '',
      m.time || '',
      m.round || '',
      divNames[m.division] || m.division,
      houseNames[m.homeHouse] || (m.homeSourceMatchId ? 'ทีมชนะคู่ที่ ' + m.homeSourceMatchId : '-'),
      m.status === 'upcoming' ? '-' : (m.homeScore || 0),
      m.status === 'upcoming' ? '-' : (m.awayScore || 0),
      houseNames[m.awayHouse] || (m.awaySourceMatchId ? 'ทีมชนะคู่ที่ ' + m.awaySourceMatchId : '-'),
      (statusNames[m.status] || m.status) + ' / ' + (m.referee || '')
    ]);
    const oldM = matchSheet.getLastRow();
    if (oldM > 1) matchSheet.getRange(2, 1, oldM - 1, 10).clearContent();
    if (mRows.length > 0) matchSheet.getRange(2, 1, mRows.length, 10).setValues(mRows.map(row=>row.map(safeSheetCell_)));
  }

  // Sync Players with aggregated stats
  if (Array.isArray(state.players)) {
    const aggMap = {};
    (state.matches || []).forEach(m => {
      ['home', 'away'].forEach(side => {
        const stats = m.lineups && m.lineups[side] && m.lineups[side].stats ? m.lineups[side].stats : {};
        Object.keys(stats).forEach(pid => {
          if (!aggMap[pid]) aggMap[pid] = { g: 0, a: 0, y: 0, r: 0, ban: [] };
          const s = stats[pid];
          aggMap[pid].g += Number(s.goals) || 0;
          aggMap[pid].a += Number(s.assists) || 0;
          aggMap[pid].y += Number(s.yellow) || 0;
          aggMap[pid].r += Number(s.red) || 0;
          if (s.banned) aggMap[pid].ban.push('คู่ที่ ' + m.id + (s.banNote ? ' (' + s.banNote + ')' : ''));
        });
      });
    });

    const pRows = state.players.map(p => {
      const st = aggMap[p.id] || { g: 0, a: 0, y: 0, r: 0, ban: [] };
      return [
        houseNames[p.houseId] || p.houseId,
        divNames[p.division] || p.division,
        p.squadRole === 'starter' ? 'ตัวจริง' : 'ตัวสำรอง',
        p.jerseyNumber,
        p.fullName,
        p.nickname,
        p.classroom,
        p.studentNo,
        p.position || 'MF',
        st.g,
        st.a,
        st.y,
        st.r,
        st.ban.length > 0 ? 'ติดโทษแบน: ' + st.ban.join(', ') : 'ปกติ'
      ];
    });
    const oldP = playerSheet.getLastRow();
    if (oldP > 1) playerSheet.getRange(2, 1, oldP - 1, 14).clearContent();
    if (pRows.length > 0) playerSheet.getRange(2, 1, pRows.length, 14).setValues(pRows.map(row=>row.map(safeSheetCell_)));
  }
}

/** Server-side authentication. Set FOOTBALL_ADMIN_PASSWORD in Script properties, never in code. */
const ADMIN_PROPERTY = 'FOOTBALL_ADMIN_PASSWORD';
const SCHOOL_DOMAIN = '@chomthong.ac.th';
const SESSION_SECONDS = 7200;
function requireSchoolUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email.endsWith(SCHOOL_DOMAIN)) throw new Error('กรุณาเข้าสู่ระบบด้วยบัญชี Google ของโรงเรียนจอมทอง');
  return email;
}
function digestHex_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8)
    .map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}
function revision_(state) {
  return state === null ? 'EMPTY' : digestHex_(JSON.stringify(state));
}
function secureEquals_(a, b) {
  const x = digestHex_(a), y = digestHex_(b);
  let mismatch = 0;
  for (let i = 0; i < x.length; i++) mismatch |= x.charCodeAt(i) ^ y.charCodeAt(i);
  return mismatch === 0;
}
function adminLogin(password) {
  try {
    const email = requireSchoolUser_();
    const configured = PropertiesService.getScriptProperties().getProperty(ADMIN_PROPERTY);
    if (!configured || configured.length < 12) return {ok:false,error:'ยังไม่ได้กำหนดรหัสผ่าน Admin บนเซิร์ฟเวอร์ (อย่างน้อย 12 ตัวอักษร)'};
    const cache = CacheService.getScriptCache();
    const rateKey = 'FB_LOGIN_' + digestHex_(email);
    const lock = LockService.getScriptLock();
    lock.waitLock(5000);
    try {
      const attempts = Number(cache.get(rateKey) || '0');
      if (attempts >= 5) return {ok:false,error:'ลองรหัสผ่านผิดหลายครั้ง กรุณารอ 5 นาที'};
      if (typeof password !== 'string' || password.length > 256 || !secureEquals_(password, configured)) {
        cache.put(rateKey, String(attempts + 1), 300);
        return {ok:false,error:'รหัสผ่านไม่ถูกต้อง'};
      }
      cache.remove(rateKey);
      const token = Utilities.getUuid() + Utilities.getUuid();
      cache.put('FB_ADMIN_' + digestHex_(token), email + ':' + digestHex_(configured), SESSION_SECONDS);
      return {ok:true,token};
    } finally { lock.releaseLock(); }
  } catch(error) { return {ok:false,error:error.message}; }
}
function requireAdmin_(token) {
  const email = requireSchoolUser_();
  if (typeof token !== 'string' || token.length !== 72) throw new Error('กรุณาเข้าสู่ระบบ Admin ใหม่');
  const configured = PropertiesService.getScriptProperties().getProperty(ADMIN_PROPERTY);
  if (!configured) throw new Error('ยังไม่ได้ตั้งรหัสผ่าน Admin');
  const current = CacheService.getScriptCache().get('FB_ADMIN_' + digestHex_(token));
  if (current !== email + ':' + digestHex_(configured)) throw new Error('สิทธิ์ Admin หมดอายุ กรุณาเข้าสู่ระบบใหม่');
}
function adminLogout(token) {
  try { requireAdmin_(token); CacheService.getScriptCache().remove('FB_ADMIN_' + digestHex_(token)); return {ok:true}; }
  catch(error) { return {ok:false,error:error.message}; }
}
function readStoredState_(stateSheet) {
  const lastRow = stateSheet.getLastRow();
  if (lastRow < 2) return null;
  const rows = stateSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const raw = rows.filter(r => /^STATE_\d+$/.test(String(r[0])))
    .sort((a,b)=>Number(String(a[0]).slice(6))-Number(String(b[0]).slice(6)))
    .map(r=>String(r[1] || '')).join('');
  return raw ? JSON.parse(raw) : null;
}
function validateState_(s) {
  if (!s || !Array.isArray(s.matches) || s.matches.length !== 12 || !Array.isArray(s.players) || s.players.length > 5000)
    throw new Error('โครงสร้างข้อมูลการแข่งขันไม่ถูกต้อง');
  const ids = s.matches.map(m=>Number(m && m.id)).sort((a,b)=>a-b);
  if (ids.some((id,i)=>id!==i+1)) throw new Error('หมายเลขคู่แข่งขันไม่ถูกต้อง');
  if (s.players.some(p=>!p || typeof p.id !== 'string' || typeof p.fullName !== 'string')) throw new Error('ข้อมูลนักกีฬาไม่ถูกต้อง');
}
function safeSheetCell_(value) {
  return typeof value === 'string' && /^[=+@-]/.test(value) ? "'" + value : value;
}
