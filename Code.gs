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
 *    - ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน (Anyone)
 */

// หากต้องการผูกกับ Google Sheet เฉพาะเจาะจง ให้ใส่ Sheet ID ที่นี่ (ปล่อยว่างไว้หากสร้าง Script จากใน Sheet โดยตรง)
const SHEET_ID = '';
const CACHE_KEY = 'CT_FOOTBALL_2569_STATE_V1';
const CACHE_TTL_SEC = 120;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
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
    if (rawJson.length < 95000) {
      cache.put(CACHE_KEY, rawJson, CACHE_TTL_SEC);
    }
    return { ok: true, state: parsed, source: 'sheet' };
  } catch (err) {
    return { ok: false, error: 'ไม่สามารถอ่านข้อมูล JSON จากชีตได้: ' + err.message };
  }
}

/**
 * บันทึกข้อมูลสถานะทั้งหมดลง Google Sheets พร้อมอัปเดตตารางสรุปที่อ่านง่าย
 */
function saveTournamentState(stateJsonString) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const parsed = JSON.parse(stateJsonString);
    const { stateSheet, matchSheet, playerSheet } = ensureSheets_();

    // 1. บันทึก JSON แบ่งเป็นก้อนละ 40,000 ตัวอักษร (รองรับข้อจำกัด 50,000 ตัวอักษร/เซลล์ของ Google Sheets)
    const CHUNK_SIZE = 40000;
    const chunkRows = [];
    for (let i = 0; i < stateJsonString.length; i += CHUNK_SIZE) {
      chunkRows.push(['STATE_' + (chunkRows.length + 1), stateJsonString.slice(i, i + CHUNK_SIZE)]);
    }

    const oldLast = stateSheet.getLastRow();
    if (oldLast > 1) {
      stateSheet.getRange(2, 1, oldLast - 1, 2).clearContent();
    }
    if (chunkRows.length > 0) {
      stateSheet.getRange(2, 1, chunkRows.length, 2).setValues(chunkRows);
    }

    // 2. อัปเดตชีต "ผลการแข่งขัน" เพื่อให้ครูเปิดดูใน Google Sheets ได้ทันที
    syncReadableSheets_(parsed, matchSheet, playerSheet);

    // 3. อัปเดต Cache
    const cache = CacheService.getScriptCache();
    cache.remove(CACHE_KEY);
    if (stateJsonString.length < 95000) {
      cache.put(CACHE_KEY, stateJsonString, CACHE_TTL_SEC);
    }

    return { ok: true, updatedAt: new Date().toISOString() };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    lock.releaseLock();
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
    if (mRows.length > 0) matchSheet.getRange(2, 1, mRows.length, 10).setValues(mRows);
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
    if (pRows.length > 0) playerSheet.getRange(2, 1, pRows.length, 14).setValues(pRows);
  }
}
