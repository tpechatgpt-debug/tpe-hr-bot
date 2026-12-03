const axios = require('axios');

const BASE_ID         = process.env.LARK_BASE_ID;
// LARK_TABLE_ID ใส่ได้หลายตาราง คั่นด้วยจุลภาค เรียงตามปี เช่น tbl2026,tbl2027
// ตารางแรก = ปี LARK_TABLE_FIRST_YEAR (ค่าเริ่มต้น 2026) ตารางถัดไป = ปีถัดไปตามลำดับ
const TABLE_IDS       = (process.env.LARK_TABLE_ID || '').split(',').map(x => x.trim()).filter(Boolean);
const TABLE_ID        = TABLE_IDS[0];
const FIRST_YEAR      = parseInt(process.env.LARK_TABLE_FIRST_YEAR, 10) || 2026;
const APP_ID          = process.env.LARK_APP_ID;
const SECRET          = process.env.LARK_APP_SECRET;
const JOB_BASE_ID     = process.env.LARK_JOB_BASE_ID;
const ASSIGN_TABLE_ID = process.env.LARK_ASSIGN_TABLE_ID;

// ── Token cache (expires ~2 hours, refresh 5 min early) ─────────────────────
let _tokenCache = null;
async function getToken() {
  const now = Date.now();
  if (_tokenCache && now < _tokenCache.expiresAt) return _tokenCache.token;
  const r = await axios.post(
    'https://open.larksuite.com/open-apis/auth/v3/tenant_access_token/internal',
    { app_id: APP_ID, app_secret: SECRET }
  );
  const token = r.data.tenant_access_token;
  const ttl   = (r.data.expire || 7200) * 1000;
  _tokenCache = { token, expiresAt: now + ttl - 5 * 60 * 1000 };
  return token;
}

// รอบลา 26 ธ.ค. – 25 ธ.ค. : ตั้งแต่ 26 ธ.ค. นับเป็นรอบของปีถัดไป (เวลาไทย)
function cycleYear(date) {
  const d = new Date((date ? date.getTime() : Date.now()) + 7 * 3600 * 1000);
  const y = d.getUTCFullYear();
  return (d.getUTCMonth() === 11 && d.getUTCDate() >= 26) ? y + 1 : y;
}
// เลือกตารางพนักงานตามรอบของวันที่ที่ระบุ (ไม่ระบุ = วันนี้)
function tableFor(date) {
  if (!TABLE_IDS.length) return undefined;
  const idx = Math.min(Math.max(cycleYear(date) - FIRST_YEAR, 0), TABLE_IDS.length - 1);
  return TABLE_IDS[idx];
}

// ── Paginated record fetcher ─────────────────────────────────────────────────
async function fetchAllRecords(token, baseId, tableId) {
  const records = [];
  let pageToken;
  do {
    const params = new URLSearchParams({ page_size: '100' });
    if (pageToken) params.set('page_token', pageToken);
    const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/${baseId}/tables/${tableId}/records?${params}`;
    const r   = await axios.get(url, { headers: { Authorization: `Bearer ${token}` } });
    // Lark ตอบ HTTP 200 ได้แม้ error จริง (code != 0) — ห้ามตีความเป็น "ไม่มีข้อมูล"
    if (r.data?.code !== 0) throw new Error(`Lark API error (${tableId}) code=${r.data?.code} msg=${r.data?.msg || 'unknown'}`);
    const data = r.data?.data || {};
    records.push(...(data.items || []));
    pageToken = data.has_more ? data.page_token : undefined;
  } while (pageToken);
  return records;
}

const getRecords       = (token, forDate) => fetchAllRecords(token, BASE_ID, tableFor(forDate));
const getAssignRecords = (token) => fetchAllRecords(token, JOB_BASE_ID, ASSIGN_TABLE_ID);

// ── helper: normalise Lark select field → string[] ──────────────────────────
function toStringArray(val) {
  if (!val) return [];
  const arr = Array.isArray(val) ? val : [val];
  return arr
    .map(v => (typeof v === 'object' ? (v.text ?? v.value ?? '') : String(v)))
    .filter(Boolean);
}

const normN = s => (s || '').replace(/\s+/g, '').toLowerCase();

// ── findByLineId ─────────────────────────────────────────────────────────────
async function findByLineId(token, lineId, forDate) {
  const items = await getRecords(token, forDate);
  for (const item of items) {
    const f   = item.fields;
    const lid = f['Line ID'] ?? f['LineID'] ?? f['Line_ID'];
    if (lid?.toString().trim() === lineId) return f;
  }
  return null;
}

// alias ที่ใช้ใน eslip/fieldwork-history
const getEmployeeByLineId = async (token, lineId, forDate) => {
  const items = await getRecords(token, forDate);
  for (const item of items) {
    const f   = item.fields;
    const lid = f['Line ID'] ?? f['LineID'] ?? f['Line_ID'];
    if (lid?.toString().trim() === lineId) return f;
  }
  return null;
};

// ── register ─────────────────────────────────────────────────────────────────
async function register(token, nameToFind, lineId) {
  // ลงทะเบียน Line ID ให้ครบทุกตาราง (2026, 2027, ...) เพื่อให้ตรงกันทุกปี
  let foundName = null;
  for (const tid of TABLE_IDS) {
    let items;
    try { items = await fetchAllRecords(token, BASE_ID, tid); }
    catch (e) { if (tid === TABLE_IDS[0]) throw e; console.error('[register] ข้ามตาราง', tid, e.message); continue; }
    for (const item of items) {
      const dbName = item.fields['ชื่อ - นามสกุล'];
      if (dbName?.includes(nameToFind)) {
        await axios.put(
          `https://open.larksuite.com/open-apis/bitable/v1/apps/${BASE_ID}/tables/${tid}/records/${item.record_id}`,
          { fields: { 'Line ID': lineId } },
          { headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' } }
        );
        foundName = foundName || dbName;
        break;
      }
    }
  }
  if (foundName) return `✅ ลงทะเบียนสำเร็จ!\nยินดีต้อนรับคุณ "${foundName}" ครับ 🎉`;
  return `❌ ไม่พบชื่อ "${nameToFind}" ครับ\nลองพิมพ์ชื่อจริงใหม่อีกครั้งนะครับ`;
}

// ── getAllEmployees ───────────────────────────────────────────────────────────
async function getAllEmployees(token, forDate) {
  const items = await getRecords(token, forDate);
  return items.map(item => item.fields);
}

// ── getJobsToday ─────────────────────────────────────────────────────────────
async function getJobsToday(token, team, empName) {
  const now     = Date.now();
  const items   = await getAssignRecords(token);
  const empNorm = empName ? normN(empName) : '';

  return items
    .filter(item => {
      const f     = item.fields;
      const start = f['วันที่เริ่ม'] || 0;
      const end   = f['วันสิ้นสุด']  || 0;
      if (start > now || now > end + 86_400_000) return false;

      const members = toStringArray(f['สมาชิก']);
      if (members.length) {
        return empNorm
          ? members.some(m => { const mn = normN(m); return mn && (mn.includes(empNorm) || empNorm.includes(mn)); })
          : false;
      }
      const teams = toStringArray(f['ชุด']);
      return teams.some(t => normN(t) === normN(team));
    })
    .map(item => item.fields);
}

const getRecordsWithId = getRecords;

module.exports = {
  getToken, findByLineId, getEmployeeByLineId,
  register, getAllEmployees, getJobsToday, getRecordsWithId,
};
