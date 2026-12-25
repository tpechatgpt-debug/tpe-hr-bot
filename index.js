require('dotenv').config();
const path     = require('path');
const express  = require('express');
const axios    = require('axios');
const multer   = require('multer');
const fs       = require('fs');
const lark     = require('./lark');
const payroll  = require('./payroll');
const payslip  = require('./payslip');
const { sendDocToLine, imageStore } = payslip;
const cert     = require('./certificate');
const sheet    = require('./sheet');

const telegramBot = require('./telegram');
const gramJS      = require('./gramjs');
const app    = express();

// asText: กัน 400 จาก LINE/พังการแสดงผล เวลาฟิลด์ Lark เป็น Lookup/Link (array) แทนที่จะเป็น string ธรรมดา — ใช้ร่วมกันหลายจุด
function asText(v) {
  if (Array.isArray(v)) return v.map(x => (x && typeof x === 'object') ? (x.text || x.value || '') : (x ?? '').toString()).filter(Boolean).join(', ');
  if (v && typeof v === 'object') return v.text || v.value || '';
  return (v ?? '').toString();
}
const upload = multer({ dest: '/tmp/uploads/' });
app.use(express.json());
app.use((req, res, next) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET,POST,PUT,DELETE,OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type,Authorization');
  if (req.method === 'OPTIONS') return res.sendStatus(200);
  next();
});

const LINE_TOKEN = process.env.LINE_ACCESS_TOKEN;
const HR_USER_ID = process.env.HR_LINE_USER_ID;
const DEV_USER_ID = process.env.DEV_LINE_USER_ID || 'Uc9f0ce4a51421ef589db8834aba0ce75'; // อรุณ ช่วยจวน — Dev ผู้ดูแลระบบ HR

const pending        = {};
const requestLog     = {};
const pendingNotify  = {}; // คำขอที่ push ไม่ได้ (quota หมด) รอ HR ดูใน Portal
const readyDocs      = {}; // PDF พร้อมส่ง รอพนักงาน reply มารับ
const portalPdfs     = {}; // PDF ที่ push ไม่ได้ (quota หมด) รอ HR download จาก Portal

app.get('/', (req, res) => res.send('TPE HR Bot v2 OK'));

// ════════════════════════════════════════════════════════
// เลือกปีลา: ลิงก์ฟอร์มลางานของแต่ละปี (ตั้งใน env LEAVE_FORM_URL_2026 / LEAVE_FORM_URL_2027)
// ════════════════════════════════════════════════════════
function leaveFormLinks() {
  const ok = u => /^https:\/\//.test(u || '') ? u : '';
  return { y2026: ok(process.env.LEAVE_FORM_URL_2026), y2027: ok(process.env.LEAVE_FORM_URL_2027) };
}
// รอบลาปัจจุบัน: ตั้งแต่ 26 ธ.ค. นับเป็นรอบปีถัดไป (เวลาไทย)
function currentLeaveCycleYear() {
  const d = new Date(Date.now() + 7 * 3600 * 1000);
  return (d.getUTCMonth() === 11 && d.getUTCDate() >= 26) ? d.getUTCFullYear() + 1 : d.getUTCFullYear();
}
app.get('/leave', (req, res) => {
  const { y2026, y2027 } = leaveFormLinks();
  const cur = currentLeaveCycleYear();
  const btn = (url, title, sub, primary) => url
    ? `<a class="b ${primary ? 'p' : ''}" href="${url}"><b>${title}</b><span>${sub}</span></a>`
    : `<div class="b off"><b>${title}</b><span>ยังไม่ได้ตั้งลิงก์ฟอร์ม</span></div>`;
  res.send(`<!doctype html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>ลางาน</title>
<style>body{margin:0;font-family:system-ui,-apple-system,"Noto Sans Thai",sans-serif;background:#f3f4f6;color:#111827}
.w{max-width:420px;margin:0 auto;padding:24px 16px}h1{font-size:20px;margin:8px 0 4px}p{margin:0 0 20px;color:#6b7280;font-size:14px}
.b{display:block;text-decoration:none;background:#fff;color:#1E3A5F;border:2px solid #d1d5db;border-radius:14px;padding:16px;margin-bottom:12px}
.b b{display:block;font-size:17px}.b span{display:block;font-size:13px;color:#6b7280;margin-top:4px}
.b.p{background:#1E3A5F;color:#fff;border-color:#1E3A5F}.b.p span{color:#cbd5e1}.b.off{opacity:.5}</style></head><body><div class="w">
<h1>📝 ลางาน</h1><p>เลือกปีลาตามวันที่เริ่มลา</p>
${btn(y2026, 'ลาปี 2026', 'ใบลาที่เริ่มลาก่อนวันที่ 26 ธ.ค. 2026', cur === 2026)}
${btn(y2027, 'ลาปี 2027', 'ใบลาที่เริ่มลาตั้งแต่วันที่ 26 ธ.ค. 2026 เป็นต้นไป', cur === 2027)}
</div></body></html>`);
});

// ════════════════════════════════════════════════════════
// งานของฉัน: ดึงงานที่ยังไม่จบ/กำลังจะมาถึงของพนักงานคนนั้น (กฎเดียวกับ Dashboard teamBreakdown)
// ════════════════════════════════════════════════════════
async function getMyUpcomingJobs(larkToken, myName, myTeams) {
  const baseUrl = `https://open.larksuite.com/open-apis/bitable/v1/apps/${process.env.LARK_JOB_BASE_ID}/tables/${process.env.LARK_ASSIGN_TABLE_ID}/records`;
  let items = [], pt = '';
  for (let i = 0; i < 10; i++) {
    const r = await axios.get(baseUrl + '?page_size=100' + (pt ? '&page_token=' + pt : ''), { headers: { Authorization: 'Bearer ' + larkToken } });
    const d = r.data?.data;
    items = items.concat(d?.items || []);
    if (!d?.has_more) break;
    pt = d.page_token || '';
  }
  const emps = await lark.getAllEmployees(larkToken).catch(() => []);
  const teamMembers = {};
  emps.forEach(e => {
    const nm = (e['ชื่อ - นามสกุล'] || '').toString().split('(')[0].trim();
    if (!nm) return;
    (e['ชุด'] || '').toString().split(',').map(x => x.trim()).filter(Boolean).forEach(t => {
      (teamMembers[t] = teamMembers[t] || []).push(nm);
    });
  });
  const sameName = (a, b) => a && b && (a.includes(b) || b.includes(a));
  const dayKey = ts => Math.floor((ts + 7 * 3600000) / 86400000);
  const today = dayKey(Date.now());
  const out = [];
  for (const a of items) {
    const f = a.fields || {};
    const teams = Array.isArray(f['ชุด']) ? f['ชุด'].map(t => typeof t === 'object' ? (t.text || t.value || '') : t.toString()).filter(Boolean) : (f['ชุด'] ? [f['ชุด'].toString()] : []);
    const named = Array.isArray(f['สมาชิก']) ? f['สมาชิก'].map(m => typeof m === 'object' ? (m.text || m.value || '') : m.toString()).filter(Boolean) : (f['สมาชิก'] ? [f['สมาชิก'].toString()] : []);
    let involved = false;
    for (const t of teams) {
      if (!myTeams.includes(t)) continue;
      if (named.length === 0) { involved = true; break; }
      const members = teamMembers[t] || [];
      const matched = named.filter(m => members.some(tm => sameName(tm, m)));
      if (matched.length === 0) { involved = true; break; }            // ชุดนี้ไม่มีใครถูกระบุชื่อ = ไปทั้งชุด
      if (matched.some(m => sameName(myName, m))) { involved = true; break; } // ระบุชื่อ และมีเราอยู่
    }
    if (!involved) continue;
    const start = f['วันที่เริ่ม'], end = f['วันสิ้นสุด'] || f['วันที่เริ่ม'];
    if (!start) continue;
    if (dayKey(end) < today) continue; // จบไปแล้ว
    out.push({
      start, end,
      jobNo: asText(f['JOB']) || '—',
      company: asText(f['บริษัท']) || '—',
      province: asText(f['จังหวัด']) || '—',
      detail: asText(f['รายละเอียดงาน']) || '—',
      car: asText(f['รถที่ใช้ออกหน้างาน']) || '—',
      team: teams.filter(t => myTeams.includes(t)).join(', '),
    });
  }
  out.sort((x, y) => x.start - y.start);
  return out;
}

function buildMyJobsFlex(myName, list) {
  const fmt = ts => { const d = new Date(ts + 7 * 3600000); return d.getUTCDate() + '/' + (d.getUTCMonth() + 1) + '/' + (d.getUTCFullYear() + 543); };
  const RENDER_URL = process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com';
  const shown = list.slice(0, 8);
  const rows = shown.length
    ? shown.map(j => ({
        type: 'box', layout: 'vertical', spacing: 'xs', margin: 'md', paddingAll: '10px', backgroundColor: '#F5F6F8', cornerRadius: '8px',
        contents: [
          { type: 'text', text: (j.jobNo + ' · ' + j.company).slice(0, 60), weight: 'bold', size: 'sm', color: '#1E3A5F', wrap: true },
          { type: 'text', text: '📅 ' + fmt(j.start) + (j.end && j.end !== j.start ? ' – ' + fmt(j.end) : ''), size: 'xs', color: '#111827' },
          { type: 'text', text: '📍 ' + j.province + (j.car && j.car !== '—' ? ' · 🚚 ' + j.car : ''), size: 'xs', color: '#6B7280', wrap: true },
          { type: 'text', text: String(j.detail).slice(0, 80), size: 'xs', color: '#6B7280', wrap: true },
        ]
      }))
    : [{ type: 'text', text: 'ยังไม่มีงานที่ถึงคิวคุณในตอนนี้ครับ', size: 'sm', color: '#6B7280', margin: 'md', wrap: true }];
  if (list.length > shown.length) rows.push({ type: 'text', text: 'และอีก ' + (list.length - shown.length) + ' งาน — ดูทั้งหมดที่ปฏิทิน', size: 'xs', color: '#C9A227', margin: 'md' });
  return {
    type: 'flex', altText: '📋 งานของ ' + (myName || 'ฉัน'),
    contents: {
      type: 'bubble',
      header: { type: 'box', layout: 'vertical', backgroundColor: '#1E3A5F', paddingAll: '14px', contents: [
        { type: 'text', text: '📋 งานของฉัน', color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: myName || '', color: '#C9A227', size: 'xs', margin: 'xs' },
      ] },
      body: { type: 'box', layout: 'vertical', paddingAll: '12px', contents: rows },
      footer: { type: 'box', layout: 'vertical', paddingAll: '10px', contents: [
        { type: 'button', style: 'primary', color: '#1A3358', height: 'sm', action: { type: 'uri', label: '📅 ดูปฏิทิน', uri: RENDER_URL + '/calendar' } }
      ] }
    }
  };
}

// ════════════════════════════════════════════════════════
// LINE Webhook
// ════════════════════════════════════════════════════════
app.post('/webhook', async (req, res) => {
  res.sendStatus(200);
  try {
    const events = req.body.events || [];
    if (!events.length) return;
    const event = events[0];

    if (event.type === 'postback') { await handlePostback(event); return; }
    if (event.type !== 'message' || event.message.type !== 'text') return;

    const userId     = event.source.userId;
    const replyToken = event.replyToken;
    const msg        = event.message.text.trim();

    if (msg === 'id') { await reply(replyToken, 'User ID: ' + userId); return; }

    // ลางาน: ตอบทันที ไม่ต้องรอดึงข้อมูลพนักงาน/โปรไฟล์ (ทำให้เร็ว)
    if (msg === 'ลางาน') {
      const { y2026, y2027 } = leaveFormLinks();
      const cur = currentLeaveCycleYear();
      const mk = (url, label, primary) => ({ type: 'button', style: primary ? 'primary' : 'secondary', color: primary ? '#1E3A5F' : undefined, action: { type: 'uri', label, uri: url } });
      const buttons = [];
      if (y2026) buttons.push(mk(y2026, '📝 ลาปี 2026 (ก่อน 26 ธ.ค.)', cur === 2026));
      if (y2027) buttons.push(mk(y2027, '📝 ลาปี 2027 (26 ธ.ค.+)', cur === 2027));
      if (!buttons.length) { await reply(replyToken, 'ยังไม่ได้ตั้งลิงก์ฟอร์มลางาน กรุณาแจ้งผู้ดูแลระบบครับ'); return; }
      await reply(replyToken, { type: 'flex', altText: 'เลือกปีลา', contents: { type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '20px', contents: [
        { type: 'text', text: '📝 ลางาน', weight: 'bold', size: 'lg', color: '#1E3A5F' },
        { type: 'text', text: 'เลือกปีลาตามวันที่เริ่มลา', size: 'sm', color: '#888888', wrap: true },
        { type: 'box', layout: 'vertical', spacing: 'sm', margin: 'md', contents: buttons }
      ] } } });
      return;
    }

    let larkToken = null;
    try { larkToken = await lark.getToken(); } catch(e) {}

    if (msg === 'ขอสลิปเงินเดือน' || msg === 'ขอสลีปเงินเดือน') {
      await handleDocRequest(replyToken, userId, larkToken, 'payslip'); return;
    }
    if (msg === 'ขอใบรับรองเงินเดือน') {
      await handleDocRequest(replyToken, userId, larkToken, 'certificate'); return;
    }

    if (msg.includes('เลือกเดือน:')) {
      const clean       = msg.trim();
      const firstColon  = clean.indexOf(':');
      const secondColon = clean.indexOf(':', firstColon + 1);
      const month = clean.substring(firstColon + 1, secondColon).trim();
      const reqId = clean.substring(secondColon + 1).trim();
      await handleMonthSelected(replyToken, userId, month, reqId); return;
    }

    const profile  = await getProfile(userId);
    const imgUrl   = profile?.pictureUrl || 'https://cdn-icons-png.flaticon.com/512/3135/3135715.png';
    let employee = null;
try {
  if (larkToken) employee = await lark.findByLineId(larkToken, userId);
} catch(e) {
  if (e.response?.status === 429 || e.message?.includes('429')) {
    console.log('[webhook] Lark 429 → fallback Employees sheet');
  }
}
// fallback Sheets ถ้า Lark 429
if (!employee) {
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Employees!A:AB' });
    const rows = r.data.values || [];
    const header = rows[0] || [];
    const col = name => header.findIndex(h => h.trim() === name.trim());
    const empRow = rows.slice(1).find(row => (row[col('Line ID')]||'').trim() === userId);
    if (empRow) {
      const g = name => empRow[col(name)] || '';
      employee = {
        'ชื่อ - นามสกุล': g('ชื่อ - นามสกุล'),
        'ชุด':             g('ชุด'),
        'ตำแหน่ง':        g('ตำแหน่ง'),
        'ประเภท':          g('ประเภท'),
        'รหัสพนักงาน':    g('รหัสพนักงาน'),
      };
    }
  } catch(e2) { console.error('Employees sheet fallback:', e2.message); }
}

    if (employee) {
      // ตรวจว่าพิมพ์ "เช็ควันลา" ตรงๆ เท่านั้น
      if (msg === 'ลงทะเบียน') {
        const nm = (employee['ชื่อ - นามสกุล'] || employee['ชื่อ-นามสกุล'] || '').toString();
        await reply(replyToken, '✅ คุณลงทะเบียนเรียบร้อยแล้ว' + (nm ? '\nชื่อ: ' + nm : '') + ((employee['ชุด'] || '').toString().trim() ? '\nชุด: ' + employee['ชุด'] : '') + '\nหากข้อมูลไม่ถูกต้อง กรุณาแจ้ง HR ครับ');
        return;
      }
      // ── งานของฉัน: ตอบด้วย reply (ฟรี ไม่กินโควต้า push) ──
      if (['งานของฉัน','งานฉัน','ตารางงาน','งานของฉันมีอะไรบ้าง'].includes(msg)) {
        try {
          const myName = (employee['ชื่อ - นามสกุล'] || employee['ชื่อ-นามสกุล'] || '').toString().split('(')[0].trim();
          const myTeams = (employee['ชุด'] || '').toString().split(',').map(x => x.trim()).filter(Boolean);
          const jobsList = await getMyUpcomingJobs(larkToken, myName, myTeams);
          await reply(replyToken, buildMyJobsFlex(myName, jobsList));
        } catch (e) {
          console.error('[my-jobs] error:', e.message);
          await reply(replyToken, '⚠️ ดึงตารางงานไม่สำเร็จ ลองใหม่อีกครั้ง หรือแจ้งหัวหน้าครับ');
        }
        return;
      }
      // ตรวจว่าพิมพ์ "เช็ควันลา" ตรงๆ เท่านั้น
      if (msg === 'งานวันนี้') {
        const team = (employee['ชุด'] || '').toString().trim();
        if (!team) {
          await reply(replyToken, '⚠️ ยังไม่ได้กำหนดชุดให้คุณ กรุณาติดต่อหัวหน้าครับ');
          return;
        }
        const rawName = employee['ชื่อ - นามสกุล'] || employee['ชื่อ-นามสกุล'] || '';
        const empName = rawName.split('(')[0].trim();
        const jobs = await lark.getJobsToday(larkToken, team, empName);
        if (!jobs.length) {
          await reply(replyToken, `📋 ${team} — วันนี้ไม่มีงานที่ได้รับมอบหมายครับ`);
          return;
        }
        const bubbles = jobs.map(j => ({
          type: 'bubble',
          header: {
            type: 'box', layout: 'vertical',
            backgroundColor: '#1E3A5F', paddingAll: '14px',
            contents: [{ type: 'text', text: `🔧 ${team}`, color: '#C9A227', weight: 'bold', size: 'md' }]
          },
          body: {
            type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
            contents: [
              { type: 'text', text: (j['JOB'] || '—'), weight: 'bold', wrap: true, size: 'sm', color: '#1E3A5F' },
              { type: 'separator', margin: 'sm' },
              { type: 'box', layout: 'horizontal', margin: 'sm', contents: [
                { type: 'text', text: '🏭', flex: 0, size: 'sm' },
                { type: 'text', text: (j['บริษัท'] || '—'), size: 'sm', color: '#555555', wrap: true, margin: 'sm' }
              ]},
              { type: 'box', layout: 'horizontal', contents: [
                { type: 'text', text: '📍', flex: 0, size: 'sm' },
                { type: 'text', text: (j['จังหวัด'] || '—'), size: 'sm', color: '#555555', margin: 'sm' }
              ]},
              { type: 'box', layout: 'horizontal', contents: [
                { type: 'text', text: '📝', flex: 0, size: 'sm' },
                { type: 'text', text: (j['รายละเอียดงาน'] || '—'), size: 'sm', color: '#888888', wrap: true, margin: 'sm' }
              ]},
              { type: 'box', layout: 'horizontal', contents: [
                { type: 'text', text: '🚗', flex: 0, size: 'sm' },
                { type: 'text', text: (j['รถที่ใช้ออกหน้างาน'] || '—'), size: 'sm', color: '#888888', margin: 'sm' }
              ]},
              { type: 'separator', margin: 'sm' },
              { type: 'text', text: '🔖 ' + (j['สถานะ'] || '—'), size: 'xs', color: '#888888', margin: 'sm' },
            ]
          }
        }));
        await reply(replyToken, {
          type: 'flex', altText: `งานวันนี้ ${team}`,
          contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles }
        });
        return;
      }
      if (msg === 'เช็ควันลา') {
        try {
          // ── Lark เป็นแหล่งความจริงเดียว: สิทธิ์/คงเหลือ อ่านจากเรคคอร์ดพนักงานใน Lark ตรงๆ ไม่คำนวณเอง ไม่แตะ Sheet ──
          const hasBalance = employee && employee['คงเหลือพักร้อน'] !== undefined;
          if (!hasBalance) {
            await reply(replyToken, 'ตอนนี้ดึงข้อมูลวันลาจาก Lark ไม่ได้ ลองใหม่อีกครั้งในอีกสักครู่นะครับ');
            return;
          }
          await reply(replyToken, createLeaveCard(employee, imgUrl));
        } catch(e) {
          console.error('เช็ควันลา error:', e.message);
          await reply(replyToken, 'ตอนนี้ดึงข้อมูลวันลาไม่ได้ ลองใหม่อีกครั้งนะครับ');
        }
      } else {
        await reply(replyToken, {
          type: 'flex', altText: 'กรุณาเลือกหัวข้อที่ต้องการ',
          contents: {
            type: 'bubble',
            body: { type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '20px',
              contents: [
                { type: 'text', text: '📋 TPE HR Connect', weight: 'bold', size: 'lg', color: '#1E3A5F' },
                { type: 'text', text: 'กรุณาเลือกหัวข้อที่ต้องการครับ', size: 'sm', color: '#888888', margin: 'sm', wrap: true },
                { type: 'separator', margin: 'md' },
                { type: 'box', layout: 'vertical', spacing: 'sm', margin: 'md', contents: [
                  { type: 'button', style: 'secondary', action: { type: 'message', label: '📝 ลงทะเบียน', text: 'ลงทะเบียน' }},
                  { type: 'button', style: 'primary', color: '#1E3A5F', action: { type: 'message', label: '💰 ขอสลิปเงินเดือน', text: 'ขอสลิปเงินเดือน' }},
                  { type: 'button', style: 'secondary', action: { type: 'message', label: '📋 ขอใบรับรองเงินเดือน', text: 'ขอใบรับรองเงินเดือน' }},
                  { type: 'button', style: 'secondary', action: { type: 'message', label: '📅 เช็ควันลา', text: 'เช็ควันลา' }},
                  { type: 'button', style: 'secondary', action: { type: 'message', label: '🗓️ เช็คตารางงานของฉัน', text: 'งานของฉัน' }},
                  { type: 'button', style: 'primary', color: '#C9A227', action: { type: 'message', label: '🔧 งานวันนี้', text: 'งานวันนี้' }},
                ]}
              ]
            }
          }
        });
      }

    } else {
      // ลงทะเบียน — ตรวจสอบ ลงเทียน ซ้ำ
      if (['ลงทะเบียน','เปิดใช้งาน','ลงทะเบียนเปิดใช้งานระบบ'].includes(msg)) {
        await reply(replyToken, '📝 ลงทะเบียนเปิดใช้งานระบบ\nกรุณาพิมพ์ "ชื่อ-นามสกุลจริง" ของคุณส่งมาได้เลยครับ');
        return;
      }
      if (msg.length < 2) { await reply(replyToken, '⚠️ กรุณาพิมพ์ชื่อจริง เพื่อลงทะเบียนครับ'); return; }
      await reply(replyToken, await lark.register(larkToken, msg, userId));
    }

  } catch (err) { console.error('webhook error:', err.message); }
});

// ════════════════════════════════════════════════════════
// พนักงานขอเอกสาร → ถามเดือน
// ════════════════════════════════════════════════════════
async function handleDocRequest(replyToken, userId, larkToken, docType) {
  const emp = await lark.findByLineId(larkToken, userId);
  if (!emp) { await reply(replyToken, '❌ ไม่พบข้อมูลของคุณ กรุณาลงทะเบียนก่อนนะครับ'); return; }

  const rawName   = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || 'พนักงาน';
  const empName   = payroll.normName(rawName.split('(')[0].split('（')[0]);
  const requestId = (docType === 'payslip' ? 'PAY' : 'CERT') + '_' + userId + '_' + Date.now();

  // ── อ่าน field 'ประเภท' จาก Lark ─────────────────────────
  const rawType = (emp['ประเภท'] || 'รายเดือน').toString().trim();
  const payType = rawType.includes('รายวัน') ? 'daily' : 'monthly';
  console.log(`${empName} → ประเภท: "${rawType}" → payType: ${payType}`);

  pending[requestId]    = { empName, empLineId: userId, docType, larkToken, payType };
  requestLog[requestId] = { empName, empLineId: userId, docType, payType, status: 'pending', time: Date.now() };
  savePendingToSheet(requestId, pending[requestId]).catch(() => {});

  // ── ดึงเดือน กรองเฉพาะประเภทของพนักงานคนนี้ ──────────────
  const allMonths   = await payroll.getAvailableMonths();
  // เรียงเดือนจากเก่าไปใหม่ตามลำดับเวลาจริง
  const thMonths = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
                    'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
  const parseMonthKey = s => {
    const m = thMonths.findIndex(n => s.includes(n));
    const y = parseInt((s.match(/25\d\d/) || ['0'])[0]) || 0;
    return y * 100 + m;
  };
  const validMonths = allMonths
    .filter(m => m.payType === payType)
    .map(m => m.month)
    .filter(m => m && m.trim().length > 0)
    .sort((a, b) => parseMonthKey(a) - parseMonthKey(b))
    .slice(-13);

  const docLabel  = docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';
  const typeLabel = rawType === 'รายวัน' ? 'รายวัน' : 'รายเดือน';

  if (validMonths.length === 0) {
    await reply(replyToken, `⚠️ ยังไม่มีข้อมูล${typeLabel}ในระบบ กรุณาให้ HR อัปโหลดไฟล์ Excel ก่อนนะครับ`);
    return;
  }

  // encode months เป็น index เพื่อหลีกเลี่ยงปัญหา | ใน Thai
  // validMonths = ['มีนาคม 2569','เมษายน 2569','พฤษภาคม 2569']
  // postback: MULTI|reqId|idx1,idx2,idx3
  const makeCard = (idxArr, label, emoji) => {
    const ms = idxArr.map(i => validMonths[i]);
    const body_items = ms.map(m => ({
      type: 'box', layout: 'horizontal',
      contents: [{ type: 'text', text: '• ' + m, size: 'sm', color: '#555555', wrap: true }]
    }));
    return {
      type: 'bubble', size: 'micro',
      header: {
        type: 'box', layout: 'vertical',
        backgroundColor: '#1E3A5F', paddingAll: '12px',
        contents: [{ type: 'text', text: emoji + ' ' + label, color: '#ffffff', weight: 'bold', size: 'sm', align: 'center' }]
      },
      body: {
        type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px',
        contents: [
          { type: 'text', text: docLabel, size: 'xs', color: '#888888', align: 'center' },
          { type: 'separator', margin: 'sm' },
          ...body_items
        ]
      },
      footer: {
        type: 'box', layout: 'vertical', paddingAll: '10px',
        contents: [{
          type: 'button', style: 'primary', color: '#C9952A', height: 'sm',
          action: { type: 'postback', label: 'เลือก ' + label, data: 'MULTI|' + requestId + '|' + idxArr.join(',') }
        }]
      }
    };
  };

  const n = validMonths.length;
  const bubbles = [];
  // 1 เดือนล่าสุด (ทุกประเภทเอกสาร)
  bubbles.push(makeCard([n-1], '1 เดือนล่าสุด', '📄'));
  // 3 และ 6 เดือนล่าสุด — เฉพาะสลิปเงินเดือนเท่านั้น
  if (docType === 'payslip') {
    if (n >= 2) {
      const idx3 = Array.from({length: Math.min(3,n)}, (_,i) => n - Math.min(3,n) + i);
      bubbles.push(makeCard(idx3, idx3.length + ' เดือนล่าสุด', '📋'));
    }
    if (n >= 4) {
      const idx6 = Array.from({length: Math.min(6,n)}, (_,i) => n - Math.min(6,n) + i);
      bubbles.push(makeCard(idx6, idx6.length + ' เดือนล่าสุด', '📁'));
    }
  }

  await reply(replyToken, {
    type: 'flex', altText: 'เลือกช่วงเวลา' + docLabel,
    contents: { type: 'carousel', contents: bubbles }
  });
}

// ════════════════════════════════════════════════════════
// พนักงานเลือกเดือน → แจ้ง HR
// ════════════════════════════════════════════════════════
async function handleMonthSelected(replyToken, userId, month, requestId, allMonths) {
  const req = pending[requestId];
  if (!req) { await reply(replyToken, '⚠️ คำขอหมดอายุ กรุณาขอใหม่อีกครั้งครับ'); return; }

  // เก็บ allMonths ถ้ามี (กรณีเลือกหลายเดือน)
  req.months = allMonths && allMonths.length > 1 ? allMonths : [month];
  req.month  = req.months.join(', ');
  if (requestLog[requestId]) requestLog[requestId].month = req.month;
  const docLabel = req.docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';

  // ── โหมดส่งอัตโนมัติ (ไม่ต้องรอ HR อนุมัติ) ──────────────
  // ตั้ง DOC_AUTO_APPROVE=false ใน Render ถ้าอยากกลับไปใช้ระบบรออนุมัติ
  if (DOC_AUTO_APPROVE) {
    await reply(replyToken, {
      type: 'flex', altText: 'กำลังสร้างเอกสาร',
      contents: { type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '20px',
        contents: [
          { type: 'text', text: '⏳ กำลังสร้างเอกสาร', weight: 'bold', size: 'lg', color: '#06C755' },
          { type: 'text', text: docLabel, size: 'sm', color: '#555555', margin: 'sm' },
          { type: 'text', text: `เดือน: ${month}`, size: 'sm', color: '#888888', margin: 'xs', wrap: true },
          { type: 'text', text: 'ระบบจะส่งไฟล์ให้ในแชทนี้ภายในไม่กี่วินาทีครับ', size: 'sm', color: '#888888', wrap: true, margin: 'md' },
        ]
      }}
    });
    autoIssueDoc(requestId).catch(e => console.error('autoIssueDoc:', e.message));
    return;
  }

  await reply(replyToken, {
    type: 'flex', altText: 'ส่งคำขอแล้ว',
    contents: { type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '20px',
      contents: [
        { type: 'text', text: '✅ ส่งคำขอแล้ว', weight: 'bold', size: 'lg', color: '#06C755' },
        { type: 'text', text: docLabel, size: 'sm', color: '#555555', margin: 'sm' },
        { type: 'text', text: `เดือน: ${month}`, size: 'sm', color: '#888888', margin: 'xs' },
        { type: 'text', text: 'HR จะตรวจสอบและส่ง PDF กลับมาให้คุณเร็วๆ นี้ครับ', size: 'sm', color: '#888888', wrap: true, margin: 'md' },
      ]
    }}
  });

  await notifyHR(requestId, req.empName, docLabel, month, userId);
}

// ════════════════════════════════════════════════════════
// ส่งเอกสารให้พนักงานทันที (ไม่ผ่านการอนุมัติของ HR)
// ════════════════════════════════════════════════════════
const DOC_AUTO_APPROVE = String(process.env.DOC_AUTO_APPROVE || 'true').toLowerCase() !== 'false';

async function autoIssueDoc(rid) {
  const req = pending[rid];
  if (!req) return;
  if (req.processing) return;          // กันกดซ้ำ
  req.processing = true;

  const docLabel = req.docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';
  try {
    const safeName = req.empName.replace(/[^ก-๙a-zA-Z0-9 ]/g, '').trim();
    const months   = req.months || [req.month];
    const filename = docLabel + '_' + safeName + '_' + months.join('-') + '.pdf';

    const pdfBuffers = [];
    for (const m of months) {
      const empData = await payroll.getEmployeePayroll(req.empName, m, req.payType || 'monthly');
      if (!empData) { console.error(`[autoIssue] ไม่พบข้อมูล ${req.empName} ${m}`); continue; }
      pdfBuffers.push(req.docType === 'payslip'
        ? await payslip.createFromPayroll(empData)
        : await cert.createFromPayroll(empData));
    }

    if (!pdfBuffers.length) {
      await push(req.empLineId, `❌ ไม่พบข้อมูล${docLabel}ของเดือนที่เลือก กรุณาติดต่อ HR ครับ`).catch(() => {});
      req.processing = false;
      return;
    }

    const htmlArr   = pdfBuffers.map(b => b._html || '');
    const pdfBuffer = pdfBuffers.length === 1 ? pdfBuffers[0] : await mergePdfs(pdfBuffers);

    const sendResult = await sendDocToLine(req.empLineId, htmlArr, pdfBuffer, filename);

    // ส่งเข้า LINE ไม่สำเร็จ (เช่น quota หมด) → เก็บไว้ให้ HR โหลดส่งเองจากหน้า Portal
    if (sendResult?.fallback) {
      const tok = require('crypto').randomBytes(8).toString('hex');
      payslip.pdfStore[tok] = { buffer: pdfBuffer, filename };
      portalPdfs[tok] = {
        token: tok, url: `${process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com'}/pdf/${tok}`, filename,
        empName: req.empName, empLineId: req.empLineId, label: docLabel, month: req.month, time: Date.now(),
      };
      await push(req.empLineId, `⚠️ ระบบส่งไฟล์อัตโนมัติไม่สำเร็จ HR จะส่ง${docLabel}ให้ภายหลังครับ`).catch(() => {});
    }

    delete pending[rid];
    deletePendingFromSheet(rid).catch(() => {});
    if (requestLog[rid]) requestLog[rid].status = 'sent';
    await sheet.log({ name: req.empName, month: req.month, docType: req.docType });
    await appendAuditLog('auto-send', req, 'ระบบ (ไม่ต้องอนุมัติ)');
  } catch (err) {
    console.error('autoIssueDoc error:', err.message);
    req.processing = false;
    await push(req.empLineId, `❌ สร้าง${docLabel}ไม่สำเร็จ กรุณาลองใหม่อีกครั้ง หรือติดต่อ HR ครับ`).catch(() => {});
  }
}

// ════════════════════════════════════════════════════════
// แจ้ง HR
// ════════════════════════════════════════════════════════
async function notifyHR(requestId, empName, docType, month, empUserId) {
  const now = new Date().toLocaleString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' });
  const result = await push(HR_USER_ID, {
    type: 'flex', altText: `คำขอ${docType} จาก ${empName}`,
    contents: {
      type: 'bubble',
      header: { type: 'box', layout: 'vertical', backgroundColor: '#1E3A5F', paddingAll: '16px',
        contents: [
          { type: 'text', text: 'คำขอเอกสาร HR', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: docType, color: '#B8D4F0', size: 'sm', margin: 'xs' },
        ]},
      body: { type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
        contents: [
          { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'พนักงาน', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: empName, size: 'sm', weight: 'bold', flex: 5, wrap: true }]},
          { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'เดือน', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: month, size: 'sm', flex: 5 }]},
          { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'ประเภทเอกสาร', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: docType, size: 'sm', flex: 5 }]},
          { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'เวลาขอ', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: now, size: 'sm', flex: 5 }]},
        ]},
      footer: { type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '12px',
        contents: [
          { type: 'button', style: 'primary', color: '#1B7F4E', height: 'sm', action: { type: 'postback', label: 'อนุมัติ และส่ง PDF', data: 'A|' + requestId }},
          { type: 'button', style: 'secondary', height: 'sm', action: { type: 'postback', label: 'ปฏิเสธ', data: 'R|' + requestId }},
        ]}
    }
  });
  // ถ้า LINE quota หมด บันทึกใน pendingNotify เพื่อให้ Portal แสดง
  if (result?.fallback) {
    pendingNotify[requestId] = { requestId, empName, docType, month, empUserId, time: Date.now() };
    console.log('pendingNotify saved:', requestId);
  }
}

// ════════════════════════════════════════════════════════
// Postback: HR กดอนุมัติ/ปฏิเสธ
// ════════════════════════════════════════════════════════
async function handlePostback(event) {
  const hrUserId = event.source.userId;
  const data     = event.postback.data;
  const action   = data.startsWith('A|') ? 'approve' : data.startsWith('R|') ? 'reject' : null;
  const rid      = action ? data.slice(2) : null;

  // พนักงานเลือกหลายเดือน (Flex carousel)
  if (data.startsWith('MULTI|')) {
    // format: MULTI|requestId|idx1,idx2,idx3
    const parts   = data.split('|');
    const reqId   = parts[1];
    const idxList = parts[2].split(',').map(Number);
    // ดึง validMonths จาก pending
    const req2 = pending[reqId];
    if (!req2) { await reply(event.replyToken, '⚠️ คำขอหมดอายุ กรุณาขอใหม่ครับ'); return; }
    const allM  = await payroll.getAvailableMonths();
    const thMon = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
                   'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
    const parseKey = s => { const mi = thMon.findIndex(n => s.includes(n)); const yr = parseInt((s.match(/25[0-9]{2}/) || ['0'])[0]); return yr*100+mi; };
    const vMonths = allM.filter(m => m.payType === req2.payType).map(m => m.month)
      .filter(m => m && m.trim()).sort((a,b) => parseKey(a)-parseKey(b));
    const months = idxList.map(i => vMonths[i]).filter(Boolean);
    if (!months.length) { await reply(event.replyToken, '⚠️ ไม่พบข้อมูลเดือนที่เลือก'); return; }
    await handleMonthSelected(event.replyToken, event.source.userId, months[months.length-1], reqId, months);
    return;
  }

  if (action === 'reject') {
    const req = pending[rid] || {};
    if (req.empLineId) await push(req.empLineId, '❌ คำขอ' + (req.docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน') + 'ของคุณถูกปฏิเสธ กรุณาติดต่อ HR โดยตรงครับ');
    await push(hrUserId, '✅ ปฏิเสธคำขอของ ' + (req.empName || 'พนักงาน') + ' แล้ว');
    delete pending[rid];
    deletePendingFromSheet(rid).catch(() => {});
    if (requestLog[rid]) requestLog[rid].status = 'rejected';
    await appendAuditLog('reject', req, hrUserId);
    return;
  }

  if (action === 'approve') {
    const req = pending[rid];
    if (!req) { await push(hrUserId, '⚠️ ไม่พบคำขอนี้ อาจดำเนินการไปแล้ว'); return; }

    await push(hrUserId, `⏳ กำลังสร้าง PDF สำหรับ ${req.empName} เดือน ${req.month}...`);
    try {
      const docLabel = req.docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';
      const safeName = req.empName.replace(/[^ก-๙a-zA-Z0-9 ]/g, '').trim();
      const months   = req.months || [req.month];
      const filename = docLabel + '_' + safeName + '_' + months.join('-') + '.pdf';

      // สร้าง PDF ทีละเดือน แล้วรวมเป็นไฟล์เดียว
      const pdfBuffers = [];
      for (const m of months) {
        const empData = await payroll.getEmployeePayroll(req.empName, m, req.payType || 'monthly');
        if (!empData) {
          await push(hrUserId, `❌ ไม่พบข้อมูลเงินเดือนของ ${req.empName} เดือน ${m}`);
          continue;
        }
        const buf = req.docType === 'payslip'
          ? await payslip.createFromPayroll(empData)
          : await cert.createFromPayroll(empData);
        pdfBuffers.push(buf);
      }

      if (!pdfBuffers.length) return;

      // รวม PDF หลายหน้า
      const htmlArr   = pdfBuffers.map(b => b._html || '');
      const pdfBuffer = pdfBuffers.length === 1
        ? pdfBuffers[0]
        : await mergePdfs(pdfBuffers);

      // ส่งรูปทุกเดือน + ลิงก์ PDF รวม
      const sendResult = await sendDocToLine(req.empLineId, htmlArr, pdfBuffer, filename);
      delete pending[rid];
      deletePendingFromSheet(rid).catch(() => {});
      if (requestLog[rid]) requestLog[rid].status = 'sent';
      // log เดือนแรก (สำหรับ multi-month ใช้ข้อมูลรวม)
      await sheet.log({ name: req.empName, month: req.month, docType: req.docType });
      await appendAuditLog('approve', req, hrUserId);

    } catch(err) {
      console.error('approve error:', err.message);
      await push(hrUserId, `❌ เกิดข้อผิดพลาด: ${err.message}`);
    }
  }
}

// ════════════════════════════════════════════════════════
// HR อัปโหลด Excel
// ════════════════════════════════════════════════════════
app.post('/upload-payroll', requirePortalAuth, upload.single('file'), async (req, res) => {
  res.json({ ok: true, message: 'กำลังประมวลผล...' });
  try {
    const file = req.file;
    if (!file) return;
    const data    = await payroll.parseXls(file.path);
    const { month, rows, type } = data;
    const payType = type || req.body.payType || 'monthly';
    console.log(`เดือน ${month} จำนวน ${rows.length} คน ประเภท: ${payType}`);
    await payroll.savePayrollToSheet(month, rows, payType);
    fs.unlinkSync(file.path);
    if (req.body.notifyUserId) {
      await push(req.body.notifyUserId, `✅ อัปโหลดข้อมูล${payType === 'daily' ? 'รายวัน' : 'รายเดือน'} เดือน ${month} สำเร็จ\nจำนวนพนักงาน: ${rows.length} คน`);
    }
  } catch(err) { console.error('upload-payroll error:', err.message); }
});

// ════════════════════════════════════════════════════════
// Flex Card วันลา
// ════════════════════════════════════════════════════════
function createLeaveCard(emp, imgUrl) {
  const d = { name: emp['ชื่อ - นามสกุล'] || 'พนักงาน', vacationTotal: emp['สิทธิ์พักร้อน']||'0', vacationLeft: emp['คงเหลือพักร้อน']||'0', personalTotal: emp['สิทธิ์ลากิจ']||'0', personalLeft: emp['คงเหลือลากิจ']||'0', sickTotal: emp['สิทธิ์ลาป่วย']||'0', sickLeft: emp['คงเหลือลาป่วย']||'0', birthdayTotal: emp['สิทธิ์วันเกิด']||'0', birthdayLeft: emp['คงเหลือลาวันเกิด']||'0', maternityTotal: emp['สิทธิ์ลาคลอด']||'0', maternityLeft: emp['คงเหลือลาคลอด']||'0' };
  return { type: 'flex', altText: `สรุปวันลาของ ${d.name}`, contents: { type: 'bubble', size: 'giga', body: { type: 'box', layout: 'vertical', paddingAll: '0px', contents: [ { type: 'box', layout: 'horizontal', backgroundColor: '#06C755', paddingAll: '20px', contents: [ { type: 'box', layout: 'vertical', flex: 0, width: '70px', height: '70px', cornerRadius: '100px', borderColor: '#ffffff', borderWidth: '2px', contents: [{ type: 'image', url: imgUrl, aspectMode: 'cover', size: 'full' }] }, { type: 'box', layout: 'vertical', flex: 1, paddingStart: '15px', justifyContent: 'center', contents: [ { type: 'text', text: d.name, color: '#ffffff', weight: 'bold', size: 'lg', wrap: true }, { type: 'text', text: 'พนักงาน', color: '#E5E5E5', size: 'sm' } ]} ] }, { type: 'box', layout: 'vertical', paddingAll: '20px', spacing: 'md', contents: [ { type: 'text', text: 'วันลาคงเหลือ', weight: 'bold', color: '#888888', size: 'xs' }, leaveRow('🏖','ลาพักร้อน',d.vacationTotal,d.vacationLeft,'#F39C12'), { type: 'separator', color: '#F0F0F0' }, leaveRow('🚗','ลากิจ',d.personalTotal,d.personalLeft,'#3498DB'), { type: 'separator', color: '#F0F0F0' }, leaveRow('😷','ลาป่วย',d.sickTotal,d.sickLeft,'#E74C3C'), { type: 'separator', color: '#F0F0F0' }, leaveRow('🎂','ลาวันเกิด',d.birthdayTotal,d.birthdayLeft,'#9B59B6'), { type: 'separator', color: '#F0F0F0' }, leaveRow('👶','ลาคลอด',d.maternityTotal,d.maternityLeft,'#FF69B4') ] }, { type: 'box', layout: 'vertical', backgroundColor: '#F9F9F9', paddingAll: '10px', contents: [{ type: 'text', text: 'อัปเดตข้อมูลล่าสุดจากระบบ HR', color: '#AAAAAA', size: 'xxs', align: 'center' }] } ] } } };
}
function leaveRow(icon, label, total, left, color) {
  return { type: 'box', layout: 'horizontal', alignItems: 'center', contents: [ { type: 'box', layout: 'horizontal', flex: 7, contents: [ { type: 'text', text: icon, size: 'xl', flex: 0, margin: 'sm' }, { type: 'box', layout: 'vertical', paddingStart: '10px', contents: [ { type: 'text', text: label, size: 'sm', weight: 'bold', color: '#333333' }, { type: 'text', text: `สิทธิ์ทั้งหมด ${total} วัน`, size: 'xxs', color: '#AAAAAA' } ] } ] }, { type: 'box', layout: 'vertical', flex: 3, alignItems: 'flex-end', contents: [ { type: 'text', text: String(left), size: 'xxl', weight: 'bold', color }, { type: 'text', text: 'วัน', size: 'xxs', color } ] } ] };
}

const sleep = ms => new Promise(r => setTimeout(r, ms));

async function reply(replyToken, msg) {
  if (!replyToken) return; // replyToken หมดอายุ ข้ามได้
  const messages = typeof msg === 'string' ? [{ type: 'text', text: msg }] : [msg];
  try {
    await axios.post('https://api.line.me/v2/bot/message/reply',
      { replyToken, messages },
      { headers: { Authorization: `Bearer ${LINE_TOKEN}` } }
    );
  } catch (err) {
    console.error('reply error:', err.response?.data || err.message);
  }
}

async function push(userId, msg) {
  const messages = typeof msg === 'string' ? [{ type: 'text', text: msg }] : [msg];
  await sleep(300);
  try {
    await axios.post('https://api.line.me/v2/bot/message/push',
      { to: userId, messages },
      { headers: { Authorization: `Bearer ${LINE_TOKEN}` } }
    );
    return { ok: true };
  } catch (err) {
    if (err.response?.status === 429) {
      console.log('LINE push quota exhausted (429) — using portal fallback');
      return { fallback: true };
    }
    throw err;
  }
}
async function getProfile(userId) {
  try { const r = await axios.get(`https://api.line.me/v2/bot/profile/${userId}`, { headers: { Authorization: `Bearer ${LINE_TOKEN}` } }); return r.data; } catch { return null; }
}

// ════════════════════════════════════════════════════════
// PDF / Portal endpoints
// ════════════════════════════════════════════════════════
app.get('/pdf/:token', (req, res) => {
  const entry = payslip.pdfStore[req.params.token];
  if (!entry) return res.status(404).send('ไฟล์หมดอายุหรือไม่พบ');
  res.setHeader('Content-Type', 'application/pdf');
  res.setHeader('Content-Disposition', 'attachment; filename="' + encodeURIComponent(entry.filename) + '"');
  res.setHeader('Content-Length', entry.buffer.length);
  res.send(entry.buffer);
});

// ── รูปภาพ JPG endpoint ────────────────────────────────────
app.get('/img/:token', (req, res) => {
  const entry = imageStore[req.params.token];
  if (!entry) return res.status(404).send('รูปหมดอายุหรือไม่พบ');
  res.setHeader('Content-Type', 'image/jpeg');
  res.setHeader('Content-Length', entry.buffer.length);
  res.send(entry.buffer);
});
app.get('/portal', (req, res) => res.sendFile(path.join(__dirname, 'portal.html')));
// ═══ Leave-today summary (ใช้ cache เดียวกับ getLeaveDatesFromLark) ═══
async function getLeaveTodaySummary(larkToken) {
  try {
    const now = Date.now();
    const allRecords = await fetchAllLarkLeaveRecords(larkToken); // ตัวดึงกลาง ครบทุกหน้า
    const toTD = ts => { const d = new Date(ts + 7 * 3600000); return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())); };
    const todayTD = toTD(now);
    const results = [];
    allRecords.forEach(item => {
      const f = item.fields;
      const start = f['ลาตั้งเเต่วันที่'], end = f['จนถึงวันที่'];
      if (!start) return;
      const startD = toTD(start), endD = end ? toTD(end) : new Date(startD);
      if (todayTD >= startD && todayTD <= endD) {
        const name = (f['ชื่อ-นามสกุล'] || '').split('(')[0].trim();
        const type = f['ประเภทการลา'] || 'ลา';
        if (name) results.push({ name, type });
      }
    });
    return results;
  } catch (e) { console.error('getLeaveTodaySummary:', e.message); return []; }
}

// ════════════════════════════════════════════════════════
// Pending-request persistence — กัน pending หายเมื่อ Render restart
// (Sheet tab: PendingRequests — คอลัมน์: requestId, empName, empLineId, docType, larkToken, payType, createdAt)
// ════════════════════════════════════════════════════════
async function getPendingSheetClient() {
  const { google } = require('googleapis');
  const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
  return google.sheets({ version: 'v4', auth: await auth.getClient() });
}

async function savePendingToSheet(requestId, data) {
  try {
    const sheets = await getPendingSheetClient();
    const row = [requestId, data.empName || '', data.empLineId || '', data.docType || '', data.larkToken || '', data.payType || '', new Date().toISOString()];
    await sheets.spreadsheets.values.append({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'PendingRequests!A:G', valueInputOption: 'RAW', requestBody: { values: [row] } });
  } catch (e) { console.error('savePendingToSheet:', e.message); }
}

async function deletePendingFromSheet(requestId) {
  try {
    const sheets = await getPendingSheetClient();
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'PendingRequests!A:A' });
    const rows = r.data.values || [];
    const rowIdx = rows.findIndex(row => row[0] === requestId);
    if (rowIdx === -1) return;
    await sheets.spreadsheets.values.clear({ spreadsheetId: process.env.LOG_SHEET_ID, range: `PendingRequests!A${rowIdx + 1}:G${rowIdx + 1}` });
  } catch (e) { console.error('deletePendingFromSheet:', e.message); }
}

async function loadPendingFromSheet() {
  try {
    const sheets = await getPendingSheetClient();
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'PendingRequests!A:G' });
    const rows = r.data.values || [];
    let restored = 0;
    rows.forEach(row => {
      const [requestId, empName, empLineId, docType, larkToken, payType] = row;
      if (!requestId || pending[requestId]) return;
      pending[requestId] = { empName, empLineId, docType, larkToken, payType };
      restored++;
    });
    if (restored) console.log(`[PendingRequests] restored ${restored} รายการจาก Sheet`);
  } catch (e) { console.error('loadPendingFromSheet:', e.message); }
}

// ════════════════════════════════════════════════════════
// Lightweight portal auth — กันยิง endpoint ที่แก้ไขข้อมูลตรงๆ โดยไม่ผ่านหน้าเว็บ
// (ไม่ใช่ security เต็มรูปแบบ — แค่ต้องรู้รหัสผ่าน HR เดียวกับที่ใช้ล็อกอิน Portal)
// ════════════════════════════════════════════════════════
const PORTAL_ADMIN_PASS = process.env.PORTAL_ADMIN_PASS || 'tpe2569';
function requirePortalAuth(req, res, next) {
  const token = req.headers['x-hr-pass'] || req.query.hrpass || '';
  if (token !== PORTAL_ADMIN_PASS) return res.status(403).json({ error: 'unauthorized' });
  next();
}

app.get('/portal/stats', async (req, res) => {
  try {
    const larkToken = await lark.getToken();
    const [emps, allMonths, leaveToday] = await Promise.all([
      lark.getAllEmployees(larkToken),
      payroll.getAvailableMonths(),
      getLeaveTodaySummary(larkToken)
    ]);
    res.json({
      employees: emps.length,
      pending: Object.keys(pending).length,
      latestMonth: allMonths.length ? allMonths[allMonths.length - 1].month : '—',
      leaveToday: leaveToday.length,
      leaveTodayNames: leaveToday.map(x => `${x.name} (${x.type})`)
    });
  } catch (e) { res.json({ employees: 0, pending: 0, latestMonth: '—', leaveToday: 0, leaveTodayNames: [] }); }
});

app.get('/portal/employees', async (req, res) => {
  try {
    const emps = await lark.getAllEmployees(await lark.getToken());
    res.json(emps.map(e => ({ name: e['ชื่อ - นามสกุล']||'', position: e['ตำแหน่ง']||'', type: e['ประเภท']||'—', lineId: e['Line ID']||'' })));
  } catch(e) { res.json([]); }
});
app.get('/portal/requests', (req, res) => {
  res.json(Object.entries(requestLog).sort((a,b)=>b[1].time-a[1].time).slice(0,parseInt(req.query.limit)||50).map(([id,r])=>({ requestId:id, name:r.empName, docType:r.docType, month:r.month||'—', status:r.status||'pending', time:new Date(r.time).toLocaleString('th-TH',{timeZone:'Asia/Bangkok',hour:'2-digit',minute:'2-digit',day:'2-digit',month:'2-digit'}) })));
});
app.get('/portal/months', async (req, res) => {
  try {
    const all = await payroll.getAvailableMonths();
    res.json(all.map(m => `${m.month}${m.payType === 'daily' ? ' (รายวัน)' : ''}`));
  } catch(e) { res.json([]); }
});

// ── Portal: retry สร้าง PDF ใหม่จาก requestLog ─────────
app.post('/portal/retry', requirePortalAuth, express.json(), async (req, res) => {
  const { requestId } = req.body;
  if (!requestId) return res.status(400).json({ error: 'missing requestId' });

  const log = requestLog[requestId];
  if (!log) return res.status(404).json({ error: 'request not found or expired' });

  try {
    const empData = await payroll.getEmployeePayroll(
      log.empName, log.month,
      log.payType || (log.docType === 'payslip' ? 'monthly' : 'monthly')
    );
    if (!empData) return res.status(404).json({ error: 'payroll data not found' });

    const docLabel = log.docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';
    const safeName = log.empName.replace(/[^ก-๙a-zA-Z0-9 ]/g, '').trim();
    const filename  = docLabel + '_' + safeName + '_' + log.month + '.pdf';

    const pdfBuffer = log.docType === 'payslip'
      ? await payslip.createFromPayroll(empData)
      : await cert.createFromPayroll(empData);

    const pushResult = await sendDocToLine(log.empLineId, pdfBuffer._html || '', pdfBuffer, filename)
      .catch(e => ({ fallback: true, error: e.message }));

    if (pushResult?.fallback) {
      // เก็บใน portalPdfs
      const pdfToken = require('crypto').randomBytes(8).toString('hex');
      payslip.pdfStore[pdfToken] = { buffer: pdfBuffer, filename };
      const pdfUrl = `${process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com'}/pdf/${pdfToken}`;
      portalPdfs[pdfToken] = {
        token: pdfToken, url: pdfUrl, filename,
        empName: log.empName, empLineId: log.empLineId,
        label: docLabel, month: log.month, time: Date.now(),
      };
    }

    requestLog[requestId].status = 'sent';
    return res.json({ ok: true, pushOk: !pushResult?.fallback });
  } catch(err) {
    return res.status(500).json({ error: err.message });
  }
});

// ── Portal: ลบรายการคำขอออกจากประวัติ ───────────────────
app.delete('/portal/request/:id', requirePortalAuth, (req, res) => {
  const id = req.params.id;
  delete requestLog[id];
  delete pending[id];
  delete pendingNotify[id];
  deletePendingFromSheet(id).catch(() => {});
  res.json({ ok: true });
});

// ── Portal: PDF ที่รอ HR download (quota หมด) ───────────
app.get('/portal/pdf-ready', (req, res) => {
  res.json(Object.values(portalPdfs).map(p => ({
    token:   p.token,
    url:     p.url,
    empName: p.empName,
    label:   p.label,
    month:   p.month,
    time:    new Date(p.time).toLocaleString('th-TH', { timeZone: 'Asia/Bangkok' }),
  })));
});

// ── Portal: HR ออกสลิป/ใบรับรองให้พนักงานเอง (กรณีพนักงานกดขอเองไม่เป็น) ──
// ตัวเลือกสำหรับหน้า "ออกเอกสารให้พนักงาน": รายชื่อพนักงาน + เดือนที่มีข้อมูลแยกตามประเภท (รายเดือน/รายวัน)
app.get('/portal/issue/options', requirePortalAuth, async (req, res) => {
  try {
    const larkToken = await lark.getToken();
    const [emps, allMonths] = await Promise.all([lark.getAllEmployees(larkToken), payroll.getAvailableMonths()]);
    const thMonths = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
                      'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
    const key = s => {
      const m = thMonths.findIndex(n => s.includes(n));
      const y = parseInt((s.match(/25\d\d/) || ['0'])[0]) || 0;
      return y * 100 + m;
    };
    const monthsBy = t => allMonths
      .filter(m => m.payType === t).map(m => m.month)
      .filter(m => m && m.trim().length > 0)
      .sort((a, b) => key(b) - key(a)); // ใหม่ → เก่า
    const employees = emps
      .map(e => {
        const raw = asText(e['ชื่อ - นามสกุล'] || e['ชื่อ-นามสกุล'] || '');
        const rawType = asText(e['ประเภท'] || 'รายเดือน');
        return { name: raw, position: asText(e['ตำแหน่ง'] || ''), payType: rawType.includes('รายวัน') ? 'daily' : 'monthly' };
      })
      .filter(e => e.name)
      .sort((a, b) => a.name.localeCompare(b.name, 'th'));
    res.json({ employees, months: { monthly: monthsBy('monthly'), daily: monthsBy('daily') } });
  } catch (e) {
    console.error('/portal/issue/options:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// สร้าง PDF แล้วส่งกลับให้หน้าเว็บ (ดู/ดาวน์โหลด/ปริ้น) — ไม่ส่งเข้า LINE พนักงาน
app.post('/portal/issue', requirePortalAuth, express.json(), async (req, res) => {
  try {
    const { empName, month, docType } = req.body || {};
    const payType = req.body && req.body.payType === 'daily' ? 'daily' : 'monthly';
    if (!empName || !month || !['payslip', 'certificate'].includes(docType)) {
      return res.status(400).json({ error: 'ข้อมูลไม่ครบ (ต้องมี พนักงาน / เดือน / ประเภทเอกสาร)' });
    }
    const name = payroll.normName(String(empName).split('(')[0].split('（')[0]);
    const empData = await payroll.getEmployeePayroll(name, month, payType);
    if (!empData) return res.status(404).json({ error: 'ไม่พบข้อมูลเงินเดือนของ ' + name + ' ในเดือน ' + month });

    const docLabel = docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';
    const safeName = name.replace(/[^ก-๙a-zA-Z0-9 ]/g, '').trim();
    const filename = docLabel + '_' + safeName + '_' + month + '.pdf';

    const pdfBuffer = docType === 'payslip'
      ? await payslip.createFromPayroll(empData)
      : await cert.createFromPayroll(empData);

    appendAuditLog('issue', { empName: name, docType, month }, 'Portal (HR ออกให้)').catch(() => {});
    Promise.resolve().then(() => sheet.log({ name, month, docType })).catch(() => {});

    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', "inline; filename*=UTF-8''" + encodeURIComponent(filename));
    res.setHeader('X-Filename', encodeURIComponent(filename));
    res.setHeader('Access-Control-Expose-Headers', 'X-Filename');
    res.setHeader('Content-Length', pdfBuffer.length);
    res.send(pdfBuffer);
  } catch (e) {
    console.error('/portal/issue:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── Portal: HR ลบ PDF ออกหลังส่งเองแล้ว ─────────────────
app.delete('/portal/pdf-ready/:token', (req, res) => {
  delete portalPdfs[req.params.token];
  delete payslip.pdfStore[req.params.token];
  res.json({ ok: true });
});

// ── Portal: คำขอที่ยังไม่ได้แจ้ง HR (quota หมด) ──────────
app.get('/portal/pending-notify', (req, res) => {
  res.json(Object.values(pendingNotify).map(n => ({
    requestId: n.requestId,
    empName:   n.empName,
    docType:   n.docType,
    month:     n.month,
    time:      new Date(n.time).toLocaleString('th-TH', { timeZone: 'Asia/Bangkok' }),
  })));
});

// ── Portal: HR approve/reject ผ่าน Portal (ไม่ผ่าน LINE) ─
// ════════════════════════════════════════════════════════
// Audit Log — บันทึกการอนุมัติ/ปฏิเสธคำขอเอกสาร (Sheet tab: AuditLog)
// ════════════════════════════════════════════════════════
async function appendAuditLog(action, req2, actor) {
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    const ts = new Date().toLocaleString('th-TH', { timeZone: 'Asia/Bangkok' });
    const row = [ts, action, (req2 && req2.empName) || '', (req2 && req2.docType) || '', (req2 && req2.month) || '', actor || ''];
    await sheets.spreadsheets.values.append({
      spreadsheetId: sid, range: 'AuditLog!A:F', valueInputOption: 'RAW', requestBody: { values: [row] }
    });
  } catch (e) { console.error('appendAuditLog:', e.message); }
  // หมายเหตุ: ต้องสร้าง sheet tab ชื่อ "AuditLog" เองก่อนใช้งานครั้งแรก (หัวคอลัมน์: เวลา, การกระทำ, พนักงาน, ประเภทเอกสาร, เดือน, ผู้ดำเนินการ)
}

// ── คำนวณ OT จากเวลาเข้า-ออกจริง ใช้เกณฑ์เดียวกับระบบ Attendance หลัก ──
// (ใช้แสดงผลในหน้า Portal "คำขอ OT" เท่านั้น ไม่กระทบสูตรคำนวณเงินเดือนจริง)
function calcOtFromTimes(checkinTime, checkoutTime) {
  const toMin = t => { if (!t) return null; const [h, m, s] = t.split(':').map(Number); return h * 60 + m + (s || 0) / 60; };
  const result = { lateMinutes: 0, isLate: false, actualOtHours: 0 };
  const inM = toMin(checkinTime);
  if (inM !== null && inM > 8 * 60 + 0.98) { // หลัง 08:00:59
    result.isLate = true;
    result.lateMinutes = Math.round(inM - (8 * 60 + 1)); // นับจาก 08:01
  }
  const outM = toMin(checkoutTime);
  if (outM !== null) {
    if (outM >= 17 * 60 + 30 && outM < 17 * 60 + 55) result.actualOtHours = 0.5;
    else if (outM >= 17 * 60 + 55 && outM < 18 * 60 + 25) result.actualOtHours = 1.0;
    else if (outM >= 18 * 60 + 25 && outM < 18 * 60 + 55) result.actualOtHours = 1.5;
    else if (outM >= 18 * 60 + 55 && outM < 19 * 60 + 25) result.actualOtHours = 2.0;
    else if (outM >= 19 * 60 + 25 && outM < 19 * 60 + 55) result.actualOtHours = 2.5;
    else if (outM >= 19 * 60 + 55 && outM < 20 * 60 + 25) result.actualOtHours = 3.0;
    else if (outM >= 20 * 60 + 25 && outM < 20 * 60 + 55) result.actualOtHours = 3.5;
    else if (outM >= 20 * 60 + 55 && outM < 21 * 60 + 25) result.actualOtHours = 4.0;
    else if (outM >= 21 * 60 + 25 && outM < 21 * 60 + 55) result.actualOtHours = 4.5;
    else if (outM >= 21 * 60 + 55 && outM < 22 * 60 + 25) result.actualOtHours = 5.0;
    else if (outM >= 22 * 60 + 55) result.actualOtHours = 5.5; // เกิน 22:55 ปัดรวมเป็น 5.5+ (เพดานคร่าวๆ สำหรับหน้าจอนี้)
  }
  // หักสายออกจาก OT ถ้าสาย (เฉพาะตอนยังไม่เช็ค "มีลา/แจ้ง" — ใส่พารามิเตอร์ hasExcuse เพิ่มทีหลังได้)
  result.netOtHours = result.actualOtHours;
  if (result.isLate) {
    const lateHours = result.lateMinutes / 60;
    result.netOtHours = Math.max(0, Math.round((result.actualOtHours - lateHours) * 2) / 2); // ปัดเข้าขั้น 0.5
  }
  return result;
}

// ════════════════════════════════════════════════════════
// OT Report — รายงานละเอียดสำหรับผู้บริหาร (เทรนด์/JOB/ทีม + ประเมินค่าใช้จ่าย)
// และรายงานสำหรับ HR ทำเงินเดือน (รายคน × รายวัน × JOB)
// ════════════════════════════════════════════════════════
async function buildOtReportData(sid, fromDate, toDate) {
  const sheets = await getOtSheetsClient();
  const [otRes, fwRes, leaveRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: sid, range: `${OT_SHEET}!A:O` }).catch(() => ({ data: { values: [] } })),
    sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'FieldworkAttendance!A:J' }).catch(() => ({ data: { values: [] } })),
    sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Leave!A:G' }).catch(() => ({ data: { values: [] } })),
  ]);
  const otRows = (otRes.data.values || []).slice(1).filter(r => r[4] >= fromDate && r[4] <= toDate && r[10] === 'อนุมัติแล้ว');
  const fwRows = (fwRes.data.values || []).slice(1);
  const leaveRows = (leaveRes.data.values || []).slice(1);

  const toISO = dmy => { const [d, m, y] = (dmy || '').split('/'); return d && m && y ? `${y}-${m.padStart(2,'0')}-${d.padStart(2,'0')}` : ''; };
  const parseD = dmy => { const [d, m, y] = (dmy || '').split('/').map(Number); return d && m && y ? new Date(y, m - 1, d) : null; };
  function hasLeaveOnDate(name, isoDate) {
    const target = new Date(isoDate);
    return leaveRows.some(row => {
      if ((row[1] || '').trim() !== name.trim()) return false;
      const s = parseD(row[3]), e = parseD(row[4]);
      return s && e && target >= s && target <= e;
    });
  }

  // ── ดึง payType + lineId ของพนักงานทั้งหมด (สำหรับ lookup ค่าแรง) ──
  const larkToken = await lark.getToken();
  const emps = await lark.getAllEmployees(larkToken);
  const empMeta = {};
  emps.forEach(e => {
    const n = (e['ชื่อ - นามสกุล'] || e['ชื่อ-นามสกุล'] || '').toString().split('(')[0].trim();
    if (!n) return;
    const rawType = (e['ประเภท'] || 'รายเดือน').toString().trim();
    empMeta[n] = { payType: rawType.includes('รายวัน') ? 'daily' : 'monthly' };
  });

  const detail = []; // รายแถว สำหรับ CSV (HR ใช้)
  const byPerson = {}, byJob = {}, byDate = {}, byTeam = {};

  for (const row of otRows) {
    const [batchId, name, lineId, team, date, start, end, jobNo, reason, type, status] = row;
    if (!batchId) continue;

    const fw = fwRows.filter(f => toISO(f[0]) === date && (f[3] || '').trim() === (name || '').trim() && (jobNo && jobNo !== '—' ? (f[6] || '') === jobNo : true));
    const checkin = fw.find(f => f[5] === 'checkin'), checkout = fw.find(f => f[5] === 'checkout');
    const otCalc = calcOtFromTimes(checkin ? checkin[1] : null, checkout ? checkout[1] : null);
    if (otCalc.isLate && hasLeaveOnDate(name, date)) { otCalc.netOtHours = otCalc.actualOtHours; otCalc.excused = true; }
    const hours = otCalc.netOtHours || 0;

    detail.push({ date, team, name, jobNo: jobNo || '—', requestedRange: `${start}-${end}`, actualCheckin: checkin ? checkin[1] : '', actualCheckout: checkout ? checkout[1] : '', netHours: hours, lateMinutes: otCalc.lateMinutes || 0, excused: !!otCalc.excused });

    if (!byPerson[name]) byPerson[name] = { name, team, totalHours: 0, byJob: {} };
    byPerson[name].totalHours += hours;
    byPerson[name].byJob[jobNo || '—'] = (byPerson[name].byJob[jobNo || '—'] || 0) + hours;

    const jKey = jobNo || '—';
    if (!byJob[jKey]) byJob[jKey] = { jobNo: jKey, totalHours: 0, people: new Set() };
    byJob[jKey].totalHours += hours; byJob[jKey].people.add(name);

    byDate[date] = (byDate[date] || 0) + hours;
    byTeam[team] = (byTeam[team] || 0) + hours;
  }

  // ── ประเมินค่าใช้จ่าย (OT 1.5 เท่าของค่าแรง/ชม. มาตรฐานวันทำงานปกติ — เป็นค่าประมาณ ไม่ใช่ตัวเลขทางกฎหมายที่แม่นยำ 100%) ──
  const monthOf = iso => iso.slice(0, 7).replace('-', '');
  const wageCache = {};
  async function getHourlyRate(name, isoDate) {
    const meta = empMeta[name];
    if (!meta) return null;
    const month = isoDate.slice(0, 7); // yyyy-mm — getAvailableMonths ใช้รูปแบบนี้ตรงๆ หรือใกล้เคียง ลองหลาย format
    const cacheKey = name + '_' + month;
    if (wageCache[cacheKey] !== undefined) return wageCache[cacheKey];
    try {
      const p = await payroll.getEmployeePayroll(name, month, meta.payType);
      const rate = p && p.baseWage ? p.baseWage / 8 : null;
      wageCache[cacheKey] = rate;
      return rate;
    } catch (e) { wageCache[cacheKey] = null; return null; }
  }

  let totalCost = 0, costAvailable = false;
  for (const name of Object.keys(byPerson)) {
    const p = byPerson[name];
    const rate = await getHourlyRate(name, fromDate);
    if (rate) {
      p.estimatedCost = Math.round(p.totalHours * rate * 1.5);
      totalCost += p.estimatedCost;
      costAvailable = true;
    } else {
      p.estimatedCost = null;
    }
  }

  const byJobArr = Object.values(byJob).map(j => ({ jobNo: j.jobNo, totalHours: Math.round(j.totalHours * 10) / 10, peopleCount: j.people.size })).sort((a, b) => b.totalHours - a.totalHours);
  const byPersonArr = Object.values(byPerson).map(p => ({ ...p, totalHours: Math.round(p.totalHours * 10) / 10, byJob: undefined, jobs: Object.entries(p.byJob).map(([j, h]) => ({ jobNo: j, hours: Math.round(h * 10) / 10 })).sort((a, b) => b.hours - a.hours) })).sort((a, b) => b.totalHours - a.totalHours);
  const byDateArr = Object.entries(byDate).map(([date, hours]) => ({ date, hours: Math.round(hours * 10) / 10 })).sort((a, b) => a.date.localeCompare(b.date));
  const byTeamArr = Object.entries(byTeam).map(([team, hours]) => ({ team, hours: Math.round(hours * 10) / 10 })).sort((a, b) => b.hours - a.hours);

  const peakDate = byDateArr.length ? byDateArr.reduce((a, b) => b.hours > a.hours ? b : a) : null;
  const topJob = byJobArr.length ? byJobArr[0] : null;

  return {
    fromDate, toDate, detail, byPerson: byPersonArr, byJob: byJobArr, byDate: byDateArr, byTeam: byTeamArr,
    totalHours: Math.round(Object.values(byDate).reduce((a, b) => a + b, 0) * 10) / 10,
    totalCost: costAvailable ? totalCost : null,
    peakDate, topJob,
  };
}

// ── JSON สำหรับแดชบอร์ดใน Portal (เบากว่า CSV/PDF ไม่ต้อง generate ไฟล์) ──
app.get('/portal/ot-report', async (req, res) => {
  try {
    const month = req.query.month || new Date().toISOString().slice(0, 7);
    const fromDate = `${month}-01`;
    const toDate = `${month}-31`;
    const sid = process.env.LOG_SHEET_ID;
    const data = await buildOtReportData(sid, fromDate, toDate);
    res.json(data);
  } catch (e) { console.error('/portal/ot-report error:', e.message); res.json({ byPerson: [], byJob: [], byDate: [], byTeam: [], totalHours: 0, totalCost: null, peakDate: null, topJob: null }); }
});

// ── CSV สำหรับ HR ทำเงินเดือน: รายคน × รายวัน × JOB ──
app.get('/portal/ot-report/csv', async (req, res) => {
  try {
    const month = req.query.month || new Date().toISOString().slice(0, 7);
    const fromDate = `${month}-01`;
    const toDate = `${month}-31`;
    const sid = process.env.LOG_SHEET_ID;
    const data = await buildOtReportData(sid, fromDate, toDate);

    const header = ['วันที่', 'ทีม', 'ชื่อ', 'JOB', 'OT ที่ขอ', 'เช็คอินจริง', 'เช็คเอาท์จริง', 'OT สุทธิ (ชม.)', 'สายกี่นาที', 'มีลา(ไม่หัก)'];
    const lines = [header.join(',')];
    data.detail.forEach(d => {
      lines.push([d.date, d.team, d.name, d.jobNo, d.requestedRange, d.actualCheckin, d.actualCheckout, d.netHours, d.lateMinutes, d.excused ? 'ใช่' : ''].map(v => `"${(v ?? '').toString().replace(/"/g, '""')}"`).join(','));
    });
    const csv = '\uFEFF' + lines.join('\r\n'); // BOM กัน Excel อ่านภาษาไทยเพี้ยน
    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('Content-Disposition', `attachment; filename="OT_Report_${month}.csv"`);
    res.send(csv);
  } catch (e) { console.error('/portal/ot-report/csv error:', e.message); res.status(500).send('เกิดข้อผิดพลาด: ' + e.message); }
});

// ── PDF สำหรับผู้บริหาร: เทรนด์ / แยกตาม JOB / แยกตามทีม / ประเมินค่าใช้จ่าย ──
app.get('/portal/ot-report/pdf', async (req, res) => {
  try {
    const month = req.query.month || new Date().toISOString().slice(0, 7);
    const fromDate = `${month}-01`;
    const toDate = `${month}-31`;
    const sid = process.env.LOG_SHEET_ID;
    const data = await buildOtReportData(sid, fromDate, toDate);
    const [y, m] = month.split('-');
    const thMonths = ['', 'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
    const thMonth = `${thMonths[parseInt(m)]} ${parseInt(y) + 543}`;

    const maxDateH = Math.max(1, ...data.byDate.map(d => d.hours));
    const maxJobH = Math.max(1, ...data.byJob.map(j => j.totalHours));
    const maxTeamH = Math.max(1, ...data.byTeam.map(t => t.hours));

    const html = `<!DOCTYPE html><html lang="th"><head><meta charset="UTF-8"><style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Sarabun',sans-serif;color:#111827;font-size:12px;padding:0}
h1{font-size:20px;color:#1B3E6F;margin-bottom:2px}
.sub{font-size:12px;color:#6B7280;margin-bottom:20px}
.kpi-row{display:flex;gap:12px;margin-bottom:20px}
.kpi{flex:1;background:#F7F8FA;border-radius:10px;padding:14px;text-align:center}
.kpi-val{font-size:22px;font-weight:800;color:#1B3E6F}
.kpi-label{font-size:10px;color:#6B7280;margin-top:3px}
.sec-title{font-size:13px;font-weight:700;color:#111827;margin:22px 0 10px;border-left:4px solid #1B3E6F;padding-left:8px}
.bar-row{display:flex;align-items:center;gap:8px;margin-bottom:6px}
.bar-label{width:90px;font-size:10.5px;color:#374151;flex-shrink:0;text-align:right}
.bar-track{flex:1;background:#F3F4F6;border-radius:5px;height:16px;position:relative}
.bar-fill{background:linear-gradient(90deg,#1B3E6F,#2563EB);height:100%;border-radius:5px}
.bar-val{width:50px;font-size:10.5px;font-weight:700;color:#111827}
table{width:100%;border-collapse:collapse;font-size:10.5px}
th{background:#1B3E6F;color:#fff;padding:7px 8px;text-align:left}
td{padding:6px 8px;border-bottom:1px solid #E5E7EB}
tr:nth-child(even) td{background:#F9FAFB}
.insight{background:#FFF7ED;border:1px solid #FDE68A;border-radius:10px;padding:12px 14px;font-size:11px;color:#92400E;margin-bottom:16px}
</style></head><body>
<h1>รายงานโอทีประจำเดือน ${thMonth}</h1>
<div class="sub">TPE HR — ข้อมูลเฉพาะคำขอที่อนุมัติแล้ว</div>

<div class="kpi-row">
  <div class="kpi"><div class="kpi-val">${data.totalHours}</div><div class="kpi-label">ชั่วโมง OT รวม</div></div>
  <div class="kpi"><div class="kpi-val">${data.totalCost !== null ? '฿' + data.totalCost.toLocaleString() : '—'}</div><div class="kpi-label">ประเมินค่าใช้จ่าย (×1.5)</div></div>
  <div class="kpi"><div class="kpi-val">${data.peakDate ? data.peakDate.date : '—'}</div><div class="kpi-label">วันที่ OT สูงสุด</div></div>
  <div class="kpi"><div class="kpi-val">${data.topJob ? data.topJob.jobNo : '—'}</div><div class="kpi-label">JOB ที่กิน OT มากสุด</div></div>
</div>

${data.topJob ? `<div class="insight">💡 JOB <b>${data.topJob.jobNo}</b> ใช้ OT รวม <b>${data.topJob.totalHours} ชม.</b> (${data.topJob.peopleCount} คน) — มากที่สุดในเดือนนี้ ควรพิจารณาว่าเป็นปัญหาเชิงกระบวนการที่แก้ได้ (เช่น วางแผนกำลังคนล่วงหน้า) หรือเป็นลักษณะงานที่หลีกเลี่ยงไม่ได้</div>` : ''}

<div class="sec-title">แนวโน้มรายวัน</div>
${data.byDate.map(d => `<div class="bar-row"><div class="bar-label">${d.date.slice(5)}</div><div class="bar-track"><div class="bar-fill" style="width:${Math.round(d.hours/maxDateH*100)}%"></div></div><div class="bar-val">${d.hours} ชม.</div></div>`).join('') || '<div style="color:#9CA3AF">ไม่มีข้อมูล</div>'}

<div class="sec-title">แยกตาม JOB (เรียงจากมากไปน้อย)</div>
${data.byJob.slice(0,15).map(j => `<div class="bar-row"><div class="bar-label">${j.jobNo}</div><div class="bar-track"><div class="bar-fill" style="width:${Math.round(j.totalHours/maxJobH*100)}%"></div></div><div class="bar-val">${j.totalHours} ชม.</div></div>`).join('') || '<div style="color:#9CA3AF">ไม่มีข้อมูล</div>'}

<div class="sec-title">แยกตามทีม</div>
${data.byTeam.map(t => `<div class="bar-row"><div class="bar-label">${t.team}</div><div class="bar-track"><div class="bar-fill" style="width:${Math.round(t.hours/maxTeamH*100)}%"></div></div><div class="bar-val">${t.hours} ชม.</div></div>`).join('') || '<div style="color:#9CA3AF">ไม่มีข้อมูล</div>'}

<div class="sec-title">รายบุคคล (เรียงตาม OT มากสุด)</div>
<table><thead><tr><th>ชื่อ</th><th>ทีม</th><th>OT รวม (ชม.)</th><th>ประเมินค่าใช้จ่าย</th><th>JOB ที่ทำ</th></tr></thead><tbody>
${data.byPerson.map(p => `<tr><td>${p.name}</td><td>${p.team}</td><td>${p.totalHours}</td><td>${p.estimatedCost !== null ? '฿'+p.estimatedCost.toLocaleString() : '—'}</td><td>${p.jobs.map(j=>j.jobNo+' ('+j.hours+')').join(', ')}</td></tr>`).join('')}
</tbody></table>

<div style="margin-top:20px;font-size:9.5px;color:#9CA3AF">* ค่าใช้จ่ายเป็นค่าประมาณจากอัตราค่าแรง/วัน ÷ 8 × 1.5 (OT วันทำงานปกติ) ไม่รวม OT วันหยุด/นักขัตฤกษ์ที่อัตราต่างกัน และต้องมีข้อมูลเงินเดือนเดือนนั้นอัปโหลดแล้วจึงจะคำนวณได้</div>
</body></html>`;

    const pdfBuf = await payslip.htmlToPdfBuffer(html);
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="OT_Report_${month}.pdf"`);
    res.send(pdfBuf);
  } catch (e) { console.error('/portal/ot-report/pdf error:', e.message); res.status(500).send('เกิดข้อผิดพลาด: ' + e.message); }
});

// ── Portal: รายการคำขอ OT พร้อม join กับ FieldworkAttendance (เช็คอิน/เช็คเอาท์จริง) ──
app.get('/portal/ot-requests', async (req, res) => {
  try {
    const sheets = await getOtSheetsClient();
    const sid = process.env.LOG_SHEET_ID;
    const [otRes, fwRes, leaveRes] = await Promise.all([
      sheets.spreadsheets.values.get({ spreadsheetId: sid, range: `${OT_SHEET}!A:O` }).catch(() => ({ data: { values: [] } })),
      sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'FieldworkAttendance!A:J' }).catch(() => ({ data: { values: [] } })),
      sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Leave!A:G' }).catch(() => ({ data: { values: [] } })),
    ]);
    const otRows = (otRes.data.values || []).slice(1);
    const fwRows = (fwRes.data.values || []).slice(1);
    const leaveRows = (leaveRes.data.values || []).slice(1);

    // normalize date: OT ใช้ yyyy-mm-dd, FieldworkAttendance/Leave ใช้ dd/mm/yyyy
    const toISO = dmy => { const [d, m, y] = (dmy || '').split('/'); return d && m && y ? `${y}-${m.padStart(2,'0')}-${d.padStart(2,'0')}` : ''; };
    const parseD = dmy => { const [d, m, y] = (dmy || '').split('/').map(Number); return d && m && y ? new Date(y, m - 1, d) : null; };

    // เช็คว่าคนนี้มีลาคาบวันนี้ไหม (ใช้ "ยกเว้นหักสาย" ตามที่ตกลงกันไว้)
    function hasLeaveOnDate(name, isoDate) {
      const target = new Date(isoDate);
      return leaveRows.some(row => {
        const rName = (row[1] || '').trim();
        if (rName !== name.trim()) return false;
        const start = parseD(row[3]), end = parseD(row[4]);
        if (!start || !end) return false;
        return target >= start && target <= end;
      });
    }

    const batches = {};
    otRows.forEach(row => {
      const [batchId, name, lineId, team, date, start, end, jobNo, reason, type, status, reqName, reqLineId] = row;
      if (!batchId) return;
      if (!batches[batchId]) batches[batchId] = { batchId, team, date, start, end, jobNo, reason, type, status, requester: reqName, members: [] };
      // หา checkin/checkout จริงของคนนี้ วันนี้ (+ JOB ถ้ามี)
      const matches = fwRows.filter(f => {
        const [fDate, , , fName, , fType, fJob] = f;
        const sameDate = toISO(fDate) === date;
        const sameName = (f[3] || '').trim() === (name || '').trim();
        const sameJob = jobNo && jobNo !== '—' ? (f[6] || '') === jobNo : true;
        return sameDate && sameName && sameJob;
      });
      const checkin = matches.find(f => f[5] === 'checkin');
      const checkout = matches.find(f => f[5] === 'checkout');
      const actualCheckin = checkin ? checkin[1] : null;
      const actualCheckout = checkout ? checkout[1] : null;

      let otCalc = null;
      if (actualCheckin || actualCheckout) {
        otCalc = calcOtFromTimes(actualCheckin, actualCheckout);
        if (otCalc.isLate && hasLeaveOnDate(name, date)) {
          // มีลาคาบวันนี้ → ไม่หักสาย (ตามที่ตกลง: "ถ้ามีลาหรือแจ้งก็ไม่ต้องหัก")
          otCalc.netOtHours = otCalc.actualOtHours;
          otCalc.excused = true;
        }
      }

      batches[batchId].members.push({ name, actualCheckin, actualCheckout, otCalc });
    });

    res.json(Object.values(batches).reverse());
  } catch (e) { console.error('/portal/ot-requests error:', e.message); res.json([]); }
});

app.get('/portal/audit-log', async (req, res) => {
  try {
    const limit = parseInt(req.query.limit) || 50;
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'AuditLog!A:F' });
    const rows = (r.data.values || []).slice(1); // ข้าม header ถ้ามี
    const list = rows.slice(-limit).reverse().map(row => ({
      time: row[0] || '', action: row[1] || '', empName: row[2] || '',
      docType: row[3] || '', month: row[4] || '', actor: row[5] || ''
    }));
    res.json(list);
  } catch (e) { res.json([]); }
});

app.post('/portal/approve', requirePortalAuth, express.json(), async (req, res) => {
  const { requestId, action } = req.body;
  if (!requestId || !action) return res.status(400).json({ error: 'missing params' });

  const req2 = pending[requestId];
  if (!req2) return res.status(404).json({ error: 'request not found or expired' });

  delete pendingNotify[requestId];

  if (action === 'reject') {
    delete pending[requestId];
    deletePendingFromSheet(requestId).catch(() => {});
    if (requestLog[requestId]) requestLog[requestId].status = 'rejected';
    // พยายาม push พนักงาน
    await push(req2.empLineId, '❌ คำขอ' + (req2.docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน') + 'ของคุณถูกปฏิเสธ กรุณาติดต่อ HR โดยตรงครับ').catch(() => {});
    await appendAuditLog('reject', req2, 'Portal');
    return res.json({ ok: true, action: 'rejected' });
  }

  if (action === 'approve') {
    try {
      const empData = await payroll.getEmployeePayroll(req2.empName, req2.month, req2.payType || 'monthly');
      if (!empData) return res.status(404).json({ error: 'payroll data not found' });

      const docLabel = req2.docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';
      const safeName = req2.empName.replace(/[^ก-๙a-zA-Z0-9 ]/g, '').trim();
      const filename  = docLabel + '_' + safeName + '_' + req2.month + '.pdf';

      const pdfBuffer = req2.docType === 'payslip'
        ? await payslip.createFromPayroll(empData)
        : await cert.createFromPayroll(empData);

      const pushResult = await payslip.sendPdfToLine(req2.empLineId, pdfBuffer, filename).catch(e => ({ fallback: true, error: e.message }));

      if (pushResult?.fallback) {
        const tok2 = require('crypto').randomBytes(8).toString('hex');
        payslip.pdfStore[tok2] = { buffer: pdfBuffer, filename };
        const pdfUrl2 = `${process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com'}/pdf/${tok2}`;
        portalPdfs[tok2] = {
          token: tok2, url: pdfUrl2, filename,
          empName: req2.empName, empLineId: req2.empLineId,
          label: docLabel, month: req2.month, time: Date.now(),
        };
        console.log(`portalPdfs saved for ${req2.empName}`);
      }

      delete pending[requestId];
      deletePendingFromSheet(requestId).catch(() => {});
      if (requestLog[requestId]) requestLog[requestId].status = 'sent';
      await sheet.log({ name: req2.empName, month: req2.month, docType: req2.docType });

      await appendAuditLog('approve', req2, 'Portal');
      return res.json({ ok: true, action: 'approved', pushOk: !pushResult?.fallback });
    } catch (err) {
      return res.status(500).json({ error: err.message });
    }
  }

  res.status(400).json({ error: 'invalid action' });
});


// ════════════════════════════════════════════════════════
// E-Slip: ดึงข้อมูลเวลาเข้า-ออกของพนักงาน
// ════════════════════════════════════════════════════════
// Cache สำหรับ attendance แยกตาม lineId (5 นาที)
const attCache = {};
const LEAVE_CACHE = {}; // key = lineId
let LARK_LEAVE_ALL_CACHE = null; // cache ข้อมูลใบลาทั้งหมดจาก Lark
let LARK_LEAVE_CACHE_TS = 0;
const LARK_LEAVE_TTL = 10 * 60 * 1000; // 10 นาที
let LARK_LEAVE_LAST_TOTAL = null; // จำนวนรวมที่ Lark รายงานล่าสุด ใช้เช็คว่าดึงมาครบจริงก่อนเชื่อผลไปลบอะไร

app.get('/eslip/attendance', async (req, res) => {
  try {
    const { lineId } = req.query;
    if (!lineId) return res.status(400).json({ error: 'missing lineId' });

    // ดึงชื่อพนักงานจาก Lark
    const larkToken = await lark.getToken();
    let emp = await lark.findByLineId(larkToken, lineId).catch(() => null);
if (!emp) {
  // fallback Sheets
  const { google } = require('googleapis');
  const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
  const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Employees!A:AB' });
  const rows = r.data.values || [];
  const header = rows[0] || [];
  const col = name => header.findIndex(h => h.trim() === name.trim());
  const empRow = rows.slice(1).find(row => (row[col('Line ID')]||'').trim() === lineId);
  if (!empRow) return res.status(404).json({ error: 'not found' });
  const g = name => empRow[col(name)] || '';
  emp = {
    'ชื่อ - นามสกุล': g('ชื่อ - นามสกุล'),
    'ชุด':             g('ชุด'),
    'ตำแหน่ง':        g('ตำแหน่ง'),
    'ประเภท':          g('ประเภท'),
    'รหัสพนักงาน':    g('รหัสพนักงาน'),
    'Line ID':         lineId,
  };
}

    const rawName = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || '';
    const posMatch = rawName.match(/[（(]([^)）]+)[)）]/);
    const position = posMatch ? posMatch[1].trim() : (emp['ตำแหน่ง'] || '');
    const empName = payroll.normName(rawName.split('(')[0].split('（')[0]);
    const empId   = (emp['รหัสพนักงาน'] || '').toString().trim();

    // ดึงข้อมูล Attendance จาก Google Sheets
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const now2 = Date.now();
    const CACHE_TTL2 = 5 * 60 * 1000;

    // ดึง Attendance + Leave พร้อมกัน
    const [attResult, leaveData] = await Promise.all([
      sheets.spreadsheets.values.get({
        spreadsheetId: process.env.LOG_SHEET_ID,
        range: 'Attendance!A:F',
      }),
      (async () => {
        const cached = LEAVE_CACHE[lineId];
        if (cached && (now2 - cached.ts) < CACHE_TTL2) {
          return cached.data;
        }
        const d = await getLeaveDates(larkToken, empName, empId).catch(() => ({}));
        LEAVE_CACHE[lineId] = { data: d, ts: now2 };
        return d;
      })()
    ]);

    const rows = (attResult.data.values || []).slice(1);

    // กรองเฉพาะของพนักงานคนนี้ — fuzzy match
    console.log(`[Attendance] empName="${empName}" empId="${empId}" totalRows=${rows.length}`);

    // กรองด้วย ID เป็นหลัก (แม่นยำ 100%)
    let finalRows = [];
    if (empId) {
      finalRows = rows.filter(row => (row[2]||'').toString().trim() === empId.toString().trim());
      console.log(`[Attendance] ID match: ${finalRows.length} rows`);
    }
    // ถ้าไม่มี ID ให้ match ชื่อ — exact ก่อน แล้ว startsWith (รองรับชื่อถูก truncate)
    if (finalRows.length === 0) {
      const normName = (s) => (s||'').replace(/\s+/g,'').toLowerCase();
      const empNorm = normName(empName);
      // 1. exact match
      finalRows = rows.filter(row => normName(row[3]||'') === empNorm);
      console.log(`[Attendance] Exact name match: ${finalRows.length} rows`);
      // 2. startsWith match (ชื่อใน sheet อาจถูก truncate)
      if (finalRows.length === 0) {
        finalRows = rows.filter(row => {
          const sheetNorm = normName(row[3]||'');
          return empNorm.startsWith(sheetNorm) || sheetNorm.startsWith(empNorm);
        });
        console.log(`[Attendance] StartsWith name match: ${finalRows.length} rows`);
      }
    }

    // จัดกลุ่มตามวัน — เก็บทุก time ในวันเดียวกัน
    const byDate = {};
    // normalize helper: แปลง พ.ศ. → ค.ศ. ถ้า yyyy > 2400
    const normDate = (d) => {
      const p = d.split('/');
      if (p.length !== 3) return d;
      const y = parseInt(p[2]);
      if (y > 2400) p[2] = String(y - 543);
      // pad DD และ MM ให้เป็น 2 หลักเสมอ เพื่อให้ key สม่ำเสมอ
      p[0] = p[0].padStart(2, '0');
      p[1] = p[1].padStart(2, '0');
      return p.join('/');
    };
    // helper: บวก/ลบวัน DD/MM/YYYY
    const addDay = (dateStr, n) => {
      const [dd,mm,yy] = dateStr.split('/').map(Number);
      const d = new Date(yy, mm-1, dd);
      d.setDate(d.getDate() + n);
      return `${String(d.getDate()).padStart(2,'0')}/${String(d.getMonth()+1).padStart(2,'0')}/${d.getFullYear()}`;
    };

    // รวม rows พร้อม date จริง + เวลา
    const rawEntries = []; // [{date, time, hm}]
    finalRows.forEach(row => {
      const date = normDate((row[0]||'').trim());
      const time = (row[1]||'').trim();
      if (!date || !time) return;
      const [h,m] = time.split(':').map(Number);
      rawEntries.push({ date, time, hm: h*60+m });
    });

    // ── Cross-midnight rule ──
    // scan 00:00–03:29 ของวัน D → ถ้าวัน D-1 มี time-in → นับเป็น scan ออกของ D-1
    // ก่อนอื่นสร้าง byDate แบบ naive ก่อน
    rawEntries.forEach(({ date, time, hm }) => {
      if (!byDate[date]) byDate[date] = [];
      byDate[date].push(time);
    });

    // ตรวจ cross-midnight: scan 00:00–03:29 ที่ควรเป็น timeout ของวันก่อน
    const toM2 = t => { const[h,m,s]=(t||'00:00:00').split(':').map(Number); return h*60+m+(s||0)/60; };
    Object.keys(byDate).forEach(date => {
      const times = byDate[date];
      const prevDate = addDay(date, -1);
      if (!byDate[prevDate]) return; // ไม่มีข้อมูลวันก่อน
      const prevTimes = byDate[prevDate];
      // ถ้าวันก่อนมี scan ที่ 03:30+ (มี time-in จริง)
      const prevHasTimeIn = prevTimes.some(t => toM2(t) >= toM2('03:30:00') && toM2(t) < toM2('11:55:00'));
      if (!prevHasTimeIn) return;
      // หา scan ในวันนี้ที่อยู่ 00:00–03:29
      const toMove = times.filter(t => toM2(t) < toM2('03:30:00'));
      const toKeep = times.filter(t => toM2(t) >= toM2('03:30:00'));
      if (toMove.length === 0) return;
      // ย้าย 00:xx ไปเป็น timeout ของวันก่อนเสมอ
      toMove.forEach(t => prevTimes.push(t));
      if (toKeep.length === 0) delete byDate[date]; // วันนี้ไม่มี scan อื่นเหลือ
      else byDate[date] = toKeep;
    });

    console.log(`[Attendance] byDate keys: ${Object.keys(byDate).length} วัน`);
    // log ตัวอย่าง 3 วันแรก
    Object.entries(byDate).slice(0,3).forEach(([d,t]) => {
      console.log(`[Attendance]   ${d}: [${t.join(', ')}]`);
    });

    const toM = t => {
      // รองรับ cross-midnight: 00:xx–03:29 นับเป็นนาทีต่อจาก 24:00 (1440+)
      const[h,m,s]=(t||'00:00:00').split(':').map(Number);
      const mins = h*60+m+(s||0)/60;
      // ถ้าเวลา < 03:30 (บ่งชี้ว่าเป็น timeout ข้ามคืน) → บวก 1440 เพื่อเรียงลำดับถูก
      return mins;
    };
    const toMExt = t => {
      const[h,m,s]=(t||'00:00:00').split(':').map(Number);
      const mins = h*60+m+(s||0)/60;
      return mins < toM2('03:30:00') ? mins + 1440 : mins;
    };

    const records = Object.entries(byDate).map(([date, times]) => {
      // เรียงเวลา โดยให้ 00:xx–03:29 อยู่หลังสุด (cross-midnight)
      const sorted = [...times].sort((a,b) => toMExt(a) - toMExt(b));
      const first  = sorted[0];
      const last   = sorted[sorted.length-1];
      const fm     = toM(first);
      const lmExt  = toMExt(last); // ใช้ extended สำหรับ OT คำนวณ

      // ── Time-in rule ──
      // scan แรก 03:30–11:54 → time-in ปกติ
      // scan แรก 11:55+ → ลืม scan เข้า → ไม่มี time-in (timeout only)
      const firstIsTimeIn = fm >= toM2('03:30:00') && fm < toM2('11:55:00');

      let timeIn  = firstIsTimeIn ? first : null;
      let timeOut = null;
      let status  = 'ok', lateMinutes = 0;

      if (!firstIsTimeIn) {
        // scan แรก = สแกนออกเลย ไม่มีสแกนเข้า → แสดงเป็น timeout only
        timeOut = first;
        status  = 'ok'; // ไม่นับสาย ไม่รู้เวลาเข้าจริง
      } else {
        // มี time-in → หา time-out = scan ถัดไปที่ >= 11:55
        const outCandidates = sorted.slice(1).filter(t => toMExt(t) >= toM2('11:55:00'));
        timeOut = outCandidates.length > 0 ? outCandidates[outCandidates.length-1] : null;

        // สถานะสาย
        if (fm <= toM2('08:00:59'))       status = 'ok';
        else if (fm < toM2('11:55:00')) { status = 'late'; lateMinutes = Math.round(fm - toM2('08:01:00')); }
      }

      // ── OT คำนวณจาก timeOut (extended minutes) ──
      let ot = 0;
      if (timeIn && timeOut) {
        const lm = toMExt(timeOut); // อาจ > 1440 ถ้าข้ามคืน
        if      (lm >= toM2('11:50:00') && lm <= toM2('12:30:00')) status = 'half-pm';
        else if (lm >= toM2('17:30:00') && lm < toM2('17:55:00')) ot = 0.5;
        else if (lm >= toM2('17:55:00') && lm < toM2('18:25:00')) ot = 1.0;
        else if (lm >= toM2('18:25:00') && lm < toM2('18:55:00')) ot = 1.5;
        else if (lm >= toM2('18:55:00') && lm < toM2('19:25:00')) ot = 2.0;
        else if (lm >= toM2('19:25:00') && lm < toM2('19:55:00')) ot = 2.5;
        else if (lm >= toM2('19:55:00') && lm < toM2('20:25:00')) ot = 3.0;
        else if (lm >= toM2('20:25:00') && lm < toM2('20:55:00')) ot = 3.5;
        else if (lm >= toM2('20:55:00') && lm < toM2('21:25:00')) ot = 4.0;
        else if (lm >= toM2('21:25:00') && lm < toM2('21:55:00')) ot = 4.5;
        else if (lm >= toM2('21:55:00') && lm < toM2('22:25:00')) ot = 5.0;
        else if (lm >= toM2('22:25:00') && lm < toM2('22:55:00')) ot = 5.5;
        else if (lm >= toM2('22:55:00') && lm < toM2('23:25:00')) ot = 6.0;
        else if (lm >= toM2('23:25:00') && lm < toM2('23:55:00')) ot = 6.5;
        // cross-midnight (lm >= 1440 คือ 00:xx วันถัดไป ซึ่ง toMExt แปลงแล้ว)
        else if (lm >= 1440+0   && lm < 1440+25)  ot = 7.0;  // 00:00–00:25
        else if (lm >= 1440+25  && lm < 1440+55)  ot = 7.5;  // 00:25–00:55
        else if (lm >= 1440+55  && lm < 1440+85)  ot = 8.0;  // 00:55–01:25
        else if (lm >= 1440+85  && lm < 1440+115) ot = 8.5;  // 01:25–01:55
        else if (lm >= 1440+115 && lm < 1440+145) ot = 9.0;  // 01:55–02:25
        else if (lm >= 1440+145)                   ot = 9.0;  // 02:25+ สูงสุด
      }

      return {
        date,
        time:    timeIn,
        timeOut: timeOut,
        late:    status === 'late',
        lateMinutes,
        status,
        ot,
        noTimeIn: !firstIsTimeIn, // flag: ไม่มี time-in (ลืมสแกน)
      };
    }).sort((a, b) => {
      const [ad,am,ay] = a.date.split('/').map(Number);
      const [bd,bm,by] = b.date.split('/').map(Number);
      return (by*10000+bm*100+bd) - (ay*10000+am*100+ad);
    });

    // คำนวณ summary รายเดือนและทั้งหมด
    const summaryByMonth = {};
    let totalWork = 0, totalLate = 0, totalOT = 0;

    records.forEach(r => {
      const [dd, mm, yyyy] = r.date.split('/');
      const key = `${mm}/${yyyy}`;
      if (!summaryByMonth[key]) {
        summaryByMonth[key] = { month: key, work: 0, late: 0, lateMinutes: 0, ot: 0, otHours: 0 };
      }
      const s = summaryByMonth[key];
      if (r.status !== 'half-am' && r.status !== 'half-pm') {
        s.work++; totalWork++;
      }
      if (r.late) { s.late++; s.lateMinutes += r.lateMinutes || 0; totalLate++; }
      if (r.ot > 0) { s.ot++; s.otHours += r.ot; totalOT += r.ot; }
    });

    const summary = {
      total: { work: totalWork, late: totalLate, ot: totalOT },
      byMonth: Object.values(summaryByMonth).sort((a, b) => {
        const [am, ay] = a.month.split('/').map(Number);
        const [bm, by] = b.month.split('/').map(Number);
        return (by * 100 + bm) - (ay * 100 + am);
      })
    };

    // ใช้ leaveData ที่ดึงมาแล้วพร้อมกัน
    const leaveMap = leaveData;

    // เพิ่มข้อมูลลาในวันที่ไม่มีสแกน
    const allDates = new Set(records.map(r => r.date));
    const leaveRecords = Object.entries(leaveMap)
      .filter(([date]) => !allDates.has(date))
      .map(([date, leaveType]) => ({
        date, time: null, timeOut: null,
        late: false, lateMinutes: 0, status: 'leave',
        ot: 0, leaveType
      }));

    // รวม records และ leaveRecords เรียงใหม่
    const allRecords = [...records, ...leaveRecords].sort((a, b) => {
      const [ad,am,ay] = a.date.split('/').map(Number);
      const [bd,bm,by] = b.date.split('/').map(Number);
      return (by*10000+bm*100+bd) - (ay*10000+am*100+ad);
    });

    // คำนวณ summary ใหม่รวม leave
    const summaryByMonth2 = {};
    let totalWork2 = 0, totalLate2 = 0, totalOT2 = 0;
    allRecords.forEach(r => {
      const [dd, mm, yyyy] = r.date.split('/');
      const key = `${mm}/${yyyy}`;
      if (!summaryByMonth2[key]) summaryByMonth2[key] = { month: key, work: 0, late: 0, lateMinutes: 0, ot: 0, otHours: 0, leave: 0 };
      const s = summaryByMonth2[key];
      if (r.status === 'leave') { s.leave++; return; }
      if (r.status !== 'half-am' && r.status !== 'half-pm') { s.work++; totalWork2++; }
      if (r.late) { s.late++; s.lateMinutes += r.lateMinutes || 0; totalLate2++; }
      if (r.ot > 0) { s.ot++; s.otHours += r.ot; totalOT2 += r.ot; }
    });

    const summary2 = {
      total: { work: totalWork2, late: totalLate2, ot: totalOT2 },
      byMonth: Object.values(summaryByMonth2).sort((a, b) => {
        const [am, ay] = a.month.split('/').map(Number);
        const [bm, by] = b.month.split('/').map(Number);
        return (by * 100 + bm) - (ay * 100 + am);
      })
    };


    // ── ดึง Fieldwork records แล้ว merge ──
    let fieldworkRecords = [];
    try {
      const fwSheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
      const fwR = await fwSheets.spreadsheets.values.get({
        spreadsheetId: process.env.LOG_SHEET_ID,
        range: 'FieldworkAttendance!A:J',
      });
      const fwRows = (fwR.data.values || []).slice(1);
      fwRows.filter(r => r[2] === lineId && (r[5] === 'checkin' || r[5] === 'checkout')).forEach(r => {
        const gpsParts = (r[8] || '').split(',');
        fieldworkRecords.push({
          date: r[0], time: r[1] || '', timeOut: null,
          late: false, lateMinutes: 0,
          status: r[5] === 'checkin' ? 'field-in' : 'field-out',
          ot: 0, isFieldwork: true,
          jobNo: r[6] || '', company: r[7] || '',
          lat: gpsParts[0] ? parseFloat(gpsParts[0]) : null,
          lng: gpsParts[1] ? parseFloat(gpsParts[1]) : null,
        });
      });
      const fwByDate = {};
      fieldworkRecords.forEach(r => {
        if (!fwByDate[r.date]) fwByDate[r.date] = { in: null, out: null, meta: r };
        if (r.status === 'field-in') fwByDate[r.date].in = r.time;
        if (r.status === 'field-out') fwByDate[r.date].out = r.time;
      });
      fieldworkRecords = Object.entries(fwByDate).map(([date, d]) => ({
        date, time: d.in || '', timeOut: d.out || null,
        late: false, lateMinutes: 0, status: 'field-in', ot: 0,
        isFieldwork: true, jobNo: d.meta.jobNo, company: d.meta.company,
        lat: d.meta.lat, lng: d.meta.lng,
        mapsUrl: d.meta.lat && d.meta.lng ? `https://maps.google.com/?q=${d.meta.lat},${d.meta.lng}` : null,
      }));
    } catch(fwErr) { console.log('[attendance] fieldwork skipped:', fwErr.message); }

    const allDatesSet = new Set(allRecords.map(r => r.date));
    const fwMerged = fieldworkRecords.filter(r => !allDatesSet.has(r.date));
    const fwDates = new Set(fwMerged.map(x => x.date));
    const finalRecords = [...allRecords, ...fwMerged,
      ...leaveRecords.filter(r => !allDatesSet.has(r.date) && !fwDates.has(r.date))
    ].sort((a, b) => {
      const [ad,am,ay] = a.date.split('/').map(Number);
      const [bd,bm,by] = b.date.split('/').map(Number);
      return (by*10000+bm*100+bd) - (ay*10000+am*100+ad);
    });

    // ดึง Holidays
let holidays = [];
try {
  const holR = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Holidays!A:B' });
  holidays = (holR.data.values || []).slice(1).map(r => {
    let date = r[0] || '';
    const parts = date.split('/');
    if (parts.length === 3 && parseInt(parts[2]) > 2400) {
      parts[2] = String(parseInt(parts[2]) - 543);
      date = parts.join('/');
    }
    return { date, name: r[1] || 'วันหยุดบริษัท' };
  });
} catch(e) {}
res.json({ name: empName, position, records: finalRecords, summary: summary2, holidays });
  } catch(e) {
    console.error('/eslip/attendance error:', e.message);
    res.status(500).json({ error: e.message });
  }
});


// ════════════════════════════════════════════════════════
// ATTENDANCE ADMIN ENDPOINTS
// ════════════════════════════════════════════════════════

// ดึงข้อมูล attendance ทุกคน + holidays สำหรับ admin
app.get('/admin/attendance', async (req, res) => {
  const { password, year, month } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;

    // ดึง Attendance
    const attR = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Attendance!A:F' });
    const attRows = (attR.data.values || []).slice(1);

    // ดึง Holidays
    let holidays = [];
    try {
      const holR = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Holidays!A:B' });
      holidays = (holR.data.values || []).slice(1).map(r => ({ date: r[0], name: r[1] || 'วันหยุดบริษัท' }));
    } catch(e) {}

    // ดึงพนักงานจาก Lark
    const larkToken = await lark.getToken();
    const emps = await lark.getAllEmployees(larkToken).catch(() => []);

    // กรองตามรอบเดือน (26 เดือนก่อน - 25 เดือนนี้)
    const y = parseInt(year) || new Date().getFullYear();
    const m = parseInt(month) || new Date().getMonth() + 1;
    // รอบ: 26 เดือนก่อน - 25 เดือนนี้
    const prevM = m === 1 ? 12 : m - 1;
    const prevY = m === 1 ? y - 1 : y;
    const startDate = `26/${String(prevM).padStart(2,'0')}/${prevY}`;
    const endDate   = `25/${String(m).padStart(2,'0')}/${y}`;

    // สร้าง array วันในรอบ
    const start = new Date(prevY, prevM-1, 26);
    const end   = new Date(y, m-1, 25);
    const days = [];
    for (let d = new Date(start); d <= end; d.setDate(d.getDate()+1)) {
      const dd = String(d.getDate()).padStart(2,'0');
      const mm = String(d.getMonth()+1).padStart(2,'0');
      const yyyy = d.getFullYear();
      days.push(`${dd}/${mm}/${yyyy}`);
    }

    // สร้าง map รหัสพนักงาน → ชื่อ Lark
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
    const larkEmps = emps.map(e => ({
      raw: e,
      clean: (e['ชื่อ - นามสกุล']||'').split('(')[0].trim(),
      norm: normN((e['ชื่อ - นามสกุล']||'').split('(')[0]),
      id: (e['รหัสพนักงาน']||'').toString().trim()
    }));

    // สร้าง ID → ชื่อ map
    const idToName = {};
    larkEmps.forEach(e => { if(e.id) idToName[e.id] = e.clean; });

    // จัด attendance โดย map ID/ชื่อ → ชื่อ Lark
    const attMap = {};
    attRows.forEach(row => {
      const rawDate = (row[0]||'').trim();
      const time = row[1];
      const attId = (row[2]||'').toString().trim();
      const rawAtt = (row[3]||'').trim();
      if (!rawDate || !time) return;
      // normalize: pad DD/MM, แปลง พ.ศ.→ค.ศ.
      const dateParts = rawDate.split('/');
      if (dateParts.length !== 3) return;
      let [dd, mm, yy] = dateParts;
      if (parseInt(yy) > 2400) yy = String(parseInt(yy) - 543);
      const date = dd.padStart(2,'0') + '/' + mm.padStart(2,'0') + '/' + yy;

      // หาชื่อ Lark — ใช้ ID ก่อน ถ้าไม่มีค่อย fuzzy name
      let larkName = rawAtt;
      if (attId && idToName[attId]) {
        larkName = idToName[attId];
      } else {
        const attNorm = normN(rawAtt);
        // 1. exact/includes/startsWith match
        for (const le of larkEmps) {
          const ln = le.norm;
          if (ln === attNorm || ln.includes(attNorm) || attNorm.includes(ln) ||
              (ln.length >= 4 && attNorm.includes(ln.slice(0,4)))) {
            larkName = le.clean; break;
          }
        }
        // 2. ถ้ายังไม่ match — ลอง best partial match (ชื่อหน้าตรงกัน)
        if (larkName === rawAtt && rawAtt.length >= 3) {
          let bestScore = 0, bestClean = rawAtt;
          for (const le of larkEmps) {
            const ln = le.norm;
            let score = 0;
            const minLen = Math.min(ln.length, attNorm.length);
            for (let i = 0; i < minLen; i++) {
              if (ln[i] === attNorm[i]) score++; else break;
            }
            if (score >= 4 && score > bestScore) {
              bestScore = score; bestClean = le.clean;
            }
          }
          if (bestScore >= 4) larkName = bestClean;
        }
      }

      if (!attMap[date]) attMap[date] = {};
      if (!attMap[date][larkName]) attMap[date][larkName] = [];
      attMap[date][larkName].push(time);
    });

    // ── Cross-midnight: scan 00:00–03:29 ของวัน D → ย้ายเป็น timeout ของวัน D-1 ──
    const toMx = t => { const[h,m,s]=(t||'00:00:00').split(':').map(Number); return h*60+m+(s||0)/60; };
    const addDayStr = (dateStr, n) => {
      const [dd,mm,yy] = dateStr.split('/').map(Number);
      const d = new Date(yy, mm-1, dd); d.setDate(d.getDate()+n);
      return `${String(d.getDate()).padStart(2,'0')}/${String(d.getMonth()+1).padStart(2,'0')}/${d.getFullYear()}`;
    };
    // เรียงวันที่ก่อน process
    const sortedDates = Object.keys(attMap).sort((a,b) => {
      const [ad,am,ay]=a.split('/').map(Number), [bd,bm,by]=b.split('/').map(Number);
      return (ay*10000+am*100+ad)-(by*10000+bm*100+bd);
    });
    sortedDates.forEach(date => {
      const prevDate = addDayStr(date, -1);
      if (!attMap[prevDate]) return;
      Object.keys(attMap[date]).forEach(name => {
        const times = attMap[date][name];
        // ถ้าวันก่อนมี time-in จริง (03:30–11:54)
        const prevTimes = attMap[prevDate][name] || [];
        const prevHasTimeIn = prevTimes.some(t => toMx(t) >= toMx('03:30:00') && toMx(t) < toMx('11:55:00'));
        if (!prevHasTimeIn) return;
        // หา scan 00:00–03:29 ในวันนี้
        const toMove = times.filter(t => toMx(t) < toMx('03:30:00'));
        const toKeep = times.filter(t => toMx(t) >= toMx('03:30:00'));
        if (!toMove.length) return;
        // ย้าย
        if (!attMap[prevDate][name]) attMap[prevDate][name] = [];
        toMove.forEach(t => attMap[prevDate][name].push(t));
        if (!toKeep.length) delete attMap[date][name];
        else attMap[date][name] = toKeep;
      });
      // ลบ date ที่ไม่มีข้อมูลเหลือ
      if (!Object.keys(attMap[date]).length) delete attMap[date];
    });

    res.json({ days, attMap, holidays, emps: larkEmps.map(e => ({
      name: e.clean,
      type: (e.raw['ประเภท']||'').includes('รายวัน') ? 'daily' : 'monthly'
    })), startDate, endDate, year: y, month: m });
  } catch(e) {
    console.error('/admin/attendance error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ดึง leave map สำหรับ admin
app.get('/admin/leave-map', async (req, res) => {
  const { password, year, month } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const larkToken = await lark.getToken();
    const axios = require('axios');
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();

    // ดึงพนักงานทั้งหมด
    const emps = await lark.getAllEmployees(larkToken).catch(() => []);
    const larkEmps = emps.map(e => ({
      clean: (e['ชื่อ - นามสกุล']||'').split('(')[0].trim(),
      norm: normN((e['ชื่อ - นามสกุล']||'').split('(')[0])
    }));

    // ดึง leave records
    const allRecords = await fetchAllLarkLeaveRecords(larkToken); // ตัวดึงกลาง ครบทุกหน้า

    // สร้าง leaveMap: { empName: { 'dd/mm/yyyy': leaveType } }
    const leaveMap = {};
    allRecords.forEach(item => {
      const f = item.fields;
      const rawName = (f['ชื่อ-นามสกุล'] || '').split('(')[0].trim();
      const rn = normN(rawName);
      const type = f['ประเภทการลา'] || 'ลา';
      const start = f['ลาตั้งเเต่วันที่'];
      const end   = f['จนถึงวันที่'];
      if (!start) return;

      // หาชื่อ Lark ที่ match
      let larkName = rawName;
      for (const le of larkEmps) {
        if (le.norm === rn || le.norm.includes(rn) || rn.includes(le.norm) ||
            (le.norm.length >= 4 && rn.includes(le.norm.slice(0,4)))) {
          larkName = le.clean; break;
        }
      }

      if (!leaveMap[larkName]) leaveMap[larkName] = {};
      const toTD = ts => {
        const d = new Date(ts + 7*60*60*1000);
        return { dd: String(d.getUTCDate()).padStart(2,'0'), mm: String(d.getUTCMonth()+1).padStart(2,'0'), yyyy: d.getUTCFullYear() };
      };
      const s = toTD(start), e2 = end ? toTD(end) : s;
      const cur2 = new Date(Date.UTC(s.yyyy, parseInt(s.mm)-1, parseInt(s.dd)));
      const fin2 = new Date(Date.UTC(e2.yyyy, parseInt(e2.mm)-1, parseInt(e2.dd)));
      while (cur2 <= fin2) {
        const dd = String(cur2.getUTCDate()).padStart(2,'0');
        const mm = String(cur2.getUTCMonth()+1).padStart(2,'0');
        const yyyy = cur2.getUTCFullYear();
        leaveMap[larkName][`${dd}/${mm}/${yyyy}`] = type;
        cur2.setUTCDate(cur2.getUTCDate()+1);
      }
    });

    res.json({ leaveMap });
  } catch(e) {
    console.error('/admin/leave-map error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ดูประเภทการลาทั้งหมด
app.get('/admin/leave-types', async (req, res) => {
  const { password } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const larkToken = await lark.getToken();
    const axios = require('axios');
    let allRecords = [], pageToken = '';
    for (let i = 0; i < 10; i++) {
      const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/T1RhbpctWafjxGsoVVtlSJaGgJf/tables/${LARK_LEAVE_TABLE}/records?page_size=100${pageToken ? '&page_token=' + pageToken : ''}`;
      const r = await axios.get(url, { headers: { Authorization: `Bearer ${larkToken}` } });
      const data = r.data?.data;
      allRecords = allRecords.concat(data?.items || []);
      if (!data?.has_more) break;
      pageToken = data.page_token || '';
    }
    
    const types = [...new Set(allRecords.map(r => r.fields['ประเภทการลา']).filter(Boolean))];
    res.json({ types, total: allRecords.length });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// เพิ่ม/ลบวันหยุด
// Lark Webhook รับใบลา
app.post('/lark/leave-webhook', express.json(), async (req, res) => {
  try {
    if (req.body?.challenge) return res.json({ challenge: req.body.challenge });
    let larkToken = null;
    try { larkToken = await lark.getToken(); } catch(e) {}
    const event = req.body?.event || req.body;
    const fields = event?.record?.fields || event?.fields || {};
// รองรับทั้ง object และ string จาก Lark
const getRaw = (v) => {
   if (!v) return '';
   if (typeof v === 'string') return v;
   if (Array.isArray(v)) return v.map(x => typeof x === 'object' ? (x.text||x.value||'') : x).join(', ');
   if (typeof v === 'object') return v.text || v.value || '';
   return String(v);
};
const name = getRaw(fields['ชื่อ-นามสกุล'] || fields['ชื่อ - นามสกุล']);
const type = getRaw(fields['ประเภทการลา']);
    const daysRaw = getRaw(fields['ลาทั้งสิ้น']);
    const daysParsed = parseFloat(daysRaw);
    const days = isNaN(daysParsed) ? 0 : daysParsed;
    if (isNaN(daysParsed)) {
      console.warn('[LeaveWebhook] ลาทั้งสิ้น parse failed, raw value:', JSON.stringify(fields['ลาทั้งสิ้น']));
    }
    const recordId = event?.record?.record_id || event?.record_id || '';
    const toThaiDate = ts => {
  if (!ts) return '';
// รองรับทั้ง timestamp number และ string dd/mm/yyyy
  if (typeof ts === 'string' && ts.includes('/')) return ts;
  if (typeof ts === 'string' && /^\d{4}-\d{2}-\d{2}/.test(ts)) { const [yy, mm2, dd2] = ts.slice(0,10).split('-'); return `${dd2}/${mm2}/${yy}`; }
  const num = parseInt(ts);
  if (isNaN(num)) return '';
  const d = new Date(num + 7 * 60 * 60 * 1000);
      return `${String(d.getUTCDate()).padStart(2,'0')}/${String(d.getUTCMonth()+1).padStart(2,'0')}/${d.getUTCFullYear()}`;
    };
    const startDate = toThaiDate(fields['ลาตั้งเเต่วันที่'] || fields['ลาตั้งแต่วันที่']);
    const endDate = toThaiDate(fields['จนถึงวันที่']);
    console.log('[LeaveWebhook] recv:', JSON.stringify({ keys: Object.keys(fields), name, type, start: fields['ลาตั้งเเต่วันที่'] ?? fields['ลาตั้งแต่วันที่'], end: fields['จนถึงวันที่'], days: fields['ลาทั้งสิ้น'], recordId }));
    if (!name || !type) {
      console.warn('[LeaveWebhook] ข้าม: ไม่มีชื่อหรือประเภทการลาใน payload — เช็ค body ของ automation ใน Lark (ต้องส่งฟิลด์ ชื่อ-นามสกุล, ประเภทการลา)');
      return res.json({ ok: true });
    }
    if (!startDate) console.warn('[LeaveWebhook] ไม่มีวันที่เริ่มลาใน payload (ยังแจ้งเตือนต่อ แต่ไม่บันทึกลง Sheet)');
    // บันทึก Sheet = audit log เท่านั้น: ถ้าพังต้องไม่บล็อกการแจ้งเตือน
    if (startDate) try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    const meta = await sheets.spreadsheets.get({ spreadsheetId: sid });
    if (!meta.data.sheets.some(s => s.properties.title === 'Leave')) {
      await sheets.spreadsheets.batchUpdate({ spreadsheetId: sid, requestBody: { requests: [{ addSheet: { properties: { title: 'Leave' } } }] } });
      await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'Leave!A1', valueInputOption: 'RAW', requestBody: { values: [['record_id','ชื่อ-นามสกุล','ประเภทการลา','ลาตั้งแต่วันที่','จนถึงวันที่','ลาทั้งสิ้น','บันทึกเมื่อ']] } });
    }
    const existing = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Leave!A:A' });
    const existingIds = (existing.data.values || []).slice(1).map(r => r[0]);
    const row = [recordId, name, type, startDate, endDate, days, new Date().toLocaleString('th-TH',{timeZone:'Asia/Bangkok'})];
    if (recordId && existingIds.includes(recordId)) {
      const rowIdx = existingIds.indexOf(recordId) + 2;
      await sheets.spreadsheets.values.update({ spreadsheetId: sid, range: `Leave!A${rowIdx}:G${rowIdx}`, valueInputOption: 'RAW', requestBody: { values: [row] } });
    } else {
      await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'Leave!A:G', valueInputOption: 'RAW', requestBody: { values: [row] } });
    }
    } catch (eSheet) { console.error('[LeaveWebhook] sheet log error:', eSheet.message); }
    Object.keys(LEAVE_CACHE).forEach(k => delete LEAVE_CACHE[k]);
    LARK_LEAVE_ALL_CACHE = null;
    console.log(`[LeaveWebhook] ${name} ${type} ${startDate}`);

    // ── แจ้งวันลาคงเหลือกลับหาพนักงาน ──────────────────────
    try {
      const normN2 = s => (s||'').replace(/\s+/g,'').toLowerCase();
      const nameNorm = normN2(name.split('(')[0]);
      console.log('[LeaveWebhook] notify: nameNorm=', nameNorm);
      // ── หาพนักงานและวันลาคงเหลือจากตารางพนักงานใน Lark ตรงๆ (ไม่แตะ Sheet) — ถ้า Lark ดึงไม่ได้ จะ throw แล้วข้าม notify รอบนี้ไปเฉยๆ ──
      let leaveDate2;
      { const [sd, sm, sy] = (startDate || '').split('/').map(Number); if (sd && sm && sy) leaveDate2 = new Date(Date.UTC(sy, sm - 1, sd, 5)); }
      const emps2 = await lark.getAllEmployees(larkToken, leaveDate2);
      const empRow2 = emps2.find(e => normN2(getRawLarkField(e['ชื่อ - นามสกุล']).split('(')[0]) === nameNorm);
      console.log('[LeaveWebhook] empRow2 found:', !!empRow2);
      if (empRow2) {
        const lineId2 = getRawLarkField(empRow2['Line ID'] ?? empRow2['LineID'] ?? empRow2['Line_ID']).trim();
        console.log('[LeaveWebhook] lineId2:', lineId2);
        if (lineId2) {
          const remaining = {
            ลากิจ:   larkNum(empRow2['คงเหลือลากิจ']),
            ลาป่วย:  larkNum(empRow2['คงเหลือลาป่วย']),
            พักร้อน: larkNum(empRow2['คงเหลือพักร้อน']),
            วันเกิด: larkNum(empRow2['คงเหลือลาวันเกิด']),
            ลาคลอด:  larkNum(empRow2['คงเหลือลาคลอด']),
          };
          const leaveIcon = type.includes('ป่วย')?'🤒':type.includes('กิจ')?'📋':type.includes('พักร้อน')?'🏖':type.includes('เกิด')?'🎂':type.includes('คลอด')?'👶':'📅';
          const leaveColor = type.includes('กิจ')?'#DC2626':type.includes('ป่วย')?'#2563EB':type.includes('พักร้อน')?'#16A34A':type.includes('ไม่รับค่าจ้าง')?'#7C3AED':type.includes('เกิด')?'#EC4899':type.includes('คลอด')?'#EC4899':'#1B3E6F';
          const dateStr = `${startDate}${endDate&&endDate!==startDate?' – '+endDate:''}`;
          await push(lineId2, {
            type: 'flex', altText: `${leaveIcon} บันทึกใบลาแล้ว — ${type}`,
            contents: {
              type: 'bubble',
              header: { type:'box', layout:'vertical', backgroundColor:leaveColor, paddingAll:'20px',
                contents:[
                  { type:'box', layout:'horizontal', alignItems:'center', contents:[
                    { type:'text', text:leaveIcon, size:'xxl', flex:0 },
                    { type:'box', layout:'vertical', flex:1, paddingStart:'12px',
                      contents:[
                        { type:'text', text:'บันทึกใบลาแล้ว', color:'#ffffff', weight:'bold', size:'lg' },
                        { type:'text', text:type, color:'#ffffff', size:'sm', margin:'xs' },
                      ]
                    },
                  ]},
                ]
              },
              body: { type:'box', layout:'vertical', paddingAll:'16px', spacing:'md',
                contents:[
                  { type:'box', layout:'horizontal', spacing:'md',
                    contents:[
                      { type:'box', layout:'vertical', flex:1, alignItems:'center',
                        contents:[
                          { type:'text', text:'📅 วันที่ลา', size:'xs', color:'#9CA3AF', align:'center' },
                          { type:'text', text:dateStr, size:'sm', weight:'bold', color:'#111827', margin:'xs', align:'center', wrap:true },
                        ]
                      },
                      { type:'box', layout:'vertical', flex:1, alignItems:'center',
                        contents:[
                          { type:'text', text:'จำนวน', size:'xs', color:'#9CA3AF', align:'center' },
                          { type:'text', text:`${days} วัน`, size:'xl', weight:'bold', color:leaveColor, margin:'xs', align:'center' },
                        ]
                      },
                    ]
                  },
                  { type:'separator' },
                  { type:'text', text:'วันลาคงเหลือหลังลาครั้งนี้', size:'xs', color:'#9CA3AF', align:'center' },
                  { type:'box', layout:'horizontal', spacing:'sm',
                    contents:[
                      { type:'box', layout:'vertical', flex:1, backgroundColor:'#F0FDF4', cornerRadius:'10px', paddingAll:'8px', alignItems:'center',
                        contents:[
                          { type:'text', text:'🚗', size:'md', align:'center' },
                          { type:'text', text:'ลากิจ', size:'xxs', color:'#6B7280', align:'center', margin:'xs' },
                          { type:'text', text:String(remaining.ลากิจ), size:'lg', weight:'bold', color:'#16A34A', align:'center' },
                        ]
                      },
                      { type:'box', layout:'vertical', flex:1, backgroundColor:'#FEF2F2', cornerRadius:'10px', paddingAll:'8px', alignItems:'center',
                        contents:[
                          { type:'text', text:'😷', size:'md', align:'center' },
                          { type:'text', text:'ลาป่วย', size:'xxs', color:'#6B7280', align:'center', margin:'xs' },
                          { type:'text', text:String(remaining.ลาป่วย), size:'lg', weight:'bold', color:'#DC2626', align:'center' },
                        ]
                      },
                      { type:'box', layout:'vertical', flex:1, backgroundColor:'#F5F3FF', cornerRadius:'10px', paddingAll:'8px', alignItems:'center',
                        contents:[
                          { type:'text', text:'🏖', size:'md', align:'center' },
                          { type:'text', text:'พักร้อน', size:'xxs', color:'#6B7280', align:'center', margin:'xs' },
                          { type:'text', text:String(remaining.พักร้อน), size:'lg', weight:'bold', color:'#7C3AED', align:'center' },
                        ]
                      },
                      { type:'box', layout:'vertical', flex:1, backgroundColor:'#FFFBEB', cornerRadius:'10px', paddingAll:'8px', alignItems:'center',
                        contents:[
                          { type:'text', text:'🎂', size:'md', align:'center' },
                          { type:'text', text:'วันเกิด', size:'xxs', color:'#6B7280', align:'center', margin:'xs' },
                          { type:'text', text:String(remaining.วันเกิด), size:'lg', weight:'bold', color:'#D97706', align:'center' },
                        ]
                      },
                    ]
                  },
                ]
              },
              footer: { type:'box', layout:'vertical', paddingAll:'12px', backgroundColor:'#F9FAFB',
                contents:[{ type:'text', text:'ธนพลเอ็นจิเนียริ่ง · ระบบ HR อัตโนมัติ', size:'xxs', color:'#9CA3AF', align:'center' }]
              }
            }
          }).catch(e3 => { console.log('[LeaveWebhook] push error:', e3.message, JSON.stringify(e3.response?.data)); });
        }
      }
    } catch(e2) { console.log('[LeaveWebhook] notify error:', e2.message, e2.stack); }

    res.json({ ok: true });
  } catch(e) { console.error('[LeaveWebhook] error:', e.message); res.status(500).json({ error: e.message }); }
});

app.post('/admin/holidays', express.json(), async (req, res) => {
  const { password, action, date, name } = req.body;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;

    // ตรวจ/สร้าง Holidays sheet
    const meta = await sheets.spreadsheets.get({ spreadsheetId: sid });
    const exists = meta.data.sheets.some(s => s.properties.title === 'Holidays');
    if (!exists) {
      await sheets.spreadsheets.batchUpdate({ spreadsheetId: sid,
        requestBody: { requests: [{ addSheet: { properties: { title: 'Holidays' } } }] }
      });
      await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'Holidays!A1',
        valueInputOption: 'RAW', requestBody: { values: [['วันที่', 'ชื่อวันหยุด']] }
      });
    }

    if (action === 'add') {
      await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'Holidays!A:B',
        valueInputOption: 'RAW', requestBody: { values: [[date, name || 'วันหยุดบริษัท']] }
      });
    } else if (action === 'delete') {
      // ดึงทั้งหมดแล้วลบแถวที่ตรง
      const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Holidays!A:B' });
      const rows = r.data.values || [];
      const sheetId = meta.data.sheets.find(s => s.properties.title === 'Holidays').properties.sheetId;
      const delIdx = rows.findIndex((row, i) => i > 0 && row[0] === date);
      if (delIdx > 0) {
        await sheets.spreadsheets.batchUpdate({ spreadsheetId: sid,
          requestBody: { requests: [{ deleteDimension: { range: {
            sheetId, dimension: 'ROWS', startIndex: delIdx, endIndex: delIdx + 1
          }}}]}
        });
      }
    }
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ════════════════════════════════════════════════════════
// Telegram Attendance Webhook
// ════════════════════════════════════════════════════════
app.post('/telegram-webhook', async (req, res) => {
  res.sendStatus(200); // ตอบ Telegram ก่อนเสมอ
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const spreadsheetId = process.env.LOG_SHEET_ID;
    await telegramBot.handleTelegramUpdate(req.body, sheets, spreadsheetId);
  } catch(e) {
    console.error('telegram webhook error:', e.message);
  }
});

// ── ตั้ง Telegram Webhook ──────────────────────────────
app.get('/telegram-setup', async (req, res) => {
  try {
    const token = process.env.TELEGRAM_TOKEN;
    // ลบ Webhook ออกก่อนเสมอ เพื่อให้ polling ทำงานได้
    await require('axios').post(
      `https://api.telegram.org/bot${token}/deleteWebhook`,
      { drop_pending_updates: true }
    );
    res.json({ ok: true, message: 'Webhook removed — polling is active' });
  } catch(e) {
    res.json({ ok: false, error: e.message });
  }
});

// ── ดูประวัติ Attendance ──────────────────────────────
app.get('/attendance', async (req, res) => {
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const r = await sheets.spreadsheets.values.get({
      spreadsheetId: process.env.LOG_SHEET_ID,
      range: 'Attendance!A:F',
    });
    const rows = r.data.values || [];
    res.json({ total: rows.length - 1, rows: rows.slice(1).slice(-100) });
  } catch(e) {
    res.status(500).json({ error: e.message });
  }
});

// ── รวม PDF หลายไฟล์เป็นไฟล์เดียว ─────────────────────────
async function mergePdfs(buffers) {
  try {
    const { PDFDocument } = require('pdf-lib');
    const merged = await PDFDocument.create();
    for (const buf of buffers) {
      const doc   = await PDFDocument.load(buf);
      const pages = await merged.copyPages(doc, doc.getPageIndices());
      pages.forEach(p => merged.addPage(p));
    }
    const bytes = await merged.save();
    return Buffer.from(bytes);
  } catch(e) {
    // pdf-lib ไม่มี — ส่งแค่เดือนแรก
    console.error('mergePdfs error:', e.message);
    return buffers[0];
  }
}

// ════════════════════════════════════════════════════════
// Start server
// ════════════════════════════════════════════════════════
// ── หัวหน้าชุดตามชื่อชุด: จับคู่แบบไม่สนวงเล็บ/ช่องว่าง (เช่น "ฝ่ายผลิต A (สุดใจ)" = "ฝ่ายผลิต A") ──
const TEAM_ROLES_BASE = {
  // ฝ่ายวิศวกรรม: ไม่ไปยกแผนก ระบุชื่อสมาชิกเสมอ → ได้ LINE ตรงผ่านรายชื่อ ไม่ต้องมีหัวหน้า
  'ฝ่ายวิศวกรรม': [],
  'ฝ่ายติดตั้ง':  ['ผู้จัดการฝ่ายติดตั้ง'],
  'ฝ่ายบอยเลอร์': ['หัวหน้าบอยเลอร์'],
  'ฝ่ายผลิตA':    ['หัวหน้าผลิต A'],
  'ฝ่ายผลิตB':    ['หัวหน้าผลิต B'],
};
function teamRolesOf(teamName) {
  const norm = String(teamName || '').replace(/\(.*?\)/g, '').replace(/\s+/g, '');
  return TEAM_ROLES_BASE[norm] || [];
}
const TEAM_ROLES = new Proxy({}, { get: (_, k) => (typeof k === 'string' ? teamRolesOf(k) : undefined) });

const PORT = parseInt(process.env.PORT) || 3000;
function startServer(port) {
  const srv = app.listen(port, '0.0.0.0', () => {
    console.log(`TPE HR Bot v2 on port ${port}`);
    // เริ่ม background services หลัง server listen แล้ว
    setTimeout(() => initBackgroundServices(), 2000);
  });
  srv.on('error', err => {
    if (err.code === 'EADDRINUSE') { console.log(`Port ${port} busy, trying ${port+1}`); srv.close(() => startServer(port+1)); }
    else { console.error('Server error:', err); process.exit(1); }
  });
}

// ════════════════════════════════════════════════════════
// HR อัปโหลด Excel
// ════════════════════════════════════════════════════════

// ════════════════════════════════════════════════════════
// E-Slip LIFF Endpoints
// ════════════════════════════════════════════════════════
app.get('/eslip', (req, res) => res.sendFile(path.join(__dirname, 'eslip.html')));
app.get('/attendance-admin', (req, res) => res.sendFile(path.join(__dirname, 'attendance-admin.html')));

// พนักงาน: ข้อมูลตัวเอง
app.get('/eslip/employee', async (req, res) => {
  try {
    const { lineId } = req.query;
    if (!lineId) return res.status(400).json({ error: 'missing lineId' });
    const larkToken = await lark.getToken().catch(() => null);
let emp = null;
try { if (larkToken) emp = await lark.findByLineId(larkToken, lineId); } catch(e) {}
if (!emp) {
  const { google } = require('googleapis');
  const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
  const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Employees!A:AB' });
  const rows = r.data.values || [];
  const header = rows[0] || [];
  const col = name => header.findIndex(h => h.trim() === name.trim());
  const empRow = rows.slice(1).find(row => (row[col('Line ID')]||'').trim() === lineId);
  if (!empRow) return res.status(404).json({ error: 'not found' });
  const g = name => empRow[col(name)] || '';
  emp = { 'ชื่อ - นามสกุล': g('ชื่อ - นามสกุล'), 'ชุด': g('ชุด'), 'ตำแหน่ง': g('ตำแหน่ง'), 'ประเภท': g('ประเภท'), 'รหัสพนักงาน': g('รหัสพนักงาน') };
}
    const rawName = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || '';
    const rawType = (emp['ประเภท'] || 'รายเดือน').toString().trim();
    // ดึงตำแหน่งจากชื่อ เช่น "อรุณ ช่วยจวน (Graphic Designer & DBA)"
    const nameRaw = rawName.trim();
    const posMatch = nameRaw.match(/[（(]([^)）]+)[)）]/);
    const position = posMatch ? posMatch[1].trim() : (emp['ตำแหน่ง'] || '');
    const cleanName = payroll.normName(nameRaw.split('(')[0].split('（')[0]);

    res.json({
      name: cleanName,
      position: position,
      payType: rawType.includes('รายวัน') ? 'daily' : 'monthly',
      startDate: emp['วันที่เริ่มงาน'] || emp['เริ่มงาน'] || '',
      lineId,
    });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// เดือนที่มีข้อมูล + netPay
app.get('/eslip/months', async (req, res) => {
  try {
    const { lineId, payType } = req.query;
    if (!lineId) return res.status(400).json({ error: 'missing lineId' });
    const larkToken = await lark.getToken().catch(() => null);
let emp = null;
try { if (larkToken) emp = await lark.findByLineId(larkToken, lineId); } catch(e) {}
if (!emp) {
  const { google } = require('googleapis');
  const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
  const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Employees!A:AB' });
  const rows = r.data.values || [];
  const header = rows[0] || [];
  const col = name => header.findIndex(h => h.trim() === name.trim());
  const empRow = rows.slice(1).find(row => (row[col('Line ID')]||'').trim() === lineId);
  if (!empRow) return res.status(404).json({ error: 'not found' });
  const g = name => empRow[col(name)] || '';
  emp = { 'ชื่อ - นามสกุล': g('ชื่อ - นามสกุล'), 'ประเภท': g('ประเภท') };
}
    const rawName = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || '';
    const empName = payroll.normName(rawName.split('(')[0]);
    const pt = (payType || 'monthly');
    const allMonths = await payroll.getAvailableMonths();
    const thM = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
                 'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
    const parseKey = s => { const mi = thM.findIndex(n=>s.includes(n)); const yr = parseInt((s.match(/25[0-9]{2}/)||['0'])[0]); return yr*100+mi; };
    const months = allMonths
      .filter(m => m.payType === pt)
      .map(m => m.month)
      .filter(Boolean)
      .sort((a,b) => parseKey(b)-parseKey(a)); // ใหม่ก่อน
    // ดึง netPay แต่ละเดือน
    const result = await Promise.all(months.map(async m => {
      try {
        const d = await payroll.getEmployeePayroll(empName, m, pt);
        return { month: m, netPay: d?.netPay || null };
      } catch { return { month: m, netPay: null }; }
    }));
    res.json(result);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// HTML ของเอกสาร (สำหรับแสดงใน LIFF) — ไม่ใช้ puppeteer
app.get('/eslip/pdf', async (req, res) => {
  try {
    const { lineId, docType, month } = req.query;
    const larkToken = await lark.getToken().catch(() => null);
    let emp = null;
    try { if (larkToken) emp = await lark.findByLineId(larkToken, lineId); } catch(e) {}
    if (!emp) {
      const { google } = require('googleapis');
      const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
      const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
      const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Employees!A:AB' });
      const rows = r.data.values || [];
      const header = rows[0] || [];
      const col = name => header.findIndex(h => h.trim() === name.trim());
      const empRow = rows.slice(1).find(row => (row[col('Line ID')]||'').trim() === lineId);
      if (!empRow) return res.status(404).send('not found');
      const g = name => empRow[col(name)] || '';
      emp = { 'ชื่อ - นามสกุล': g('ชื่อ - นามสกุล'), 'ประเภท': g('ประเภท') };
    }
    const rawName = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || '';
    const empName = payroll.normName(rawName.split('(')[0]);
    const rawType = (emp['ประเภท'] || 'รายเดือน').toString().trim();
    const pt = rawType.includes('รายวัน') ? 'daily' : 'monthly';
    const empData = await payroll.getEmployeePayroll(empName, month, pt);
    if (!empData) return res.status(404).send('not found');
    const pdfBuf = docType === 'payslip'
      ? await payslip.createFromPayroll(empData)
      : await cert.createFromPayroll(empData);
    const docLabel = docType === 'payslip' ? 'สลิปเงินเดือน' : 'ใบรับรองเงินเดือน';
    const filename = docLabel + '_' + empName + '_' + month + '.pdf';
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="${encodeURIComponent(filename)}"`);
    res.send(pdfBuf);
  } catch(e) { res.status(500).send(e.message); }
});

// JPG image
app.get('/eslip/image', async (req, res) => {
  try {
    const { lineId, docType, month } = req.query;
    const larkToken = await lark.getToken();
    const emp = await lark.findByLineId(larkToken, lineId);
    if (!emp) return res.status(404).send('not found');
    const rawName = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || '';
    const empName = payroll.normName(rawName.split('(')[0]);
    const rawType = (emp['ประเภท'] || 'รายเดือน').toString().trim();
    const pt = rawType.includes('รายวัน') ? 'daily' : 'monthly';
    const empData = await payroll.getEmployeePayroll(empName, month, pt);
    if (!empData) return res.status(404).send('not found');
    // สร้าง HTML โดยตรงไม่ต้อง puppeteer 2 รอบ
    let html;
    if (docType === 'payslip') {
      html = payslip.buildPayslipHtml(empData);
    } else {
      html = cert.buildCertHtml(empData);
    }
    if (!html) return res.status(500).send('build html failed');
    const imgBuf = await payslip.htmlToImageBuffer(html);
    res.setHeader('Content-Type', 'image/jpeg');
    res.setHeader('Content-Disposition', 'attachment; filename="slip.jpg"');
    res.send(imgBuf);
  } catch(e) { console.error('[eslip/image] ERROR:', e.message); res.status(500).send(e.message); }
});

// temp image store สำหรับ Android LIFF download
const tempImages = {};
app.post('/eslip/temp-image', upload.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'no file' });
  const token = require('crypto').randomBytes(8).toString('hex');
  const buf = require('fs').readFileSync(req.file.path);
  require('fs').unlinkSync(req.file.path);
  tempImages[token] = { buffer: buf, filename: req.file.originalname, createdAt: Date.now() };
  // ลบหลัง 10 นาที
  setTimeout(() => delete tempImages[token], 10 * 60 * 1000);
  const RENDER_URL = process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com';
  res.json({ url: `${RENDER_URL}/eslip/temp-image/${token}` });
});
app.get('/eslip/temp-image/:token', (req, res) => {
  const entry = tempImages[req.params.token];
  if (!entry) return res.status(404).send('หมดอายุ กรุณากดบันทึกรูปใหม่');
  // ?download=1 → ส่งไฟล์โดยตรง
  if (req.query.download === '1') {
    res.setHeader('Content-Type', 'image/jpeg');
    res.setHeader('Content-Disposition', `attachment; filename="${encodeURIComponent(entry.filename)}"`);
    res.send(entry.buffer);
    return;
  }
  const RENDER_URL = process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com';
  const imgUrl  = `${RENDER_URL}/eslip/temp-image-raw/${req.params.token}`;
  const dlUrl   = `${RENDER_URL}/eslip/temp-image/${req.params.token}?download=1`;
  res.send(`<!DOCTYPE html><html><head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no">
    <title>บันทึกสลิป</title>
    <style>
      *{margin:0;padding:0;box-sizing:border-box}
      body{background:#111;font-family:'Sarabun',sans-serif;min-height:100vh}
      .bar{background:linear-gradient(135deg,#1B3E6F,#2a4f80);padding:16px;text-align:center;color:#fff;font-size:14px;font-weight:700}
      .tip{background:#1a2a1a;margin:12px;border-radius:12px;padding:12px 14px;font-size:12px;color:#86efac;line-height:1.6}
      .btn{display:block;background:#16A34A;color:#fff;font-size:16px;font-weight:700;padding:15px;text-align:center;border-radius:14px;margin:12px;text-decoration:none}
      .btn-sec{display:block;background:#1B3E6F;color:#fff;font-size:14px;font-weight:600;padding:13px;text-align:center;border-radius:14px;margin:8px 12px;text-decoration:none}
      img{width:100%;display:block;margin-top:8px}
    </style></head><body>
    <div class="bar">💰 ${entry.filename}</div>
    <div class="tip">📌 วิธีบันทึก<br>
      📱 <b>iOS:</b> กดปุ่มเขียว → เลือก "บันทึกในรูปภาพ"<br>
      🤖 <b>Android:</b> กดปุ่มเขียว หรือกดค้างที่รูป → "บันทึก"
    </div>
    <a class="btn" href="${dlUrl}">💾 บันทึกรูปลงเครื่อง</a>
    <img src="${imgUrl}" alt="สลิป">
  </body></html>`);
});

// override ด้วย raw endpoint
app.get('/eslip/temp-image-raw/:token', (req, res) => {
  const entry = tempImages[req.params.token];
  if (!entry) return res.status(404).send('หมดอายุ');
  res.setHeader('Content-Type', 'image/jpeg');
  res.setHeader('Content-Disposition', `inline; filename="${encodeURIComponent(entry.filename)}"`);
  res.send(entry.buffer);
});

// ── ดึงข้อมูลการลา (Lark ก่อน → fallback Sheets) ──────
async function getLeaveDates(larkToken, empName, empId) {
  try {
    // ลอง Lark ก่อน
    const larkResult = await getLeaveDatesFromLark(larkToken, empName, empId);
    if (Object.keys(larkResult).length > 0) return larkResult;
    // Lark ว่าง หรือ quota หมด → fallback Sheets
    console.log('[getLeaveDates] Lark ว่าง → fallback Sheets');
    return await getLeaveDatesFromSheets(empName);
  } catch(e) {
    console.log('[getLeaveDates] Lark error → fallback Sheets:', e.message);
    return await getLeaveDatesFromSheets(empName);
  }
}

async function getLeaveDatesFromSheets(empName) {
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    let allRecords = [];
    try {
      const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Leave!A:G' });
      allRecords = (r.data.values || []).slice(1);
    } catch(e) { return {}; }
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
    const empNorm = normN(empName);
    const myLeaves = allRecords.filter(row => {
      const rn = normN((row[1]||'').split('(')[0]);
      return rn===empNorm||rn.includes(empNorm)||empNorm.includes(rn)||(rn.length>=4&&empNorm.includes(rn.slice(0,4)));
    });
    const leaveMap = {};
    myLeaves.forEach(row => {
      const type = row[2] || 'ลา';
      const startStr = row[3] || '', endStr = row[4] || startStr;
      if (!startStr) return;
      const parseDate = s => { const [dd,mm,yyyy] = (s||'').split('/').map(Number); if(!dd||!mm||!yyyy) return null; return new Date(Date.UTC(yyyy,mm-1,dd)); };
      const startD = parseDate(startStr), endD = parseDate(endStr) || startD;
      if (!startD) return;
      for (let d=new Date(startD); d<=endD; d.setUTCDate(d.getUTCDate()+1)) {
        const dd=String(d.getUTCDate()).padStart(2,'0'), mm=String(d.getUTCMonth()+1).padStart(2,'0');
        leaveMap[`${dd}/${mm}/${d.getUTCFullYear()}`] = type;
      }
    });
    return leaveMap;
  } catch(e) { console.error('getLeaveDatesFromSheets:', e.message); return {}; }
}

// Lark fallback
async function getLeaveDatesFromLark(larkToken, empName, empId) {
  try {
    const axios = require('axios');
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
    const empNorm = normN(empName);
    // ใช้ตัวดึงกลาง (ครบทุกหน้า + เช็ค error + cache) แทนการวนดึงเองที่เคยตัดที่ 500 แถว
    const allRecords = await fetchAllLarkLeaveRecords(larkToken);
    const myLeaves = matchLeaveRecordsForEmp(allRecords, empName);
    const leaveMap = {};
    myLeaves.forEach(item => {
      const f = item.fields;
      const type = f['ประเภทการลา'] || 'ลา';
      const start = f['ลาตั้งเเต่วันที่'], end = f['จนถึงวันที่'];
      if (!start) return;
      const toTD = ts => { const d=new Date(ts+7*3600000); return new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),d.getUTCDate())); };
      const startD = toTD(start), endD = end ? toTD(end) : new Date(startD);
      for (let d=new Date(startD); d<=endD; d.setUTCDate(d.getUTCDate()+1)) {
        const dd=String(d.getUTCDate()).padStart(2,'0'), mm=String(d.getUTCMonth()+1).padStart(2,'0');
        leaveMap[`${dd}/${mm}/${d.getUTCFullYear()}`] = type;
      }
    });
    return leaveMap;
  } catch(e) { console.error('getLeaveDatesFromLark:', e.message); return {}; }
}

// ── ระบบ "วันลาคงเหลือ" (ใช้ไปแล้ว/คงเหลือ): ดึงจาก Lark โดยตรงก่อนเสมอ ──
//    เพราะถ้าลบใบลาใน Lark แล้ว Sheet ไม่ได้ลบตาม (ไม่มี delete-webhook) ทำให้ยอดใน Sheet ค้างผิด
//    fallback ไป Sheet เฉพาะตอน Lark ดึงไม่ได้จริง (เน็ตเวิร์ก/โควต้าหมด) ไม่ใช่ตอนผลลัพธ์เป็น 0 ──
async function fetchAllLarkLeaveRecords(larkToken) {
  const axios = require('axios');
  const now = Date.now();
  if (LARK_LEAVE_ALL_CACHE && (now - LARK_LEAVE_CACHE_TS) < LARK_LEAVE_TTL) {
    return LARK_LEAVE_ALL_CACHE;
  }
  let allRecords = [];
  let reportedTotal = 0;
  // อ่านทุกตารางใบลาที่ตั้งไว้ (เช่น 2026 + 2027) แล้วรวมกัน — ตัวกรองรอบวันที่จะเลือกใบลาของรอบปัจจุบันเอง
  // สำคัญ: Lark API ตอบ HTTP 200 ได้แม้ตอน error จริง โดยใส่ error ไว้ใน body.code ต้องเช็ค code ให้ชัด
  for (const tableId of LARK_LEAVE_TABLES) {
    let pageToken = '';
    let tableTotal = null;
    let tableRecords = [];
    for (let i = 0; i < 50; i++) {
      const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/T1RhbpctWafjxGsoVVtlSJaGgJf/tables/${tableId}/records?page_size=100` + (pageToken ? '&page_token=' + pageToken : '');
      const r = await axios.get(url, { headers: { Authorization: 'Bearer ' + larkToken } });
      if (r.data?.code !== 0) {
        throw new Error(`Lark API error (${tableId}) code=${r.data?.code} msg=${r.data?.msg || 'unknown'}`);
      }
      const data = r.data?.data;
      if (tableTotal === null && typeof data?.total === 'number') tableTotal = data.total;
      tableRecords = tableRecords.concat(data?.items || []);
      if (!data?.has_more) break;
      pageToken = data.page_token || '';
    }
    if (tableTotal !== null && tableRecords.length < tableTotal) {
      throw new Error(`ดึง Lark leave records ไม่ครบ (${tableId}): ได้ ${tableRecords.length}/${tableTotal} รายการ`);
    }
    allRecords = allRecords.concat(tableRecords);
    reportedTotal += (tableTotal || 0);
  }
  LARK_LEAVE_ALL_CACHE = allRecords;
  LARK_LEAVE_CACHE_TS = now;
  LARK_LEAVE_LAST_TOTAL = reportedTotal;
  return allRecords;
}

function emptyUsedBuckets() {
  return { ลากิจ: 0, ลาป่วย: 0, พักร้อน: 0, วันเกิด: 0, ลาคลอด: 0 };
}
function bucketLeaveType(type) {
  type = type || '';
  if (type.includes('ลากิจ')) return 'ลากิจ';
  if (type.includes('ลาป่วย')) return 'ลาป่วย';
  if (type.includes('พักร้อน')) return 'พักร้อน';
  if (type.includes('คลอด')) return 'ลาคลอด';
  if (type.includes('เกิด')) return 'วันเกิด';
  return null;
}
// ตารางใบลา: ตั้ง env LARK_LEAVE_TABLE_ID ได้หลายตารางคั่นด้วยจุลภาค เช่น tblAAA,tblBBB (2026,2027)
var LARK_LEAVE_TABLES = (process.env.LARK_LEAVE_TABLE_ID || 'tbl0fDzMNrGBOVwu').split(',').map(x => x.trim()).filter(Boolean);
var LARK_LEAVE_TABLE = LARK_LEAVE_TABLES[0];

function inLeaveYearWindow(d) {
  const now = new Date();
  // รอบลา 26 ธ.ค. – 25 ธ.ค. ; ตั้งแต่ 26 ธ.ค. ถือเป็นรอบของปีถัดไป
  const endYear = (now.getMonth() === 11 && now.getDate() >= 26) ? now.getFullYear() + 1 : now.getFullYear();
  const cutoffStart = new Date(endYear - 1, 11, 26);
  const cutoffEnd = new Date(endYear, 11, 25, 23, 59, 59);
  return d >= cutoffStart && d <= cutoffEnd;
}

function thaiDateFromLarkField(ts) {
  if (!ts) return null;
  if (typeof ts === 'string' && ts.includes('/')) {
    const [dd, mm, yyyy] = ts.split('/').map(Number);
    if (!dd || !mm || !yyyy) return null;
    return new Date(Date.UTC(yyyy, mm-1, dd));
  }
  const num = parseInt(ts); if (isNaN(num)) return null;
  const d = new Date(num + 7*3600000);
  return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
}
function formatThaiDate(d) {
  if (!d) return '';
  return `${String(d.getUTCDate()).padStart(2,'0')}/${String(d.getUTCMonth()+1).padStart(2,'0')}/${d.getUTCFullYear()}`;
}
// แปลงค่าตัวเลขจากฟิลด์ Lark (รองรับ number / string / formula-lookup ที่มาเป็น array หรือ object)
function larkNum(v) {
  if (v == null) return 0;
  if (typeof v === 'number') return v;
  if (Array.isArray(v)) return larkNum(v[0]);
  if (typeof v === 'object') return larkNum(v.value ?? v.text);
  const n = parseFloat(String(v).replace(/,/g, ''));
  return isNaN(n) ? 0 : n;
}
const getRawLarkField = v => {
  if (v == null) return '';
  if (Array.isArray(v)) return v.map(x => typeof x === 'object' ? (x.text||x.value||'') : x).join(', ');
  if (typeof v === 'object') return v.text || v.value || '';
  return String(v);
};

// จับคู่ใบลาใน Lark กับพนักงาน: เอาชื่อตรงเป๊ะ (ตัดวงเล็บตำแหน่ง/ช่องว่างออก) ก่อนเสมอ
// ถ้าไม่เจอตรงเลยสักแถว ค่อย fallback แบบ fuzzy (ชื่อว่างไม่เคยถูกจับคู่กับใคร)
function normLeaveName(s) { return (s||'').toString().split('(')[0].replace(/\s+/g,'').toLowerCase(); }
function larkRecordName(item) { return getRawLarkField(item.fields['ชื่อ-นามสกุล'] || item.fields['ชื่อ - นามสกุล']); }
function matchLeaveRecordsForEmp(allRecords, empName, mode) {
  const empNorm = normLeaveName(empName);
  if (!empNorm) return [];
  // ตรงเป๊ะเท่านั้น — เคยมี fuzzy สำรอง แต่ทำให้ชื่อที่มีคำของอีกคนอยู่ข้างใน (เช่น สุวรรณานนท์ ⊃ วรรณา) ดึงใบลาของคนอื่นมา
  return allRecords.filter(item => normLeaveName(larkRecordName(item)) === empNorm);
}

// วันลาที่ใช้ไปแล้ว + รายการใบลา (ปีลาปัจจุบัน) — ดึงตรงจาก Lark เท่านั้น; throw ถ้าดึงไม่ได้ ให้ caller จัดการ
async function getLeaveUsageFromLark(larkToken, empName) {
  const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
  const empNorm = normN(empName);
  const allRecords = await fetchAllLarkLeaveRecords(larkToken);
  const myLeaves = matchLeaveRecordsForEmp(allRecords, empName);
  const used = emptyUsedBuckets();
  const records = [];
  myLeaves.forEach(item => {
    const f = item.fields;
    const type = getRawLarkField(f['ประเภทการลา']);
    const days = parseFloat(getRawLarkField(f['ลาทั้งสิ้น'])) || 0;
    const startD = thaiDateFromLarkField(f['ลาตั้งเเต่วันที่'] || f['ลาตั้งแต่วันที่']);
    if (!startD || !inLeaveYearWindow(startD)) return;
    const endD = thaiDateFromLarkField(f['จนถึงวันที่']) || startD;
    const bucket = bucketLeaveType(type);
    if (bucket) used[bucket] += days;
    records.push({ type, start: formatThaiDate(startD), end: formatThaiDate(endD), days });
  });
  return { used, records };
}

// วันลาที่ใช้ไปแล้ว — ดึงจาก Lark โดยตรงเท่านั้น ไม่พึ่ง Sheet อีกต่อไป (เลิกเชื่อมกับ Sheet ตามที่สั่ง)
// ถ้า Lark ดึงไม่ได้ (error/โควต้าหมด) จะ throw ออกไปให้ caller จัดการ (เช่น แจ้งผู้ใช้ว่าระบบไม่พร้อมใช้งานชั่วคราว)
async function getLeaveUsageForEmployee(larkToken, empName) {
  const { used, records } = await getLeaveUsageFromLark(larkToken, empName);
  return { used, records, source: 'lark' };
}

// Debug: ดู Leave table fields
app.get('/eslip/debug-leave', async (req, res) => {
  try {
    const larkToken = await lark.getToken();
    const r = await require('axios').get(
      `https://open.larksuite.com/open-apis/bitable/v1/apps/T1RhbpctWafjxGsoVVtlSJaGgJf/tables/${LARK_LEAVE_TABLE}/records?page_size=5`,
      { headers: { 'Authorization': `Bearer ${larkToken}` } }
    );
    const items = r.data?.data?.items || [];
    if (!items.length) return res.json({ error: 'no records', raw: r.data });
    res.json({
      keys: Object.keys(items[0].fields),
      sample: items[0].fields,
      total: r.data?.data?.total
    });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Debug: ดูว่าโค้ดจับ leave record ของพนักงานคนนี้จาก Lark ได้อะไรบ้าง (เทียบกับที่เห็นจริงใน Lark)
app.get('/admin/debug-lark-leave', async (req, res) => {
  const { password, name } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  if (!name) return res.status(400).json({ error: 'missing name' });
  try {
    const larkToken = await lark.getToken();
    LARK_LEAVE_ALL_CACHE = null; // บังคับดึงใหม่ ไม่เอา cache
    const allRecords = await fetchAllLarkLeaveRecords(larkToken);
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
    const empNorm = normN(name);
    const matched = allRecords.filter(item => {
      const n = normN(getRawLarkField(item.fields['ชื่อ-นามสกุล'] || item.fields['ชื่อ - นามสกุล']).split('(')[0]);
      if (!n) return false;
      return n===empNorm||n.includes(empNorm)||empNorm.includes(n)||(n.length>=4&&empNorm.includes(n.slice(0,4)));
    });
    const detail = matched.map(item => {
      const f = item.fields;
      const type = getRawLarkField(f['ประเภทการลา']);
      const days = parseFloat(getRawLarkField(f['ลาทั้งสิ้น'])) || 0;
      const startD = thaiDateFromLarkField(f['ลาตั้งเเต่วันที่'] || f['ลาตั้งแต่วันที่']);
      const endD = thaiDateFromLarkField(f['จนถึงวันที่']) || startD;
      return {
        record_id: item.record_id,
        nameRaw: getRawLarkField(f['ชื่อ-นามสกุล'] || f['ชื่อ - นามสกุล']),
        type, days,
        startRaw: f['ลาตั้งเเต่วันที่'] || f['ลาตั้งแต่วันที่'],
        start: formatThaiDate(startD),
        end: formatThaiDate(endD),
        bucket: bucketLeaveType(type),
        inCutoffWindow: startD ? inLeaveYearWindow(startD) : false,
      };
    });
    res.json({
      searchName: name,
      totalFetchedFromLark: allRecords.length,
      matchedCount: matched.length,
      detail,
    });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Audit: ตรวจวันลาของทุกคน เทียบสิทธิ์ใน Sheet Employees กับใบลาใน Lark + ชี้จุดที่ชื่อไม่ตรง/จับคู่กำกวม
app.get('/admin/leave-audit', async (req, res) => {
  const { password } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const larkToken = await lark.getToken();
    LARK_LEAVE_ALL_CACHE = null;
    const allRecords = await fetchAllLarkLeaveRecords(larkToken);
    const emps = await lark.getAllEmployees(larkToken);
    const keys = { ลากิจ:'ลากิจ', ลาป่วย:'ลาป่วย', พักร้อน:'พักร้อน', วันเกิด:'ลาวันเกิด', ลาคลอด:'ลาคลอด' };
    const empNorms = new Set();
    const rows = emps.filter(e => getRawLarkField(e['ชื่อ - นามสกุล']).trim()).map(e => {
      const empName = getRawLarkField(e['ชื่อ - นามสกุล']).split('(')[0].trim();
      empNorms.add(normLeaveName(empName));
      const mine = matchLeaveRecordsForEmp(allRecords, empName);
      const fromRecords = emptyUsedBuckets();
      mine.forEach(item => {
        const f = item.fields;
        const startD = thaiDateFromLarkField(f['ลาตั้งเเต่วันที่'] || f['ลาตั้งแต่วันที่']);
        if (!startD || !inLeaveYearWindow(startD)) return;
        const b = bucketLeaveType(getRawLarkField(f['ประเภทการลา']));
        if (b) fromRecords[b] += parseFloat(getRawLarkField(f['ลาทั้งสิ้น'])) || 0;
      });
      const larkRemaining = {}, larkRights = {}, diffUsed = {};
      Object.keys(keys).forEach(k => {
        larkRights[k] = larkNum(e['สิทธิ์' + keys[k]]);
        larkRemaining[k] = larkNum(e['คงเหลือ' + keys[k]]);
        const usedByLark = larkRights[k] - larkRemaining[k];
        if (Math.abs(usedByLark - fromRecords[k]) > 0.001) diffUsed[k] = { larkUsed: usedByLark, fromRecords: fromRecords[k] };
      });
      return { name: empName, recordsMatched: mine.length, larkRights, larkRemaining, usedFromRecords: fromRecords, mismatch: diffUsed };
    });
    const unmatched = {}; let blank = 0;
    allRecords.forEach(item => {
      const raw = larkRecordName(item);
      const n = normLeaveName(raw);
      if (!n) { blank++; return; }
      if (!empNorms.has(n)) { const k = raw.trim(); unmatched[k] = (unmatched[k]||0) + 1; }
    });
    res.json({ larkTotal: allRecords.length, blankNameRecords: blank, larkNamesNotMatchingAnyEmployeeExactly: unmatched, employeesWithMismatch: rows.filter(r => Object.keys(r.mismatch).length).map(r => ({ name: r.name, mismatch: r.mismatch })), employees: rows });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Debug: สรุปรายชื่อทั้งหมดใน Leave table ของ Lark (จำนวนแถวต่อชื่อ) + ตัวอย่างแถวที่ชื่อว่าง
app.get('/admin/debug-lark-names', async (req, res) => {
  const { password } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const larkToken = await lark.getToken();
    LARK_LEAVE_ALL_CACHE = null;
    const allRecords = await fetchAllLarkLeaveRecords(larkToken);
    const counts = {};
    const blanks = [];
    allRecords.forEach(item => {
      const raw = item.fields['ชื่อ-นามสกุล'];
      const n = getRawLarkField(raw || item.fields['ชื่อ - นามสกุล']).split('(')[0].trim();
      if (!n) { if (blanks.length < 5) blanks.push({ record_id: item.record_id, fields: item.fields }); counts['(ว่าง)'] = (counts['(ว่าง)']||0) + 1; }
      else counts[n] = (counts[n]||0) + 1;
    });
    res.json({ total: allRecords.length, distinctNames: Object.keys(counts).length, counts, blankSamples: blanks });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Debug: ดู raw Lark fields
app.get('/eslip/debug-emp', async (req, res) => {
  try {
    const { lineId } = req.query;
    const larkToken = await lark.getToken();
    const emp = await lark.findByLineId(larkToken, lineId);
    if (!emp) return res.json({ error: 'not found' });
    // ส่ง keys ทั้งหมดกลับมา
    res.json({ keys: Object.keys(emp), values: emp });
  } catch(e) { res.json({ error: e.message }); }
});

// E-Slip error log endpoint
app.post('/eslip/log', express.json(), (req, res) => {
  const { step, message, ua, time, lineId } = req.body;
  const device = /iPhone|iPad|iPod/.test(ua) ? 'iOS' : /Android/.test(ua) ? 'Android' : 'Desktop';
  console.log(`[ESLIP-LOG] ${device} | ${step} | ${message} | lineId:${lineId} | ${time}`);
  res.json({ ok: true });
});

// JSON data สำหรับ renderDocCard (ไม่ต้อง puppeteer)
app.get('/eslip/data', async (req, res) => {
  try {
    const { lineId, docType, month } = req.query;
    const larkToken = await lark.getToken();
    const emp = await lark.findByLineId(larkToken, lineId);
    if (!emp) return res.status(404).json({ error: 'not found' });
    const rawName = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || '';
    const empName = payroll.normName(rawName.split('(')[0]);
    const rawType = (emp['ประเภท'] || 'รายเดือน').toString().trim();
    const pt = rawType.includes('รายวัน') ? 'daily' : 'monthly';
    const d = await payroll.getEmployeePayroll(empName, month, pt);
    if (!d) return res.status(404).json({ error: 'payroll not found' });
    res.json(d);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PDF download


async function initBackgroundServices() {
  await loadPendingFromSheet().catch(() => {});
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheetsClient = google.sheets({ version: 'v4', auth: await auth.getClient() });
    // แจ้งเตือน HR ทาง LINE เมื่อระบบ scan/backfill มีปัญหา — จะได้รู้ทันทีแทนที่จะมาเจอเองทีหลัง
    // แจ้งเตือนเทคนิคไปหา Dev (อรุณ) โดยตรง แทน HR เพราะเป็นเรื่องที่ต้องแก้โค้ด/infra ไม่ใช่งาน HR
    const notifyAdmin = (msg) => push(DEV_USER_ID, msg).catch(() => {});
    try { telegramBot.startPolling(sheetsClient, process.env.LOG_SHEET_ID, notifyAdmin); }
    catch(e) { console.error('Telegram polling error:', e.message); }
    try { gramJS.startGramJS(sheetsClient, process.env.LOG_SHEET_ID, notifyAdmin); }
    catch(e) { console.error('GramJS error:', e.message); }
  } catch(e) {
    console.error('initBackgroundServices error:', e.message);
  }
}

// ── Job Queue: ดึงงานวันนี้ของช่าง ──────────────────────
app.get('/eslip/jobs-today', async (req, res) => {
  try {
    const { lineId } = req.query;
    if (!lineId) return res.status(400).json({ error: 'missing lineId' });
    const larkToken = await lark.getToken();
    const emp = await lark.findByLineId(larkToken, lineId);
    if (!emp) return res.status(404).json({ error: 'not found' });
    const team = (emp['ชุด'] || '').toString().trim();
    if (!team) return res.json({ team: '', jobs: [] });
    const rawName = emp['ชื่อ - นามสกุล'] || emp['ชื่อ-นามสกุล'] || '';
    const empName = rawName.split('(')[0].trim();
    const jobs = await lark.getJobsToday(larkToken, team, empName);
    res.json({ team, jobs });
  } catch(e) {
    console.error('/eslip/jobs-today error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── Dashboard API ──────────────────────────────────────
app.get('/api/dashboard', async (req, res) => {
  try {
    const larkToken = await lark.getToken();

    // ดึง Assignments
    let assignments = [], pageToken = '';
    for (let i = 0; i < 10; i++) {
      const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/${process.env.LARK_JOB_BASE_ID}/tables/${process.env.LARK_ASSIGN_TABLE_ID}/records?page_size=100${pageToken ? '&page_token=' + pageToken : ''}`;
      const r = await axios.get(url, { headers: { Authorization: `Bearer ${larkToken}` } });
      const data = r.data?.data;
      assignments = assignments.concat(data?.items || []);
      if (!data?.has_more) break;
      pageToken = data.page_token || '';
    }

    // ดึง JOB2026
    let jobs = [], jobPageToken = '';
    for (let i = 0; i < 10; i++) {
      const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/${process.env.LARK_JOB_BASE_ID}/tables/tblyHWAlWKVwKOz9/records?page_size=100${jobPageToken ? '&page_token=' + jobPageToken : ''}`;
      const r = await axios.get(url, { headers: { Authorization: `Bearer ${larkToken}` } });
      const data = r.data?.data;
      jobs = jobs.concat(data?.items || []);
      if (!data?.has_more) break;
      jobPageToken = data.page_token || '';
    }

    // สร้าง job map
    const jobMap = {};
    jobs.forEach(j => { jobMap[j.record_id] = j.fields; });

    // ดึงพนักงานจาก HR Base เพื่อ map ชุด → สมาชิกทั้งหมด
    const empsForDash = await lark.getAllEmployees(larkToken).catch(() => []);
    // สร้าง map: ชื่อชุด → ['ชื่อพนักงาน1', 'ชื่อพนักงาน2', ...]
    const teamMemberMap = {};
    empsForDash.forEach(e => {
      const teamRaw = (e['ชุด'] || '').toString().trim();
      if (!teamRaw) return;
      const empName = (e['ชื่อ - นามสกุล'] || '').split('(')[0].trim();
      if (!empName) return;
      teamRaw.split(',').map(t => t.trim()).filter(Boolean).forEach(t => {
        if (!teamMemberMap[t]) teamMemberMap[t] = [];
        teamMemberMap[t].push(empName);
      });
    });

    // แปลง assignments
    const result = assignments.map(a => {
      const f = a.fields;
      const jobId = Array.isArray(f['JOB']) ? f['JOB'][0]?.record_id : null;
      const jobFields = jobId ? jobMap[jobId] : null;

      // ชุดที่ระบุใน assignment
      const teams = Array.isArray(f['ชุด'])
        ? f['ชุด'].map(t => typeof t === 'object' ? (t.text||t.value||'') : t.toString()).filter(Boolean)
        : (f['ชุด'] ? [f['ชุด'].toString()] : []);

      // สมาชิกที่ระบุชื่อมาโดยตรง
      const namedMembers = Array.isArray(f['สมาชิก'])
        ? f['สมาชิก'].map(m => typeof m === 'object' ? (m.text||m.value||'') : m.toString()).filter(Boolean)
        : (f['สมาชิก'] ? [f['สมาชิก'].toString()] : []);

      // Logic:
      // - ถ้า namedMembers มีชื่อ → ชุดที่มีคนนั้นอยู่ = แสดงเฉพาะคนนั้น
      //                              ชุดที่ไม่มีคนนั้นเลย = ทั้งชุด
      // - ถ้า namedMembers ว่าง → ทุกชุด ทั้งชุด
      const teamBreakdown = teams.map(team => {
        const teamMembers = teamMemberMap[team] || [];
        if (namedMembers.length === 0) {
          // ไม่ระบุชื่อใดเลย → ทั้งชุด
          return { team, members: teamMembers, allTeam: true };
        }
        // มีชื่อระบุ → หาว่าชื่อที่ระบุมีใครอยู่ในชุดนี้
        const matchedInTeam = namedMembers.filter(m =>
          teamMembers.some(tm => tm.includes(m) || m.includes(tm))
        );
        if (matchedInTeam.length > 0) {
          // มีคนในชุดนี้ถูกระบุ → แสดงเฉพาะคนนั้น
          return { team, members: matchedInTeam, allTeam: false };
        } else {
          // ไม่มีชื่อที่ระบุอยู่ในชุดนี้เลย → ทั้งชุด
          return { team, members: teamMembers, allTeam: true };
        }
      });

      // รวมเป็น flat list
      const allMembers = [];
      teamBreakdown.forEach(tb => {
        tb.members.forEach(m => { if (!allMembers.includes(m)) allMembers.push(m); });
      });

      return {
        id: a.record_id,
        team: teams.join('||'),
        members: allMembers.join(', '),
        membersNamed: namedMembers.join(', '),
        membersAllTeam: namedMembers.length === 0,
        teamBreakdown, // [{ team, members[], allTeam }]
        jobNo: jobFields?.['JOB'] || f['JOB'] || '—',
        jobName: jobFields?.['งาน'] || f['รายละเอียดงาน'] || '—',
        company: asText(f['บริษัท']) || asText(jobFields?.['บริษัท']) || '—',
        province: f['จังหวัด'] || '—',
        startDate: f['วันที่เริ่ม'] || null,
        endDate: f['วันสิ้นสุด'] || null,
        status: f['สถานะ'] || 'วางแผน',
        car: f['รถที่ใช้ออกหน้างาน'] || '—',
        detail: f['รายละเอียดงาน'] || '—',
        note: f['หมายเหตุ'] || '',
      };
    });

    res.json({ ok: true, assignments: result, total: result.length });
  } catch(e) {
    console.error('/api/dashboard error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

app.get('/eslip/debug-jobs', async (req, res) => {
  try {
    const larkToken = await lark.getToken();
    const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/${process.env.LARK_JOB_BASE_ID}/tables/${process.env.LARK_ASSIGN_TABLE_ID}/records?page_size=3`;
    const r = await axios.get(url, { headers: { Authorization: `Bearer ${larkToken}` } });
    res.json(r.data);
  } catch(e) {
    res.json({ error: e.message, status: e.response?.status, data: e.response?.data });
  }
});

// ── แจ้งเตือน Assignment ใหม่ ──────────────────────────
app.post('/notify-assignment', async (req, res) => {
  res.json({ ok: true });
  try {
    const rawId = req.body.recordId || '';
    const recordId = rawId.replace(/[\[\]]/g, '').trim();
    if (!recordId) { console.error('[notify] missing recordId'); return; }

    const larkToken = await lark.getToken();

    // ดึงข้อมูล Assignment จาก Lark
    const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/${process.env.LARK_JOB_BASE_ID}/tables/${process.env.LARK_ASSIGN_TABLE_ID}/records/${recordId}`;
    const r = await axios.get(url, { headers: { Authorization: `Bearer ${larkToken}` } });
    const f = r.data?.data?.record?.fields || {};
    console.log('[notify] recordId:', recordId);
    console.log('[notify] fields:', JSON.stringify(f));

    // ── รองรับ multi-select ชุด → ดึงทุกทีม ──
    const rawTeams = Array.isArray(f['ชุด'])
      ? f['ชุด'].map(t => typeof t === 'object' ? (t?.text || t?.value || '') : t.toString()).filter(Boolean)
      : (f['ชุด'] ? [f['ชุด'].toString()] : []);
    const team = rawTeams.join(', ') || '—';
    console.log('[notify] teams resolved:', rawTeams);

    const empsAll = await lark.getAllEmployees(larkToken);
    const teamMemberMap2 = {};
    const nameToLineId   = {};
    empsAll.forEach(e => {
      const rawN = (e['ชื่อ - นามสกุล'] || '').split('(')[0].trim();
      const lid  = (e['Line ID'] || e['LineID'] || '').toString().trim();
      if (rawN) nameToLineId[rawN] = lid;
      const t = (e['ชุด'] || '').toString().trim();
      if (!t || !rawN) return;
      t.split(',').map(x => x.trim()).filter(Boolean).forEach(x => {
        if (!teamMemberMap2[x]) teamMemberMap2[x] = [];
        teamMemberMap2[x].push(rawN);
      });
    });

    const namedRaw = Array.isArray(f['สมาชิก'])
      ? f['สมาชิก'].map(m => typeof m === 'object' ? (m.text||m.value||'') : m.toString()).filter(Boolean)
      : (f['สมาชิก'] ? [f['สมาชิก'].toString()] : []);

    let membersLabel;
    let directLineIds = [];

    if (namedRaw.length === 0) {
      membersLabel = 'ยกชุด';
    } else {
      const allTeamMembers = rawTeams.flatMap(t => teamMemberMap2[t] || []);
      const matched = namedRaw.filter(m =>
        allTeamMembers.some(tm => tm.includes(m) || m.includes(tm))
      );
      if (matched.length > 0) {
        // ชุดที่ไม่มีใครถูกระบุชื่อ = ไปทั้งชุด (เช่น วิศวกรรมระบุชื่อ + ฝ่ายผลิตไปหมด)
        const uncovered = rawTeams.filter(t => !(teamMemberMap2[t] || []).some(tm => matched.some(m => tm.includes(m) || m.includes(tm))));
        membersLabel = matched.join(', ') + uncovered.map(t => ', ' + t.replace(/\s*\(.*?\)/g, '') + ' (ยกชุด)').join('');
      } else membersLabel = 'ยกชุด';
      matched.forEach(m => {
        const lid = nameToLineId[m] ||
          Object.entries(nameToLineId).find(([n]) => n.includes(m) || m.includes(n))?.[1];
        if (lid && !directLineIds.includes(lid)) directLineIds.push(lid);
      });
    }
    console.log('[notify] membersLabel:', membersLabel);
    console.log('[notify] directLineIds:', directLineIds);

    const jobNo       = asText(f['JOB']) || '—';
    const RENDER_URL  = process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com';
    const DASHBOARD_URL = `${RENDER_URL}/dashboard`;
    const CALENDAR_URL  = `${RENDER_URL}/calendar`;
    const company   = asText(f['บริษัท']) || '—';
    const province  = asText(f['จังหวัด']) || '—';
    const detail    = asText(f['รายละเอียดงาน']) || '—';
    const car       = asText(f['รถที่ใช้ออกหน้างาน']) || '—';
    const fmtDate   = ts => { if (!ts) return '—'; const d = new Date(ts + 7 * 3600000); return `${d.getUTCDate()}/${d.getUTCMonth()+1}/${d.getUTCFullYear()+543}`; };
    const startDate = fmtDate(f['วันที่เริ่ม']);
    const endDate   = fmtDate(f['วันสิ้นสุด']);

    // ดึงพนักงานจาก HR Base
    const emps = await lark.getAllEmployees(larkToken);

    const ALWAYS_NOTIFY = [
      'ผู้บริหาร',
      'เจ้าหน้าที่ฝ่ายขาย',
      'ผู้จัดการฝ่ายผลิต',
      'เจ้าหน้าที่ทรัพยากรมนุษย์',
    ];


    const rolesForThisTeam = [
      ...ALWAYS_NOTIFY,
      ...rawTeams.flatMap(t => TEAM_ROLES[t] || []),
    ];

    // normPos: กัน exact-match พังเพราะเว้นวรรคเกิน/ซ้ำ (root cause ของบั๊กที่เจอมาแล้วหลายรอบ)
    const normPos = s => (s || '').toString().trim().replace(/\s+/g, ' ');
    const rolesNorm = rolesForThisTeam.map(normPos);

    const matchedByPosition = emps.filter(e => rolesNorm.includes(normPos(e['ตำแหน่ง'])));
    const targets = matchedByPosition.filter(e => {
      const lid = (e['Line ID'] || e['LineID'] || '').toString().trim();
      return !!lid;
    });

    // ── Diagnostic: ชี้ชัดใน log ว่าทำไมคนที่ควรได้รับถึงไม่ได้รับ (ตำแหน่งไม่เจอ vs เจอแต่ไม่มี Line ID) ──
    rawTeams.forEach(t => {
      (TEAM_ROLES[t] || []).forEach(role => {
        const person = emps.find(e => normPos(e['ตำแหน่ง']) === normPos(role));
        if (!person) {
          console.warn(`[notify] ⚠️ ไม่พบพนักงานตำแหน่ง "${role}" (ทีม ${t}) ใน Lark HR Base เลย — เช็คว่าฟิลด์ "ตำแหน่ง" สะกดตรงกับใน TEAM_ROLES ไหม`);
        } else {
          const lid = (person['Line ID'] || person['LineID'] || '').toString().trim();
          if (!lid) console.warn(`[notify] ⚠️ พบ "${role}" คือ ${person['ชื่อ - นามสกุล'] || '(ไม่มีชื่อ)'} แต่ไม่มี Line ID ผูกไว้ในตาราง HR — จะไม่ได้รับ LINE`);
        }
      });
    });

    console.log('[notify] TEAM_ROLES match:', rawTeams.map(t => TEAM_ROLES[t]));
    console.log('[notify] targets positions:', targets.map(e => e['ตำแหน่ง']));

    const now = new Date().toLocaleString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' });

    const msg = {
      type: 'flex',
      altText: `📋 งานใหม่ ${jobNo} → ${team}`,
      contents: {
        type: 'bubble',
        header: {
          type: 'box', layout: 'vertical',
          backgroundColor: '#1E3A5F', paddingAll: '16px',
          contents: [
            { type: 'text', text: '📋 มอบหมายงานใหม่', color: '#ffffff', weight: 'bold', size: 'md' },
            { type: 'text', text: team, color: '#C9A227', size: 'sm', margin: 'xs', weight: 'bold' },
          ]
        },
        body: {
          type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
          contents: [
            { type: 'box', layout: 'horizontal', contents: [
              { type: 'text', text: 'JOB',        size: 'sm', color: '#888888', flex: 3 },
              { type: 'text', text: jobNo,         size: 'sm', weight: 'bold', flex: 5, color: '#1E3A5F' }
            ]},
            { type: 'box', layout: 'horizontal', contents: [
              { type: 'text', text: 'รายชื่อ',    size: 'sm', color: '#888888', flex: 3 },
              { type: 'text', text: membersLabel,  size: 'sm', flex: 5, wrap: true,
              color: membersLabel === 'ยกชุด' ? '#C9A227' : '#111827' }
            ]},
            { type: 'box', layout: 'horizontal', contents: [
              { type: 'text', text: 'บริษัท',     size: 'sm', color: '#888888', flex: 3 },
              { type: 'text', text: company,       size: 'sm', flex: 5, wrap: true }
            ]},
            { type: 'box', layout: 'horizontal', contents: [
              { type: 'text', text: 'จังหวัด',    size: 'sm', color: '#888888', flex: 3 },
              { type: 'text', text: province,      size: 'sm', flex: 5 }
            ]},
            { type: 'box', layout: 'horizontal', contents: [
              { type: 'text', text: 'รายละเอียด', size: 'sm', color: '#888888', flex: 3 },
              { type: 'text', text: detail,        size: 'sm', flex: 5, wrap: true }
            ]},
            { type: 'box', layout: 'horizontal', contents: [
              { type: 'text', text: 'ช่วงงาน',    size: 'sm', color: '#888888', flex: 3 },
              { type: 'text', text: `${startDate} – ${endDate}`, size: 'sm', flex: 5 }
            ]},
            { type: 'box', layout: 'horizontal', contents: [
              { type: 'text', text: 'รถ',          size: 'sm', color: '#888888', flex: 3 },
              { type: 'text', text: car,            size: 'sm', flex: 5 }
            ]},
          ]
        },
        footer: {
          type: 'box', layout: 'vertical', paddingAll: '10px', spacing: 'sm',
          contents: [
            {
              type: 'button', style: 'primary', color: '#1A3358', height: 'sm',
              action: {
                type: 'uri', label: '📅 ดูปฏิทินชุด',
                uri: RENDER_URL + '/calendar?team=' + encodeURIComponent(rawTeams[0] || team) + '&month=' + new Date().getFullYear() + '-' + String(new Date().getMonth()+1).padStart(2,'0')
              }
            },
            {
              type: 'text',
              text: 'TPE Job Queue · ' + now,
              size: 'xxs', color: '#AAAAAA', align: 'center'
            }
          ]
        }
      }
    };

// ส่ง Lark Group (ALWAYS_NOTIFY)
    await axios.post(process.env.LARK_WEBHOOK_URL, {
      msg_type: 'text',
      content: {
        text: `📋 มอบหมายงานใหม่\nทีม: ${team}\nรายชื่อ: ${membersLabel}\nJOB: ${jobNo}\nบริษัท: ${company}\nจังหวัด: ${province}\nรายละเอียด: ${detail}\nช่วงงาน: ${startDate} – ${endDate}\nรถ: ${car}\n📊 Dashboard: ${DASHBOARD_URL}`
      }
    }).catch(e => console.error('lark webhook error:', e.message));

    // ส่ง LINE เฉพาะ TEAM_ROLES
    const teamTargets = targets.filter(e => {
      const pos = (e['ตำแหน่ง'] || '').toString().trim();
      return !ALWAYS_NOTIFY.some(r => pos === r);
    });
    for (const emp of teamTargets) {
      const lid = (emp['Line ID'] || emp['LineID'] || '').toString().trim();
      if (lid) await push(lid, msg).catch(e => console.error('push error:', lid, e.message));
    }

    // กรองเฉพาะ ALWAYS_NOTIFY ออก ไม่รวมหัวหน้าชุด (ให้ส่งซ้ำได้ถ้าถูกระบุชื่อด้วย)
    const alwaysNotifyLids = new Set(
      targets.filter(e => ALWAYS_NOTIFY.includes((e['ตำแหน่ง']||'').toString().trim()))
             .map(e => (e['Line ID'] || e['LineID'] || '').toString().trim())
             .filter(Boolean)
    );
    const teamLids = new Set(teamTargets.map(e => (e['Line ID'] || e['LineID'] || '').toString().trim()).filter(Boolean));
    const directTargets = [...new Set(directLineIds)].filter(lid => lid && !alwaysNotifyLids.has(lid) && !teamLids.has(lid));
    for (const lid of directTargets) {
      await push(lid, msg).catch(e => console.error('push direct error:', lid, e.message));
    }

    console.log(`[notify] ${jobNo} → ${team} → Lark group + TEAM_ROLES ${teamTargets.length} + ระบุชื่อ ${directTargets.length} คน`);

    // ── สร้าง Lark Calendar event ──────────────────────────────────────────
    try {
      // ตำแหน่งที่ต้องบันทึกปฏิทินให้ (วิศวะ, ผู้บริหาร, ฝ่ายขาย)
      const CAL_POSITIONS = [
        'ผู้บริหาร',
        'เจ้าหน้าที่ฝ่ายขาย',
        'วิศวกร',
        'วิศวกรโครงการ',
        'ผู้จัดการฝ่ายติดตั้ง',
        'ผู้จัดการฝ่ายวิศวกรรม',
      ];
      const calUserIds = await getLarkUserIdsByPosition(larkToken, CAL_POSITIONS);

      if (calUserIds.length > 0 && f['วันที่เริ่ม'] && f['วันสิ้นสุด']) {
        const startMs = f['วันที่เริ่ม'];
        const endMs   = f['วันสิ้นสุด'] + 86400000; // end = วันถัดไป (all-day inclusive)
        const summary = `[${team}] ${jobNo !== '—' ? jobNo+' · ' : ''}${company}`;
        const description = [
          `ทีม: ${team}`,
          `รายชื่อ: ${membersLabel}`,
          `จังหวัด: ${province}`,
          `รายละเอียด: ${detail}`,
          `รถ: ${car}`,
          `ช่วงงาน: ${startDate} – ${endDate}`,
          `📊 Dashboard: ${DASHBOARD_URL}`,
          `📅 ปฏิทิน: ${CALENDAR_URL}?team=${encodeURIComponent(rawTeams[0]||team)}`,
        ].join('\n');

        await createLarkCalendarEvents(larkToken, { summary, description, startMs, endMs, color: 1 }, calUserIds);
        console.log(`[calendar] created for ${calUserIds.length} users`);
      }
    } catch(calErr) {
      console.error('[calendar] create error:', calErr.message);
    }
  } catch(e) {
    console.error('/notify-assignment error:', e.message);
  }
});

// ── Lark Calendar: สร้าง event ในปฏิทินส่วนตัว ──────────────────────────────
async function createLarkCalendarEvents(token, eventData, targetUserIds) {
  const results = [];
  for (const userId of targetUserIds) {
    try {
      // ดึง calendar_id ของ user นั้น
      const calR = await axios.get(
        `https://open.larksuite.com/open-apis/calendar/v4/calendars/primary?user_id_type=user_id`,
        { headers: { Authorization: `Bearer ${token}`, 'X-Lark-Request-User-ID': userId } }
      );
      // ถ้า primary calendar ไม่ได้ → ใช้ user calendar API แทน
      // สร้าง event ผ่าน calendar.calendar_id ของ user
      const calId = calR.data?.data?.calendar?.calendar_id;
      if (!calId) { console.log(`[calendar] no calendar for ${userId}`); continue; }

      const evR = await axios.post(
        `https://open.larksuite.com/open-apis/calendar/v4/calendars/${calId}/events`,
        {
          summary:     eventData.summary,
          description: eventData.description,
          start_time:  { timestamp: String(Math.floor(eventData.startMs / 1000)), timezone: 'Asia/Bangkok' },
          end_time:    { timestamp: String(Math.floor(eventData.endMs / 1000)),   timezone: 'Asia/Bangkok' },
          color:       eventData.color || 0,
          visibility:  'default',
          attendee_ability: 'none',
        },
        { headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json', 'X-Lark-Request-User-ID': userId } }
      );
      results.push({ userId, ok: true, eventId: evR.data?.data?.event?.event_id });
      console.log(`[calendar] created for ${userId}: ${evR.data?.data?.event?.event_id}`);
    } catch(e) {
      console.error(`[calendar] error for ${userId}:`, e.response?.data || e.message);
      results.push({ userId, ok: false, error: e.message });
    }
  }
  return results;
}

// ── ดึง Lark User ID ของพนักงานตามตำแหน่ง ─────────────────────────────────
async function getLarkUserIdsByPosition(token, positions) {
  try {
    let allUsers = [], pageToken = '';
    for (let i = 0; i < 10; i++) {
      const url = `https://open.larksuite.com/open-apis/contact/v3/users?page_size=50&user_id_type=user_id&department_id=0${pageToken ? '&page_token='+pageToken : ''}`;
      const r = await axios.get(url, { headers: { Authorization: `Bearer ${token}` } });
      const data = r.data?.data || {};
      allUsers = allUsers.concat(data.items || []);
      if (!data.has_more) break;
      pageToken = data.page_token || '';
    }
    // match จาก Lark HR Base (ตำแหน่ง)
    const emps = await lark.getAllEmployees(token);
    const matchedLineIds = emps
      .filter(e => positions.some(p => (e['ตำแหน่ง']||'').toString().trim() === p))
      .map(e => (e['ชื่อ - นามสกุล']||'').split('(')[0].trim())
      .filter(Boolean);

    // fuzzy match ชื่อกับ Lark users
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
    const userIds = [];
    matchedLineIds.forEach(name => {
      const nameNorm = normN(name);
      const found = allUsers.find(u => {
        const uNorm = normN(u.name||'');
        return uNorm === nameNorm || uNorm.includes(nameNorm) || nameNorm.includes(uNorm);
      });
      if (found?.user_id && !userIds.includes(found.user_id)) {
        userIds.push(found.user_id);
      }
    });
    return userIds;
  } catch(e) {
    console.error('[getLarkUserIds] error:', e.message);
    return [];
  }
}

app.get('/my-lark-id', async (req, res) => {
  try {
    const token = await lark.getToken();
    // ดึง users โดยตรงจาก root department (ไม่ต้อง children)
    let allUsers = [], pageToken = '';
    for (let i = 0; i < 10; i++) {
      const url = `https://open.larksuite.com/open-apis/contact/v3/users?page_size=50&user_id_type=user_id&department_id=0${pageToken ? '&page_token='+pageToken : ''}`;
      const r = await axios.get(url, { headers: { Authorization: `Bearer ${token}` } });
      const data = r.data?.data || {};
      allUsers = allUsers.concat(data.items || []);
      if (!data.has_more) break;
      pageToken = data.page_token || '';
    }
    // dedup
    const seen = new Set();
    allUsers = allUsers.filter(u => {
      if (seen.has(u.user_id)) return false;
      seen.add(u.user_id); return true;
    });
    res.json(allUsers.map(u => ({
      name: u.name,
      en_name: u.en_name || '',
      user_id: u.user_id,
      open_id: u.open_id || '',
      email: u.email || '',
    })));
  } catch(e) {
    res.json({ error: e.message, detail: e.response?.data });
  }
});

app.get('/dashboard', (req, res) => res.sendFile(path.join(__dirname, 'tpe-dashboard.html')));
app.get('/calendar',  (req, res) => res.sendFile(path.join(__dirname, 'tpe-calendar.html')));
app.get('/fieldwork', (req, res) => res.sendFile(path.join(__dirname, 'fieldwork.html')));

// ── เพิ่มใน index.js ก่อน startServer(PORT) ──────────────────
// Payroll Summary: ดึงทั้งเดือนทีเดียว (เร็วกว่าทีละคนมาก)
app.get('/api/payroll-summary', async (req, res) => {
  try {
    const { month } = req.query;
    if (!month) return res.status(400).json({ error: 'missing month' });
    const cleanMonth = month.replace(' (รายวัน)', '').trim();
    const payType = month.includes('รายวัน') ? 'daily' : 'monthly';
    const prefix = payType === 'daily' ? 'เงินเดือนรายวัน_' : 'เงินเดือน_';
    const sheetName = prefix + cleanMonth;

    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const r = await sheets.spreadsheets.values.get({
      spreadsheetId: process.env.LOG_SHEET_ID,
      range: `'${sheetName}'!A:AM`,
    });
    const rows = (r.data.values || []).slice(1); // skip header
    const toN = v => parseFloat(v) || 0;

    // monthly: basePay=col13(N), otPay=col15(P), totalInc=col18, totalDed=col26, netPay=col27
    // daily:   basePay=col11(L), otPay=col12(M), totalInc=col19, totalDed=col26, netPay=col27
    const data = rows
      .filter(row => row[0] && row[0].toString().trim() && row[0] !== '0.0')
      .map(row => ({
       name:      (row[0] || '').toString().trim(),
       position:  (row[1] || '').toString().trim(),
       basePay:   payType === 'daily' ? toN(row[11]) : toN(row[13]),
       otPay:     payType === 'daily' ? toN(row[12]) : toN(row[15]),
       allowance: payType === 'daily'
                  ? toN(row[13]) + toN(row[14]) + toN(row[16]) + toN(row[17])
                  : toN(row[16]) + toN(row[17]),
       totalInc:  payType === 'daily' ? toN(row[19]) : toN(row[18]),
       totalDed:  toN(row[26]),
       netPay:    toN(row[27]),
       payType,
 }));

    res.json({ ok: true, month: cleanMonth, payType, data });
  } catch(e) {
    console.error('/api/payroll-summary error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── Payroll All Months Summary (สำหรับ chart ทั้งปี) ────────
app.get('/api/payroll-yearly', async (req, res) => {
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sheetId = process.env.LOG_SHEET_ID;

    // ดึง sheet list
    const meta = await sheets.spreadsheets.get({ spreadsheetId: sheetId });
    const paySheets = (meta.data.sheets || [])
      .map(s => s.properties.title)
      .filter(t => t.startsWith('เงินเดือน_') || t.startsWith('เงินเดือนรายวัน_'));

    // ดึงทุก sheet พร้อมกัน (parallel)
    const results = await Promise.all(paySheets.map(async sheetName => {
      try {
        const isDaily = sheetName.startsWith('เงินเดือนรายวัน_');
        const month = sheetName.replace(isDaily ? 'เงินเดือนรายวัน_' : 'เงินเดือน_', '');
        const r = await sheets.spreadsheets.values.get({
          spreadsheetId: sheetId,
          range: `'${sheetName}'!A:AM`,
        });
        const rows = (r.data.values || []).slice(1);
        const toN = v => parseFloat(v) || 0;
       let totalBase = 0, totalOT = 0, totalAllow = 0, totalNet = 0;
       rows.filter(row => row[0] && row[0].toString().trim() && row[0] !== '0.0')
        .forEach(row => {
        totalBase += isDaily ? toN(row[11]) : toN(row[13]);
        totalOT   += isDaily ? toN(row[12]) : toN(row[15]);
        totalAllow += isDaily
      ? toN(row[13]) + toN(row[14]) + toN(row[16]) + toN(row[17])
      : toN(row[16]) + toN(row[17]);
      totalNet  += toN(row[27]);
  });
return { month, payType: isDaily ? 'daily' : 'monthly', totalBase, totalOT, totalAllow, totalNet };
      } catch(e) { return null; }
    }));

    res.json({ ok: true, data: results.filter(Boolean) });
  } catch(e) {
    console.error('/api/payroll-yearly error:', e.message);
    res.status(500).json({ error: e.message });
  }
});


// ════════════════════════════════════════════════════════
// FIELDWORK CHECK-IN / CHECK-OUT ENDPOINTS
// ════════════════════════════════════════════════════════
app.get('/fieldwork-checkin', (req, res) => res.sendFile(path.join(__dirname, 'fieldwork-checkin.html')));

app.post('/fieldwork/checkin', async (req, res) => {
  try {
    const { lineId, empName, team, lat, lng, accuracy, jobNo, company } = req.body;
    if (!lineId || !lat || !lng) return res.status(400).json({ error: 'missing params' });
    const now = new Date();
    const thTime = now.toLocaleString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', second: '2-digit', day: '2-digit', month: '2-digit', year: 'numeric' });
    const _bkk = new Date(now.toLocaleString('en-US', { timeZone: 'Asia/Bangkok' }));
    const thDate = `${String(_bkk.getDate()).padStart(2,'0')}/${String(_bkk.getMonth()+1).padStart(2,'0')}/${_bkk.getFullYear()}`;
    const thTimeOnly = now.toLocaleTimeString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', second: '2-digit' });
    const mapsUrl = `https://maps.google.com/?q=${lat},${lng}`;
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    await ensureFieldworkSheet(sheets, sid);
    await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'FieldworkAttendance!A:J', valueInputOption: 'RAW',
      requestBody: { values: [[thDate, thTimeOnly, lineId, empName||'—', team||'—', 'checkin', jobNo||'—', company||'—', `${lat},${lng}`, mapsUrl]] }
    });
    const larkToken = await lark.getToken();
    const emps = await lark.getAllEmployees(larkToken);
    const ALWAYS_NOTIFY = ['ผู้บริหาร','เจ้าหน้าที่ฝ่ายขาย','ผู้จัดการฝ่ายผลิต','เจ้าหน้าที่ทรัพยากรมนุษย์'];
    const notifyRoles = [...ALWAYS_NOTIFY, ...(TEAM_ROLES[team]||[])];
    const targets = emps.filter(e => { const pos=(e['ตำแหน่ง']||'').toString().trim(); const lid=(e['Line ID']||e['LineID']||'').toString().trim(); return lid&&notifyRoles.includes(pos); });
    const msg = { type:'flex', altText:`✅ ${empName} เช็คอินหน้างาน`, contents:{ type:'bubble',
      header:{ type:'box', layout:'vertical', backgroundColor:'#1B7F4E', paddingAll:'16px', contents:[
        { type:'text', text:'✅ เช็คอินหน้างาน', color:'#ffffff', weight:'bold', size:'md' },
        { type:'text', text:thTime, color:'#B0C4D8', size:'xs', margin:'xs' }]},
      body:{ type:'box', layout:'vertical', spacing:'sm', paddingAll:'16px', contents:[
        { type:'box', layout:'horizontal', contents:[{ type:'text', text:'พนักงาน', size:'sm', color:'#888888', flex:3 }, { type:'text', text:empName||'—', size:'sm', weight:'bold', flex:5 }]},
        { type:'box', layout:'horizontal', contents:[{ type:'text', text:'ทีม', size:'sm', color:'#888888', flex:3 }, { type:'text', text:team||'—', size:'sm', flex:5 }]},
        jobNo ? { type:'box', layout:'horizontal', contents:[{ type:'text', text:'JOB', size:'sm', color:'#888888', flex:3 }, { type:'text', text:jobNo, size:'sm', weight:'bold', flex:5 }]} : null,
        company ? { type:'box', layout:'horizontal', contents:[{ type:'text', text:'สถานที่', size:'sm', color:'#888888', flex:3 }, { type:'text', text:company, size:'sm', flex:5, wrap:true }]} : null,
        { type:'box', layout:'horizontal', contents:[{ type:'text', text:'GPS', size:'sm', color:'#888888', flex:3 }, { type:'text', text:`±${Math.round(accuracy||0)}m`, size:'sm', flex:5 }]},
      ].filter(Boolean)},
      footer:{ type:'box', layout:'vertical', paddingAll:'10px', contents:[{ type:'button', style:'primary', color:'#1E3A5F', height:'sm', action:{ type:'uri', label:'📍 ดูตำแหน่ง Google Maps', uri:mapsUrl }}]}
    }};
    for (const emp of targets) { const lid=(emp['Line ID']||emp['LineID']||'').toString().trim(); if(lid) await push(lid,msg).catch(()=>{}); }
    console.log(`[fieldwork] checkin: ${empName} | ${lat},${lng}`);
    res.json({ ok: true, time: thTime });
  } catch(e) { console.error('/fieldwork/checkin error:', e.message); res.status(500).json({ error: e.message }); }
});

app.post('/fieldwork/checkout', async (req, res) => {
  try {
    const { lineId, empName, team, lat, lng, accuracy, jobNo } = req.body;
    if (!lineId || !lat || !lng) return res.status(400).json({ error: 'missing params' });
    const now = new Date();
    const thTime = now.toLocaleString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', second: '2-digit', day: '2-digit', month: '2-digit', year: 'numeric' });
    const _bkk = new Date(now.toLocaleString('en-US', { timeZone: 'Asia/Bangkok' }));
    const thDate = `${String(_bkk.getDate()).padStart(2,'0')}/${String(_bkk.getMonth()+1).padStart(2,'0')}/${_bkk.getFullYear()}`;
    const thTimeOnly = now.toLocaleTimeString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', second: '2-digit' });
    const mapsUrl = `https://maps.google.com/?q=${lat},${lng}`;
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    await ensureFieldworkSheet(sheets, sid);
    await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'FieldworkAttendance!A:J', valueInputOption: 'RAW',
      requestBody: { values: [[thDate, thTimeOnly, lineId, empName||'—', team||'—', 'checkout', jobNo||'—', '—', `${lat},${lng}`, mapsUrl]] }
    });
    const larkToken = await lark.getToken();
    const emps = await lark.getAllEmployees(larkToken);
    const ALWAYS_NOTIFY = ['ผู้บริหาร','เจ้าหน้าที่ฝ่ายขาย','ผู้จัดการฝ่ายผลิต','เจ้าหน้าที่ทรัพยากรมนุษย์'];
    const notifyRoles = [...ALWAYS_NOTIFY, ...(TEAM_ROLES[team]||[])];
    const targets = emps.filter(e => { const pos=(e['ตำแหน่ง']||'').toString().trim(); const lid=(e['Line ID']||e['LineID']||'').toString().trim(); return lid&&notifyRoles.includes(pos); });
    const msg = { type:'flex', altText:`🏁 ${empName} เช็คเอ้าท์หน้างาน`, contents:{ type:'bubble',
      header:{ type:'box', layout:'vertical', backgroundColor:'#CF3636', paddingAll:'16px', contents:[
        { type:'text', text:'🏁 เช็คเอ้าท์หน้างาน', color:'#ffffff', weight:'bold', size:'md' },
        { type:'text', text:thTime, color:'#B0C4D8', size:'xs', margin:'xs' }]},
      body:{ type:'box', layout:'vertical', spacing:'sm', paddingAll:'16px', contents:[
        { type:'box', layout:'horizontal', contents:[{ type:'text', text:'พนักงาน', size:'sm', color:'#888888', flex:3 }, { type:'text', text:empName||'—', size:'sm', weight:'bold', flex:5 }]},
        { type:'box', layout:'horizontal', contents:[{ type:'text', text:'ทีม', size:'sm', color:'#888888', flex:3 }, { type:'text', text:team||'—', size:'sm', flex:5 }]},
        jobNo ? { type:'box', layout:'horizontal', contents:[{ type:'text', text:'JOB', size:'sm', color:'#888888', flex:3 }, { type:'text', text:jobNo, size:'sm', weight:'bold', flex:5 }]} : null,
        { type:'box', layout:'horizontal', contents:[{ type:'text', text:'GPS', size:'sm', color:'#888888', flex:3 }, { type:'text', text:`±${Math.round(accuracy||0)}m`, size:'sm', flex:5 }]},
      ].filter(Boolean)},
      footer:{ type:'box', layout:'vertical', paddingAll:'10px', contents:[{ type:'button', style:'primary', color:'#1E3A5F', height:'sm', action:{ type:'uri', label:'📍 ดูตำแหน่ง Google Maps', uri:mapsUrl }}]}
    }};
    for (const emp of targets) { const lid=(emp['Line ID']||emp['LineID']||'').toString().trim(); if(lid) await push(lid,msg).catch(()=>{}); }
    console.log(`[fieldwork] checkout: ${empName} | ${lat},${lng}`);
    res.json({ ok: true, time: thTime });
  } catch(e) { console.error('/fieldwork/checkout error:', e.message); res.status(500).json({ error: e.message }); }
});

app.post('/fieldwork/report', async (req, res) => {
  try {
    const { lineId, empName, team, message, lat, lng, jobNo } = req.body;
    if (!lineId || !message) return res.status(400).json({ error: 'missing params' });
    const now = new Date();
    const thTime = now.toLocaleString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' });
    const mapsUrl = lat && lng ? `https://maps.google.com/?q=${lat},${lng}` : null;
    await axios.post(process.env.LARK_WEBHOOK_URL, { msg_type:'text', content:{ text:`⚠️ รายงานปัญหาหน้างาน\nจาก: ${empName||lineId}\nทีม: ${team||'—'}\nJOB: ${jobNo||'—'}\nปัญหา: ${message}\nเวลา: ${thTime}${mapsUrl?`\n📍 ${mapsUrl}`:''}` }}).catch(()=>{});
    await push(HR_USER_ID, { type:'flex', altText:`⚠️ รายงานปัญหาจาก ${empName}`, contents:{ type:'bubble',
      header:{ type:'box', layout:'vertical', backgroundColor:'#C9A227', paddingAll:'16px', contents:[{ type:'text', text:'⚠️ รายงานปัญหาหน้างาน', color:'#ffffff', weight:'bold', size:'md' }, { type:'text', text:thTime, color:'#B0C4D8', size:'xs', margin:'xs' }]},
      body:{ type:'box', layout:'vertical', spacing:'sm', paddingAll:'16px', contents:[
        { type:'box', layout:'horizontal', contents:[{ type:'text', text:'จาก', size:'sm', color:'#888888', flex:2 }, { type:'text', text:empName||'—', size:'sm', weight:'bold', flex:5 }]},
        jobNo ? { type:'box', layout:'horizontal', contents:[{ type:'text', text:'JOB', size:'sm', color:'#888888', flex:2 }, { type:'text', text:jobNo, size:'sm', flex:5 }]} : null,
        { type:'separator', margin:'sm' }, { type:'text', text:message, size:'sm', wrap:true, margin:'sm', color:'#333333' },
      ].filter(Boolean)},
      footer:mapsUrl ? { type:'box', layout:'vertical', paddingAll:'10px', contents:[{ type:'button', style:'secondary', height:'sm', action:{ type:'uri', label:'📍 ดูตำแหน่ง', uri:mapsUrl }}]} : undefined
    }}).catch(()=>{});
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/fieldwork/today', async (req, res) => {
  try {
    const { lineId } = req.query;
    if (!lineId) return res.status(400).json({ error: 'missing lineId' });
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    let rows = [];
    try { const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'FieldworkAttendance!A:J' }); rows = (r.data.values||[]).slice(1); } catch(e) { return res.json({ logs:[], checkedIn:false }); }
    const _n=new Date(), _b=new Date(_n.toLocaleString('en-US',{timeZone:'Asia/Bangkok'}));
    const todayTH=`${String(_b.getDate()).padStart(2,'0')}/${String(_b.getMonth()+1).padStart(2,'0')}/${_b.getFullYear()}`;
    const todayRows = rows.filter(r => r[0]===todayTH && r[2]===lineId);
    const logs = todayRows.map(r => { const gps=(r[8]||'').split(','); return { date:r[0], time:r[1], type:r[5], jobNo:r[6], lat:gps[0]?parseFloat(gps[0]):null, lng:gps[1]?parseFloat(gps[1]):null, mapsUrl:r[9] }; });
    const checkedIn = logs[logs.length-1]?.type === 'checkin';
    res.json({ logs, checkedIn, today: todayTH });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// cache reverse geocoding
const geocodeCache = {};
async function reverseGeocode(lat, lng) {
  if (!lat || !lng) return '';
  const key = `${parseFloat(lat).toFixed(4)},${parseFloat(lng).toFixed(4)}`;
  if (geocodeCache[key]) return geocodeCache[key];
  try {
    const r = await axios.get(
      `https://nominatim.openstreetmap.org/reverse?format=json&lat=${lat}&lon=${lng}&accept-language=th`,
      { headers: { 'User-Agent': 'TPE-HR-Bot/1.0' }, timeout: 4000 }
    );
    const a = r.data?.address || {};
    const parts = [a.road, a.suburb||a.neighbourhood||a.village, a.city||a.town||a.county].filter(Boolean);
    const name = parts.slice(0,3).join(', ') || '';
    geocodeCache[key] = name;
    return name;
  } catch(e) { geocodeCache[key]=''; return ''; }
}


// ── /eslip/fieldwork-history — ประวัติ GPS check-in ของพนักงานคนนั้น ──
app.get('/eslip/fieldwork-history', async (req, res) => {
  const { lineId, period } = req.query;
  if (!lineId) return res.status(400).json({ error: 'no lineId' });
  try {
    const larkToken = await lark.getToken();
    const empData = await lark.getEmployeeByLineId(larkToken, lineId).catch(() => null);
    if (!empData) return res.status(404).json({ error: 'ไม่พบข้อมูลพนักงาน' });
    const empName = (empData['ชื่อ - นามสกุล'] || '').split('(')[0].trim();

    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets']
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;

    let rows = [];
    try {
      const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'FieldworkAttendance!A:J' });
      rows = (r.data.values || []).slice(1);
    } catch(e) { return res.json({ logs: [], empName }); }

    // กรองเฉพาะคนนั้น
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
    const empNorm = normN(empName);
    let filtered = rows.filter(r => normN(r[3]||'') === empNorm || normN(r[2]||'') === lineId);

    // กรอง period
    const now = new Date();
    if (period === 'month') {
      const m = String(now.getMonth()+1).padStart(2,'0');
      const y = String(now.getFullYear());
      filtered = filtered.filter(r => { const p=(r[0]||'').split('/'); return p[2]===y && p[1]===m; });
    } else if (period === 'year') {
      const y = String(now.getFullYear());
      filtered = filtered.filter(r => (r[0]||'').split('/')[2]===y);
    }

    // reverse geocode (max 10)
    const axios = require('axios');
    const gpsMap = {};
    const uniqueGPS = [...new Set(filtered.map(r=>r[8]).filter(Boolean))].slice(0,10);
    await Promise.all(uniqueGPS.map(async gps => {
      const [lat,lng] = gps.split(',');
      if (!lat||!lng) return;
      try {
        const geo = await axios.get(`https://nominatim.openstreetmap.org/reverse?lat=${lat}&lon=${lng}&format=json`, { timeout: 3000, headers: { 'User-Agent': 'TPE-HR-Bot/1.0' } });
        const a = geo.data.address || {};
        gpsMap[gps] = [a.road||a.suburb, a.city||a.town||a.county, a.state].filter(Boolean).join(', ');
      } catch(e) { gpsMap[gps] = gps; }
    }));

    const logs = filtered.reverse().slice(0, 100).map(r => ({
      date: r[0]||'', time: r[1]||'', empName: r[3]||'', team: r[4]||'',
      type: r[5]||'', jobNo: r[6]||'', note: r[7]||'',
      gps: r[8]||'', location: r[8] ? (gpsMap[r[8]] || r[8]) : ''
    }));

    res.json({ logs, empName });
  } catch(e) {
    res.status(500).json({ error: e.message });
  }
});

app.get('/fieldwork/history', async (req, res) => {
  const { password, date } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    let rows = [];
    try {
      const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'FieldworkAttendance!A:J' });
      rows = (r.data.values||[]).slice(1);
    } catch(e) { return res.json({ logs: [] }); }

    // กรองตาม period
    let filtered = rows;
    if (date) {
      if (date.startsWith('month:')) {
        const [y, m] = date.replace('month:','').split('-');
        filtered = rows.filter(r => { const p=(r[0]||'').split('/'); return p[2]===y && p[1]===m.padStart(2,'0'); });
      } else if (date.startsWith('year:')) {
        const y = date.replace('year:','');
        filtered = rows.filter(r => (r[0]||'').split('/')[2]===y);
      } else {
        filtered = rows.filter(r => r[0]===date);
      }
    } else {
      filtered = rows.slice(-200);
    }

    // reverse geocode เฉพาะ GPS ที่ไม่ซ้ำ (จำกัด 15)
    const uniqueGPS = [...new Set(filtered.map(r=>r[8]).filter(Boolean))].slice(0,15);
    await Promise.all(uniqueGPS.map(async coords => {
      const [lat,lng] = coords.split(',').map(parseFloat);
      if (lat && lng) await reverseGeocode(lat, lng);
    }));

    const logs = filtered.map(r => {
      const gps = (r[8]||'').split(',');
      const lat = gps[0] ? parseFloat(gps[0]) : null;
      const lng = gps[1] ? parseFloat(gps[1]) : null;
      const locKey = lat && lng ? `${lat.toFixed(4)},${lng.toFixed(4)}` : '';
      return {
        date:r[0]||'', time:r[1]||'', lineId:r[2]||'',
        empName:r[3]||'', team:r[4]||'', type:r[5]||'',
        jobNo:r[6]||'—', company:r[7]||'—',
        lat, lng, mapsUrl:r[9]||'',
        locationName: locKey ? (geocodeCache[locKey]||'') : '',
      };
    });
    res.json({ ok: true, logs, date: date||'all' });
  } catch(e) {
    console.error('/fieldwork/history error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

let _fieldworkCapacityCheckedAt = 0;
async function ensureFieldworkSheet(sheets, spreadsheetId) {
  try {
    const meta = await sheets.spreadsheets.get({ spreadsheetId });
    const sheetProps = meta.data.sheets.find(s => s.properties.title === 'FieldworkAttendance');
    if (!sheetProps) {
      await sheets.spreadsheets.batchUpdate({ spreadsheetId, requestBody: { requests: [{ addSheet: { properties: { title: 'FieldworkAttendance', gridProperties: { rowCount: 5000, columnCount: 10 } } } }] } });
      await sheets.spreadsheets.values.append({ spreadsheetId, range: 'FieldworkAttendance!A1', valueInputOption: 'RAW', requestBody: { values: [['วันที่','เวลา','LINE ID','ชื่อ','ทีม','ประเภท','JOB','บริษัท','GPS','Maps Link']] } });
      return;
    }
    // ── auto-ขยายแถวกัน "ชีตเต็ม" (Sheets API append จะพังเงียบๆ ถ้าแถวในกริดหมด) ──
    // เช็คไม่เกินทุก 30 นาที กัน quota Sheets API หมด
    if (Date.now() - _fieldworkCapacityCheckedAt < 30 * 60 * 1000) return;
    _fieldworkCapacityCheckedAt = Date.now();
    const rowCount = sheetProps.properties.gridProperties.rowCount;
    const valuesRes = await sheets.spreadsheets.values.get({ spreadsheetId, range: 'FieldworkAttendance!A:A' });
    const usedRows = (valuesRes.data.values || []).length;
    if (rowCount - usedRows < 200) {
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId,
        requestBody: { requests: [{ appendDimension: { sheetId: sheetProps.properties.sheetId, dimension: 'ROWS', length: 3000 } }] }
      });
      console.log(`[FieldworkAttendance] ⚠️ ใกล้เต็ม (ใช้ ${usedRows}/${rowCount} แถว) → ขยายเพิ่ม 3000 แถวอัตโนมัติ`);
    }
  } catch(e) { console.error('ensureFieldworkSheet error:', e.message); }
}



// ════ E-Slip Usage Log → Google Sheets ════
app.post('/eslip/usage-log', express.json(), async (req, res) => {
  res.json({ ok: true }); // ตอบก่อนเสมอ ไม่ให้ block แอพ
  try {
    const { lineId, name, action, detail, status, device, time } = req.body;
    if (!lineId || !action) return;
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    // auto-create AppLog sheet ถ้ายังไม่มี
    const meta = await sheets.spreadsheets.get({ spreadsheetId: sid });
    const hasLog = meta.data.sheets.some(s => s.properties.title === 'AppLog');
    if (!hasLog) {
      await sheets.spreadsheets.batchUpdate({ spreadsheetId: sid,
        requestBody: { requests: [{ addSheet: { properties: { title: 'AppLog' } } }] }
      });
      await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'AppLog!A1',
        valueInputOption: 'RAW',
        requestBody: { values: [['Timestamp','LineID','ชื่อ','Action','Detail','Status','Device','หมายเหตุ']] }
      });
    }
    const bkk = new Date(new Date(time||Date.now()).toLocaleString('en-US',{timeZone:'Asia/Bangkok'}));
    const ts = `${String(bkk.getDate()).padStart(2,'0')}/${String(bkk.getMonth()+1).padStart(2,'0')}/${bkk.getFullYear()} ${String(bkk.getHours()).padStart(2,'0')}:${String(bkk.getMinutes()).padStart(2,'0')}`;
    const note = action === 'open_app' ? '🟢 เปิดแอพ' :
                 action === 'slip'     ? '💰 หน้าสลิป' :
                 action === 'att'      ? '🕐 หน้าเวลา' :
                 action === 'field'    ? '📍 หน้างาน' :
                 action === 'welfare'  ? '🎁 สวัสดิการ' :
                 action === 'insurance'? '🔒 ประกัน' :
                 action === 'openDoc'  ? '📄 เปิดเอกสาร' :
                 action === 'saveImg'  ? '💾 บันทึกรูป' :
                 action === 'dlPdf'    ? '📑 PDF' :
                 action === 'checkin'  ? '✅ เช็คอิน' :
                 action === 'checkout' ? '🏁 เช็คเอ้าท์' :
                 action === 'error'    ? '❌ Error' : '';
    await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'AppLog!A:H',
      valueInputOption: 'RAW',
      requestBody: { values: [[ts, lineId, name||'', action, detail||'', status||'ok', device||'', note]] }
    });
  } catch(e) { console.log('[usage-log] error:', e.message); }
});

// ── Import ใบลาเก่าจาก Lark Sheet เข้า LOG_SHEET ─────────
app.get('/admin/import-leave', async (req, res) => {
  const { password } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });

    // ── อ่านจาก Lark Leave Sheet ──────────────────────────
    const LARK_SHEET_ID = '1cDr5mtayP2rmisAXbs0XT77JLZ_Pl9v1YW5t9_LHwSE';
    const src = await sheets.spreadsheets.values.get({
      spreadsheetId: LARK_SHEET_ID,
      range: 'ชีต1!A:H',
    });
    const srcRows = (src.data.values || []).slice(1); // ข้าม header
    // col: A=วันที่บันทึก B=วันที่เขียนใบลา C=ชื่อ D=ประเภท E=รายละเอียด F=ลาทั้งสิ้น G=ลาตั้งแต่ H=จนถึง
    const parseLeaveRows = srcRows
      .filter(r => r[2] && r[3] && r[6]) // ต้องมีชื่อ ประเภท วันที่
      .map((r, i) => {
        const name = (r[2] || '').split('(')[0].trim();
        const type = r[3] || '';
        const days = r[5] || '0';
        const start = r[6] || '';
        const end = r[7] || start;
        const now = new Date().toLocaleString('th-TH', { timeZone: 'Asia/Bangkok' });
        return [`lark_${String(i+1).padStart(3,'0')}`, name, type, start, end, days, now];
      });

    // ── บันทึกลง LOG_SHEET "Leave" ────────────────────────
    const sid = process.env.LOG_SHEET_ID;
    const meta = await sheets.spreadsheets.get({ spreadsheetId: sid });
    const hasLeave = meta.data.sheets.some(s => s.properties.title === 'Leave');
    if (!hasLeave) {
      await sheets.spreadsheets.batchUpdate({ spreadsheetId: sid,
        requestBody: { requests: [{ addSheet: { properties: { title: 'Leave' } } }] }
      });
      await sheets.spreadsheets.values.append({ spreadsheetId: sid, range: 'Leave!A1',
        valueInputOption: 'RAW',
        requestBody: { values: [['record_id','ชื่อ-นามสกุล','ประเภทการลา','ลาตั้งแต่วันที่','จนถึงวันที่','ลาทั้งสิ้น','บันทึกเมื่อ']] }
      });
    }

    // ตรวจซ้ำ
    const existing = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Leave!A:A' });
    const existingIds = (existing.data.values || []).slice(1).map(r => r[0]);
    const newRows = parseLeaveRows.filter(row => !existingIds.includes(row[0]));

    if (!newRows.length) return res.json({ ok: true, message: 'มีข้อมูลครบแล้ว', total: existingIds.length - 1 });

    // เขียนทีละ 100 แถว ป้องกัน timeout
    for (let i = 0; i < newRows.length; i += 100) {
      const chunk = newRows.slice(i, i + 100);
      await sheets.spreadsheets.values.append({
        spreadsheetId: sid, range: 'Leave!A:G',
        valueInputOption: 'RAW',
        requestBody: { values: chunk }
      });
    }

    Object.keys(LEAVE_CACHE).forEach(k => delete LEAVE_CACHE[k]);
    LARK_LEAVE_ALL_CACHE = null;
    res.json({ ok: true, imported: newRows.length, total: parseLeaveRows.length, message: `Import สำเร็จ ${newRows.length} รายการ` });
  } catch(e) {
    console.error('/admin/import-leave error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

app.get('/admin/debug-leave', async (req, res) => {
  const { password, name } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    const [empR, leaveR] = await Promise.all([
      sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Employees!A:AB' }),
      sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Leave!A:G' }),
    ]);
    const empRows = empR.data.values || [];
    const header = empRows[0] || [];
    const col = n => header.findIndex(h => h.trim() === n.trim());
    const normN = s => (s||'').replace(/\s+/g,'').toLowerCase();
    const searchName = normN(name || '');
    // หาพนักงาน
    const empRow = empRows.slice(1).find(row => normN(row[col('ชื่อ - นามสกุล')]||'').includes(searchName));
    if (!empRow) return res.json({ error: 'ไม่พบพนักงาน', search: name });
    const empName = (empRow[col('ชื่อ - นามสกุล')]||'').split('(')[0].trim();
    const empNorm = normN(empName);
    // สิทธิ์
    const rights = {
      ลากิจ:    empRow[col('สิทธิ์ลากิจ')]    || '0',
      ลาป่วย:   empRow[col('สิทธิ์ลาป่วย')]   || '0',
      พักร้อน:  empRow[col('สิทธิ์พักร้อน')]  || '0',
      วันเกิด:  empRow[col('สิทธิ์วันเกิด')]  || '0',
      ลาคลอด:   empRow[col('สิทธิ์ลาคลอด')]  || '0',
    };
    // ใบลาทั้งหมดใน Leave sheet
    const leaveRows = (leaveR.data.values || []).slice(1);
    const allMyLeaves = leaveRows.filter(row => {
    const rn = normN((row[1]||'').split('(')[0]);
    return rn === empNorm;
    });
    // กรองรอบปีนี้
    const now = new Date();
    const cutoffStart = new Date(now.getFullYear() - 1, 11, 26);
    const cutoffEnd   = new Date(now.getFullYear(), 11, 25);
    const inRange = allMyLeaves.filter(row => {
      const parts = (row[3]||'').split('/');
      if (parts.length !== 3) return false;
      const d = new Date(parseInt(parts[2]), parseInt(parts[1])-1, parseInt(parts[0]));
      return d >= cutoffStart && d <= cutoffEnd;
    });
    // นับวันแต่ละประเภท
    const used = { ลากิจ:0, ลาป่วย:0, พักร้อน:0, วันเกิด:0, ลาคลอด:0 };
    inRange.forEach(row => {
      const type = row[2] || '';
      const days = parseFloat(row[5]) || 0;
      if (type.includes('ลากิจ')) used['ลากิจ'] += days;
      else if (type.includes('ลาป่วย')) used['ลาป่วย'] += days;
      else if (type.includes('พักร้อน')) used['พักร้อน'] += days;
      else if (type.includes('วันเกิด')) used['วันเกิด'] += days;
      else if (type.includes('ลาคลอด')) used['ลาคลอด'] += days;
    });
    res.json({
      empName,
      rights,
      used,
      remaining: {
        ลากิจ:   parseFloat(rights.ลากิจ)   - used.ลากิจ,
        ลาป่วย:  parseFloat(rights.ลาป่วย)  - used.ลาป่วย,
        พักร้อน: parseFloat(rights.พักร้อน) - used.พักร้อน,
        วันเกิด: parseFloat(rights.วันเกิด) - used.วันเกิด,
        ลาคลอด:  parseFloat(rights.ลาคลอด) - used.ลาคลอด,
      },
      leaveRecords: inRange.map(r => ({ name: r[1], type: r[2], start: r[3], end: r[4], days: r[5] })),
      totalRecordsFound: allMyLeaves.length,
      totalInRange: inRange.length,
      rangeFrom: `26/12/${now.getFullYear()-1}`,
      rangeTo: `25/12/${now.getFullYear()}`,
    });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/eslip/holidays', async (req, res) => {
  try {
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const holR = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.LOG_SHEET_ID, range: 'Holidays!A:B' });
    const holidays = (holR.data.values || []).slice(1).map(r => {
      let date = r[0] || '';
      const parts = date.split('/');
      if (parts.length === 3 && parseInt(parts[2]) > 2400) {
        parts[2] = String(parseInt(parts[2]) - 543);
        date = parts.join('/');
      }
      return { date, name: r[1] || 'วันหยุดบริษัท' };
    });
    res.json({ holidays });
  } catch(e) { res.json({ holidays: [] }); }
});

// ── ประวัติการลาของพนักงาน (สำหรับ eslip.html) ──────────
// ════════════════════════════════════════════════════════
// Leave Trend — สรุปวันลารายเดือน แยกตามประเภท (สำหรับกราฟใน Portal)
// ════════════════════════════════════════════════════════
const LEAVE_TREND_CACHE = {}; // key = months, TTL 10 นาที
// ════════════════════════════════════════════════════════
// OT Request / Approval — ขอทำโอทีเป็นกลุ่ม, HR อนุมัติผ่าน Lark, แจ้งผลกลับตัวแทนทาง LINE
// Sheet tab: OTRequests — คอลัมน์:
// batchId, ชื่อ, LineId, ทีม, วันที่, เวลาเริ่ม, เวลาสิ้นสุด, JOB, เหตุผล, ประเภท,
// สถานะ, ตัวแทนชื่อ, ตัวแทนLineId, token, เวลาบันทึก
// ════════════════════════════════════════════════════════
const OT_SHEET = 'OTRequests';
let _otCapacityCheckedAt = 0;

async function getOtSheetsClient() {
  const { google } = require('googleapis');
  const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
  return google.sheets({ version: 'v4', auth: await auth.getClient() });
}

async function ensureOtSheet(sheets, spreadsheetId) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  let sheetProps = meta.data.sheets.find(s => s.properties.title === OT_SHEET);
  if (!sheetProps) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId, requestBody: { requests: [{ addSheet: { properties: { title: OT_SHEET, gridProperties: { rowCount: 3000, columnCount: 15 } } } }] }
    });
    await sheets.spreadsheets.values.append({
      spreadsheetId, range: `${OT_SHEET}!A1`, valueInputOption: 'RAW',
      requestBody: { values: [['batchId','ชื่อ','LineId','ทีม','วันที่','เวลาเริ่ม','เวลาสิ้นสุด','JOB','เหตุผล','ประเภท','สถานะ','ตัวแทนชื่อ','ตัวแทนLineId','token','เวลาบันทึก']] }
    });
    return;
  }
  if (Date.now() - _otCapacityCheckedAt < 30 * 60 * 1000) return;
  _otCapacityCheckedAt = Date.now();
  try {
    const rowCount = sheetProps.properties.gridProperties.rowCount;
    const r = await sheets.spreadsheets.values.get({ spreadsheetId, range: `${OT_SHEET}!A:A` });
    const used = (r.data.values || []).length;
    if (rowCount - used < 200) {
      await sheets.spreadsheets.batchUpdate({ spreadsheetId, requestBody: { requests: [{ appendDimension: { sheetId: sheetProps.properties.sheetId, dimension: 'ROWS', length: 2000 } }] } });
      console.log(`[OTRequests] ⚠️ ใกล้เต็ม (${used}/${rowCount}) → ขยายเพิ่ม 2000 แถว`);
    }
  } catch (e) { console.error('[OTRequests] capacity check error:', e.message); }
}

// ── ทีมของตัวแทน + รายชื่อเพื่อนร่วมทีม (สำหรับ LIFF ติ๊กเลือก) ──
app.get('/ot/my-team', async (req, res) => {
  try {
    const lineId = req.query.lineId;
    if (!lineId) return res.status(400).json({ error: 'missing lineId' });
    const larkToken = await lark.getToken();
    const me = await lark.findByLineId(larkToken, lineId);
    if (!me) return res.status(404).json({ error: 'employee not found' });
    const team = (me['ชุด'] || '').toString().trim();
    const emps = await lark.getAllEmployees(larkToken);
    const members = emps
      .filter(e => (e['ชุด'] || '').toString().trim() === team)
      .map(e => ({
        name: (e['ชื่อ - นามสกุล'] || e['ชื่อ-นามสกุล'] || '').toString().split('(')[0].trim(),
        lineId: (e['Line ID'] || e['LineID'] || '').toString().trim(),
        position: (e['ตำแหน่ง'] || '').toString().trim(),
      }))
      .filter(m => m.name);
    res.json({ team: team || '—', members });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── สร้างคำขอ OT (จาก LIFF) ──
app.post('/ot/request', express.json(), async (req, res) => {
  try {
    const { requesterLineId, requesterName, members, date, startTime, endTime, jobNo, reason } = req.body;
    if (!requesterLineId || !Array.isArray(members) || !members.length || !date || !startTime) {
      return res.status(400).json({ error: 'missing required fields' });
    }
    const larkToken = await lark.getToken();
    const requester = await lark.findByLineId(larkToken, requesterLineId);
    const team = (requester?.['ชุด'] || '').toString().trim() || '—';

    const otDateTime = new Date(`${date}T${startTime}:00+07:00`);
    const type = otDateTime > new Date() ? 'ล่วงหน้า' : 'ย้อนหลัง';

    const batchId = 'OT' + Date.now();
    const token = require('crypto').randomBytes(12).toString('hex');
    const now = new Date().toLocaleString('th-TH', { timeZone: 'Asia/Bangkok' });

    const sheets = await getOtSheetsClient();
    const sid = process.env.LOG_SHEET_ID;
    await ensureOtSheet(sheets, sid);

    const rows = members.map(m => [
      batchId, m.name || '—', m.lineId || '', team, date, startTime, endTime || '—',
      jobNo || '—', reason || '—', type, 'รออนุมัติ', requesterName || '—', requesterLineId, token, now
    ]);
    await sheets.spreadsheets.values.append({
      spreadsheetId: sid, range: `${OT_SHEET}!A:O`, valueInputOption: 'RAW', requestBody: { values: rows }
    });

    // ── แจ้ง HR ผ่าน Lark (ฟรี ไม่กิน LINE quota) ──
    const RENDER_URL = process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com';
    const approveUrl = `${RENDER_URL}/ot/approve/${batchId}?token=${token}`;
    const nameList = members.map(m => `• ${m.name}`).join('\n');
    const typeLabel = type === 'ล่วงหน้า' ? '🕐 ขอล่วงหน้า' : '📋 รายงานย้อนหลัง';
    const larkText = `🛠️ คำขอทำโอที (${typeLabel})\nทีม: ${team}\nวันที่: ${date}  เวลา: ${startTime}-${endTime || '—'}\nJOB: ${jobNo || '—'}\nเหตุผล: ${reason || '—'}\nตัวแทนที่ส่ง: ${requesterName || '—'}\n\nรายชื่อ (${members.length} คน):\n${nameList}\n\n👉 กดอนุมัติ/ปฏิเสธที่นี่:\n${approveUrl}`;
    await axios.post(process.env.LARK_OT_WEBHOOK_URL || process.env.LARK_WEBHOOK_URL, { msg_type: 'text', content: { text: larkText } }).catch(e => console.error('OT Lark notify error:', e.message));

    res.json({ ok: true, batchId });
  } catch (e) { console.error('/ot/request error:', e.message); res.status(500).json({ error: e.message }); }
});

// ── หน้าเว็บอนุมัติ (เปิดจากลิงก์ใน Lark) ──
app.get('/ot/approve/:batchId', async (req, res) => {
  try {
    const { batchId } = req.params;
    const { token } = req.query;
    const sheets = await getOtSheetsClient();
    const sid = process.env.LOG_SHEET_ID;
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: `${OT_SHEET}!A:O` });
    const rows = (r.data.values || []).slice(1);
    const batch = rows.filter(row => row[0] === batchId);
    if (!batch.length) return res.status(404).send('<h2>ไม่พบคำขอนี้</h2>');
    if (batch[0][13] !== token) return res.status(403).send('<h2>ลิงก์ไม่ถูกต้อง</h2>');

    const status = batch[0][10];
    const team = batch[0][3], date = batch[0][4], start = batch[0][5], end = batch[0][6];
    const jobNo = batch[0][7], reason = batch[0][8], type = batch[0][9], requester = batch[0][11];
    const names = batch.map(row => row[1]);

    res.send(`<!DOCTYPE html><html lang="th"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<title>อนุมัติ OT</title>
<link href="https://fonts.googleapis.com/css2?family=Sarabun:wght@400;600;700;800&display=swap" rel="stylesheet">
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Sarabun',sans-serif;background:#F7F8FA;color:#111827;max-width:460px;margin:0 auto;padding:20px 18px 40px}
.card{background:#fff;border:0.5px solid #E5E7EB;border-radius:16px;padding:20px;box-shadow:0 1px 3px rgba(0,0,0,.06);margin-bottom:16px}
.title{font-size:17px;font-weight:800;margin-bottom:4px}
.badge{display:inline-block;font-size:11px;font-weight:700;padding:4px 10px;border-radius:20px;margin-bottom:14px}
.badge.future{background:#EFF6FF;color:#2563EB}.badge.past{background:#FFF7ED;color:#D97706}
.row{display:flex;justify-content:space-between;padding:8px 0;border-bottom:0.5px solid #F3F4F6;font-size:13.5px}
.row:last-child{border-bottom:none}
.row .l{color:#6B7280}.row .v{font-weight:600;text-align:right}
.names{margin-top:10px;font-size:13px;line-height:1.8}
.btns{display:flex;gap:10px}
.btn{flex:1;padding:15px;border:none;border-radius:14px;font-family:'Sarabun',sans-serif;font-size:15px;font-weight:700;cursor:pointer}
.btn-ok{background:linear-gradient(135deg,#16A34A,#15803D);color:#fff}
.btn-no{background:#fff;border:1.5px solid #DC2626;color:#DC2626}
.result{display:none;text-align:center;padding:30px 0;font-size:15px;font-weight:700}
#formArea.hide{display:none}
</style></head><body>
<div class="card">
  <div class="title">คำขอทำโอที</div>
  <span class="badge ${type==='ล่วงหน้า'?'future':'past'}">${type==='ล่วงหน้า'?'🕐 ขอล่วงหน้า':'📋 รายงานย้อนหลัง'}</span>
  <div class="row"><span class="l">ทีม</span><span class="v">${team}</span></div>
  <div class="row"><span class="l">วันที่</span><span class="v">${date}</span></div>
  <div class="row"><span class="l">เวลา</span><span class="v">${start}-${end}</span></div>
  <div class="row"><span class="l">JOB</span><span class="v">${jobNo}</span></div>
  <div class="row"><span class="l">เหตุผล</span><span class="v">${reason}</span></div>
  <div class="row"><span class="l">ตัวแทนที่ส่ง</span><span class="v">${requester}</span></div>
  <div class="names"><b>รายชื่อ (${names.length} คน):</b><br>${names.map(n=>'• '+n).join('<br>')}</div>
</div>
${status !== 'รออนุมัติ' ? `<div class="card" style="text-align:center;font-weight:700">สถานะ: ${status}</div>` : `
<div id="formArea" class="btns">
  <button class="btn btn-ok" onclick="act('approved')">✅ อนุมัติ</button>
  <button class="btn btn-no" onclick="act('rejected')">❌ ปฏิเสธ</button>
</div>`}
<div id="result" class="result"></div>
<script>
async function act(action){
  document.getElementById('formArea').classList.add('hide');
  const res = document.getElementById('result');
  res.style.display='block'; res.textContent='กำลังบันทึก...';
  try{
    const r = await fetch('/ot/approve/${batchId}/action', {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({action, token:'${token}'})});
    const d = await r.json();
    res.textContent = d.ok ? (action==='approved' ? '✅ อนุมัติเรียบร้อย' : '❌ ปฏิเสธเรียบร้อย') : 'เกิดข้อผิดพลาด: '+(d.error||'');
  }catch(e){ res.textContent = 'เกิดข้อผิดพลาด: '+e.message; }
}
</script>
</body></html>`);
  } catch (e) { res.status(500).send('<h2>เกิดข้อผิดพลาด: ' + e.message + '</h2>'); }
});

// ── บันทึกผลอนุมัติ/ปฏิเสธ + แจ้งตัวแทนทาง LINE ──
app.post('/ot/approve/:batchId/action', express.json(), async (req, res) => {
  try {
    const { batchId } = req.params;
    const { action, token } = req.body;
    if (!['approved', 'rejected'].includes(action)) return res.status(400).json({ error: 'invalid action' });

    const sheets = await getOtSheetsClient();
    const sid = process.env.LOG_SHEET_ID;
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: `${OT_SHEET}!A:O` });
    const rows = r.data.values || [];
    const dataRows = rows.slice(1);
    const batchRowIdx = dataRows.map((row, i) => ({ row, i })).filter(x => x.row[0] === batchId);
    if (!batchRowIdx.length) return res.status(404).json({ error: 'not found' });
    if (batchRowIdx[0].row[13] !== token) return res.status(403).json({ error: 'invalid token' });
    if (batchRowIdx[0].row[10] !== 'รออนุมัติ') return res.json({ ok: true, already: true });

    const statusLabel = action === 'approved' ? 'อนุมัติแล้ว' : 'ปฏิเสธแล้ว';
    const updates = batchRowIdx.map(x => ({
      range: `${OT_SHEET}!K${x.i + 2}`, // คอลัมน์ K = สถานะ (1-indexed, +2 เพราะมี header แถว 1)
      values: [[statusLabel]]
    }));
    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId: sid, requestBody: { valueInputOption: 'RAW', data: updates }
    });

    // ── แจ้งผลกลับตัวแทนทาง LINE (1 ครั้งต่อคำขอ) ──
    const first = batchRowIdx[0].row;
    const team = first[3], date = first[4], start = first[5], end = first[6];
    const requesterLineId = first[12];
    const names = batchRowIdx.map(x => x.row[1]);
    const icon = action === 'approved' ? '✅' : '❌';
    const msg = `${icon} คำขอ OT ${statusLabel}\nทีม: ${team}\nวันที่: ${date} เวลา: ${start}-${end}\nรายชื่อ: ${names.join(', ')}`;
    if (requesterLineId) await push(requesterLineId, msg).catch(() => {});

    res.json({ ok: true });
  } catch (e) { console.error('/ot/approve action error:', e.message); res.status(500).json({ error: e.message }); }
});

app.get('/portal/leave-trend', async (req, res) => {
  try {
    const months = parseInt(req.query.months) || 6;
    const cacheKey = String(months);
    const cached = LEAVE_TREND_CACHE[cacheKey];
    if (cached && (Date.now() - cached.ts) < 10 * 60 * 1000) {
      return res.json(cached.data);
    }
    const { google } = require('googleapis');
    const auth = new google.auth.GoogleAuth({ credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
    const sheets = google.sheets({ version: 'v4', auth: await auth.getClient() });
    const sid = process.env.LOG_SHEET_ID;
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: sid, range: 'Leave!A:G' });
    const rows = (r.data.values || []).slice(1);

    const now = new Date();
    const monthKeys = [];
    for (let i = months - 1; i >= 0; i--) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      monthKeys.push(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`);
    }
    const TYPES = ['ลากิจ', 'ลาป่วย', 'พักร้อน', 'ไม่รับค่าจ้าง', 'อื่นๆ'];
    const grid = {};
    TYPES.forEach(t => { grid[t] = {}; monthKeys.forEach(k => grid[t][k] = 0); });

    rows.forEach(row => {
      const type = row[2] || '';
      const dateStr = row[3] || '';
      const days = parseFloat(row[5]) || 0;
      const parts = dateStr.split('/');
      if (parts.length !== 3) return;
      const d = new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
      if (isNaN(d.getTime())) return;
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
      if (!monthKeys.includes(key)) return;
      let cat = 'อื่นๆ';
      if (type.includes('กิจ')) cat = 'ลากิจ';
      else if (type.includes('ป่วย')) cat = 'ลาป่วย';
      else if (type.includes('พักร้อน')) cat = 'พักร้อน';
      else if (type.includes('ไม่รับค่าจ้าง')) cat = 'ไม่รับค่าจ้าง';
      grid[cat][key] += days;
    });

    const result = {
      labels: monthKeys,
      series: TYPES.map(t => ({ name: t, data: monthKeys.map(k => Math.round(grid[t][k] * 10) / 10) }))
    };
    LEAVE_TREND_CACHE[cacheKey] = { data: result, ts: Date.now() };
    res.json(result);
  } catch (e) { res.json({ labels: [], series: [] }); }
});

app.get('/eslip/leave-history', async (req, res) => {
  try {
    const { lineId } = req.query;
    if (!lineId) return res.status(400).json({ error: 'missing lineId' });
    // ── ทุกอย่างอ่านจาก Lark ตรงๆ: สิทธิ์/คงเหลือ จากตารางพนักงาน, ประวัติใบลาจากตารางใบลา (ไม่แตะ Sheet) ──
    const larkTokenLH = await lark.getToken();
    const emp = await lark.getEmployeeByLineId(larkTokenLH, lineId);
    if (!emp) return res.status(404).json({ error: 'not found' });
    const empName = getRawLarkField(emp['ชื่อ - นามสกุล']).split('(')[0].trim();
    const now = new Date();
    const keys = { ลากิจ:'ลากิจ', ลาป่วย:'ลาป่วย', พักร้อน:'พักร้อน', วันเกิด:'ลาวันเกิด', ลาคลอด:'ลาคลอด' };
    const rights = {}, remaining = {}, used = {};
    Object.keys(keys).forEach(k => {
      const r = larkNum(emp['สิทธิ์' + (k === 'วันเกิด' ? 'วันเกิด' : keys[k])]);
      const left = larkNum(emp['คงเหลือ' + keys[k]]);
      rights[k] = String(r);
      remaining[k] = left;
      used[k] = r - left; // ใช้ไปแล้ว = สิทธิ์ − คงเหลือ ตามที่ Lark คำนวณ
    });
    const leaveSource = 'lark';
    const allLeave = await fetchAllLarkLeaveRecords(larkTokenLH);
    const records = matchLeaveRecordsForEmp(allLeave, empName).map(item => {
      const f = item.fields;
      const startD = thaiDateFromLarkField(f['ลาตั้งเเต่วันที่'] || f['ลาตั้งแต่วันที่']);
      const endD = thaiDateFromLarkField(f['จนถึงวันที่']) || startD;
      return { type: getRawLarkField(f['ประเภทการลา']), start: formatThaiDate(startD), end: formatThaiDate(endD), days: parseFloat(getRawLarkField(f['ลาทั้งสิ้น'])) || 0, startD };
    }).filter(r => r.startD && inLeaveYearWindow(r.startD)).map(({ startD, ...r }) => r).sort((a,b) => {
      const parseD = s => { const [dd,mm,yyyy]=(s||'').split('/').map(Number); return yyyy*10000+mm*100+dd; };
      return parseD(b.start) - parseD(a.start);
    });
    res.json({
      empName, rights, used, leaveSource,
      remaining,
      records,
      rangeFrom: `26/12/${now.getFullYear()-1}`,
      rangeTo: `25/12/${now.getFullYear()}`,
    });
  } catch(e) { res.status(500).json({ error: e.message }); }
});


app.get('/admin/test-leave-notify', async (req, res) => {
  const { password, lineId } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  if (!lineId) return res.status(400).json({ error: 'missing lineId' });
  try {
    await push(lineId, {
      type: 'flex', altText: '✅ ทดสอบแจ้งใบลา — ลากิจ',
      contents: {
        type: 'bubble',
        header: { type:'box', layout:'vertical', backgroundColor:'#3498DB', paddingAll:'20px',
          contents:[
            { type:'box', layout:'horizontal', alignItems:'center', contents:[
              { type:'text', text:'📋', size:'xxl', flex:0 },
              { type:'box', layout:'vertical', flex:1, paddingStart:'12px', contents:[
                { type:'text', text:'บันทึกใบลาแล้ว', color:'#ffffff', weight:'bold', size:'lg' },
                { type:'text', text:'ลากิจ', color:'#CCDCF0', size:'sm', margin:'xs' },
              ]},
            ]},
          ]
        },
        body: { type:'box', layout:'vertical', paddingAll:'18px', spacing:'sm',
          contents:[
            { type:'box', layout:'horizontal',
              contents:[
                { type:'box', layout:'vertical', flex:1, alignItems:'center',
                  contents:[
                    { type:'text', text:'📅 วันที่ลา', size:'xs', color:'#9CA3AF', align:'center' },
                    { type:'text', text:'08/09/2026', size:'sm', weight:'bold', color:'#111827', margin:'xs', align:'center' },
                  ]
                },
                { type:'box', layout:'vertical', flex:1, alignItems:'center',
                  contents:[
                    { type:'text', text:'⏱ จำนวน', size:'xs', color:'#9CA3AF', align:'center' },
                    { type:'text', text:'1 วัน', size:'xl', weight:'bold', color:'#3498DB', margin:'xs', align:'center' },
                  ]
                },
              ]
            },
            { type:'separator', margin:'md' },
            { type:'text', text:'วันลาคงเหลือหลังลาครั้งนี้', size:'xs', color:'#9CA3AF', margin:'md', align:'center' },
            { type:'box', layout:'horizontal', margin:'sm', spacing:'sm',
              contents:[
                { type:'box', layout:'vertical', flex:1, backgroundColor:'#F0FDF4', cornerRadius:'10px', paddingAll:'10px', alignItems:'center',
                  contents:[{ type:'text', text:'🚗', size:'lg', align:'center' }, { type:'text', text:'ลากิจ', size:'xxs', color:'#6B7280', align:'center', margin:'xs' }, { type:'text', text:'3', size:'lg', weight:'bold', color:'#16A34A', align:'center' }]
                },
                { type:'box', layout:'vertical', flex:1, backgroundColor:'#FEF2F2', cornerRadius:'10px', paddingAll:'10px', alignItems:'center',
                  contents:[{ type:'text', text:'😷', size:'lg', align:'center' }, { type:'text', text:'ลาป่วย', size:'xxs', color:'#6B7280', align:'center', margin:'xs' }, { type:'text', text:'30', size:'lg', weight:'bold', color:'#DC2626', align:'center' }]
                },
                { type:'box', layout:'vertical', flex:1, backgroundColor:'#F5F3FF', cornerRadius:'10px', paddingAll:'10px', alignItems:'center',
                  contents:[{ type:'text', text:'🏖', size:'lg', align:'center' }, { type:'text', text:'พักร้อน', size:'xxs', color:'#6B7280', align:'center', margin:'xs' }, { type:'text', text:'6', size:'lg', weight:'bold', color:'#7C3AED', align:'center' }]
                },
                { type:'box', layout:'vertical', flex:1, backgroundColor:'#FFFBEB', cornerRadius:'10px', paddingAll:'10px', alignItems:'center',
                  contents:[{ type:'text', text:'🎂', size:'lg', align:'center' }, { type:'text', text:'วันเกิด', size:'xxs', color:'#6B7280', align:'center', margin:'xs' }, { type:'text', text:'1', size:'lg', weight:'bold', color:'#D97706', align:'center' }]
                },
              ]
            },
          ]
        },
        footer: { type:'box', layout:'vertical', paddingAll:'12px', backgroundColor:'#F9FAFB',
          contents:[{ type:'text', text:'ธนพลเอ็นจิเนียริ่ง · ระบบ HR อัตโนมัติ', size:'xxs', color:'#9CA3AF', align:'center' }]
        }
      }
    });
    res.json({ ok: true, sent: true });
  } catch(e) { res.status(500).json({ error: e.message, detail: e.response?.data }); }
});


app.get('/admin/test-leave-webhook', async (req, res) => {
  const { password, name, type, days } = req.query;
  if (password !== 'tpe2569') return res.status(401).json({ error: 'unauthorized' });
  // จำลอง webhook body เหมือน Lark ส่งมาจริง
  const fakeBody = {
    fields: {
      'ชื่อ-นามสกุล': name || 'ปภัสสนันท์ เรืองฤทธิวรรณ (HR)',
      'ประเภทการลา': type || 'ลาป่วย',
      'ลาตั้งเเต่วันที่': Date.now(),
      'จนถึงวันที่': Date.now(),
      'ลาทั้งสิ้น': days || '1',
    }
  };
  // call webhook handler โดยตรง
  try {
    const r = await fetch(`https://tpe-hr-bot.onrender.com/lark/leave-webhook`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(fakeBody),
    });
    const d = await r.json();
    res.json({ ok: true, webhookResponse: d });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── ส่ง LINE อย่างเดียว (ไม่ส่ง Lark group) ────────────────────────────────
// หน้าเครื่องมือส่ง LINE ย้อนหลัง (อยู่บนเซิร์ฟเวอร์เดียวกัน เรียก API ได้ไม่ติด CORS/CSP)
app.get('/notify-tool', (req, res) => {
  res.send(`<!doctype html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>ส่ง LINE ย้อนหลัง</title>
<style>body{margin:0;font-family:system-ui,-apple-system,"Noto Sans Thai",sans-serif;background:#f3f4f6;color:#111827}
.w{max-width:480px;margin:0 auto;padding:24px 16px}h1{font-size:20px;color:#1A3358;margin:0 0 6px}p{color:#6b7280;font-size:13px;margin:0 0 16px}
textarea{width:100%;box-sizing:border-box;min-height:120px;border:1px solid #d1d5db;border-radius:10px;padding:12px;font-family:monospace;font-size:13px}
button{width:100%;margin-top:12px;padding:13px;border:0;border-radius:10px;background:#1A3358;color:#fff;font-size:15px;font-weight:700}
button:disabled{background:#9ca3af}.r{margin-top:8px;padding:10px 12px;border-radius:8px;font-size:13px;background:#fff;border:1px solid #e5e7eb}
.ok{background:#ecfdf5;border-color:#bbf7d0;color:#15803d}.er{background:#fef2f2;border-color:#fecaca;color:#dc2626}</style></head><body><div class="w">
<h1>📬 ส่ง LINE ย้อนหลัง</h1><p>ส่งเฉพาะ LINE (หัวหน้าชุด + คนที่ระบุชื่อ) ไม่ส่งซ้ำใน Lark กลุ่ม</p>
<textarea id="ids" placeholder="วาง Record ID ทีละบรรทัด\nส่งเฉพาะบางชุด: ใส่คำจากชื่อชุดต่อท้าย เช่น\nreczz28phuBOFNWt หนุดดีน"></textarea>
<button id="b" onclick="go()">📤 ส่ง LINE ทั้งหมด</button><div id="o"></div></div>
<script>
async function go(){
  const ids=document.getElementById('ids').value.split('\\n').map(s=>s.trim()).filter(Boolean);
  if(!ids.length){alert('ใส่ Record ID อย่างน้อย 1 รายการ');return;}
  const b=document.getElementById('b'),o=document.getElementById('o');b.disabled=true;o.innerHTML='';
  for(const id of ids){
    const d=document.createElement('div');d.className='r';d.textContent=id+' — กำลังส่ง...';o.appendChild(d);
    try{const r=await fetch('/notify-line-only',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({recordId:id.split(/\\s+/)[0],onlyTeam:id.split(/\\s+/).slice(1).join(' ')})});
      const j=await r.json();if(!j.ok)throw new Error(j.error||'error');d.className='r ok';d.textContent='✅ '+id+' — ส่งคำสั่งแล้ว';}
    catch(e){d.className='r er';d.textContent='❌ '+id+' — '+e.message;}
    await new Promise(r=>setTimeout(r,1000));
  }
  b.disabled=false;
}
</script></body></html>`);
});

app.post('/notify-line-only', async (req, res) => {
  res.json({ ok: true });
  try {
    const rawId = req.body.recordId || '';
    const recordId = rawId.replace(/[\[\]]/g, '').trim();
    if (!recordId) { console.error('[notify-line-only] missing recordId'); return; }

    const larkToken = await lark.getToken();
    const url = `https://open.larksuite.com/open-apis/bitable/v1/apps/${process.env.LARK_JOB_BASE_ID}/tables/${process.env.LARK_ASSIGN_TABLE_ID}/records/${recordId}`;
    const r = await axios.get(url, { headers: { Authorization: `Bearer ${larkToken}` } });
    const f = r.data?.data?.record?.fields || {};

    const rawTeams = Array.isArray(f['ชุด'])
      ? f['ชุด'].map(t => typeof t === 'object' ? (t?.text || t?.value || '') : t.toString()).filter(Boolean)
      : (f['ชุด'] ? [f['ชุด'].toString()] : []);
    const team = rawTeams.join(', ') || '—';

    const empsAll = await lark.getAllEmployees(larkToken);
    const teamMemberMap2 = {};
    const nameToLineId = {};
    empsAll.forEach(e => {
      const rawN = (e['ชื่อ - นามสกุล'] || '').split('(')[0].trim();
      const lid  = (e['Line ID'] || e['LineID'] || '').toString().trim();
      if (rawN) nameToLineId[rawN] = lid;
      const t = (e['ชุด'] || '').toString().trim();
      if (!t || !rawN) return;
      t.split(',').map(x => x.trim()).filter(Boolean).forEach(x => {
        if (!teamMemberMap2[x]) teamMemberMap2[x] = [];
        teamMemberMap2[x].push(rawN);
      });
    });

    const namedRaw = Array.isArray(f['สมาชิก'])
      ? f['สมาชิก'].map(m => typeof m === 'object' ? (m.text||m.value||'') : m.toString()).filter(Boolean)
      : (f['สมาชิก'] ? [f['สมาชิก'].toString()] : []);

    let membersLabel;
    let directLineIds = [];
    if (namedRaw.length === 0) {
      membersLabel = 'ยกชุด';
    } else {
      const allTeamMembers = rawTeams.flatMap(t => teamMemberMap2[t] || []);
      const matched = namedRaw.filter(m =>
        allTeamMembers.some(tm => tm.includes(m) || m.includes(tm))
      );
      if (matched.length > 0) {
        // ชุดที่ไม่มีใครถูกระบุชื่อ = ไปทั้งชุด (เช่น วิศวกรรมระบุชื่อ + ฝ่ายผลิตไปหมด)
        const uncovered = rawTeams.filter(t => !(teamMemberMap2[t] || []).some(tm => matched.some(m => tm.includes(m) || m.includes(tm))));
        membersLabel = matched.join(', ') + uncovered.map(t => ', ' + t.replace(/\s*\(.*?\)/g, '') + ' (ยกชุด)').join('');
      } else membersLabel = 'ยกชุด';
      matched.forEach(m => {
        const lid = nameToLineId[m] ||
          Object.entries(nameToLineId).find(([n]) => n.includes(m) || m.includes(n))?.[1];
        if (lid && !directLineIds.includes(lid)) directLineIds.push(lid);
      });
    }

    const jobNo     = asText(f['JOB']) || '—';
    const company   = asText(f['บริษัท']) || '—';
    const province  = asText(f['จังหวัด']) || '—';
    const detail    = asText(f['รายละเอียดงาน']) || '—';
    const car       = asText(f['รถที่ใช้ออกหน้างาน']) || '—';
    const fmtDate   = ts => { if (!ts) return '—'; const d = new Date(ts + 7*3600000); return `${d.getUTCDate()}/${d.getUTCMonth()+1}/${d.getUTCFullYear()+543}`; };
    const startDate = fmtDate(f['วันที่เริ่ม']);
    const endDate   = fmtDate(f['วันสิ้นสุด']);
    const RENDER_URL = process.env.RENDER_URL || 'https://tpe-hr-bot.onrender.com';
    const now = new Date().toLocaleString('th-TH', { timeZone: 'Asia/Bangkok', hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' });

    const ALWAYS_NOTIFY = ['ผู้บริหาร','เจ้าหน้าที่ฝ่ายขาย','ผู้จัดการฝ่ายผลิต','เจ้าหน้าที่ทรัพยากรมนุษย์'];
    // onlyTeam (ไม่บังคับ): ส่งเฉพาะหัวหน้าของชุดที่ชื่อมีคำนี้ เช่น "หนุดดีน" — กันส่งซ้ำชุดที่เคยได้แล้ว
    const onlyTeam = String(req.body.onlyTeam || '').trim();
    const teamsForSend = onlyTeam ? rawTeams.filter(t => t.includes(onlyTeam)) : rawTeams;
    const rolesForThisTeam = [...ALWAYS_NOTIFY, ...teamsForSend.flatMap(t => TEAM_ROLES[t] || [])];
    const normPos = s => (s || '').toString().trim().replace(/\s+/g, ' ');
    const rolesNorm = rolesForThisTeam.map(normPos);
    if (onlyTeam) directLineIds = [];
    const targets = empsAll.filter(e => {
      const lid = (e['Line ID'] || e['LineID'] || '').toString().trim();
      return lid && rolesNorm.includes(normPos(e['ตำแหน่ง']));
    });
    rawTeams.forEach(t => {
      (TEAM_ROLES[t] || []).forEach(role => {
        const person = empsAll.find(e => normPos(e['ตำแหน่ง']) === normPos(role));
        if (!person) console.warn(`[notify-line-only] ⚠️ ไม่พบพนักงานตำแหน่ง "${role}" (ทีม ${t})`);
        else if (!(person['Line ID'] || person['LineID'] || '').toString().trim())
          console.warn(`[notify-line-only] ⚠️ พบ "${role}" คือ ${person['ชื่อ - นามสกุล'] || '(ไม่มีชื่อ)'} แต่ไม่มี Line ID`);
      });
    });

    const msg = {
      type: 'flex',
      altText: '📋 งานใหม่ ' + jobNo + ' → ' + team,
      contents: {
        type: 'bubble',
        header: {
          type: 'box', layout: 'vertical', backgroundColor: '#1E3A5F', paddingAll: '16px',
          contents: [
            { type: 'text', text: '📋 มอบหมายงานใหม่', color: '#ffffff', weight: 'bold', size: 'md' },
            { type: 'text', text: team, color: '#C9A227', size: 'sm', margin: 'xs', weight: 'bold' },
          ]
        },
        body: {
          type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
          contents: [
            { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'รายชื่อ', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: membersLabel, size: 'sm', flex: 5, wrap: true, color: membersLabel === 'ยกชุด' ? '#C9A227' : '#111827' }]},
            { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'JOB', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: jobNo, size: 'sm', weight: 'bold', flex: 5, color: '#1E3A5F' }]},
            { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'บริษัท', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: company, size: 'sm', flex: 5, wrap: true }]},
            { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'จังหวัด', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: province, size: 'sm', flex: 5 }]},
            { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'รายละเอียด', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: detail, size: 'sm', flex: 5, wrap: true }]},
            { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'ช่วงงาน', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: startDate + ' – ' + endDate, size: 'sm', flex: 5 }]},
            { type: 'box', layout: 'horizontal', contents: [{ type: 'text', text: 'รถ', size: 'sm', color: '#888888', flex: 3 }, { type: 'text', text: car, size: 'sm', flex: 5 }]},
          ]
        },
        footer: {
          type: 'box', layout: 'vertical', paddingAll: '10px', spacing: 'sm',
          contents: [
            { type: 'button', style: 'primary', color: '#1A3358', height: 'sm',
              action: { type: 'uri', label: '📅 ดูปฏิทินชุด',
                uri: RENDER_URL + '/calendar?team=' + encodeURIComponent(rawTeams[0] || team) + '&month=' + new Date().getFullYear() + '-' + String(new Date().getMonth()+1).padStart(2,'0') }},
            { type: 'text', text: 'TPE Job Queue · ' + now, size: 'xxs', color: '#AAAAAA', align: 'center' }
          ]
        }
      }
    };

    // ส่ง LINE เฉพาะ TEAM_ROLES (หัวหน้าชุด/ผู้จัดการที่เกี่ยวข้องเท่านั้น)
    // ไม่รวม ALWAYS_NOTIFY (ผู้บริหาร/ฝ่ายขาย/ผู้จัดการฝ่ายผลิต/HR) เพราะกลุ่มนั้นได้รับผ่าน Lark กลุ่มจาก /notify-assignment ไปแล้วตั้งแต่รอบแรก
    // ใช้ตัวนี้ตอน retry เท่านั้น จะได้ไม่แจ้งซ้ำคนที่ได้รับไปแล้ว
    const teamTargets = targets.filter(e => !ALWAYS_NOTIFY.includes(normPos(e['ตำแหน่ง'])));
    for (const emp of teamTargets) {
      const lid = (emp['Line ID'] || emp['LineID'] || '').toString().trim();
      if (lid) await push(lid, msg).catch(e => console.error('push error:', lid, e.message));
    }
    const alwaysNotifyLids = new Set(
      targets.filter(e => ALWAYS_NOTIFY.includes(normPos(e['ตำแหน่ง'])))
             .map(e => (e['Line ID'] || e['LineID'] || '').toString().trim()).filter(Boolean)
    );
    const teamLids = new Set(teamTargets.map(e => (e['Line ID'] || e['LineID'] || '').toString().trim()).filter(Boolean));
    const directTargets = [...new Set(directLineIds)].filter(lid => lid && !alwaysNotifyLids.has(lid) && !teamLids.has(lid));
    for (const lid of directTargets) {
      await push(lid, msg).catch(e => console.error('push direct error:', lid, e.message));
    }
    console.log('[notify-line-only] ' + jobNo + ' → ' + team + ' → LINE ' + teamTargets.length + ' + ระบุชื่อ ' + directTargets.length + ' คน');
  } catch(e) {
    console.error('/notify-line-only error:', e.message);
  }
});

startServer(PORT);

// เริ่ม GramJS แยก async block
(async () => {
  try {
    const { google } = require('googleapis');
    const auth2 = new google.auth.GoogleAuth({
      credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const sheetsClient2 = google.sheets({ version: 'v4', auth: await auth2.getClient() });
    gramJS.startGramJS(sheetsClient2, process.env.LOG_SHEET_ID);
  } catch(e) {
    console.error('GramJS init error:', e.message);
  }
})();
