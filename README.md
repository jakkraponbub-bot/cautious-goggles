const CFG = {
  SHEET_USERS: 'Users',
  SHEET_CASES: 'Cases',
  TZ: 'Asia/Bangkok',
  AREAS: [
    'หมู่ 1 ต.หนองกุงศรี', 'หมู่ 2 ต.หนองกุงศรี', 'หมู่ 3 ต.หนองกุงศรี',
    'หมู่ 4 ต.หนองกุงศรี', 'หมู่ 5 ต.หนองกุงศรี', 'หมู่ 6 ต.หนองกุงศรี',
    'หมู่ 9 ต.หนองกุงศรี', 'หมู่ 10 ต.หนองกุงศรี', 'หมู่ 12 ต.หนองกุงศรี',
    'หมู่ 13 ต.หนองกุงศรี', 'หมู่ 1 ต.เสาเล้า', 'หมู่ 9 ต.เสาเล้า',
    'หมู่ 10 ต.เสาเล้า'
  ]
};

function doGet(e) {
  ensureAppSheets();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('เฝ้าระวังโรคระบาด PCU รพ.หนองกุงศรี (13 หมู่บ้าน)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getAppSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const sheetId = props.getProperty('ACTIVE_SHEET_ID');
  if (sheetId) return SpreadsheetApp.openById(sheetId);
  throw new Error('ไม่พบไฟล์ Google Sheets ที่เชื่อมกับโปรเจกต์');
}

function ensureAppSheets() {
  const ss = getAppSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('ACTIVE_SHEET_ID', ss.getId());

  let uSheet = ss.getSheetByName(CFG.SHEET_USERS);
  if (!uSheet) {
    uSheet = ss.insertSheet(CFG.SHEET_USERS);
  }
  if (uSheet.getLastRow() === 0) {
    uSheet.appendRow(['username', 'password', 'fullname', 'role', 'village', 'timestamp']);
  }

  let cSheet = ss.getSheetByName(CFG.SHEET_CASES);
  if (!cSheet) {
    cSheet = ss.insertSheet(CFG.SHEET_CASES);
  }
  if (cSheet.getLastRow() === 0) {
    cSheet.appendRow([
      'case_id', 'notified_date', 'onset_date', 'prefix', 'patient_name',
      'full_name', 'age', 'house_no', 'moo', 'subdistrict',
      'district', 'area_label', 'disease', 'status', 'urgency',
      'note', 'reporter_name', 'reporter_role', 'created_at'
    ]);
  }
}

function cleanText(val) {
  if (val === null || val === undefined) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, CFG.TZ, 'dd/MM/yyyy').trim();
  }
  let s = String(val).trim();
  if (s.startsWith("'")) s = s.slice(1).trim();
  return s;
}

function normalizeRole(roleRaw) {
  const r = cleanText(roleRaw).toLowerCase();
  if (r.includes('pcu') || r.includes('เจ้าหน้าที่') || r === 'staff') {
    return 'เจ้าหน้าที่ PCU';
  }
  return 'อสม.';
}

function resolveUserColumnIndices(headerRow) {
  const h = (headerRow || []).map(x => cleanText(x).toLowerCase());
  const pickIndex = (aliases, fallback) => {
    for (let i = 0; i < h.length; i++) {
      if (aliases.includes(h[i])) return i;
    }
    return fallback;
  };
  return {
    user: pickIndex(['user', 'username', 'ชื่อผู้ใช้'], 0),
    pass: pickIndex(['password', 'pass', 'รหัสผ่าน'], 1),
    name: pickIndex(['name', 'fullname', 'ชื่อ-สกุล', 'ชื่อ - สกุล'], 2),
    role: pickIndex(['role', 'บทบาท'], 3),
    village: pickIndex(['village', 'หมู่บ้าน'], 4)
  };
}

function registerUser(formObj) {
  try {
    ensureAppSheets();
    const ss = getAppSpreadsheet();
    const sheet = ss.getSheetByName(CFG.SHEET_USERS);
    const rows = sheet.getDataRange().getValues();

    const username = cleanText(formObj && formObj.username);
    const password = cleanText(formObj && formObj.password);
    const fullname = cleanText(formObj && formObj.fullname);
    const role = normalizeRole(formObj && formObj.role);
    const village = cleanText(formObj && formObj.village);

    if (!username || !password || !fullname) {
      return { success: false, message: 'กรุณากรอกชื่อ-สกุล ชื่อผู้ใช้ และรหัสผ่านให้ครบถ้วน' };
    }

    const idx = rows.length > 0 ? resolveUserColumnIndices(rows[0]) : { user: 0 };
    for (let i = 1; i < rows.length; i++) {
      const existingUser = cleanText(rows[i][idx.user]).toLowerCase();
      if (existingUser && existingUser === username.toLowerCase()) {
        return { success: false, message: 'ชื่อผู้ใช้นี้มีอยู่ในระบบแล้ว กรุณาใช้ชื่อผู้ใช้อื่น' };
      }
    }

    const nowStamp = Utilities.formatDate(new Date(), CFG.TZ, 'dd/MM/yyyy HH:mm:ss');
    sheet.appendRow([username, "'" + password, fullname, role, village, nowStamp]);

    return {
      success: true,
      message: 'สมัครสมาชิกสำเร็จ สามารถเข้าสู่ระบบได้ทันที',
      user: { username, name: fullname, role, village }
    };
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาดในการสมัครสมาชิก: ' + err.message };
  }
}

function loginUser(username, password) {
  try {
    ensureAppSheets();
    const ss = getAppSpreadsheet();
    const sheet = ss.getSheetByName(CFG.SHEET_USERS);
    const rows = sheet.getDataRange().getValues();

    const uQuery = cleanText(username).toLowerCase();
    const pQuery = cleanText(password);

    if (!uQuery || !pQuery) {
      return { success: false, message: 'กรุณากรอกชื่อผู้ใช้และรหัสผ่าน' };
    }

    if (rows.length <= 1) {
      return { success: false, message: 'ยังไม่มีผู้ใช้งานในระบบ กรุณาสมัครสมาชิกก่อน' };
    }

    const idx = resolveUserColumnIndices(rows[0]);
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.every(cell => cleanText(cell) === '')) continue;

      const uVal = cleanText(row[idx.user]).toLowerCase();
      const pVal = cleanText(row[idx.pass]);

      if (uVal === uQuery && pVal === pQuery) {
        return {
          success: true,
          user: {
            username: cleanText(row[idx.user]),
            name: cleanText(row[idx.name]) || cleanText(row[idx.user]),
            role: normalizeRole(row[idx.role]),
            village: cleanText(row[idx.village])
          }
        };
      }
    }

    return { success: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาดในการเข้าสู่ระบบ: ' + err.message };
  }
}

function addCaseRecord(payload, sessionUser) {
  try {
    ensureAppSheets();
    if (!sessionUser || !cleanText(sessionUser.name)) {
      return { success: false, message: 'กรุณาเข้าสู่ระบบก่อนบันทึกข้อมูล' };
    }

    const ss = getAppSpreadsheet();
    const sheet = ss.getSheetByName(CFG.SHEET_CASES);
    const now = new Date();
    const nowText = Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd HH:mm:ss');
    const caseId = 'NKS-' + Utilities.formatDate(now, CFG.TZ, 'yyMMdd-HHmmss');

    const prefix = cleanText(payload.prefix);
    const patientName = cleanText(payload.patient_name);
    const fullName = (prefix ? prefix + ' ' : '') + patientName;
    const notifiedDate = cleanText(payload.notified_date) || nowText.slice(0, 10);
    const onsetDate = cleanText(payload.onset_date) || notifiedDate;
    const moo = cleanText(payload.moo);
    const subdistrict = cleanText(payload.subdistrict) || 'หนองกุงศรี';
    const district = 'หนองกุงศรี';
    const areaLabel = `หมู่ ${moo} ต.${subdistrict}`;

    sheet.appendRow([
      caseId,
      notifiedDate,
      onsetDate,
      prefix,
      patientName,
      fullName,
      Number(payload.age || 0),
      cleanText(payload.house_no),
      moo,
      subdistrict,
      district,
      areaLabel,
      cleanText(payload.disease),
      cleanText(payload.status) || 'กำลังสอบสวนโรค',
      cleanText(payload.urgency) || 'ปกติ',
      cleanText(payload.note),
      cleanText(sessionUser.name),
      normalizeRole(sessionUser.role),
      nowText
    ]);

    return { success: true, message: 'บันทึกข้อมูลผู้ป่วยเรียบร้อยแล้ว', caseId };
  } catch (err) {
    return { success: false, message: 'บันทึกข้อมูลไม่สำเร็จ: ' + err.message };
  }
}

function getSurveillanceData() {
  try {
    ensureAppSheets();
    const ss = getAppSpreadsheet();
    const sheet = ss.getSheetByName(CFG.SHEET_CASES);
    const values = sheet.getDataRange().getValues();

    const areaCounts = {};
    CFG.AREAS.forEach(a => { areaCounts[a] = 0; });

    const diseaseCounts = {};
    const trendCounts = {};
    const cases = [];

    for (let i = 1; i < values.length; i++) {
      const r = values[i];
      if (!r || r.every(c => cleanText(c) === '')) continue;

      const caseId = cleanText(r[0]) || `CASE-${i}`;
      const notifiedDate = cleanText(r[1]).slice(0, 10);
      const onsetDate = cleanText(r[2]).slice(0, 10) || notifiedDate;
      const prefix = cleanText(r[3]);
      const patientName = cleanText(r[4]);
      const fullName = cleanText(r[5]) || ((prefix ? prefix + ' ' : '') + patientName);
      const age = cleanText(r[6]) || '-';
      const houseNo = cleanText(r[7]) || '-';
      const moo = cleanText(r[8]);
      const subdistrict = cleanText(r[9]) || 'หนองกุงศรี';
      const district = cleanText(r[10]) || 'หนองกุงศรี';
      const areaLabel = cleanText(r[11]) || `หมู่ ${moo} ต.${subdistrict}`;
      const disease = cleanText(r[12]) || 'ไม่ระบุโรค';
      const status = cleanText(r[13]) || 'กำลังสอบสวนโรค';
      const urgency = cleanText(r[14]) || 'ปกติ';
      const note = cleanText(r[15]);
      const reporterName = cleanText(r[16]) || '-';
      const reporterRole = cleanText(r[17]) || '-';

      if (!fullName && !disease) continue;

      cases.push({
        case_id: caseId,
        notified_date: notifiedDate,
        onset_date: onsetDate,
        prefix,
        patient_name: patientName,
        full_name: fullName,
        age,
        house_no: houseNo,
        moo,
        subdistrict,
        district,
        area_label: areaLabel,
        disease,
        status,
        urgency,
        note,
        reporter_name: reporterName,
        reporter_role: reporterRole
      });

      areaCounts[areaLabel] = (areaCounts[areaLabel] || 0) + 1;
      diseaseCounts[disease] = (diseaseCounts[disease] || 0) + 1;

      const tDate = notifiedDate || onsetDate;
      if (tDate) {
        trendCounts[tDate] = (trendCounts[tDate] || 0) + 1;
      }
    }

    const trendSeries = Object.keys(trendCounts)
      .sort()
      .map(d => ({ date: d, count: trendCounts[d] }));

    const areaSeries = CFG.AREAS.map(label => ({
      area: label,
      count: areaCounts[label] || 0
    }));

    return {
      totalCases: cases.length,
      areaSeries,
      diseaseCounts,
      trendSeries,
      cases: cases.reverse()
    };
  } catch (err) {
    return {
      totalCases: 0,
      areaSeries: CFG.AREAS.map(label => ({ area: label, count: 0 })),
      diseaseCounts: {},
      trendSeries: [],
      cases: [],
      error: err.message
    };
  }<!DOCTYPE html>
<html lang="th">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>เฝ้าระวังโรคระบาด PCU รพ.หนองกุงศรี (13 หมู่บ้าน)</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Thai:wght@300;400;500;600;700&display=swap" rel="stylesheet">
  <style>
    body {
      font-family: 'Noto Sans Thai', sans-serif;
      background-color: #eef5fc;
      color: #1e293b;
    }
    .ui-card {
      background: #ffffff;
      border-radius: 24px;
      border: 1px solid #dfeefb;
      box-shadow: 0 8px 24px rgba(2, 132, 199, 0.06);
    }
    .ui-hero {
      background: linear-gradient(135deg, #d7ecff 0%, #eaf5ff 55%, #dcfce7 100%);
      border-radius: 24px;
      border: 1px solid #c3e0fa;
    }
    .nav-btn.active {
      background-color: #dff0ff;
      color: #0369a1;
      font-weight: 700;
    }
    @media print {
      .no-print { display: none !important; }
      body { background: #ffffff !important; }
      .ui-card { box-shadow: none !important; border: 1px solid #cbd5e1 !important; }
    }
  </style>
</head>
<body class="min-h-screen flex flex-col">

  <!-- Top Bar -->
  <header class="no-print bg-white border-b border-sky-100 px-4 py-3 flex items-center justify-between sticky top-0 z-30">
    <div class="flex items-center gap-3">
      <button onclick="toggleSidebar()" class="lg:hidden px-2.5 py-1.5 rounded-xl bg-sky-50 text-sky-800 font-bold">☰</button>
      <div class="w-10 h-10 rounded-2xl bg-sky-600 text-white flex items-center justify-center font-bold text-lg">
        🩺
      </div>
      <div>
        <div class="font-bold text-sky-950 text-sm sm:text-base leading-tight">
          เฝ้าระวังโรคระบาด 13 หมู่บ้าน • PCU รพ.หนองกุงศรี
        </div>
        <div class="text-xs text-slate-500">
          กลุ่มงานบริการด้านปฐมภูมิและองค์รวม อ.หนองกุงศรี จ.กาฬสินธุ์
        </div>
      </div>
    </div>

    <div id="topAuthSlot" class="flex items-center gap-2"></div>
  </header>

  <div class="flex flex-1 max-w-[1440px] w-full mx-auto">
    <!-- Sidebar -->
    <aside id="sidebar" class="no-print hidden lg:flex flex-col w-64 shrink-0 p-4">
      <div class="ui-card p-4 flex flex-col justify-between h-full gap-4">
        <div class="space-y-1">
          <div class="text-xs font-bold text-slate-400 px-3 pb-1">เมนูระบบ</div>
          <button id="nav-dashboard" onclick="switchPage('dashboard')" class="nav-btn active w-full flex items-center gap-3 px-3 py-2.5 rounded-2xl text-sm text-slate-700 hover:bg-sky-50">
            <span>📊</span> <span>แนวโน้ม & พื้นที่เกิดโรค</span>
          </button>
          <button id="nav-entry" onclick="switchPage('entry')" class="nav-btn w-full flex items-center gap-3 px-3 py-2.5 rounded-2xl text-sm text-slate-700 hover:bg-sky-50">
            <span>📝</span> <span>กรอกข้อมูลผู้ป่วย</span>
          </button>
          <button id="nav-cases" onclick="switchPage('cases')" class="nav-btn w-full flex items-center gap-3 px-3 py-2.5 rounded-2xl text-sm text-slate-700 hover:bg-sky-50">
            <span>📋</span> <span>รายเคส & โหลด CSV</span>
          </button>
          <button id="nav-r506" onclick="switchPage('r506')" class="nav-btn w-full flex items-center gap-3 px-3 py-2.5 rounded-2xl text-sm text-slate-700 hover:bg-sky-50">
            <span>🖨️</span> <span>พิมพ์ใบ รง.506</span>
          </button>
        </div>

        <div class="p-3.5 rounded-2xl bg-sky-50/90 border border-sky-100 text-xs space-y-2">
          <div id="sideUserLabel" class="text-slate-600">สถานะ: ผู้เยี่ยมชม</div>
          <div id="sideLogoutBtnWrap"></div>
        </div>
      </div>
    </aside>

    <!-- Main Workspace -->
    <main class="flex-1 p-4 sm:p-6 space-y-6">

      <!-- หน้าแรก: แนวโน้มโรค + กราฟพื้นที่ 13 หมู่บ้าน + Login/สมัครสมาชิก -->
      <section id="page-dashboard" class="space-y-6">
        <div class="grid grid-cols-1 xl:grid-cols-12 gap-6">
          <div class="xl:col-span-8 space-y-6">
            <div class="ui-hero p-6 flex flex-col md:flex-row items-center justify-between gap-4">
              <div class="space-y-2">
                <span class="inline-block px-3 py-1 rounded-full text-xs font-semibold bg-white text-sky-800 border border-sky-200">
                  13 หมู่บ้าน • ต.หนองกุงศรี & ต.เสาเล้า อ.หนองกุงศรี จ.กาฬสินธุ์
                </span>
                <h1 class="text-2xl sm:text-3xl font-bold text-slate-900">
                  Dashboard เฝ้าระวังโรคระบาด
                </h1>
                <p class="text-sm text-slate-600">
                  แสดงแนวโน้มการระบาดและกราฟพื้นที่การเกิดโรคทั้ง 13 หมู่บ้าน พร้อมระบบสมัครสมาชิกและเข้าสู่ระบบแยกบทบาท เจ้าหน้าที่ PCU และ อสม.
                </p>
                <div class="pt-2 flex flex-wrap gap-2">
                  <button onclick="openAuth('login')" class="px-4 py-2 rounded-2xl bg-sky-600 hover:bg-sky-700 text-white text-sm font-bold">
                    เข้าสู่ระบบ
                  </button>
                  <button onclick="openAuth('register')" class="px-4 py-2 rounded-2xl bg-white hover:bg-sky-50 text-sky-800 border border-sky-200 text-sm font-bold">
                    สมัครสมาชิก
                  </button>
                </div>
              </div>
              <div class="text-6xl select-none">🛡️📊</div>
            </div>

            <!-- KPI Cards -->
            <div class="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <div class="ui-card p-4">
                <div class="text-xs text-slate-500">ผู้ป่วยทั้งหมด</div>
                <div id="kpiTotalCases" class="text-2xl font-bold text-sky-700 mt-1">0</div>
                <div class="text-[11px] text-slate-400 mt-1">ราย</div>
              </div>
              <div class="ui-card p-4">
                <div class="text-xs text-slate-500">หมู่บ้านที่พบโรค</div>
                <div id="kpiActiveAreas" class="text-2xl font-bold text-emerald-700 mt-1">0 / 13</div>
                <div class="text-[11px] text-slate-400 mt-1">หมู่บ้าน</div>
              </div>
              <div class="ui-card p-4">
                <div class="text-xs text-slate-500">โรคที่พบสูงสุด</div>
                <div id="kpiTopDisease" class="text-xs sm:text-sm font-bold text-rose-600 mt-2 line-clamp-2">-</div>
                <div class="text-[11px] text-slate-400 mt-1">อันดับ 1</div>
              </div>
              <div class="ui-card p-4">
                <div class="text-xs text-slate-500">ชนิดโรคที่พบ</div>
                <div id="kpiDiseaseCount" class="text-2xl font-bold text-indigo-700 mt-1">0</div>
                <div class="text-[11px] text-slate-400 mt-1">โรค</div>
              </div>
            </div>

            <!-- กราฟแนวโน้มโรค -->
            <div class="ui-card p-5">
              <div class="flex items-center justify-between mb-3">
                <div>
                  <h2 class="font-bold text-slate-800 text-base">📈 แนวโน้มการเกิดโรคระบาด</h2>
                  <p class="text-xs text-slate-500">กราฟแสดงแนวโน้มจำนวนผู้ป่วยตามวันที่ได้รับแจ้ง</p>
                </div>
                <button onclick="loadDashboard()" class="px-3 py-1.5 rounded-xl bg-sky-50 hover:bg-sky-100 text-sky-700 text-xs font-bold">
                  รีเฟรชข้อมูล
                </button>
              </div>
              <div class="h-64">
                <canvas id="trendChart"></canvas>
              </div>
            </div>

            <!-- กราฟพื้นที่การเกิดโรค (13 หมู่บ้าน) -->
            <div class="ui-card p-5">
              <div class="mb-3">
                <h2 class="font-bold text-slate-800 text-base">🗺️ กราฟพื้นที่การเกิดโรค (13 หมู่บ้าน)</h2>
                <p class="text-xs text-slate-500">จำนวนผู้ป่วยรายหมู่บ้านใน ต.หนองกุงศรี และ ต.เสาเล้า</p>
              </div>
              <div class="h-72">
                <canvas id="areaChart"></canvas>
              </div>
            </div>
          </div>

          <!-- Right Panel: Login / Register + 13 Villages -->
          <div class="xl:col-span-4 space-y-6">
            <div id="homeAuthCard" class="ui-card p-5 space-y-4"></div>

            <div class="ui-card p-5 space-y-3">
              <h3 class="font-bold text-slate-800 text-sm">📍 พื้นที่รับผิดชอบ 13 หมู่บ้าน</h3>
              <div class="p-3 rounded-2xl bg-sky-50/80 border border-sky-100 text-xs">
                <div class="font-bold text-sky-900 mb-1">ต.หนองกุงศรี (10 หมู่บ้าน)</div>
                <div class="text-slate-600">หมู่ 1, 2, 3, 4, 5, 6, 9, 10, 12, 13</div>
              </div>
              <div class="p-3 rounded-2xl bg-emerald-50/80 border border-emerald-100 text-xs">
                <div class="font-bold text-emerald-900 mb-1">ต.เสาเล้า (3 หมู่บ้าน)</div>
                <div class="text-slate-600">หมู่ 1, 9, 10</div>
              </div>
            </div>
          </div>
        </div>
      </section>

      <!-- หน้ากรอกข้อมูล (อสม. เห็นหน้านี้เท่านั้น + เจ้าหน้าที่ PCU ใช้ได้) -->
      <section id="page-entry" class="hidden">
        <div class="ui-card p-6 max-w-4xl">
          <div class="flex items-center justify-between border-b border-slate-100 pb-4 mb-5">
            <div>
              <h2 class="text-xl font-bold text-slate-800">📝 กรอกข้อมูลผู้ป่วยเฝ้าระวังโรค</h2>
              <p class="text-xs text-slate-500">กลุ่มงานบริการด้านปฐมภูมิและองค์รวม โรงพยาบาลหนองกุงศรี</p>
            </div>
            <span id="entryRoleTag" class="px-3 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800"></span>
          </div>

          <form id="caseForm" onsubmit="saveCase(event)" class="grid grid-cols-1 sm:grid-cols-2 gap-4 text-sm">
            <div>
              <label class="block text-xs font-bold text-slate-700 mb-1">วันที่ได้รับแจ้ง *</label>
              <input type="date" name="notified_date" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
            </div>

            <div>
              <label class="block text-xs font-bold text-slate-700 mb-1">วันที่เริ่มป่วย *</label>
              <input type="date" name="onset_date" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
            </div>

            <div class="grid grid-cols-3 gap-2">
              <div>
                <label class="block text-xs font-bold text-slate-700 mb-1">คำนำหน้า *</label>
                <select name="prefix" required class="w-full px-2.5 py-2 rounded-xl border border-slate-200">
                  <option value="">เลือก</option>
                  <option value="นาย">นาย</option>
                  <option value="นาง">นาง</option>
                  <option value="น.ส.">น.ส.</option>
                  <option value="ด.ช.">ด.ช.</option>
                  <option value="ด.ญ.">ด.ญ.</option>
                </select>
              </div>
              <div class="col-span-2">
                <label class="block text-xs font-bold text-slate-700 mb-1">ชื่อ - สกุล *</label>
                <input type="text" name="patient_name" required placeholder="กรอกชื่อ-สกุล" class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
              </div>
            </div>

            <div class="grid grid-cols-2 gap-3">
              <div>
                <label class="block text-xs font-bold text-slate-700 mb-1">อายุ (ปี) *</label>
                <input type="number" name="age" min="0" max="125" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
              </div>
              <div>
                <label class="block text-xs font-bold text-slate-700 mb-1">บ้านเลขที่ *</label>
                <input type="text" name="house_no" required placeholder="เช่น 55/1" class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
              </div>
            </div>

            <div>
              <label class="block text-xs font-bold text-slate-700 mb-1">ตำบล *</label>
              <select id="entrySub" name="subdistrict" onchange="updateMooList()" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
                <option value="หนองกุงศรี">ต.หนองกุงศรี</option>
                <option value="เสาเล้า">ต.เสาเล้า</option>
              </select>
            </div>

            <div>
              <label class="block text-xs font-bold text-slate-700 mb-1">หมู่ที่ (13 หมู่บ้าน) *</label>
              <select id="entryMoo" name="moo" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200"></select>
            </div>

            <div class="sm:col-span-2">
              <label class="block text-xs font-bold text-slate-700 mb-1">โรคที่พบ (รายการโรคติดต่อที่ต้องเฝ้าระวังตามภาพที่ 2) *</label>
              <select id="entryDisease" name="disease" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
                <option value="">-- เลือกโรคที่พบ --</option>
              </select>
            </div>

            <div>
              <label class="block text-xs font-bold text-slate-700 mb-1">สถานะการสอบสวนโรค</label>
              <select name="status" class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
                <option value="กำลังสอบสวนโรค">กำลังสอบสวนโรค</option>
                <option value="สอบสวนแล้ว">สอบสวนแล้ว</option>
                <option value="ควบคุมโรคได้แล้ว">ควบคุมโรคได้แล้ว</option>
              </select>
            </div>

            <div>
              <label class="block text-xs font-bold text-slate-700 mb-1">ระดับความเร่งด่วน</label>
              <select name="urgency" class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
                <option value="ปกติ">ปกติ</option>
                <option value="เร่งด่วน (แจ้ง SRRT)">เร่งด่วน (แจ้ง SRRT)</option>
              </select>
            </div>

            <div class="sm:col-span-2">
              <label class="block text-xs font-bold text-slate-700 mb-1">แนวทางดำเนินการ / หมายเหตุ</label>
              <textarea name="note" rows="2" class="w-full px-3.5 py-2 rounded-xl border border-slate-200"></textarea>
            </div>

            <div class="sm:col-span-2 flex justify-end gap-2 pt-2">
              <button type="submit" id="btnSaveCase" class="px-6 py-2.5 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-bold">
                บันทึกข้อมูล
              </button>
            </div>
          </form>
        </div>
      </section>

      <!-- หน้าทะเบียนรายเคส + โหลด CSV + พิมพ์รายเคส (เจ้าหน้าที่ PCU) -->
      <section id="page-cases" class="hidden">
        <div class="ui-card p-5 space-y-4">
          <div class="no-print flex flex-col sm:flex-row sm:items-center justify-between gap-3 border-b border-slate-100 pb-4">
            <div>
              <h2 class="text-xl font-bold text-slate-800">📋 ทะเบียนผู้ป่วยรายเคส & โหลด CSV</h2>
              <p class="text-xs text-slate-500">สิทธิ์เจ้าหน้าที่ PCU</p>
            </div>
            <div class="flex flex-wrap gap-2">
              <button onclick="exportCSV()" class="px-4 py-2 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold">
                ⬇️ โหลด CSV
              </button>
              <button onclick="switchPage('r506')" class="px-4 py-2 rounded-2xl bg-sky-600 hover:bg-sky-700 text-white text-xs font-bold">
                🖨️ พิมพ์ใบ รง.506
              </button>
            </div>
          </div>

          <div class="no-print flex flex-col sm:flex-row gap-3">
            <input id="searchBox" oninput="renderCasesList()" type="text" placeholder="ค้นหาชื่อ-สกุล บ้านเลขที่ โรค หรือหมู่บ้าน..." class="flex-1 px-4 py-2 rounded-xl border border-slate-200 text-sm">
            <select id="areaFilter" onchange="renderCasesList()" class="px-3.5 py-2 rounded-xl border border-slate-200 text-sm">
              <option value="">ทุกหมู่บ้าน (13 หมู่บ้าน)</option>
            </select>
          </div>

          <div class="overflow-x-auto">
            <table class="w-full text-left border-collapse text-xs sm:text-sm">
              <thead>
                <tr class="bg-sky-50 text-sky-950 border-b border-sky-100">
                  <th class="p-3">วันที่ได้รับแจ้ง</th>
                  <th class="p-3">ชื่อ-สกุล</th>
                  <th class="p-3">บ้านเลขที่</th>
                  <th class="p-3">พื้นที่</th>
                  <th class="p-3">โรคที่พบ</th>
                  <th class="p-3 text-center no-print">พิมพ์รายเคส</th>
                </tr>
              </thead>
              <tbody id="casesTableBody" class="divide-y divide-slate-100"></tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- หน้าพิมพ์ใบ รง.506 ตามกรมอนามัย (เจ้าหน้าที่ PCU) -->
      <section id="page-r506" class="hidden">
        <div class="ui-card p-6 space-y-5">
          <div class="no-print flex items-center justify-between border-b border-slate-200 pb-4">
            <div>
              <h2 class="text-xl font-bold text-slate-800">🖨️ แบบรายงาน รง.506 (ตามแนวทางกรมอนามัย)</h2>
              <p class="text-xs text-slate-500">กลุ่มงานบริการด้านปฐมภูมิและองค์รวม โรงพยาบาลหนองกุงศรี จ.กาฬสินธุ์</p>
            </div>
            <button onclick="window.print()" class="px-4 py-2 rounded-2xl bg-sky-600 hover:bg-sky-700 text-white text-xs font-bold">
              🖨️ พิมพ์ใบ รง.506
            </button>
          </div>

          <div class="text-center space-y-1 border-b border-slate-200 pb-4">
            <div class="text-lg font-bold text-slate-900">แบบรายงานการเฝ้าระวังโรค (รง.506)</div>
            <div class="text-sm text-slate-700">หน่วยบริการ: กลุ่มงานบริการด้านปฐมภูมิและองค์รวม โรงพยาบาลหนองกุงศรี อ.หนองกุงศรี จ.กาฬสินธุ์</div>
            <div class="text-xs text-slate-600">เขตรับผิดชอบ 13 หมู่บ้าน: หมู่ 1,2,3,4,5,6,9,10,12,13 ต.หนองกุงศรี และ หมู่ 1,9,10 ต.เสาเล้า</div>
          </div>

          <div class="overflow-x-auto">
            <table class="w-full border-collapse border border-slate-300 text-xs sm:text-sm">
              <thead>
                <tr class="bg-slate-100 text-slate-900">
                  <th class="border border-slate-300 p-2 text-center w-14">ลำดับ</th>
                  <th class="border border-slate-300 p-2 text-left">โรคติดต่อที่ต้องเฝ้าระวัง</th>
                  <th class="border border-slate-300 p-2 text-center w-28">จำนวน (ราย)</th>
                  <th class="border border-slate-300 p-2 text-center w-28">ร้อยละ (%)</th>
                  <th class="border border-slate-300 p-2 text-left">หมายเหตุ</th>
                </tr>
              </thead>
              <tbody id="r506TableBody"></tbody>
            </table>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-2 gap-6 pt-6 text-xs text-slate-700">
            <div class="text-center space-y-1">
              <div>ลงชื่อผู้จัดทำรายงาน .................................................</div>
              <div id="r506Maker">(.................................................)</div>
              <div>เจ้าหน้าที่ผู้รับผิดชอบงานระบาดวิทยา PCU รพ.หนองกุงศรี</div>
            </div>
            <div class="text-center space-y-1">
              <div>ลงชื่อผู้รับรองรายงาน .................................................</div>
              <div>(.................................................)</div>
              <div>หัวหน้ากลุ่มงานบริการด้านปฐมภูมิและองค์รวม</div>
            </div>
          </div>
        </div>
      </section>

    </main>
  </div>

  <!-- Modal เข้าสู่ระบบ / สมัครสมาชิก -->
  <div id="authModal" class="no-print fixed inset-0 bg-slate-900/45 hidden items-center justify-center p-4 z-50">
    <div class="ui-card w-full max-w-md p-6 space-y-4 relative">
      <button onclick="closeAuth()" class="absolute top-4 right-4 text-slate-400 hover:text-slate-700 font-bold">✕</button>

      <div class="flex gap-2 bg-sky-50 p-1 rounded-2xl">
        <button id="btnTabLogin" onclick="switchAuthTab('login')" class="flex-1 py-2 rounded-xl text-sm font-bold bg-white text-sky-800">
          เข้าสู่ระบบ
        </button>
        <button id="btnTabRegister" onclick="switchAuthTab('register')" class="flex-1 py-2 rounded-xl text-sm font-bold text-slate-600">
          สมัครสมาชิก
        </button>
      </div>

      <form id="loginForm" onsubmit="submitLogin(event)" class="space-y-3 text-sm">
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">ชื่อผู้ใช้ (Username)</label>
          <input type="text" name="username" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">รหัสผ่าน (Password)</label>
          <input type="password" name="password" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
        </div>
        <div id="loginErrorBox" class="text-xs text-rose-600 font-semibold hidden"></div>
        <button type="submit" id="btnDoLogin" class="w-full py-2.5 rounded-2xl bg-sky-600 hover:bg-sky-700 text-white font-bold">
          เข้าสู่ระบบ
        </button>
      </form>

      <form id="registerForm" onsubmit="submitRegister(event)" class="hidden space-y-3 text-sm">
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">ชื่อ - สกุล *</label>
          <input type="text" name="fullname" required placeholder="กรอกชื่อ-สกุล" class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">บทบาท *</label>
          <select name="role" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
            <option value="อสม.">อสม. (เห็นเฉพาะหน้ากรอกข้อมูล)</option>
            <option value="เจ้าหน้าที่ PCU">เจ้าหน้าที่ PCU (ทำได้ทุกอย่าง / CSV / รง.506 / พิมพ์)</option>
          </select>
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">หมู่บ้านรับผิดชอบ (13 หมู่บ้าน)</label>
          <select id="regVillageSelect" name="village" class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
            <option value="">-- เลือกหมู่บ้าน --</option>
          </select>
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">ชื่อผู้ใช้ (Username) *</label>
          <input type="text" name="username" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">รหัสผ่าน (Password) *</label>
          <input type="text" name="password" required class="w-full px-3.5 py-2 rounded-xl border border-slate-200">
        </div>
        <div id="regStatusBox" class="text-xs font-semibold hidden"></div>
        <button type="submit" id="btnDoRegister" class="w-full py-2.5 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold">
          สมัครสมาชิก
        </button>
      </form>
    </div>
  </div>

  <!-- Modal พิมพ์รายเคส -->
  <div id="printCaseModal" class="fixed inset-0 bg-slate-900/45 hidden items-center justify-center p-4 z-50">
    <div class="ui-card w-full max-w-xl p-6 space-y-4">
      <div class="no-print flex items-center justify-between border-b border-slate-100 pb-3">
        <h3 class="font-bold text-slate-800">🖨️ ใบพิมพ์ข้อมูลผู้ป่วยรายเคส</h3>
        <div class="flex gap-2">
          <button onclick="window.print()" class="px-3.5 py-1.5 rounded-xl bg-sky-600 text-white text-xs font-bold">พิมพ์หน้านี้</button>
          <button onclick="closePrintCaseModal()" class="px-3.5 py-1.5 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold">ปิด</button>
        </div>
      </div>
      <div id="printCaseBody" class="text-sm text-slate-700 space-y-2"></div>
    </div>
  </div>

  <script>
    const MOO_CONFIG = {
      'หนองกุงศรี': ['1', '2', '3', '4', '5', '6', '9', '10', '12', '13'],
      'เสาเล้า': ['1', '9', '10']
    };

    const AREAS_13 = [
      'หมู่ 1 ต.หนองกุงศรี', 'หมู่ 2 ต.หนองกุงศรี', 'หมู่ 3 ต.หนองกุงศรี',
      'หมู่ 4 ต.หนองกุงศรี', 'หมู่ 5 ต.หนองกุงศรี', 'หมู่ 6 ต.หนองกุงศรี',
      'หมู่ 9 ต.หนองกุงศรี', 'หมู่ 10 ต.หนองกุงศรี', 'หมู่ 12 ต.หนองกุงศรี',
      'หมู่ 13 ต.หนองกุงศรี', 'หมู่ 1 ต.เสาเล้า', 'หมู่ 9 ต.เสาเล้า',
      'หมู่ 10 ต.เสาเล้า'
    ];

    // รายการโรคติดต่อที่ต้องเฝ้าระวังตามประกาศกระทรวงสาธารณสุข (61 โรคตามภาพที่ 2)
    const DISEASE_OPTIONS = [
      'กามโรคของต่อมและท่อน้ำเหลือง',
      'การติดเชื้อในโรงพยาบาล',
      'ไข้กาฬหลังแอ่น',
      'ไข้ดำแดง',
      'ไข้เด็งกี่',
      'ไข้ปวดข้อยุงลาย',
      'ไข้มาลาเรีย',
      'ไข้ไม่ทราบสาเหตุ',
      'ไข้สมองอักเสบชนิดญี่ปุ่น',
      'ไข้สมองอักเสบไม่ระบุเชื้อสาเหตุ',
      'ไข้หวัดนก',
      'ไข้หวัดใหญ่',
      'ไข้หัด',
      'ไข้หัดเยอรมัน',
      'ไข้เอนเทอริค',
      'ไข้เอนเทอโรไวรัส',
      'คอตีบ',
      'คางทูม',
      'ซิฟิลิส',
      'บาดทะยัก',
      'โปลิโอ',
      'แผลริมอ่อน',
      'พยาธิทริคิเนลลา',
      'พยาธิใบไม้ตับ',
      'เมลิออยโดสิส',
      'เยื่อหุ้มสมองอักเสบจากพยาธิ',
      'เยื่อหุ้มสมองอักเสบไม่ระบุเชื้อสาเหตุ',
      'เริมของอวัยวะสืบพันธุ์และทวารหนัก',
      'โรคตับอักเสบจากเชื้อไวรัส ชนิด เอ บี ซี ดี และ อี',
      'โรคตาแดงจากไวรัส',
      'โรคติดเชื้อไวรัสซิกา',
      'โรคติดเชื้อสเตร็ปโตค็อกคัสซูอิส',
      'โรคเท้าช้าง',
      'โรคบรูเซลโลสิส',
      'โรคปอดอักเสบ',
      'โรคพิษสุนัขบ้า',
      'โรคมือเท้าปาก',
      'โรคเรื้อน',
      'โรคลิชมาเนีย',
      'โรคเลปโตสไปโรสิส',
      'โรคสครับไทฟัส',
      'โรคสุกใส หรืออีสุกอีใส',
      'โรคอัมพาตกล้ามเนื้ออ่อนปวกเปียกเฉียบพลัน',
      'โรคอุจจาระร่วงเฉียบพลัน',
      'โรคเอดส์',
      'โรคแอนแทรกซ์',
      'วัณโรค',
      'ไวรัสตับอักเสบไม่ระบุเชื้อสาเหตุ',
      'หนองใน',
      'หนองในเทียม',
      'หูดอวัยวะเพศและทวารหนัก',
      'อหิวาตกโรค',
      'อาการภายหลังได้รับการสร้างเสริมภูมิคุ้มกันโรค',
      'อาหารเป็นพิษ',
      'ไอกรน',
      'โรคฝีดาษวานรหรือโรคฝีดาษลิง',
      'โรคติดเชื้อไวรัสโคโรนา 2019 หรือโรคโควิด 19',
      'โรคลีเจียนแนร์',
      'ไข้ร่วมกับภาวะเกล็ดเลือดต่ำชนิดรุนแรง',
      'โรคติดเชื้อไวรัสทางเดินหายใจจากเชื้ออาร์เอสวี',
      'โรคงูสวัด'
    ];

    let currentUser = null;
    let dashData = { totalCases: 0, areaSeries: [], diseaseCounts: {}, trendSeries: [], cases: [] };
    let trendChartObj = null;
    let areaChartObj = null;

    document.addEventListener('DOMContentLoaded', () => {
      initUI();
      const todayStr = new Date().toISOString().slice(0, 10);
      document.querySelectorAll('input[type="date"]').forEach(el => { if (!el.value) el.value = todayStr; });

      try {
        const saved = sessionStorage.getItem('nks_pcu_user');
        if (saved) currentUser = JSON.parse(saved);
      } catch (e) {}

      renderPermissions();
      loadDashboard();
    });

    function initUI() {
      updateMooList();

      const diseaseSelect = document.getElementById('entryDisease');
      DISEASE_OPTIONS.forEach((dName, idx) => {
        const opt = document.createElement('option');
        opt.value = dName;
        opt.textContent = `${idx + 1}. ${dName}`;
        diseaseSelect.appendChild(opt);
      });

      const areaFilter = document.getElementById('areaFilter');
      const regVillage = document.getElementById('regVillageSelect');
      AREAS_13.forEach(area => {
        const o1 = document.createElement('option');
        o1.value = area;
        o1.textContent = area;
        areaFilter.appendChild(o1);

        const o2 = document.createElement('option');
        o2.value = area;
        o2.textContent = area;
        regVillage.appendChild(o2);
      });
    }

    function updateMooList() {
      const sub = document.getElementById('entrySub').value;
      const mooSel = document.getElementById('entryMoo');
      mooSel.innerHTML = '';
      (MOO_CONFIG[sub] || []).forEach(m => {
        const opt = document.createElement('option');
        opt.value = m;
        opt.textContent = `หมู่ ${m}`;
        mooSel.appendChild(opt);
      });
    }

    function setSession(userObj) {
      currentUser = userObj;
      try {
        if (userObj) sessionStorage.setItem('nks_pcu_user', JSON.stringify(userObj));
        else sessionStorage.removeItem('nks_pcu_user');
      } catch (e) {}
      renderPermissions();
      if (userObj && userObj.role === 'อสม.') {
        switchPage('entry');
      } else {
        switchPage('dashboard');
      }
    }

    function logoutUser() {
      setSession(null);
      alert('ออกจากระบบเรียบร้อยแล้ว');
    }

    function renderPermissions() {
      const topSlot = document.getElementById('topAuthSlot');
      const sideLabel = document.getElementById('sideUserLabel');
      const sideLogout = document.getElementById('sideLogoutBtnWrap');
      const homeAuthCard = document.getElementById('homeAuthCard');
      const entryTag = document.getElementById('entryRoleTag');

      const navDash = document.getElementById('nav-dashboard');
      const navEntry = document.getElementById('nav-entry');
      const navCases = document.getElementById('nav-cases');
      const navR506 = document.getElementById('nav-r506');

      if (!currentUser) {
        navDash.classList.remove('hidden');
        navEntry.classList.add('hidden');
        navCases.classList.add('hidden');
        navR506.classList.add('hidden');

        topSlot.innerHTML = `
          <button onclick="openAuth('login')" class="px-3.5 py-1.5 rounded-xl bg-sky-600 text-white text-xs font-bold">เข้าสู่ระบบ</button>
          <button onclick="openAuth('register')" class="px-3.5 py-1.5 rounded-xl bg-sky-50 text-sky-800 border border-sky-200 text-xs font-bold">สมัครสมาชิก</button>
        `;

        sideLabel.innerHTML = 'สถานะ: ผู้เยี่ยมชม (ดูกราฟหน้าแรก)';
        sideLogout.innerHTML = `<button onclick="openAuth('login')" class="w-full py-1.5 rounded-xl bg-sky-600 text-white text-xs font-bold">เข้าสู่ระบบ</button>`;

        homeAuthCard.innerHTML = `
          <h2 class="text-lg font-bold text-slate-800">🔐 เข้าสู่ระบบ / สมัครสมาชิก</h2>
          <p class="text-xs text-slate-500">เลือกบทบาทเป็น <b>เจ้าหน้าที่ PCU</b> หรือ <b>อสม.</b></p>
          <div class="space-y-2.5">
            <button onclick="openAuth('login')" class="w-full py-2.5 rounded-2xl bg-sky-600 hover:bg-sky-700 text-white text-sm font-bold">
              เข้าสู่ระบบ
            </button>
            <button onclick="openAuth('register')" class="w-full py-2.5 rounded-2xl bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 text-sm font-bold">
              สมัครสมาชิก
            </button>
          </div>
          <div class="pt-3 border-t border-slate-100 text-xs text-slate-500 space-y-1">
            <div>• <b>อสม.:</b> เห็นเฉพาะหน้ากรอกข้อมูล</div>
            <div>• <b>เจ้าหน้าที่ PCU:</b> ทำได้ทุกอย่าง โหลด CSV พิมพ์ รง.506 และพิมพ์รายเคส</div>
          </div>
        `;
      } else if (currentUser.role === 'อสม.') {
        navDash.classList.add('hidden');
        navEntry.classList.remove('hidden');
        navCases.classList.add('hidden');
        navR506.classList.add('hidden');
        entryTag.textContent = `อสม.: ${currentUser.name}`;

        topSlot.innerHTML = `
          <span class="px-3 py-1.5 rounded-xl bg-emerald-100 text-emerald-900 text-xs font-bold">อสม.: ${esc(currentUser.name)}</span>
          <button onclick="logoutUser()" class="px-3.5 py-1.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold">ออกจากระบบ</button>
        `;

        sideLabel.innerHTML = `<b>${esc(currentUser.name)}</b><br><span class="text-emerald-700">บทบาท: อสม. (หน้ากรอกข้อมูล)</span>`;
        sideLogout.innerHTML = `<button onclick="logoutUser()" class="w-full py-1.5 rounded-xl bg-rose-600 text-white text-xs font-bold">ออกจากระบบ</button>`;

        homeAuthCard.innerHTML = `
          <div class="font-bold text-slate-800">${esc(currentUser.name)}</div>
          <div class="text-xs text-emerald-700">บทบาท: อสม.</div>
          <button onclick="logoutUser()" class="w-full py-2 rounded-xl bg-rose-600 text-white text-xs font-bold">ออกจากระบบ</button>
        `;
      } else {
        navDash.classList.remove('hidden');
        navEntry.classList.remove('hidden');
        navCases.classList.remove('hidden');
        navR506.classList.remove('hidden');
        entryTag.textContent = `เจ้าหน้าที่ PCU: ${currentUser.name}`;
        document.getElementById('r506Maker').textContent = `(${currentUser.name})`;

        topSlot.innerHTML = `
          <span class="px-3 py-1.5 rounded-xl bg-sky-100 text-sky-950 text-xs font-bold">เจ้าหน้าที่ PCU: ${esc(currentUser.name)}</span>
          <button onclick="logoutUser()" class="px-3.5 py-1.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold">ออกจากระบบ</button>
        `;

        sideLabel.innerHTML = `<b>${esc(currentUser.name)}</b><br><span class="text-sky-700">บทบาท: เจ้าหน้าที่ PCU</span>`;
        sideLogout.innerHTML = `<button onclick="logoutUser()" class="w-full py-1.5 rounded-xl bg-rose-600 text-white text-xs font-bold">ออกจากระบบ</button>`;

        homeAuthCard.innerHTML = `
          <div class="p-3 rounded-2xl bg-sky-50 border border-sky-100">
            <div class="text-xs text-sky-700 font-bold">เข้าสู่ระบบแล้ว</div>
            <div class="text-base font-bold text-slate-800">${esc(currentUser.name)}</div>
            <div class="text-xs text-slate-600">บทบาท: เจ้าหน้าที่ PCU</div>
          </div>
          <div class="grid grid-cols-2 gap-2">
            <button onclick="exportCSV()" class="py-2 px-3 rounded-xl bg-emerald-600 text-white text-xs font-bold">โหลด CSV</button>
            <button onclick="switchPage('r506')" class="py-2 px-3 rounded-xl bg-sky-600 text-white text-xs font-bold">พิมพ์ใบ รง.506</button>
          </div>
          <button onclick="logoutUser()" class="w-full py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-xs font-bold">
            ออกจากระบบ
          </button>
        `;
      }
    }

    function switchPage(pageName) {
      if (currentUser && currentUser.role === 'อสม.' && pageName !== 'entry') {
        pageName = 'entry';
      }
      if (!currentUser && (pageName === 'cases' || pageName === 'r506')) {
        openAuth('login');
        return;
      }
      if (currentUser && currentUser.role !== 'เจ้าหน้าที่ PCU' && (pageName === 'cases' || pageName === 'r506')) {
        alert('เมนูนี้สำหรับเจ้าหน้าที่ PCU เท่านั้น');
        return;
      }

      ['dashboard', 'entry', 'cases', 'r506'].forEach(p => {
        document.getElementById(`page-${p}`).classList.toggle('hidden', p !== pageName);
        const btn = document.getElementById(`nav-${p}`);
        if (btn) btn.classList.toggle('active', p === pageName);
      });

      if (pageName === 'cases') renderCasesList();
      if (pageName === 'r506') renderR506();
    }

    function toggleSidebar() {
      const sb = document.getElementById('sidebar');
      sb.classList.toggle('hidden');
      sb.classList.toggle('fixed');
      sb.classList.toggle('inset-y-14');
      sb.classList.toggle('left-0');
      sb.classList.toggle('z-40');
    }

    function openAuth(tab = 'login') {
      document.getElementById('authModal').classList.remove('hidden');
      document.getElementById('authModal').classList.add('flex');
      switchAuthTab(tab);
    }

    function closeAuth() {
      document.getElementById('authModal').classList.add('hidden');
      document.getElementById('authModal').classList.remove('flex');
    }

    function switchAuthTab(tab) {
      const isLogin = tab === 'login';
      document.getElementById('loginForm').classList.toggle('hidden', !isLogin);
      document.getElementById('registerForm').classList.toggle('hidden', isLogin);
      document.getElementById('btnTabLogin').className = isLogin
        ? 'flex-1 py-2 rounded-xl text-sm font-bold bg-white text-sky-800'
        : 'flex-1 py-2 rounded-xl text-sm font-bold text-slate-600';
      document.getElementById('btnTabRegister').className = !isLogin
        ? 'flex-1 py-2 rounded-xl text-sm font-bold bg-white text-sky-800'
        : 'flex-1 py-2 rounded-xl text-sm font-bold text-slate-600';
    }

    function submitRegister(e) {
      e.preventDefault();
      const payload = Object.fromEntries(new FormData(e.target).entries());
      const btn = document.getElementById('btnDoRegister');
      const box = document.getElementById('regStatusBox');
      btn.disabled = true;
      btn.textContent = 'กำลังสมัครสมาชิก...';
      box.classList.add('hidden');

      google.script.run
        .withSuccessHandler(res => {
          btn.disabled = false;
          btn.textContent = 'สมัครสมาชิก';
          box.textContent = res.message;
          box.className = 'text-xs font-semibold ' + (res.success ? 'text-emerald-600' : 'text-rose-600');
          box.classList.remove('hidden');
          if (res.success) {
            const u = payload.username;
            const p = payload.password;
            e.target.reset();
            setTimeout(() => {
              switchAuthTab('login');
              document.querySelector('#loginForm input[name="username"]').value = u;
              document.querySelector('#loginForm input[name="password"]').value = p;
            }, 600);
          }
        })
        .withFailureHandler(err => {
          btn.disabled = false;
          btn.textContent = 'สมัครสมาชิก';
          box.textContent = 'เกิดข้อผิดพลาด: ' + err.message;
          box.className = 'text-xs font-semibold text-rose-600';
          box.classList.remove('hidden');
        })
        .registerUser(payload);
    }

    function submitLogin(e) {
      e.preventDefault();
      const fd = new FormData(e.target);
      const u = fd.get('username');
      const p = fd.get('password');
      const btn = document.getElementById('btnDoLogin');
      const errBox = document.getElementById('loginErrorBox');
      btn.disabled = true;
      btn.textContent = 'กำลังเข้าสู่ระบบ...';
      errBox.classList.add('hidden');

      google.script.run
        .withSuccessHandler(res => {
          btn.disabled = false;
          btn.textContent = 'เข้าสู่ระบบ';
          if (res.success && res.user) {
            closeAuth();
            setSession(res.user);
          } else {
            errBox.textContent = res.message || 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง';
            errBox.classList.remove('hidden');
          }
        })
        .withFailureHandler(err => {
          btn.disabled = false;
          btn.textContent = 'เข้าสู่ระบบ';
          errBox.textContent = 'เชื่อมต่อระบบไม่สำเร็จ: ' + err.message;
          errBox.classList.remove('hidden');
        })
        .loginUser(u, p);
    }

    function saveCase(e) {
      e.preventDefault();
      if (!currentUser) {
        openAuth('login');
        return;
      }
      const payload = Object.fromEntries(new FormData(e.target).entries());
      const btn = document.getElementById('btnSaveCase');
      btn.disabled = true;
      btn.textContent = 'กำลังบันทึก...';

      google.script.run
        .withSuccessHandler(res => {
          btn.disabled = false;
          btn.textContent = 'บันทึกข้อมูล';
          alert(res.message + (res.caseId ? ` (${res.caseId})` : ''));
          if (res.success) {
            e.target.reset();
            updateMooList();
            loadDashboard();
          }
        })
        .withFailureHandler(err => {
          btn.disabled = false;
          btn.textContent = 'บันทึกข้อมูล';
          alert('บันทึกไม่สำเร็จ: ' + err.message);
        })
        .addCaseRecord(payload, currentUser);
    }

    function loadDashboard() {
      google.script.run
        .withSuccessHandler(res => {
          dashData = res || { totalCases: 0, areaSeries: [], diseaseCounts: {}, trendSeries: [], cases: [] };
          renderKPI();
          renderCharts();
          renderCasesList();
          renderR506();
        })
        .withFailureHandler(err => console.error(err))
        .getSurveillanceData();
    }

    function renderKPI() {
      document.getElementById('kpiTotalCases').textContent = dashData.totalCases || 0;
      const activeCount = (dashData.areaSeries || []).filter(x => x.count > 0).length;
      document.getElementById('kpiActiveAreas').textContent = `${activeCount} / 13`;

      const sorted = Object.entries(dashData.diseaseCounts || {}).sort((a, b) => b[1] - a[1]);
      document.getElementById('kpiTopDisease').textContent = sorted.length ? `${sorted[0][0]} (${sorted[0][1]})` : '-';
      document.getElementById('kpiDiseaseCount').textContent = sorted.length;
    }

    function renderCharts() {
      const tCtx = document.getElementById('trendChart').getContext('2d');
      const aCtx = document.getElementById('areaChart').getContext('2d');

      const tLabels = (dashData.trendSeries || []).map(x => x.date);
      const tVals = (dashData.trendSeries || []).map(x => x.count);

      if (trendChartObj) trendChartObj.destroy();
      trendChartObj = new Chart(tCtx, {
        type: 'line',
        data: {
          labels: tLabels.length ? tLabels : ['ยังไม่มีข้อมูล'],
          datasets: [{
            label: 'จำนวนผู้ป่วย (ราย)',
            data: tVals.length ? tVals : [0],
            borderColor: '#0284c7',
            backgroundColor: 'rgba(2, 132, 199, 0.14)',
            fill: true,
            tension: 0.35,
            pointRadius: 4
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: { y: { beginAtZero: true, ticks: { precision: 0 } } }
        }
      });

      const aLabels = (dashData.areaSeries || []).map(x => x.area);
      const aVals = (dashData.areaSeries || []).map(x => x.count);

      if (areaChartObj) areaChartObj.destroy();
      areaChartObj = new Chart(aCtx, {
        type: 'bar',
        data: {
          labels: aLabels,
          datasets: [{
            label: 'จำนวนผู้ป่วยรายหมู่บ้าน (ราย)',
            data: aVals,
            backgroundColor: '#38bdf8',
            borderRadius: 10
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: { y: { beginAtZero: true, ticks: { precision: 0 } } }
        }
      });
    }

    function renderCasesList() {
      const tbody = document.getElementById('casesTableBody');
      const q = (document.getElementById('searchBox')?.value || '').trim().toLowerCase();
      const areaSel = document.getElementById('areaFilter')?.value || '';

      const items = (dashData.cases || []).filter(item => {
        const okArea = !areaSel || item.area_label === areaSel;
        const blob = `${item.full_name} ${item.house_no} ${item.disease} ${item.area_label}`.toLowerCase();
        const okQ = !q || blob.includes(q);
        return okArea && okQ;
      });

      if (!items.length) {
        tbody.innerHTML = `<tr><td colspan="6" class="p-6 text-center text-slate-400">ไม่พบข้อมูลผู้ป่วย</td></tr>`;
        return;
      }

      tbody.innerHTML = items.map(c => `
        <tr class="hover:bg-sky-50/40">
          <td class="p-3 whitespace-nowrap">${esc(c.notified_date)}</td>
          <td class="p-3 font-semibold text-slate-800">${esc(c.full_name)}</td>
          <td class="p-3">${esc(c.house_no)}</td>
          <td class="p-3">${esc(c.area_label)}</td>
          <td class="p-3"><span class="px-2.5 py-1 rounded-full bg-sky-100 text-sky-800 text-xs font-semibold">${esc(c.disease)}</span></td>
          <td class="p-3 text-center no-print">
            <button onclick='openPrintCaseModal(${JSON.stringify(c)})' class="px-3 py-1 rounded-xl bg-sky-50 hover:bg-sky-100 text-sky-800 text-xs font-bold">
              🖨️ พิมพ์รายเคส
            </button>
          </td>
        </tr>
      `).join('');
    }

    function openPrintCaseModal(c) {
      document.getElementById('printCaseBody').innerHTML = `
        <div class="border-b border-slate-200 pb-2 text-center">
          <div class="font-bold text-base text-slate-900">ใบสรุปข้อมูลผู้ป่วยเฝ้าระวังโรคระบาด</div>
          <div class="text-xs text-slate-500">กลุ่มงานบริการด้านปฐมภูมิและองค์รวม โรงพยาบาลหนองกุงศรี จ.กาฬสินธุ์</div>
        </div>
        <div class="grid grid-cols-2 gap-2 pt-2 text-xs sm:text-sm">
          <div><b>รหัสเคส:</b> ${esc(c.case_id)}</div>
          <div><b>วันที่ได้รับแจ้ง:</b> ${esc(c.notified_date)}</div>
          <div class="col-span-2"><b>ชื่อ-สกุล:</b> ${esc(c.full_name)}</div>
          <div><b>อายุ:</b> ${esc(String(c.age))} ปี</div>
          <div><b>บ้านเลขที่:</b> ${esc(c.house_no)}</div>
          <div class="col-span-2"><b>พื้นที่:</b> ${esc(c.area_label)} อ.${esc(c.district)} จ.กาฬสินธุ์</div>
          <div class="col-span-2"><b>โรคที่พบ:</b> ${esc(c.disease)}</div>
          <div><b>วันที่เริ่มป่วย:</b> ${esc(c.onset_date)}</div>
          <div><b>สถานะ:</b> ${esc(c.status)}</div>
          <div class="col-span-2"><b>แนวทางดำเนินการ:</b> ${esc(c.note || '-')}</div>
          <div class="col-span-2 text-xs text-slate-500 pt-2">ผู้บันทึก: ${esc(c.reporter_name)} (${esc(c.reporter_role)})</div>
        </div>
      `;
      document.getElementById('printCaseModal').classList.remove('hidden');
      document.getElementById('printCaseModal').classList.add('flex');
    }

    function closePrintCaseModal() {
      document.getElementById('printCaseModal').classList.add('hidden');
      document.getElementById('printCaseModal').classList.remove('flex');
    }

    function renderR506() {
      const tbody = document.getElementById('r506TableBody');
      const total = dashData.totalCases || 0;
      const rows = Object.entries(dashData.diseaseCounts || {}).sort((a, b) => b[1] - a[1]);

      if (!rows.length) {
        tbody.innerHTML = `<tr><td colspan="5" class="border border-slate-300 p-4 text-center text-slate-400">ยังไม่มีข้อมูลสำหรับออกใบ รง.506</td></tr>`;
        return;
      }

      tbody.innerHTML = rows.map(([dName, count], i) => {
        const pct = total > 0 ? ((count / total) * 100).toFixed(2) : '0.00';
        return `
          <tr>
            <td class="border border-slate-300 p-2 text-center">${i + 1}</td>
            <td class="border border-slate-300 p-2 font-medium">${esc(dName)}</td>
            <td class="border border-slate-300 p-2 text-center font-bold">${count}</td>
            <td class="border border-slate-300 p-2 text-center">${pct}%</td>
            <td class="border border-slate-300 p-2 text-xs text-slate-600">13 หมู่บ้าน PCU รพ.หนองกุงศรี</td>
          </tr>
        `;
      }).join('') + `
        <tr class="bg-slate-50 font-bold">
          <td colspan="2" class="border border-slate-300 p-2 text-right">รวมทั้งหมด</td>
          <td class="border border-slate-300 p-2 text-center">${total}</td>
          <td class="border border-slate-300 p-2 text-center">100.00%</td>
          <td class="border border-slate-300 p-2"></td>
        </tr>
      `;
    }

    function exportCSV() {
      const rows = dashData.cases || [];
      const cols = [
        'case_id', 'notified_date', 'onset_date', 'prefix', 'patient_name',
        'full_name', 'age', 'house_no', 'moo', 'subdistrict',
        'district', 'area_label', 'disease', 'status', 'urgency',
        'note', 'reporter_name', 'reporter_role'
      ];
      const csvLines = [cols.join(',')];
      rows.forEach(r => {
        csvLines.push(cols.map(k => `"${String(r[k] ?? '').replace(/"/g, '""')}"`).join(','));
      });
      const blob = new Blob(['\uFEFF' + csvLines.join('\n')], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `r506_13villages_${new Date().toISOString().slice(0, 10)}.csv`;
      a.click();
      URL.revokeObjectURL(url);
    }

    function esc(s) {
      return String(s || '')
        .replace(/&/g, '&')
        .replace(/</g, '<')
        .replace(/>/g, '>')
        .replace(/"/g, '"');
    }
  </script>
</body>
</html>
