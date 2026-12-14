<!DOCTYPE html>  
<html lang="ar" dir="rtl">  
<head>  
  <meta charset="UTF-8" />  
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />  
  <title>متتبع وتوزيع خدمات التغطية التأمينية</title>  
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>  
  <style>  
    :root {  
      --bg: #f4f6f9;  
      --card: #ffffff;  
      --primary: #0f4c81;  
      --primary-dark: #093256;  
      --accent: #0d9488;  
      --warn: #d97706;  
      --danger: #dc2626;  
      --success: #16a34a;  
      --text: #1e293b;  
      --muted: #64748b;  
      --border: #e2e8f0;  
    }  
    * { box-sizing: border-box; }  
    body {  
      margin: 0;  
      font-family: "Segoe UI", Tahoma, Arial, sans-serif;  
      background: var(--bg);  
      color: var(--text);  
      line-height: 1.6;  
    }  
    header {  
      background: linear-gradient(135deg, var(--primary-dark), var(--primary));  
      color: #fff;  
      padding: 18px 24px;  
      box-shadow: 0 2px 8px rgba(0,0,0,.12);  
    }  
    header h1 { margin: 0 0 4px; font-size: 1.35rem; }  
    header p { margin: 0; font-size: .9rem; opacity: .9; }  
    .container { max-width: 1320px; margin: 18px auto; padding: 0 16px 40px; }  
    .tabs {  
      display: flex;  
      flex-wrap: wrap;  
      gap: 8px;  
      margin-bottom: 16px;  
    }  
    .tab-btn {  
      background: var(--card);  
      border: 1px solid var(--border);  
      color: var(--text);  
      padding: 10px 16px;  
      border-radius: 8px;  
      cursor: pointer;  
      font-weight: 600;  
      font-size: .9rem;  
    }  
    .tab-btn.active {  
      background: var(--primary);  
      color: #fff;  
      border-color: var(--primary);  
    }  
    .panel { display: none; }  
    .panel.active { display: block; }  
    .card {  
      background: var(--card);  
      border: 1px solid var(--border);  
      border-radius: 12px;  
      padding: 18px;  
      margin-bottom: 16px;  
      box-shadow: 0 1px 4px rgba(0,0,0,.04);  
    }  
    .card h2, .card h3 { margin-top: 0; color: var(--primary-dark); }  
    .grid {  
      display: grid;  
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));  
      gap: 12px;  
      margin-bottom: 14px;  
    }  
    .stat {  
      background: #f8fafc;  
      border: 1px solid var(--border);  
      border-radius: 10px;  
      padding: 12px;  
    }  
    .stat .label { font-size: .8rem; color: var(--muted); }  
    .stat .val { font-size: 1.45rem; font-weight: 700; color: var(--primary-dark); }  
    .row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; margin-bottom: 12px; }  
    button, select, input {  
      font-family: inherit;  
      font-size: .9rem;  
      padding: 8px 12px;  
      border-radius: 8px;  
      border: 1px solid #cbd5e1;  
    }  
    button {  
      background: var(--primary);  
      color: #fff;  
      border: none;  
      cursor: pointer;  
      font-weight: 600;  
    }  
    button:hover { opacity: .92; }  
    button.secondary { background: #475569; }  
    button.accent { background: var(--accent); }  
    button.warn { background: var(--warn); }  
    button.danger { background: var(--danger); }  
    button.success { background: var(--success); }  
    button:disabled { opacity: .45; cursor: not-allowed; }  
    .table-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: 10px; }  
    table { width: 100%; border-collapse: collapse; font-size: .86rem; }  
    th, td {  
      padding: 9px 10px;  
      border-bottom: 1px solid var(--border);  
      text-align: right;  
      white-space: nowrap;  
    }  
    th { background: #f1f5f9; color: var(--primary-dark); font-weight: 700; }  
    tr:hover td { background: #f8fafc; }  
    .badge {  
      display: inline-block;  
      padding: 2px 8px;  
      border-radius: 999px;  
      font-size: .76rem;  
      font-weight: 700;  
    }  
    .b-new { background: #dbeafe; color: #1d4ed8; }  
    .b-backlog { background: #fef3c7; color: #b45309; }  
    .b-turn { background: #ede9fe; color: #6d28d9; }  
    .b-quality { background: #fee2e2; color: #b91c1c; }  
    .b-done { background: #dcfce7; color: #15803d; }  
    .msg-box {  
      background: #f8fafc;  
      border: 1px solid var(--border);  
      border-radius: 8px;  
      padding: 8px;  
      font-size: .8rem;  
      max-width: 340px;  
      white-space: pre-wrap;  
    }  
    .alert {  
      padding: 10px 14px;  
      border-radius: 8px;  
      margin-bottom: 12px;  
      font-size: .9rem;  
      background: #eff6ff;  
      border: 1px solid #bfdbfe;  
      color: #1e3a8a;  
    }  
    .alert.warn { background: #fffbeb; border-color: #fde68a; color: #92400e; }  
  </style>  
</head>  
<body>  
  <header>  
    <h1>متتبع وموزع خدمات التغطية التأمينية</h1>  
    <p>مقارنة الكشوف اليومية • عزل مرتجعات الجودة • توزيع عادل • تصدير التخصيص • رسائل واتساب ويب</p>  
  </header>  
  
  <div class="container">  
    <div class="tabs">  
      <button class="tab-btn active" onclick="openTab('dash', this)">1. لوحة المتابعة</button>  
      <button class="tab-btn" onclick="openTab('users', this)">2. قاعدة الموظفين (Users)</button>  
      <button class="tab-btn" onclick="openTab('upload', this)">3. رفع ومقارنة الكشوف</button>  
      <button class="tab-btn" onclick="openTab('quality', this)">4. خدمات الجودة المعلقة</button>  
      <button class="tab-btn" onclick="openTab('dist', this)">5. التوزيع والتصدير</button>  
      <button class="tab-btn" onclick="openTab('whatsapp', this)">6. رسائل واتساب ويب</button>  
      <button class="tab-btn" onclick="openTab('history', this)">7. سجل الحركة والكشوف</button>  
    </div>  
  
    <!-- 1. Dashboard -->  
    <section id="dash" class="panel active">  
      <div class="card">  
        <h2>ملخص الموقف الحالي</h2>  
        <div class="grid" id="kpiGrid"></div>  
        <div class="row">  
          <select id="filterOffice" onchange="renderDashboard()"><option value="">كل المقار</option></select>  
          <select id="filterRole" onchange="renderDashboard()">  
            <option value="">كل الأدوار</option>  
            <option value="مسجل">مسجل</option>  
            <option value="مراجع">مراجع</option>  
          </select>  
          <button class="secondary" onclick="resetDemoData()">إعادة ضبط البيانات التجريبية</button>  
        </div>  
        <div class="table-wrap">  
          <table>  
            <thead>  
              <tr>  
                <th>الموظف</th>  
                <th>المالك بالسيستم</th>  
                <th>الدور</th>  
                <th>المقر</th>  
                <th>جديد</th>  
                <th>متراكم</th>  
                <th>انتهى دوره</th>  
                <th>مرتجع جودة</th>  
                <th>منتهي</th>  
                <th>تنبيه تأخير</th>  
              </tr>  
            </thead>  
            <tbody id="staffSummaryBody"></tbody>  
          </table>  
        </div>  
      </div>  
    </section>  
  
    <!-- 2. Users -->  
    <section id="users" class="panel">  
      <div class="card">  
        <h2>قاعدة بيانات الموظفين (Users)</h2>  
        <div class="row">  
          <input type="file" id="usersFileInput" accept=".xlsx,.xls,.csv" onchange="importUsersExcel(event)" />  
          <button class="accent" onclick="downloadUsersTemplate()">تحميل نموذج شيت اليوزرات</button>  
          <button class="secondary" onclick="extractUsersFromServices()">استخراج الموظفين من الكشف الحالي</button>  
        </div>  
        <div class="row">  
          <input id="uName" placeholder="الإسم" />  
          <input id="uNatId" placeholder="الرقم القومي" />  
          <input id="uInsId" placeholder="الرقم التأميني" />  
          <input id="uJob" placeholder="الوظيفة الجديدة (مسجل / مراجع)" />  
          <input id="uSector" placeholder="القطاع (حكومي / غير حكومي)" />  
          <input id="uOffice" placeholder="المقر التأميني" />  
          <input id="uArea" placeholder="المنطقة" />  
          <input id="uRegion" placeholder="الإقليم" />  
          <input id="uPhone" placeholder="رقم التليفون (مثال 2010...)" />  
          <button class="success" onclick="addOrUpdateUser()">إضافة / حفظ موظف</button>  
        </div>  
        <div class="table-wrap">  
          <table>  
            <thead>  
              <tr>  
                <th>الإسم</th>  
                <th>New Owner</th>  
                <th>الرقم القومي</th>  
                <th>الرقم التأميني</th>  
                <th>الوظيفة الجديدة</th>  
                <th>الدور</th>  
                <th>القطاع</th>  
                <th>المقر التأميني</th>  
                <th>التليفون</th>  
                <th>الحالة</th>  
                <th>تحكم</th>  
              </tr>  
            </thead>  
            <tbody id="usersBody"></tbody>  
          </table>  
        </div>  
      </div>  
    </section>  
  
    <!-- 3. Upload & Compare -->  
    <section id="upload" class="panel">  
      <div class="card">  
        <h2>رفع كشف الخدمات اليومي ومقارنته</h2>  
        <div class="alert warn">  
          يتم فلترة الكشف على خدمات <strong>التغطية التأمينية</strong>، وعزل أي طلب مالكه <strong>"الجودة"</strong> قبل التوزيع، ومقارنة الطلبات برقم الطلب <code>nosi_name</code> مع الاحتفاظ بجميع الكشوف السابقة دون حذف.  
        </div>  
        <div class="row">  
          <label><input type="checkbox" id="firstSeedChk" /> تفعيل وضع "البذرة الأولى" (إعادة توزيع الخدمات المتوقفة كوعاء أساسي)</label>  
          <input type="text" id="batchLabel" placeholder="اسم الكشف (مثال: كشف 14-12-2026)" />  
          <input type="file" id="servicesFileInput" accept=".xlsx,.xls,.csv" onchange="importServicesExcel(event)" />  
          <button class="accent" onclick="runSampleBatch()">تشغيل كشف تجريبي جديد</button>  
        </div>  
        <div id="compareSummary" class="grid"></div>  
      </div>  
    </section>  
  
    <!-- 4. Quality -->  
    <section id="quality" class="panel">  
      <div class="card">  
        <h2>خدمات الجودة المعلقة (معزولة قبل التوزيع)</h2>  
        <p>الطلبات التي في عهدة <strong>الجودة</strong> لا تدخل التوزيع الآلي حتى يتم فكها أو إسنادها.</p>  
        <div class="table-wrap">  
          <table>  
            <thead>  
              <tr>  
                <th>رقم الطلب (nosi_name)</th>  
                <th>المقر (name)</th>  
                <th>الخدمة</th>  
                <th>القطاع</th>  
                <th>سبب الإرجاع (nosi_ProblemDescription)</th>  
                <th>إجراء سريع</th>  
              </tr>  
            </thead>  
            <tbody id="qualityBody"></tbody>  
          </table>  
        </div>  
      </div>  
    </section>  
  
    <!-- 5. Distribution & Export -->  
    <section id="dist" class="panel">  
      <div class="card">  
        <h2>التوزيع اليومي وتصدير ملف التخصيص</h2>  
        <div class="row">  
          <button onclick="generateDistribution()">توليد توزيع عادل لخدمات التغطية</button>  
          <button class="success" onclick="approveDistribution()">اعتماد التوزيع</button>  
          <button class="accent" id="exportAllocBtn" onclick="exportAllocationExcel()" disabled>تحميل ملف التخصيص (Excel)</button>  
        </div>  
        <div id="distStatus" class="alert">لم يتم اعتماد التوزيع الحالي بعد.</div>  
        <div class="table-wrap">  
          <table>  
            <thead>  
              <tr>  
                <th>Request Number</th>  
                <th>المقر</th>  
                <th>القطاع</th>  
                <th>المرحلة</th>  
                <th>New Owner (المقترح / المعدل)</th>  
                <th>تعديل يدوي</th>  
              </tr>  
            </thead>  
            <tbody id="distBody"></tbody>  
          </table>  
        </div>  
      </div>  
    </section>  
  
    <!-- 6. WhatsApp Web -->  
    <section id="whatsapp" class="panel">  
      <div class="card">  
        <h2>رسائل الموظفين عبر واتساب ويب</h2>  
        <div class="alert">  
          اكتب رقم التليفون بصيغة دولية بدون أصفار بادئة أو علامة <code>+</code> (مثال: <code>201012345678</code>). اضغط <strong>اعتماد الرسالة</strong> ثم <strong>فتح واتساب ويب</strong>.  
        </div>  
        <div class="table-wrap">  
          <table>  
            <thead>  
              <tr>  
                <th>الموظف</th>  
                <th>رقم التليفون</th>  
                <th>نص الرسالة</th>  
                <th>الاعتماد</th>  
                <th>الإرسال</th>  
              </tr>  
            </thead>  
            <tbody id="waBody"></tbody>  
          </table>  
        </div>  
      </div>  
    </section>  
  
    <!-- 7. History -->  
    <section id="history" class="panel">  
      <div class="card">  
        <h2>الكشوف المحفوظة وسجل حركة الطلبات</h2>  
        <div class="row">  
          <input type="text" id="searchReq" placeholder="بحث برقم الطلب nosi_name..." oninput="renderHistory()" />  
        </div>  
        <div class="table-wrap">  
          <table>  
            <thead>  
              <tr>  
                <th>الكشف</th>  
                <th>رقم الطلب</th>  
                <th>المقر</th>  
                <th>المالك الحالي</th>  
                <th>الحالة / المرحلة</th>  
                <th>ملاحظة / سبب</th>  
              </tr>  
            </thead>  
            <tbody id="historyBody"></tbody>  
          </table>  
        </div>  
      </div>  
    </section>  
  </div>  
  
  <script>  
    const STORAGE_KEY = "takaful_coverage_tracker_v1";  
  
    const defaultUsers = [  
      { id: "u1", name: "محمود حسن علي", nationalId: "29501011234567", insuranceId: "100201", job: "مسجل معلومات", role: "مسجل", sector: "حكومي", office: "الهرم المطبعة", area: "الجيزة", region: "القاهرة الكبرى", phone: "201001112233", active: true },  
      { id: "u2", name: "سارة إبراهيم محمد", nationalId: "29605051234568", insuranceId: "100202", job: "مراجع معلومات", role: "مراجع", sector: "حكومي", office: "الهرم المطبعة", area: "الجيزة", region: "القاهرة الكبرى", phone: "201001112244", active: true },  
      { id: "u3", name: "أحمد عبدالفتاح عبدالحميد", nationalId: "29203031234569", insuranceId: "100203", job: "مسجل معلومات", role: "مسجل", sector: "غير حكومي", office: "امبابة - مصنع الكراسى", area: "الجيزة", region: "القاهرة الكبرى", phone: "201001112255", active: true },  
      { id: "u4", name: "دعاء حامد أحمد", nationalId: "29408081234570", insuranceId: "100204", job: "مراجع معلومات", role: "مراجع", sector: "غير حكومي", office: "امبابة - مصنع الكراسى", area: "الجيزة", region: "القاهرة الكبرى", phone: "201001112266", active: true }  
    ];  
  
    const defaultServices = [  
      { createdon: "2026-12-10 09:00:00", modifiedon: "2026-12-14 08:00:00", nosi_name: "CS-20261210-100001", nosi_InsuredSinIdName: "90111222", nosi_servicecatalogidName: "صرف مستحقات تأمينية احياء", name: "الهرم المطبعة", OwnerIdName: "محمود حسن علي", nosi_requeststatusName: "الطلب تحت الدراسة من مسجلي المعلومات في مركز العمليات", SectorName: "حكومي", nosi_ProblemDescription: "" },  
      { createdon: "2026-12-12 10:15:00", modifiedon: "2026-12-14 08:30:00", nosi_name: "CS-20261212-100002", nosi_InsuredSinIdName: "90111223", nosi_servicecatalogidName: "طلب صرف الحقوق التأمينية لحالات المستفيدين وفاة المؤمن عليه", name: "الهرم المطبعة", OwnerIdName: "الجودة", nosi_requeststatusName: "الطلب تحت الدراسة من مسجلي المعلومات في مركز العمليات", SectorName: "حكومي", nosi_ProblemDescription: "نقص مستندات وفاة المؤمن عليه" },  
      { createdon: "2026-12-13 11:00:00", modifiedon: "2026-12-14 09:00:00", nosi_name: "CS-20261213-100003", nosi_InsuredSinIdName: "90111224", nosi_servicecatalogidName: "صرف مستحقات تأمينية احياء", name: "امبابة - مصنع الكراسى", OwnerIdName: "أحمد عبدالفتاح عبدالحميد", nosi_requeststatusName: "الطلب تحت الدراسة من مسجلي المعلومات في مركز العمليات", SectorName: "خاص", nosi_ProblemDescription: "" },  
      { createdon: "2026-12-01 08:00:00", modifiedon: "2026-12-14 09:10:00", nosi_name: "CS-20261201-100004", nosi_InsuredSinIdName: "90111225", nosi_servicecatalogidName: "صرف مستحقات تأمينية احياء", name: "الهرم المطبعة", OwnerIdName: "سارة إبراهيم محمد", nosi_requeststatusName: "الطلب تحت المراجعة من مراجعي المعلومات في مركز العمليات", SectorName: "حكومي", nosi_ProblemDescription: "" }  
    ];  
  
    let state = loadState();  
  
    function loadState() {  
      try {  
        const raw = localStorage.getItem(STORAGE_KEY);  
        if (raw) return JSON.parse(raw);  
      } catch (e) {}  
      return {  
        users: defaultUsers,  
        batches: [{ id: "b1", label: "كشف البداية التجريبي", date: "2026-12-14", isFirstSeed: true, rows: defaultServices }],  
        currentServices: defaultServices,  
        distribution: [],  
        approved: false,  
        approvedMsgs: {}  
      };  
    }  
  
    function saveState() {  
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));  
    }  
  
    function resetDemoData() {  
      localStorage.removeItem(STORAGE_KEY);  
      state = loadState();  
      renderAll();  
    }  
  
    function openTab(id, btn) {  
      document.querySelectorAll(".panel").forEach(p => p.classList.remove("active"));  
      document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));  
      document.getElementById(id).classList.add("active");  
      if (btn) btn.classList.add("active");  
      renderAll();  
    }  
  
    function inferRole(job) {  
      const s = String(job || "").trim();  
      return s.includes("مراجع") ? "مراجع" : "مسجل";  
    }  
  
    function inferRoleFromStatus(statusText) {  
      const s = String(statusText || "");  
      return s.includes("مراجع") ? "مراجع" : "مسجل";  
    }  
  
    function normalizeSectorGroup(sector) {  
      const s = String(sector || "").trim();  
      return s === "حكومي" ? "حكومي" : "غير حكومي";  
    }  
  
    function isCoverageService(row) {  
      const svc = String(row.nosi_servicecatalogidName || "");  
      return svc.includes("مستحقات تأمينية") || svc.includes("الحقوق التأمينية") || svc.includes("تغطية");  
    }  
  
    function isQualityRow(row) {  
      return String(row.OwnerIdName || "").trim() === "الجودة";  
    }  
  
    function makeNewOwner(user) {  
      const nid = String(user?.nationalId || "").trim();  
      return nid ? `${nid}@nosi.gov.eg` : "";  
    }  
  
    function addOrUpdateUser() {  
      const name = document.getElementById("uName").value.trim();  
      if (!name) return alert("يرجى إدخال اسم الموظف");  
      const nationalId = document.getElementById("uNatId").value.trim();  
      const insuranceId = document.getElementById("uInsId").value.trim();  
      const job = document.getElementById("uJob").value.trim() || "مسجل معلومات";  
      const sector = document.getElementById("uSector").value.trim() || "حكومي";  
      const office = document.getElementById("uOffice").value.trim() || "الهرم المطبعة";  
      const area = document.getElementById("uArea").value.trim();  
      const region = document.getElementById("uRegion").value.trim();  
      const phone = document.getElementById("uPhone").value.trim().replace(/[^0-9]/g, "");  
  
      const existing = state.users.find(u => u.name === name);  
      if (existing) {  
        Object.assign(existing, { nationalId, insuranceId, job, role: inferRole(job), sector, office, area, region, phone });  
      } else {  
        state.users.push({ id: "u_" + Date.now(), name, nationalId, insuranceId, job, role: inferRole(job), sector, office, area, region, phone, active: true });  
      }  
      saveState();  
      renderAll();  
    }  
  
    function toggleUserActive(id) {  
      const u = state.users.find(x => x.id === id);  
      if (u) { u.active = !u.active; saveState(); renderAll(); }  
    }  
  
    function deleteUser(id) {  
      state.users = state.users.filter(x => x.id !== id);  
      saveState();  
      renderAll();  
    }  
  
    function downloadUsersTemplate() {  
      const rows = [  
        {  
          "الرقم التأميني": "100201",  
          "الرقم القومي": "29501011234567",  
          "الإسم": "محمود حسن علي",  
          "الوظيفة الجديدة": "مسجل معلومات",  
          "القطاع": "حكومي",  
          "المقر التأميني": "الهرم المطبعة",  
          "المنطقة": "الجيزة",  
          "الإقليم": "القاهرة الكبرى",  
          "رقم التليفون": "201001112233"  
        }  
      ];  
      const ws = XLSX.utils.json_to_sheet(rows);  
      const wb = XLSX.utils.book_new();  
      XLSX.utils.book_append_sheet(wb, ws, "Users");  
      XLSX.writeFile(wb, "نموذج_اليوزرات.xlsx");  
    }  
  
    function importUsersExcel(ev) {  
      const file = ev.target.files[0];  
      if (!file) return;  
      const reader = new FileReader();  
      reader.onload = e => {  
        const wb = XLSX.read(e.target.result, { type: "array" });  
        const sheet = wb.Sheets[wb.SheetNames[0]];  
        const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });  
        if (!json.length) return alert("الملف فارغ");  
        state.users = json.map((r, idx) => {  
          const name = String(r["الإسم"] || r["الاسم"] || r["name"] || "").trim();  
          const job = String(r["الوظيفة الجديدة"] || r["الوظيفة"] || "مسجل معلومات").trim();  
          return {  
            id: "u_" + idx + "_" + Date.now(),  
            insuranceId: String(r["الرقم التأميني"] || "").trim(),  
            nationalId: String(r["الرقم القومي"] || "").trim(),  
            name,  
            job,  
            role: inferRole(job),  
            sector: String(r["القطاع"] || "حكومي").trim(),  
            office: String(r["المقر التأميني"] || r["المقر"] || "").trim(),  
            area: String(r["المنطقة"] || "").trim(),  
            region: String(r["الإقليم"] || "").trim(),  
            phone: String(r["رقم التليفون"] || r["التليفون"] || "").replace(/[^0-9]/g, ""),  
            active: true  
          };  
        }).filter(u => u.name);  
        saveState();  
        renderAll();  
        alert(`تم استيراد ${state.users.length} موظف بنجاح`);  
      };  
      reader.readAsArrayBuffer(file);  
    }  
  
    function extractUsersFromServices() {  
      const names = [...new Set(  
        state.currentServices  
          .map(r => String(r.OwnerIdName || "").trim())  
          .filter(n => n && n !== "الجودة" && !n.toLowerCase().includes("crmadmin"))  
      )];  
      let added = 0;  
      names.forEach(n => {  
        if (!state.users.some(u => u.name === n)) {  
          const sample = state.currentServices.find(r => String(r.OwnerIdName || "").trim() === n) || {};  
          state.users.push({  
            id: "u_" + Math.random().toString(36).slice(2, 8),  
            name: n,  
            nationalId: "",  
            insuranceId: "",  
            job: inferRoleFromStatus(sample.nosi_requeststatusName) === "مراجع" ? "مراجع معلومات" : "مسجل معلومات",  
            role: inferRoleFromStatus(sample.nosi_requeststatusName),  
            sector: sample.SectorName || "حكومي",  
            office: sample.name || "",  
            area: "",  
            region: "",  
            phone: "",  
            active: true  
          });  
          added++;  
        }  
      });  
      saveState();  
      renderAll();  
      alert(`تم استخراج ${added} موظف جديد من الكشف الحالي`);  
    }  
  
    function importServicesExcel(ev) {  
      const file = ev.target.files[0];  
      if (!file) return;  
      const reader = new FileReader();  
      reader.onload = e => {  
        const wb = XLSX.read(e.target.result, { type: "array" });  
        const sheet = wb.Sheets[wb.SheetNames[0]];  
        const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });  
        if (!json.length) return alert("الملف فارغ");  
        processNewServicesBatch(json, document.getElementById("batchLabel").value.trim() || file.name);  
      };  
      reader.readAsArrayBuffer(file);  
    }  
  
    function runSampleBatch() {  
      const nextNum = state.batches.length + 1;  
      const sample = [  
        ...defaultServices.slice(0, 2),  
        { createdon: "2026-12-14 09:30:00", modifiedon: "2026-12-14 09:30:00", nosi_name: `CS-20261214-20000${nextNum}`, nosi_InsuredSinIdName: "90999888", nosi_servicecatalogidName: "صرف مستحقات تأمينية احياء", name: "الهرم المطبعة", OwnerIdName: "", nosi_requeststatusName: "الطلب تحت الدراسة من مسجلي المعلومات في مركز العمليات", SectorName: "حكومي", nosi_ProblemDescription: "" },  
        { createdon: "2026-12-14 10:00:00", modifiedon: "2026-12-14 10:00:00", nosi_name: `CS-20261214-20000${nextNum + 1}`, nosi_InsuredSinIdName: "90999889", nosi_servicecatalogidName: "صرف مستحقات تأمينية احياء", name: "امبابة - مصنع الكراسى", OwnerIdName: "الجودة", nosi_requeststatusName: "الطلب تحت الدراسة من مسجلي المعلومات في مركز العمليات", SectorName: "سيارات", nosi_ProblemDescription: "مراجعة تاريخ الاستحقاق" }  
      ];  
      processNewServicesBatch(sample, `كشف تجريبي #${nextNum}`);  
    }  
  
    function processNewServicesBatch(rows, label) {  
      const isFirstSeed = document.getElementById("firstSeedChk").checked;  
      const prevMap = new Map();  
      state.batches.forEach(b => {  
        (b.rows || []).forEach(r => prevMap.set(String(r.nosi_name || "").trim(), r));  
      });  
  
      const coverageRows = rows.filter(isCoverageService);  
      let newCount = 0, backlogCount = 0, qualityCount = 0;  
  
      coverageRows.forEach(r => {  
        const id = String(r.nosi_name || "").trim();  
        if (isQualityRow(r)) qualityCount++;  
        else if (!prevMap.has(id)) newCount++;  
        else backlogCount++;  
      });  
  
      state.batches.push({  
        id: "b_" + Date.now(),  
        label,  
        date: new Date().toISOString().slice(0, 10),  
        isFirstSeed,  
        rows: coverageRows  
      });  
      state.currentServices = coverageRows;  
      state.distribution = [];  
      state.approved = false;  
      saveState();  
      renderAll();  
  
      document.getElementById("compareSummary").innerHTML = `  
        <div class="stat"><div class="label">إجمالي خدمات التغطية بالكشف</div><div class="val">${coverageRows.length}</div></div>  
        <div class="stat"><div class="label">طلبات جديدة</div><div class="val">${newCount}</div></div>  
        <div class="stat"><div class="label">طلبات متراكمة / مستمرة</div><div class="val">${backlogCount}</div></div>  
        <div class="stat"><div class="label">معزولة لدى الجودة</div><div class="val">${qualityCount}</div></div>  
      `;  
    }  
  
    function generateDistribution() {  
      const activeUsers = state.users.filter(u => u.active);  
      if (!activeUsers.length) return alert("لا يوجد موظفون نشطون في قاعدة البيانات");  
  
      const loadMap = {};  
      activeUsers.forEach(u => {  
        const backlog = state.currentServices.filter(r => !isQualityRow(r) && String(r.OwnerIdName || "").trim() === u.name).length;  
        loadMap[u.id] = backlog;  
      });  
  
      const eligibleRows = state.currentServices.filter(r => !isQualityRow(r));  
      const latestBatch = state.batches[state.batches.length - 1] || {};  
      const isFirstSeed = Boolean(latestBatch.isFirstSeed);  
  
      const itemsToDistribute = eligibleRows.filter(r => {  
        const owner = String(r.OwnerIdName || "").trim();  
        if (isFirstSeed) return true;  
        return !owner || owner.toLowerCase().includes("crmadmin");  
      });  
  
      state.distribution = itemsToDistribute.map(r => {  
        const role = inferRoleFromStatus(r.nosi_requeststatusName);  
        const secGroup = normalizeSectorGroup(r.SectorName);  
        const office = String(r.name || "").trim();  
  
        let candidates = activeUsers.filter(u => u.role === role && u.office === office && normalizeSectorGroup(u.sector) === secGroup);  
        if (!candidates.length) candidates = activeUsers.filter(u => u.role === role && u.office === office);  
        if (!candidates.length) candidates = activeUsers.filter(u => u.role === role);  
        if (!candidates.length) candidates = activeUsers;  
  
        candidates.sort((a, b) => (loadMap[a.id] || 0) - (loadMap[b.id] || 0));  
        const chosen = candidates[0];  
        loadMap[chosen.id] = (loadMap[chosen.id] || 0) + 1;  
  
        return {  
          requestNumber: String(r.nosi_name || "").trim(),  
          office,  
          sector: r.SectorName || "",  
          stage: role === "مراجع" ? "مراجعة" : "تسجيل",  
          assignedUserId: chosen.id,  
          newOwner: makeNewOwner(chosen)  
        };  
      });  
  
      state.approved = false;  
      saveState();  
      renderDistribution();  
      document.getElementById("distStatus").className = "alert warn";  
      document.getElementById("distStatus").textContent = `تم توليد توزيع مقترح لـ ${state.distribution.length} طلب. راجع التعديلات ثم اضغط "اعتماد التوزيع".`;  
    }  
  
    function manualReassign(reqNum, userId) {  
      const item = state.distribution.find(d => d.requestNumber === reqNum);  
      const u = state.users.find(x => x.id === userId);  
      if (item && u) {  
        item.assignedUserId = u.id;  
        item.newOwner = makeNewOwner(u);  
        state.approved = false;  
        saveState();  
        renderDistribution();  
      }  
    }  
  
    function approveDistribution() {  
      if (!state.distribution.length) return alert("قم بتوليد التوزيع أولاً");  
      state.distribution.forEach(d => {  
        const u = state.users.find(x => x.id === d.assignedUserId);  
        const srv = state.currentServices.find(r => String(r.nosi_name || "").trim() === d.requestNumber);  
        if (u && srv) srv.OwnerIdName = u.name;  
      });  
      state.approved = true;  
      saveState();  
      renderAll();  
      document.getElementById("distStatus").className = "alert";  
      document.getElementById("distStatus").textContent = "تم اعتماد التوزيع وتحديث أصحاب الطلبات. يمكنك الآن تحميل ملف التخصيص.";  
    }  
  
    function exportAllocationExcel() {  
      if (!state.approved) return alert("يرجى اعتماد التوزيع أولاً");  
      const out = state.distribution.map(d => ({  
        "Request Number": d.requestNumber,  
        "New Owner": d.newOwner,  
        "Status": "",  
        "Error Message": ""  
      }));  
      const ws = XLSX.utils.json_to_sheet(out, { header: ["Request Number", "New Owner", "Status", "Error Message"] });  
      const wb = XLSX.utils.book_new();  
      XLSX.utils.book_append_sheet(wb, ws, "Allocation");  
      XLSX.writeFile(wb, "توزيع_التغطية_التأمينية.xlsx");  
    }  
  
    function buildUserMessage(user) {  
      const own = state.currentServices.filter(r => String(r.OwnerIdName || "").trim() === user.name);  
      const qOwn = state.currentServices.filter(r => isQualityRow(r) && String(r.name || "").trim() === user.office);  
      const listNums = own.slice(0, 15).map(r => r.nosi_name).join(" ، ") || "لا يوجد";  
      return [  
        `أهلاً أ/ ${user.name}`,  
        `موقف خدمات التغطية التأمينية (${user.office || "عام"}):`,  
        `• إجمالي الطلبات المسندة: ${own.length}`,  
        `• أرقام طلبات: ${listNums}${own.length > 15 ? " ..." : ""}`,  
        `• طلبات بالمقر لدى الجودة: ${qOwn.length}`,  
        `يرجى المتابعة والانتهاء في الوقت المحدد.`  
      ].join("\n");  
    }  
  
    function approveMsg(userId) {  
      state.approvedMsgs[userId] = true;  
      saveState();  
      renderWhatsApp();  
    }  
  
    function sendWhatsAppWeb(phone, text) {  
      const cleanPhone = String(phone || "").replace(/[^0-9]/g, "");  
      if (!cleanPhone) return alert("يرجى تسجيل رقم تليفون صحيح للموظف أولاً");  
      const url = `https://web.whatsapp.com/send?phone=${encodeURIComponent(cleanPhone)}&text=${encodeURIComponent(text)}`;  
      window.open(url, "_blank", "noopener,noreferrer");  
    }  
  
    function renderAll() {  
      renderDashboard();  
      renderUsers();  
      renderQuality();  
      renderDistribution();  
      renderWhatsApp();  
      renderHistory();  
    }  
  
    function renderDashboard() {  
      const officeFilter = document.getElementById("filterOffice");  
      const currentOffice = officeFilter.value;  
      const offices = [...new Set([...state.users.map(u => u.office), ...state.currentServices.map(r => r.name)].filter(Boolean))];  
      officeFilter.innerHTML = `<option value="">كل المقار</option>` + offices.map(o => `<option value="${o}" ${o === currentOffice ? "selected" : ""}>${o}</option>`).join("");  
  
      const roleFilter = document.getElementById("filterRole").value;  
      const totalCov = state.currentServices.length;  
      const qTotal = state.currentServices.filter(isQualityRow).length;  
      const regTotal = state.currentServices.filter(r => !isQualityRow(r) && inferRoleFromStatus(r.nosi_requeststatusName) === "مسجل").length;  
      const revTotal = state.currentServices.filter(r => !isQualityRow(r) && inferRoleFromStatus(r.nosi_requeststatusName) === "مراجع").length;  
  
      document.getElementById("kpiGrid").innerHTML = `  
        <div class="stat"><div class="label">إجمالي خدمات التغطية</div><div class="val">${totalCov}</div></div>  
        <div class="stat"><div class="label">تحت التسجيل</div><div class="val">${regTotal}</div></div>  
        <div class="stat"><div class="label">تحت المراجعة</div><div class="val">${revTotal}</div></div>  
        <div class="stat"><div class="label">معلقة لدى الجودة</div><div class="val">${qTotal}</div></div>  
      `;  
  
      const filteredUsers = state.users.filter(u => (!currentOffice || u.office === currentOffice) && (!roleFilter || u.role === roleFilter));  
      document.getElementById("staffSummaryBody").innerHTML = filteredUsers.map(u => {  
        const own = state.currentServices.filter(r => !isQualityRow(r) && String(r.OwnerIdName || "").trim() === u.name);  
        const oldCount = own.filter(r => String(r.createdon || "").slice(0, 10) < "2026-12-13").length;  
        const newCount = own.length - oldCount;  
        const delayAlert = own.length >= 6 ? `<span class="badge b-quality">تأخير / ضغط (${own.length})</span>` : `<span class="badge b-done">منتظم</span>`;  
        return `  
          <tr>  
            <td><strong>${u.name}</strong></td>  
            <td><code>${makeNewOwner(u) || "-"}</code></td>  
            <td>${u.role}</td>  
            <td>${u.office || "-"}</td>  
            <td><span class="badge b-new">${newCount}</span></td>  
            <td><span class="badge b-backlog">${oldCount}</span></td>  
            <td>0</td>  
            <td>0</td>  
            <td>0</td>  
            <td>${delayAlert}</td>  
          </tr>  
        `;  
      }).join("");  
    }  
  
    function renderUsers() {  
      document.getElementById("usersBody").innerHTML = state.users.map(u => `  
        <tr>  
          <td>${u.name}</td>  
          <td><code>${makeNewOwner(u) || "-"}</code></td>  
          <td>${u.nationalId || "-"}</td>  
          <td>${u.insuranceId || "-"}</td>  
          <td>${u.job || "-"}</td>  
          <td>${u.role}</td>  
          <td>${u.sector || "-"}</td>  
          <td>${u.office || "-"}</td>  
          <td>${u.phone || "-"}</td>  
          <td><span class="badge ${u.active ? "b-done" : "b-quality"}">${u.active ? "نشط" : "متوقف"}</span></td>  
          <td>  
            <button class="secondary" onclick="toggleUserActive('${u.id}')">${u.active ? "إيقاف" : "تفعيل"}</button>  
            <button class="danger" onclick="deleteUser('${u.id}')">حذف</button>  
          </td>  
        </tr>  
      `).join("");  
    }  
  
    function renderQuality() {  
      const qRows = state.currentServices.filter(isQualityRow);  
      document.getElementById("qualityBody").innerHTML = qRows.length ? qRows.map(r => `  
        <tr>  
          <td><code>${r.nosi_name}</code></td>  
          <td>${r.name || "-"}</td>  
          <td>${r.nosi_servicecatalogidName || "-"}</td>  
          <td>${r.SectorName || "-"}</td>  
          <td>${r.nosi_ProblemDescription || "غير محدد"}</td>  
          <td><button class="warn" onclick="releaseQualityItem('${r.nosi_name}')">إدخال للتوزيع</button></td>  
        </tr>  
      `).join("") : `<tr><td colspan="6">لا توجد طلبات معلقة لدى الجودة حالياً</td></tr>`;  
    }  
  
    function releaseQualityItem(reqNum) {  
      const srv = state.currentServices.find(r => String(r.nosi_name || "").trim() === reqNum);  
      if (srv) {  
        srv.OwnerIdName = "";  
        saveState();  
        renderAll();  
      }  
    }  
  
    function renderDistribution() {  
      document.getElementById("exportAllocBtn").disabled = !state.approved || !state.distribution.length;  
      document.getElementById("distBody").innerHTML = state.distribution.length ? state.distribution.map(d => {  
        const opts = state.users.filter(u => u.active).map(u => `<option value="${u.id}" ${u.id === d.assignedUserId ? "selected" : ""}>${u.name} (${u.role})</option>`).join("");  
        return `  
          <tr>  
            <td><code>${d.requestNumber}</code></td>  
            <td>${d.office}</td>  
            <td>${d.sector}</td>  
            <td>${d.stage}</td>  
            <td><code>${d.newOwner}</code></td>  
            <td><select onchange="manualReassign('${d.requestNumber}', this.value)">${opts}</select></td>  
          </tr>  
        `;  
      }).join("") : `<tr><td colspan="6">اضغط "توليد توزيع عادل لخدمات التغطية" لإنشاء جدول التوزيع</td></tr>`;  
    }  
  
    function renderWhatsApp() {  
      document.getElementById("waBody").innerHTML = state.users.filter(u => u.active).map(u => {  
        const msg = buildUserMessage(u);  
        const approved = Boolean(state.approvedMsgs[u.id]);  
        return `  
          <tr>  
            <td><strong>${u.name}</strong></td>  
            <td>${u.phone || "<span style='color:#dc2626'>غير مسجل</span>"}</td>  
            <td><div class="msg-box">${msg}</div></td>  
            <td><button class="${approved ? "success" : "warn"}" onclick="approveMsg('${u.id}')">${approved ? "معتمدة" : "اعتماد الرسالة"}</button></td>  
            <td><button class="accent" ${!approved ? "disabled" : ""} onclick='sendWhatsAppWeb(${JSON.stringify(u.phone)}, ${JSON.stringify(msg)})'>فتح واتساب ويب</button></td>  
          </tr>  
        `;  
      }).join("");  
    }  
  
    function renderHistory() {  
      const q = (document.getElementById("searchReq").value || "").trim().toLowerCase();  
      const rows = [];  
      state.batches.forEach(b => {  
        (b.rows || []).forEach(r => {  
          if (!q || String(r.nosi_name || "").toLowerCase().includes(q)) {  
            rows.push({ batch: b.label, r });  
          }  
        });  
      });  
      document.getElementById("historyBody").innerHTML = rows.slice(-80).reverse().map(({ batch, r }) => `  
        <tr>  
          <td>${batch}</td>  
          <td><code>${r.nosi_name}</code></td>  
          <td>${r.name || "-"}</td>  
          <td>${r.OwnerIdName || "غير مسند"}</td>  
          <td>${r.nosi_requeststatusName || "-"}</td>  
          <td>${r.nosi_ProblemDescription || "-"}</td>  
        </tr>  
      `).join("");  
    }  
  
    renderAll();  
  </script>  
</body>  
</html>  
