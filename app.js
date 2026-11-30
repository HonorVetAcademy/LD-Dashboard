'use strict';
/* ═══════════════════════════════════════════════════════════
   L&D Dashboard — app.js
   HonorVet Technologies
   Runs entirely client-side. Data lives in memory + localStorage
   (autosave) and is turned into a shareable .xlsx via Export.
   ═══════════════════════════════════════════════════════════ */

const LS_KEY = 'ld_dashboard_v1';

const EMP_SHEET = 'Employees';
const TRN_SHEET = 'Training Records';

const TRN_STATUSES = ['Not Started', 'In Progress', 'Completed'];

let DATA = { employees: [], training: [] };
let fileName = '';
let dirty = false;
let charts = {};

/* ───────────────────────── HEADER ALIASES ─────────────────────────
   Intentionally narrow: only fields this dashboard actually uses for
   L&D tracking are mapped. Sensitive HR fields that sometimes live in
   the same real-world trackers (PAN/Aadhar numbers, DOB, home address,
   emergency contact, blood group, father's name, ID-document checklists)
   are deliberately NOT aliased here, so even if a sheet has them, they
   are never read into this dashboard or exported back out. */
const EMP_ALIASES = {
  id: ['employeeid', 'empid', 'id', 'empcode'],
  name: ['fullname', 'name', 'employeename'],
  personalEmail: ['personalemail', 'homeemail', 'privateemail'],
  workEmail: ['workemail', 'companyemail', 'officialemail', 'corporateemail', 'businessemail'],
  email: ['email', 'emailaddress', 'emailid'], // generic/legacy single column — classified by domain below when no explicit personal/work column exists
  department: ['department', 'dept', 'vertical'],
  title: ['jobtitle', 'title', 'role', 'designation'],
  manager: ['manager', 'reportingmanager'],
  location: ['location', 'office'],
  joinDate: ['joindate', 'dateofjoining', 'startdate', 'hiredate', 'doj'],
  status: ['status', 'employmentstatus'],
  exitDate: ['exitdate', 'enddate', 'terminationdate', 'lastworkingday', 'lwd', 'dateofresignation'],
};
const TRN_ALIASES = {
  recordId: ['recordid'],
  employeeId: ['employeeid', 'empid'],
  employeeName: ['employeename', 'name'],
  trainingName: ['trainingname', 'training', 'coursename', 'course'],
  category: ['category', 'trainingcategory'],
  assignedDate: ['assigneddate', 'startdate', 'assignedon'],
  dueDate: ['duedate', 'deadline'],
  completedDate: ['completeddate', 'completiondate', 'finishdate'],
  status: ['status', 'trainingstatus'],
  notes: ['notes', 'comments', 'remark', 'remarks'],
};

function normKey(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

function mapRow(row, aliases) {
  const out = {};
  const keys = Object.keys(row);
  const normed = keys.map(normKey);
  for (const field in aliases) {
    let found = '';
    let sawAny = false;
    for (const alias of aliases[field]) {
      const idx = normed.indexOf(alias);
      if (idx === -1) continue;
      const val = row[keys[idx]];
      if (!sawAny) { found = val; sawAny = true; }
      if (val !== '' && val !== null && val !== undefined) { found = val; break; } // first non-empty match wins
    }
    out[field] = found;
  }
  return out;
}

/* ───────────────────────── DATE HELPERS ───────────────────────── */
function toISODate(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date && !isNaN(val)) return val.toISOString().slice(0, 10);
  if (typeof val === 'number') {
    try {
      const d = XLSX.SSF.parse_date_code(val);
      if (d) return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`;
    } catch (e) {}
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d2 = new Date(s);
  if (!isNaN(d2)) return d2.toISOString().slice(0, 10);
  return s;
}
function todayISO() { return new Date().toISOString().slice(0, 10); }
function daysBetween(a, b) { return Math.round((new Date(b) - new Date(a)) / 86400000); }
function fmtDate(iso) {
  if (!iso) return '—';
  const d = new Date(iso + 'T00:00:00');
  if (isNaN(d)) return iso;
  return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
}
function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
function uid(prefix) { return prefix + '-' + Math.random().toString(36).slice(2, 8).toUpperCase(); }
const PERSONAL_EMAIL_HINTS = ['gmail', 'yahoo', 'outlook', 'hotmail', 'icloud', 'live.com', 'rediffmail', 'rocketmail', 'protonmail', 'aol.com', 'msn.com', 'ymail'];
function isPersonalEmailDomain(addr) {
  const domain = String(addr || '').toLowerCase().split('@')[1] || '';
  return PERSONAL_EMAIL_HINTS.some(h => domain.includes(h));
}
function debounce(fn, ms) { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }

/* ───────────────────────── PARSING WORKBOOK ─────────────────────────
   Recognizes two conventions, and accepts either (or both) in one file:
   1. This dashboard's own template: a sheet named "Employees" with an
      explicit Status column, and a sheet named "Training Records".
   2. A common real-world pattern: separate sheets per status, e.g.
      "Active" / "Inactive" (also matches "NIG-Active", "1Inactive",
      "Philippines Inactive", etc. by substring) — status is taken from
      the sheet name rather than a column. Any number of such sheets are
      merged together. There is no equivalent multi-sheet convention for
      training records; a "Training Records" (or any *training*) sheet
      is read the same way either way. */
function classifySheet(name) {
  const n = normKey(name);
  if (n === normKey(EMP_SHEET)) return 'employees-flat';
  if (n.includes('training')) return 'training';
  if (n.includes('inactive')) return 'inactive';
  if (n.includes('active')) return 'active';
  return null;
}

function parseEmployeeRows(ws, forcedStatus) {
  const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
  const out = [];
  rows.forEach(r => {
    const m = mapRow(r, EMP_ALIASES);
    if (!m.name && !m.id) return;
    let personalEmail = String(m.personalEmail || '').trim();
    let workEmail = String(m.workEmail || '').trim();
    if (!personalEmail && !workEmail && m.email) {
      const addr = String(m.email).trim();
      if (addr) { if (isPersonalEmailDomain(addr)) personalEmail = addr; else workEmail = addr; }
    }
    out.push({
      id: String(m.id || uid('EMP')),
      name: String(m.name || '').trim(),
      personalEmail,
      workEmail,
      department: String(m.department || '').trim(),
      title: String(m.title || '').trim(),
      manager: String(m.manager || '').trim(),
      location: String(m.location || '').trim(),
      joinDate: toISODate(m.joinDate),
      status: forcedStatus || (/inactive/i.test(m.status) ? 'Inactive' : 'Active'),
      exitDate: toISODate(m.exitDate),
    });
  });
  return out;
}

function parseTrainingRows(ws) {
  const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
  const out = [];
  rows.forEach(r => {
    const m = mapRow(r, TRN_ALIASES);
    if (!m.trainingName && !m.employeeName && !m.employeeId) return;
    let status = String(m.status || '').trim();
    if (!TRN_STATUSES.includes(status)) {
      status = m.completedDate ? 'Completed' : 'Not Started';
    }
    out.push({
      recordId: String(m.recordId || uid('TR')),
      employeeId: String(m.employeeId || ''),
      employeeName: String(m.employeeName || '').trim(),
      trainingName: String(m.trainingName || '').trim(),
      category: String(m.category || '').trim(),
      assignedDate: toISODate(m.assignedDate),
      dueDate: toISODate(m.dueDate),
      completedDate: toISODate(m.completedDate),
      status,
      notes: String(m.notes || '').trim(),
    });
  });
  return out;
}

function parseWorkbook(wb) {
  let employees = [];
  let training = [];
  let matchedAny = false;

  wb.SheetNames.forEach(name => {
    const kind = classifySheet(name);
    const ws = wb.Sheets[name];
    if (kind === 'employees-flat') { employees = employees.concat(parseEmployeeRows(ws, null)); matchedAny = true; }
    else if (kind === 'active') { employees = employees.concat(parseEmployeeRows(ws, 'Active')); matchedAny = true; }
    else if (kind === 'inactive') { employees = employees.concat(parseEmployeeRows(ws, 'Inactive')); matchedAny = true; }
    else if (kind === 'training' && !training.length) { training = parseTrainingRows(ws); matchedAny = true; }
  });

  // Nothing matched by name (e.g. a two-sheet file with unrelated sheet
  // names) — fall back to treating the first sheet as Employees and the
  // second as Training Records, same as this dashboard's own template.
  if (!matchedAny && wb.SheetNames.length) {
    employees = parseEmployeeRows(wb.Sheets[wb.SheetNames[0]], null);
    if (wb.SheetNames[1]) training = parseTrainingRows(wb.Sheets[wb.SheetNames[1]]);
  }

  // backfill employeeId on training rows by matching employeeName when possible
  training.forEach(t => {
    if (!t.employeeId) {
      const match = employees.find(e => e.name.toLowerCase() === t.employeeName.toLowerCase());
      if (match) t.employeeId = match.id;
    }
    if (!t.employeeName) {
      const match = employees.find(e => e.id === t.employeeId);
      if (match) t.employeeName = match.name;
    }
  });

  return { employees, training };
}

function readFile(file) {
  hideUploadError();
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array', cellDates: true });
      const parsed = parseWorkbook(wb);
      if (!parsed.employees.length && !parsed.training.length) {
        showUploadError('No recognizable data found. Make sure the workbook has an "Employees" sheet and a "Training Records" sheet with headers in the first row.');
        return;
      }
      DATA = parsed;
      fileName = file.name;
      saveLocal();
      enterApp();
    } catch (err) {
      showUploadError('Could not read that file: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}
function showUploadError(msg) { const el = document.getElementById('upload-error'); el.textContent = msg; el.style.display = 'block'; }
function hideUploadError() { document.getElementById('upload-error').style.display = 'none'; }

function evDragOver(e) { e.preventDefault(); document.getElementById('drop-zone').classList.add('over'); }
function evDragLeave(e) { document.getElementById('drop-zone').classList.remove('over'); }
function evDrop(e) {
  e.preventDefault();
  document.getElementById('drop-zone').classList.remove('over');
  if (e.dataTransfer.files.length) readFile(e.dataTransfer.files[0]);
}
function evFileInput(e) { if (e.target.files.length) readFile(e.target.files[0]); }

/* ───────────────────────── TEMPLATE / SAMPLE / BLANK ───────────────────────── */
function buildWorkbook(data) {
  const empRows = data.employees.map(e => ({
    'Employee ID': e.id, 'Full Name': e.name, 'Personal Email': e.personalEmail, 'Work Email': e.workEmail, 'Department': e.department,
    'Job Title': e.title, 'Manager': e.manager, 'Location': e.location,
    'Join Date': e.joinDate, 'Status': e.status, 'Exit Date': e.exitDate,
  }));
  const trnRows = data.training.map(t => ({
    'Record ID': t.recordId, 'Employee ID': t.employeeId, 'Employee Name': t.employeeName,
    'Training Name': t.trainingName, 'Category': t.category, 'Assigned Date': t.assignedDate,
    'Due Date': t.dueDate, 'Completed Date': t.completedDate, 'Status': t.status, 'Notes': t.notes,
  }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(empRows), EMP_SHEET);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(trnRows), TRN_SHEET);
  return wb;
}

function downloadTemplate() {
  const sample = {
    employees: [{
      id: 'EMP-1001', name: 'Jordan Smith', personalEmail: 'jordan.smith.personal@gmail.com', workEmail: 'jordan.smith@example.com', department: 'Recruiting',
      title: 'Senior Recruiter', manager: 'Alex Rivera', location: 'Remote',
      joinDate: todayISO(), status: 'Active', exitDate: '',
    }],
    training: [{
      recordId: 'TR-0001', employeeId: 'EMP-1001', employeeName: 'Jordan Smith',
      trainingName: 'Code of Conduct', category: 'Compliance', assignedDate: todayISO(),
      dueDate: todayISO(), completedDate: '', status: 'Not Started', notes: '',
    }],
  };
  XLSX.writeFile(buildWorkbook(sample), 'LD-Dashboard-Template.xlsx');
  toast('Template downloaded');
}

function exportWorkbook() {
  const name = (fileName ? fileName.replace(/\.xlsx?$/i, '') : 'LD-Dashboard') + '-export.xlsx';
  XLSX.writeFile(buildWorkbook(DATA), name);
  dirty = false;
  updateUnsavedPill();
  toast('Workbook exported — share it with your team');
}

function loadSampleData() {
  DATA = generateSampleData();
  fileName = 'sample-data.xlsx';
  saveLocal();
  enterApp();
}
function startBlank() {
  DATA = { employees: [], training: [] };
  fileName = '';
  saveLocal();
  enterApp();
}

function generateSampleData() {
  const depts = ['Recruiting', 'Sales', 'Engineering', 'HR', 'Finance', 'Operations'];
  const names = ['Jordan Smith', 'Avery Johnson', 'Taylor Brown', 'Morgan Davis', 'Casey Wilson',
    'Riley Moore', 'Jamie Taylor', 'Drew Anderson', 'Cameron Thomas', 'Skyler Jackson',
    'Reese White', 'Parker Harris', 'Quinn Martin', 'Rowan Clark'];
  const trainings = [
    { n: 'Code of Conduct', c: 'Compliance' },
    { n: 'Data Security & Privacy', c: 'Compliance' },
    { n: 'Anti-Harassment Training', c: 'Compliance' },
    { n: 'JobDiva Fundamentals', c: 'Technical' },
    { n: 'ATS Best Practices', c: 'Technical' },
    { n: 'Client Communication Skills', c: 'Onboarding' },
  ];
  const employees = names.map((name, i) => {
    const dept = depts[i % depts.length];
    const joinDaysAgo = 7 + i * 11;
    const join = new Date(Date.now() - joinDaysAgo * 86400000);
    const inactive = i % 7 === 6;
    return {
      id: 'EMP-' + (1001 + i), name, personalEmail: '', workEmail: name.toLowerCase().replace(' ', '.') + '@honorvet.com',
      department: dept, title: dept + ' Associate', manager: names[(i + 3) % names.length],
      location: i % 3 === 0 ? 'Remote' : 'Onsite', joinDate: join.toISOString().slice(0, 10),
      status: inactive ? 'Inactive' : 'Active',
      exitDate: inactive ? new Date(Date.now() - 3 * 86400000).toISOString().slice(0, 10) : '',
    };
  });
  const training = [];
  employees.forEach((emp, i) => {
    trainings.forEach((t, j) => {
      if ((i + j) % 4 === 3) return; // skip some combos for variety
      const assigned = new Date(new Date(emp.joinDate).getTime() + 2 * 86400000);
      const due = new Date(assigned.getTime() + 21 * 86400000);
      const roll = (i * 3 + j) % 5;
      let status, completedDate = '';
      if (roll === 0) { status = 'Completed'; completedDate = new Date(due.getTime() - 3 * 86400000).toISOString().slice(0, 10); }
      else if (roll === 1) { status = 'Completed'; completedDate = new Date(due.getTime() + 2 * 86400000).toISOString().slice(0, 10); }
      else if (roll === 2) { status = 'In Progress'; }
      else if (roll === 3) { status = 'Not Started'; due.setDate(due.getDate() - 30); } // force overdue
      else { status = 'Not Started'; }
      training.push({
        recordId: uid('TR'), employeeId: emp.id, employeeName: emp.name,
        trainingName: t.n, category: t.c,
        assignedDate: assigned.toISOString().slice(0, 10),
        dueDate: due.toISOString().slice(0, 10),
        completedDate, status, notes: '',
      });
    });
  });
  return { employees, training };
}

/* ───────────────────────── LOCAL STORAGE ───────────────────────── */
function saveLocal() {
  try {
    localStorage.setItem(LS_KEY, JSON.stringify({ employees: DATA.employees, training: DATA.training, fileName, savedAt: Date.now() }));
  } catch (e) {}
}
const saveLocalDebounced = debounce(saveLocal, 400);

function markDirty() {
  dirty = true;
  saveLocalDebounced();
  updateUnsavedPill();
}
function updateUnsavedPill() {
  const pill = document.getElementById('unsaved-pill');
  if (pill) pill.classList.toggle('show', dirty);
}

function checkForResumableData() {
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (!raw) return;
    const saved = JSON.parse(raw);
    if (!saved || (!saved.employees?.length && !saved.training?.length)) return;
    document.getElementById('resume-card').style.display = 'flex';
    document.getElementById('resume-label').textContent = saved.fileName ? `Resume "${saved.fileName}"` : 'Resume your last session';
    document.getElementById('resume-sub').textContent =
      `${saved.employees.length} employees · ${saved.training.length} training records · saved ${new Date(saved.savedAt).toLocaleString()}`;
  } catch (e) {}
}
function resumeLocalData() {
  try {
    const saved = JSON.parse(localStorage.getItem(LS_KEY));
    DATA = { employees: saved.employees || [], training: saved.training || [] };
    fileName = saved.fileName || '';
    enterApp();
  } catch (e) { showUploadError('Could not restore saved data.'); }
}

/* ───────────────────────── APP SHELL / NAV ───────────────────────── */
function enterApp() {
  document.getElementById('upload-screen').style.display = 'none';
  document.getElementById('app-shell').classList.add('active');
  document.getElementById('file-name-label').textContent = fileName ? fileName : 'Unsaved session';
  dirty = false;
  updateUnsavedPill();
  renderAll();
}
function goToLanding() {
  document.getElementById('app-shell').classList.remove('active');
  document.getElementById('upload-screen').style.display = 'flex';
  checkForResumableData();
}
function switchTab(name) {
  document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t.dataset.view === name));
  document.querySelectorAll('.view').forEach(v => v.classList.toggle('active', v.id === 'view-' + name));
  if (name === 'overview') renderOverview();
}

function renderAll() {
  populateDeptDatalist();
  populateTrainingDatalist();
  populateEmployeeFilterDept();
  renderEmployeesTable();
  renderTrainingTable();
  renderOverview();
}

function toast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toast._t);
  toast._t = setTimeout(() => el.classList.remove('show'), 2600);
}

function closeModal(id) { document.getElementById(id).classList.remove('show'); }
function openModal(id) { document.getElementById(id).classList.add('show'); }

function showConfirm(title, body, onConfirm) {
  document.getElementById('confirm-title').textContent = title;
  document.getElementById('confirm-body').textContent = body;
  const btn = document.getElementById('confirm-action-btn');
  const freshBtn = btn.cloneNode(true);
  btn.parentNode.replaceChild(freshBtn, btn);
  freshBtn.onclick = () => { onConfirm(); closeModal('modal-confirm'); };
  openModal('modal-confirm');
}

function confirmReset() {
  showConfirm('Reset all data?', 'This clears every employee and training record stored in this browser. Export a workbook first if you want to keep a copy.', () => {
    localStorage.removeItem(LS_KEY);
    DATA = { employees: [], training: [] };
    fileName = '';
    dirty = false;
    goToLanding();
    toast('Data reset');
  });
}

/* ───────────────────────── EMPLOYEES ───────────────────────── */
function populateDeptDatalist() {
  const depts = [...new Set(DATA.employees.map(e => e.department).filter(Boolean))].sort();
  document.getElementById('dept-list').innerHTML = depts.map(d => `<option value="${escapeHtml(d)}">`).join('');
}
function populateEmployeeFilterDept() {
  const sel = document.getElementById('emp-filter-dept');
  const current = sel.value;
  const depts = [...new Set(DATA.employees.map(e => e.department).filter(Boolean))].sort();
  sel.innerHTML = '<option value="">All departments</option>' + depts.map(d => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`).join('');
  sel.value = current;
}
function populateEmployeeDropdown(selectedId) {
  const sel = document.getElementById('trn-employee');
  const active = DATA.employees.slice().sort((a, b) => a.name.localeCompare(b.name));
  sel.innerHTML = '<option value="">Select employee…</option>' +
    active.map(e => `<option value="${escapeHtml(e.id)}" ${e.id === selectedId ? 'selected' : ''}>${escapeHtml(e.name)} (${escapeHtml(e.id)})</option>`).join('');
}

function toggleExitDate() {
  document.getElementById('emp-exit-field').style.display = document.getElementById('emp-status').value === 'Inactive' ? 'block' : 'none';
}

function openEmployeeModal(id) {
  const emp = id ? DATA.employees.find(e => e.id === id) : null;
  document.getElementById('emp-modal-title').textContent = emp ? 'Edit Employee' : 'Add Employee';
  document.getElementById('emp-edit-id').value = emp ? emp.id : '';
  document.getElementById('emp-id').value = emp ? emp.id : uid('EMP');
  document.getElementById('emp-id').disabled = !!emp;
  document.getElementById('emp-name').value = emp?.name || '';
  document.getElementById('emp-personal-email').value = emp?.personalEmail || '';
  document.getElementById('emp-work-email').value = emp?.workEmail || '';
  document.getElementById('emp-dept').value = emp?.department || '';
  document.getElementById('emp-title').value = emp?.title || '';
  document.getElementById('emp-manager').value = emp?.manager || '';
  document.getElementById('emp-location').value = emp?.location || '';
  document.getElementById('emp-join').value = emp?.joinDate || todayISO();
  document.getElementById('emp-status').value = emp?.status || 'Active';
  document.getElementById('emp-exit').value = emp?.exitDate || '';
  toggleExitDate();
  openModal('modal-employee');
}

function saveEmployee() {
  const name = document.getElementById('emp-name').value.trim();
  if (!name) { toast('Full name is required'); return; }
  const editId = document.getElementById('emp-edit-id').value;
  const id = document.getElementById('emp-id').value.trim() || uid('EMP');
  const status = document.getElementById('emp-status').value;
  const record = {
    id, name,
    personalEmail: document.getElementById('emp-personal-email').value.trim(),
    workEmail: document.getElementById('emp-work-email').value.trim(),
    department: document.getElementById('emp-dept').value.trim(),
    title: document.getElementById('emp-title').value.trim(),
    manager: document.getElementById('emp-manager').value.trim(),
    location: document.getElementById('emp-location').value.trim(),
    joinDate: document.getElementById('emp-join').value,
    status,
    exitDate: status === 'Inactive' ? document.getElementById('emp-exit').value : '',
  };
  if (editId) {
    const idx = DATA.employees.findIndex(e => e.id === editId);
    if (idx !== -1) DATA.employees[idx] = record;
    // keep training rows' denormalized name in sync
    DATA.training.forEach(t => { if (t.employeeId === editId) t.employeeName = name; });
  } else {
    DATA.employees.push(record);
  }
  closeModal('modal-employee');
  markDirty();
  renderAll();
  toast('Employee saved');
}

function deleteEmployee(id) {
  const emp = DATA.employees.find(e => e.id === id);
  const linkedCount = DATA.training.filter(t => t.employeeId === id).length;
  showConfirm('Remove this employee?',
    `${emp?.name || id} will be removed` + (linkedCount ? ` along with ${linkedCount} linked training record(s).` : '.'),
    () => {
      DATA.employees = DATA.employees.filter(e => e.id !== id);
      DATA.training = DATA.training.filter(t => t.employeeId !== id);
      markDirty();
      renderAll();
      toast('Employee removed');
    });
}

function renderEmployeesTable() {
  const q = document.getElementById('emp-search').value.toLowerCase();
  const fStatus = document.getElementById('emp-filter-status').value;
  const fDept = document.getElementById('emp-filter-dept').value;
  const rows = DATA.employees.filter(e => {
    if (fStatus && e.status !== fStatus) return false;
    if (fDept && e.department !== fDept) return false;
    if (q && !(`${e.id} ${e.name} ${e.personalEmail} ${e.workEmail} ${e.manager}`.toLowerCase().includes(q))) return false;
    return true;
  }).sort((a, b) => a.name.localeCompare(b.name));

  const tbody = document.querySelector('#table-employees tbody');
  if (!rows.length) {
    tbody.innerHTML = `<tr class="empty-row"><td colspan="10">No employees match these filters.</td></tr>`;
    return;
  }
  tbody.innerHTML = rows.map(e => `
    <tr>
      <td>${escapeHtml(e.id)}</td>
      <td><strong>${escapeHtml(e.name)}</strong>${e.personalEmail ? `<div class="field-hint">personal: ${escapeHtml(e.personalEmail)}</div>` : ''}</td>
      <td>${e.workEmail ? escapeHtml(e.workEmail) : '<span class="field-hint">—</span>'}</td>
      <td>${escapeHtml(e.department) || '—'}</td>
      <td>${escapeHtml(e.title) || '—'}</td>
      <td>${escapeHtml(e.manager) || '—'}</td>
      <td>${fmtDate(e.joinDate)}</td>
      <td><span class="badge badge-${e.status.toLowerCase()}">${e.status}</span></td>
      <td>${e.status === 'Inactive' ? fmtDate(e.exitDate) : '—'}</td>
      <td class="row-actions">
        <button class="icon-btn" title="Edit" onclick="openEmployeeModal('${e.id}')">✏️</button>
        <button class="icon-btn danger" title="Delete" onclick="deleteEmployee('${e.id}')">🗑️</button>
      </td>
    </tr>`).join('');
}

/* ───────────────────────── TRAINING RECORDS ───────────────────────── */
function populateTrainingDatalist() {
  const names = [...new Set(DATA.training.map(t => t.trainingName).filter(Boolean))].sort();
  document.getElementById('training-list').innerHTML = names.map(n => `<option value="${escapeHtml(n)}">`).join('');
}

function computeEffectiveStatus(t) {
  if (t.status === 'Completed') return 'Completed';
  if (t.dueDate && t.dueDate < todayISO()) return 'Overdue';
  return t.status || 'Not Started';
}

function toggleCompletedDate() {
  const status = document.getElementById('trn-status').value;
  const field = document.getElementById('trn-completed-field');
  field.style.display = status === 'Completed' ? 'block' : 'none';
  if (status === 'Completed' && !document.getElementById('trn-completed').value) {
    document.getElementById('trn-completed').value = todayISO();
  }
}

function openTrainingModal(recordId) {
  const rec = recordId ? DATA.training.find(t => t.recordId === recordId) : null;
  document.getElementById('trn-modal-title').textContent = rec ? 'Edit Training Record' : 'Add Training Record';
  document.getElementById('trn-edit-id').value = rec ? rec.recordId : '';
  populateEmployeeDropdown(rec?.employeeId);
  document.getElementById('trn-name').value = rec?.trainingName || '';
  document.getElementById('trn-category').value = rec?.category || '';
  document.getElementById('trn-assigned').value = rec?.assignedDate || todayISO();
  document.getElementById('trn-due').value = rec?.dueDate || '';
  document.getElementById('trn-status').value = rec?.status || 'Not Started';
  document.getElementById('trn-completed').value = rec?.completedDate || '';
  document.getElementById('trn-notes').value = rec?.notes || '';
  toggleCompletedDate();
  openModal('modal-training');
}

function saveTraining() {
  const employeeId = document.getElementById('trn-employee').value;
  const trainingName = document.getElementById('trn-name').value.trim();
  if (!employeeId || !trainingName) { toast('Employee and training name are required'); return; }
  const emp = DATA.employees.find(e => e.id === employeeId);
  const editId = document.getElementById('trn-edit-id').value;
  const status = document.getElementById('trn-status').value;
  const record = {
    recordId: editId || uid('TR'),
    employeeId, employeeName: emp ? emp.name : '',
    trainingName,
    category: document.getElementById('trn-category').value.trim(),
    assignedDate: document.getElementById('trn-assigned').value,
    dueDate: document.getElementById('trn-due').value,
    completedDate: status === 'Completed' ? (document.getElementById('trn-completed').value || todayISO()) : '',
    status,
    notes: document.getElementById('trn-notes').value.trim(),
  };
  if (editId) {
    const idx = DATA.training.findIndex(t => t.recordId === editId);
    if (idx !== -1) DATA.training[idx] = record;
  } else {
    DATA.training.push(record);
  }
  closeModal('modal-training');
  markDirty();
  renderAll();
  toast('Training record saved');
}

function deleteTraining(recordId) {
  const rec = DATA.training.find(t => t.recordId === recordId);
  showConfirm('Remove this training record?', `"${rec?.trainingName}" for ${rec?.employeeName} will be deleted.`, () => {
    DATA.training = DATA.training.filter(t => t.recordId !== recordId);
    markDirty();
    renderAll();
    toast('Training record removed');
  });
}

function inlineStatusChange(recordId, newStatus) {
  const rec = DATA.training.find(t => t.recordId === recordId);
  if (!rec) return;
  rec.status = newStatus;
  rec.completedDate = newStatus === 'Completed' ? (rec.completedDate || todayISO()) : '';
  markDirty();
  renderAll();
  toast('Status updated');
}

function renderTrainingTable() {
  const q = document.getElementById('trn-search').value.toLowerCase();
  const fStatus = document.getElementById('trn-filter-status').value;
  const rows = DATA.training.filter(t => {
    const eff = computeEffectiveStatus(t);
    if (fStatus && eff !== fStatus) return false;
    if (q && !(`${t.employeeName} ${t.trainingName}`.toLowerCase().includes(q))) return false;
    return true;
  }).sort((a, b) => (a.dueDate || '9999').localeCompare(b.dueDate || '9999'));

  const tbody = document.querySelector('#table-training tbody');
  if (!rows.length) {
    tbody.innerHTML = `<tr class="empty-row"><td colspan="9">No training records match these filters.</td></tr>`;
    return;
  }
  tbody.innerHTML = rows.map(t => {
    const eff = computeEffectiveStatus(t);
    const badgeClass = eff === 'Overdue' ? 'overdue' : eff.toLowerCase().replace(' ', '');
    return `
    <tr>
      <td><strong>${escapeHtml(t.employeeName)}</strong></td>
      <td>${escapeHtml(t.trainingName)}</td>
      <td>${escapeHtml(t.category) || '—'}</td>
      <td>${fmtDate(t.assignedDate)}</td>
      <td>${fmtDate(t.dueDate)}</td>
      <td>${fmtDate(t.completedDate)}</td>
      <td>
        <select class="status-select" onchange="inlineStatusChange('${t.recordId}', this.value)">
          ${TRN_STATUSES.map(s => `<option value="${s}" ${t.status === s ? 'selected' : ''}>${s}</option>`).join('')}
        </select>
        ${eff === 'Overdue' ? '<span class="badge badge-overdue" style="margin-left:6px">Overdue</span>' : ''}
      </td>
      <td>${escapeHtml(t.notes) || '—'}</td>
      <td class="row-actions">
        <button class="icon-btn" title="Edit" onclick="openTrainingModal('${t.recordId}')">✏️</button>
        <button class="icon-btn danger" title="Delete" onclick="deleteTraining('${t.recordId}')">🗑️</button>
      </td>
    </tr>`;
  }).join('');
}

/* ───────────────────────── OVERVIEW ───────────────────────── */
function renderOverview() {
  const emps = DATA.employees;
  const trn = DATA.training;
  const active = emps.filter(e => e.status === 'Active');
  const inactive = emps.filter(e => e.status === 'Inactive');
  const today = todayISO();
  const in7 = new Date(Date.now() + 7 * 86400000).toISOString().slice(0, 10);
  const in30 = new Date(Date.now() - 30 * 86400000).toISOString().slice(0, 10);

  const newHires30 = emps.filter(e => e.joinDate && e.joinDate >= in30).length;
  const completed = trn.filter(t => t.status === 'Completed').length;
  const overdue = trn.filter(t => computeEffectiveStatus(t) === 'Overdue');
  const dueThisWeek = trn.filter(t => t.status !== 'Completed' && t.dueDate && t.dueDate >= today && t.dueDate <= in7).length;
  const completionRate = trn.length ? Math.round((completed / trn.length) * 100) : 0;

  const kpis = [
    { label: 'Total Employees', value: emps.length, sub: `${active.length} active · ${inactive.length} inactive` },
    { label: 'Active', value: active.length, cls: 'c-success' },
    { label: 'Inactive', value: inactive.length, cls: '' },
    { label: 'New Hires (30d)', value: newHires30, cls: 'c-sky' },
    { label: 'Training Completion', value: completionRate + '%', cls: 'c-teal', sub: `${completed} of ${trn.length} records` },
    { label: 'Overdue Trainings', value: overdue.length, cls: overdue.length ? 'c-danger' : '' },
    { label: 'Due This Week', value: dueThisWeek, cls: 'c-warn' },
  ];
  document.getElementById('kpi-grid').innerHTML = kpis.map(k => `
    <div class="kpi-card">
      <div class="kpi-label">${k.label}</div>
      <div class="kpi-value ${k.cls || ''}">${k.value}</div>
      ${k.sub ? `<div class="kpi-sub">${k.sub}</div>` : ''}
    </div>`).join('');

  renderStatusChart(trn);
  renderDeptCompletionChart(emps, trn);
  renderHeadcountChart(active);
  renderHiresChart(emps);
  renderOverdueTable(overdue);
}

function destroyChart(key) { if (charts[key]) { charts[key].destroy(); charts[key] = null; } }

function renderStatusChart(trn) {
  const counts = { 'Completed': 0, 'In Progress': 0, 'Not Started': 0, 'Overdue': 0 };
  trn.forEach(t => { counts[computeEffectiveStatus(t)] = (counts[computeEffectiveStatus(t)] || 0) + 1; });
  destroyChart('status');
  const ctx = document.getElementById('chart-status');
  if (!trn.length) { ctx.getContext('2d').clearRect(0, 0, ctx.width, ctx.height); return; }
  charts.status = new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels: Object.keys(counts),
      datasets: [{ data: Object.values(counts), backgroundColor: ['#10B981', '#0277BD', '#94A3B8', '#EF4444'], borderWidth: 0 }],
    },
    options: { plugins: { legend: { position: 'bottom', labels: { boxWidth: 12, font: { size: 11 } } } }, maintainAspectRatio: false },
  });
}

function renderDeptCompletionChart(emps, trn) {
  const depts = [...new Set(emps.map(e => e.department).filter(Boolean))].sort();
  const rates = depts.map(d => {
    const ids = new Set(emps.filter(e => e.department === d).map(e => e.id));
    const recs = trn.filter(t => ids.has(t.employeeId));
    if (!recs.length) return 0;
    return Math.round((recs.filter(t => t.status === 'Completed').length / recs.length) * 100);
  });
  destroyChart('dept');
  const ctx = document.getElementById('chart-dept');
  if (!depts.length) { ctx.getContext('2d').clearRect(0, 0, ctx.width, ctx.height); return; }
  charts.dept = new Chart(ctx, {
    type: 'bar',
    data: { labels: depts, datasets: [{ label: 'Completion %', data: rates, backgroundColor: '#00897B', borderRadius: 4, maxBarThickness: 36 }] },
    options: { scales: { y: { beginAtZero: true, max: 100, ticks: { callback: v => v + '%' } } }, plugins: { legend: { display: false } }, maintainAspectRatio: false },
  });
}

function renderHeadcountChart(active) {
  const depts = [...new Set(active.map(e => e.department).filter(Boolean))].sort();
  const counts = depts.map(d => active.filter(e => e.department === d).length);
  destroyChart('headcount');
  const ctx = document.getElementById('chart-headcount');
  if (!depts.length) { ctx.getContext('2d').clearRect(0, 0, ctx.width, ctx.height); return; }
  charts.headcount = new Chart(ctx, {
    type: 'bar',
    data: { labels: depts, datasets: [{ label: 'Active employees', data: counts, backgroundColor: '#0A66C2', borderRadius: 4, maxBarThickness: 36 }] },
    options: { scales: { y: { beginAtZero: true, ticks: { precision: 0 } } }, plugins: { legend: { display: false } }, maintainAspectRatio: false },
  });
}

function renderHiresChart(emps) {
  const weeks = [];
  for (let i = 11; i >= 0; i--) {
    const start = new Date(Date.now() - i * 7 * 86400000);
    weeks.push(start);
  }
  const labels = weeks.map(w => `${w.getMonth() + 1}/${w.getDate()}`);
  const counts = weeks.map((w, idx) => {
    const start = w.toISOString().slice(0, 10);
    const end = (idx < weeks.length - 1 ? weeks[idx + 1] : new Date(Date.now() + 7 * 86400000)).toISOString().slice(0, 10);
    return emps.filter(e => e.joinDate && e.joinDate >= start && e.joinDate < end).length;
  });
  destroyChart('hires');
  const ctx = document.getElementById('chart-hires');
  charts.hires = new Chart(ctx, {
    type: 'bar',
    data: { labels, datasets: [{ label: 'New hires', data: counts, backgroundColor: '#0277BD', borderRadius: 4, maxBarThickness: 24 }] },
    options: { scales: { y: { beginAtZero: true, ticks: { precision: 0 } } }, plugins: { legend: { display: false } }, maintainAspectRatio: false },
  });
}

function renderOverdueTable(overdue) {
  document.getElementById('overdue-count-label').textContent = overdue.length ? `${overdue.length} record(s)` : '';
  const tbody = document.querySelector('#table-overdue tbody');
  if (!overdue.length) {
    tbody.innerHTML = `<tr class="empty-row"><td colspan="5">Nothing overdue — nice work.</td></tr>`;
    return;
  }
  const sorted = overdue.slice().sort((a, b) => a.dueDate.localeCompare(b.dueDate));
  tbody.innerHTML = sorted.map(t => {
    const emp = DATA.employees.find(e => e.id === t.employeeId);
    return `<tr>
      <td><strong>${escapeHtml(t.employeeName)}</strong></td>
      <td>${escapeHtml(emp?.department) || '—'}</td>
      <td>${escapeHtml(t.trainingName)}</td>
      <td>${fmtDate(t.dueDate)}</td>
      <td><span class="badge badge-overdue">${daysBetween(t.dueDate, todayISO())} days</span></td>
    </tr>`;
  }).join('');
}

/* ───────────────────────── BOOT ───────────────────────── */
document.addEventListener('DOMContentLoaded', () => {
  checkForResumableData();
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') document.querySelectorAll('.modal-overlay.show').forEach(m => m.classList.remove('show'));
  });
  window.addEventListener('beforeunload', e => {
    if (dirty) { e.preventDefault(); e.returnValue = ''; }
  });
});
