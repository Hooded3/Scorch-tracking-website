/* GREENFIELDS TEA SCORCH TRACKER – PHP/MySQL version (full) */

const API_BASE = '/greenfields/api/';

let state = { vehicles: [], routes: [], records: [], initialized: false };
let currentUser = null;
let currentUserRole = null;
let pendingDeleteRecordId = null;
let refreshInterval = null;

// ─────────────────────────────────────────────────────────────
//  AUTH & SESSION MANAGEMENT
// ─────────────────────────────────────────────────────────────
async function checkSession() {
    try {
        const res = await fetch(API_BASE + 'get_data.php');
        const data = await res.json();
        if (data.error === 'Unauthorized') {
            // not logged in
            document.getElementById('login-panel').style.display = 'flex';
            document.getElementById('main-app').style.display = 'none';
            if (refreshInterval) clearInterval(refreshInterval);
            return false;
        } else {
            const user = JSON.parse(sessionStorage.getItem('user') || '{}');
            if (user.email) {
                currentUser = user;
                currentUserRole = user.role;
                document.getElementById('user-info').textContent = `👤 ${user.email} (${user.role})`;
                document.getElementById('login-panel').style.display = 'none';
                document.getElementById('main-app').style.display = 'block';
                const adminElements = ['users-tab-btn', 'admin-tab-btn', 'upload-card'];
                adminElements.forEach(id => {
                    const el = document.getElementById(id);
                    if (el) el.style.display = currentUserRole === 'admin' ? '' : 'none';
                });
                await loadData();
                startAutoRefresh();
                if (currentUserRole === 'admin') {
                    loadPendingUsers();
                    loadPendingVehicles();
                    loadPendingRoutes();
                    loadDeleteRequests();
                    loadApprovedUsers();
                }
                return true;
            } else {
                logout();
                return false;
            }
        }
    } catch(e) {
        console.error(e);
        return false;
    }
}

async function login(email, password) {
    const res = await fetch(API_BASE + 'login.php', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email, password })
    });
    const data = await res.json();
    if (data.success) {
        sessionStorage.setItem('user', JSON.stringify({ email: data.email, role: data.role }));
        await checkSession();
        toast('Login successful', 'success');
    } else {
        toast(data.message, 'error');
        document.getElementById('login-error').textContent = data.message;
        document.getElementById('login-error').style.display = 'block';
    }
}

async function register(email, password) {
    const res = await fetch(API_BASE + 'register.php', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email, password })
    });
    const data = await res.json();
    if (data.success) {
        toast('Registration submitted. Wait for admin approval.', 'info');
        document.getElementById('login-email').value = '';
        document.getElementById('login-password').value = '';
        document.getElementById('login-error').style.display = 'none';
    } else {
        toast(data.message, 'error');
        document.getElementById('login-error').textContent = data.message;
        document.getElementById('login-error').style.display = 'block';
    }
}

async function logout() {
    await fetch(API_BASE + 'logout.php', { method: 'POST' });
    sessionStorage.removeItem('user');
    document.getElementById('login-panel').style.display = 'flex';
    document.getElementById('main-app').style.display = 'none';
    if (refreshInterval) clearInterval(refreshInterval);
    state = { vehicles: [], routes: [], records: [], initialized: false };
}

// ─────────────────────────────────────────────────────────────
//  DATA LOADING & INITIALIZATION
// ─────────────────────────────────────────────────────────────
async function loadData() {
    try {
        const res = await fetch(API_BASE + 'get_data.php');
        const data = await res.json();
        if (data.error) throw new Error(data.error);
        state.vehicles = data.vehicles || [];
        state.routes = data.routes || [];
        state.records = data.records || [];
        // Determine if data already exists (upload lock)
        state.initialized = (state.vehicles.length > 0 || state.routes.length > 0 || state.records.length > 0);
        renderAll();
        renderUploadLockState();
        setDbStatus('ok');
    } catch(e) {
        console.error(e);
        setDbStatus('error');
        toast('Error loading data', 'error');
    }
}

function startAutoRefresh() {
    if (refreshInterval) clearInterval(refreshInterval);
    refreshInterval = setInterval(() => loadData(), 30000);
}

function setDbStatus(s) {
    const el = document.getElementById('db-status');
    const map = {
        ok: { text: '🟢 Live', cls: 'sync-badge sync-ok' },
        error: { text: '🔴 DB Error', cls: 'sync-badge sync-err' }
    };
    const { text, cls } = map[s] || { text: '⏳ Connecting…', cls: 'sync-badge' };
    el.textContent = text;
    el.className = cls;
}

function renderUploadLockState() {
    const zone = document.getElementById('upload-zone');
    const msg = document.getElementById('upload-msg');
    if (state.initialized) {
        if (zone) zone.style.display = 'none';
        if (msg) {
            msg.innerHTML = '✓ Fleet data loaded. Upload locked.';
            msg.className = 'upload-msg ok';
            msg.style.display = 'block';
        }
    } else {
        if (zone) zone.style.display = '';
        if (msg) msg.style.display = 'none';
    }
}

// ─────────────────────────────────────────────────────────────
//  EXCEL UPLOAD (admin only, one‑time)
// ─────────────────────────────────────────────────────────────
async function handleSpreadsheetUpload(file) {
    if (currentUserRole !== 'admin') {
        toast('Only admin can upload', 'error');
        return;
    }
    if (state.initialized) {
        toast('Database already initialized – upload locked', 'error');
        return;
    }

    const reader = new FileReader();
    reader.onload = async (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });

            // Detect month and year from header row
            const monthNames = ['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'];
            let detectedMonth = null;
            let detectedYear = new Date().getFullYear();
            const headerRow = rows[0] || [];
            for (let cell of headerRow) {
                if (!cell) continue;
                const up = String(cell).trim().toUpperCase().substring(0,3);
                const idx = monthNames.indexOf(up);
                if (idx >= 0) detectedMonth = idx + 1;
                const yearMatch = String(cell).match(/\b(20\d{2})\b/);
                if (yearMatch) detectedYear = parseInt(yearMatch[1]);
            }

            if (!detectedMonth) {
                toast('Could not detect month from spreadsheet', 'error');
                return;
            }

            let vehicles = [], routes = [], records = [];
            let currentReg = null;

            for (let i = 2; i < rows.length; i++) {
                const row = rows[i];
                if (!row) continue;
                const reg = row[1] ? String(row[1]).trim().toUpperCase() : null;
                const route = row[2] ? String(row[2]).trim().toUpperCase() : null;

                if (reg && !['VEHICLE NO','TOTAL'].includes(reg)) {
                    currentReg = reg;
                    if (!vehicles.includes(reg)) vehicles.push(reg);
                }
                if (route && !['ROUTE','TOTAL'].includes(route)) {
                    if (!routes.includes(route)) routes.push(route);
                    if (currentReg && detectedMonth) {
                        for (let col = 3; col <= 33; col++) {
                            const val = row[col];
                            if (val && !isNaN(Number(val)) && Number(val) > 0) {
                                const day = col - 2;
                                const dateStr = `${detectedYear}-${String(detectedMonth).padStart(2,'0')}-${String(day).padStart(2,'0')}`;
                                records.push({
                                    date: dateStr,
                                    reg: currentReg,
                                    route: route,
                                    scorch: Number(val)
                                });
                            }
                        }
                    }
                }
            }

            // Send to server
            const res = await fetch(API_BASE + 'import_data.php', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ vehicles, routes, records })
            });
            const result = await res.json();
            if (result.success) {
                toast(result.message, 'success');
                await loadData();
                state.initialized = true;
                renderUploadLockState();
            } else {
                toast(result.error || 'Import failed', 'error');
            }
        } catch (err) {
            console.error(err);
            toast('Error parsing file: ' + err.message, 'error');
        }
    };
    reader.readAsArrayBuffer(file);
}

// ─────────────────────────────────────────────────────────────
//  ACTIONS (add record, request vehicle/route, delete request)
// ─────────────────────────────────────────────────────────────
async function addRecord(date, reg, route, scorch) {
    const res = await fetch(API_BASE + 'add_record.php', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ date, reg, route, scorch })
    });
    const data = await res.json();
    if (data.success) {
        toast('Entry saved', 'success');
        loadData();
    } else {
        toast(data.error || 'Error saving entry', 'error');
    }
}

async function requestAddVehicle(reg) {
    const res = await fetch(API_BASE + 'request_vehicle.php', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ reg })
    });
    const data = await res.json();
    if (data.success) {
        toast('Vehicle request sent to admin', 'success');
    } else {
        toast(data.error || 'Request failed', 'error');
    }
}

async function requestAddRoute(route) {
    const res = await fetch(API_BASE + 'request_route.php', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ route })
    });
    const data = await res.json();
    if (data.success) {
        toast('Route request sent to admin', 'success');
    } else {
        toast(data.error || 'Request failed', 'error');
    }
}

async function requestDeleteRecord(recordId) {
    const res = await fetch(API_BASE + 'request_delete.php', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ record_id: recordId })
    });
    const data = await res.json();
    if (data.success) {
        toast('Deletion request sent to admin', 'info');
    } else {
        toast('Request failed', 'error');
    }
}

// ─────────────────────────────────────────────────────────────
//  ADMIN ACTIONS (approvals)
// ─────────────────────────────────────────────────────────────
async function loadPendingUsers() {
    const res = await fetch(API_BASE + 'get_pending_users.php');
    const users = await res.json();
    const container = document.getElementById('pending-users-list');
    if (!users.length) { container.innerHTML = '<div class="empty">No pending registrations</div>'; return; }
    container.innerHTML = users.map(u => `
        <div class="list-item">
            <div><strong>${u.email}</strong> <span class="date-chip">${new Date(u.created_at).toLocaleString()}</span></div>
            <div>
                <button class="btn btn-green btn-xs" data-approve-user="${u.id}">Approve</button>
                <button class="btn btn-red btn-xs" data-reject-user="${u.id}">Reject</button>
            </div>
        </div>
    `).join('');
}

async function approveUser(userId) {
    await fetch(API_BASE + 'approve_user.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ user_id: userId })
    });
    toast('User approved', 'success');
    loadPendingUsers();
    loadApprovedUsers();
}

async function rejectUser(userId) {
    await fetch(API_BASE + 'reject_user.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ user_id: userId })
    });
    toast('User rejected', 'info');
    loadPendingUsers();
}

async function loadApprovedUsers() {
    const res = await fetch(API_BASE + 'get_approved_users.php');
    const users = await res.json();
    const container = document.getElementById('approved-user-list');
    if (!users.length) { container.innerHTML = '<div class="empty">No approved users</div>'; return; }
    container.innerHTML = users.map(u => `
        <div class="list-item">
            <div><strong>${u.email}</strong> <span class="badge-once">${u.role}</span></div>
            ${u.role !== 'admin' ? `<button class="btn btn-red btn-xs" data-revoke-user="${u.id}">Revoke Access</button>` : ''}
        </div>
    `).join('');
}

async function revokeUser(userId) {
    if (!confirm('Revoke access for this user?')) return;
    await fetch(API_BASE + 'revoke_user.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ user_id: userId })
    });
    toast('Access revoked', 'info');
    loadApprovedUsers();
}

async function loadPendingVehicles() {
    const res = await fetch(API_BASE + 'get_pending_vehicles.php');
    const items = await res.json();
    const container = document.getElementById('pending-vehicles-list');
    if (!items.length) { container.innerHTML = '<div class="empty">None</div>'; return; }
    container.innerHTML = items.map(req => `
        <div class="list-item">
            <div><strong>${req.vehicle}</strong> <span class="date-chip">by ${req.requestedBy}</span></div>
            <div>
                <button class="btn btn-green btn-xs" data-approve-vehicle="${req.id}">Approve</button>
                <button class="btn btn-red btn-xs" data-reject-vehicle="${req.id}">Reject</button>
            </div>
        </div>
    `).join('');
}

async function approveVehicle(reqId) {
    await fetch(API_BASE + 'approve_vehicle.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ request_id: reqId })
    });
    toast('Vehicle added', 'success');
    loadPendingVehicles();
    loadData();
}

async function rejectVehicle(reqId) {
    await fetch(API_BASE + 'reject_vehicle.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ request_id: reqId })
    });
    toast('Request rejected', 'info');
    loadPendingVehicles();
}

async function loadPendingRoutes() {
    const res = await fetch(API_BASE + 'get_pending_routes.php');
    const items = await res.json();
    const container = document.getElementById('pending-routes-list');
    if (!items.length) { container.innerHTML = '<div class="empty">None</div>'; return; }
    container.innerHTML = items.map(req => `
        <div class="list-item">
            <div><strong>${req.route}</strong> <span class="date-chip">by ${req.requestedBy}</span></div>
            <div>
                <button class="btn btn-green btn-xs" data-approve-route="${req.id}">Approve</button>
                <button class="btn btn-red btn-xs" data-reject-route="${req.id}">Reject</button>
            </div>
        </div>
    `).join('');
}

async function approveRoute(reqId) {
    await fetch(API_BASE + 'approve_route.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ request_id: reqId })
    });
    toast('Route added', 'success');
    loadPendingRoutes();
    loadData();
}

async function rejectRoute(reqId) {
    await fetch(API_BASE + 'reject_route.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ request_id: reqId })
    });
    toast('Request rejected', 'info');
    loadPendingRoutes();
}

async function loadDeleteRequests() {
    const res = await fetch(API_BASE + 'get_delete_requests.php');
    const requests = await res.json();
    const container = document.getElementById('delete-requests-list');
    if (!requests.length) { container.innerHTML = '<div class="empty">No deletion requests</div>'; return; }
    container.innerHTML = requests.map(req => `
        <div class="list-item">
            <div><strong>${req.reg_number}</strong> - ${req.record_date} - ${req.scorch_kg} kg<br><span class="date-chip">by ${req.requestedBy}</span></div>
            <div>
                <button class="btn btn-green btn-xs" data-approve-del="${req.id}">Approve Delete</button>
                <button class="btn btn-ghost btn-xs" data-reject-del="${req.id}">Reject</button>
            </div>
        </div>
    `).join('');
}

async function approveDelete(reqId) {
    await fetch(API_BASE + 'approve_delete.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ request_id: reqId })
    });
    toast('Record deleted', 'success');
    loadDeleteRequests();
    loadData();
}

async function rejectDelete(reqId) {
    await fetch(API_BASE + 'reject_delete.php', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ request_id: reqId })
    });
    toast('Deletion request rejected', 'info');
    loadDeleteRequests();
}

// ─────────────────────────────────────────────────────────────
//  UI RENDER FUNCTIONS
// ─────────────────────────────────────────────────────────────
function renderAll() {
    renderSetup();
    renderEntryDropdowns();
    renderDayEntries();
    renderLog();
    populateMonthSelect();
    const curMon = document.getElementById('report-month')?.value;
    if (curMon) renderReport();
}

function renderSetup() {
    const vl = document.getElementById('vehicle-list');
    vl.innerHTML = state.vehicles.length === 0 ? '<div class="empty">No vehicles</div>' : state.vehicles.map(v => `<div class="list-item"><span class="reg-pill">${v}</span></div>`).join('');
    const rl = document.getElementById('route-list');
    rl.innerHTML = state.routes.length === 0 ? '<div class="empty">No routes</div>' : state.routes.map(r => `<div class="list-item"><span class="route-tag">${r}</span></div>`).join('');
}

function renderEntryDropdowns() {
    const regEl = document.getElementById('entry-reg');
    const prevR = regEl.value;
    regEl.innerHTML = '<option value="">— Select vehicle —</option>' + state.vehicles.map(v => `<option value="${v}">${v}</option>`).join('');
    if (prevR && state.vehicles.includes(prevR)) regEl.value = prevR;
    const routeEl = document.getElementById('entry-route');
    const prevRt = routeEl.value;
    routeEl.innerHTML = '<option value="">— Select route —</option>' + state.routes.map(r => `<option value="${r}">${r}</option>`).join('');
    if (prevRt && state.routes.includes(prevRt)) routeEl.value = prevRt;
    const logReg = document.getElementById('log-reg');
    const lPrev = logReg.value;
    logReg.innerHTML = '<option value="">All Vehicles</option>' + state.vehicles.map(v => `<option value="${v}">${v}</option>`).join('');
    if (lPrev && state.vehicles.includes(lPrev)) logReg.value = lPrev;
}

function renderDayEntries() {
    const date = document.getElementById('entry-date').value;
    const recs = state.records.filter(r => r.date === date);
    const total = recs.reduce((s, r) => s + parseFloat(r.scorch), 0);
    document.getElementById('today-total').textContent = recs.length ? `Total: ${total.toFixed(1)} kg` : '';
    const el = document.getElementById('today-list');
    if (!recs.length) { el.innerHTML = '<div class="empty">No entries</div>'; return; }
    el.innerHTML = recs.map(r => `
        <div class="entry-row">
            <span class="reg-pill er-reg">${r.reg}</span>
            <span class="er-route">${r.route}</span>
            <span class="er-kg">${r.scorch} kg${r.imported ? '<span class="imported-chip">imported</span>' : ''}</span>
            <button class="btn btn-red btn-xs" data-request-delete="${r.id}">✕ Request Delete</button>
        </div>
    `).join('');
}

function renderLog() {
    const fReg = document.getElementById('log-reg')?.value || '';
    const fMon = document.getElementById('log-month')?.value || '';
    let data = [...state.records];
    if (fReg) data = data.filter(r => r.reg === fReg);
    if (fMon) data = data.filter(r => r.date.startsWith(fMon));
    data.sort((a,b) => b.date.localeCompare(a.date) || a.reg.localeCompare(b.reg));
    const total = data.reduce((s,r) => s + parseFloat(r.scorch), 0);
    document.getElementById('log-stats').innerHTML = `<div class="stat-card"><div class="stat-num">${data.length}</div><div class="stat-label">Records</div></div><div class="stat-card"><div class="stat-num amber">${total.toFixed(1)}</div><div class="stat-label">Total Scorch (kg)</div></div>`;
    const el = document.getElementById('log-table');
    if (!data.length) { el.innerHTML = '<div class="empty">No records match</div>'; return; }
    el.innerHTML = `<table><thead><tr><th>Date</th><th>Reg</th><th>Route</th><th>Scorch (kg)</th><th>Added by</th><th></th></tr></thead><tbody>${data.map(r => `<tr><td>${fmtDate(r.date)}</span></td><td>${r.reg}</span></td><td>${r.route}</span></td><td>${r.scorch}</span></td><td>${r.createdBy || (r.imported ? 'admin' : '?')}</span></td><td><button class="btn btn-red btn-xs" data-request-delete="${r.id}">✕ Request Delete</button></td></tr>`).join('')}</tbody></table>`;
}

function renderReport() {
    const mon = document.getElementById('report-month').value;
    if (!mon) { document.getElementById('report-body').innerHTML = '<div class="empty">Select a month</div>'; return; }
    const recs = state.records.filter(r => r.date.startsWith(mon));
    if (!recs.length) { document.getElementById('report-body').innerHTML = `<div class="empty">No records for ${monthLabel(mon)}</div>`; return; }
    const byReg = {};
    recs.forEach(r => { if (!byReg[r.reg]) byReg[r.reg] = []; byReg[r.reg].push(r); });
    const grandTotal = recs.reduce((s,r) => s + parseFloat(r.scorch), 0);
    const html = `<div class="stats-row"><div class="stat-card"><div class="stat-num">${Object.keys(byReg).length}</div><div class="stat-label">Vehicles</div></div><div class="stat-card"><div class="stat-num">${recs.length}</div><div class="stat-label">Entries</div></div><div class="stat-card"><div class="stat-num amber">${grandTotal.toFixed(1)}</div><div class="stat-label">Grand Total (kg)</div></div></div>${Object.entries(byReg).sort().map(([reg, vRecs]) => { const vTotal = vRecs.reduce((s,r)=>s+parseFloat(r.scorch),0); return `<div class="report-block"><div class="report-block-head"><strong>${reg}</strong><span>Total: ${vTotal.toFixed(1)} kg</span></div><div style="overflow-x:auto"><table><thead><tr><th>Date</th><th>Route</th><th>Scorch (kg)</th></tr></thead><tbody>${vRecs.map(r => `<tr><td>${fmtDate(r.date)}</span></td><td>${r.route}</span></td><td>${r.scorch}</span></td></tr>`).join('')}</tbody></table></div></div>`; }).join('')}<div class="grand-total-banner"><span class="label">Grand Total</span><span class="value">${grandTotal.toFixed(1)} kg</span></div>`;
    document.getElementById('report-body').innerHTML = html;
}

function populateMonthSelect() {
    const months = [...new Set(state.records.map(r => r.date.substring(0,7)))].sort().reverse();
    const sel = document.getElementById('report-month');
    const prev = sel.value;
    sel.innerHTML = '<option value="">— Select Month —</option>' + months.map(m => `<option value="${m}">${monthLabel(m)}</option>`).join('');
    if (prev && months.includes(prev)) sel.value = prev;
}

function fmtDate(d) { if (!d) return ''; const [y,m,day] = d.split('-'); return `${day} ${['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][+m-1]} ${y}`; }
function monthLabel(ym) { if (!ym) return ''; const [y,m] = ym.split('-'); return `${['January','February','March','April','May','June','July','August','September','October','November','December'][+m-1]} ${y}`; }

function toast(msg, type = 'success') {
    const el = document.getElementById('toast');
    const map = { success:'t-success', error:'t-error', info:'t-info' };
    el.textContent = msg;
    el.className = `toast ${map[type] || 't-success'} show`;
    setTimeout(() => el.classList.remove('show'), 3000);
}

function openModal(id) { document.getElementById(id).classList.add('open'); }
function closeModal(id) { document.getElementById(id).classList.remove('open'); }

// ─────────────────────────────────────────────────────────────
//  EVENT BINDING
// ─────────────────────────────────────────────────────────────
function wireEvents() {
    // login/register
    document.getElementById('login-btn').onclick = () => {
        const email = document.getElementById('login-email').value;
        const pwd = document.getElementById('login-password').value;
        login(email, pwd);
    };
    document.getElementById('register-btn').onclick = () => {
        const email = document.getElementById('login-email').value;
        const pwd = document.getElementById('login-password').value;
        register(email, pwd);
    };
    document.getElementById('logout-btn').onclick = logout;

    // navigation tabs
    document.querySelectorAll('.nav-btn').forEach(btn => btn.addEventListener('click', () => {
        const tab = btn.dataset.tab;
        document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
        btn.classList.add('active');
        document.getElementById(`tab-${tab}`).classList.add('active');
        if (tab === 'reports') { populateMonthSelect(); renderReport(); }
        if (tab === 'users' && currentUserRole === 'admin') loadApprovedUsers();
        if (tab === 'admin' && currentUserRole === 'admin') {
            loadPendingUsers(); loadPendingVehicles(); loadPendingRoutes(); loadDeleteRequests();
        }
    }));

    document.getElementById('entry-date').addEventListener('change', renderDayEntries);
    document.getElementById('open-add-vehicle').onclick = () => openModal('add-vehicle-modal');
    document.getElementById('open-add-route').onclick = () => openModal('add-route-modal');
    document.getElementById('confirm-add-vehicle').onclick = () => {
        const reg = document.getElementById('new-reg').value.trim().toUpperCase();
        if (reg) requestAddVehicle(reg);
        closeModal('add-vehicle-modal');
        document.getElementById('new-reg').value = '';
    };
    document.getElementById('confirm-add-route').onclick = () => {
        const route = document.getElementById('new-route').value.trim().toUpperCase();
        if (route) requestAddRoute(route);
        closeModal('add-route-modal');
        document.getElementById('new-route').value = '';
    };
    document.getElementById('save-entry').onclick = () => {
        const date = document.getElementById('entry-date').value;
        const reg = document.getElementById('entry-reg').value;
        const route = document.getElementById('entry-route').value;
        const scorch = parseFloat(document.getElementById('entry-scorch').value);
        if (date && reg && route && !isNaN(scorch)) addRecord(date, reg, route, scorch);
        else toast('Fill all fields correctly', 'error');
    };

    // deletion requests
    document.getElementById('today-list').addEventListener('click', e => {
        if (e.target.dataset.requestDelete) requestDeleteRecord(e.target.dataset.requestDelete);
    });
    document.getElementById('log-table').addEventListener('click', e => {
        if (e.target.dataset.requestDelete) requestDeleteRecord(e.target.dataset.requestDelete);
    });
    document.getElementById('confirm-delete-request').onclick = () => {
        if (pendingDeleteRecordId) requestDeleteRecord(pendingDeleteRecordId);
        closeModal('del-modal');
    };

    // admin approval listeners
    document.getElementById('pending-users-list')?.addEventListener('click', e => {
        if (e.target.dataset.approveUser) approveUser(e.target.dataset.approveUser);
        if (e.target.dataset.rejectUser) rejectUser(e.target.dataset.rejectUser);
    });
    document.getElementById('pending-vehicles-list')?.addEventListener('click', e => {
        if (e.target.dataset.approveVehicle) approveVehicle(e.target.dataset.approveVehicle);
        if (e.target.dataset.rejectVehicle) rejectVehicle(e.target.dataset.rejectVehicle);
    });
    document.getElementById('pending-routes-list')?.addEventListener('click', e => {
        if (e.target.dataset.approveRoute) approveRoute(e.target.dataset.approveRoute);
        if (e.target.dataset.rejectRoute) rejectRoute(e.target.dataset.rejectRoute);
    });
    document.getElementById('delete-requests-list')?.addEventListener('click', e => {
        if (e.target.dataset.approveDel) approveDelete(e.target.dataset.approveDel);
        if (e.target.dataset.rejectDel) rejectDelete(e.target.dataset.rejectDel);
    });
    document.getElementById('approved-user-list')?.addEventListener('click', e => {
        if (e.target.dataset.revokeUser) revokeUser(e.target.dataset.revokeUser);
    });

    // Excel upload zone (admin only)
    const uploadZone = document.getElementById('upload-zone');
    const fileInput = document.getElementById('file-input');
    if (uploadZone) {
        uploadZone.addEventListener('click', () => {
            if (currentUserRole === 'admin' && !state.initialized) fileInput.click();
            else toast('Upload not allowed', 'error');
        });
        uploadZone.addEventListener('dragover', e => { e.preventDefault(); uploadZone.classList.add('drag'); });
        uploadZone.addEventListener('dragleave', () => uploadZone.classList.remove('drag'));
        uploadZone.addEventListener('drop', async (e) => {
            e.preventDefault();
            uploadZone.classList.remove('drag');
            const file = e.dataTransfer.files[0];
            if (file && currentUserRole === 'admin' && !state.initialized) await handleSpreadsheetUpload(file);
            else toast('Upload not allowed', 'error');
        });
    }
    if (fileInput) {
        fileInput.addEventListener('change', async (e) => {
            if (e.target.files[0]) await handleSpreadsheetUpload(e.target.files[0]);
            fileInput.value = '';
        });
    }

    // modal close
    document.querySelectorAll('[data-close]').forEach(btn => btn.addEventListener('click', () => closeModal(btn.dataset.close)));
    document.querySelectorAll('.overlay').forEach(ov => ov.addEventListener('click', e => { if (e.target === ov) ov.classList.remove('open'); }));
}

// ─────────────────────────────────────────────────────────────
//  INITIALISATION
// ─────────────────────────────────────────────────────────────
async function init() {
    wireEvents();
    document.getElementById('entry-date').value = new Date().toISOString().split('T')[0];
    setInterval(() => {
        document.getElementById('clock').textContent = new Date().toLocaleString();
    }, 1000);
    await checkSession();
}
init();