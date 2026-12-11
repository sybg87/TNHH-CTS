<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>CTS ERP - Manufacturing Management System | Công ty TNHH Cơ Khí CTS</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <!-- SheetJS for real Excel (.xlsx) Template Download, Import & Export -->
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    * { font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif; }
    body { background-color: #F8FAFC; color: #0F172A; }
    ::-webkit-scrollbar { width: 6px; height: 6px; }
    ::-webkit-scrollbar-track { background: #F1F5F9; }
    ::-webkit-scrollbar-thumb { background: #CBD5E1; border-radius: 3px; }
    ::-webkit-scrollbar-thumb:hover { background: #94A3B8; }
    .table-dense th { padding: 8px 10px; font-size: 11px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.03em; color: #475569; background: #F1F5F9; border-bottom: 1px solid #E2E8F0; white-space: nowrap; }
    .table-dense td { padding: 7px 10px; font-size: 12.5px; border-bottom: 1px solid #E2E8F0; vertical-align: middle; }
    .table-dense tr:hover td { background-color: #F8FAFC; }
    .row-selected td { background-color: #EFF6FF !important; }

    /* Quotation & BOM Module Styles */
    .cts-q-wrap { color: #1e293b; font-size: 13px; }
    .cts-q-header { display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 14px; flex-wrap: wrap; gap: 12px; }
    .cts-q-title { font-size: 18px; font-weight: 700; margin: 0 0 4px 0; color: #0f172a; }
    .cts-q-sub { color: #64748b; font-size: 12px; margin: 0; }
    .cts-q-actions { display: flex; gap: 8px; flex-wrap: wrap; }
    .cts-btn {
      display: inline-flex; align-items: center; gap: 6px; padding: 7px 13px; border-radius: 8px;
      border: 1px solid #cbd5e1; background: #ffffff; color: #1e293b; font-weight: 600; font-size: 12.5px;
      cursor: pointer; transition: all 0.15s;
    }
    .cts-btn:hover { background: #f8fafc; border-color: #94a3b8; }
    .cts-btn-primary { background: #ea580c; border-color: #ea580c; color: #ffffff; }
    .cts-btn-primary:hover { background: #c2410c; border-color: #c2410c; }
    .cts-btn-so { background: #0284c7; border-color: #0284c7; color: #ffffff; }
    .cts-btn-so:hover { background: #0369a1; }
    .cts-btn-sm { padding: 4px 9px; font-size: 11.5px; }

    .cts-q-tabs { display: flex; gap: 8px; border-bottom: 1px solid #e2e8f0; margin-bottom: 16px; flex-wrap: wrap; }
    .cts-q-tab {
      padding: 9px 16px; font-size: 12.5px; font-weight: 700; border-radius: 10px 10px 0 0;
      border: 1px solid transparent; border-bottom: none; cursor: pointer; background: transparent;
      color: #64748b; display: inline-flex; align-items: center; gap: 7px; transition: all 0.15s;
    }
    .cts-q-tab:hover { color: #0f172a; background: #f1f5f9; }
    .cts-q-tab.active {
      background: #ffffff; color: #1e40af; border-color: #e2e8f0;
      box-shadow: 0 -2px 0 #1e40af inset; position: relative; top: 1px;
    }

    .cts-card {
      background: #ffffff; border: 1px solid #e2e8f0; border-radius: 12px;
      padding: 16px 18px; margin-bottom: 16px; box-shadow: 0 1px 2px rgba(0,0,0,0.03);
    }
    .cts-grid-top { display: grid; grid-template-columns: 1fr 2fr 1fr; gap: 14px; margin-bottom: 14px; }
    .cts-grid-mid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin-bottom: 14px; }
    @media (max-width: 900px) {
      .cts-grid-top, .cts-grid-mid { grid-template-columns: 1fr; }
    }
    .cts-field label { display: block; font-weight: 600; font-size: 12px; margin-bottom: 5px; color: #334155; }
    .cts-field label span.req { color: #ef4444; }
    .cts-input, .cts-select {
      width: 100%; box-sizing: border-box; padding: 7px 10px; border: 1px solid #cbd5e1;
      border-radius: 8px; font-size: 12.5px; background: #fff; color: #0f172a; outline: none;
    }
    .cts-input:focus, .cts-select:focus { border-color: #ea580c; box-shadow: 0 0 0 2px rgba(234, 88, 12, 0.12); }
    .cts-input[readonly] { background: #f8fafc; color: #475569; font-weight: 600; }
    .cts-cust-row { display: flex; gap: 6px; }

    .cts-card-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; flex-wrap: wrap; gap: 8px; }
    .cts-card-title { font-weight: 700; font-size: 14px; color: #0f172a; }
    .cts-card-hint { font-weight: 400; font-size: 12px; color: #64748b; margin-left: 6px; }
    .cts-table-scroll { overflow-x: auto; border: 1px solid #e2e8f0; border-radius: 8px; }
    .cts-bom-table { width: 100%; min-width: 1320px; border-collapse: collapse; font-size: 12px; }
    .cts-bom-table th {
      background: #f8fafc; color: #475569; font-weight: 600; padding: 8px 8px;
      border-bottom: 1px solid #e2e8f0; text-align: left; white-space: nowrap;
    }
    .cts-bom-table td { padding: 6px 6px; border-bottom: 1px solid #f1f5f9; vertical-align: middle; }
    .cts-bom-table input, .cts-bom-table select {
      width: 100%; box-sizing: border-box; padding: 5px 7px; border: 1px solid #cbd5e1;
      border-radius: 6px; font-size: 12px;
    }
    .cts-num { text-align: right; }
    .cts-readonly-cell { text-align: right; font-weight: 600; color: #0f172a; padding-right: 8px !important; white-space: nowrap; }
    .cts-summary-bar {
      display: flex; justify-content: flex-end; gap: 22px; margin-top: 14px;
      padding-top: 10px; border-top: 1px solid #f1f5f9; font-size: 12.5px; flex-wrap: wrap;
    }
    .cts-summary-bar strong { color: #0f172a; }
    .cts-summary-total strong { color: #ea580c; font-size: 14.5px; }

    .cts-list-table { width: 100%; border-collapse: collapse; font-size: 12px; }
    .cts-list-table th, .cts-list-table td { padding: 8px 10px; border-bottom: 1px solid #e2e8f0; text-align: left; white-space: nowrap; }
    .cts-list-table th { background: #f8fafc; color: #475569; font-weight: 600; font-size: 11px; text-transform: uppercase; }
    .cts-badge { padding: 3px 8px; border-radius: 999px; font-size: 11px; font-weight: 600; display: inline-block; }
    .bg-draft { background: #f1f5f9; color: #475569; }
    .bg-sent { background: #e0f2fe; color: #0369a1; }
    .bg-won { background: #dcfce7; color: #15803d; }
    .bg-cancel { background: #fee2e2; color: #b91c1c; }

    @media print {
      body * { visibility: hidden; }
      #print-area, #print-area * { visibility: visible; }
      #print-area { position: fixed; left: 0; top: 0; width: 100%; background: white; padding: 16px; z-index: 9999; }
      .no-print { display: none !important; }
    }
  </style>
</head>
<body class="antialiased selection:bg-blue-100 selection:text-blue-900">

<!-- LOGIN SCREEN OVERLAY -->
<div id="loginScreen" class="min-h-screen bg-gradient-to-br from-slate-900 via-blue-950 to-slate-900 flex items-center justify-center p-4">
  <div class="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-4xl overflow-hidden grid grid-cols-1 md:grid-cols-12">
    <!-- Left Branding & Quick Demo Accounts -->
    <div class="md:col-span-5 bg-blue-900 text-white p-6 md:p-7 flex flex-col justify-between">
      <div>
        <div class="flex items-center gap-2.5 mb-5">
          <div class="w-10 h-10 rounded-xl bg-white text-blue-900 font-extrabold flex items-center justify-center text-sm shadow">CTS</div>
          <div>
            <div class="font-bold text-base tracking-tight">CTS ERP SYSTEM</div>
            <div class="text-[11px] text-blue-200">CÔNG TY TNHH CƠ KHÍ CTS</div>
          </div>
        </div>
        <h2 class="text-lg font-bold leading-snug mb-2">Hệ thống Quản trị Sản xuất Cơ khí Chính xác</h2>
        <p class="text-xs text-blue-200 leading-relaxed mb-5">Đăng nhập bằng tài khoản cá nhân để truy cập đúng phân hệ và quyền hạn được cấp phát.</p>

        <div class="bg-blue-950/60 border border-blue-700/60 rounded-xl p-3.5 text-xs text-blue-100 space-y-1">
          <div class="font-semibold">🔒 Bảo mật tài khoản</div>
          <div>• Mật khẩu được mã hóa (SHA-256 + salt), không lưu dạng chữ thường.</div>
          <div>• Sai mật khẩu 5 lần sẽ bị khóa đăng nhập 5 phút.</div>
          <div>• Tự đăng xuất sau 30 phút không thao tác.</div>
          <div>• Quên mật khẩu: liên hệ Admin để đặt lại.</div>
        </div>
      </div>

      <div class="mt-6 pt-4 border-t border-blue-800/80 text-[11px] text-blue-300">
        Liên kết 4 khóa chuẩn: Quotation No. • Item Line Code • PO No. • Item Name
      </div>
    </div>

    <!-- Right Login Form -->
    <div class="md:col-span-7 p-6 md:p-8 flex flex-col justify-center bg-white">
      <div class="mb-6">
        <span class="inline-block px-2.5 py-1 rounded-full bg-blue-50 text-blue-800 text-[11px] font-bold mb-2">XÁC THỰC TRUY CẬP HỆ THỐNG</span>
        <h1 class="text-xl font-bold text-slate-900">Đăng nhập tài khoản</h1>
        <p class="text-xs text-slate-500 mt-1">Nhập Email / Tên đăng nhập và Mật khẩu của bạn để vào làm việc</p>
      </div>

      <form onsubmit="handleLoginSubmit(event)" class="space-y-4 text-xs">
        <div>
          <label class="block font-semibold text-slate-700 mb-1.5">Email hoặc Tên đăng nhập *</label>
          <div class="relative">
            <input id="loginUsername" type="text" required autocomplete="username" placeholder="VD: sy.vv@ctsmec.vn hoặc sy.vv" class="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm focus:outline-none focus:border-blue-700 focus:ring-2 focus:ring-blue-100">
          </div>
        </div>

        <div>
          <div class="flex items-center justify-between mb-1.5">
            <label class="font-semibold text-slate-700">Mật khẩu *</label>
            <button type="button" onclick="toggleLoginPasswordVisibility()" class="text-[11px] font-semibold text-blue-700 hover:underline" id="togglePwdBtn">Hiện mật khẩu</button>
          </div>
          <input id="loginPassword" type="password" required autocomplete="current-password" placeholder="Nhập mật khẩu đăng nhập..." class="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm focus:outline-none focus:border-blue-700 focus:ring-2 focus:ring-blue-100">
        </div>


        <div id="loginErrorBox" class="hidden p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 font-medium text-xs"></div>

        <button type="submit" class="w-full py-2.5 px-4 bg-blue-800 hover:bg-blue-900 text-white font-bold text-sm rounded-xl shadow-md transition flex items-center justify-center gap-2">
          <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M11 16l-4-4m0 0l4-4m-4 4h14m-5 4v1a3 3 0 01-3 3H6a3 3 0 01-3-3V7a3 3 0 013-3h7a3 3 0 013 3v1"/></svg>
          <span>Đăng nhập vào CTS ERP</span>
        </button>
      </form>
    </div>
  </div>
</div>

<!-- MAIN ERP APPLICATION (HIDDEN UNTIL AUTHENTICATED) -->
<div id="app" class="hidden min-h-screen flex flex-col">
  <!-- TOPBAR -->
  <header class="bg-white border-b border-slate-200 h-14 px-4 flex items-center justify-between sticky top-0 z-30 shadow-2xs">
    <div class="flex items-center gap-3">
      <button onclick="toggleSidebar()" class="p-2 rounded-lg hover:bg-slate-100 text-slate-600 focus:outline-none" title="Thu gọn/Mở rộng menu">
        <svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 6h16M4 12h16M4 18h16"/></svg>
      </button>
      <div class="flex items-center gap-2.5" id="topbarBrandArea"></div>
    </div>

    <!-- Global Search by 4 Core Keys -->
    <div class="hidden lg:flex items-center flex-1 max-w-md mx-6 relative">
      <svg class="w-4 h-4 text-slate-400 absolute left-3" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z"/></svg>
      <input id="globalSearchInput" type="text" oninput="handleGlobalSearch(this.value)" placeholder="Tra cứu 4 khóa: Số PO, Báo giá (QT-/BG-), Mã dòng (ITEM-), Tên hàng..." class="w-full pl-9 pr-3 py-1.5 text-xs bg-slate-50 border border-slate-300 rounded-lg focus:outline-none focus:border-blue-600 focus:bg-white transition" />
      <div id="globalSearchResults" class="hidden absolute top-10 left-0 right-0 bg-white border border-slate-200 rounded-lg shadow-xl max-h-80 overflow-y-auto z-50 p-2"></div>
    </div>

    <!-- Logged-in User Badge, Change Password, Switch/Logout & Reset -->
    <div class="flex items-center gap-2">
      <div id="currentUserBadge" class="flex items-center gap-2 bg-blue-50 border border-blue-200 rounded-lg px-2.5 py-1 text-xs"></div>
      <button onclick="openChangePasswordModal()" class="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50" title="Đổi mật khẩu cá nhân">
        🔑 <span class="hidden xl:inline">Đổi MK</span>
      </button>
      <button onclick="handleLogout()" class="px-2.5 py-1.5 text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg hover:bg-rose-100 flex items-center gap-1" title="Đăng xuất để chuyển tài khoản khác">
        <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17 16l4-4m0 0l-4-4m4 4H7m6 4v1a3 3 0 01-3 3H6a3 3 0 01-3-3V7a3 3 0 013-3h4a3 3 0 013 3v1"/></svg>
        <span>Đăng xuất</span>
      </button>
      <button id="resetDemoBtn" onclick="resetDemoData()" class="px-2.5 py-1.5 text-xs font-medium text-slate-600 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 flex items-center gap-1" title="Khôi phục dữ liệu mẫu ban đầu">
        <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15"/></svg>
        <span class="hidden md:inline">Khôi phục mẫu</span>
      </button>
    </div>
  </header>

  <!-- MAIN BODY -->
  <div class="flex flex-1 overflow-hidden">
    <!-- SIDEBAR -->
    <aside id="sidebar" class="w-64 bg-white border-r border-slate-200 flex-shrink-0 flex flex-col justify-between transition-all duration-200 overflow-y-auto">
      <nav id="sidebarNav" class="p-2.5 space-y-1"></nav>
      <div class="p-3 m-2.5 rounded-lg bg-slate-50 border border-slate-200 text-[11px] text-slate-600 sidebar-footer">
        <div class="font-semibold text-slate-800 mb-1 flex items-center gap-1.5">
          <span class="w-2 h-2 rounded-full bg-emerald-500"></span> Liên kết 4 khóa chuẩn
        </div>
        <div class="space-y-0.5 text-slate-500">
          <div>1. Quotation No. (QT-/BG-)</div>
          <div>2. Item Line Code (ITEM-...)</div>
          <div>3. PO No. (PO-...)</div>
          <div>4. Tên hàng hóa (Item Name)</div>
        </div>
      </div>
    </aside>

    <!-- CONTENT AREA -->
    <main id="mainContent" class="flex-1 overflow-y-auto p-4 md:p-6"></main>
  </div>
</div>

<!-- TOAST / MESSAGE BOX -->
<div id="toastContainer" class="fixed bottom-4 right-4 z-50 flex flex-col gap-2"></div>

<!-- UNIVERSAL MODAL -->
<div id="modalBackdrop" class="hidden fixed inset-0 bg-slate-900/50 backdrop-blur-[1px] z-40 flex items-center justify-center p-4">
  <div id="modalContainer" class="bg-white rounded-xl border border-slate-200 shadow-2xl w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden">
    <div class="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
      <h3 id="modalTitle" class="font-bold text-slate-900 text-base">Tiêu đề</h3>
      <button onclick="closeModal()" class="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-200">
        <svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M6 18L18 6M6 6l12 12"/></svg>
      </button>
    </div>
    <div id="modalBody" class="p-5 overflow-y-auto flex-1 text-sm"></div>
    <div id="modalFooter" class="px-5 py-3 border-t border-slate-200 bg-slate-50 flex justify-end gap-2"></div>
  </div>
</div>

<!-- PRINT AREA FOR A4 DOCUMENTS -->
<div id="print-area" class="hidden"></div>

<script>
// ============================================================================
// 1. CLOUD DATABASE SEED & CORE DATA MODEL (CTS ERP + AUTHENTICATION)
// ============================================================================
const STORAGE_KEY = 'CTS_ERP_CLOUD_DB_V6';
// ===== CẤU HÌNH SUPABASE (dữ liệu dùng chung cho mọi máy) =====
const SUPABASE_URL = 'https://XXXX.supabase.co';      // <-- dán Project URL
const SUPABASE_ANON_KEY = 'DAN_ANON_KEY_VAO_DAY';     // <-- dán anon public key
const SUPABASE_TABLE = 'erp_db', SUPABASE_ROW = 'main';
const CLOUD_ON = !SUPABASE_URL.includes('XXXX') && !SUPABASE_ANON_KEY.startsWith('DAN_');
function sbHeaders() { return { apikey: SUPABASE_ANON_KEY, Authorization: 'Bearer ' + SUPABASE_ANON_KEY, 'Content-Type': 'application/json' }; }
async function cloudLoad() {
  const r = await fetch(`${SUPABASE_URL}/rest/v1/${SUPABASE_TABLE}?id=eq.${SUPABASE_ROW}&select=data`, { headers: sbHeaders(), cache: 'no-store' });
  if (!r.ok) throw new Error('Supabase ' + r.status);
  const rows = await r.json();
  return rows.length ? rows[0].data : null;
}
let _cloudTimer = null, _cloudBusy = false;
window.saveDbToSupabase = function(data) {
  if (!CLOUD_ON) return;
  clearTimeout(_cloudTimer);
  _cloudTimer = setTimeout(async () => {
    _cloudBusy = true;
    try {
      const copy = JSON.parse(JSON.stringify(data)); delete copy.currentUserId;
      const r = await fetch(`${SUPABASE_URL}/rest/v1/${SUPABASE_TABLE}`, { method: 'POST',
        headers: { ...sbHeaders(), Prefer: 'resolution=merge-duplicates' },
        body: JSON.stringify({ id: SUPABASE_ROW, data: copy, updated_at: new Date().toISOString() }) });
      if (!r.ok) throw new Error('Supabase ' + r.status);
    } catch (e) { console.error(e); showToast('Không lưu được lên máy chủ — kiểm tra mạng/Supabase!', 'error'); }
    _cloudBusy = false; _cloudTimer = null;
  }, 400);
};
function applyCloudData(remote) {
  const uid = db.currentUserId;
  localStorage.setItem(STORAGE_KEY, JSON.stringify(remote));
  db = loadDB(); db.currentUserId = uid;
}
async function cloudPull() {
  if (!CLOUD_ON || _cloudBusy || _cloudTimer) return false;
  try { const remote = await cloudLoad(); if (remote) { applyCloudData(remote); return true; } } catch (e) { console.error(e); }
  return false;
}
const SESSION_KEY = 'CTS_ERP_AUTH_SESSION_V6';
// true  = MỌI LẦN mở / tải lại trang đều bắt buộc đăng nhập lại.
// false = chỉ cần đăng nhập 1 lần trong mỗi tab trình duyệt (tải lại trang vẫn giữ phiên, đóng tab là mất).
const LOGIN_EVERY_LOAD = true;

const MODULES_CONFIG = [
  { id: 'dashboard', code: '01', name: 'Tổng quan Dashboard', icon: 'M3 12l2-2m0 0l7-7 7 7M5 10v10a1 1 0 001 1h3m10-11l2 2m-2-2v10a1 1 0 01-1 1h-3m-6 0a1 1 0 001-1v-4a1 1 0 011-1h2a1 1 0 011 1v4a1 1 0 001 1m-6 0h6' },
  { id: 'customers', code: '02', name: 'Khách hàng', icon: 'M17 20h5v-2a3 3 0 00-5.356-1.857M17 20H7m10 0v-2c0-.656-.126-1.283-.356-1.857M7 20H2v-2a3 3 0 015.356-1.857M7 20v-2c0-.656.126-1.283.356-1.857m0 0a5.002 5.002 0 019.288 0M15 7a3 3 0 11-6 0 3 3 0 016 0z' },
  { id: 'suppliers', code: '03', name: 'Nhà cung cấp', icon: 'M19 21V5a2 2 0 00-2-2H7a2 2 0 00-2 2v16m14 0h2m-2 0h-5m-9 0H3m2 0h5M9 7h1m-1 4h1m4-4h1m-1 4h1m-5 10v-5a1 1 0 011-1h2a1 1 0 011 1v5m-4 0h4' },
  { id: 'quotations', code: '04', name: 'Quản lý báo giá', icon: 'M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z' },
  { id: 'pos', code: '05', name: 'Quản lý đơn hàng PO', icon: 'M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-6 9l2 2 4-4' },
  { id: 'production', code: '06', name: 'Quản lý sản xuất', icon: 'M10.325 4.317c.426-1.756 2.924-1.756 3.35 0a1.724 1.724 0 002.573 1.066c1.543-.94 3.31.826 2.37 2.37a1.724 1.724 0 001.065 2.572c1.756.426 1.756 2.924 0 3.35a1.724 1.724 0 00-1.066 2.573c.94 1.543-.826 3.31-2.37 2.37a1.724 1.724 0 00-2.572 1.065c-.426 1.756-2.924 1.756-3.35 0a1.724 1.724 0 00-2.573-1.066c-1.543.94-3.31-.826-2.37-2.37a1.724 1.724 0 00-1.065-2.572c-1.756-.426-1.756-2.924 0-3.35a1.724 1.724 0 001.066-2.573c-.94-1.543.826-3.31 2.37-2.37.996.608 2.296.07 2.572-1.065z' },
  { id: 'purchasing', code: '07', name: 'Quản lý mua hàng', icon: 'M3 3h2l.4 2M7 13h10l4-8H5.4M7 13L5.4 5M7 13l-2.293 2.293c-.63.63-.184 1.707.707 1.707H17m0 0a2 2 0 100 4 2 2 0 000-4zm-8 2a2 2 0 11-4 0 2 2 0 014 0z' },
  { id: 'warehouse', code: '08', name: 'Quản lý kho', icon: 'M20 7l-8-4-8 4m16 0l-8 4m8-4v10l-8 4m0-10L4 7m8 4v10M4 7v10l8 4' },
  { id: 'delivery', code: '09', name: 'Quản lý giao hàng', icon: 'M13 16V6a1 1 0 00-1-1H4a1 1 0 00-1 1v10a1 1 0 001 1h1m8-1a1 1 0 01-1 1H9m4-1V8a1 1 0 011-1h2.586a1 1 0 01.707.293l3.414 3.414a1 1 0 01.293.707V16a1 1 0 01-1 1h-1m-6-1a1 1 0 001 1h1M5 17a2 2 0 104 0m-4 0a2 2 0 114 0m6 0a2 2 0 104 0m-4 0a2 2 0 114 0' },
  { id: 'accounting', code: '10', name: 'Kế toán', icon: 'M9 7h6m0 10v-3m-3 3h.01M9 17h.01M9 14h.01M12 14h.01M15 11h.01M12 11h.01M9 11h.01M7 21h10a2 2 0 002-2V5a2 2 0 00-2-2H7a2 2 0 00-2 2v14a2 2 0 002 2z' },
  { id: 'reports', code: '11', name: 'Báo cáo', icon: 'M9 19v-6a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2a2 2 0 002-2zm0 0V9a2 2 0 012-2h2a2 2 0 012 2v10m-6 0a2 2 0 002 2h2a2 2 0 002-2m0 0V5a2 2 0 012-2h2a2 2 0 012 2v14a2 2 0 01-2 2h-2a2 2 0 01-2-2z' },
  { id: 'hr_admin', code: '12', name: 'Nhân sự & Phân quyền', icon: 'M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z' }
];

const DEFAULT_SELLER_INFO = {
  companyName: 'CÔNG TY TNHH CƠ KHÍ CTS',
  shortName: 'CTS',
  taxCode: '0109876543',
  address: 'Thôn Vọng Nguyệt, Xã Tam Giang, Thành phố Bắc Ninh, Việt Nam',
  phone: '024 3888 9966 - Hotline: 0988 666 888',
  email: 'sales@ctsmec.vn',
  representative: 'Vũ Văn Sỹ',
  bankAccount: '19036888999012 - Techcombank CN Bắc Ninh',
  logoUrl: ''
};

// Khối lượng riêng chất liệu (g/cm3) cho tính vật tư BOM
const MATERIAL_DENSITY = {
  'Thép SS400': 7.85,
  'Thép SPCC': 7.85,
  'Thép SECC': 7.85,
  'Thép S45C': 7.85,
  'Inox 304': 7.93,
  'Inox 201': 7.93,
  'Inox 316': 7.98,
  'Nhôm A5052': 2.68,
  'Nhôm A6061': 2.70,
  'Đồng đỏ': 8.96,
  'Đồng thau': 8.50,
  'Nhựa POM': 1.41,
  'Nhựa MC Nylon': 1.15
};

function getInitialSeedData() {
  return {
    currentUserId: null,
    sellerInfo: { ...DEFAULT_SELLER_INFO },
    users: [
      { id: 'USR-01', name: 'Vũ Văn Sỹ', username: 'sy.vv@ctsmec.vn', password: '123456', dept: 'Ban Giám Đốc', role: 'Admin', status: 'Hoạt động' },
      { id: 'USR-02', name: 'Nguyễn Minh Tuấn', username: 'tuan.nm@ctsmec.vn', password: '123456', dept: 'Phòng Kinh Doanh', role: 'Kinh doanh', status: 'Hoạt động' },
      { id: 'USR-03', name: 'Trần Thị Lan', username: 'lan.tt@ctsmec.vn', password: '123456', dept: 'Kế hoạch & Xưởng', role: 'Kế hoạch SX', status: 'Hoạt động' },
      { id: 'USR-04', name: 'Lê Hoàng Nam', username: 'nam.lh@ctsmec.vn', password: '123456', dept: 'Kho & Vật tư', role: 'Thủ kho', status: 'Hoạt động' },
      { id: 'USR-05', name: 'Phạm Thu Hà', username: 'ha.pt@ctsmec.vn', password: '123456', dept: 'Phòng Kế Toán', role: 'Kế toán', status: 'Hoạt động' }
    ],
    userPermissions: {},
    customers: [
      { id: 'KH-001', name: 'Công ty TNHH Điện tử Samsung Việt Nam (SEV)', taxCode: '2300325764', contact: 'Mr. Park Ji-Hoon', phone: '0912 889 101', email: 'jihoon.park@samsung.com', paymentTerm: 'Net 30 ngày', address: 'KCN Yên Phong I, Bắc Ninh' },
      { id: 'KH-002', name: 'Công ty TNHH Canon Việt Nam', taxCode: '0101129298', contact: 'Chị Nguyễn Hồng Nhung', phone: '0983 442 510', email: 'nhung.nh@canon-vn.com.vn', paymentTerm: 'Net 45 ngày', address: 'KCN Thăng Long, Đông Anh, Hà Nội' },
      { id: 'KH-003', name: 'Công ty CP Tự động hóa Tân Phát (TPA)', taxCode: '0102188812', contact: 'Anh Đỗ Quốc Hưng', phone: '0904 115 789', email: 'hungdq@tpa.com.vn', paymentTerm: 'Tạm ứng 30%, 70% sau giao', address: '189 Phan Trọng Tuệ, Thanh Trì, Hà Nội' }
    ],
    suppliers: [
      { id: 'NCC-001', name: 'Công ty CP Thép POSCO Việt Nam', taxCode: '3500765412', category: 'Thép tấm cán nguội / mạ kẽm', contact: 'Anh Lê Văn Hùng', phone: '0903 771 220', paymentTerm: 'Net 30 ngày', address: 'KCN Phú Mỹ II, Bà Rịa - Vũng Tàu' },
      { id: 'NCC-002', name: 'Công ty TNHH Inox Hòa Bình', taxCode: '0105432198', category: 'Thép không gỉ SUS304 / SUS316', contact: 'Chị Vũ Thị Mai', phone: '0977 334 900', paymentTerm: 'Thanh toán khi nhận hàng', address: 'KCN Quang Minh, Mê Linh, Hà Nội' },
      { id: 'NCC-003', name: 'Công ty TNHH Sơn Tĩnh Điện & Mạ Kẽm Á Châu', taxCode: '0106889911', category: 'Gia công xử lý bề mặt ngoài', contact: 'Anh Bùi Đức Thắng', phone: '0915 660 442', paymentTerm: 'Đối chiếu cuối tháng Net 30', address: 'Cụm CN Nguyên Khê, Đông Anh, Hà Nội' }
    ],
    quotations: [
      {
        quotationNo: 'QT-2026-001', date: '2026-11-18', validUntil: '2026-12-03', customerId: 'KH-001', contact: 'Mr. Park Ji-Hoon - 0912 889 101',
        project: 'Dây chuyền lắp ráp Module Camera S26', vatRate: 10, notes: 'Giao hàng 7-10 ngày sau nhận PO tại cổng Bắc SEV', version: 'Rev B', status: 'Đã chốt (Chờ PO)',
        lines: [
          { lineCode: 'ITEM-001', itemCode: 'CTS-001', itemName: 'Vỏ tủ điều khiển CNC chính', unit: 'Cái', drawingNo: 'DWG-SEV-101', material: 'Thép SPCC', qty: 1000, unitPrice: 50000, length: 400, width: 300, height: 2, unitWeight: 1.884, manualWeight: false, deliveryDate: '2026-12-09', note: 'Sơn tĩnh điện RAL7035' },
          { lineCode: 'ITEM-002', itemCode: 'CTS-002', itemName: 'Khung giá đỡ cảm biến quang', unit: 'Cái', drawingNo: 'DWG-SEV-102', material: 'Inox 304', qty: 500, unitPrice: 85000, length: 250, width: 120, height: 1.5, unitWeight: 0.357, manualWeight: false, deliveryDate: '2026-12-10', note: 'Đánh bóng ba via' }
        ]
      },
      {
        quotationNo: 'QT-2026-002', date: '2026-11-24', validUntil: '2026-12-09', customerId: 'KH-002', contact: 'Chị Nguyễn Hồng Nhung - 0983 442 510',
        project: 'Cụm cơ khí máy in Laser LBP', vatRate: 10, notes: 'Đóng gói thùng carton chống ẩm tiêu chuẩn Canon', version: 'Rev A', status: 'Đã chốt (Chờ PO)',
        lines: [
          { lineCode: 'ITEM-003', itemCode: 'CTS-003', itemName: 'Tấm đế dẫn hướng giấy đột dập', unit: 'Cái', drawingNo: 'DWG-CN-205', material: 'Thép SECC', qty: 2000, unitPrice: 32000, length: 300, width: 200, height: 1.2, unitWeight: 0.565, manualWeight: false, deliveryDate: '2026-12-18', note: 'Khuôn đột liên hoàn' },
          { lineCode: 'ITEM-004', itemCode: 'CTS-004', itemName: 'Trục gá lô sấy tiện CNC', unit: 'Cái', drawingNo: 'DWG-CN-209', material: 'Thép S45C', qty: 800, unitPrice: 65000, length: 280, width: 20, height: 20, unitWeight: 0.879, manualWeight: false, deliveryDate: '2026-12-22', note: 'Nhiệt luyện HRC 45' }
        ]
      },
      {
        quotationNo: 'QT-2026-003', date: '2026-12-02', validUntil: '2026-12-17', customerId: 'KH-003', contact: 'Anh Đỗ Quốc Hưng - 0904 115 789',
        project: 'Hệ thống băng tải Robot AGV', vatRate: 10, notes: 'Thanh toán 30% tạm ứng ngay khi phát hành PO', version: 'Rev A', status: 'Đã gửi khách',
        lines: [
          { lineCode: 'ITEM-005', itemCode: 'CTS-005', itemName: 'Thân khung gầm Robot AGV', unit: 'Bộ', drawingNo: 'DWG-TPA-01', material: 'Thép SS400', qty: 60, unitPrice: 1450000, length: 800, width: 600, height: 4, unitWeight: 15.072, manualWeight: false, deliveryDate: '2026-12-25', note: 'Chấn hàn hoàn thiện' },
          { lineCode: 'ITEM-006', itemCode: 'CTS-006', itemName: 'Nắp che Pin Lithium Inox', unit: 'Cái', drawingNo: 'DWG-TPA-02', material: 'Inox 304', qty: 120, unitPrice: 280000, length: 450, width: 350, height: 1.5, unitWeight: 1.873, manualWeight: false, deliveryDate: '2026-12-25', note: 'Cắt laser fiber' }
        ]
      }
    ],
    poLines: [
      { id: 'POL-01', quotationNo: 'QT-2026-001', lineCode: 'ITEM-001', poNo: 'PO-2026-015', isTempPO: false, poStatus: 'Đã xác nhận', poDate: '2026-11-20', deliveryDate: '2026-12-09' },
      { id: 'POL-02', quotationNo: 'QT-2026-001', lineCode: 'ITEM-002', poNo: 'PO-2026-015', isTempPO: false, poStatus: 'Đã xác nhận', poDate: '2026-11-20', deliveryDate: '2026-12-10' },
      { id: 'POL-03', quotationNo: 'QT-2026-002', lineCode: 'ITEM-003', poNo: 'PO-2026-018', isTempPO: false, poStatus: 'Đã xác nhận', poDate: '2026-11-26', deliveryDate: '2026-12-18' },
      { id: 'POL-04', quotationNo: 'QT-2026-002', lineCode: 'ITEM-004', poNo: 'PO-TAM-019', isTempPO: true, poStatus: 'Chờ xác nhận', poDate: '2026-12-01', deliveryDate: '2026-12-22' }
    ],
    productionOrders: [
      {
        woNo: 'LSX-2026-041', poNo: 'PO-2026-015', lineCode: 'ITEM-001', quotationNo: 'QT-2026-001',
        targetQty: 1000, completedQty: 850, ngQty: 8, currentStage: 'Sơn/Mạ', startDate: '2026-11-22', dueDate: '2026-12-09', pushedToDelivery: false,
        note: 'Ưu tiên giao đợt 2 trước 14h ngày 09/12 tại cổng Bắc SEV',
        stages: { 'Cắt Laser': true, 'Đột/Dập': true, 'Chấn CNC': true, 'Hàn': true, 'Sơn/Mạ': true, 'QC': false, 'Đóng gói': false }
      },
      {
        woNo: 'LSX-2026-042', poNo: 'PO-2026-015', lineCode: 'ITEM-002', quotationNo: 'QT-2026-001',
        targetQty: 500, completedQty: 500, ngQty: 2, currentStage: 'Đóng gói', startDate: '2026-11-23', dueDate: '2026-12-10', pushedToDelivery: true,
        note: 'Đã kiểm tra dung sai lỗ ren M4 đạt 100%',
        stages: { 'Cắt Laser': true, 'Đột/Dập': true, 'Chấn CNC': true, 'Hàn': true, 'Sơn/Mạ': true, 'QC': true, 'Đóng gói': true }
      },
      {
        woNo: 'LSX-2026-043', poNo: 'PO-2026-018', lineCode: 'ITEM-003', quotationNo: 'QT-2026-002',
        targetQty: 2000, completedQty: 1100, ngQty: 15, currentStage: 'Chấn CNC', startDate: '2026-11-28', dueDate: '2026-12-18', pushedToDelivery: false,
        note: 'Chạy khuôn đột liên hoàn số 03',
        stages: { 'Cắt Laser': true, 'Đột/Dập': true, 'Chấn CNC': true, 'Hàn': false, 'Sơn/Mạ': false, 'QC': false, 'Đóng gói': false }
      }
    ],
    purchaseOrders: [
      { mpoNo: 'MPO-2026-088', supplierId: 'NCC-001', orderDate: '2026-11-21', materialCode: 'VL-SPCC-2.0', spec: 'Thép tấm SPCC cán nguội', dimension: '2.0mm x 1250mm x 2500mm', qty: 60, unit: 'Tấm', unitPrice: 920000, expectedDate: '2026-11-24', warehouseStatus: 'Đã nhập kho', linkedPoNo: 'PO-2026-015' },
      { mpoNo: 'MPO-2026-089', supplierId: 'NCC-002', orderDate: '2026-11-27', materialCode: 'VL-SUS304-1.5', spec: 'Tấm Inox SUS304 2B', dimension: '1.5mm x 1220mm x 2440mm', qty: 35, unit: 'Tấm', unitPrice: 1450000, expectedDate: '2026-12-10', warehouseStatus: 'Chờ nhập kho', linkedPoNo: 'PO-2026-018' }
    ],
    outsourceOrders: [
      { opoNo: 'GC-2026-012', supplierId: 'NCC-003', orderDate: '2026-12-01', customerPoNo: 'PO-2026-015', lineCode: 'ITEM-001', itemCode: 'CTS-001', itemName: 'Vỏ tủ điều khiển CNC chính', processSpec: 'Sơn tĩnh điện màu ghi sần RAL7035', qty: 600, unit: 'Cái', unitPrice: 14000, expectedDate: '2026-12-08', status: 'Đang gia công' }
    ],
    commercialPurchases: [
      { cpoNo: 'TM-2026-001', supplierId: 'NCC-001', orderDate: '2026-12-02', linkedPoNo: 'PO-2026-015', itemCode: 'TM-LOCK-01', itemName: 'Khóa tủ điện công nghiệp MS705 mạ Niken', unit: 'Bộ', qty: 120, unitPrice: 48000, expectedDate: '2026-12-09', status: 'Đã nhập kho', note: 'Hàng thương mại giao kèm vỏ tủ' },
      { cpoNo: 'TM-2026-002', supplierId: 'NCC-002', orderDate: '2026-12-05', linkedPoNo: 'PO-2026-018', itemCode: 'TM-HINGE-02', itemName: 'Bản lề lá Inox 304 chịu lực nặng', unit: 'Cái', qty: 300, unitPrice: 22000, expectedDate: '2026-12-14', status: 'Chờ nhập kho', note: 'Kèm CO/CQ nhà sản xuất' }
    ],
    toolPurchases: [
      { tpoNo: 'CCDC-2026-001', supplierId: 'NCC-001', orderDate: '2026-12-01', dept: 'Tổ Cắt Laser & Chấn CNC', category: 'Dao cụ & Phụ tùng CNC', toolCode: 'CC-NOZ-1.5', toolName: 'Bép cắt Laser Fiber D32 Single 1.5mm + Kính bảo vệ', unit: 'Bộ', qty: 20, unitPrice: 320000, expectedDate: '2026-12-06', status: 'Đã nhập kho', note: 'Dùng cho máy YAWEI E-3015D' },
      { tpoNo: 'CCDC-2026-002', supplierId: 'NCC-003', orderDate: '2026-12-06', dept: 'Tổ Hàn & Hoàn thiện', category: 'Vật tư tiêu hao xưởng', toolCode: 'CC-WIRE-08', toolName: 'Dây hàn MIG Inox ER308L 0.8mm (Cuộn 15kg)', unit: 'Cuộn', qty: 10, unitPrice: 1150000, expectedDate: '2026-12-11', status: 'Chờ nhận hàng', note: 'Phục vụ đơn hàng robot hàn' }
    ],
    inventory: [
      { matCode: 'VL-SPCC-2.0', name: 'Thép tấm SPCC cán nguội', spec: '2.0mm x 1250 x 2500', unit: 'Tấm', openingQty: 40, inQty: 60, outQty: 72, unitCost: 920000, location: 'Kho Thép Tấm A1', refDoc: 'MPO-2026-088 / LSX-2026-041' },
      { matCode: 'VL-SUS304-1.5', name: 'Tấm Inox SUS304 2B', spec: '1.5mm x 1220 x 2440', unit: 'Tấm', openingQty: 25, inQty: 20, outQty: 30, unitCost: 1450000, location: 'Kho Inox A2', refDoc: 'LSX-2026-042' },
      { matCode: 'VL-SECC-1.2', name: 'Thép mạ kẽm SECC', spec: '1.2mm x 1250 x 2500', unit: 'Tấm', openingQty: 80, inQty: 0, outQty: 45, unitCost: 680000, location: 'Kho Thép Tấm A1', refDoc: 'LSX-2026-043' },
      { matCode: 'TP-CTS-001', name: 'Vỏ tủ điều khiển CNC chính (TP)', spec: 'Hoàn thiện sơn tĩnh điện', unit: 'Cái', openingQty: 0, inQty: 850, outQty: 600, unitCost: 34000, location: 'Kho Thành Phẩm C1', refDoc: 'PO-2026-015' }
    ],
    equipment: [
      { eqCode: 'TB-001', name: 'Máy cắt Laser Fiber YAWEI E-3015D', type: 'Máy cắt Laser CNC', buyDate: '2024-05-15', vendor: 'Công ty CP Thiết bị Công nghiệp Toàn Cầu', invoiceNo: 'HD-2024-00912', cost: 2450000000, status: 'Đang hoạt động' },
      { eqCode: 'TB-002', name: 'Máy chấn tôn CNC JFY TPM80-100', type: 'Máy chấn CNC', buyDate: '2023-10-20', vendor: 'Công ty TNHH Máy Công Cụ Nhật Việt', invoiceNo: 'HD-2023-04511', cost: 1180000000, status: 'Đang hoạt động' },
      { eqCode: 'TB-003', name: 'Robot hàn tự động & Dây chuyền sơn tĩnh điện', type: 'Hệ thống hàn & sơn', buyDate: '2025-02-12', vendor: 'Panasonic Industrial Devices VN', invoiceNo: 'HD-2025-00188', cost: 890000000, status: 'Bảo trì định kỳ' }
    ],
    pendingDeliveries: [
      { id: 'PD-01', woNo: 'LSX-2026-042', poNo: 'PO-2026-015', lineCode: 'ITEM-002', quotationNo: 'QT-2026-001', readyQty: 500, readyDate: '2026-12-07', note: 'Đã hoàn thành công đoạn Đóng gói tại xưởng, chờ xuất lệnh giao hàng' }
    ],
    deliveries: [
      { dnNo: 'PGH-2026-101', date: '2026-12-04', poNo: 'PO-2026-015', lineCode: 'ITEM-001', quotationNo: 'QT-2026-001', deliveredQty: 600, driverName: 'Nguyễn Văn Tài', driverPhone: '0912 345 678', truckPlate: '29H-548.12', statusNote: 'Đã giao đợt 1 đủ chứng từ OQC' }
    ],
    outInvoices: [
      { invNo: '0000418', invDate: '2026-12-05', poNo: 'PO-2026-015', lineCode: 'ITEM-001', quotationNo: 'QT-2026-001', customerId: 'KH-001', qtyBilled: 600, amount: 30000000, paidAmount: 15000000, dueDate: '2027-01-04' }
    ],
    inInvoices: [
      { invNo: 'HDV-99102', invDate: '2026-11-25', mpoNo: 'MPO-2026-088', supplierId: 'NCC-001', description: '60 tấm thép SPCC 2.0mm', amount: 55200000, paidAmount: 30000000, dueDate: '2026-12-25' }
    ],
    auditLogs: [
      { id: 1, time: '2026-12-08 08:30:00', user: 'Vũ Văn Sỹ', role: 'Admin', module: 'Hệ thống CTS ERP', action: 'Khởi tạo', detail: 'Khởi tạo hệ thống CTS ERP với tab Lịch sử báo giá, bộ lọc tìm kiếm mã hàng/tên hàng & quyền sửa/xóa' }
    ]
  };
}

// ============================================================================
// 1A. BẢO MẬT MẬT KHẨU: SHA-256 + SALT, CHÍNH SÁCH MK, KHÓA ĐĂNG NHẬP, TỰ ĐĂNG XUẤT
// ============================================================================
const DEFAULT_PW = '123456';
const MAX_LOGIN_FAILS = 5, LOCK_MINUTES = 5, IDLE_LOGOUT_MINUTES = 30;
function sha256Hex(str) {
  const msg = unescape(encodeURIComponent(str));
  const K = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
  let H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
  const l = msg.length, words = [];
  for (let i = 0; i < l; i++) words[i >> 2] |= msg.charCodeAt(i) << (24 - (i % 4) * 8);
  words[l >> 2] |= 0x80 << (24 - (l % 4) * 8);
  const nWords = (((l + 8) >> 6) + 1) * 16;
  for (let i = words.length; i < nWords; i++) words[i] = words[i] | 0;
  words[nWords - 1] = l * 8;
  const r = (x, n) => (x >>> n) | (x << (32 - n));
  const W = new Array(64);
  for (let j = 0; j < nWords; j += 16) {
    let [a, b, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      if (i < 16) W[i] = words[j + i] | 0;
      else { const s0 = r(W[i-15],7) ^ r(W[i-15],18) ^ (W[i-15] >>> 3), s1 = r(W[i-2],17) ^ r(W[i-2],19) ^ (W[i-2] >>> 10); W[i] = (W[i-16] + s0 + W[i-7] + s1) | 0; }
      const t1 = (h + (r(e,6) ^ r(e,11) ^ r(e,25)) + ((e & f) ^ (~e & g)) + K[i] + W[i]) | 0;
      const t2 = ((r(a,2) ^ r(a,13) ^ r(a,22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
    }
    H = [H[0]+a, H[1]+b, H[2]+c, H[3]+d, H[4]+e, H[5]+f, H[6]+g, H[7]+h].map(x => x | 0);
  }
  return H.map(x => (x >>> 0).toString(16).padStart(8, '0')).join('');
}
function genSalt() {
  const a = new Uint8Array(16);
  (window.crypto || window.msCrypto).getRandomValues(a);
  return Array.from(a, b => b.toString(16).padStart(2, '0')).join('');
}
function hashPassword(pw, salt) {
  let h = sha256Hex(salt + ':' + pw);
  for (let i = 0; i < 1500; i++) h = sha256Hex(h + salt);
  return h;
}
function setUserPassword(u, pw) {
  u.pwSalt = genSalt();
  u.pwHash = hashPassword(pw, u.pwSalt);
  u.pwChangedAt = new Date().toISOString().slice(0, 19).replace('T', ' ');
  delete u.password;
}
function verifyUserPassword(u, pw) {
  if (!u) return false;
  if (u.pwHash && u.pwSalt) return hashPassword(pw, u.pwSalt) === u.pwHash;
  return pw === (u.password || DEFAULT_PW);
}
function migratePasswords(d) {
  (d.users || []).forEach(u => {
    if (u.pwHash && u.pwSalt) { delete u.password; return; }
    const plain = u.password || DEFAULT_PW;
    setUserPassword(u, plain);
    if (plain === DEFAULT_PW) u.mustChangePw = true;
  });
}
function checkPasswordPolicy(pw, u) {
  if (!pw || pw.length < 8) return 'Mật khẩu mới phải có ít nhất 8 ký tự!';
  if (!/[A-Za-zÀ-ỹ]/.test(pw) || !/\d/.test(pw)) return 'Mật khẩu mới phải có cả chữ và số!';
  if (/^(.)\1+$/.test(pw) || ['12345678', '123456789', 'password', 'abc12345', '11111111'].includes(pw.toLowerCase())) return 'Mật khẩu quá dễ đoán, vui lòng chọn mật khẩu khác!';
  const uname = (u?.username || '').split('@')[0].toLowerCase();
  if (uname && uname.length >= 3 && pw.toLowerCase().includes(uname)) return 'Mật khẩu không được chứa tên đăng nhập!';
  if (u && verifyUserPassword(u, pw)) return 'Mật khẩu mới phải khác mật khẩu đang dùng!';
  return '';
}
function getLoginGuard(key) {
  if (!db.loginGuard) db.loginGuard = {};
  return db.loginGuard[key] || (db.loginGuard[key] = { fails: 0, lockUntil: 0 });
}
let lastActivityAt = Date.now();
['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart'].forEach(ev => document.addEventListener(ev, () => { lastActivityAt = Date.now(); }, { passive: true }));
setInterval(() => {
  const app = document.getElementById('app');
  if (!app || app.classList.contains('hidden') || !db.currentUserId) return;
  if (Date.now() - lastActivityAt > IDLE_LOGOUT_MINUTES * 60000) {
    handleLogout();
    showToast(`Đã tự đăng xuất do không thao tác quá ${IDLE_LOGOUT_MINUTES} phút.`, 'info');
  }
}, 30000);


let db = loadDB();
let currentTab = 'dashboard';
let sidebarCollapsed = false;
let purchasingSubTab = 'material';
let warehouseSubTab = 'stock';
let accountingSubTab = 'out_new';
let hrSubTab = 'users';
let poFilters = { poNo: '', quotationNo: '', itemCode: '', itemName: '' };
let prodFilters = { poNo: '', woNo: '', itemCode: '', itemName: '', urgency: 'ALL' };
let accInvoiceFilter = '';
let accInFilters = { invNo: '', supplier: '', mpoNo: '', status: 'ALL' };
const selectedRows = {};

function loadDB() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (!parsed.sellerInfo) parsed.sellerInfo = { ...DEFAULT_SELLER_INFO };
      if (!parsed.userPermissions) parsed.userPermissions = {};
      if (!parsed.outsourceOrders) parsed.outsourceOrders = [];
      if (!parsed.commercialPurchases) parsed.commercialPurchases = [];
      if (!parsed.toolPurchases) parsed.toolPurchases = [];
      if (!parsed.pendingDeliveries) parsed.pendingDeliveries = [];
      if (!parsed.tmIncoming) parsed.tmIncoming = [];
      if (!parsed.loginGuard) parsed.loginGuard = {};
      const hadPlain = (parsed.users || []).some(u => !u.pwHash);
      migratePasswords(parsed);
      if (hadPlain) localStorage.setItem(STORAGE_KEY, JSON.stringify(parsed));
      return parsed;
    }
  } catch (e) { console.error(e); }
  const seed = getInitialSeedData();
  seed.tmIncoming = []; seed.loginGuard = {};
  migratePasswords(seed);
  localStorage.setItem(STORAGE_KEY, JSON.stringify(seed));
  return seed;
}

function saveDB() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
  if (typeof window.saveDbToSupabase === 'function') {
    window.saveDbToSupabase(db);
  }
}

function resetDemoData() {
  const u = getCurrentUser();
  if (!u || u.role !== 'Admin') { showToast('Chỉ Admin mới được khôi phục dữ liệu mẫu!', 'error'); return; }
  openModal('Xác nhận khôi phục dữ liệu mẫu', `
    <div class="space-y-3 text-xs">
      <div class="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800">Toàn bộ dữ liệu nghiệp vụ sẽ bị thay bằng dữ liệu mẫu. Tài khoản, mật khẩu và phân quyền được giữ nguyên.</div>
      <div><label class="block font-semibold mb-1">Nhập mật khẩu Admin để xác nhận *</label><input id="rst_pw" type="password" autocomplete="current-password" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>`, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="confirmResetDemoData()" class="px-4 py-1.5 bg-rose-700 text-white rounded-lg text-xs font-semibold">Khôi phục</button>`);
}

function confirmResetDemoData() {
  const u = getCurrentUser();
  if (!u || u.role !== 'Admin' || !verifyUserPassword(u, document.getElementById('rst_pw').value)) { showToast('Mật khẩu Admin không đúng!', 'error'); return; }
  closeModal();
  const activeUserId = db.currentUserId;
  const keep = { users: db.users, userPermissions: db.userPermissions, loginGuard: db.loginGuard };
  db = getInitialSeedData();
  Object.assign(db, keep);
  db.tmIncoming = [];
  db.currentUserId = activeUserId;
  saveDB();
  Object.keys(selectedRows).forEach(k => delete selectedRows[k]);
  renderApp();
  showToast('Đã khôi phục toàn bộ dữ liệu mẫu CTS ERP!', 'info');
}

// ============================================================================
// 1B. AUTHENTICATION (LOGIN, LOGOUT, SESSION, CHANGE PASSWORD)
// ============================================================================
function getSavedSessionUserId() {
  localStorage.removeItem(SESSION_KEY); // không bao giờ tự đăng nhập từ phiên lưu lâu dài
  if (LOGIN_EVERY_LOAD) { sessionStorage.removeItem(SESSION_KEY); return null; }
  return sessionStorage.getItem(SESSION_KEY) || null;
}

function saveAuthSession(userId) {
  localStorage.removeItem(SESSION_KEY);
  if (LOGIN_EVERY_LOAD) sessionStorage.removeItem(SESSION_KEY);
  else sessionStorage.setItem(SESSION_KEY, userId);
}

function clearAuthSession() {
  localStorage.removeItem(SESSION_KEY);
  sessionStorage.removeItem(SESSION_KEY);
}

function renderLoginScreen() {
  const listEl = null; // đã gỡ danh sách tài khoản mẫu (lộ mật khẩu)
  if (listEl) {
    listEl.innerHTML = db.users.map(u => {
      const activeBadge = u.status === 'Hoạt động'
        ? `<span class="text-[10px] px-1.5 py-0.2 rounded bg-emerald-500/20 text-emerald-200">${u.role}</span>`
        : `<span class="text-[10px] px-1.5 py-0.2 rounded bg-rose-500/30 text-rose-200">Tạm khóa</span>`;
      return `
        <button type="button" onclick="fillDemoLogin('${u.username}', '${u.password || '123456'}')"
          class="w-full text-left p-2 rounded-lg bg-blue-900/70 hover:bg-blue-800 border border-blue-700/50 transition flex items-center justify-between gap-2">
          <div class="truncate">
            <div class="font-semibold text-white truncate">${u.name}</div>
            <div class="text-[11px] text-blue-200 font-mono truncate">${u.username}</div>
          </div>
          ${activeBadge}
        </button>
      `;
    }).join('');
  }
}

function fillDemoLogin(username, password) {
  document.getElementById('loginUsername').value = username;
  document.getElementById('loginPassword').value = password;
  document.getElementById('loginErrorBox').classList.add('hidden');
}

function toggleLoginPasswordVisibility() {
  const inp = document.getElementById('loginPassword');
  const btn = document.getElementById('togglePwdBtn');
  if (inp.type === 'password') {
    inp.type = 'text';
    btn.innerText = 'Ẩn mật khẩu';
  } else {
    inp.type = 'password';
    btn.innerText = 'Hiện mật khẩu';
  }
}

async function handleLoginSubmit(event) {
  event.preventDefault();
  if (CLOUD_ON) await cloudPull(); // luôn lấy tài khoản mới nhất từ máy chủ trước khi kiểm tra
  const rawUser = document.getElementById('loginUsername').value.trim().toLowerCase();
  const rawPwd = document.getElementById('loginPassword').value;
  const errBox = document.getElementById('loginErrorBox');

  const matchedUser = db.users.find(u => {
    const uname = (u.username || '').trim().toLowerCase();
    const shortUname = uname.split('@')[0];
    return uname === rawUser || shortUname === rawUser;
  });

  const guard = getLoginGuard(rawUser);
  if (guard.lockUntil > Date.now()) {
    const mins = Math.ceil((guard.lockUntil - Date.now()) / 60000);
    errBox.innerText = `Đăng nhập tạm bị khóa do nhập sai quá ${MAX_LOGIN_FAILS} lần. Vui lòng thử lại sau ${mins} phút hoặc liên hệ Admin.`;
    errBox.classList.remove('hidden');
    return;
  }
  const failLogin = () => {
    guard.fails = (guard.fails || 0) + 1;
    let msg = 'Sai tài khoản hoặc mật khẩu. Vui lòng thử lại.';
    if (guard.fails >= MAX_LOGIN_FAILS) {
      guard.lockUntil = Date.now() + LOCK_MINUTES * 60000; guard.fails = 0;
      msg = `Nhập sai quá ${MAX_LOGIN_FAILS} lần. Đăng nhập bị khóa ${LOCK_MINUTES} phút.`;
    } else msg += ` (Còn ${MAX_LOGIN_FAILS - guard.fails} lần thử)`;
    logAudit('Hệ thống CTS ERP', 'Đăng nhập thất bại', `Đăng nhập sai với tài khoản "${rawUser}" (lần ${guard.fails || MAX_LOGIN_FAILS})`);
    saveDB();
    document.getElementById('loginPassword').value = '';
    errBox.innerText = msg;
    errBox.classList.remove('hidden');
  };

  if (!matchedUser) { failLogin(); return; }

  if (matchedUser.status !== 'Hoạt động') {
    errBox.innerText = `Tài khoản "${matchedUser.name}" đang ở trạng thái Tạm khóa. Vui lòng liên hệ Admin để mở khóa.`;
    errBox.classList.remove('hidden');
    return;
  }

  if (!verifyUserPassword(matchedUser, rawPwd)) { failLogin(); return; }

  guard.fails = 0; guard.lockUntil = 0;
  errBox.classList.add('hidden');
  document.getElementById('loginPassword').value = '';
  if (matchedUser.mustChangePw) { showForceChangePassword(matchedUser); return; }
  completeLogin(matchedUser);
}

function showForceChangePassword(user) {
  const form = document.querySelector('#loginScreen form');
  if (form) form.classList.add('hidden');
  let box = document.getElementById('forceChangeBox');
  if (!box) { box = document.createElement('div'); box.id = 'forceChangeBox'; form.parentNode.insertBefore(box, form.nextSibling); }
  box.className = 'space-y-3 text-xs';
  box.innerHTML = `
    <div class="p-3 rounded-xl bg-amber-50 border border-amber-200 text-amber-900">
      <b>${user.name}</b>: tài khoản đang dùng mật khẩu mặc định hoặc vừa được Admin đặt lại. Bắt buộc đổi mật khẩu trước khi vào hệ thống.
    </div>
    <div><label class="block font-semibold text-slate-700 mb-1.5">Mật khẩu mới *</label><input id="fc_new" type="password" autocomplete="new-password" placeholder="Tối thiểu 8 ký tự, có chữ và số" class="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm"></div>
    <div><label class="block font-semibold text-slate-700 mb-1.5">Nhập lại mật khẩu mới *</label><input id="fc_confirm" type="password" autocomplete="new-password" class="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm"></div>
    <div id="fc_err" class="hidden p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-700"></div>
    <div class="flex gap-2">
      <button type="button" onclick="cancelForceChangePassword()" class="flex-1 py-2.5 border border-slate-300 rounded-xl font-semibold">Quay lại</button>
      <button type="button" onclick="saveForceChangePassword('${user.id}')" class="flex-1 py-2.5 bg-blue-800 text-white rounded-xl font-bold">Đổi mật khẩu & Đăng nhập</button>
    </div>`;
  box.classList.remove('hidden');
}

function cancelForceChangePassword() {
  document.getElementById('forceChangeBox')?.classList.add('hidden');
  document.querySelector('#loginScreen form')?.classList.remove('hidden');
}

function saveForceChangePassword(userId) {
  const u = db.users.find(x => x.id === userId);
  const nw = document.getElementById('fc_new').value, cf = document.getElementById('fc_confirm').value;
  const errEl = document.getElementById('fc_err');
  const err = checkPasswordPolicy(nw, u) || (nw !== cf ? 'Xác nhận mật khẩu mới không khớp!' : '');
  if (err) { errEl.innerText = err; errEl.classList.remove('hidden'); return; }
  setUserPassword(u, nw);
  u.mustChangePw = false;
  logAudit('Hệ thống CTS ERP', 'Đổi mật khẩu bắt buộc', `${u.name} (${u.username}) đổi mật khẩu lần đầu / sau khi được đặt lại`);
  cancelForceChangePassword();
  completeLogin(u);
}

function completeLogin(matchedUser) {
  lastActivityAt = Date.now();
  db.currentUserId = matchedUser.id;
  saveAuthSession(matchedUser.id);
  logAudit('Hệ thống CTS ERP', 'Đăng nhập', `Tài khoản ${matchedUser.name} (${matchedUser.username} - ${matchedUser.role}) đăng nhập hệ thống`);
  saveDB();

  currentTab = 'dashboard';
  document.getElementById('loginScreen').classList.add('hidden');
  document.getElementById('app').classList.remove('hidden');
  renderApp();
  showToast(`Xin chào ${matchedUser.name} (${matchedUser.role})!`, 'success');
}

function handleLogout() {
  const u = getCurrentUser();
  if (u) {
    logAudit('Hệ thống CTS ERP', 'Đăng xuất', `Tài khoản ${u.name} (${u.username}) đăng xuất khỏi hệ thống`);
  }
  db.currentUserId = null;
  saveDB();
  clearAuthSession();

  document.getElementById('loginPassword').value = '';
  document.getElementById('loginErrorBox').classList.add('hidden');
  document.getElementById('app').classList.add('hidden');
  document.getElementById('loginScreen').classList.remove('hidden');
  renderLoginScreen();
  showToast('Đã đăng xuất khỏi hệ thống!', 'info');
}

function openChangePasswordModal() {
  const u = getCurrentUser();
  if (!u) return;
  openModal(`Đổi Mật khẩu Cá nhân (${u.name})`, `
    <div class="space-y-3 text-xs">
      <div class="p-2.5 bg-slate-50 border border-slate-200 rounded-lg">
        Tài khoản đăng nhập: <b class="font-mono text-blue-800">${u.username}</b> (${u.role})
      </div>
      <div>
        <label class="block font-semibold mb-1">Mật khẩu hiện tại *</label>
        <input id="cp_old" type="password" placeholder="Nhập mật khẩu đang dùng..." class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
      </div>
      <div>
        <label class="block font-semibold mb-1">Mật khẩu mới *</label>
        <input id="cp_new" type="password" placeholder="Tối thiểu 8 ký tự, gồm cả chữ và số..." class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
      </div>
      <div>
        <label class="block font-semibold mb-1">Xác nhận mật khẩu mới *</label>
        <input id="cp_confirm" type="password" placeholder="Nhập lại mật khẩu mới..." class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveChangedPassword()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Cập nhật mật khẩu</button>
  `);
}

function saveChangedPassword() {
  const u = getCurrentUser();
  if (!u) return;
  const oldP = document.getElementById('cp_old').value;
  const newP = document.getElementById('cp_new').value;
  const confP = document.getElementById('cp_confirm').value;

  if (!verifyUserPassword(u, oldP)) {
    showToast('Mật khẩu hiện tại không chính xác!', 'error');
    return;
  }
  const policyErr = checkPasswordPolicy(newP, u);
  if (policyErr) { showToast(policyErr, 'error'); return; }
  if (newP !== confP) {
    showToast('Xác nhận mật khẩu mới không khớp!', 'error');
    return;
  }

  setUserPassword(u, newP);
  u.mustChangePw = false;
  logAudit('Hệ thống CTS ERP', 'Đổi mật khẩu', `Nhân viên ${u.name} (${u.username}) đã đổi mật khẩu đăng nhập`);
  saveDB();
  closeModal();
  handleLogout();
  showToast('Đã đổi mật khẩu thành công! Vui lòng đăng nhập lại bằng mật khẩu mới.', 'success');
}

// ============================================================================
// 2. CORE HELPERS, PERMISSIONS, AUDIT LOG & EXCEL EXPORT
// ============================================================================
function fmtNum(n) { return Number(n || 0).toLocaleString('vi-VN'); }
function fmtMoney(n) { return Number(n || 0).toLocaleString('vi-VN') + ' ₫'; }

function showToast(msg, type = 'info') {
  const c = document.getElementById('toastContainer');
  if (!c) return;
  const el = document.createElement('div');
  const colors = type === 'success' ? 'bg-emerald-800 text-white' : type === 'error' ? 'bg-rose-800 text-white' : 'bg-slate-900 text-white';
  el.className = `${colors} px-4 py-2.5 rounded-xl shadow-lg text-xs font-medium flex items-center gap-2 transition-all`;
  el.innerHTML = `<span>${msg}</span>`;
  c.appendChild(el);
  setTimeout(() => { el.style.opacity = '0'; setTimeout(() => el.remove(), 300); }, 3200);
}

function getCurrentUser() {
  return db.users.find(u => u.id === db.currentUserId) || null;
}

function getDefaultRolePerm(role, modId) {
  if (role === 'Admin') return { view: true, add: true, edit: true, del: true, export: true };
  if (modId === 'hr_admin') return { view: false, add: false, edit: false, del: false, export: false };
  const map = {
    'Kinh doanh': ['dashboard', 'customers', 'quotations', 'pos', 'delivery', 'reports'],
    'Kế hoạch SX': ['dashboard', 'pos', 'production', 'purchasing', 'warehouse', 'delivery', 'reports'],
    'Thủ kho': ['dashboard', 'suppliers', 'purchasing', 'warehouse', 'delivery'],
    'Kế toán': ['dashboard', 'customers', 'suppliers', 'pos', 'accounting', 'reports']
  };
  const allowed = map[role] || ['dashboard'];
  const ok = allowed.includes(modId);
  return { view: ok || modId === 'dashboard', add: ok, edit: ok, del: false, export: ok };
}

function getUserModulePerm(user, modId) {
  if (!user) return { view: false, add: false, edit: false, del: false, export: false };
  if (user.role === 'Admin') return { view: true, add: true, edit: true, del: true, export: true };
  if (db.userPermissions && db.userPermissions[user.id] && db.userPermissions[user.id][modId]) {
    return db.userPermissions[user.id][modId];
  }
  return getDefaultRolePerm(user.role, modId);
}

function can(modId, action = 'view') {
  const u = getCurrentUser();
  return !!getUserModulePerm(u, modId)[action];
}

function logAudit(moduleName, action, detail) {
  const u = getCurrentUser() || { name: 'Hệ thống', role: 'System' };
  const now = new Date();
  const pad = x => String(x).padStart(2, '0');
  const timeStr = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
  db.auditLogs.unshift({
    id: Date.now() + Math.random(),
    time: timeStr,
    user: u.name,
    role: u.role,
    module: moduleName,
    action,
    detail
  });
  if (db.auditLogs.length > 200) db.auditLogs.length = 200;
}

function getSelSet(key) {
  if (!selectedRows[key]) selectedRows[key] = new Set();
  return selectedRows[key];
}

function toggleRowSelect(key, id, ev) {
  if (ev) ev.stopPropagation();
  const set = getSelSet(key);
  if (set.has(id)) set.delete(id); else set.add(id);
  renderMain();
}

function toggleSelectAll(key, ids) {
  const set = getSelSet(key);
  if (set.size === ids.length && ids.length > 0) set.clear();
  else ids.forEach(id => set.add(id));
  renderMain();
}

function renderBulkToolbar(key, modId, editFnName, deleteFnName) {
  const set = getSelSet(key);
  if (set.size === 0) return '';
  const u = getCurrentUser();
  const isAdmin = u && u.role === 'Admin';
  const allowEdit = isAdmin || can(modId, 'edit');
  const allowDel = isAdmin || can(modId, 'del');
  return `
    <div class="mb-3 p-2.5 bg-blue-50 border border-blue-200 rounded-xl flex flex-wrap items-center justify-between gap-2 text-xs">
      <span class="font-bold text-blue-900">Đã chọn ${set.size} dòng dữ liệu</span>
      <div class="flex flex-wrap gap-2">
        ${editFnName && allowEdit ? `<button onclick="${editFnName}()" class="px-3 py-1 bg-blue-800 text-white rounded-lg font-semibold hover:bg-blue-900">Sửa hàng loạt (${set.size})</button>` : ''}
        ${deleteFnName && allowDel ? `<button onclick="${deleteFnName}()" class="px-3 py-1 bg-rose-700 text-white rounded-lg font-semibold hover:bg-rose-800">Xóa hàng loạt (${set.size})</button>` : ''}
        <button onclick="getSelSet('${key}').clear(); renderMain();" class="px-2.5 py-1 bg-white border border-slate-300 text-slate-700 rounded-lg font-medium">Bỏ chọn</button>
      </div>
    </div>
  `;
}


let purchasingHistoryFilter = { type: 'ALL', keyword: '' };
const paginationState = {};

// ===== LỌC TỪ NGÀY – ĐẾN NGÀY CHO TẤT CẢ CÁC TAB =====
const tabDateFilters = {};
const DATE_FIELDS = ['date', 'quoteDate', 'poDate', 'orderDate', 'invDate', 'invoiceDate', 'buyDate', 'startDate', 'deliveryDate', 'receiveDate', 'time', 'createdAt', 'dueDate'];
const NO_DATE_TABS = ['customers', 'suppliers'];
function itemDay(it) {
  if (!it || typeof it !== 'object') return '';
  for (const k of DATE_FIELDS) { const v = it[k]; if (v && /^\d{4}-\d{2}-\d{2}/.test(String(v))) return String(v).slice(0, 10); }
  return '';
}
function applyTabDateFilter(items) {
  const f = tabDateFilters[currentTab];
  if (!f || (!f.from && !f.to) || !Array.isArray(items)) return items;
  return items.filter(it => {
    const d = itemDay(it);
    if (!d) return true; // dữ liệu không có ngày (danh mục, tồn kho...) giữ nguyên
    if (f.from && d < f.from) return false;
    if (f.to && d > f.to) return false;
    return true;
  });
}
function setTabDate(field, val) {
  (tabDateFilters[currentTab] = tabDateFilters[currentTab] || { from: '', to: '' })[field] = val;
  Object.values(paginationState).forEach(st => st.page = 1);
  renderMain();
}
function clearTabDate() { delete tabDateFilters[currentTab]; renderMain(); }
function renderTabDateBar() {
  const f = tabDateFilters[currentTab] || { from: '', to: '' };
  const on = f.from || f.to;
  const inp = 'border border-slate-300 rounded-lg px-2 py-1 text-xs bg-white';
  return `<div id="tabDateBar" class="mb-3 p-2.5 rounded-xl border ${on ? 'border-blue-300 bg-blue-50' : 'border-slate-200 bg-white'} flex flex-wrap items-center gap-2 text-xs">
    <span class="font-semibold text-slate-700">📅 Lọc theo ngày:</span>
    <label class="text-slate-500">Từ</label><input type="date" class="${inp}" value="${f.from}" onchange="setTabDate('from', this.value)">
    <label class="text-slate-500">Đến</label><input type="date" class="${inp}" value="${f.to}" onchange="setTabDate('to', this.value)">
    ${on ? `<button onclick="clearTabDate()" class="px-2.5 py-1 border border-slate-300 bg-white rounded-lg font-semibold hover:bg-slate-50">Xóa lọc ngày</button>` : ''}
    <span class="text-[11px] text-slate-400">Áp dụng cho các danh sách trong tab này</span>
  </div>`;
}
function getPaginatedData(tableKey, items) {
  items = applyTabDateFilter(items);
  if (!paginationState[tableKey]) {
    paginationState[tableKey] = { page: 1, pageSize: 20 };
  }
  const st = paginationState[tableKey];
  const totalItems = items.length;
  const totalPages = Math.max(1, Math.ceil(totalItems / st.pageSize));
  if (st.page > totalPages) st.page = totalPages;
  if (st.page < 1) st.page = 1;
  const startIdx = (st.page - 1) * st.pageSize;
  const pagedItems = items.slice(startIdx, startIdx + st.pageSize);
  return { pagedItems, page: st.page, pageSize: st.pageSize, totalItems, totalPages, startIdx };
}

function setTablePage(tableKey, newPage) {
  if (!paginationState[tableKey]) paginationState[tableKey] = { page: 1, pageSize: 20 };
  paginationState[tableKey].page = Math.max(1, Number(newPage) || 1);
  renderMain();
}

function setTablePageSize(tableKey, newSize) {
  paginationState[tableKey] = { page: 1, pageSize: Number(newSize) || 20 };
  renderMain();
}

function renderPaginationFooter(tableKey, meta) {
  const { page, pageSize, totalItems, totalPages, startIdx } = meta;
  const from = totalItems === 0 ? 0 : startIdx + 1;
  const to = Math.min(totalItems, startIdx + pageSize);
  return `
    <div class="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
      <div class="flex items-center gap-2">
        <span>Hiển thị</span>
        <select onchange="setTablePageSize('${tableKey}', this.value)" class="border border-slate-300 rounded px-2 py-1 bg-white font-semibold text-slate-800 cursor-pointer">
          ${[10, 20, 50, 100].map(sz => `<option value="${sz}" ${pageSize === sz ? 'selected' : ''}>${sz}</option>`).join('')}
        </select>
        <span>dòng/trang &bull; <b>${from}–${to}</b> trên tổng số <b>${totalItems}</b> bản ghi</span>
      </div>
      <div class="flex items-center gap-1">
        <button type="button" onclick="setTablePage('${tableKey}', 1)" ${page <= 1 ? 'disabled' : ''} class="px-2.5 py-1 rounded border border-slate-300 bg-white font-semibold hover:bg-slate-100 disabled:opacity-40">Đầu</button>
        <button type="button" onclick="setTablePage('${tableKey}', ${page - 1})" ${page <= 1 ? 'disabled' : ''} class="px-2.5 py-1 rounded border border-slate-300 bg-white font-semibold hover:bg-slate-100 disabled:opacity-40">Trước</button>
        <span class="px-2 py-1 font-semibold text-slate-800">
          Trang <input type="number" min="1" max="${totalPages}" value="${page}" onchange="setTablePage('${tableKey}', this.value)" class="w-12 text-center border border-slate-300 rounded py-0.5 mx-1 bg-white font-bold text-blue-800"> / ${totalPages}
        </span>
        <button type="button" onclick="setTablePage('${tableKey}', ${page + 1})" ${page >= totalPages ? 'disabled' : ''} class="px-2.5 py-1 rounded border border-slate-300 bg-white font-semibold hover:bg-slate-100 disabled:opacity-40">Sau</button>
        <button type="button" onclick="setTablePage('${tableKey}', ${totalPages})" ${page >= totalPages ? 'disabled' : ''} class="px-2.5 py-1 rounded border border-slate-300 bg-white font-semibold hover:bg-slate-100 disabled:opacity-40">Cuối</button>
      </div>
    </div>
  `;
}

function exportExcelXLSX(filename, sheetName, headers, rows) {
  try {
    const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName || 'Data');
    XLSX.writeFile(wb, filename);
    showToast(`Đã xuất file Excel ${filename}!`, 'success');
  } catch (e) {
    showToast('Lỗi xuất Excel: ' + e.message, 'error');
  }
}

function resolvePOLineFull(pol) {
  const q = db.quotations.find(x => x.quotationNo === pol.quotationNo);
  const line = q ? q.lines.find(l => l.lineCode === pol.lineCode) : null;
  const cust = q ? db.customers.find(c => c.id === q.customerId) : null;
  const qty = line ? Number(line.qty) : 0;
  const unitPrice = line ? Number(line.unitPrice) : 0;
  const amount = qty * unitPrice;
  const invs = db.outInvoices.filter(i => i.poNo === pol.poNo && i.lineCode === pol.lineCode);
  const delivs = db.deliveries.filter(d => d.poNo === pol.poNo && d.lineCode === pol.lineCode);
  const totalDelivered = delivs.reduce((s, d) => s + Number(d.deliveredQty), 0);
  const wo = db.productionOrders.find(w => w.poNo === pol.poNo && w.lineCode === pol.lineCode);

  const linkedOutsources = (db.outsourceOrders || []).filter(o => o.customerPoNo === pol.poNo && o.lineCode === pol.lineCode);
  const outsourceSuppliers = linkedOutsources.map(o => {
    const sup = db.suppliers.find(s => s.id === o.supplierId);
    return {
      opoNo: o.opoNo,
      supplierId: o.supplierId,
      supplierName: sup ? sup.name : o.supplierId,
      processSpec: o.processSpec,
      status: o.status
    };
  });

  return {
    ...pol,
    customerId: q ? q.customerId : '',
    customerName: cust ? cust.name : (q ? q.customerId : '-'),
    customerAddress: cust ? cust.address : '-',
    customerContact: cust ? cust.contact : '-',
    customerPhone: cust ? cust.phone : '-',
    customerTax: cust ? cust.taxCode : '-',
    project: q ? q.project : '-',
    itemCode: line ? line.itemCode : '-',
    itemName: line ? line.itemName : '-',
    drawingNo: line ? line.drawingNo : '-',
    material: line ? line.material : '-',
    qty,
    unitPrice,
    amount,
    hasInvoice: invs.length > 0,
    invoiceNo: invs.length ? invs.map(i => i.invNo).join(', ') : 'Chưa xuất HĐ',
    invoiceDate: invs.length ? invs.map(i => i.invDate).join(', ') : '-',
    totalDelivered,
    deliveryStatus: totalDelivered >= qty && qty > 0 ? 'Đã giao đủ' : totalDelivered > 0 ? `Giao một phần (${totalDelivered}/${qty})` : 'Chưa giao',
    wo,
    isOutsourced: outsourceSuppliers.length > 0,
    outsourceSuppliers
  };
}

// ============================================================================
// 3. TOPBAR, SIDEBAR, GLOBAL SEARCH & NAVIGATION
// ============================================================================
function renderTopbarBrand() {
  const el = document.getElementById('topbarBrandArea');
  if (!el) return;
  const s = db.sellerInfo || DEFAULT_SELLER_INFO;
  el.innerHTML = `
    ${s.logoUrl
      ? `<img src="${s.logoUrl}" class="h-8 w-auto object-contain rounded">`
      : `<div class="w-8 h-8 rounded-lg bg-blue-800 text-white font-bold flex items-center justify-center text-xs shadow-2xs">${s.shortName || 'CTS'}</div>`
    }
    <div>
      <div class="font-bold text-slate-900 text-sm leading-tight">${s.shortName || 'CTS'} ERP <span class="hidden sm:inline text-blue-800 font-semibold">• MANUFACTURING SYSTEM</span></div>
      <div class="text-[11px] text-slate-500 hidden md:block">${s.companyName}</div>
    </div>
  `;
}

function renderCurrentUserBadge() {
  const badge = document.getElementById('currentUserBadge');
  const u = getCurrentUser();
  if (!badge || !u) return;
  badge.innerHTML = `
    <span class="w-2 h-2 rounded-full bg-emerald-500"></span>
    <span class="font-bold text-blue-950">${u.name}</span>
    <span class="px-1.5 py-0.5 rounded bg-blue-800 text-white text-[10px] font-semibold">${u.role}</span>
  `;
}

function toggleSidebar() {
  sidebarCollapsed = !sidebarCollapsed;
  const sb = document.getElementById('sidebar');
  if (!sb) return;
  sb.classList.toggle('w-64', !sidebarCollapsed);
  sb.classList.toggle('w-16', sidebarCollapsed);
  renderSidebar();
}

function renderSidebar() {
  const nav = document.getElementById('sidebarNav');
  if (!nav) return;
  nav.innerHTML = MODULES_CONFIG.map(m => {
    const allowed = can(m.id, 'view');
    const active = currentTab === m.id;
    let badgeHtml = '';
    if (!sidebarCollapsed && m.id === 'delivery' && db.pendingDeliveries.length > 0) {
      badgeHtml = `<span class="ml-auto px-1.5 py-0.5 text-[10px] font-bold rounded-full bg-amber-500 text-white">${db.pendingDeliveries.length}</span>`;
    }
    return `
      <button onclick="selectTab('${m.id}')" ${!allowed ? 'disabled' : ''}
        title="${m.code}. ${m.name}"
        class="w-full flex items-center gap-2.5 px-2.5 py-2 rounded-lg text-xs font-medium transition ${
          active ? 'bg-blue-800 text-white shadow-2xs' : allowed ? 'text-slate-700 hover:bg-slate-100' : 'text-slate-300 cursor-not-allowed'
        }">
        <svg class="w-4 h-4 flex-shrink-0" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="${m.icon}"/></svg>
        ${!sidebarCollapsed ? `<span class="truncate"><span class="opacity-75 font-semibold mr-1">${m.code}.</span>${m.name}</span>${badgeHtml}` : ''}
      </button>
    `;
  }).join('');
}

function selectTab(tabId) {
  if (!can(tabId, 'view')) {
    showToast('Tài khoản của bạn không có quyền truy cập phân hệ này!', 'error');
    return;
  }
  currentTab = tabId;
  renderSidebar();
  renderMain();
}

function handleGlobalSearch(q) {
  const box = document.getElementById('globalSearchResults');
  if (!box) return;
  const term = q.trim().toLowerCase();
  if (!term) { box.classList.add('hidden'); return; }

  const matches = db.poLines.map(resolvePOLineFull).filter(r =>
    r.poNo.toLowerCase().includes(term) ||
    r.quotationNo.toLowerCase().includes(term) ||
    r.lineCode.toLowerCase().includes(term) ||
    r.itemName.toLowerCase().includes(term) ||
    r.itemCode.toLowerCase().includes(term)
  );

  if (matches.length === 0) {
    box.innerHTML = `<div class="p-2 text-xs text-slate-500">Không tìm thấy dòng hàng PO khớp "${q}"</div>`;
  } else {
    box.innerHTML = matches.map(r => `
      <div onclick="openPO360Modal('${r.id}'); document.getElementById('globalSearchResults').classList.add('hidden');" class="p-2 hover:bg-blue-50 rounded-lg cursor-pointer border-b border-slate-100 last:border-0 text-xs">
        <div class="font-bold text-blue-800">${r.poNo} • ${r.lineCode} <span class="text-slate-500 font-normal">(${r.quotationNo})</span></div>
        <div class="font-semibold text-slate-800">${r.itemCode} - ${r.itemName}</div>
        <div class="text-[11px] text-slate-500">KH: ${r.customerName} | SL: ${fmtNum(r.qty)} | ${r.deliveryStatus}</div>
      </div>
    `).join('');
  }
  box.classList.remove('hidden');
}

function renderMain() {
  const main = document.getElementById('mainContent');
  if (!main) return;
  if (!getCurrentUser()) { bootAuthOrApp(); return; } // chưa đăng nhập → luôn về màn hình đăng nhập
  switch (currentTab) {
    case 'dashboard': renderDashboard(main); break;
    case 'customers': renderCustomers(main); break;
    case 'suppliers': renderSuppliers(main); break;
    case 'quotations': renderQuotations(main); break;
    case 'pos': renderPOs(main); break;
    case 'production': renderProduction(main); break;
    case 'purchasing': renderPurchasing(main); break;
    case 'warehouse': renderWarehouse(main); break;
    case 'delivery': renderDelivery(main); break;
    case 'accounting': renderAccounting(main); break;
    case 'reports': renderReports(main); break;
    case 'hr_admin': renderHRAdmin(main); break;
    default: renderDashboard(main);
  }
  if (!NO_DATE_TABS.includes(currentTab)) main.insertAdjacentHTML('afterbegin', renderTabDateBar());
}

// ============================================================================
// 4. MODULE 01: DASHBOARD TỔNG QUAN
// ============================================================================
function renderDashboard(container) {
  const totalPOVal = db.poLines.map(resolvePOLineFull).reduce((s, r) => s + r.amount, 0);
  const totalRevenue = db.outInvoices.reduce((s, i) => s + Number(i.amount), 0);
  const totalAR = db.outInvoices.reduce((s, i) => s + (i.amount - i.paidAmount), 0);
  const totalAP = db.inInvoices.reduce((s, i) => s + (i.amount - i.paidAmount), 0);
  const urgentCount = db.productionOrders.filter(w => !w.stages['Đóng gói'] && getDaysUntilDue(w.dueDate) <= 3).length;
  const dashPoMeta = getPaginatedData('dash_pos', db.poLines.map(resolvePOLineFull));

  container.innerHTML = `
    <div class="mb-5 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">01. Tổng quan Điều hành Sản xuất CTS ERP</h1>
        <p class="text-xs text-slate-500">Hệ thống quản trị doanh nghiệp sản xuất cơ khí • Dữ liệu liên kết 4 khóa real-time</p>
      </div>
      <div class="flex gap-2">
        <button onclick="selectTab('quotations')" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">04. Báo giá (${db.quotations.length})</button>
        <button onclick="selectTab('pos')" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">05. Đơn hàng PO (${db.poLines.length})</button>
      </div>
    </div>

    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 mb-6">
      <div class="bg-white p-4 rounded-xl border border-slate-200 shadow-2xs">
        <div class="text-xs font-medium text-slate-500">Tổng giá trị Đơn hàng PO</div>
        <div class="text-xl font-bold text-blue-800 mt-1">${fmtMoney(totalPOVal)}</div>
        <div class="text-[11px] text-slate-500 mt-1">${db.poLines.length} dòng hàng đang quản lý</div>
      </div>
      <div class="bg-white p-4 rounded-xl border border-slate-200 shadow-2xs">
        <div class="text-xs font-medium text-slate-500">Doanh thu đã xuất Hóa đơn</div>
        <div class="text-xl font-bold text-emerald-700 mt-1">${fmtMoney(totalRevenue)}</div>
        <div class="text-[11px] text-slate-500 mt-1">${db.outInvoices.length} hóa đơn đầu ra</div>
      </div>
      <div class="bg-white p-4 rounded-xl border border-slate-200 shadow-2xs">
        <div class="text-xs font-medium text-slate-500">Công nợ Phải thu (AR)</div>
        <div class="text-xl font-bold text-amber-700 mt-1">${fmtMoney(totalAR)}</div>
        <div class="text-[11px] text-slate-500 mt-1">Phải trả NCC (AP): <b class="text-rose-700">${fmtMoney(totalAP)}</b></div>
      </div>
      <div class="bg-white p-4 rounded-xl border border-slate-200 shadow-2xs">
        <div class="text-xs font-medium text-slate-500">Cảnh báo Sản xuất & Giao hàng</div>
        <div class="text-xl font-bold text-rose-700 mt-1">${urgentCount} đơn gấp (&le;3d)</div>
        <div class="text-[11px] text-amber-700 font-semibold mt-1">${db.pendingDeliveries.length} PO chờ xuất lệnh giao</div>
      </div>
    </div>

    <div class="grid grid-cols-1 lg:grid-cols-2 gap-5">
      <div class="bg-white rounded-xl border border-slate-200 p-4">
        <div class="flex items-center justify-between mb-3">
          <h3 class="font-bold text-sm text-slate-800">Tiến độ Lệnh Sản Xuất Xưởng</h3>
          <button onclick="selectTab('production')" class="text-xs text-blue-800 font-semibold hover:underline">Chi tiết &rarr;</button>
        </div>
        <div class="space-y-3">
          ${db.productionOrders.map(wo => {
            const pct = Math.min(100, Math.round((wo.completedQty / (wo.targetQty || 1)) * 100));
            return `
              <div class="p-3 rounded-lg bg-slate-50 border border-slate-200 text-xs">
                <div class="flex justify-between font-bold mb-1">
                  <span class="text-blue-800">${wo.woNo} • ${wo.poNo} (${wo.lineCode})</span>
                  <span class="text-emerald-700">${wo.currentStage} (${pct}%)</span>
                </div>
                <div class="w-full bg-slate-200 h-2 rounded-full overflow-hidden">
                  <div class="bg-blue-800 h-full" style="width:${pct}%"></div>
                </div>
                <div class="flex justify-between text-[11px] text-slate-500 mt-1">
                  <span>Đạt: ${fmtNum(wo.completedQty)}/${fmtNum(wo.targetQty)} | NG: ${wo.ngQty}</span>
                  <span>Hạn: <b>${wo.dueDate}</b></span>
                </div>
              </div>
            `;
          }).join('')}
        </div>
      </div>

      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden flex flex-col justify-between">
        <div class="p-4">
          <div class="flex items-center justify-between mb-3">
            <h3 class="font-bold text-sm text-slate-800">Đơn hàng PO mới nhất (Nhấn xem Hồ sơ 360°)</h3>
            <button onclick="selectTab('pos')" class="text-xs text-blue-800 font-semibold hover:underline">Tất cả PO &rarr;</button>
          </div>
          <div class="overflow-x-auto">
            <table class="w-full table-dense text-left">
              <thead><tr><th>Số PO</th><th>Dòng / Mã SP</th><th>Khách hàng</th><th class="text-right">Thành tiền</th></tr></thead>
              <tbody>
                ${dashPoMeta.pagedItems.map(r => `
                  <tr onclick="openPO360Modal('${r.id}')" class="cursor-pointer">
                    <td class="font-bold text-blue-800">${r.poNo}</td>
                    <td><b>${r.lineCode}</b> • ${r.itemCode}</td>
                    <td class="max-w-[150px] truncate">${r.customerName}</td>
                    <td class="text-right font-bold">${fmtMoney(r.amount)}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>
        ${renderPaginationFooter('dash_pos', dashPoMeta)}
      </div>
    </div>
  `;
}

// ============================================================================
// MODULE 02: KHÁCH HÀNG
// ============================================================================
function renderCustomers(container) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canEdit = isAdmin || can('customers', 'edit');
  const canDel = isAdmin || can('customers', 'del');
  const meta = getPaginatedData('customers', db.customers);
  const sel = getSelSet('customers');
  const allIds = meta.pagedItems.map(c => c.id);

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">02. Quản lý Khách hàng</h1>
        <p class="text-xs text-slate-500">Danh mục khách hàng, mã số thuế, điều khoản thanh toán (tự động đồng bộ sang Báo giá, PO và Phiếu giao hàng)</p>
      </div>
      <div class="flex gap-2">
        <button onclick="exportExcelXLSX('CTS_Khach_Hang.xlsx','KhachHang',['Mã KH','Tên Khách Hàng','MST','Người Liên Hệ','SĐT','Email','Điều Khoản TT','Địa Chỉ'],db.customers.map(c=>[c.id,c.name,c.taxCode,c.contact,c.phone,c.email,c.paymentTerm,c.address]))" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg">Xuất Excel</button>
        ${(isAdmin || can('customers', 'add')) ? `<button onclick="openCustomerModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Thêm Khách hàng</button>` : ''}
      </div>
    </div>

    ${renderBulkToolbar('customers', 'customers', 'openBulkEditCustomersModal', 'bulkDeleteCustomers')}

    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead>
            <tr>
              <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('customers', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
              <th>Mã KH</th>
              <th>Tên Khách hàng</th>
              <th>Mã số thuế</th>
              <th>Người liên hệ</th>
              <th>Điện thoại / Email</th>
              <th>Điều khoản TT</th>
              <th>Địa chỉ</th>
              ${(canEdit || canDel) ? `<th class="text-right">Thao tác</th>` : ''}
            </tr>
          </thead>
          <tbody>
            ${meta.pagedItems.map(c => `
              <tr class="${sel.has(c.id)?'row-selected':''}">
                <td><input type="checkbox" ${sel.has(c.id)?'checked':''} onchange="toggleRowSelect('customers','${c.id}',event)"></td>
                <td class="font-bold text-blue-800">${c.id}</td>
                <td class="font-semibold text-slate-900">${c.name}</td>
                <td class="font-mono text-xs">${c.taxCode}</td>
                <td>${c.contact}</td>
                <td><div>${c.phone}</div><div class="text-[11px] text-slate-500">${c.email}</div></td>
                <td><span class="px-2 py-0.5 rounded bg-blue-50 text-blue-800 text-[11px] font-semibold">${c.paymentTerm}</span></td>
                <td class="max-w-[200px] truncate" title="${c.address}">${c.address}</td>
                ${(canEdit || canDel) ? `
                  <td class="text-right space-x-1 whitespace-nowrap">
                    ${canEdit ? `<button onclick="openCustomerModal('${c.id}')" class="px-2.5 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                    ${canDel ? `<button onclick="deleteCustomer('${c.id}')" class="px-2.5 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                  </td>
                ` : ''}
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('customers', meta)}
    </div>
  `;
}

function openBulkEditCustomersModal() {
  const sel = getSelSet('customers');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Khách hàng)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Điều khoản thanh toán mới</label><input id="bec_term" placeholder="VD: Net 30 ngày" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditCustomers()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditCustomers() {
  const sel = getSelSet('customers');
  const term = document.getElementById('bec_term').value.trim();
  if (term) {
    db.customers.forEach(c => { if (sel.has(c.id)) c.paymentTerm = term; });
    logAudit('Khách hàng', 'Sửa hàng loạt', `Cập nhật điều khoản TT cho ${sel.size} khách hàng`);
  }
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt khách hàng!', 'success');
}

function bulkDeleteCustomers() {
  const sel = getSelSet('customers');
  db.customers = db.customers.filter(c => !sel.has(c.id));
  logAudit('Khách hàng', 'Xóa hàng loạt', `Xóa ${sel.size} khách hàng`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các khách hàng đã chọn!', 'info');
}

function openCustomerModal(custId = null) {
  const c = custId ? db.customers.find(x => x.id === custId) : null;
  const nextId = 'KH-' + String(db.customers.length + 1).padStart(3, '0');
  openModal(c ? `Sửa thông tin Khách hàng (${c.id})` : 'Thêm Khách hàng mới', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Mã Khách hàng</label><input id="cu_id" value="${c ? c.id : nextId}" ${c ? 'readonly' : ''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${c?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Mã số thuế</label><input id="cu_tax" value="${c ? c.taxCode : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Tên Công ty / Khách hàng *</label><input id="cu_name" value="${c ? c.name : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
      <div><label class="block font-semibold mb-1">Người liên hệ</label><input id="cu_contact" value="${c ? c.contact : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Số điện thoại</label><input id="cu_phone" value="${c ? c.phone : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Email</label><input id="cu_email" value="${c ? c.email : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Điều khoản thanh toán</label><input id="cu_term" value="${c ? c.paymentTerm : 'Net 30 ngày'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Địa chỉ giao hàng / trụ sở</label><input id="cu_addr" value="${c ? c.address : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveCustomer(${c ? `'${c.id}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Khách hàng</button>
  `);
}

function saveCustomer(editId) {
  const id = document.getElementById('cu_id').value.trim();
  const name = document.getElementById('cu_name').value.trim();
  if (!id || !name) { showToast('Vui lòng nhập Mã và Tên khách hàng!', 'error'); return; }
  const payload = {
    id,
    name,
    taxCode: document.getElementById('cu_tax').value.trim(),
    contact: document.getElementById('cu_contact').value.trim(),
    phone: document.getElementById('cu_phone').value.trim(),
    email: document.getElementById('cu_email').value.trim(),
    paymentTerm: document.getElementById('cu_term').value.trim(),
    address: document.getElementById('cu_addr').value.trim()
  };
  if (editId) {
    const idx = db.customers.findIndex(x => x.id === editId);
    if (idx >= 0) db.customers[idx] = payload;
    logAudit('Khách hàng', 'Sửa khách hàng', `Cập nhật ${id} - ${name}`);
  } else {
    db.customers.unshift(payload);
    logAudit('Khách hàng', 'Thêm khách hàng', `Thêm mới ${id} - ${name}`);
  }
  saveDB(); closeModal(); renderMain(); showToast('Đã lưu thông tin khách hàng!', 'success');
}

function deleteCustomer(id) {
  const c = db.customers.find(x => x.id === id);
  db.customers = db.customers.filter(x => x.id !== id);
  logAudit('Khách hàng', 'Xóa khách hàng', `Xóa khách hàng ${id} (${c?.name || ''})`);
  saveDB(); renderMain(); showToast(`Đã xóa khách hàng ${id}!`, 'info');
}

// ============================================================================
// MODULE 03: NHÀ CUNG CẤP
// ============================================================================
function renderSuppliers(container) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canEdit = isAdmin || can('suppliers', 'edit');
  const canDel = isAdmin || can('suppliers', 'del');
  const meta = getPaginatedData('suppliers', db.suppliers);
  const sel = getSelSet('suppliers');
  const allIds = meta.pagedItems.map(s => s.id);

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">03. Quản lý Nhà cung cấp</h1>
        <p class="text-xs text-slate-500">Nhà cung cấp vật tư thép/inox, hàng thương mại, CCDC và đơn vị gia công ngoài</p>
      </div>
      <div class="flex gap-2">
        <button onclick="exportExcelXLSX('CTS_Nha_Cung_Cap.xlsx','NhaCungCap',['Mã NCC','Tên NCC','MST','Nhóm Hàng','Liên Hệ','SĐT','Điều Khoản','Địa Chỉ'],db.suppliers.map(s=>[s.id,s.name,s.taxCode,s.category,s.contact,s.phone,s.paymentTerm,s.address]))" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg">Xuất Excel</button>
        ${(isAdmin || can('suppliers', 'add')) ? `<button onclick="openSupplierModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Thêm Nhà cung cấp</button>` : ''}
      </div>
    </div>

    ${renderBulkToolbar('suppliers', 'suppliers', 'openBulkEditSuppliersModal', 'bulkDeleteSuppliers')}

    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead>
            <tr>
              <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('suppliers', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
              <th>Mã NCC</th>
              <th>Tên Nhà cung cấp</th>
              <th>MST</th>
              <th>Nhóm hàng cung cấp</th>
              <th>Liên hệ / SĐT</th>
              <th>Điều khoản mua</th>
              <th>Địa chỉ</th>
              ${(canEdit || canDel) ? `<th class="text-right">Thao tác</th>` : ''}
            </tr>
          </thead>
          <tbody>
            ${meta.pagedItems.map(s => `
              <tr class="${sel.has(s.id)?'row-selected':''}">
                <td><input type="checkbox" ${sel.has(s.id)?'checked':''} onchange="toggleRowSelect('suppliers','${s.id}',event)"></td>
                <td class="font-bold text-blue-800">${s.id}</td>
                <td class="font-semibold text-slate-900">${s.name}</td>
                <td class="font-mono text-xs">${s.taxCode}</td>
                <td>${s.category}</td>
                <td><div>${s.contact}</div><div class="text-[11px] text-slate-500">${s.phone}</div></td>
                <td><span class="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-[11px] font-semibold">${s.paymentTerm}</span></td>
                <td class="max-w-[200px] truncate" title="${s.address}">${s.address}</td>
                ${(canEdit || canDel) ? `
                  <td class="text-right space-x-1 whitespace-nowrap">
                    ${canEdit ? `<button onclick="openSupplierModal('${s.id}')" class="px-2.5 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                    ${canDel ? `<button onclick="deleteSupplier('${s.id}')" class="px-2.5 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                  </td>
                ` : ''}
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('suppliers', meta)}
    </div>
  `;
}

function openBulkEditSuppliersModal() {
  const sel = getSelSet('suppliers');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Nhà cung cấp)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Điều khoản mua hàng</label><input id="bes_term" placeholder="VD: Net 30 ngày" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Cập nhật Nhóm hàng cung cấp</label><input id="bes_cat" placeholder="VD: Thép tấm / Inox / CCDC" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditSuppliers()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditSuppliers() {
  const sel = getSelSet('suppliers');
  const term = document.getElementById('bes_term').value.trim();
  const cat = document.getElementById('bes_cat').value.trim();
  db.suppliers.forEach(s => {
    if (sel.has(s.id)) {
      if (term) s.paymentTerm = term;
      if (cat) s.category = cat;
    }
  });
  logAudit('Nhà cung cấp', 'Sửa hàng loạt', `Cập nhật ${sel.size} nhà cung cấp`);
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt nhà cung cấp!', 'success');
}

function bulkDeleteSuppliers() {
  const sel = getSelSet('suppliers');
  db.suppliers = db.suppliers.filter(s => !sel.has(s.id));
  logAudit('Nhà cung cấp', 'Xóa hàng loạt', `Xóa ${sel.size} nhà cung cấp`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các nhà cung cấp đã chọn!', 'info');
}

function openSupplierModal(supId = null) {
  const s = supId ? db.suppliers.find(x => x.id === supId) : null;
  const nextId = 'NCC-' + String(db.suppliers.length + 1).padStart(3, '0');
  openModal(s ? `Sửa Nhà cung cấp (${s.id})` : 'Thêm Nhà cung cấp mới', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Mã NCC</label><input id="su_id" value="${s ? s.id : nextId}" ${s ? 'readonly' : ''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${s?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Mã số thuế</label><input id="su_tax" value="${s ? s.taxCode : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Tên Nhà cung cấp *</label><input id="su_name" value="${s ? s.name : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
      <div><label class="block font-semibold mb-1">Nhóm hàng / Dịch vụ</label><input id="su_cat" value="${s ? s.category : 'Thép tấm / Inox'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Điều khoản mua hàng</label><input id="su_term" value="${s ? s.paymentTerm : 'Net 30 ngày'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Người liên hệ</label><input id="su_contact" value="${s ? s.contact : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Điện thoại</label><input id="su_phone" value="${s ? s.phone : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Địa chỉ</label><input id="su_addr" value="${s ? s.address : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveSupplier(${s ? `'${s.id}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Nhà cung cấp</button>
  `);
}

function saveSupplier(editId) {
  const id = document.getElementById('su_id').value.trim();
  const name = document.getElementById('su_name').value.trim();
  if (!id || !name) { showToast('Vui lòng nhập Mã và Tên nhà cung cấp!', 'error'); return; }
  const payload = {
    id,
    name,
    taxCode: document.getElementById('su_tax').value.trim(),
    category: document.getElementById('su_cat').value.trim(),
    contact: document.getElementById('su_contact').value.trim(),
    phone: document.getElementById('su_phone').value.trim(),
    paymentTerm: document.getElementById('su_term').value.trim(),
    address: document.getElementById('su_addr').value.trim()
  };
  if (editId) {
    const idx = db.suppliers.findIndex(x => x.id === editId);
    if (idx >= 0) db.suppliers[idx] = payload;
    logAudit('Nhà cung cấp', 'Sửa NCC', `Cập nhật ${id} - ${name}`);
  } else {
    db.suppliers.unshift(payload);
    logAudit('Nhà cung cấp', 'Thêm NCC', `Thêm mới ${id} - ${name}`);
  }
  saveDB(); closeModal(); renderMain(); showToast('Đã lưu thông tin nhà cung cấp!', 'success');
}

function deleteSupplier(id) {
  const s = db.suppliers.find(x => x.id === id);
  db.suppliers = db.suppliers.filter(x => x.id !== id);
  logAudit('Nhà cung cấp', 'Xóa NCC', `Xóa nhà cung cấp ${id} (${s?.name || ''})`);
  saveDB(); renderMain(); showToast(`Đã xóa nhà cung cấp ${id}!`, 'info');
}

// ============================================================================
// MODULE 04: QUẢN LÝ BÁO GIÁ (BOM & TÍNH VẬT TƯ, ĐỐI CHIẾU GIÁ, LỊCH SỬ BÁO GIÁ)
// ============================================================================
let qRows = [];
let editingQuotationNo = null;
let quotationSubTab = 'create'; // 'create' | 'history'
let qHistoryFilters = {
  itemCode: '',
  itemName: '',
  quotationNo: '',
  customerId: '',
  status: 'ALL',
  dateFrom: '',
  dateTo: ''
};

function generateNextQuotationNumber() {
  const year = new Date().getFullYear();
  let maxSeq = db.quotations.length;
  db.quotations.forEach(q => {
    const m = String(q.quotationNo || '').match(/(\d+)$/);
    if (m) maxSeq = Math.max(maxSeq, parseInt(m[1], 10));
  });
  return `BG-${year}-${String(maxSeq + 1).padStart(3, '0')}`;
}

function createEmptyBomRow(idx = 0) {
  const lineSeq = db.quotations.reduce((s, q) => s + q.lines.length, 0) + idx + 1;
  return {
    lineCode: 'ITEM-' + String(lineSeq).padStart(3, '0'),
    itemCode: '',
    itemName: '',
    unit: 'Cái',
    material: '',
    qty: '',
    unitPrice: '',
    length: '',
    width: '',
    height: '',
    unitWeight: '',
    manualWeight: false,
    deliveryDate: '',
    note: ''
  };
}

function calcBomRowWeight(row) {
  if (row.manualWeight && row.unitWeight !== '' && row.unitWeight !== null) {
    return Number(row.unitWeight) || 0;
  }
  const l = Number(row.length) || 0;
  const w = Number(row.width) || 0;
  const h = Number(row.height) || 0;
  const density = MATERIAL_DENSITY[row.material] || 7.85;
  if (l > 0 && w > 0 && h > 0) {
    return Number(((l * w * h * density) / 1000000).toFixed(3));
  }
  return Number(row.unitWeight) || 0;
}

function findReferencePriceForLine(line, excludeQuotationNo = null) {
  const code = (line.itemCode || '').trim().toLowerCase();
  const name = (line.itemName || '').trim().toLowerCase();
  let lastQuotePrice = null;
  let lastQuoteNo = '';
  let lastOrderPrice = null;
  let lastOrderNo = '';

  const allSavedPOs = db.poLines.map(resolvePOLineFull);

  for (let i = 0; i < db.quotations.length; i++) {
    const q = db.quotations[i];
    if (excludeQuotationNo && q.quotationNo === excludeQuotationNo) continue;
    const found = (q.lines || []).find(x =>
      (code && (x.itemCode || '').trim().toLowerCase() === code) ||
      (name && (x.itemName || '').trim().toLowerCase() === name)
    );
    if (found && Number(found.unitPrice) > 0) {
      lastQuotePrice = Number(found.unitPrice);
      lastQuoteNo = q.quotationNo;
      break;
    }
  }

  for (let i = 0; i < allSavedPOs.length; i++) {
    const p = allSavedPOs[i];
    if ((code && p.itemCode.toLowerCase() === code) || (name && p.itemName.toLowerCase() === name)) {
      lastOrderPrice = Number(p.unitPrice);
      lastOrderNo = p.poNo;
      break;
    }
  }

  return { lastQuotePrice, lastQuoteNo, lastOrderPrice, lastOrderNo };
}

function renderQuotations(container) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canAdd = isAdmin || can('quotations', 'add');
  const canEdit = isAdmin || can('quotations', 'edit');
  const canDel = isAdmin || can('quotations', 'del');

  const totalHistoryLines = db.quotations.reduce((sum, q) => sum + (q.lines ? q.lines.length : 0), 0);
  const editingQuote = editingQuotationNo ? db.quotations.find(x => x.quotationNo === editingQuotationNo) : null;

  container.innerHTML = `
    <div class="cts-q-wrap" id="ctsQuotationModule">
      <!-- HEADER -->
      <div class="cts-q-header">
        <div>
          <h2 class="cts-q-title">04. Tạo & Quản lý Báo giá ${editingQuote ? `<span class="text-orange-600">(${editingQuote.quotationNo})</span>` : ''}</h2>
          <p class="cts-q-sub">Tạo báo giá BOM tính khối lượng vật tư, đối chiếu giá lịch sử, tra cứu toàn bộ lịch sử báo giá và chuyển đổi nhanh thành Đơn hàng (PO).</p>
        </div>
        <div class="cts-q-actions">
          <button type="button" class="cts-btn" onclick="resetQuotationForm()">Làm mới</button>
          <button type="button" class="cts-btn" onclick="downloadQuotationTemplate()">📄 Tải file mẫu</button>
          ${canAdd ? `
            <label class="cts-btn" style="margin:0;">
              ⬆️ Import Excel
              <input type="file" id="qExcelInput" accept=".xlsx,.xls,.csv" style="display:none;" onchange="importQuotationExcel(event)">
            </label>
            <button type="button" class="cts-btn cts-btn-primary" onclick="saveQuotation()">💾 ${editingQuote ? 'Cập nhật báo giá' : 'Lưu báo giá'}</button>
          ` : ''}
        </div>
      </div>

      <!-- SUB-TABS: TẠO BÁO GIÁ | LỊCH SỬ BÁO GIÁ -->
      <div class="cts-q-tabs">
        <button type="button" class="cts-q-tab ${quotationSubTab === 'create' ? 'active' : ''}" onclick="switchQuotationSubTab('create')">
          <span>📝 Tạo & Chỉnh sửa Báo giá</span>
          ${editingQuote ? `<span class="px-1.5 py-0.2 rounded-full bg-orange-100 text-orange-700 text-[10px]">Đang sửa ${editingQuote.quotationNo}</span>` : ''}
        </button>
        <button type="button" class="cts-q-tab ${quotationSubTab === 'history' ? 'active' : ''}" onclick="switchQuotationSubTab('history')">
          <span>📚 Lịch sử Báo giá</span>
          <span class="px-2 py-0.5 rounded-full text-[11px] font-bold ${quotationSubTab === 'history' ? 'bg-blue-800 text-white' : 'bg-slate-200 text-slate-700'}">${db.quotations.length} BG / ${totalHistoryLines} dòng</span>
        </button>
      </div>

      <div id="quotationSubTabBody"></div>
    </div>
  `;

  const subBody = document.getElementById('quotationSubTabBody');
  if (quotationSubTab === 'history') {
    renderQuotationHistoryTab(subBody, canEdit, canDel);
  } else {
    renderQuotationCreateTab(subBody, canEdit, canDel, editingQuote);
  }
}

function switchQuotationSubTab(tabName) {
  quotationSubTab = tabName;
  renderMain();
}

function renderQuotationCreateTab(container, canEdit, canDel, editingQuote) {
  const today = new Date();
  const validDefault = new Date(today.getTime() + 15 * 86400000);
  const todayStr = today.toISOString().split('T')[0];
  const validStr = validDefault.toISOString().split('T')[0];

  if (!qRows || qRows.length === 0) {
    qRows = [createEmptyBomRow(0)];
  }

  const initQuoteNo = editingQuote ? editingQuote.quotationNo : generateNextQuotationNumber();
  const initCustId = editingQuote ? editingQuote.customerId : '';
  const initStatus = editingQuote ? editingQuote.status : 'Đã gửi khách';
  const initContact = editingQuote ? (editingQuote.contact || '') : '';
  const initDate = editingQuote ? (editingQuote.date || todayStr) : todayStr;
  const initValid = editingQuote ? (editingQuote.validUntil || validStr) : validStr;
  const initVat = editingQuote && editingQuote.vatRate !== undefined ? editingQuote.vatRate : 10;
  const initNotes = editingQuote ? (editingQuote.notes || editingQuote.project || '') : '';

  container.innerHTML = `
    <!-- CARD 1: THÔNG TIN CHUNG BÁO GIÁ -->
    <div class="cts-card">
      <div class="cts-grid-top">
        <div class="cts-field">
          <label>Số báo giá (hệ thống tự tạo)</label>
          <input type="text" id="qNumber" class="cts-input font-bold text-blue-800" value="${initQuoteNo}" readonly>
        </div>
        <div class="cts-field">
          <label>Khách hàng <span class="req">*</span></label>
          <div class="cts-cust-row">
            <select id="qCustomer" class="cts-select" onchange="onQuotationCustomerChange(this.value)">
              <option value="">— Chọn khách hàng —</option>
              ${db.customers.map(c => `<option value="${c.id}" ${c.id === initCustId ? 'selected' : ''}>${c.id} - ${c.name}</option>`).join('')}
            </select>
            <button type="button" class="cts-btn" onclick="quickAddCustomerFromQuote()" title="Thêm khách hàng mới">+</button>
          </div>
        </div>
        <div class="cts-field">
          <label>Trạng thái báo giá</label>
          <select id="qStatus" class="cts-select">
            <option value="Nháp" ${initStatus === 'Nháp' ? 'selected' : ''}>Nháp</option>
            <option value="Đã gửi khách" ${initStatus === 'Đã gửi khách' ? 'selected' : ''}>Đã gửi khách</option>
            <option value="Đã chốt (Chờ PO)" ${initStatus.includes('chốt') ? 'selected' : ''}>Đã chốt (Chờ PO)</option>
            <option value="Hủy" ${initStatus === 'Hủy' ? 'selected' : ''}>Hủy</option>
          </select>
        </div>
      </div>

      <div class="cts-grid-mid">
        <div class="cts-field">
          <label>Người nhận / PIC khách hàng</label>
          <input type="text" id="qContact" class="cts-input" value="${initContact.replace(/"/g, '&quot;')}" placeholder="Tên / SĐT / Email người nhận...">
        </div>
        <div class="cts-field">
          <label>Ngày báo giá <span class="req">*</span></label>
          <input type="date" id="qDate" class="cts-input" value="${initDate}">
        </div>
        <div class="cts-field">
          <label>Hiệu lực đến ngày <span class="req">*</span></label>
          <input type="date" id="qValidUntil" class="cts-input" value="${initValid}">
        </div>
        <div class="cts-field">
          <label>VAT (%) – tùy chọn</label>
          <input type="number" id="qVatRate" class="cts-input" value="${initVat}" min="0" max="100" oninput="recalcQuotationTotals()">
        </div>
      </div>

      <div class="cts-field">
        <label>Dự án / Ghi chú & Điều khoản báo giá (Thời gian giao hàng, thanh toán, vận chuyển...)</label>
        <input type="text" id="qNotes" class="cts-input" value="${initNotes.replace(/"/g, '&quot;')}" placeholder="VD: Thời gian giao hàng 7-10 ngày sau khi nhận PO. Giao tại kho khách hàng...">
      </div>
    </div>

    <!-- CARD 2: DÒNG HÀNG & TÍNH VẬT TƯ (BOM) -->
    <div class="cts-card">
      <div class="cts-card-head">
        <div>
          <span class="cts-card-title">Dòng hàng & tính vật tư (BOM)</span>
          <span class="cts-card-hint">kích thước mm – để trống kg/cái để hệ thống tự tính theo khối lượng riêng chất liệu</span>
        </div>
        <button type="button" class="cts-btn cts-btn-sm" onclick="addQuotationRow()">+ Thêm dòng</button>
      </div>

      <div class="cts-table-scroll">
        <table class="cts-bom-table">
          <thead>
            <tr>
              <th style="width:36px;">#</th>
              <th style="width:92px;">Mã dòng</th>
              <th style="width:130px;">Mã hàng / Bản vẽ</th>
              <th style="width:200px;">Tên hàng hóa / Dịch vụ</th>
              <th style="width:76px;">ĐVT</th>
              <th style="width:115px;">Chất liệu</th>
              <th style="width:82px;">Số lượng</th>
              <th style="width:108px;">Đơn giá</th>
              <th style="width:110px; text-align:right;">Thành tiền</th>
              <th style="width:68px;">Dài</th>
              <th style="width:68px;">Rộng</th>
              <th style="width:68px;">Cao</th>
              <th style="width:78px;">Kg/cái</th>
              <th style="width:82px; text-align:right;">Tổng kg</th>
              <th style="width:120px;">TG giao dự kiến</th>
              <th style="width:135px;">Ghi chú</th>
              <th style="width:34px;"></th>
            </tr>
          </thead>
          <tbody id="qBomBody"></tbody>
        </table>
      </div>

      <div class="cts-summary-bar">
        <div>Khối lượng vật tư: <strong id="qTotalWeight">0 kg</strong></div>
        <div>Tạm tính: <strong id="qSubTotal">0 ₫</strong></div>
        <div>VAT (<span id="qVatLabel">${initVat}</span>%): <strong id="qVatAmount">0 ₫</strong></div>
        <div class="cts-summary-total">Tổng cộng: <strong id="qGrandTotal">0 ₫</strong></div>
      </div>
    </div>

    <!-- CARD 3: BẢNG SO SÁNH GIÁ -->
    <div class="cts-card">
      <div class="cts-card-head">
        <div>
          <span class="cts-card-title">Bảng so sánh giá</span>
          <span class="cts-card-hint">đối chiếu với giá báo giá và giá đơn hàng (PO) đã lưu gần nhất của cùng mã hàng</span>
        </div>
        <label style="font-size:12px; color:#475569; cursor:pointer; display:flex; align-items:center; gap:6px;">
          <input type="checkbox" id="qHideNewItems" onchange="renderPriceComparison()"> Ẩn dòng mã hàng mới
        </label>
      </div>
      <div id="qPriceCompareBox" style="color:#64748b; font-size:12.5px;">
        Nhập mã hàng để xem so sánh giá.
      </div>
    </div>

    <!-- CARD 4: DANH SÁCH BÁO GIÁ ĐÃ LƯU -->
    <div class="cts-card">
      <div class="cts-card-head">
        <span class="cts-card-title">Danh sách báo giá đã lưu (${db.quotations.length})</span>
        <div class="flex gap-2">
          <button type="button" class="cts-btn cts-btn-sm" onclick="switchQuotationSubTab('history')">🔍 Mở Lịch sử chi tiết & Bộ lọc</button>
          <button type="button" class="cts-btn cts-btn-sm" onclick="exportAllQuotationsExcel()">📥 Xuất Excel DS Báo giá</button>
        </div>
      </div>
      <div class="cts-table-scroll">
        <table class="cts-list-table">
          <thead>
            <tr>
              <th>Số báo giá</th>
              <th>Khách hàng</th>
              <th>Dự án / Ghi chú</th>
              <th>Ngày báo giá</th>
              <th>Hiệu lực đến</th>
              <th class="text-right">Tổng tiền (sau VAT)</th>
              <th>Trạng thái</th>
              <th style="text-align:right;">Thao tác</th>
            </tr>
          </thead>
          <tbody id="qSavedListBody"></tbody>
        </table>
      </div>
    </div>
  `;

  renderBomTable();
  renderSavedQuotationsList(canEdit, canDel);
}

// ============================================================================
// TAB LỊCH SỬ BÁO GIÁ (ĐẦY ĐỦ THÔNG TIN, BỘ LỌC MÃ HÀNG / TÊN HÀNG, SỬA / XÓA)
// ============================================================================
function renderQuotationHistoryTab(container, canEdit, canDel) {
  const flatRecords = [];
  db.quotations.forEach(q => {
    const cust = db.customers.find(c => c.id === q.customerId);
    const vatRate = q.vatRate !== undefined ? Number(q.vatRate) : 10;
    const lines = q.lines && q.lines.length > 0 ? q.lines : [{}];
    const quoteSub = (q.lines || []).reduce((s, l) => s + (Number(l.qty) || 0) * (Number(l.unitPrice) || 0), 0);
    const quoteTotalVat = quoteSub * (1 + vatRate / 100);

    lines.forEach((l, idx) => {
      const qty = Number(l.qty) || 0;
      const unitPrice = Number(l.unitPrice) || 0;
      const amount = qty * unitPrice;
      const uw = calcBomRowWeight(l);
      const totalKg = Number((qty * uw).toFixed(2));
      const ref = findReferencePriceForLine(l, q.quotationNo);

      flatRecords.push({
        uid: `${q.quotationNo}__${idx}`,
        quotationNo: q.quotationNo,
        lineIndex: idx,
        date: q.date || '',
        validUntil: q.validUntil || '',
        status: q.status || 'Đã gửi khách',
        customerId: q.customerId || '',
        customerName: cust ? cust.name : (q.customerId || '-'),
        contact: q.contact || '-',
        project: q.project || '-',
        notes: q.notes || q.project || '-',
        vatRate,
        quoteTotalVat,
        lineCode: l.lineCode || '-',
        itemCode: l.itemCode || '-',
        drawingNo: l.drawingNo || l.itemCode || '-',
        itemName: l.itemName || '-',
        unit: l.unit || 'Cái',
        material: l.material || '-',
        qty,
        unitPrice,
        amount,
        length: l.length || 0,
        width: l.width || 0,
        height: l.height || 0,
        unitWeight: uw,
        totalKg,
        deliveryDate: l.deliveryDate || '-',
        lineNote: l.note || '-',
        lastQuotePrice: ref.lastQuotePrice,
        lastQuoteNo: ref.lastQuoteNo,
        lastOrderPrice: ref.lastOrderPrice,
        lastOrderNo: ref.lastOrderNo
      });
    });
  });

  const fCode = qHistoryFilters.itemCode.trim().toLowerCase();
  const fName = qHistoryFilters.itemName.trim().toLowerCase();
  const fQuoteNo = qHistoryFilters.quotationNo.trim().toLowerCase();
  const fCust = qHistoryFilters.customerId;
  const fStatus = qHistoryFilters.status;
  const fFrom = qHistoryFilters.dateFrom;
  const fTo = qHistoryFilters.dateTo;

  const filtered = flatRecords.filter(r => {
    if (fCode && !r.itemCode.toLowerCase().includes(fCode) && !r.lineCode.toLowerCase().includes(fCode) && !r.drawingNo.toLowerCase().includes(fCode)) return false;
    if (fName && !r.itemName.toLowerCase().includes(fName) && !r.material.toLowerCase().includes(fName) && !r.project.toLowerCase().includes(fName)) return false;
    if (fQuoteNo && !r.quotationNo.toLowerCase().includes(fQuoteNo)) return false;
    if (fCust && r.customerId !== fCust) return false;
    if (fStatus && fStatus !== 'ALL' && r.status !== fStatus) return false;
    if (fFrom && r.date && r.date < fFrom) return false;
    if (fTo && r.date && r.date > fTo) return false;
    return true;
  });

  const hasFilter = !!(fCode || fName || fQuoteNo || fCust || (fStatus && fStatus !== 'ALL') || fFrom || fTo);
  const sumAmount = filtered.reduce((s, r) => s + r.amount, 0);
  const sumKg = filtered.reduce((s, r) => s + r.totalKg, 0);
  const avgPrice = filtered.length > 0 ? filtered.reduce((s, r) => s + r.unitPrice, 0) / filtered.length : 0;
  const qhMeta = getPaginatedData('q_history', filtered);

  container.innerHTML = `
    <!-- BỘ LỌC TÌM KIẾM LỊCH SỬ BÁO GIÁ -->
    <div class="cts-card">
      <div class="cts-card-head">
        <div>
          <span class="cts-card-title">Bộ lọc & Tìm kiếm Lịch sử Báo giá</span>
          <span class="cts-card-hint">tìm nhanh theo mã hàng, tên hàng, số báo giá, khách hàng, trạng thái hoặc khoảng ngày</span>
        </div>
        <div class="flex flex-wrap gap-2">
          ${hasFilter ? `<button type="button" class="cts-btn cts-btn-sm text-rose-700 border-rose-200 bg-rose-50" onclick="resetQuotationHistoryFilters()">✕ Xóa bộ lọc</button>` : ''}
          <button type="button" class="cts-btn cts-btn-sm" onclick="exportQuotationHistoryExcel()">📥 Xuất Excel Lịch sử (${filtered.length} dòng)</button>
        </div>
      </div>

      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
        <div class="cts-field" style="margin:0;">
          <label>Mã hàng / Mã dòng / Bản vẽ</label>
          <input id="qhflt_code" type="text" value="${qHistoryFilters.itemCode.replace(/"/g, '&quot;')}" oninput="updateQuotationHistoryFilter('itemCode', this.value)" placeholder="VD: CTS-001, ITEM-001..." class="cts-input">
        </div>
        <div class="cts-field" style="margin:0;">
          <label>Tên hàng hóa / Chất liệu / Dự án</label>
          <input id="qhflt_name" type="text" value="${qHistoryFilters.itemName.replace(/"/g, '&quot;')}" oninput="updateQuotationHistoryFilter('itemName', this.value)" placeholder="VD: Vỏ tủ, Inox 304, Robot..." class="cts-input">
        </div>
        <div class="cts-field" style="margin:0;">
          <label>Số báo giá</label>
          <input id="qhflt_qno" type="text" value="${qHistoryFilters.quotationNo.replace(/"/g, '&quot;')}" oninput="updateQuotationHistoryFilter('quotationNo', this.value)" placeholder="VD: QT-2026-001, BG-2026..." class="cts-input">
        </div>
        <div class="cts-field" style="margin:0;">
          <label>Khách hàng</label>
          <select onchange="updateQuotationHistoryFilter('customerId', this.value)" class="cts-select">
            <option value="">— Tất cả khách hàng —</option>
            ${db.customers.map(c => `<option value="${c.id}" ${c.id === fCust ? 'selected' : ''}>${c.id} - ${c.name}</option>`).join('')}
          </select>
        </div>
        <div class="cts-field" style="margin:0;">
          <label>Trạng thái báo giá</label>
          <select onchange="updateQuotationHistoryFilter('status', this.value)" class="cts-select">
            <option value="ALL" ${fStatus === 'ALL' ? 'selected' : ''}>Tất cả trạng thái</option>
            <option value="Nháp" ${fStatus === 'Nháp' ? 'selected' : ''}>Nháp</option>
            <option value="Đã gửi khách" ${fStatus === 'Đã gửi khách' ? 'selected' : ''}>Đã gửi khách</option>
            <option value="Đã chốt (Chờ PO)" ${fStatus === 'Đã chốt (Chờ PO)' ? 'selected' : ''}>Đã chốt (Chờ PO)</option>
            <option value="Hủy" ${fStatus === 'Hủy' ? 'selected' : ''}>Hủy</option>
          </select>
        </div>
        <div class="cts-field" style="margin:0;">
          <label>Từ ngày báo giá</label>
          <input type="date" value="${fFrom}" onchange="updateQuotationHistoryFilter('dateFrom', this.value)" class="cts-input">
        </div>
        <div class="cts-field" style="margin:0;">
          <label>Đến ngày báo giá</label>
          <input type="date" value="${fTo}" onchange="updateQuotationHistoryFilter('dateTo', this.value)" class="cts-input">
        </div>
        <div class="flex items-end">
          <div class="w-full p-2 rounded-lg bg-blue-50 border border-blue-200 text-blue-900 font-semibold text-center">
            Kết quả: <b>${filtered.length}</b> dòng / ${flatRecords.length} dòng
          </div>
        </div>
      </div>

      <!-- THỐNG KÊ NHANH ĐỂ SO SÁNH -->
      <div class="cts-summary-bar" style="justify-content:space-between;">
        <div class="text-[11px] text-slate-500">
          ${canEdit && canDel ? '✅ Bạn có quyền <b>Sửa</b> và <b>Xóa</b> dữ liệu lịch sử báo giá.' : canEdit ? '✅ Bạn có quyền <b>Sửa</b> báo giá.' : 'ℹ️ Chế độ xem & so sánh giá.'}
        </div>
        <div class="flex flex-wrap gap-5">
          <div>Đơn giá TB: <strong>${fmtMoney(Math.round(avgPrice))}</strong></div>
          <div>Tổng khối lượng: <strong>${Number(sumKg.toFixed(2))} kg</strong></div>
          <div class="cts-summary-total">Tổng tiền dòng (chưa VAT): <strong>${fmtMoney(sumAmount)}</strong></div>
        </div>
      </div>
    </div>

    <!-- BẢNG LỊCH SỬ BÁO GIÁ ĐẦY ĐỦ THÔNG TIN -->
    <div class="cts-card">
      <div class="cts-card-head">
        <span class="cts-card-title">Chi tiết Toàn bộ Lịch sử Báo giá (${filtered.length} dòng)</span>
      </div>

      <div class="cts-table-scroll">
        <table class="cts-list-table" style="min-width: 1950px;">
          <thead>
            <tr>
              <th>#</th>
              <th>Số báo giá</th>
              <th>Ngày BG</th>
              <th>Hiệu lực đến</th>
              <th>Trạng thái</th>
              <th>Khách hàng</th>
              <th>Người nhận / PIC</th>
              <th>Dự án / Điều khoản BG</th>
              <th>Mã dòng</th>
              <th>Mã hàng / Bản vẽ</th>
              <th>Tên hàng hóa / Dịch vụ</th>
              <th>ĐVT</th>
              <th>Chất liệu</th>
              <th class="text-right">SL</th>
              <th class="text-right">Đơn giá</th>
              <th class="text-right">Thành tiền</th>
              <th>Kích thước (D×R×C mm)</th>
              <th class="text-right">Kg/cái</th>
              <th class="text-right">Tổng kg</th>
              <th>TG giao dự kiến</th>
              <th>Ghi chú dòng</th>
              <th>Giá tham chiếu (BG/PO cũ)</th>
              <th style="text-align:right;">Thao tác</th>
            </tr>
          </thead>
          <tbody>
            ${filtered.length === 0 ? `
              <tr><td colspan="23" style="text-align:center; padding:24px; color:#64748b;">Không có bản ghi lịch sử báo giá nào khớp với bộ lọc hiện tại.</td></tr>
            ` : qhMeta.pagedItems.map((r, i) => {
              const badgeClass = r.status.includes('chốt') ? 'bg-won' : r.status.includes('gửi') ? 'bg-sent' : r.status === 'Hủy' ? 'bg-cancel' : 'bg-draft';
              const refText = r.lastOrderPrice
                ? `PO ${r.lastOrderNo}: ${fmtMoney(r.lastOrderPrice)}`
                : r.lastQuotePrice
                  ? `BG ${r.lastQuoteNo}: ${fmtMoney(r.lastQuotePrice)}`
                  : 'Chưa có lịch sử cũ';

              return `
                <tr>
                  <td style="color:#64748b;">${i + 1}</td>
                  <td><strong class="text-blue-800">${r.quotationNo}</strong></td>
                  <td>${r.date || '-'}</td>
                  <td>${r.validUntil || '-'}</td>
                  <td><span class="cts-badge ${badgeClass}">${r.status}</span></td>
                  <td style="max-width:200px; white-space:normal;" class="font-semibold">${r.customerName}</td>
                  <td>${r.contact}</td>
                  <td style="max-width:200px; white-space:normal;" class="text-slate-600">${r.notes}</td>
                  <td><strong class="text-indigo-700">${r.lineCode}</strong></td>
                  <td><strong>${r.itemCode}</strong> <span class="text-[11px] text-slate-400">(${r.drawingNo})</span></td>
                  <td style="max-width:210px; white-space:normal;" class="font-semibold text-slate-900">${r.itemName}</td>
                  <td>${r.unit}</td>
                  <td>${r.material}</td>
                  <td class="text-right font-semibold">${fmtNum(r.qty)}</td>
                  <td class="text-right font-bold text-slate-900">${fmtMoney(r.unitPrice)}</td>
                  <td class="text-right font-bold text-blue-900">${fmtMoney(r.amount)}</td>
                  <td class="font-mono text-[11px]">${r.length || 0} × ${r.width || 0} × ${r.height || 0}</td>
                  <td class="text-right">${r.unitWeight}</td>
                  <td class="text-right font-semibold">${r.totalKg}</td>
                  <td>${r.deliveryDate}</td>
                  <td style="max-width:170px; white-space:normal;" class="text-slate-600">${r.lineNote}</td>
                  <td class="text-[11px] font-medium text-slate-700">${refText}</td>
                  <td style="text-align:right;" class="space-x-1">
                    ${canEdit ? `<button type="button" class="cts-btn cts-btn-sm" onclick="editQuotation('${r.quotationNo}')">Sửa</button>` : ''}
                    ${isQuoteConverted(r.quotationNo) ? '<span class="text-xs font-semibold text-emerald-700 whitespace-nowrap">Đã chuyển PO</span>' : `<button type="button" class="cts-btn cts-btn-sm cts-btn-so" onclick="convertQuotationToSO('${r.quotationNo}')">Chuyển PO</button>`}
                    ${canDel ? `
                      <button type="button" class="cts-btn cts-btn-sm text-rose-700 border-rose-200 bg-rose-50" onclick="deleteQuotationLineHistory('${r.quotationNo}', ${r.lineIndex}, false)" title="Xóa dòng hàng này">Xóa dòng</button>
                      <button type="button" class="cts-btn cts-btn-sm text-rose-800 border-rose-300 bg-rose-100" onclick="deleteQuotationLineHistory('${r.quotationNo}', ${r.lineIndex}, true)" title="Xóa toàn bộ báo giá ${r.quotationNo}">Xóa BG</button>
                    ` : ''}
                  </td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('q_history', qhMeta)}
    </div>
  `;
}

function updateQuotationHistoryFilter(field, val) {
  qHistoryFilters[field] = val;
  renderMain();
  if (field === 'itemCode') {
    const inp = document.getElementById('qhflt_code');
    if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
  } else if (field === 'itemName') {
    const inp = document.getElementById('qhflt_name');
    if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
  } else if (field === 'quotationNo') {
    const inp = document.getElementById('qhflt_qno');
    if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
  }
}

function resetQuotationHistoryFilters() {
  qHistoryFilters = {
    itemCode: '',
    itemName: '',
    quotationNo: '',
    customerId: '',
    status: 'ALL',
    dateFrom: '',
    dateTo: ''
  };
  renderMain();
}

function deleteQuotationLineHistory(quotationNo, lineIndex, deleteWholeQuote) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  if (!isAdmin && !can('quotations', 'del')) {
    showToast('Bạn không có quyền xóa dữ liệu báo giá!', 'error');
    return;
  }

  const q = db.quotations.find(x => x.quotationNo === quotationNo);
  if (!q) return;

  if (deleteWholeQuote || (q.lines && q.lines.length <= 1)) {
    db.quotations = db.quotations.filter(x => x.quotationNo !== quotationNo);
    if (editingQuotationNo === quotationNo) {
      editingQuotationNo = null;
      qRows = [createEmptyBomRow(0)];
    }
    logAudit('Quản lý báo giá', 'Xóa báo giá (Lịch sử)', `Xóa toàn bộ báo giá ${quotationNo}`);
    saveDB();
    renderMain();
    showToast(`Đã xóa toàn bộ báo giá ${quotationNo}!`, 'info');
  } else {
    const removed = q.lines[lineIndex];
    q.lines.splice(lineIndex, 1);
    if (editingQuotationNo === quotationNo) {
      qRows = JSON.parse(JSON.stringify(q.lines));
    }
    logAudit('Quản lý báo giá', 'Xóa dòng báo giá (Lịch sử)', `Xóa dòng ${removed?.lineCode || ''} (${removed?.itemCode || ''} - ${removed?.itemName || ''}) khỏi báo giá ${quotationNo}`);
    saveDB();
    renderMain();
    showToast(`Đã xóa dòng hàng khỏi báo giá ${quotationNo}!`, 'info');
  }
}

function exportQuotationHistoryExcel() {
  const fCode = qHistoryFilters.itemCode.trim().toLowerCase();
  const fName = qHistoryFilters.itemName.trim().toLowerCase();
  const fQuoteNo = qHistoryFilters.quotationNo.trim().toLowerCase();
  const fCust = qHistoryFilters.customerId;
  const fStatus = qHistoryFilters.status;
  const fFrom = qHistoryFilters.dateFrom;
  const fTo = qHistoryFilters.dateTo;

  const headers = [
    'Số Báo Giá', 'Ngày BG', 'Hiệu Lực Đến', 'Trạng Thái', 'Khách Hàng', 'Người Nhận',
    'Dự Án / Ghi Chú BG', 'Mã Dòng', 'Mã Hàng', 'Bản Vẽ', 'Tên Hàng Hóa', 'ĐVT',
    'Chất Liệu', 'Số Lượng', 'Đơn Giá', 'Thành Tiền', 'Dài (mm)', 'Rộng (mm)',
    'Cao (mm)', 'Kg/Cái', 'Tổng Kg', 'TG Giao Dự Kiến', 'Ghi Chú Dòng'
  ];

  const rows = [];
  db.quotations.forEach(q => {
    const cust = db.customers.find(c => c.id === q.customerId);
    (q.lines || []).forEach(l => {
      const itemCode = l.itemCode || '-';
      const lineCode = l.lineCode || '-';
      const drawingNo = l.drawingNo || l.itemCode || '-';
      const itemName = l.itemName || '-';
      const material = l.material || '-';
      const project = q.project || '-';
      const status = q.status || 'Đã gửi khách';
      const date = q.date || '';

      if (fCode && !itemCode.toLowerCase().includes(fCode) && !lineCode.toLowerCase().includes(fCode) && !drawingNo.toLowerCase().includes(fCode)) return;
      if (fName && !itemName.toLowerCase().includes(fName) && !material.toLowerCase().includes(fName) && !project.toLowerCase().includes(fName)) return;
      if (fQuoteNo && !q.quotationNo.toLowerCase().includes(fQuoteNo)) return;
      if (fCust && q.customerId !== fCust) return;
      if (fStatus && fStatus !== 'ALL' && status !== fStatus) return;
      if (fFrom && date && date < fFrom) return;
      if (fTo && date && date > fTo) return;

      const qty = Number(l.qty) || 0;
      const unitPrice = Number(l.unitPrice) || 0;
      const uw = calcBomRowWeight(l);
      rows.push([
        q.quotationNo, date, q.validUntil || '', status,
        cust ? cust.name : (q.customerId || '-'), q.contact || '-', q.notes || project,
        lineCode, itemCode, drawingNo, itemName, l.unit || 'Cái', material,
        qty, unitPrice, qty * unitPrice, l.length || 0, l.width || 0, l.height || 0,
        uw, Number((qty * uw).toFixed(2)), l.deliveryDate || '-', l.note || '-'
      ]);
    });
  });

  exportExcelXLSX('CTS_Lich_Su_Bao_Gia.xlsx', 'LichSuBaoGia', headers, rows);
}

function onQuotationCustomerChange(custId) {
  const cust = db.customers.find(c => c.id === custId);
  const contactInp = document.getElementById('qContact');
  if (cust && contactInp && !contactInp.value.trim()) {
    contactInp.value = `${cust.contact || ''} - ${cust.phone || ''}`.replace(/^ - | - $/g, '');
  }
}

function quickAddCustomerFromQuote() {
  const name = prompt('Nhập tên khách hàng mới:');
  if (!name || !name.trim()) return;
  const newId = 'KH-' + String(db.customers.length + 1).padStart(3, '0');
  db.customers.unshift({
    id: newId,
    name: name.trim(),
    taxCode: '',
    contact: '',
    phone: '',
    email: '',
    paymentTerm: 'Net 30 ngày',
    address: ''
  });
  logAudit('Khách hàng', 'Thêm nhanh từ Báo giá', `Thêm khách hàng ${newId} - ${name.trim()}`);
  saveDB();

  const sel = document.getElementById('qCustomer');
  if (sel) {
    const opt = document.createElement('option');
    opt.value = newId;
    opt.textContent = `${newId} - ${name.trim()}`;
    sel.appendChild(opt);
    sel.value = newId;
  }
  showToast(`Đã thêm khách hàng ${name.trim()}!`, 'success');
}

function renderBomTable() {
  const tbody = document.getElementById('qBomBody');
  if (!tbody) return;
  tbody.innerHTML = '';

  const matOptions = Object.keys(MATERIAL_DENSITY)
    .map(m => `<option value="${m}">${m}</option>`).join('');

  qRows.forEach((row, idx) => {
    const uWeight = calcBomRowWeight(row);
    const qty = Number(row.qty) || 0;
    const price = Number(row.unitPrice) || 0;
    const amount = qty * price;
    const totalKg = Number((qty * uWeight).toFixed(2));

    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td style="text-align:center; color:#64748b;">${idx + 1}</td>
      <td><input type="text" value="${row.lineCode || ''}" class="font-bold text-indigo-700" oninput="updateBomRow(${idx}, 'lineCode', this.value)"></td>
      <td><input type="text" value="${row.itemCode || ''}" placeholder="CTS-001 / DWG" oninput="updateBomRow(${idx}, 'itemCode', this.value)"></td>
      <td><input type="text" value="${(row.itemName || '').replace(/"/g, '&quot;')}" placeholder="Tên chi tiết..." oninput="updateBomRow(${idx}, 'itemName', this.value)"></td>
      <td>
        <select onchange="updateBomRow(${idx}, 'unit', this.value)">
          ${['Cái', 'Bộ', 'Chiếc', 'Kg', 'Lô', 'Tấm'].map(u => `<option value="${u}" ${row.unit === u ? 'selected' : ''}>${u}</option>`).join('')}
        </select>
      </td>
      <td>
        <input list="ctsMatList" value="${(row.material || '').replace(/"/g, '&quot;')}" placeholder="Chất liệu" oninput="updateBomRow(${idx}, 'material', this.value)">
      </td>
      <td><input type="number" class="cts-num" value="${row.qty}" min="0" oninput="updateBomRow(${idx}, 'qty', this.value)"></td>
      <td><input type="number" class="cts-num" value="${row.unitPrice}" min="0" oninput="updateBomRow(${idx}, 'unitPrice', this.value)"></td>
      <td class="cts-readonly-cell">${amount.toLocaleString('vi-VN')}</td>
      <td><input type="number" class="cts-num" value="${row.length || ''}" min="0" oninput="updateBomRow(${idx}, 'length', this.value)"></td>
      <td><input type="number" class="cts-num" value="${row.width || ''}" min="0" oninput="updateBomRow(${idx}, 'width', this.value)"></td>
      <td><input type="number" class="cts-num" value="${row.height || ''}" min="0" oninput="updateBomRow(${idx}, 'height', this.value)"></td>
      <td><input type="number" class="cts-num" step="0.001" value="${row.manualWeight ? row.unitWeight : (uWeight || '')}" placeholder="Tự tính" oninput="updateBomRow(${idx}, 'unitWeight', this.value)"></td>
      <td class="cts-readonly-cell">${totalKg}</td>
      <td><input type="date" value="${row.deliveryDate || ''}" oninput="updateBomRow(${idx}, 'deliveryDate', this.value)"></td>
      <td><input type="text" value="${(row.note || '').replace(/"/g, '&quot;')}" oninput="updateBomRow(${idx}, 'note', this.value)"></td>
      <td style="text-align:center;">
        <button type="button" onclick="removeQuotationRow(${idx})" style="border:none;background:none;color:#ef4444;cursor:pointer;font-weight:bold;" title="Xóa dòng">✕</button>
      </td>
    `;
    tbody.appendChild(tr);
  });

  if (!document.getElementById('ctsMatList')) {
    const dl = document.createElement('datalist');
    dl.id = 'ctsMatList';
    dl.innerHTML = matOptions;
    document.body.appendChild(dl);
  }

  recalcQuotationTotals();
  renderPriceComparison();
}

function updateBomRow(idx, field, val) {
  if (field === 'unitWeight') {
    qRows[idx].manualWeight = val !== '';
    qRows[idx].unitWeight = val;
  } else {
    qRows[idx][field] = val;
  }

  const tbody = document.getElementById('qBomBody');
  const tr = tbody?.children[idx];
  if (tr) {
    const uWeight = calcBomRowWeight(qRows[idx]);
    const qty = Number(qRows[idx].qty) || 0;
    const price = Number(qRows[idx].unitPrice) || 0;
    tr.children[8].textContent = (qty * price).toLocaleString('vi-VN');
    if (!qRows[idx].manualWeight && field !== 'unitWeight') {
      tr.children[12].querySelector('input').value = uWeight || '';
    }
    tr.children[13].textContent = Number((qty * uWeight).toFixed(2));
  }

  recalcQuotationTotals();
  if (field === 'itemCode' || field === 'itemName' || field === 'unitPrice') {
    renderPriceComparison();
  }
}

function addQuotationRow() {
  qRows.push(createEmptyBomRow(qRows.length));
  renderBomTable();
}

function removeQuotationRow(idx) {
  if (qRows.length === 1) {
    qRows[0] = createEmptyBomRow(0);
  } else {
    qRows.splice(idx, 1);
  }
  renderBomTable();
}

function recalcQuotationTotals() {
  let totalWeight = 0;
  let subTotal = 0;
  qRows.forEach(r => {
    const qty = Number(r.qty) || 0;
    const price = Number(r.unitPrice) || 0;
    const uWeight = calcBomRowWeight(r);
    totalWeight += qty * uWeight;
    subTotal += qty * price;
  });

  const vatInp = document.getElementById('qVatRate');
  const vatRate = vatInp ? (Number(vatInp.value) || 0) : 10;
  const vatAmount = subTotal * (vatRate / 100);
  const grandTotal = subTotal + vatAmount;

  const wEl = document.getElementById('qTotalWeight');
  const sEl = document.getElementById('qSubTotal');
  const vlEl = document.getElementById('qVatLabel');
  const vaEl = document.getElementById('qVatAmount');
  const gEl = document.getElementById('qGrandTotal');

  if (wEl) wEl.textContent = Number(totalWeight.toFixed(2)) + ' kg';
  if (sEl) sEl.textContent = fmtMoney(subTotal);
  if (vlEl) vlEl.textContent = vatRate;
  if (vaEl) vaEl.textContent = fmtMoney(vatAmount);
  if (gEl) gEl.textContent = fmtMoney(grandTotal);
}

function renderPriceComparison() {
  const box = document.getElementById('qPriceCompareBox');
  if (!box) return;
  const hideNew = document.getElementById('qHideNewItems')?.checked;

  const validItems = qRows.filter(r => (r.itemCode && r.itemCode.trim() !== '') || (r.itemName && r.itemName.trim() !== ''));
  if (validItems.length === 0) {
    box.innerHTML = 'Nhập mã hàng hoặc tên hàng để xem so sánh giá.';
    return;
  }

  let html = `<div class="cts-table-scroll"><table class="cts-list-table" style="font-size:12px;">
    <thead>
      <tr>
        <th>Mã hàng / Bản vẽ</th>
        <th>Tên hàng hóa</th>
        <th>Đơn giá đang báo</th>
        <th>Giá báo gần nhất</th>
        <th>Giá đơn hàng (PO) gần nhất</th>
        <th>Chênh lệch</th>
      </tr>
    </thead><tbody>`;

  let shownCount = 0;
  validItems.forEach(item => {
    const { lastQuotePrice, lastQuoteNo, lastOrderPrice, lastOrderNo } = findReferencePriceForLine(item, editingQuotationNo);

    const isNew = lastQuotePrice === null && lastOrderPrice === null;
    if (hideNew && isNew) return;
    shownCount++;

    const curPrice = Number(item.unitPrice) || 0;
    const refPrice = lastOrderPrice || lastQuotePrice;
    let diffHtml = '<span style="color:#64748b;">Mã mới</span>';
    if (refPrice && curPrice > 0) {
      const diff = curPrice - refPrice;
      const pct = ((diff / refPrice) * 100).toFixed(1);
      const color = diff > 0 ? '#15803d' : (diff < 0 ? '#dc2626' : '#475569');
      diffHtml = `<span style="color:${color}; font-weight:600;">${diff >= 0 ? '+' : ''}${diff.toLocaleString('vi-VN')} ₫ (${pct}%)</span>`;
    } else if (refPrice && curPrice === 0) {
      diffHtml = `<span style="color:#0284c7; font-weight:600;">Gợi ý: ${fmtMoney(refPrice)}</span>`;
    }

    html += `<tr>
      <td><strong>${item.itemCode || item.lineCode}</strong></td>
      <td>${item.itemName || '-'}</td>
      <td class="font-bold text-slate-900">${curPrice > 0 ? fmtMoney(curPrice) : '-'}</td>
      <td>${lastQuotePrice ? `${fmtMoney(lastQuotePrice)} <span class="text-[11px] text-slate-400">(${lastQuoteNo})</span>` : '-'}</td>
      <td>${lastOrderPrice ? `${fmtMoney(lastOrderPrice)} <span class="text-[11px] text-blue-700 font-semibold">(${lastOrderNo})</span>` : '-'}</td>
      <td>${diffHtml}</td>
    </tr>`;
  });

  html += '</tbody></table></div>';
  box.innerHTML = shownCount > 0 ? html : 'Không có mã hàng cũ nào để đối chiếu.';
}

function resetQuotationForm() {
  editingQuotationNo = null;
  quotationSubTab = 'create';
  qRows = [createEmptyBomRow(0)];
  renderMain();
  showToast('Đã làm mới biểu mẫu tạo báo giá!', 'info');
}

function saveQuotation() {
  const customerId = document.getElementById('qCustomer').value;
  if (!customerId) {
    showToast('Vui lòng chọn Khách hàng trước khi lưu báo giá!', 'error');
    return;
  }

  const validLines = qRows
    .filter(r => (r.itemCode && r.itemCode.trim()) || (r.itemName && r.itemName.trim()))
    .map((r, idx) => ({
      lineCode: (r.lineCode || `ITEM-${String(idx + 1).padStart(3, '0')}`).trim(),
      itemCode: (r.itemCode || `CTS-${String(idx + 1).padStart(3, '0')}`).trim(),
      itemName: (r.itemName || 'Chi tiết gia công cơ khí').trim(),
      unit: r.unit || 'Cái',
      drawingNo: (r.itemCode || 'DWG-CTS').trim(),
      material: (r.material || 'Thép SS400').trim(),
      qty: Number(r.qty) || 0,
      unitPrice: Number(r.unitPrice) || 0,
      length: Number(r.length) || 0,
      width: Number(r.width) || 0,
      height: Number(r.height) || 0,
      unitWeight: calcBomRowWeight(r),
      manualWeight: !!r.manualWeight,
      deliveryDate: r.deliveryDate || '',
      note: (r.note || '').trim()
    }));

  if (validLines.length === 0) {
    showToast('Vui lòng nhập ít nhất 1 dòng hàng có Mã hàng hoặc Tên hàng!', 'error');
    return;
  }

  const quoteNo = document.getElementById('qNumber').value.trim();
  const vatRate = Number(document.getElementById('qVatRate').value) || 0;
  const notes = document.getElementById('qNotes').value.trim();

  const payload = {
    quotationNo: quoteNo,
    date: document.getElementById('qDate').value,
    validUntil: document.getElementById('qValidUntil').value,
    customerId,
    contact: document.getElementById('qContact').value.trim(),
    project: notes || 'Dự án gia công cơ khí CTS',
    vatRate,
    notes,
    version: editingQuotationNo ? 'Rev B' : 'Rev A',
    status: document.getElementById('qStatus').value,
    lines: validLines
  };

  if (editingQuotationNo) {
    const idx = db.quotations.findIndex(x => x.quotationNo === editingQuotationNo);
    if (idx >= 0) db.quotations[idx] = payload;
    logAudit('Quản lý báo giá', 'Cập nhật báo giá', `Cập nhật ${quoteNo} (${validLines.length} dòng hàng)`);
  } else {
    db.quotations.unshift(payload);
    logAudit('Quản lý báo giá', 'Tạo báo giá mới', `Lưu báo giá ${quoteNo} (${validLines.length} dòng hàng)`);
  }

  editingQuotationNo = null;
  qRows = [createEmptyBomRow(0)];
  saveDB();
  renderMain();
  showToast(`Đã lưu báo giá ${quoteNo} thành công!`, 'success');
}

function renderSavedQuotationsList(canEdit = true, canDel = true) {
  const tbody = document.getElementById('qSavedListBody');
  if (!tbody) return;

  if (db.quotations.length === 0) {
    tbody.innerHTML = '<tr><td colspan="8" style="text-align:center; color:#64748b;">Chưa có báo giá nào được lưu.</td></tr>';
    return;
  }

  const sqMeta = getPaginatedData('q_saved', db.quotations);
  const tableWrap = tbody.closest('.cts-table-wrap') || tbody.closest('div');
  if (tableWrap) {
    let pagEl = document.getElementById('qSavedPaginationBox');
    if (!pagEl) {
      pagEl = document.createElement('div');
      pagEl.id = 'qSavedPaginationBox';
      tableWrap.parentNode.insertBefore(pagEl, tableWrap.nextSibling);
    }
    pagEl.innerHTML = renderPaginationFooter('q_saved', sqMeta);
  }

  tbody.innerHTML = sqMeta.pagedItems.map(q => {
    const cust = db.customers.find(c => c.id === q.customerId);
    const subTotal = (q.lines || []).reduce((s, l) => s + (Number(l.qty) || 0) * (Number(l.unitPrice) || 0), 0);
    const vatRate = q.vatRate !== undefined ? Number(q.vatRate) : 10;
    const grandTotal = subTotal * (1 + vatRate / 100);
    const st = q.status || 'Đã gửi khách';
    const badgeClass = st.includes('chốt') ? 'bg-won' : st.includes('gửi') ? 'bg-sent' : st === 'Hủy' ? 'bg-cancel' : 'bg-draft';

    return `<tr>
      <td><strong class="text-blue-800">${q.quotationNo}</strong><div class="text-[10px] text-slate-400">${(q.lines || []).length} dòng hàng</div></td>
      <td class="font-medium">${cust ? cust.name : q.customerId}</td>
      <td class="max-w-[200px] truncate" title="${q.notes || q.project || ''}">${q.notes || q.project || '-'}</td>
      <td>${q.date || ''}</td>
      <td>${q.validUntil || '-'}</td>
      <td class="text-right"><strong>${fmtMoney(grandTotal)}</strong></td>
      <td><span class="cts-badge ${badgeClass}">${st}</span></td>
      <td style="text-align:right; white-space:nowrap;" class="space-x-1">
        ${canEdit ? `<button type="button" class="cts-btn cts-btn-sm" onclick="editQuotation('${q.quotationNo}')">Sửa</button>` : ''}
        ${isQuoteConverted(q.quotationNo) ? '<span class="text-xs font-semibold text-emerald-700 whitespace-nowrap">Đã chuyển PO</span>' : `<button type="button" class="cts-btn cts-btn-sm cts-btn-so" onclick="convertQuotationToSO('${q.quotationNo}')">Chuyển thành SO/PO →</button>`}
        ${canDel ? `<button type="button" class="cts-btn cts-btn-sm text-rose-700 border-rose-200 bg-rose-50" onclick="deleteQuotationDoc('${q.quotationNo}')">Xóa</button>` : ''}
      </td>
    </tr>`;
  }).join('');
}

function editQuotation(quotationNo) {
  const q = db.quotations.find(x => x.quotationNo === quotationNo);
  if (!q) return;
  editingQuotationNo = q.quotationNo;
  quotationSubTab = 'create';
  qRows = JSON.parse(JSON.stringify(q.lines && q.lines.length ? q.lines : [createEmptyBomRow(0)]));
  renderMain();
  const modEl = document.getElementById('ctsQuotationModule');
  if (modEl) modEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
  showToast(`Đang chỉnh sửa báo giá ${quotationNo}`, 'info');
}

function deleteQuotationDoc(quotationNo) {
  db.quotations = db.quotations.filter(q => q.quotationNo !== quotationNo);
  if (editingQuotationNo === quotationNo) {
    editingQuotationNo = null;
    qRows = [createEmptyBomRow(0)];
  }
  logAudit('Quản lý báo giá', 'Xóa báo giá', `Xóa toàn bộ báo giá ${quotationNo}`);
  saveDB();
  renderMain();
  showToast(`Đã xóa báo giá ${quotationNo}!`, 'info');
}

function isQuoteConverted(quotationNo) { return db.poLines.some(p => p.quotationNo === quotationNo); }

function convertQuotationToSO(quotationNo) {
  if (isQuoteConverted(quotationNo)) { showToast('Báo giá này đã được chuyển thành PO', 'error'); return; }
  const q = db.quotations.find(x => x.quotationNo === quotationNo);
  if (!q) return;

  const nextPo = 'PO-2026-' + String(20 + db.poLines.length).padStart(3, '0');
  const defaultDeliv = (q.lines[0] && q.lines[0].deliveryDate) || '2026-12-25';

  openModal(`Chuyển đổi Báo giá ${q.quotationNo} thành Đơn hàng PO`, `
    <div class="space-y-3 text-xs">
      <div class="p-3 bg-blue-50 border border-blue-200 rounded-lg text-blue-900">
        Hệ thống sẽ chuyển toàn bộ <b>${q.lines.length} dòng hàng</b> từ báo giá <b>${q.quotationNo}</b> sang phân hệ <b>05. Quản lý đơn hàng PO</b>.
      </div>
      <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div><label class="block font-semibold mb-1">Số PO Khách hàng *</label><input id="conv_po_no" value="${nextPo}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800"></div>
        <div><label class="block font-semibold mb-1">Ngày PO</label><input id="conv_po_date" type="date" value="2026-12-08" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Ngày giao hàng dự kiến</label><input id="conv_po_deliv" type="date" value="${defaultDeliv}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      </div>
      <label class="inline-flex items-center gap-2 cursor-pointer font-semibold text-emerald-800">
        <input id="conv_po_confirm" type="checkbox" checked> Xác nhận PO ngay & tự động phát hành Lệnh sản xuất (06. Quản lý sản xuất)
      </label>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="executeConvertQuoteToPO('${quotationNo}')" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Xác nhận tạo Đơn hàng PO</button>
  `);
}

function executeConvertQuoteToPO(quotationNo) {
  if (isQuoteConverted(quotationNo)) { closeModal(); return; }
  const q = db.quotations.find(x => x.quotationNo === quotationNo);
  if (!q) return;
  const poNo = document.getElementById('conv_po_no').value.trim();
  const poDate = document.getElementById('conv_po_date').value;
  const deliveryDate = document.getElementById('conv_po_deliv').value;
  const confirmNow = document.getElementById('conv_po_confirm').checked;

  if (!poNo) {
    showToast('Vui lòng nhập Số PO khách hàng!', 'error');
    return;
  }

  q.status = 'Đã chốt (Chờ PO)';
  q.lines.forEach(l => {
    const newPolId = 'POL-' + Date.now() + '-' + Math.floor(Math.random() * 999);
    db.poLines.unshift({
      id: newPolId,
      quotationNo: q.quotationNo,
      lineCode: l.lineCode,
      poNo,
      isTempPO: !confirmNow,
      poStatus: confirmNow ? 'Đã xác nhận' : 'Chờ xác nhận',
      poDate,
      deliveryDate: l.deliveryDate || deliveryDate
    });
    if (confirmNow) confirmPOToProduction(newPolId);
  });

  logAudit('Quản lý báo giá', 'Chuyển đổi sang PO', `Chuyển báo giá ${quotationNo} thành đơn hàng ${poNo} (${q.lines.length} dòng hàng)`);
  saveDB();
  closeModal();
  selectTab('pos');
  showToast(`Đã chuyển báo giá ${quotationNo} thành đơn hàng ${poNo}!`, 'success');
}

function downloadQuotationTemplate() {
  if (typeof XLSX === 'undefined') {
    showToast('Chưa nạp thư viện Excel (XLSX).', 'error');
    return;
  }
  const headers = [['Mã dòng', 'Mã hàng / Bản vẽ', 'Tên hàng hóa / Dịch vụ', 'ĐVT', 'Chất liệu', 'Số lượng', 'Đơn giá', 'Dài', 'Rộng', 'Cao', 'Kg/cái', 'Ghi chú']];
  const sample = [['ITEM-010', 'CTS-JIG-01', 'Đồ gá kiểm tra nhôm CNC', 'Cái', 'Nhôm A5052', 10, 450000, 200, 150, 20, '', 'Anodize trắng']];
  exportExcelXLSX('Mau_Import_Bao_Gia_CTS.xlsx', 'Mau_Bao_Gia', headers[0], sample);
}

function importQuotationExcel(e) {
  const file = e.target.files[0];
  if (!file || typeof XLSX === 'undefined') return;
  const reader = new FileReader();
  reader.onload = function(evt) {
    try {
      const wb = XLSX.read(evt.target.result, { type: 'array' });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet);
      if (rows.length === 0) {
        showToast('File Excel không có dữ liệu!', 'error');
        return;
      }

      const baseSeq = db.quotations.reduce((s, q) => s + q.lines.length, 0) + 1;
      qRows = rows.map((r, idx) => ({
        lineCode: String(r['Mã dòng'] || r['Line_Code'] || `ITEM-${String(baseSeq + idx).padStart(3, '0')}`),
        itemCode: String(r['Mã hàng / Bản vẽ'] || r['Mã hàng'] || r['Item_Code'] || ''),
        itemName: String(r['Tên hàng hóa / Dịch vụ'] || r['Tên hàng'] || r['Item_Name'] || ''),
        unit: String(r['ĐVT'] || 'Cái'),
        material: String(r['Chất liệu'] || r['Material'] || ''),
        qty: r['Số lượng'] ?? r['Qty'] ?? '',
        unitPrice: r['Đơn giá'] ?? r['Unit_Price'] ?? '',
        length: r['Dài'] ?? '',
        width: r['Rộng'] ?? '',
        height: r['Cao'] ?? '',
        unitWeight: r['Kg/cái'] ?? '',
        manualWeight: r['Kg/cái'] !== undefined && r['Kg/cái'] !== '',
        deliveryDate: '',
        note: String(r['Ghi chú'] || '')
      }));
      quotationSubTab = 'create';
      renderMain();
      showToast(`Đã nạp ${rows.length} dòng hàng từ Excel vào biểu mẫu báo giá!`, 'success');
    } catch (err) {
      showToast('Lỗi đọc file Excel: ' + err.message, 'error');
    }
    e.target.value = '';
  };
  reader.readAsArrayBuffer(file);
}

function exportAllQuotationsExcel() {
  const headers = ['Số Báo Giá', 'Ngày BG', 'Hiệu Lực Đến', 'Khách Hàng', 'Mã Dòng', 'Mã Hàng', 'Tên Hàng Hóa', 'ĐVT', 'Chất Liệu', 'Số Lượng', 'Đơn Giá', 'Thành Tiền', 'Kg/Cái', 'Tổng Kg', 'Trạng Thái'];
  const rows = [];
  db.quotations.forEach(q => {
    const cust = db.customers.find(c => c.id === q.customerId);
    (q.lines || []).forEach(l => {
      const uw = calcBomRowWeight(l);
      rows.push([
        q.quotationNo, q.date, q.validUntil || '', cust ? cust.name : q.customerId,
        l.lineCode, l.itemCode, l.itemName, l.unit || 'Cái', l.material,
        l.qty, l.unitPrice, (Number(l.qty) || 0) * (Number(l.unitPrice) || 0),
        uw, Number(((Number(l.qty) || 0) * uw).toFixed(2)), q.status
      ]);
    });
  });
  exportExcelXLSX('CTS_Danh_Sach_Bao_Gia.xlsx', 'BaoGia', headers, rows);
}

// ============================================================================
// MODULE 05: QUẢN LÝ ĐƠN HÀNG PO
// ============================================================================
function renderPOs(container) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canEdit = isAdmin || can('pos', 'edit');
  const canDel = isAdmin || can('pos', 'del');

  const allResolved = db.poLines.map(resolvePOLineFull);
  const hasFilter = !!(poFilters.poNo.trim() || poFilters.quotationNo.trim() || poFilters.itemCode.trim() || poFilters.itemName.trim());

  const filtered = allResolved.filter(r => {
    const fPo = poFilters.poNo.trim().toLowerCase();
    const fQt = poFilters.quotationNo.trim().toLowerCase();
    const fCode = poFilters.itemCode.trim().toLowerCase();
    const fName = poFilters.itemName.trim().toLowerCase();
    if (fPo && !r.poNo.toLowerCase().includes(fPo)) return false;
    if (fQt && !r.quotationNo.toLowerCase().includes(fQt)) return false;
    if (fCode && !r.itemCode.toLowerCase().includes(fCode)) return false;
    if (fName && !r.itemName.toLowerCase().includes(fName)) return false;
    return true;
  });

  const poMeta = getPaginatedData('pos', filtered);
  const sel = getSelSet('pos');
  const allIds = poMeta.pagedItems.map(r => r.id);

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">05. Quản lý Đơn hàng PO (Liên kết 4 khóa chuẩn)</h1>
        <p class="text-xs text-slate-500">Tự động cập nhật Số Hóa đơn khi xuất HĐ (Mục 10) & hiển thị Nhà cung cấp gia công bên ngoài (Mục 07)</p>
      </div>
      <div class="flex flex-wrap gap-2">
        <button onclick="exportExcelXLSX('CTS_Don_Hang_PO.xlsx','DonHangPO',['Số PO','Ngày PO','Số Báo Giá','Dòng Hàng','Khách Hàng','Dự Án','Mã SP','Tên Hàng','SL','Đơn Giá','Thành Tiền','Ngày Giao','Số Hóa Đơn','NCC Gia Công Ngoài','Trạng Thái','Ghi Chú'],filtered.map(r=>[r.poNo,r.poDate,r.quotationNo,r.lineCode,r.customerName,r.project,r.itemCode,r.itemName,r.qty,r.unitPrice,r.amount,r.deliveryDate,r.invoiceNo,r.isOutsourced ? r.outsourceSuppliers.map(x=>x.supplierName).join('; ') : 'Tự sản xuất',r.poStatus,getPOLNote(r.id)]))" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg">Xuất Excel</button>
        ${canEdit && filtered.length > 0 ? `<button onclick="toggleSelectAll('pos', ${JSON.stringify(filtered.map(r=>r.id)).replace(/"/g,"'")}); openBulkEditPOModal();" class="px-3 py-1.5 bg-indigo-700 text-white text-xs font-semibold rounded-lg hover:bg-indigo-800">⚡ Sửa đồng loạt (${filtered.length} dòng lọc)</button>` : ''}
      </div>
    </div>

    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200 shadow-2xs">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5 items-end text-xs">
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Số PO</label>
          <input id="poflt_po" type="text" value="${poFilters.poNo}" oninput="updatePOFilter('poNo', this.value)" placeholder="VD: PO-2026-015..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Số Báo giá</label>
          <input id="poflt_qt" type="text" value="${poFilters.quotationNo}" oninput="updatePOFilter('quotationNo', this.value)" placeholder="VD: QT-2026-001..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Mã hàng</label>
          <input id="poflt_code" type="text" value="${poFilters.itemCode}" oninput="updatePOFilter('itemCode', this.value)" placeholder="VD: CTS-001..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Tên hàng</label>
          <input id="poflt_name" type="text" value="${poFilters.itemName}" oninput="updatePOFilter('itemName', this.value)" placeholder="VD: Vỏ tủ điều khiển..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div class="flex items-center justify-between lg:justify-end gap-2">
          ${hasFilter ? `
            <span class="text-[11px] font-semibold text-blue-800 bg-blue-50 px-2.5 py-1.5 rounded-lg border border-blue-200">Khớp: ${filtered.length} dòng</span>
            <button onclick="resetPOFilters()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100">Xóa lọc</button>
          ` : `<span class="text-[11px] text-slate-500 py-1.5">Hiển thị: <b>${filtered.length}</b> dòng PO</span>`}
        </div>
      </div>
    </div>

    ${renderBulkToolbar('pos', 'pos', 'openBulkEditPOModal', 'bulkDeletePOs')}

    <div class="bg-white rounded-xl border border-slate-200 overflow-x-auto">
      <table class="w-full table-dense text-left">
        <thead>
          <tr>
            <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('pos', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
            <th>Số PO / Ngày PO</th>
            <th>Báo giá & Dòng hàng</th>
            <th>Khách hàng & Dự án</th>
            <th>Mã SP & Tên hàng hóa</th>
            <th class="text-right">SL</th>
            <th class="text-right">Đơn giá</th>
            <th class="text-right">Thành tiền</th>
            <th>Ngày giao</th>
            <th>Số Hóa đơn</th>
            <th>NCC Gia công ngoài</th>
            <th>Trạng thái PO & Giao hàng</th>
            <th>Ghi chú <span class="font-normal normal-case text-slate-400">(nhập TM = hàng thương mại)</span></th>
            <th class="text-right">Thao tác</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length === 0 ? `
            <tr><td colspan="14" class="text-center py-8 text-xs text-slate-500">Không tìm thấy đơn hàng PO nào khớp với điều kiện lọc hiện tại.</td></tr>
          ` : poMeta.pagedItems.map(r => `
            <tr onclick="openPO360Modal('${r.id}')" class="cursor-pointer ${sel.has(r.id)?'row-selected':''}">
              <td onclick="event.stopPropagation()"><input type="checkbox" ${sel.has(r.id)?'checked':''} onchange="toggleRowSelect('pos','${r.id}',event)"></td>
              <td class="whitespace-nowrap">
                <div class="font-bold text-blue-800">${r.poNo} ${r.isTempPO ? '<span class="px-1.5 py-0.2 bg-amber-100 text-amber-800 rounded text-[10px]">Tạm</span>' : ''}</div>
                <div class="text-[11px] text-slate-500">${r.poDate}</div>
              </td>
              <td class="whitespace-nowrap"><div class="font-semibold">${r.quotationNo}</div><div class="font-bold text-indigo-700">${r.lineCode}</div></td>
              <td class="max-w-[160px]"><div class="font-semibold truncate">${r.customerName}</div><div class="text-[11px] text-slate-500 truncate">${r.project}</div></td>
              <td><b>${r.itemCode}</b><div class="text-[11px] text-slate-600">${r.itemName}</div></td>
              <td class="text-right font-semibold">${fmtNum(r.qty)}</td>
              <td class="text-right">${fmtMoney(r.unitPrice)}</td>
              <td class="text-right font-bold text-slate-900">${fmtMoney(r.amount)}</td>
              <td class="whitespace-nowrap">${r.deliveryDate}</td>
              <td class="whitespace-nowrap">
                ${r.hasInvoice
                  ? `<span class="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800 font-mono font-bold text-[11px]">${r.invoiceNo}</span><div class="text-[10px] text-slate-500 mt-0.5">${r.invoiceDate}</div>`
                  : `<span class="text-[11px] text-slate-400 italic">Chưa xuất HĐ</span>`}
              </td>
              <td class="max-w-[180px]">
                ${r.isOutsourced
                  ? r.outsourceSuppliers.map(os => `
                      <div class="mb-0.5 last:mb-0">
                        <span class="px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[11px] font-semibold inline-block max-w-full truncate" title="${os.supplierName} (${os.opoNo} - ${os.processSpec})">
                          🏭 ${os.supplierName}
                        </span>
                        <div class="text-[10px] text-slate-500 truncate">${os.opoNo} • ${os.status}</div>
                      </div>
                    `).join('')
                  : `<span class="text-[11px] text-slate-400">Nội bộ xưởng CTS</span>`}
              </td>
              <td class="whitespace-nowrap">
                <span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${r.poStatus==='Đã xác nhận'?'bg-emerald-100 text-emerald-800':'bg-amber-100 text-amber-800'}">${r.poStatus}</span>
                <div class="text-[10px] text-slate-500 mt-0.5">${r.deliveryStatus}</div>
              </td>
              <td onclick="event.stopPropagation()" class="min-w-[150px]">
                ${(() => { const nt = getPOLNote(r.id), tm = isTMNote(nt), ti = tm ? (db.tmIncoming || []).find(x => x.poNo === r.poNo && x.lineCode === r.lineCode) : null; return `
                <input type="text" value="${escA(nt)}" ${!canEdit ? 'readonly' : ''} onchange="updatePONote('${r.id}', this.value)" placeholder="Ghi chú / TM..."
                  class="w-full text-xs border ${tm ? 'border-amber-400 bg-amber-50' : 'border-slate-200 bg-slate-50'} hover:border-slate-300 focus:border-blue-600 rounded px-2 py-1 focus:bg-white focus:outline-none">
                ${tm ? `<div class="mt-0.5 text-[10px] font-semibold text-amber-800">🛒 Hàng TM → 08. Kho TM${ti ? ` • Về ${fmtNum(ti.receivedQty)}/${fmtNum(ti.qty)}` : ' • chờ xác nhận PO'}</div>` : ''}`; })()}
              </td>
              <td onclick="event.stopPropagation()" class="text-right space-x-1 whitespace-nowrap">
                ${r.poStatus !== 'Đã xác nhận' && canEdit ? `<button onclick="confirmPOToProduction('${r.id}')" class="px-2 py-1 bg-emerald-700 text-white rounded text-xs font-semibold hover:bg-emerald-800">Xác nhận PO</button>` : ''}
                ${canEdit ? `<button onclick="openEditPOModal('${r.id}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa PO</button>` : ''}
                ${canDel ? `<button onclick="deleteSinglePO('${r.id}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
              </td>
            </tr>
          `).join('')}
        </tbody>
      </table>
      ${renderPaginationFooter('pos', poMeta)}
    </div>
  `;
}

function updatePOFilter(field, val) {
  poFilters[field] = val;
  renderMain();
  const map = { poNo: 'poflt_po', quotationNo: 'poflt_qt', itemCode: 'poflt_code', itemName: 'poflt_name' };
  const inp = document.getElementById(map[field]);
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}

function resetPOFilters() {
  poFilters = { poNo: '', quotationNo: '', itemCode: '', itemName: '' };
  renderMain();
}

// ===== HÀNG THƯƠNG MẠI (TM): PO ghi chú "TM" -> không sản xuất, chuyển 08. Kho hàng thương mại -> chờ hàng về -> 09 =====
function isTMNote(note) { return /^\s*TM(?![A-Za-z0-9])/i.test(note || ''); }
function getPOLNote(polId) { return (db.poLines.find(p => p.id === polId) || {}).note || ''; }
function woHasProgress(wo) {
  return (Number(wo.completedQty) || 0) > 0 || Object.values(wo.stages || {}).some(Boolean) ||
    Object.values(wo.stageQty || {}).some(r => (Number(r.done) || 0) > 0) || !!wo.pushedToDelivery;
}
function ensureTMIncoming(pol) {
  if (!db.tmIncoming) db.tmIncoming = [];
  let t = db.tmIncoming.find(x => x.poNo === pol.poNo && x.lineCode === pol.lineCode);
  const r = resolvePOLineFull(pol);
  if (!t) {
    t = { id: 'TMI-' + Date.now() + '-' + Math.floor(Math.random() * 999), poNo: pol.poNo, lineCode: pol.lineCode, quotationNo: pol.quotationNo,
      itemCode: r.itemCode, itemName: r.itemName, qty: Number(r.qty) || 0, receivedQty: 0, receipts: [], status: 'Chờ hàng về',
      createdAt: new Date().toLocaleDateString('en-CA'), note: pol.note || '' };
    db.tmIncoming.unshift(t);
  } else { t.qty = Number(r.qty) || t.qty; t.note = pol.note || ''; }
  return t;
}
function updatePONote(polId, val) {
  const pol = db.poLines.find(p => p.id === polId); if (!pol) return;
  const wasTM = isTMNote(pol.note), newNote = String(val || '').trim(), nowTM = isTMNote(newNote);
  if (nowTM && !wasTM) {
    const wo = db.productionOrders.find(w => w.poNo === pol.poNo && w.lineCode === pol.lineCode);
    if (wo && woHasProgress(wo)) {
      showToast(`Lệnh SX ${wo.woNo} đã có tiến độ sản xuất nên không chuyển sang hàng TM được. Hãy bỏ tích / xóa LSX trước.`, 'error');
      renderMain(); return;
    }
    if (wo) db.productionOrders = db.productionOrders.filter(w => w !== wo);
    pol.note = newNote;
    if (pol.poStatus === 'Đã xác nhận') ensureTMIncoming(pol);
    logAudit('Quản lý đơn hàng PO', 'Ghi chú TM', `${pol.poNo}/${pol.lineCode}: hàng thương mại → 08. Kho hàng thương mại${wo ? ` (gỡ ${wo.woNo} khỏi 06)` : ''}`);
    saveDB(); renderSidebar(); renderMain();
    showToast(`${pol.poNo} • ${pol.lineCode}: hàng TM, không qua sản xuất. ${pol.poStatus === 'Đã xác nhận' ? 'Đã chuyển sang 08. Kho hàng thương mại (chờ hàng về).' : 'Khi xác nhận PO sẽ chuyển sang 08. Kho hàng thương mại.'}`, 'success');
    return;
  }
  if (!nowTM && wasTM) {
    const t = (db.tmIncoming || []).find(x => x.poNo === pol.poNo && x.lineCode === pol.lineCode);
    if (t && (Number(t.receivedQty) || 0) > 0) {
      showToast(`Dòng này đã xác nhận hàng TM về ${t.receivedQty}, không thể chuyển lại sang sản xuất.`, 'error');
      renderMain(); return;
    }
    if (t) db.tmIncoming = db.tmIncoming.filter(x => x !== t);
    pol.note = newNote;
    logAudit('Quản lý đơn hàng PO', 'Bỏ ghi chú TM', `${pol.poNo}/${pol.lineCode}: chuyển lại sang sản xuất`);
    if (pol.poStatus === 'Đã xác nhận') { confirmPOToProduction(pol.id); return; }
    saveDB(); renderSidebar(); renderMain(); showToast('Đã bỏ TM, dòng hàng sẽ đi sản xuất (06).', 'info');
    return;
  }
  pol.note = newNote;
  if (nowTM) { const t = (db.tmIncoming || []).find(x => x.poNo === pol.poNo && x.lineCode === pol.lineCode); if (t) t.note = newNote; }
  logAudit('Quản lý đơn hàng PO', 'Ghi chú PO', `${pol.poNo}/${pol.lineCode}: "${newNote}"`);
  saveDB(); showToast(`Đã lưu ghi chú cho ${pol.poNo} • ${pol.lineCode}`, 'success');
}
function tmIncomingRows() {
  return (db.tmIncoming || []).filter(t => db.poLines.some(p => p.poNo === t.poNo && p.lineCode === t.lineCode));
}
function tmIncomingHtml() {
  const canEdit = getCurrentUser()?.role === 'Admin' || can('warehouse', 'edit');
  const rows = tmIncomingRows().filter(t => whMatchItem({ matCode: t.itemCode, name: t.itemName, spec: '' }));
  const today = new Date().toLocaleDateString('en-CA');
  return `<div class="mb-4 bg-white rounded-xl border border-amber-200 overflow-x-auto">
    <div class="px-3.5 py-2.5 bg-amber-50 border-b border-amber-200 text-xs font-bold text-amber-900 flex items-center justify-between gap-2">
      <span>🛒 Hàng thương mại đặt bên ngoài — chờ hàng về (từ PO mục 05 có ghi chú "TM")</span>
      <span class="font-semibold">${rows.filter(t => t.receivedQty < t.qty).length} dòng đang chờ</span>
    </div>
    <table class="w-full table-dense text-left text-xs"><thead><tr>
      <th>Số PO / Dòng</th><th>Mã hàng</th><th>Tên hàng</th><th>Ghi chú PO</th><th class="text-right">SL PO</th><th class="text-right">Đã về</th><th class="text-right">Còn chờ</th>
      <th>SL về lần này</th><th>Ngày về</th><th>Trạng thái</th><th></th></tr></thead><tbody>
    ${rows.map(t => {
      const remain = Math.max(0, t.qty - t.receivedQty), full = remain === 0;
      return `<tr>
        <td class="whitespace-nowrap"><b class="text-blue-800">${escA(t.poNo)}</b><div class="text-indigo-700 font-semibold">${escA(t.lineCode)}</div></td>
        <td class="font-semibold">${escA(t.itemCode)}</td><td>${escA(t.itemName)}</td><td class="text-slate-500">${escA(t.note)}</td>
        <td class="text-right">${fmtNum(t.qty)}</td><td class="text-right font-bold text-emerald-700">${fmtNum(t.receivedQty)}</td><td class="text-right font-bold text-amber-700">${fmtNum(remain)}</td>
        <td>${!full && canEdit ? `<input id="tmi_q_${t.id}" type="number" min="1" max="${remain}" value="${remain}" class="w-20 border border-slate-300 rounded px-2 py-1">` : ''}</td>
        <td>${!full && canEdit ? `<input id="tmi_d_${t.id}" type="date" value="${today}" class="border border-slate-300 rounded px-2 py-1">` : ''}</td>
        <td class="whitespace-nowrap"><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${full ? 'bg-emerald-100 text-emerald-800' : t.receivedQty > 0 ? 'bg-blue-100 text-blue-800' : 'bg-amber-100 text-amber-800'}">${t.status}</span>
          ${t.receipts.length ? `<div class="text-[10px] text-slate-500 mt-0.5">${t.receipts.map(x => `${x.date}: +${fmtNum(x.qty)} (${escA(x.user)})`).join('<br>')}</div>` : ''}</td>
        <td>${!full && canEdit ? `<button onclick="confirmTMArrival('${t.id}')" class="px-2 py-1 bg-emerald-700 text-white rounded font-semibold whitespace-nowrap">✔ Xác nhận hàng về</button>` : ''}</td>
      </tr>`;
    }).join('') || '<tr><td colspan="11" class="text-center py-5 text-slate-500">Chưa có dòng PO hàng thương mại nào. Nhập ghi chú "TM" cho dòng PO ở mục 05.</td></tr>'}
    </tbody></table></div>`;
}
function confirmTMArrival(id) {
  const t = (db.tmIncoming || []).find(x => x.id === id); if (!t) return;
  const remain = Math.max(0, t.qty - t.receivedQty);
  const q = Number(document.getElementById('tmi_q_' + id)?.value) || 0;
  const date = document.getElementById('tmi_d_' + id)?.value || new Date().toLocaleDateString('en-CA');
  if (q <= 0 || q > remain) { showToast(`Số lượng về phải từ 1 đến ${remain}!`, 'error'); return; }
  t.receivedQty += q;
  t.receipts.push({ date, qty: q, user: getCurrentUser()?.name || '' });
  t.status = t.receivedQty >= t.qty ? 'Đã về đủ' : 'Về một phần';
  const pd = db.pendingDeliveries.find(x => x.tmIncoming && x.poNo === t.poNo && x.lineCode === t.lineCode);
  if (pd) { pd.readyQty = Number(pd.readyQty || 0) + q; pd.readyDate = date; }
  else db.pendingDeliveries.unshift({ id: 'PD-' + Date.now() + '-' + Math.floor(Math.random() * 99), woNo: 'Hàng TM', poNo: t.poNo, lineCode: t.lineCode,
    quotationNo: t.quotationNo, readyQty: q, readyDate: date, tmCode: 'TMIN-' + t.itemCode, tmName: t.itemName, tmIncoming: true,
    note: `Hàng thương mại đặt ngoài đã về kho TM (${t.poNo})` });
  logAudit('Quản lý kho', 'Xác nhận hàng TM về', `${t.poNo}/${t.lineCode} ${t.itemCode}: về ${q} (${t.receivedQty}/${t.qty}) → chờ giao 09`);
  saveDB(); renderSidebar(); renderMain();
  showToast(`Đã xác nhận hàng về ${q} cho ${t.poNo} • ${t.lineCode} và chuyển sang 09. Quản lý giao hàng!`, 'success');
}

function confirmPOToProduction(polId) {
  const pol = db.poLines.find(p => p.id === polId);
  if (!pol) return;
  pol.poStatus = 'Đã xác nhận';
  pol.isTempPO = false;
  const r = resolvePOLineFull(pol);

  if (isTMNote(pol.note)) {
    ensureTMIncoming(pol);
    logAudit('Quản lý đơn hàng PO', 'Xác nhận PO -> Kho TM', `Xác nhận ${pol.poNo}/${pol.lineCode} (hàng TM) và chuyển sang 08. Kho hàng thương mại chờ hàng về`);
    saveDB(); renderMain(); showToast(`Đã xác nhận PO ${pol.poNo} (hàng TM) → 08. Kho hàng thương mại, chờ hàng về!`, 'success');
    return;
  }

  const existsWO = db.productionOrders.some(w => w.poNo === pol.poNo && w.lineCode === pol.lineCode);
  if (!existsWO) {
    const nextWo = 'LSX-2026-' + String(46 + db.productionOrders.length).padStart(3, '0');
    db.productionOrders.unshift({
      woNo: nextWo, poNo: pol.poNo, lineCode: pol.lineCode, quotationNo: pol.quotationNo,
      targetQty: r.qty, completedQty: 0, ngQty: 0, currentStage: 'Cắt Laser',
      startDate: '2026-12-08', dueDate: pol.deliveryDate, pushedToDelivery: false,
      note: `Tự động tạo từ xác nhận PO ${pol.poNo}`,
      stages: { 'Cắt Laser': false, 'Đột/Dập': false, 'Chấn CNC': false, 'Hàn': false, 'Sơn/Mạ': false, 'QC': false, 'Đóng gói': false }
    });
  }
  logAudit('Quản lý đơn hàng PO', 'Xác nhận PO -> SX', `Xác nhận ${pol.poNo}/${pol.lineCode} và tự động đẩy sang 06. Quản lý sản xuất`);
  saveDB(); renderMain(); showToast(`Đã xác nhận PO ${pol.poNo} và tự động cập nhật sang 06. Quản lý sản xuất!`, 'success');
}

function syncPoNoAcrossSystem(oldPoNo, lineCode, newPoNo) {
  if (!oldPoNo || !newPoNo || oldPoNo === newPoNo) return;
  db.productionOrders.forEach(w => { if (w.poNo === oldPoNo && w.lineCode === lineCode) w.poNo = newPoNo; });
  db.outsourceOrders.forEach(o => { if (o.customerPoNo === oldPoNo && o.lineCode === lineCode) o.customerPoNo = newPoNo; });
  db.deliveries.forEach(d => { if (d.poNo === oldPoNo && d.lineCode === lineCode) d.poNo = newPoNo; });
  db.pendingDeliveries.forEach(pd => { if (pd.poNo === oldPoNo && pd.lineCode === lineCode) pd.poNo = newPoNo; });
  (db.tmIncoming || []).forEach(t => { if (t.poNo === oldPoNo && t.lineCode === lineCode) t.poNo = newPoNo; });
  db.outInvoices.forEach(inv => { if (inv.poNo === oldPoNo && inv.lineCode === lineCode) inv.poNo = newPoNo; });
  const remainingOldLines = db.poLines.some(p => p.poNo === oldPoNo);
  if (!remainingOldLines) {
    (db.purchaseOrders || []).forEach(m => { if (m.linkedPoNo === oldPoNo) m.linkedPoNo = newPoNo; });
    (db.commercialPurchases || []).forEach(c => { if (c.linkedPoNo === oldPoNo) c.linkedPoNo = newPoNo; });
    (db.toolPurchases || []).forEach(t => { if (t.linkedPoNo === oldPoNo) t.linkedPoNo = newPoNo; });
  }
}

function updateQuoteLineFieldsForPO(pol, { itemCode, itemName, qty, unitPrice }) {
  const q = db.quotations.find(x => x.quotationNo === pol.quotationNo);
  const line = q ? q.lines.find(l => l.lineCode === pol.lineCode) : null;
  if (!line) return;
  if (itemCode !== undefined && itemCode !== '') line.itemCode = itemCode;
  if (itemName !== undefined && itemName !== '') line.itemName = itemName;
  if (qty !== undefined && qty !== '' && !isNaN(Number(qty))) {
    const newQty = Number(qty);
    line.qty = newQty;
    db.productionOrders.forEach(w => { if (w.poNo === pol.poNo && w.lineCode === pol.lineCode) w.targetQty = newQty; });
  }
  if (unitPrice !== undefined && unitPrice !== '' && !isNaN(Number(unitPrice))) {
    line.unitPrice = Number(unitPrice);
  }
}

function openEditPOModal(polId) {
  const pol = db.poLines.find(p => p.id === polId);
  if (!pol) return;
  const r = resolvePOLineFull(pol);
  const samePoLines = db.poLines.filter(p => p.poNo === pol.poNo);
  const currentOutsource = (db.outsourceOrders || []).find(o => o.customerPoNo === pol.poNo && o.lineCode === pol.lineCode);

  openModal(`Sửa Đơn hàng PO (${pol.poNo} • Mã dòng ${pol.lineCode})`, `
    <div class="space-y-3 text-xs">
      <div class="p-2.5 bg-blue-50 border border-blue-200 rounded-lg flex flex-wrap items-center justify-between gap-2">
        <div>
          <span class="font-bold text-blue-900">Đang sửa dòng: ${pol.lineCode} (${r.itemCode} - ${r.itemName})</span>
          <div class="text-[11px] text-blue-700">PO <b>${pol.poNo}</b> hiện có tổng cộng <b>${samePoLines.length}</b> dòng hàng.</div>
        </div>
        ${samePoLines.length > 1 ? `
          <button type="button" onclick="openBulkEditByPoNo('${accJs(pol.poNo)}')" class="px-3 py-1.5 bg-indigo-700 text-white rounded-lg font-semibold hover:bg-indigo-800 whitespace-nowrap">
            ⚡ Sửa đồng loạt cả ${samePoLines.length} mã trong ${pol.poNo}
          </button>
        ` : ''}
      </div>

      <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div><label class="block font-semibold mb-1">Số PO *</label><input id="epo_no" value="${accEsc(pol.poNo)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800"></div>
        <div><label class="block font-semibold mb-1">Ngày PO</label><input id="epo_date" type="date" value="${accEsc(pol.poDate)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Ngày giao hàng dự kiến</label><input id="epo_deliv" type="date" value="${accEsc(pol.deliveryDate)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-4 gap-3 p-3 bg-slate-50 border border-slate-200 rounded-xl">
        <div><label class="block font-semibold mb-1">Mã SP / Bản vẽ</label><input id="epo_itemCode" value="${accEsc(r.itemCode)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
        <div class="md:col-span-3"><label class="block font-semibold mb-1">Tên hàng hóa</label><input id="epo_itemName" value="${accEsc(r.itemName)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Số lượng đặt (SL)</label><input id="epo_qty" type="number" min="1" value="${r.qty}" oninput="document.getElementById('epo_amt_preview').innerText = fmtMoney((Number(this.value)||0)*(Number(document.getElementById('epo_price').value)||0))" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800"></div>
        <div><label class="block font-semibold mb-1">Đơn giá (VNĐ)</label><input id="epo_price" type="number" min="0" value="${r.unitPrice}" oninput="document.getElementById('epo_amt_preview').innerText = fmtMoney((Number(document.getElementById('epo_qty').value)||0)*(Number(this.value)||0))" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold"></div>
        <div class="md:col-span-2 flex items-end"><div class="w-full p-2 bg-white border border-slate-200 rounded-lg flex justify-between items-center"><span class="text-slate-500">Thành tiền dòng:</span><b id="epo_amt_preview" class="text-emerald-700 text-sm">${fmtMoney(r.amount)}</b></div></div>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div><label class="block font-semibold mb-1">Trạng thái PO</label>
          <select id="epo_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
            <option value="Chờ xác nhận" ${pol.poStatus==='Chờ xác nhận'?'selected':''}>Chờ xác nhận (PO tạm)</option>
            <option value="Đã xác nhận" ${pol.poStatus==='Đã xác nhận'?'selected':''}>Đã xác nhận (Đẩy sang SX)</option>
          </select>
        </div>
        <div>
          <label class="block font-semibold mb-1">Số Hóa đơn đầu ra (Đồng bộ Kế toán)</label>
          <input id="epo_inv" value="${r.hasInvoice ? accEsc(r.invoiceNo) : ''}" placeholder="VD: 0000418..." class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono font-bold text-emerald-800">
        </div>
        <div>
          <label class="block font-semibold mb-1">NCC Gia công bên ngoài</label>
          <select id="epo_outsource_sup" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
            <option value="">-- Nội bộ xưởng CTS --</option>
            ${db.suppliers.map(s => `<option value="${s.id}" ${currentOutsource && currentOutsource.supplierId === s.id ? 'selected' : ''}>${s.id} - ${accEsc(s.name)}</option>`).join('')}
          </select>
        </div>
      </div>

      ${samePoLines.length > 1 ? `
        <label class="inline-flex items-center gap-2 cursor-pointer font-semibold text-indigo-800 pt-1">
          <input id="epo_apply_all_po" type="checkbox"> Áp dụng Số PO, Ngày PO, Ngày giao, Trạng thái & Số Hóa đơn cho TẤT CẢ ${samePoLines.length} mã trong đơn ${accEsc(pol.poNo)}
        </label>
      ` : ''}
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveEditPO('${polId}')" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu & Đồng bộ Dữ liệu</button>
  `);
}

function saveEditPO(polId) {
  const pol = db.poLines.find(p => p.id === polId);
  if (!pol) return;
  const oldPoNo = pol.poNo;
  const newPoNo = document.getElementById('epo_no').value.trim();
  if (!newPoNo) { showToast('Số PO không được để trống!', 'error'); return; }

  const newPoDate = document.getElementById('epo_date').value;
  const newDeliv = document.getElementById('epo_deliv').value;
  const newStatus = document.getElementById('epo_status').value;
  const newInvNo = document.getElementById('epo_inv').value.trim();
  const outSupId = document.getElementById('epo_outsource_sup').value;
  const applyAllInPo = document.getElementById('epo_apply_all_po')?.checked;

  // Cập nhật thông tin riêng của mã hàng đang sửa
  updateQuoteLineFieldsForPO(pol, {
    itemCode: document.getElementById('epo_itemCode').value.trim(),
    itemName: document.getElementById('epo_itemName').value.trim(),
    qty: document.getElementById('epo_qty').value,
    unitPrice: document.getElementById('epo_price').value
  });

  const targetLines = applyAllInPo ? db.poLines.filter(p => p.poNo === oldPoNo) : [pol];

  targetLines.forEach(itemPol => {
    const prevPo = itemPol.poNo;
    itemPol.poNo = newPoNo;
    if (newPoDate) itemPol.poDate = newPoDate;
    if (newDeliv) itemPol.deliveryDate = newDeliv;
    itemPol.poStatus = newStatus;
    itemPol.isTempPO = newStatus !== 'Đã xác nhận';

    syncPoNoAcrossSystem(prevPo, itemPol.lineCode, newPoNo);
    db.productionOrders.forEach(w => { if (w.poNo === newPoNo && w.lineCode === itemPol.lineCode && newDeliv) w.dueDate = newDeliv; });

    const r = resolvePOLineFull(itemPol);
    if (newInvNo) {
      const existingInv = db.outInvoices.find(i => i.poNo === newPoNo && i.lineCode === itemPol.lineCode);
      const cleanInvNo = newInvNo.split(',')[0].trim();
      if (existingInv) {
        const oldInvNoKey = existingInv.invNo;
        existingInv.invNo = cleanInvNo;
        existingInv.amount = r.amount;
        if (oldInvNoKey !== cleanInvNo && !db.outInvoices.some(x => x.invNo === oldInvNoKey)) {
          (db.payments || []).forEach(p => { if (p.type === 'OUT' && p.invNo === oldInvNoKey) p.invNo = cleanInvNo; });
        }
      } else {
        db.outInvoices.unshift({
          invNo: cleanInvNo,
          invDate: newPoDate || '2026-12-08',
          poNo: newPoNo,
          lineCode: itemPol.lineCode,
          quotationNo: itemPol.quotationNo,
          customerId: r.customerId,
          qtyBilled: r.qty,
          amount: r.amount,
          paidAmount: 0,
          dueDate: '2027-01-08'
        });
      }
    }

    if (itemPol.id === pol.id) {
      const existingOut = db.outsourceOrders.find(o => o.customerPoNo === newPoNo && o.lineCode === itemPol.lineCode);
      if (outSupId) {
        if (existingOut) {
          existingOut.supplierId = outSupId;
          existingOut.qty = r.qty;
          existingOut.itemCode = r.itemCode;
          existingOut.itemName = r.itemName;
        } else {
          db.outsourceOrders.unshift({
            opoNo: 'GC-2026-' + String(13 + db.outsourceOrders.length).padStart(3, '0'),
            supplierId: outSupId,
            orderDate: newPoDate || '2026-12-08',
            customerPoNo: newPoNo,
            lineCode: itemPol.lineCode,
            itemCode: r.itemCode,
            itemName: r.itemName,
            processSpec: 'Đặt gia công ngoài theo PO ' + newPoNo,
            qty: r.qty,
            unit: 'Cái',
            unitPrice: Math.round(r.unitPrice * 0.3),
            expectedDate: itemPol.deliveryDate,
            status: 'Đang gia công'
          });
        }
      } else if (existingOut) {
        db.outsourceOrders = db.outsourceOrders.filter(o => !(o.customerPoNo === newPoNo && o.lineCode === itemPol.lineCode));
      }
    }

    if (itemPol.poStatus === 'Đã xác nhận') confirmPOToProduction(itemPol.id);
  });

  logAudit('Quản lý đơn hàng PO', applyAllInPo ? 'Sửa đồng loạt PO' : 'Sửa mã trong PO', `Cập nhật ${oldPoNo} -> ${newPoNo} (${targetLines.length} dòng)`);
  saveDB(); renderMain(); closeModal();
  showToast(`Đã cập nhật & đồng bộ ${targetLines.length} dòng thuộc ${newPoNo}!`, 'success');
}

function deleteSinglePO(polId) {
  const pol = db.poLines.find(p => p.id === polId);
  db.poLines = db.poLines.filter(p => p.id !== polId);
  logAudit('Quản lý đơn hàng PO', 'Xóa dòng PO', `Xóa dòng PO ${pol?.poNo} / ${pol?.lineCode}`);
  saveDB(); renderMain(); showToast('Đã xóa dòng đơn hàng PO!', 'info');
}

function openBulkEditByPoNo(poNo) {
  const ids = db.poLines.filter(p => p.poNo === poNo).map(p => p.id);
  if (!ids.length) return;
  const sel = getSelSet('pos');
  sel.clear();
  ids.forEach(id => sel.add(id));
  openBulkEditPOModal();
}

function openBulkEditPOModal() {
  const sel = getSelSet('pos');
  const pickedLines = db.poLines.filter(p => sel.has(p.id)).map(resolvePOLineFull);
  if (!pickedLines.length) return;
  const uniquePoNos = [...new Set(pickedLines.map(x => x.poNo))];

  openModal(`Sửa đồng loạt ${pickedLines.length} mã hàng (${uniquePoNos.join(', ')})`, `
    <div class="space-y-3 text-xs">
      <div class="p-2.5 bg-blue-50 border border-blue-200 rounded-lg text-blue-900">
        <b>1. Thông tin chung áp dụng đồng loạt</b> (để trống ô nào sẽ giữ nguyên giá trị cũ của từng mã):
      </div>
      <div class="grid grid-cols-1 md:grid-cols-4 gap-3">
        <div><label class="block font-semibold mb-1">Số PO mới</label><input id="bpo_no" placeholder="Giữ nguyên hoặc nhập mới..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 font-bold text-blue-800"></div>
        <div><label class="block font-semibold mb-1">Ngày PO</label><input id="bpo_date" type="date" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Ngày giao hàng</label><input id="bpo_deliv" type="date" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Trạng thái PO</label>
          <select id="bpo_status" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">
            <option value="">-- Giữ nguyên --</option>
            <option value="Chờ xác nhận">Chờ xác nhận (PO tạm)</option>
            <option value="Đã xác nhận">Đã xác nhận (Đẩy sang SX)</option>
          </select>
        </div>
        <div class="md:col-span-2"><label class="block font-semibold mb-1">Số Hóa đơn đầu ra chung</label><input id="bpo_inv" placeholder="VD: 0000425 (để trống nếu giữ nguyên)..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 font-mono font-bold text-emerald-800"></div>
        <div class="md:col-span-2"><label class="block font-semibold mb-1">NCC Gia công ngoài chung</label>
          <select id="bpo_outsource" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">
            <option value="__KEEP__">-- Giữ nguyên thiết lập hiện tại --</option>
            <option value="">-- Không đặt ngoài (Nội bộ xưởng CTS) --</option>
            ${db.suppliers.map(s => `<option value="${s.id}">${s.id} - ${accEsc(s.name)}</option>`).join('')}
          </select>
        </div>
      </div>

      <div class="p-2.5 bg-slate-100 border border-slate-200 rounded-lg text-slate-800 font-semibold">
        2. Chỉnh sửa chi tiết từng mã đã chọn (Số lượng, Đơn giá, Ngày giao riêng):
      </div>
      <div class="overflow-x-auto max-h-60 border border-slate-200 rounded-lg">
        <table class="w-full table-dense text-left">
          <thead>
            <tr>
              <th>PO hiện tại</th>
              <th>Mã dòng / Mã SP</th>
              <th>Tên hàng hóa</th>
              <th class="text-right">SL</th>
              <th class="text-right">Đơn giá</th>
              <th>Ngày giao riêng</th>
            </tr>
          </thead>
          <tbody>
            ${pickedLines.map(r => `
              <tr>
                <td class="font-bold text-blue-800 whitespace-nowrap">${accEsc(r.poNo)}</td>
                <td class="whitespace-nowrap"><b>${accEsc(r.lineCode)}</b> • ${accEsc(r.itemCode)}</td>
                <td class="max-w-[180px] truncate">${accEsc(r.itemName)}</td>
                <td class="text-right"><input id="bpo_qty_${r.id}" type="number" min="1" value="${r.qty}" class="w-20 border border-slate-300 rounded px-2 py-1 text-right font-bold"></td>
                <td class="text-right"><input id="bpo_price_${r.id}" type="number" min="0" value="${r.unitPrice}" class="w-28 border border-slate-300 rounded px-2 py-1 text-right font-bold"></td>
                <td><input id="bpo_deliv_${r.id}" type="date" value="${accEsc(r.deliveryDate)}" class="border border-slate-300 rounded px-2 py-1"></td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditPO()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu & Đồng bộ đồng loạt</button>
  `);
}

function saveBulkEditPO() {
  const sel = getSelSet('pos');
  const newNo = document.getElementById('bpo_no').value.trim();
  const newDate = document.getElementById('bpo_date').value;
  const newDelivCommon = document.getElementById('bpo_deliv').value;
  const newStatus = document.getElementById('bpo_status').value;
  const newInvNo = document.getElementById('bpo_inv').value.trim();
  const outChoice = document.getElementById('bpo_outsource').value;

  sel.forEach(id => {
    const pol = db.poLines.find(p => p.id === id);
    if (!pol) return;
    const prevPo = pol.poNo;
    const targetPo = newNo || prevPo;

    const rowQty = document.getElementById(`bpo_qty_${id}`)?.value;
    const rowPrice = document.getElementById(`bpo_price_${id}`)?.value;
    const rowDeliv = document.getElementById(`bpo_deliv_${id}`)?.value;

    updateQuoteLineFieldsForPO(pol, { qty: rowQty, unitPrice: rowPrice });

    pol.poNo = targetPo;
    if (newDate) pol.poDate = newDate;
    if (newDelivCommon) pol.deliveryDate = newDelivCommon;
    else if (rowDeliv) pol.deliveryDate = rowDeliv;

    if (newStatus) {
      pol.poStatus = newStatus;
      pol.isTempPO = newStatus !== 'Đã xác nhận';
    }

    syncPoNoAcrossSystem(prevPo, pol.lineCode, targetPo);
    db.productionOrders.forEach(w => { if (w.poNo === targetPo && w.lineCode === pol.lineCode && pol.deliveryDate) w.dueDate = pol.deliveryDate; });

    const r = resolvePOLineFull(pol);
    if (newInvNo) {
      const cleanInvNo = newInvNo.split(',')[0].trim();
      const existingInv = db.outInvoices.find(i => i.poNo === targetPo && i.lineCode === pol.lineCode);
      if (existingInv) {
        existingInv.invNo = cleanInvNo;
        existingInv.amount = r.amount;
      } else {
        db.outInvoices.unshift({
          invNo: cleanInvNo,
          invDate: pol.poDate || '2026-12-08',
          poNo: targetPo,
          lineCode: pol.lineCode,
          quotationNo: pol.quotationNo,
          customerId: r.customerId,
          qtyBilled: r.qty,
          amount: r.amount,
          paidAmount: 0,
          dueDate: '2027-01-08'
        });
      }
    }

    if (outChoice !== '__KEEP__') {
      const existingOut = db.outsourceOrders.find(o => o.customerPoNo === targetPo && o.lineCode === pol.lineCode);
      if (outChoice) {
        if (existingOut) existingOut.supplierId = outChoice;
        else {
          db.outsourceOrders.unshift({
            opoNo: 'GC-2026-' + String(13 + db.outsourceOrders.length).padStart(3, '0'),
            supplierId: outChoice,
            orderDate: pol.poDate || '2026-12-08',
            customerPoNo: targetPo,
            lineCode: pol.lineCode,
            itemCode: r.itemCode,
            itemName: r.itemName,
            processSpec: 'Đặt gia công ngoài theo PO ' + targetPo,
            qty: r.qty,
            unit: 'Cái',
            unitPrice: Math.round(r.unitPrice * 0.3),
            expectedDate: pol.deliveryDate,
            status: 'Đang gia công'
          });
        }
      } else if (existingOut) {
        db.outsourceOrders = db.outsourceOrders.filter(o => !(o.customerPoNo === targetPo && o.lineCode === pol.lineCode));
      }
    }

    if (pol.poStatus === 'Đã xác nhận') confirmPOToProduction(pol.id);
  });

  logAudit('Quản lý đơn hàng PO', 'Sửa đồng loạt', `Sửa đồng loạt & đồng bộ ${sel.size} dòng PO`);
  sel.clear(); saveDB(); closeModal(); renderMain();
  showToast('Đã cập nhật đồng loạt và đồng bộ toàn bộ hệ thống!', 'success');
}

function bulkDeletePOs() {
  const sel = getSelSet('pos');
  db.poLines = db.poLines.filter(p => !sel.has(p.id));
  logAudit('Quản lý đơn hàng PO', 'Xóa hàng loạt', `Xóa ${sel.size} dòng PO`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các dòng PO đã chọn!', 'info');
}

function openNewPOModal() {
  const allQuoteLines = [];
  db.quotations.forEach(q => q.lines.forEach(l => allQuoteLines.push({ q, l })));
  openModal('Tiếp nhận Đơn hàng PO mới (Chọn nhiều dòng hàng từ Báo giá)', `
    <div class="space-y-3 text-xs">
      <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div><label class="block font-semibold mb-1">Số PO (hoặc Số PO tạm) *</label><input id="npo_no" value="PO-2026-021" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800"></div>
        <div><label class="block font-semibold mb-1">Ngày PO</label><input id="npo_date" type="date" value="2026-12-08" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Ngày giao hàng *</label><input id="npo_deliv" type="date" value="2026-12-24" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      </div>
      <div>
        <label class="block font-semibold mb-1">Chọn một hoặc nhiều dòng hàng từ Báo giá gốc *</label>
        <div class="border border-slate-200 rounded-lg p-2 max-h-52 overflow-y-auto space-y-1.5">
          ${allQuoteLines.map(({ q, l }) => `
            <label class="flex items-center gap-2 p-2 hover:bg-blue-50 rounded cursor-pointer border border-slate-100">
              <input type="checkbox" class="npo-line-cb" data-q="${q.quotationNo}" data-l="${l.lineCode}">
              <span><b>${q.quotationNo}</b> • <b class="text-indigo-700">${l.lineCode}</b> — <b>${l.itemCode}</b> (${l.itemName}) | SL: ${fmtNum(l.qty)} | Giá: ${fmtMoney(l.unitPrice)}</span>
            </label>
          `).join('')}
        </div>
      </div>
      <label class="inline-flex items-center gap-2 cursor-pointer font-semibold text-emerald-800">
        <input id="npo_confirm_now" type="checkbox" checked> Xác nhận PO ngay & tự động đẩy sang 06. Quản lý sản xuất
      </label>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveNewMultiLinePO()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Đơn hàng PO</button>
  `);
}

function saveNewMultiLinePO() {
  const poNo = document.getElementById('npo_no').value.trim();
  const poDate = document.getElementById('npo_date').value;
  const deliveryDate = document.getElementById('npo_deliv').value;
  const confirmNow = document.getElementById('npo_confirm_now').checked;
  const checked = Array.from(document.querySelectorAll('.npo-line-cb:checked'));
  if (!poNo || checked.length === 0) { showToast('Vui lòng nhập Số PO và chọn ít nhất 1 dòng báo giá!', 'error'); return; }

  checked.forEach(cb => {
    const newId = 'POL-' + Date.now() + '-' + Math.floor(Math.random() * 999);
    db.poLines.unshift({
      id: newId,
      quotationNo: cb.dataset.q,
      lineCode: cb.dataset.l,
      poNo,
      isTempPO: !confirmNow,
      poStatus: confirmNow ? 'Đã xác nhận' : 'Chờ xác nhận',
      poDate,
      deliveryDate
    });
    if (confirmNow) confirmPOToProduction(newId);
  });

  logAudit('Quản lý đơn hàng PO', 'Thêm PO mới', `Tiếp nhận ${poNo} gồm ${checked.length} dòng hàng`);
  saveDB(); closeModal(); renderMain(); showToast(`Đã lưu đơn hàng ${poNo} (${checked.length} dòng hàng)!`, 'success');
}

function openPO360Modal(polId) {
  const pol = db.poLines.find(p => p.id === polId);
  if (!pol) return;
  const r = resolvePOLineFull(pol);
  const delivs = db.deliveries.filter(d => d.poNo === r.poNo && d.lineCode === r.lineCode);
  const invs = db.outInvoices.filter(i => i.poNo === r.poNo && i.lineCode === r.lineCode);

  openModal(`Hồ sơ Tổng hợp 360° Đơn hàng: ${r.poNo} • ${r.lineCode}`, `
    <div class="space-y-4 text-xs">
      <div class="grid grid-cols-1 md:grid-cols-3 gap-3 p-3.5 bg-slate-50 border border-slate-200 rounded-xl">
        <div><span class="text-slate-500">Số Báo giá / Dòng:</span><div class="font-bold text-blue-800">${r.quotationNo} • ${r.lineCode}</div></div>
        <div><span class="text-slate-500">Số PO / Ngày PO:</span><div class="font-bold text-slate-900">${r.poNo} (${r.poDate})</div></div>
        <div><span class="text-slate-500">Khách hàng / Dự án:</span><div class="font-bold">${r.customerName}</div><div class="text-[11px] text-slate-600">${r.project}</div></div>
        <div><span class="text-slate-500">Sản phẩm & Bản vẽ:</span><div class="font-bold">${r.itemCode} - ${r.itemName}</div><div class="text-[11px] text-slate-600">BV: ${r.drawingNo} | VL: ${r.material}</div></div>
        <div><span class="text-slate-500">Số lượng & Đơn giá:</span><div class="font-bold">${fmtNum(r.qty)} x ${fmtMoney(r.unitPrice)}</div></div>
        <div><span class="text-slate-500">Tổng giá trị dòng PO:</span><div class="font-bold text-emerald-700 text-sm">${fmtMoney(r.amount)}</div></div>
        <div><span class="text-slate-500">Số Hóa đơn đầu ra:</span><div class="font-mono font-bold text-emerald-800">${r.invoiceNo}</div></div>
        <div class="md:col-span-2"><span class="text-slate-500">Nhà cung cấp Gia công ngoài:</span><div class="font-bold text-indigo-800">${r.isOutsourced ? r.outsourceSuppliers.map(o => `${o.supplierName} (${o.opoNo} - ${o.processSpec})`).join('; ') : 'Tự sản xuất tại xưởng CTS'}</div></div>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div class="p-3 border border-slate-200 rounded-xl">
          <div class="font-bold text-slate-800 mb-1">1. Tiến độ Sản xuất</div>
          ${r.wo ? `<div>Lệnh SX: <b class="text-blue-800">${r.wo.woNo}</b></div><div>Công đoạn: <b>${r.wo.currentStage}</b></div><div>Hoàn thành: <b>${fmtNum(r.wo.completedQty)}/${fmtNum(r.wo.targetQty)}</b></div>` : '<div class="text-slate-400">Chưa phát hành LSX</div>'}
        </div>
        <div class="p-3 border border-slate-200 rounded-xl">
          <div class="font-bold text-slate-800 mb-1">2. Lịch sử Giao hàng (${delivs.length} lần)</div>
          ${delivs.length ? delivs.map(d => `<div>• <b>${d.dnNo}</b> (${d.date}): ${fmtNum(d.deliveredQty)} cái</div>`).join('') : '<div class="text-slate-400">Chưa có phiếu giao hàng</div>'}
        </div>
        <div class="p-3 border border-slate-200 rounded-xl">
          <div class="font-bold text-slate-800 mb-1">3. Hóa đơn & Thanh toán (${invs.length} HĐ)</div>
          ${invs.length ? invs.map(i => `<div>• HĐ <b>${i.invNo}</b>: ${fmtMoney(i.amount)} (Đã thu: ${fmtMoney(i.paidAmount)})</div>`).join('') : '<div class="text-slate-400">Chưa xuất hóa đơn</div>'}
        </div>
      </div>
    </div>
  `, `<button onclick="closeModal()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Đóng hồ sơ</button>`);
}

// ============================================================================
// MODULE 06: QUẢN LÝ SẢN XUẤT
// ============================================================================
function getDaysUntilDue(dueDateStr) {
  if (!dueDateStr) return 999;
  const today = new Date('2026-12-08T00:00:00');
  const due = new Date(dueDateStr + 'T00:00:00');
  return Math.ceil((due - today) / (1000 * 60 * 60 * 24));
}

// ===== MODULE 06: SỐ LƯỢNG THEO TỪNG CÔNG ĐOẠN (Hoàn thành / Đạt / NG) =====
const PROD_STAGES = ['Cắt Laser', 'Đột/Dập', 'Chấn CNC', 'Hàn', 'Sơn/Mạ', 'QC', 'Đóng gói'];
// ===== KHÓA LỆNH SX ĐÃ XUẤT HÀNG Ở MỤC 09 =====
function isWOShipped(wo) {
  if (!wo) return false;
  if (getCurrentUser()?.role === 'Admin') return false; // Admin toàn quyền sửa/xóa
  return (db.deliveries || []).some(d => !d.tmCode && d.poNo === wo.poNo && d.lineCode === wo.lineCode);
}
function woLocked(woNo, silent) {
  const wo = db.productionOrders.find(w => w.woNo === woNo);
  if (isWOShipped(wo)) { if (!silent) showToast(`Lệnh ${woNo} đã xuất hàng ở mục 09 — chỉ Admin mới được sửa/xóa.`, 'error'); return true; }
  return false;
}
function ensureStageQty(wo) {
  if (!wo.stages) wo.stages = {};
  if (wo.stageQty) {
    PROD_STAGES.forEach(s => { if (!wo.stageQty[s]) wo.stageQty[s] = { done: 0, ok: 0, ng: 0 }; });
    return wo.stageQty;
  }
  // Khởi tạo từ dữ liệu cũ (chưa có SL theo công đoạn)
  const q = {}; let last = null;
  PROD_STAGES.forEach(s => { if (wo.stages[s]) last = s; });
  PROD_STAGES.forEach(s => {
    if (wo.stages[s] && (Number(wo.completedQty) || 0) > 0) {
      const ok = Number(wo.completedQty) || 0, ng = s === last ? (Number(wo.ngQty) || 0) : 0;
      q[s] = { done: ok + ng, ok, ng };
    } else q[s] = { done: 0, ok: 0, ng: 0 };
  });
  wo.stageQty = q;
  return q;
}
function fillStageIfEmpty(wo, stage) {
  const q = ensureStageQty(wo);
  if ((Number(q[stage].done) || 0) > 0) return;
  let base = Number(wo.targetQty) || 0;
  const idx = PROD_STAGES.indexOf(stage);
  for (let i = idx - 1; i >= 0; i--) { const r = q[PROD_STAGES[i]]; if ((Number(r.done) || 0) > 0) { base = Number(r.ok) || 0; break; } }
  q[stage] = { done: base, ok: base, ng: 0 };
}
function syncWOFromStageQty(wo, autoPush = true) {
  const q = ensureStageQty(wo);
  let ngSum = 0, lastOk = null, lastActive = null;
  PROD_STAGES.forEach(s => {
    const r = q[s], done = Number(r.done) || 0;
    ngSum += Number(r.ng) || 0;
    if (done > 0) {
      lastOk = Number(r.ok) || 0; lastActive = s;
      if (done >= (Number(wo.targetQty) || 0)) wo.stages[s] = true; // đủ số lượng -> tự tích hoàn thành
    }
    if (wo.stages[s]) lastActive = s;
  });
  wo.ngQty = ngSum;
  if (lastOk !== null) wo.completedQty = lastOk;
  wo.currentStage = lastActive || 'Chuẩn bị phôi';
  if (wo.stages['Đóng gói']) {
    if (autoPush) pushWOToDeliveryQueue(wo);
    const pd = (db.pendingDeliveries || []).find(x => !x.tmCode && x.poNo === wo.poNo && x.lineCode === wo.lineCode);
    if (pd && (Number(q['Đóng gói'].ok) || 0) > 0) pd.readyQty = Number(q['Đóng gói'].ok);
  }
}
function fillTickedStages(wo) {
  PROD_STAGES.forEach(s => { if (wo.stages[s]) fillStageIfEmpty(wo, s); });
  syncWOFromStageQty(wo, false);
}
// Ô nhập: thay đổi Đạt/NG -> Hoàn thành = Đạt + NG; thay đổi Hoàn thành -> Đạt = Hoàn thành - NG
function sqCalc(pfx, field) {
  const g = k => document.getElementById(pfx + '_' + k);
  const d = g('done'), o = g('ok'), n = g('ng');
  if (!d || !o || !n) return;
  const nv = Math.max(0, Number(n.value) || 0);
  if (field === 'done') o.value = Math.max(0, (Number(d.value) || 0) - nv);
  else d.value = (Math.max(0, Number(o.value) || 0)) + nv;
  if (typeof sqUpdateSummary === 'function') sqUpdateSummary();
}
function sqUpdateSummary() {
  const el = document.getElementById('sq_summary'); if (!el) return;
  let ng = 0, lastOk = null;
  PROD_STAGES.forEach((s, i) => {
    const d = Number(document.getElementById(`sq${i}_done`)?.value) || 0;
    ng += Number(document.getElementById(`sq${i}_ng`)?.value) || 0;
    if (d > 0) lastOk = Number(document.getElementById(`sq${i}_ok`)?.value) || 0;
  });
  el.innerHTML = `Đạt (công đoạn cuối có SL): <b class="text-emerald-700">${fmtNum(lastOk || 0)}</b> &nbsp;•&nbsp; Tổng NG tất cả công đoạn: <b class="text-rose-700">${fmtNum(ng)}</b>`;
}
function readStageInputs(pfx) {
  const v = k => Math.max(0, Number(document.getElementById(pfx + '_' + k)?.value) || 0);
  return { done: v('done'), ok: v('ok'), ng: v('ng') };
}
function validateStageRow(stage, r, target) {
  if (r.ok + r.ng !== r.done) return `Công đoạn ${stage}: Hoàn thành (${r.done}) phải bằng Đạt (${r.ok}) + NG (${r.ng})`;
  return '';
}
function stageQtyInputsHtml(pfx, r) {
  const cls = 'w-full border border-slate-300 rounded-lg px-2 py-1.5 text-right font-bold';
  return `
    <td><input id="${pfx}_done" type="number" min="0" value="${r.done || 0}" oninput="sqCalc('${pfx}','done')" class="${cls} text-blue-800"></td>
    <td><input id="${pfx}_ok" type="number" min="0" value="${r.ok || 0}" oninput="sqCalc('${pfx}','ok')" class="${cls} text-emerald-700"></td>
    <td><input id="${pfx}_ng" type="number" min="0" value="${r.ng || 0}" oninput="sqCalc('${pfx}','ng')" class="${cls} text-rose-700"></td>`;
}
function openStageQtyModal(woNo, stage) {
  if (woLocked(woNo)) { return; }
  const wo = db.productionOrders.find(w => w.woNo === woNo); if (!wo) return;
  const q = ensureStageQty(wo), r = q[stage], idx = PROD_STAGES.indexOf(stage);
  let prev = null;
  for (let i = idx - 1; i >= 0; i--) { if ((Number(q[PROD_STAGES[i]].done) || 0) > 0) { prev = { s: PROD_STAGES[i], ok: q[PROD_STAGES[i]].ok }; break; } }
  openModal(`Nhập số lượng công đoạn [${stage}] — ${woNo} (${wo.poNo})`, `
    <div class="space-y-3 text-xs">
      <div class="p-2.5 rounded-lg bg-slate-50 border border-slate-200 flex flex-wrap gap-x-4 gap-y-1">
        <span>SL đặt: <b>${fmtNum(wo.targetQty)}</b></span>
        ${prev ? `<span>SL Đạt công đoạn trước (${prev.s}): <b class="text-emerald-700">${fmtNum(prev.ok)}</b></span>` : `<span class="text-slate-500">Công đoạn đầu tiên có số lượng</span>`}
      </div>
      <table class="w-full table-dense"><thead><tr><th class="text-right">SL Hoàn thành</th><th class="text-right">SL Đạt</th><th class="text-right">SL NG</th></tr></thead>
        <tbody><tr>${stageQtyInputsHtml('sqone', r)}</tr></tbody></table>
      <p class="text-[11px] text-slate-500">Hoàn thành = Đạt + NG (tự tính). Khi SL Hoàn thành ≥ SL đặt, công đoạn được tự động tích hoàn thành.</p>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveStageQtyModal('${woNo}', '${stage}')" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu số lượng</button>
  `);
}
function saveStageQtyModal(woNo, stage) {
  if (woLocked(woNo)) { return; }
  const wo = db.productionOrders.find(w => w.woNo === woNo); if (!wo) return;
  const r = readStageInputs('sqone');
  const err = validateStageRow(stage, r, wo.targetQty);
  if (err) { showToast(err, 'error'); return; }
  const q = ensureStageQty(wo); q[stage] = r;
  syncWOFromStageQty(wo);
  const warn = r.done > (Number(wo.targetQty) || 0) ? ` (Lưu ý: vượt SL đặt ${wo.targetQty})` : '';
  logAudit('Quản lý sản xuất', 'Nhập SL công đoạn', `${woNo} - ${stage}: HT ${r.done}, Đạt ${r.ok}, NG ${r.ng}`);
  saveDB(); closeModal(); renderSidebar(); renderMain();
  showToast(`Đã lưu SL công đoạn [${stage}] cho ${woNo}${warn}`, warn ? 'info' : 'success');
}
function stageCellQtyHtml(wo, st, canEdit) {
  const r = ensureStageQty(wo)[st], done = Number(r.done) || 0, t = Number(wo.targetQty) || 0;
  const pct = t > 0 ? Math.min(100, Math.round(done * 100 / t)) : 0;
  const click = canEdit ? `onclick="openStageQtyModal('${wo.woNo}', '${st}')"` : '';
  if (!done) return canEdit ? `<button ${click} class="block mx-auto mt-1 text-[10px] text-blue-700 hover:underline whitespace-nowrap">+ Nhập SL</button>` : '';
  return `
    <button ${click} title="HT: Hoàn thành • Đ: Đạt • NG: Lỗi" class="block mx-auto mt-1 text-[10px] leading-tight whitespace-nowrap ${canEdit ? 'hover:bg-blue-50 rounded px-1' : 'cursor-default'}">
      <div class="text-blue-800 font-bold">HT ${fmtNum(done)}</div>
      <div><span class="text-emerald-700 font-semibold">Đ ${fmtNum(r.ok)}</span> <span class="text-rose-600 font-semibold">NG ${fmtNum(r.ng)}</span></div>
      <div class="h-1 mt-0.5 bg-slate-200 rounded"><div class="h-1 rounded ${pct >= 100 ? 'bg-emerald-600' : 'bg-blue-600'}" style="width:${pct}%"></div></div>
    </button>`;
}

function renderProduction(container) {
  const stageList = ['Cắt Laser', 'Đột/Dập', 'Chấn CNC', 'Hàn', 'Sơn/Mạ', 'QC', 'Đóng gói'];
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canEditProd = isAdmin || can('production', 'edit');
  const canDelProd = isAdmin || can('production', 'del');

  const enrichedWOs = db.productionOrders.map(wo => {
    ensureStageQty(wo);
    const pol = db.poLines.find(p => p.poNo === wo.poNo && p.lineCode === wo.lineCode);
    const info = pol ? resolvePOLineFull(pol) : { itemName: '-', itemCode: '-', project: '-' };
    const daysLeft = getDaysUntilDue(wo.dueDate);
    const isPacked = !!wo.stages['Đóng gói'];
    const isUrgent = !isPacked && daysLeft <= 3;
    return { wo, info, daysLeft, isPacked, isUrgent };
  });

  const hasFilter = !!(prodFilters.poNo.trim() || prodFilters.woNo.trim() || prodFilters.itemCode.trim() || prodFilters.itemName.trim() || prodFilters.urgency !== 'ALL');
  const filteredWOs = enrichedWOs.filter(({ wo, info, isUrgent }) => {
    const fPo = prodFilters.poNo.trim().toLowerCase();
    const fWo = prodFilters.woNo.trim().toLowerCase();
    const fCode = prodFilters.itemCode.trim().toLowerCase();
    const fName = prodFilters.itemName.trim().toLowerCase();
    if (fPo && !wo.poNo.toLowerCase().includes(fPo)) return false;
    if (fWo && !wo.woNo.toLowerCase().includes(fWo)) return false;
    if (fCode && !info.itemCode.toLowerCase().includes(fCode)) return false;
    if (fName && !info.itemName.toLowerCase().includes(fName)) return false;
    if (prodFilters.urgency === 'URGENT' && !isUrgent) return false;
    return true;
  });

  const prodMeta = getPaginatedData('production', filteredWOs);
  const sel = getSelSet('production');
  const allWoIds = prodMeta.pagedItems.map(x => x.wo.woNo);
  const urgentWOs = enrichedWOs.filter(x => x.isUrgent);

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">06. Quản lý Sản xuất & Số lượng theo Công đoạn</h1>
        <p class="text-xs text-slate-500">Hỗ trợ lọc chỉ các đơn hàng liên quan, sửa từng dòng hoặc sửa hàng loạt cả công đoạn và ghi chú tại PO</p>
      </div>
      <div class="flex flex-wrap gap-2">
        <button onclick="prodExport()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📥 Xuất Excel</button>
        ${canEditProd ? `<button onclick="pushAllPOsToDelivery()" class="px-3 py-1.5 bg-emerald-700 text-white text-xs font-semibold rounded-lg hover:bg-emerald-800 shadow-2xs">🚚 Chuyển tất cả PO sang Quản lý giao hàng</button>` : ''}
        ${(isAdmin || can('production', 'add')) ? `<button onclick="openNewWOModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Phát hành Lệnh SX</button>` : ''}
      </div>
    </div>

    ${!hasFilter && urgentWOs.length > 0 ? `
      <div class="mb-4 p-3.5 rounded-xl bg-rose-50 border border-rose-300 shadow-2xs">
        <div class="font-bold text-rose-900 text-xs uppercase flex items-center justify-between gap-1.5 mb-2">
          <span>🚨 CẢNH BÁO TIẾN ĐỘ GẤP: Có ${urgentWOs.length} đơn hàng / PO có thời hạn hoàn thành &le; 3 ngày</span>
          <button onclick="prodFilters.urgency='URGENT'; renderMain();" class="px-2.5 py-1 bg-rose-700 text-white rounded-lg text-[11px] font-semibold hover:bg-rose-800">Chỉ lọc các đơn gấp &le; 3 ngày</button>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-2">
          ${urgentWOs.map(({ wo, info, daysLeft }) => {
            const timeText = daysLeft < 0 ? `Quá hạn ${Math.abs(daysLeft)} ngày` : daysLeft === 0 ? 'Đến hạn HÔM NAY' : `Còn ${daysLeft} ngày`;
            return `
              <div class="p-2.5 bg-white rounded-lg border border-rose-200 flex items-center justify-between gap-2 text-xs">
                <div>
                  <span class="font-bold text-blue-800">${wo.poNo}</span> • <span class="font-bold text-indigo-700">${wo.woNo}</span> — <b>${info.itemCode}</b> (${info.itemName})
                  <div class="text-[11px] text-slate-600 mt-0.5">Công đoạn: <b class="text-amber-700">${wo.currentStage}</b> | Hoàn thành: <b>${fmtNum(wo.completedQty)}/${fmtNum(wo.targetQty)}</b></div>
                </div>
                <span class="px-2 py-1 rounded-lg bg-rose-600 text-white font-bold text-[11px] whitespace-nowrap">${timeText} (${wo.dueDate})</span>
              </div>
            `;
          }).join('')}
        </div>
      </div>
    ` : ''}

    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200 shadow-2xs">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 items-end text-xs">
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Số PO</label>
          <input id="pflt_po" type="text" value="${prodFilters.poNo}" oninput="updateProdFilter('poNo', this.value)" placeholder="VD: PO-2026-015..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Mã LSX</label>
          <input id="pflt_wo" type="text" value="${prodFilters.woNo}" oninput="updateProdFilter('woNo', this.value)" placeholder="VD: LSX-2026-041..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Mã hàng</label>
          <input id="pflt_code" type="text" value="${prodFilters.itemCode}" oninput="updateProdFilter('itemCode', this.value)" placeholder="VD: CTS-001..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc theo Tên hàng</label>
          <input id="pflt_name" type="text" value="${prodFilters.itemName}" oninput="updateProdFilter('itemName', this.value)" placeholder="VD: Vỏ tủ điều khiển..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-600">
        </div>
        <div>
          <label class="block font-semibold text-slate-600 mb-1">Lọc tiến độ hạn</label>
          <select onchange="prodFilters.urgency=this.value; renderMain();" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">
            <option value="ALL" ${prodFilters.urgency==='ALL'?'selected':''}>Tất cả đơn hàng</option>
            <option value="URGENT" ${prodFilters.urgency==='URGENT'?'selected':''}>Chỉ đơn gấp (&le; 3 ngày)</option>
          </select>
        </div>
        <div class="flex items-center justify-between lg:justify-end gap-2">
          ${hasFilter ? `
            <span class="text-[11px] font-semibold text-blue-800 bg-blue-50 px-2.5 py-1.5 rounded-lg border border-blue-200">Khớp: ${filteredWOs.length} lệnh</span>
            <button onclick="resetProdFilters()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100 whitespace-nowrap">Xóa lọc</button>
          ` : `
            <span class="text-[11px] text-slate-500 py-1.5">Toàn bộ: <b>${filteredWOs.length}</b> lệnh SX</span>
          `}
        </div>
      </div>
    </div>

    ${renderBulkToolbar('production', 'production', 'openBulkEditProductionModal', 'bulkDeleteProduction')}

    <div class="bg-white rounded-xl border border-slate-200 overflow-x-auto shadow-2xs">
      <table class="w-full table-dense text-left">
        <thead>
          <tr>
            <th class="w-8"><input type="checkbox" ${sel.size===allWoIds.length && allWoIds.length>0?'checked':''} onchange="toggleSelectAll('production', ${JSON.stringify(allWoIds).replace(/"/g,"'")})"></th>
            <th>Mã LSX / Thời hạn</th>
            <th>Số PO</th>
            <th>Mã dòng / Mã hàng</th>
            <th>Tên hàng hóa (Item Name)</th>
            <th class="text-right">SL Đặt</th>
            <th class="text-right" title="SL Đạt của công đoạn cuối có số lượng / Tổng NG các công đoạn">Đạt / Tổng NG</th>
            ${stageList.map(st => `<th class="text-center">${st}<div class="text-[9px] font-normal normal-case text-slate-400">HT / Đạt / NG</div></th>`).join('')}
            <th class="text-center bg-blue-50 text-blue-900">
              <div class="flex flex-col items-center gap-0.5">
                <span>Tích tất cả</span>
                ${canEditProd && prodMeta.pagedItems.length > 0 ? `
                  <input type="checkbox"
                    title="Tích / Bỏ tích TẤT CẢ công đoạn cho tất cả lệnh SX trên trang này"
                    ${prodMeta.pagedItems.every(({wo}) => stageList.every(s => !!wo.stages[s])) ? 'checked' : ''}
                    onchange="toggleAllStagesForAllVisibleWOs(this.checked)"
                    class="w-4 h-4 accent-emerald-700 cursor-pointer rounded">
                ` : ''}
              </div>
            </th>
            <th>Ghi chú tại PO</th>
            <th>Trạng thái Giao hàng</th>
            ${(canEditProd || canDelProd) ? `<th class="text-right">Thao tác</th>` : ''}
          </tr>
        </thead>
        <tbody>
          ${filteredWOs.length === 0 ? `
            <tr>
              <td colspan="19" class="text-center py-8 text-xs text-slate-500">Không tìm thấy lệnh sản xuất / PO nào khớp với điều kiện lọc hiện tại.</td>
            </tr>
          ` : prodMeta.pagedItems.map(({ wo, info, daysLeft, isPacked, isUrgent }) => {
            const urgencyBadge = isPacked ? '' : isUrgent
              ? `<span class="inline-block mt-0.5 px-1.5 py-0.2 rounded bg-rose-600 text-white text-[10px] font-bold">${daysLeft < 0 ? 'Quá hạn ' + Math.abs(daysLeft) + 'd' : 'Gấp: còn ' + daysLeft + ' ngày'}</span>`
              : `<span class="inline-block mt-0.5 text-[10px] text-slate-400">Còn ${daysLeft} ngày</span>`;
            return `
              <tr class="${sel.has(wo.woNo)?'row-selected': isUrgent ? 'bg-rose-50/40' : ''}">
                <td><input type="checkbox" ${sel.has(wo.woNo)?'checked':''} onchange="toggleRowSelect('production','${wo.woNo}',event)"></td>
                <td class="font-bold text-blue-800 whitespace-nowrap">
                  <div>${wo.woNo}</div>
                  <div class="text-[10px] ${isUrgent ? 'text-rose-700 font-bold' : 'text-slate-400'}">Hạn: ${wo.dueDate}</div>
                  ${urgencyBadge}
                </td>
                <td class="font-bold text-slate-900 whitespace-nowrap">${wo.poNo}</td>
                <td class="whitespace-nowrap"><span class="font-bold text-indigo-700">${wo.lineCode}</span><div class="text-[11px] font-semibold text-slate-700">${info.itemCode}</div></td>
                <td class="font-semibold text-slate-900 min-w-[160px]">${info.itemName}</td>
                <td class="text-right font-semibold">${fmtNum(wo.targetQty)}</td>
                <td class="text-right whitespace-nowrap">
                  <button onclick="openUpdateWOModal('${wo.woNo}')" class="text-xs font-bold text-emerald-700 hover:underline">${fmtNum(wo.completedQty)}</button>
                  <span class="text-rose-600 text-[11px]"> / NG: ${wo.ngQty}</span>
                </td>
                ${stageList.map(st => {
                  const checked = !!wo.stages[st];
                  return `
                    <td class="text-center align-top">
                      <input type="checkbox" ${checked ? 'checked' : ''} ${!canEditProd ? 'disabled' : ''}
                        onchange="toggleProductionStage('${wo.woNo}', '${st}', this.checked)"
                        class="w-4 h-4 accent-blue-800 cursor-pointer rounded">
                      ${stageCellQtyHtml(wo, st, canEditProd)}
                    </td>
                  `;
                }).join('')}
                <td class="text-center bg-blue-50/50">
                  <input type="checkbox"
                    title="Tích / Bỏ tích toàn bộ 7 công đoạn cho lệnh ${wo.woNo}"
                    ${stageList.every(st => !!wo.stages[st]) ? 'checked' : ''}
                    ${!canEditProd ? 'disabled' : ''}
                    onchange="toggleAllProductionStages('${wo.woNo}', this.checked)"
                    class="w-4 h-4 accent-emerald-700 cursor-pointer rounded">
                </td>
                <td class="min-w-[180px]">
                  <input type="text" value="${(wo.note || '').replace(/"/g, '&quot;')}"
                    ${!canEditProd ? 'readonly' : ''}
                    onchange="updateProductionNote('${wo.woNo}', this.value)"
                    placeholder="Nhập ghi chú PO..."
                    class="w-full text-xs border border-slate-200 hover:border-slate-300 focus:border-blue-600 rounded px-2 py-1 bg-slate-50 focus:bg-white focus:outline-none">
                </td>
                <td class="whitespace-nowrap">
                  ${isPacked
                    ? `<span class="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-100 text-emerald-800 border border-emerald-200">Đã chuyển chờ giao</span>`
                    : `<span class="px-2 py-0.5 rounded-full text-[11px] font-medium bg-slate-100 text-slate-600">Đang gia công</span>`}
                </td>
                ${(canEditProd || canDelProd) ? `
                  <td class="text-right space-x-1 whitespace-nowrap">
                    ${canEditProd ? `<button onclick="openUpdateWOModal('${wo.woNo}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                    ${canDelProd ? `<button onclick="deleteSingleWO('${wo.woNo}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                  </td>
                ` : ''}
              </tr>
            `;
          }).join('')}
        </tbody>
      </table>
      ${renderPaginationFooter('production', prodMeta)}
    </div>
  `;
}

function updateProdFilter(field, val) {
  prodFilters[field] = val;
  renderMain();
  const map = { poNo: 'pflt_po', woNo: 'pflt_wo', itemCode: 'pflt_code', itemName: 'pflt_name' };
  const inp = document.getElementById(map[field]);
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}

function resetProdFilters() {
  prodFilters = { poNo: '', woNo: '', itemCode: '', itemName: '', urgency: 'ALL' };
  renderMain();
}

function deleteSingleWO(woNo) {
  if (woLocked(woNo)) { return; }
  db.productionOrders = db.productionOrders.filter(w => w.woNo !== woNo);
  logAudit('Quản lý sản xuất', 'Xóa lệnh SX', `Xóa lệnh sản xuất ${woNo}`);
  saveDB(); renderMain(); showToast(`Đã xóa lệnh sản xuất ${woNo}!`, 'info');
}

function updateProductionNote(woNo, val) {
  if (woLocked(woNo)) { renderMain(); return; }
  const wo = db.productionOrders.find(w => w.woNo === woNo);
  if (!wo) return;
  wo.note = val.trim();
  logAudit('Quản lý sản xuất', 'Ghi chú PO', `Cập nhật ghi chú cho ${woNo} (${wo.poNo}): "${wo.note}"`);
  saveDB();
  showToast(`Đã lưu ghi chú cho ${wo.poNo} (${woNo})!`, 'success');
}

function toggleProductionStage(woNo, stageName, isChecked) {
  if (woLocked(woNo)) { renderMain(); return; }
  const wo = db.productionOrders.find(w => w.woNo === woNo);
  if (!wo) return;
  wo.stages[stageName] = isChecked;
  if (isChecked) { fillStageIfEmpty(wo, stageName); syncWOFromStageQty(wo, false); }

  const stageList = ['Cắt Laser', 'Đột/Dập', 'Chấn CNC', 'Hàn', 'Sơn/Mạ', 'QC', 'Đóng gói'];
  let lastDone = 'Chuẩn bị phôi';
  stageList.forEach(s => { if (wo.stages[s]) lastDone = s; });
  wo.currentStage = lastDone;

  if (isChecked && stageName === 'Đóng gói') {
    fillTickedStages(wo);
    pushWOToDeliveryQueue(wo);
    showToast(`Hoàn thành Đóng gói ${woNo}! Đã tự động chuyển sang 09. Quản lý giao hàng (Chờ lệnh giao hàng).`, 'success');
  } else {
    showToast(`Đã cập nhật công đoạn [${stageName}] cho ${woNo}`, 'info');
  }

  logAudit('Quản lý sản xuất', 'Tích công đoạn', `${woNo}: ${isChecked ? 'Hoàn thành' : 'Bỏ tích'} công đoạn ${stageName}`);
  saveDB(); renderSidebar(); renderMain();
}

function toggleAllProductionStages(woNo, isChecked) {
  if (woLocked(woNo)) { renderMain(); return; }
  const wo = db.productionOrders.find(w => w.woNo === woNo);
  if (!wo) return;
  const stageList = ['Cắt Laser', 'Đột/Dập', 'Chấn CNC', 'Hàn', 'Sơn/Mạ', 'QC', 'Đóng gói'];
  stageList.forEach(s => { wo.stages[s] = isChecked; });
  if (isChecked) {
    wo.currentStage = 'Đóng gói';
    fillTickedStages(wo);
    pushWOToDeliveryQueue(wo);
    showToast(`Đã tích hoàn thành TẤT CẢ công đoạn cho ${woNo} và chuyển sang 09. Quản lý giao hàng!`, 'success');
  } else {
    wo.currentStage = 'Chuẩn bị phôi';
    wo.completedQty = 0;
    wo.pushedToDelivery = false;
    db.pendingDeliveries = db.pendingDeliveries.filter(pd => !(pd.woNo === wo.woNo && pd.poNo === wo.poNo && pd.lineCode === wo.lineCode));
    showToast(`Đã bỏ tích tất cả công đoạn của ${woNo}`, 'info');
  }
  logAudit('Quản lý sản xuất', 'Tích tất cả công đoạn', `${woNo}: ${isChecked ? 'Hoàn thành toàn bộ 7 công đoạn' : 'Bỏ tích toàn bộ công đoạn'}`);
  saveDB(); renderSidebar(); renderMain();
}

function toggleAllStagesForAllVisibleWOs(isChecked) {
  const stageList = ['Cắt Laser', 'Đột/Dập', 'Chấn CNC', 'Hàn', 'Sơn/Mạ', 'QC', 'Đóng gói'];
  const fPo = prodFilters.poNo.trim().toLowerCase();
  const fWo = prodFilters.woNo.trim().toLowerCase();
  const fCode = prodFilters.itemCode.trim().toLowerCase();
  const fName = prodFilters.itemName.trim().toLowerCase();

  let count = 0;
  db.productionOrders.forEach(wo => {
    if (isWOShipped(wo)) return;
    const pol = db.poLines.find(p => p.poNo === wo.poNo && p.lineCode === wo.lineCode);
    const info = pol ? resolvePOLineFull(pol) : { itemName: '-', itemCode: '-' };
    const daysLeft = getDaysUntilDue(wo.dueDate);
    const isUrgent = !wo.stages['Đóng gói'] && daysLeft <= 3;
    if (fPo && !wo.poNo.toLowerCase().includes(fPo)) return;
    if (fWo && !wo.woNo.toLowerCase().includes(fWo)) return;
    if (fCode && !info.itemCode.toLowerCase().includes(fCode)) return;
    if (fName && !info.itemName.toLowerCase().includes(fName)) return;
    if (prodFilters.urgency === 'URGENT' && !isUrgent) return;

    stageList.forEach(s => { wo.stages[s] = isChecked; });
    if (isChecked) {
      wo.currentStage = 'Đóng gói';
      fillTickedStages(wo);
      pushWOToDeliveryQueue(wo);
    } else {
      wo.currentStage = 'Chuẩn bị phôi';
      wo.completedQty = 0;
      wo.pushedToDelivery = false;
      db.pendingDeliveries = db.pendingDeliveries.filter(pd => !(pd.woNo === wo.woNo && pd.poNo === wo.poNo && pd.lineCode === wo.lineCode));
    }
    count++;
  });

  logAudit('Quản lý sản xuất', 'Tích tất cả công đoạn hàng loạt', `${isChecked ? 'Hoàn thành' : 'Bỏ tích'} tất cả công đoạn cho ${count} lệnh SX`);
  saveDB(); renderSidebar(); renderMain();
  showToast(isChecked ? `Đã tích hoàn thành tất cả công đoạn cho ${count} lệnh SX!` : `Đã bỏ tích công đoạn cho ${count} lệnh SX!`, isChecked ? 'success' : 'info');
}

function pushWOToDeliveryQueue(wo) {
  const exists = db.pendingDeliveries.some(pd => !pd.tmCode && pd.poNo === wo.poNo && pd.lineCode === wo.lineCode);
  if (!exists) {
    db.pendingDeliveries.unshift({
      id: 'PD-' + Date.now() + '-' + Math.floor(Math.random()*99),
      woNo: wo.woNo,
      poNo: wo.poNo,
      lineCode: wo.lineCode,
      quotationNo: wo.quotationNo,
      readyQty: wo.completedQty || wo.targetQty,
      readyDate: '2026-12-08',
      note: `Tự động chuyển từ Lệnh SX ${wo.woNo} (Đã xong Đóng gói)`
    });
  }
  wo.pushedToDelivery = true;
}

function pushAllPOsToDelivery() {
  let count = 0;
  db.productionOrders.forEach(wo => {
    wo.stages['Đóng gói'] = true;
    wo.currentStage = 'Đóng gói';
    fillTickedStages(wo);
    const exists = db.pendingDeliveries.some(pd => !pd.tmCode && pd.poNo === wo.poNo && pd.lineCode === wo.lineCode);
    if (!exists) {
      pushWOToDeliveryQueue(wo);
      count++;
    }
  });
  logAudit('Quản lý sản xuất', 'Chuyển giao hàng hàng loạt', `Chuyển tất cả ${count} PO từ Sản xuất sang Quản lý giao hàng`);
  saveDB(); renderSidebar(); renderMain();
  showToast(`Đã chuyển tất cả ${count} PO sang phân hệ 09. Quản lý giao hàng!`, 'success');
}

function openBulkEditProductionModal() {
  const sel = getSelSet('production');
  const stageList = ['Cắt Laser', 'Đột/Dập', 'Chấn CNC', 'Hàn', 'Sơn/Mạ', 'QC', 'Đóng gói'];
  openModal(`Sửa hàng loạt Công đoạn & Ghi chú cho ${sel.size} Lệnh SX / PO`, `
    <div class="space-y-3 text-xs">
      <div>
        <label class="block font-semibold mb-1">1. Cập nhật tiến độ hoàn thành đến công đoạn:</label>
        <select id="bwo_stage" class="w-full border border-slate-300 rounded-lg px-3 py-2">
          <option value="">-- Giữ nguyên công đoạn hiện tại --</option>
          ${stageList.map(s => `<option value="${s}">${s}</option>`).join('')}
        </select>
      </div>
      <div>
        <label class="block font-semibold mb-1">2. Cập nhật Ghi chú tại PO hàng loạt:</label>
        <input id="bwo_note" placeholder="Nhập nội dung ghi chú mới cho các PO đã chọn (để trống nếu giữ nguyên)..." class="w-full border border-slate-300 rounded-lg px-3 py-2">
        <label class="inline-flex items-center gap-1.5 mt-1.5 text-[11px] text-slate-600 cursor-pointer">
          <input id="bwo_note_append" type="checkbox"> Nối tiếp vào ghi chú cũ thay vì ghi đè
        </label>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditProduction()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng cho ${sel.size} dòng</button>
  `);
}

function saveBulkEditProduction() {
  const sel = getSelSet('production');
  const targetStage = document.getElementById('bwo_stage').value;
  const noteText = document.getElementById('bwo_note').value.trim();
  const appendMode = document.getElementById('bwo_note_append').checked;
  const stageList = ['Cắt Laser', 'Đột/Dập', 'Chấn CNC', 'Hàn', 'Sơn/Mạ', 'QC', 'Đóng gói'];
  const idxTarget = targetStage ? stageList.indexOf(targetStage) : -1;

  let skippedShip = 0;
  sel.forEach(woNo => {
    const wo = db.productionOrders.find(w => w.woNo === woNo);
    if (wo && isWOShipped(wo)) { skippedShip++; return; }
    if (wo) {
      if (targetStage && idxTarget >= 0) {
        stageList.forEach((s, idx) => { if (idx <= idxTarget) wo.stages[s] = true; });
        wo.currentStage = targetStage;
        if (targetStage === 'Đóng gói') {
          fillTickedStages(wo);
          pushWOToDeliveryQueue(wo);
        }
      }
      if (noteText) {
        wo.note = (appendMode && wo.note) ? `${wo.note} | ${noteText}` : noteText;
      }
    }
  });
  logAudit('Quản lý sản xuất', 'Sửa hàng loạt', `Cập nhật hàng loạt ${sel.size} lệnh SX${targetStage ? ' ['+targetStage+']' : ''}${noteText ? ' & Ghi chú PO' : ''}`);
  sel.clear(); saveDB(); closeModal(); renderSidebar(); renderMain(); showToast('Đã cập nhật hàng loạt tiến độ & ghi chú sản xuất!', 'success');
}

function bulkDeleteProduction() {
  const sel = getSelSet('production');
  const lockedN = db.productionOrders.filter(w => sel.has(w.woNo) && isWOShipped(w)).length;
  if (lockedN) showToast(`Bỏ qua ${lockedN} lệnh đã xuất hàng (mục 09).`, 'error');
  db.productionOrders = db.productionOrders.filter(w => !sel.has(w.woNo) || isWOShipped(w));
  logAudit('Quản lý sản xuất', 'Xóa hàng loạt', `Xóa ${sel.size} lệnh sản xuất`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các lệnh sản xuất được chọn!', 'info');
}

function openNewWOModal() {
  const nextWo = 'LSX-2026-' + String(46 + db.productionOrders.length).padStart(3, '0');
  openModal('Phát hành Lệnh sản xuất mới', `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Số Lệnh sản xuất</label><input id="wo_no" value="${nextWo}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800"></div>
      <div><label class="block font-semibold mb-1">Chọn PO & Dòng hàng cần sản xuất *</label>
        <select id="wo_pol" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          ${db.poLines.map(resolvePOLineFull).map(r => `<option value="${r.id}">${r.poNo} • ${r.lineCode} — ${r.itemName} (SL: ${r.qty})</option>`).join('')}
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Hạn hoàn thành xưởng</label><input id="wo_due" type="date" value="2026-12-20" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveNewWO()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Phát hành LSX</button>
  `);
}

function saveNewWO() {
  const woNo = document.getElementById('wo_no').value.trim();
  const r = resolvePOLineFull(db.poLines.find(p => p.id === document.getElementById('wo_pol').value));
  db.productionOrders.unshift({
    woNo, poNo: r.poNo, lineCode: r.lineCode, quotationNo: r.quotationNo,
    targetQty: r.qty, completedQty: 0, ngQty: 0, currentStage: 'Cắt Laser',
    startDate: '2026-12-08', dueDate: document.getElementById('wo_due').value, pushedToDelivery: false,
    stages: { 'Cắt Laser': false, 'Đột/Dập': false, 'Chấn CNC': false, 'Hàn': false, 'Sơn/Mạ': false, 'QC': false, 'Đóng gói': false },
    stageQty: Object.fromEntries(PROD_STAGES.map(s => [s, { done: 0, ok: 0, ng: 0 }]))
  });
  logAudit('Quản lý sản xuất', 'Thêm mới', `Phát hành ${woNo} cho ${r.poNo} / ${r.lineCode}`);
  saveDB(); closeModal(); renderMain(); showToast(`Đã phát hành lệnh sản xuất ${woNo}!`, 'success');
}

function openUpdateWOModal(woNo) {
  if (woLocked(woNo)) { return; }
  const wo = db.productionOrders.find(w => w.woNo === woNo);
  openModal(`Sửa Lệnh Sản Xuất & Ghi chú PO: ${woNo} (${wo.poNo})`, `
    <div class="space-y-3 text-xs">
      <div class="grid grid-cols-2 gap-3">
        <div><label class="block font-semibold mb-1">SL đặt (mục tiêu)</label><div class="px-3 py-1.5 rounded-lg bg-slate-50 border border-slate-200 font-bold">${fmtNum(wo.targetQty)}</div></div>
        <div><label class="block font-semibold mb-1">Hạn hoàn thành</label><input id="uwo_due" type="date" value="${wo.dueDate}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      </div>
      <div>
        <label class="block font-semibold mb-1">Số lượng theo từng công đoạn</label>
        <div class="overflow-x-auto border border-slate-200 rounded-lg">
          <table class="w-full table-dense">
            <thead><tr><th>Công đoạn</th><th class="text-right">SL Hoàn thành</th><th class="text-right">SL Đạt</th><th class="text-right">SL NG</th></tr></thead>
            <tbody>
              ${PROD_STAGES.map((s, i) => `<tr><td class="font-semibold whitespace-nowrap">${wo.stages[s] ? '✅' : '⬜'} ${s}</td>${stageQtyInputsHtml('sq' + i, ensureStageQty(wo)[s])}</tr>`).join('')}
            </tbody>
          </table>
        </div>
        <div id="sq_summary" class="mt-1.5 text-[11px] text-slate-600"></div>
        <p class="text-[11px] text-slate-500 mt-0.5">Hoàn thành = Đạt + NG (tự tính). Công đoạn có SL Hoàn thành ≥ SL đặt sẽ được tự động tích hoàn thành.</p>
      </div>
      <div><label class="block font-semibold mb-1">Ghi chú tại PO (${wo.poNo})</label><input id="uwo_note" value="${(wo.note || '').replace(/"/g, '&quot;')}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveUpdateWO('${woNo}')" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu thay đổi</button>
  `);
  setTimeout(sqUpdateSummary, 0);
}

function saveUpdateWO(woNo) {
  if (woLocked(woNo)) { return; }
  const wo = db.productionOrders.find(w => w.woNo === woNo);
  const rows = PROD_STAGES.map((s, i) => readStageInputs('sq' + i));
  for (let i = 0; i < PROD_STAGES.length; i++) {
    const err = validateStageRow(PROD_STAGES[i], rows[i], wo.targetQty);
    if (err) { showToast(err, 'error'); return; }
  }
  const q = ensureStageQty(wo);
  PROD_STAGES.forEach((s, i) => { q[s] = rows[i]; });
  syncWOFromStageQty(wo);
  const newDue = document.getElementById('uwo_due').value;
  if (newDue) wo.dueDate = newDue;
  wo.note = document.getElementById('uwo_note').value.trim();
  logAudit('Quản lý sản xuất', 'Sửa lệnh SX', `Cập nhật ${woNo}: đạt ${wo.completedQty}, lỗi ${wo.ngQty}, ghi chú: "${wo.note}"`);
  saveDB(); closeModal(); renderSidebar(); renderMain(); showToast('Đã cập nhật SL công đoạn, lệnh sản xuất & ghi chú!', 'success');
}

// ============================================================================
// MODULE 07: QUẢN LÝ MUA HÀNG (4 TAB: NVL, THƯƠNG MẠI, CCDC, LỊCH SỬ MUA HÀNG)
// ============================================================================
const PUR_CFG={material:{list:'purchaseOrders',no:'mpoNo',pre:'PUR-NVL',kho:'Kho nguyên liệu vật tư'},
commercial:{list:'commercialPurchases',no:'cpoNo',pre:'PUR-TM',kho:'Kho hàng thương mại'},
tools:{list:'toolPurchases',no:'tpoNo',pre:'PUR-CCDC',kho:'Kho CCDC / Máy móc'}};
let purDraft={};
const escA=v=>String(v??'').replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;');
function newPurDraft(t){const c=PUR_CFG[t];let i=1,no;do{no=c.pre+'-2026-'+String(i++).padStart(3,'0');}while(db[c.list].some(x=>x[c.no]===no||x.purchaseNo===no||String(x[c.no]).startsWith(no+'-')));
return {no,sup:'',kho:c.kho,link:'',order:new Date().toLocaleDateString('en-CA'),due:'',vat:10,debt:'',note:'',rows:[{code:'',name:'',unit:'',material:'',qty:1,price:0}]};}
function purFormHtml(t){setTimeout(()=>updatePurTotals(t),0);const d=purDraft[t]||(purDraft[t]=newPurDraft(t));const cls='w-full border border-slate-300 rounded-lg px-3 py-1.5';
const f=(label,k,type='text',extra='')=>`<label class="block"><span class="block font-semibold mb-1">${label}</span><input type="${type}" value="${escA(d[k])}" oninput="purDraft['${t}'].${k}=this.value;updatePurTotals('${t}')" class="${cls}" ${extra}></label>`;
const sel=(label,k,opts,re)=>`<label class="block"><span class="block font-semibold mb-1">${label}</span><select onchange="purDraft['${t}'].${k}=this.value${re?';renderMain()':''}" class="${cls}">${opts.map(([v,n])=>`<option value="${escA(v)}" ${d[k]===v?'selected':''}>${escA(n)}</option>`).join('')}</select></label>`;
const links=[...new Set([...db.poLines.map(p=>p.poNo),...(db.quotations||[]).map(q=>q.quotationNo)])];
return `<div class="bg-white rounded-xl border border-slate-200 p-4 mb-4 text-xs">
<div class="grid grid-cols-1 md:grid-cols-3 gap-3">${f('Số Purchase','no')}
<div class="flex items-end gap-1"><div class="flex-1">${sel('Nhà cung cấp','sup',[['','— Chọn nhà cung cấp —'],...db.suppliers.map(x=>[x.id,x.name])],true)}</div><button onclick="openSupplierModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg">+</button></div>
${sel('Chọn kho hàng về','kho',Object.values(PUR_CFG).map(c=>[c.kho,c.kho]))}
${f('Liên kết số báo giá / PO khách hàng','link','text','list="purLinks"')}${f('Ngày đặt hàng','order','date')}${f('Ngày giao hàng','due','date')}
${f('VAT (%)','vat','number')}${f('Ngày công nợ','debt','date')}${f('Dự án / Ghi chú & điều khoản','note')}</div>
${(()=>{const sp=db.suppliers.find(x=>x.id===d.sup);return sp?`<div class="mt-3 p-3 rounded-lg bg-slate-50 border border-slate-200 grid grid-cols-1 md:grid-cols-3 gap-x-4 gap-y-1"><div><b>MST:</b> ${escA(sp.taxCode)}</div><div><b>Liên hệ:</b> ${escA(sp.contact)} ${escA(sp.phone)}</div><div><b>Điều khoản TT:</b> ${escA(sp.paymentTerm)}</div><div class="md:col-span-3"><b>Địa chỉ:</b> ${escA(sp.address)}</div></div>`:'';})()}
<datalist id="purLinks">${links.map(x=>`<option value="${escA(x)}">`).join('')}</datalist>
<div class="overflow-x-auto mt-3"><table class="w-full table-dense text-left"><thead><tr><th>Mã hàng</th><th>Tên hàng / Quy cách</th><th>ĐVT</th><th>Chất liệu</th><th>Số lượng</th><th>Đơn giá</th><th class="text-right">Thành tiền</th><th></th></tr></thead><tbody>
${d.rows.map((r,i)=>`<tr>${['code','name','unit','material','qty','price'].map(k=>`<td><input ${k==='qty'||k==='price'?'type="number" min="0"':''} value="${escA(r[k])}" oninput="purDraft['${t}'].rows[${i}].${k}=this.value;updatePurTotals('${t}')" class="${cls}"></td>`).join('')}<td class="text-right font-semibold whitespace-nowrap" id="pur_amt_${i}">${fmtMoney((Number(r.qty)||0)*(Number(r.price)||0))}</td><td><button onclick="removePurRow('${t}',${i})" class="text-rose-700">Xóa</button></td></tr>`).join('')}
</tbody></table></div>
<div class="flex justify-end mt-3"><div class="w-full md:w-80 p-3 rounded-lg bg-slate-50 border border-slate-200 space-y-1">
<div class="flex justify-between"><span>Cộng tiền hàng (chưa VAT)</span><b id="pur_sub"></b></div>
<div class="flex justify-between"><span>Thuế VAT (<span id="pur_vat_pct"></span>%)</span><b id="pur_vat"></b></div>
<div class="flex justify-between text-sm text-blue-900 border-t border-slate-300 pt-1"><b>Tổng thanh toán</b><b id="pur_total"></b></div></div></div>
<div class="flex flex-wrap gap-2 justify-between mt-3"><button onclick="purDraft['${t}'].rows.push({code:'',name:'',unit:'',material:'',qty:1,price:0});renderMain()" class="px-3 py-1.5 border border-slate-300 rounded-lg font-semibold">+ Thêm dòng</button>
<div class="flex gap-2"><button onclick="delete purDraft['${t}'];renderMain()" class="px-3 py-1.5 border border-slate-300 rounded-lg font-semibold">Làm mới</button><button onclick="savePurForm('${t}')" class="px-4 py-1.5 bg-amber-600 text-white rounded-lg font-semibold">Lưu đơn mua</button></div></div></div>`;}
function downloadPurTemplate(){exportExcelXLSX('CTS_Mau_Import_Dong_Hang_Mua.xlsx','DongHang',['Ma_Hang','Ten_Hang','DVT','Chat_Lieu','Don_Gia'],[['TM-FAN-120','Quạt tản nhiệt 120x120 220V','Cái','Nhôm',135000],['TM-GASKET-05','Gioăng cao su EPDM','Mét','EPDM',14500]]);}
function importPurExcel(event,t){const file=event.target.files[0];if(!file)return;const rd=new FileReader();
rd.onload=e=>{try{const wb=XLSX.read(e.target.result,{type:'array'}),rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
const pick=(r,...k)=>{for(const x of k)if(r[x]!==undefined&&r[x]!=='')return String(r[x]).trim();return '';};
const lines=rows.map(r=>({code:pick(r,'Ma_Hang','Mã hàng'),name:pick(r,'Ten_Hang','Tên hàng'),unit:pick(r,'DVT','ĐVT','Đơn vị'),material:pick(r,'Chat_Lieu','Chất liệu'),qty:1,price:Number(pick(r,'Don_Gia','Đơn giá'))||0})).filter(x=>x.code||x.name);
if(!lines.length){showToast('File không có dòng hợp lệ (cần cột Ma_Hang, Ten_Hang, DVT, Chat_Lieu, Don_Gia)','error');return;}
const d=purDraft[t]||(purDraft[t]=newPurDraft(t));d.rows=d.rows.filter(r=>r.code.trim()||r.name.trim()).concat(lines);renderMain();showToast(`Đã nhập ${lines.length} dòng hàng vào form, hãy nhập số lượng rồi lưu`,'success');}catch(err){showToast('Không đọc được file Excel','error');}};
rd.readAsArrayBuffer(file);event.target.value='';}
function updatePurTotals(t){const d=purDraft[t];if(!d)return;let sub=0;
d.rows.forEach((r,i)=>{const a=(Number(r.qty)||0)*(Number(r.price)||0);sub+=a;const e=document.getElementById('pur_amt_'+i);if(e)e.textContent=fmtMoney(a);});
const pct=Number(d.vat)||0,v=Math.round(sub*pct/100),set=(id,x)=>{const e=document.getElementById(id);if(e)e.textContent=x;};
set('pur_sub',fmtMoney(sub));set('pur_vat_pct',pct);set('pur_vat',fmtMoney(v));set('pur_total',fmtMoney(sub+v));}
function removePurRow(t,i){const r=purDraft[t].rows;if(r.length>1){r.splice(i,1);renderMain();}}
function savePurForm(t){const d=purDraft[t],c=PUR_CFG[t],rows=d.rows.filter(r=>r.code.trim()||r.name.trim());
if(!d.no.trim()||!d.sup||!rows.length||rows.some(r=>!r.code.trim()||!(Number(r.qty)>0))){showToast('Cần số Purchase, nhà cung cấp, mã hàng và số lượng > 0','error');return;}
const nos=rows.map((r,i)=>rows.length>1?`${d.no.trim()}-${i+1}`:d.no.trim());
if(db[c.list].some(x=>nos.includes(x[c.no])||x.purchaseNo===d.no.trim()||x[c.no]===d.no.trim())){showToast('Số Purchase đã tồn tại','error');return;}
rows.forEach((r,i)=>{const o={[c.no]:nos[i],purchaseNo:d.no.trim(),material:r.material||'',supplierId:d.sup,orderDate:d.order,expectedDate:d.due,linkedPoNo:d.link.trim(),warehouse:d.kho,vat:Number(d.vat)||0,debtDate:d.debt,note:d.note,qty:Number(r.qty),unit:r.unit||'Cái',unitPrice:Number(r.price)||0};
if(t==='material')Object.assign(o,{materialCode:r.code.trim(),spec:r.name,dimension:r.name,warehouseStatus:'Chờ nhập kho'});
else if(t==='commercial')Object.assign(o,{itemCode:r.code.trim(),itemName:r.name||r.code,status:'Chờ nhập kho'});
else Object.assign(o,{toolCode:r.code.trim(),toolName:r.name||r.code,dept:'',category:'Vật tư tiêu hao xưởng',status:'Chờ nhận hàng'});
db[c.list].unshift(o);});
logAudit('Quản lý mua hàng','Tạo đơn mua',`${d.no} (${rows.length} dòng)`);delete purDraft[t];saveDB();renderMain();showToast('Đã lưu đơn mua hàng!','success');}

function getTradeStock(){const codes=new Set(db.commercialPurchases.map(x=>x.itemCode));
db.purchaseOrders.forEach(x=>x.warehouse===PUR_CFG.commercial.kho&&codes.add(x.materialCode));
db.toolPurchases.forEach(x=>x.warehouse===PUR_CFG.commercial.kho&&codes.add(x.toolCode));
return db.inventory.filter(i=>codes.has(i.matCode)).map(i=>{const stock=Number(i.openingQty||0)+Number(i.inQty||0)-Number(i.outQty||0);
const waiting=db.pendingDeliveries.filter(p=>!p.tmIncoming&&p.tmCode===i.matCode).reduce((a,p)=>a+Number(p.readyQty),0);return {...i,stock,waiting,free:stock-waiting};});}
function tradeStockHtml(){const items=getTradeStock(),canEdit=getCurrentUser()?.role==='Admin'||can('warehouse','edit');
return `${whFilterBarHtml()}<div class="bg-white rounded-xl border border-slate-200 overflow-x-auto"><table class="w-full table-dense text-left"><thead><tr><th>Mã hàng</th><th>Tên hàng</th><th>Tồn kho</th><th>Chờ giao</th><th>Còn xuất được</th><th>PO khách hàng</th><th>SL xuất</th><th></th></tr></thead><tbody>
${items.map((x,n)=>{if(!whMatchItem(x))return '';const link=db.commercialPurchases.find(c=>c.itemCode===x.matCode)?.linkedPoNo;
return `<tr><td>${escA(x.matCode)}</td><td>${escA(x.name)}</td><td>${fmtNum(x.stock)}</td><td>${fmtNum(x.waiting)}</td><td class="font-bold">${fmtNum(x.free)}</td>
<td><select id="tm_pol_${n}" class="border border-slate-300 rounded px-2 py-1"><option value="">— Chọn dòng PO —</option>${db.poLines.map(p=>`<option value="${escA(p.id)}" ${p.poNo===link?'selected':''}>${escA(p.poNo)} • ${escA(p.lineCode)}</option>`).join('')}</select></td>
<td><input id="tm_qty_${n}" type="number" min="1" max="${x.free}" value="${Math.max(x.free,0)}" class="w-20 border border-slate-300 rounded px-2 py-1"></td>
<td>${canEdit&&x.free>0?`<button onclick="pushTradeToDelivery(${n})" class="px-2 py-1 bg-amber-600 text-white rounded font-semibold whitespace-nowrap">Chuyển chờ giao</button>`:''}</td></tr>`;}).join('')||'<tr><td colspan="8">Chưa có hàng. Vào mục 07, lưu đơn hàng thương mại rồi bấm nhập kho.</td></tr>'}
</tbody></table></div>`;}
function pushTradeToDelivery(n){const x=getTradeStock()[n],pol=db.poLines.find(p=>p.id===document.getElementById('tm_pol_'+n).value),q=Number(document.getElementById('tm_qty_'+n).value);
if(!pol||!(q>0)||q>x.free){showToast('Chọn dòng PO và số lượng không vượt tồn còn xuất được','error');return;}
db.pendingDeliveries.unshift({id:'PD-'+Date.now(),woNo:'Kho TM',poNo:pol.poNo,lineCode:pol.lineCode,quotationNo:pol.quotationNo,readyQty:q,tmCode:x.matCode,tmName:x.name});
logAudit('Quản lý kho','Chuyển chờ giao',`${x.matCode}: ${q} cho ${pol.poNo}`);saveDB();renderSidebar();renderMain();showToast('Đã chuyển sang mục 09 chờ giao','success');}

function renderPurchasing(container) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canAdd = isAdmin || can('purchasing', 'add');

  let headerButtons = '';
  if (PUR_CFG[purchasingSubTab]) {
    headerButtons = `<button onclick="exportPurListExcel(purchasingSubTab)" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📥 Xuất Excel</button>
      <button onclick="downloadPurTemplate()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📄 Tải file mẫu</button>
      ${canAdd ? `<label class="px-3 py-1.5 bg-emerald-700 text-white text-xs font-semibold rounded-lg hover:bg-emerald-800 cursor-pointer">⬆️ Import Excel<input type="file" accept=".xlsx,.xls,.csv" onchange="importPurExcel(event, purchasingSubTab)" class="hidden"></label>` : ''}`;
  } else {
    headerButtons = `<button onclick="exportPurchasingHistoryExcel()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📥 Xuất Excel Lịch sử mua hàng</button>`;
  }

  const totalHistoryCount = db.purchaseOrders.length + db.commercialPurchases.length + db.toolPurchases.length + db.outsourceOrders.length;

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">07. Tạo & Quản lý Mua hàng</h1>
        <p class="text-xs text-slate-500">Quản lý 4 nhóm nghiệp vụ: Mua nguyên liệu vật tư, Hàng mua thương mại (Import Excel), Hàng mua công cụ dụng cụ & Lịch sử mua hàng</p>
      </div>
      <div class="flex flex-wrap gap-2">${headerButtons}</div>
    </div>

    <div class="flex gap-2 border-b border-slate-200 mb-4 flex-wrap">
      <button onclick="purchasingSubTab='material'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${purchasingSubTab==='material' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">1. Mua nguyên liệu vật tư (${db.purchaseOrders.length})</button>
      <button onclick="purchasingSubTab='commercial'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${purchasingSubTab==='commercial' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">2. Hàng mua thương mại (${db.commercialPurchases.length})</button>
      <button onclick="purchasingSubTab='tools'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${purchasingSubTab==='tools' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">3. Hàng mua công cụ dụng cụ (${db.toolPurchases.length})</button>
      <button onclick="purchasingSubTab='history'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${purchasingSubTab==='history' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">4. Lịch sử mua hàng (${totalHistoryCount})</button>
    </div>

    ${PUR_CFG[purchasingSubTab] && canAdd ? purFormHtml(purchasingSubTab) : ''}
    <div id="purchasingSubContainer"></div>
  `;

  const sub = document.getElementById('purchasingSubContainer');
  const canEdit = isAdmin || can('purchasing', 'edit');
  const canDel = isAdmin || can('purchasing', 'del');

  if (purchasingSubTab === 'material') {
    const meta = getPaginatedData('pur_material', db.purchaseOrders);
    const sel = getSelSet('mpo');
    const allIds = meta.pagedItems.map(m => m.mpoNo);
    sub.innerHTML = `
      ${renderBulkToolbar('mpo', 'purchasing', 'openBulkEditMPOModal', 'bulkDeleteMPO')}
      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('mpo', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
                <th>Số PO Mua</th>
                <th>Nhà cung cấp</th>
                <th>Ngày đặt</th>
                <th>Mã VL</th>
                <th>Quy cách & Kích thước</th>
                <th class="text-right">SL</th>
                <th class="text-right">Đơn giá mua</th>
                <th class="text-right">Thành tiền</th>
                <th>Dự kiến nhận</th>
                <th>Trạng thái kho</th>
                <th class="text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.map(m => {
                const sup = db.suppliers.find(s => s.id === m.supplierId);
                const total = m.qty * m.unitPrice;
                return `
                  <tr class="${sel.has(m.mpoNo)?'row-selected':''}">
                    <td><input type="checkbox" ${sel.has(m.mpoNo)?'checked':''} onchange="toggleRowSelect('mpo','${m.mpoNo}',event)"></td>
                    <td class="font-bold text-blue-800">${m.purchaseNo || m.mpoNo}<div class="text-[10px] text-slate-400">LK: ${m.linkedPoNo || '-'}</div></td>
                    <td class="font-medium max-w-[160px] truncate" title="${sup?.name || m.supplierId}">${sup?.name || m.supplierId}</td>
                    <td>${m.orderDate}</td>
                    <td class="font-mono text-xs font-semibold">${m.materialCode}</td>
                    <td><b>${m.spec}</b><div class="text-[11px] text-slate-500">${m.dimension || ''}</div></td>
                    <td class="text-right font-semibold">${fmtNum(m.qty)} ${m.unit}</td>
                    <td class="text-right">${fmtMoney(m.unitPrice)}</td>
                    <td class="text-right font-bold">${fmtMoney(total)}</td>
                    <td>${m.expectedDate}</td>
                    <td><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${m.warehouseStatus==='Đã nhập kho'?'bg-emerald-100 text-emerald-800':'bg-amber-100 text-amber-800'}">${m.warehouseStatus}</span></td>
                    <td class="text-right space-x-1 whitespace-nowrap">
                      <button onclick="printPurchaseOrderA4('MAT', '${m.mpoNo}')" class="px-2 py-1 bg-slate-800 text-white rounded text-xs font-semibold hover:bg-slate-900">In PO A4</button>
                      ${m.warehouseStatus !== 'Đã nhập kho' && canEdit ? `<button onclick="receiveMPOToWarehouse('${m.mpoNo}')" class="px-2 py-1 bg-emerald-700 text-white rounded text-xs font-semibold hover:bg-emerald-800">Nhập kho</button>` : ''}
                      ${canEdit ? `<button onclick="openMPOModal('${m.mpoNo}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                      ${canDel ? `<button onclick="deleteMPO('${m.mpoNo}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('pur_material', meta)}
      </div>
    `;
  } else if (purchasingSubTab === 'commercial') {
    const meta = getPaginatedData('pur_commercial', db.commercialPurchases);
    const sel = getSelSet('commercial');
    const allIds = meta.pagedItems.map(c => c.cpoNo);
    sub.innerHTML = `
      ${renderBulkToolbar('commercial', 'purchasing', 'openBulkEditCommercialModal', 'bulkDeleteCommercial')}
      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('commercial', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
                <th>Mã đơn mua TM</th>
                <th>Nhà cung cấp</th>
                <th>PO Khách hàng</th>
                <th>Mã hàng</th>
                <th>Tên hàng hóa thương mại</th>
                <th class="text-right">SL</th>
                <th class="text-right">Đơn giá nhập</th>
                <th class="text-right">Thành tiền</th>
                <th>Dự kiến nhận</th>
                <th>Trạng thái</th>
                <th class="text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.map(c => {
                const sup = db.suppliers.find(s => s.id === c.supplierId);
                const total = Number(c.qty) * Number(c.unitPrice);
                return `
                  <tr class="${sel.has(c.cpoNo)?'row-selected':''}">
                    <td><input type="checkbox" ${sel.has(c.cpoNo)?'checked':''} onchange="toggleRowSelect('commercial','${c.cpoNo}',event)"></td>
                    <td class="font-bold text-blue-800">${c.purchaseNo || c.cpoNo}<div class="text-[10px] text-slate-400">${c.orderDate}</div></td>
                    <td class="font-medium max-w-[160px] truncate" title="${sup?.name || c.supplierId}">${sup?.name || c.supplierId}</td>
                    <td class="font-bold text-indigo-700">${c.linkedPoNo || '-'}</td>
                    <td class="font-mono text-xs font-semibold">${c.itemCode}</td>
                    <td><b>${c.itemName}</b><div class="text-[11px] text-slate-500">${c.note || ''}</div></td>
                    <td class="text-right font-semibold">${fmtNum(c.qty)} ${c.unit}</td>
                    <td class="text-right">${fmtMoney(c.unitPrice)}</td>
                    <td class="text-right font-bold">${fmtMoney(total)}</td>
                    <td>${c.expectedDate}</td>
                    <td><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${c.status==='Đã nhập kho'?'bg-emerald-100 text-emerald-800':'bg-amber-100 text-amber-800'}">${c.status}</span></td>
                    <td class="text-right space-x-1 whitespace-nowrap">
                      <button onclick="printPurchaseOrderA4('COM', '${c.cpoNo}')" class="px-2 py-1 bg-slate-800 text-white rounded text-xs font-semibold hover:bg-slate-900">In PO A4</button>
                      ${c.status !== 'Đã nhập kho' && canEdit ? `<button onclick="receiveCommercialToWarehouse('${c.cpoNo}')" class="px-2 py-1 bg-emerald-700 text-white rounded text-xs font-semibold hover:bg-emerald-800">Nhập kho</button>` : ''}
                      ${canEdit ? `<button onclick="openCommercialModal('${c.cpoNo}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                      ${canDel ? `<button onclick="deleteCommercial('${c.cpoNo}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('pur_commercial', meta)}
      </div>
    `;
  } else if (purchasingSubTab === 'tools') {
    const meta = getPaginatedData('pur_tools', db.toolPurchases);
    const sel = getSelSet('tools');
    const allIds = meta.pagedItems.map(t => t.tpoNo);
    sub.innerHTML = `
      ${renderBulkToolbar('tools', 'purchasing', 'openBulkEditToolsModal', 'bulkDeleteTools')}
      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('tools', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
                <th>Mã đơn CCDC</th>
                <th>Nhà cung cấp</th>
                <th>Bộ phận sử dụng</th>
                <th>Phân loại CCDC</th>
                <th>Mã & Tên Công cụ dụng cụ</th>
                <th class="text-right">SL</th>
                <th class="text-right">Đơn giá</th>
                <th class="text-right">Thành tiền</th>
                <th>Dự kiến nhận</th>
                <th>Trạng thái</th>
                <th class="text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.map(t => {
                const sup = db.suppliers.find(s => s.id === t.supplierId);
                const total = Number(t.qty) * Number(t.unitPrice);
                return `
                  <tr class="${sel.has(t.tpoNo)?'row-selected':''}">
                    <td><input type="checkbox" ${sel.has(t.tpoNo)?'checked':''} onchange="toggleRowSelect('tools','${t.tpoNo}',event)"></td>
                    <td class="font-bold text-blue-800">${t.purchaseNo || t.tpoNo}<div class="text-[10px] text-slate-400">${t.orderDate}</div></td>
                    <td class="font-medium max-w-[150px] truncate" title="${sup?.name || t.supplierId}">${sup?.name || t.supplierId}</td>
                    <td class="font-semibold text-indigo-700">${t.dept}</td>
                    <td><span class="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-[11px] font-semibold">${t.category}</span></td>
                    <td><b>${t.toolCode}</b> - ${t.toolName}<div class="text-[11px] text-slate-500">${t.note || ''}</div></td>
                    <td class="text-right font-semibold">${fmtNum(t.qty)} ${t.unit}</td>
                    <td class="text-right">${fmtMoney(t.unitPrice)}</td>
                    <td class="text-right font-bold">${fmtMoney(total)}</td>
                    <td>${t.expectedDate}</td>
                    <td><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${t.status==='Đã nhập kho'?'bg-emerald-100 text-emerald-800':'bg-amber-100 text-amber-800'}">${t.status}</span></td>
                    <td class="text-right space-x-1 whitespace-nowrap">
                      <button onclick="printPurchaseOrderA4('TOOL', '${t.tpoNo}')" class="px-2 py-1 bg-slate-800 text-white rounded text-xs font-semibold hover:bg-slate-900">In PO A4</button>
                      ${t.status !== 'Đã nhập kho' && canEdit ? `<button onclick="receiveToolToWarehouse('${t.tpoNo}')" class="px-2 py-1 bg-emerald-700 text-white rounded text-xs font-semibold hover:bg-emerald-800">Nhập kho</button>` : ''}
                      ${canEdit ? `<button onclick="openToolModal('${t.tpoNo}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                      ${canDel ? `<button onclick="deleteTool('${t.tpoNo}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('pur_tools', meta)}
      </div>
    `;
  } else {
    const unified = buildPurchasingHistoryList();
    const kw = purchasingHistoryFilter.keyword.trim().toLowerCase();
    const filteredHist = unified.filter(item => {
      if (purchasingHistoryFilter.type !== 'ALL' && item.groupCode !== purchasingHistoryFilter.type) return false;
      if (kw && !item.docNo.toLowerCase().includes(kw) && !item.itemCode.toLowerCase().includes(kw) && !item.itemName.toLowerCase().includes(kw) && !item.supplierName.toLowerCase().includes(kw)) return false;
      return true;
    });
    const meta = getPaginatedData('pur_history', filteredHist);
    const totalAmount = filteredHist.reduce((s, x) => s + x.amount, 0);

    sub.innerHTML = `
      <div class="mb-3 p-3 bg-white rounded-xl border border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs">
        <div class="flex flex-wrap items-center gap-2">
          <select onchange="purchasingHistoryFilter.type=this.value; renderMain();" class="border border-slate-300 rounded-lg px-2.5 py-1.5 font-semibold bg-white">
            <option value="ALL" ${purchasingHistoryFilter.type==='ALL'?'selected':''}>Tất cả loại hình mua hàng</option>
            <option value="MAT" ${purchasingHistoryFilter.type==='MAT'?'selected':''}>1. Mua nguyên liệu vật tư</option>
            <option value="COM" ${purchasingHistoryFilter.type==='COM'?'selected':''}>2. Hàng mua thương mại</option>
            <option value="TOOL" ${purchasingHistoryFilter.type==='TOOL'?'selected':''}>3. Hàng mua công cụ dụng cụ</option>
            <option value="OUT" ${purchasingHistoryFilter.type==='OUT'?'selected':''}>4. Đặt gia công ngoài</option>
          </select>
          <input id="purHistKwInput" type="text" value="${purchasingHistoryFilter.keyword}" oninput="updatePurHistKw(this.value)" placeholder="Tìm mã phiếu, mã hàng, tên hàng, NCC..." class="w-64 border border-slate-300 rounded-lg px-3 py-1.5">
        </div>
        <div class="font-bold text-blue-900">Tổng giá trị lịch sử lọc: <span class="text-sm">${fmtMoney(totalAmount)}</span> (${filteredHist.length} chứng từ)</div>
      </div>

      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th>Loại hình mua</th>
                <th>Số chứng từ</th>
                <th>Ngày đặt</th>
                <th>Nhà cung cấp</th>
                <th>PO / Bộ phận LK</th>
                <th>Mã & Tên hàng hóa / Vật tư</th>
                <th class="text-right">SL</th>
                <th class="text-right">Đơn giá</th>
                <th class="text-right">Thành tiền</th>
                <th>Trạng thái</th>
                <th class="text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.map(h => `
                <tr>
                  <td><span class="px-2 py-0.5 rounded text-[11px] font-semibold ${h.badgeClass}">${h.groupLabel}</span></td>
                  <td class="font-bold text-blue-800">${purNoOf(h.docNo)}</td>
                  <td>${h.orderDate}</td>
                  <td class="max-w-[160px] truncate" title="${h.supplierName}">${h.supplierName}</td>
                  <td class="font-semibold text-indigo-700">${h.refPo}</td>
                  <td><b>${h.itemCode}</b> - ${h.itemName}</td>
                  <td class="text-right font-semibold">${fmtNum(h.qty)} ${h.unit}</td>
                  <td class="text-right">${fmtMoney(h.unitPrice)}</td>
                  <td class="text-right font-bold">${fmtMoney(h.amount)}</td>
                  <td><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${h.status.includes('Đã')?'bg-emerald-100 text-emerald-800':'bg-amber-100 text-amber-800'}">${h.status}</span></td>
                  <td class="text-right space-x-1 whitespace-nowrap">
                    <button onclick="printPurchaseOrderA4('${h.groupCode}', '${h.docNo}')" class="px-2 py-1 bg-slate-800 text-white rounded text-xs font-semibold hover:bg-slate-900">In PO A4</button>
                    ${canDel ? `<button onclick="deletePurchaseHistoryItem('${h.groupCode}', '${h.docNo}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('pur_history', meta)}
      </div>
    `;
  }
}

function updatePurHistKw(val) {
  purchasingHistoryFilter.keyword = val;
  renderMain();
  const inp = document.getElementById('purHistKwInput');
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}

function buildPurchasingHistoryList() {
  const list = [];
  db.purchaseOrders.forEach(m => {
    const sup = db.suppliers.find(s => s.id === m.supplierId);
    list.push({
      groupCode: 'MAT', groupLabel: 'Nguyên liệu vật tư', badgeClass: 'bg-blue-50 text-blue-800',
      docNo: m.mpoNo, orderDate: m.orderDate, supplierName: sup?.name || m.supplierId,
      refPo: m.linkedPoNo || '-', itemCode: m.materialCode, itemName: m.spec,
      qty: m.qty, unit: m.unit, unitPrice: m.unitPrice, amount: Number(m.qty) * Number(m.unitPrice),
      status: m.warehouseStatus
    });
  });
  db.commercialPurchases.forEach(c => {
    const sup = db.suppliers.find(s => s.id === c.supplierId);
    list.push({
      groupCode: 'COM', groupLabel: 'Hàng thương mại', badgeClass: 'bg-emerald-50 text-emerald-800',
      docNo: c.cpoNo, orderDate: c.orderDate, supplierName: sup?.name || c.supplierId,
      refPo: c.linkedPoNo || '-', itemCode: c.itemCode, itemName: c.itemName,
      qty: c.qty, unit: c.unit, unitPrice: c.unitPrice, amount: Number(c.qty) * Number(c.unitPrice),
      status: c.status
    });
  });
  db.toolPurchases.forEach(t => {
    const sup = db.suppliers.find(s => s.id === t.supplierId);
    list.push({
      groupCode: 'TOOL', groupLabel: 'Công cụ dụng cụ', badgeClass: 'bg-purple-50 text-purple-800',
      docNo: t.tpoNo, orderDate: t.orderDate, supplierName: sup?.name || t.supplierId,
      refPo: t.dept || '-', itemCode: t.toolCode, itemName: t.toolName,
      qty: t.qty, unit: t.unit, unitPrice: t.unitPrice, amount: Number(t.qty) * Number(t.unitPrice),
      status: t.status
    });
  });
  db.outsourceOrders.forEach(o => {
    const sup = db.suppliers.find(s => s.id === o.supplierId);
    list.push({
      groupCode: 'OUT', groupLabel: 'Gia công ngoài', badgeClass: 'bg-amber-50 text-amber-800',
      docNo: o.opoNo, orderDate: o.orderDate, supplierName: sup?.name || o.supplierId,
      refPo: `${o.customerPoNo} (${o.lineCode})`, itemCode: o.itemCode, itemName: `${o.itemName} - ${o.processSpec}`,
      qty: o.qty, unit: o.unit, unitPrice: o.unitPrice, amount: Number(o.qty) * Number(o.unitPrice),
      status: o.status
    });
  });
  return list.sort((a, b) => (b.orderDate || '').localeCompare(a.orderDate || ''));
}

function exportPurchasingHistoryExcel() {
  const list = buildPurchasingHistoryList();
  exportExcelXLSX(
    'CTS_Lich_Su_Mua_Hang.xlsx',
    'LichSuMuaHang',
    ['Loại Hình', 'Số Chứng Từ', 'Ngày Đặt', 'Nhà Cung Cấp', 'PO / Bộ Phận LK', 'Mã Hàng', 'Tên Hàng Hóa', 'SL', 'ĐVT', 'Đơn Giá', 'Thành Tiền', 'Trạng Thái'],
    list.map(h => [h.groupLabel, h.docNo, h.orderDate, h.supplierName, h.refPo, h.itemCode, h.itemName, h.qty, h.unit, h.unitPrice, h.amount, h.status])
  );
}

function deletePurchaseHistoryItem(groupCode, docNo) {
  if (groupCode === 'MAT') deleteMPO(docNo);
  else if (groupCode === 'COM') deleteCommercial(docNo);
  else if (groupCode === 'TOOL') deleteTool(docNo);
  else if (groupCode === 'OUT') {
    db.outsourceOrders = db.outsourceOrders.filter(o => o.opoNo !== docNo);
    logAudit('Quản lý mua hàng', 'Xóa đơn gia công', `Xóa ${docNo}`);
    saveDB(); renderMain(); showToast(`Đã xóa chứng từ ${docNo}!`, 'info');
  }
}

// --- TAB 1: NGUYÊN LIỆU VẬT TƯ (CRUD + BULK) ---
function openMPOModal(editNo = null) {
  const m = editNo ? db.purchaseOrders.find(x => x.mpoNo === editNo) : null;
  const nextMpo = 'MPO-2026-' + String(90 + db.purchaseOrders.length).padStart(3, '0');
  openModal(m ? `Sửa PO Mua Nguyên Vật Liệu (${m.mpoNo})` : 'Tạo PO Mua Nguyên Vật Liệu', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Số PO Mua</label><input id="mpo_no" value="${m ? m.mpoNo : nextMpo}" ${m?'readonly':''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${m?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Nhà cung cấp NVL</label>
        <select id="mpo_sup" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          ${db.suppliers.map(s => `<option value="${s.id}" ${m?.supplierId===s.id?'selected':''}>${s.id} - ${s.name}</option>`).join('')}
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Mã vật tư</label><input id="mpo_code" value="${m ? m.materialCode : 'VL-SPCC-1.5'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Quy cách & Kích thước</label><input id="mpo_spec" value="${m ? m.spec : 'Thép tấm SPCC 1.5mm x 1250 x 2500'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Số lượng</label><input id="mpo_qty" type="number" value="${m ? m.qty : 50}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Đơn vị tính</label><input id="mpo_unit" value="${m ? m.unit : 'Tấm'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Đơn giá mua (VNĐ)</label><input id="mpo_price" type="number" value="${m ? m.unitPrice : 780000}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Ngày dự kiến nhận</label><input id="mpo_due" type="date" value="${m ? m.expectedDate : '2026-12-12'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Liên kết PO Khách hàng</label><input id="mpo_po" value="${m ? m.linkedPoNo : 'PO-2026-015'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Trạng thái kho</label>
        <select id="mpo_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="Chờ nhập kho" ${m?.warehouseStatus==='Chờ nhập kho'?'selected':''}>Chờ nhập kho</option>
          <option value="Đã nhập kho" ${m?.warehouseStatus==='Đã nhập kho'?'selected':''}>Đã nhập kho</option>
        </select>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveMPO(${m ? `'${m.mpoNo}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu PO Mua</button>
  `);
}

function saveMPO(editNo) {
  const mpoNo = document.getElementById('mpo_no').value.trim();
  const payload = {
    mpoNo,
    supplierId: document.getElementById('mpo_sup').value,
    orderDate: editNo ? (db.purchaseOrders.find(x => x.mpoNo === editNo)?.orderDate || '2026-12-09') : '2026-12-09',
    materialCode: document.getElementById('mpo_code').value.trim(),
    spec: document.getElementById('mpo_spec').value.trim(),
    dimension: document.getElementById('mpo_spec').value.trim(),
    qty: Number(document.getElementById('mpo_qty').value) || 0,
    unit: document.getElementById('mpo_unit').value.trim() || 'Tấm',
    unitPrice: Number(document.getElementById('mpo_price').value) || 0,
    expectedDate: document.getElementById('mpo_due').value,
    warehouseStatus: document.getElementById('mpo_status').value,
    linkedPoNo: document.getElementById('mpo_po').value.trim()
  };
  if (editNo) {
    const idx = db.purchaseOrders.findIndex(x => x.mpoNo === editNo);
    if (idx >= 0) db.purchaseOrders[idx] = { ...db.purchaseOrders[idx], ...payload };
    logAudit('Quản lý mua hàng', 'Sửa PO mua NVL', `Cập nhật ${mpoNo}`);
  } else {
    db.purchaseOrders.unshift(payload);
    logAudit('Quản lý mua hàng', 'Tạo PO mua NVL', `Tạo ${mpoNo}`);
  }
  saveDB(); closeModal(); renderMain(); showToast(`Đã lưu đơn mua NVL ${mpoNo}!`, 'success');
}

function deleteMPO(mpoNo) {
  db.purchaseOrders = db.purchaseOrders.filter(m => m.mpoNo !== mpoNo);
  logAudit('Quản lý mua hàng', 'Xóa PO mua NVL', `Xóa ${mpoNo}`);
  saveDB(); renderMain(); showToast(`Đã xóa đơn mua NVL ${mpoNo}!`, 'info');
}

function openBulkEditMPOModal() {
  const sel = getSelSet('mpo');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Đơn mua NVL)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Trạng thái kho</label>
        <select id="bem_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="">-- Giữ nguyên --</option>
          <option value="Chờ nhập kho">Chờ nhập kho</option>
          <option value="Đã nhập kho">Đã nhập kho</option>
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Cập nhật Ngày dự kiến nhận</label><input id="bem_due" type="date" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditMPO()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditMPO() {
  const sel = getSelSet('mpo');
  const st = document.getElementById('bem_status').value;
  const due = document.getElementById('bem_due').value;
  db.purchaseOrders.forEach(m => {
    if (sel.has(m.mpoNo)) {
      if (st) m.warehouseStatus = st;
      if (due) m.expectedDate = due;
    }
  });
  logAudit('Quản lý mua hàng', 'Sửa hàng loạt NVL', `Cập nhật ${sel.size} đơn mua NVL`);
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt đơn mua NVL!', 'success');
}

function bulkDeleteMPO() {
  const sel = getSelSet('mpo');
  db.purchaseOrders = db.purchaseOrders.filter(m => !sel.has(m.mpoNo));
  logAudit('Quản lý mua hàng', 'Xóa hàng loạt', `Xóa ${sel.size} đơn mua NVL`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các đơn mua NVL đã chọn!', 'info');
}

function receiveMPOToWarehouse(mpoNo) {
  const mpo = db.purchaseOrders.find(m => m.mpoNo === mpoNo);
  if (!mpo || mpo.warehouseStatus === 'Đã nhập kho') return;
  mpo.warehouseStatus = 'Đã nhập kho';

  const inv = db.inventory.find(i => i.matCode === mpo.materialCode);
  if (inv) {
    inv.inQty += Number(mpo.qty);
    inv.refDoc = `${mpo.mpoNo} / ${mpo.linkedPoNo}`;
  } else {
    db.inventory.unshift({
      matCode: mpo.materialCode, name: mpo.spec, spec: mpo.dimension, unit: mpo.unit || 'Tấm',
      openingQty: 0, inQty: Number(mpo.qty), outQty: 0, unitCost: mpo.unitPrice,
      location: 'Kho NVL A1', refDoc: `${mpo.mpoNo} / ${mpo.linkedPoNo}`
    });
  }

  db.inInvoices.unshift({
    invNo: 'HDV-' + Math.floor(10000 + Math.random()*90000),
    invDate: '2026-12-09', mpoNo: mpo.mpoNo, supplierId: mpo.supplierId,
    description: `Nhập kho ${mpo.qty} ${mpo.unit} ${mpo.spec}`,
    amount: mpo.qty * mpo.unitPrice, paidAmount: 0, dueDate: '2027-01-08'
  });

  logAudit('Quản lý mua hàng', 'Nhập kho & Tạo công nợ AP', `${mpoNo} -> Nhập kho & ghi nhận Hóa đơn đầu vào`);
  saveDB(); renderMain(); showToast(`Đã nhập kho từ ${mpoNo} và tự động ghi nhận công nợ phải trả (AP)!`, 'success');
}

// --- TAB 2: HÀNG MUA THƯƠNG MẠI (EXCEL TEMPLATE + IMPORT + CRUD + BULK) ---
function downloadCommercialTemplate() {
  const headers = ['Ma_Don_Mua', 'Ma_NCC', 'PO_Khach_Hang', 'Ma_Hang', 'Ten_Hang_Hoa', 'DVT', 'So_Luong', 'Don_Gia_Nhap', 'Ngay_Du_Kien_Nhan', 'Ghi_Chu'];
  const sample = [
    ['TM-2026-003', 'NCC-001', 'PO-2026-015', 'TM-FAN-120', 'Quạt tản nhiệt tủ điện công nghiệp 120x120 220V', 'Cái', 80, 135000, '2026-12-16', 'Hàng nhập khẩu kèm CO/CQ'],
    ['TM-2026-004', 'NCC-002', 'PO-2026-018', 'TM-GASKET-05', 'Gioăng cao su EPDM chống bụi cửa tủ điện', 'Mét', 500, 14500, '2026-12-18', 'Cuộn 50m/cuộn']
  ];
  exportExcelXLSX('CTS_Mau_Import_Hang_Mua_Thuong_Mai.xlsx', 'HangMuaThuongMai', headers, sample);
}

function importCommercialExcel(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array' });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
      let count = 0;
      rows.forEach((r, idx) => {
        const itemName = String(r.Ten_Hang_Hoa || r['Tên hàng hóa'] || r.Item_Name || '').trim();
        if (!itemName) return;
        db.commercialPurchases.unshift({
          cpoNo: String(r.Ma_Don_Mua || r['Mã đơn mua'] || ('TM-2026-' + String(10 + db.commercialPurchases.length + idx).padStart(3, '0'))).trim(),
          supplierId: String(r.Ma_NCC || r['Mã NCC'] || 'NCC-001').trim(),
          orderDate: '2026-12-09',
          linkedPoNo: String(r.PO_Khach_Hang || r['PO Khách hàng'] || 'PO-2026-015').trim(),
          itemCode: String(r.Ma_Hang || r['Mã hàng'] || ('TM-' + (100 + idx))).trim(),
          itemName,
          unit: String(r.DVT || r['ĐVT'] || 'Cái').trim(),
          qty: Number(r.So_Luong || r['Số lượng'] || 1) || 1,
          unitPrice: Number(r.Don_Gia_Nhap || r['Đơn giá nhập'] || 0) || 0,
          expectedDate: String(r.Ngay_Du_Kien_Nhan || r['Ngày dự kiến nhận'] || '2026-12-18').trim(),
          status: 'Chờ nhập kho',
          note: String(r.Ghi_Chu || r['Ghi chú'] || '').trim()
        });
        count++;
      });
      logAudit('Quản lý mua hàng', 'Import Excel Hàng thương mại', `Import ${count} dòng từ file ${file.name}`);
      saveDB(); renderMain(); showToast(`Đã Import thành công ${count} mặt hàng mua thương mại!`, 'success');
    } catch (err) {
      showToast('Lỗi đọc file Excel: ' + err.message, 'error');
    }
  };
  reader.readAsArrayBuffer(file);
  event.target.value = '';
}

function openCommercialModal(editNo = null) {
  const c = editNo ? db.commercialPurchases.find(x => x.cpoNo === editNo) : null;
  const nextNo = 'TM-2026-' + String(1 + db.commercialPurchases.length).padStart(3, '0');
  openModal(c ? `Sửa Đơn Hàng Mua Thương Mại (${c.cpoNo})` : 'Tạo Đơn Hàng Mua Thương Mại', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Mã đơn mua TM</label><input id="com_no" value="${c ? c.cpoNo : nextNo}" ${c?'readonly':''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${c?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Nhà cung cấp</label>
        <select id="com_sup" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          ${db.suppliers.map(s => `<option value="${s.id}" ${c?.supplierId===s.id?'selected':''}>${s.id} - ${s.name}</option>`).join('')}
        </select>
      </div>
      <div><label class="block font-semibold mb-1">PO Khách hàng liên kết</label><input id="com_po" value="${c ? c.linkedPoNo : 'PO-2026-015'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Mã hàng thương mại</label><input id="com_code" value="${c ? c.itemCode : 'TM-ACC-01'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Tên hàng hóa thương mại *</label><input id="com_name" value="${c ? c.itemName : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
      <div><label class="block font-semibold mb-1">Đơn vị tính</label><input id="com_unit" value="${c ? c.unit : 'Cái'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Số lượng</label><input id="com_qty" type="number" value="${c ? c.qty : 100}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Đơn giá nhập (VNĐ)</label><input id="com_price" type="number" value="${c ? c.unitPrice : 50000}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Ngày dự kiến nhận</label><input id="com_due" type="date" value="${c ? c.expectedDate : '2026-12-15'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Trạng thái</label>
        <select id="com_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="Chờ nhập kho" ${c?.status==='Chờ nhập kho'?'selected':''}>Chờ nhập kho</option>
          <option value="Đã nhập kho" ${c?.status==='Đã nhập kho'?'selected':''}>Đã nhập kho</option>
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Ghi chú</label><input id="com_note" value="${c ? c.note : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveCommercial(${c ? `'${c.cpoNo}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Đơn Thương Mại</button>
  `);
}

function saveCommercial(editNo) {
  const cpoNo = document.getElementById('com_no').value.trim();
  const itemName = document.getElementById('com_name').value.trim();
  if (!cpoNo || !itemName) { showToast('Vui lòng nhập Mã đơn và Tên hàng hóa!', 'error'); return; }
  const payload = {
    cpoNo,
    supplierId: document.getElementById('com_sup').value,
    orderDate: editNo ? (db.commercialPurchases.find(x => x.cpoNo === editNo)?.orderDate || '2026-12-09') : '2026-12-09',
    linkedPoNo: document.getElementById('com_po').value.trim(),
    itemCode: document.getElementById('com_code').value.trim(),
    itemName,
    unit: document.getElementById('com_unit').value.trim() || 'Cái',
    qty: Number(document.getElementById('com_qty').value) || 0,
    unitPrice: Number(document.getElementById('com_price').value) || 0,
    expectedDate: document.getElementById('com_due').value,
    status: document.getElementById('com_status').value,
    note: document.getElementById('com_note').value.trim()
  };
  if (editNo) {
    const idx = db.commercialPurchases.findIndex(x => x.cpoNo === editNo);
    if (idx >= 0) db.commercialPurchases[idx] = { ...db.commercialPurchases[idx], ...payload };
    logAudit('Quản lý mua hàng', 'Sửa đơn hàng thương mại', `Cập nhật ${cpoNo}`);
  } else {
    db.commercialPurchases.unshift(payload);
    logAudit('Quản lý mua hàng', 'Tạo đơn hàng thương mại', `Tạo ${cpoNo} - ${itemName}`);
  }
  saveDB(); closeModal(); renderMain(); showToast(`Đã lưu đơn hàng thương mại ${cpoNo}!`, 'success');
}

function deleteCommercial(cpoNo) {
  db.commercialPurchases = db.commercialPurchases.filter(c => c.cpoNo !== cpoNo);
  logAudit('Quản lý mua hàng', 'Xóa đơn hàng thương mại', `Xóa ${cpoNo}`);
  saveDB(); renderMain(); showToast(`Đã xóa đơn hàng thương mại ${cpoNo}!`, 'info');
}

function receiveCommercialToWarehouse(cpoNo) {
  const c = db.commercialPurchases.find(x => x.cpoNo === cpoNo);
  if (!c || c.status === 'Đã nhập kho') return;
  c.status = 'Đã nhập kho';

  const inv = db.inventory.find(i => i.matCode === c.itemCode);
  if (inv) {
    inv.inQty += Number(c.qty);
    inv.refDoc = `${c.cpoNo} / ${c.linkedPoNo}`;
  } else {
    db.inventory.unshift({
      matCode: c.itemCode, name: c.itemName, spec: c.note || 'Hàng thương mại', unit: c.unit || 'Cái',
      openingQty: 0, inQty: Number(c.qty), outQty: 0, unitCost: c.unitPrice,
      location: 'Kho Hàng Thương Mại B1', refDoc: `${c.cpoNo} / ${c.linkedPoNo}`
    });
  }

  db.inInvoices.unshift({
    invNo: 'HDV-' + Math.floor(10000 + Math.random()*90000),
    invDate: '2026-12-09', mpoNo: c.cpoNo, supplierId: c.supplierId,
    description: `Nhập kho hàng TM: ${c.qty} ${c.unit} ${c.itemName}`,
    amount: Number(c.qty) * Number(c.unitPrice), paidAmount: 0, dueDate: '2027-01-08'
  });

  logAudit('Quản lý mua hàng', 'Nhập kho hàng thương mại', `${cpoNo} -> Nhập kho & tạo công nợ AP`);
  saveDB(); renderMain(); showToast(`Đã nhập kho ${cpoNo} và ghi nhận công nợ phải trả!`, 'success');
}

function openBulkEditCommercialModal() {
  const sel = getSelSet('commercial');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Đơn hàng thương mại)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Trạng thái</label>
        <select id="beco_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="">-- Giữ nguyên --</option>
          <option value="Chờ nhập kho">Chờ nhập kho</option>
          <option value="Đã nhập kho">Đã nhập kho</option>
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Cập nhật Ngày dự kiến nhận</label><input id="beco_due" type="date" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditCommercial()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditCommercial() {
  const sel = getSelSet('commercial');
  const st = document.getElementById('beco_status').value;
  const due = document.getElementById('beco_due').value;
  db.commercialPurchases.forEach(c => {
    if (sel.has(c.cpoNo)) {
      if (st) c.status = st;
      if (due) c.expectedDate = due;
    }
  });
  logAudit('Quản lý mua hàng', 'Sửa hàng loạt thương mại', `Cập nhật ${sel.size} đơn hàng thương mại`);
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt đơn hàng thương mại!', 'success');
}

function bulkDeleteCommercial() {
  const sel = getSelSet('commercial');
  db.commercialPurchases = db.commercialPurchases.filter(c => !sel.has(c.cpoNo));
  logAudit('Quản lý mua hàng', 'Xóa hàng loạt thương mại', `Xóa ${sel.size} đơn hàng thương mại`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các đơn hàng thương mại đã chọn!', 'info');
}

// --- TAB 3: HÀNG MUA CÔNG CỤ DỤNG CỤ (CRUD + BULK) ---
function openToolModal(editNo = null) {
  const t = editNo ? db.toolPurchases.find(x => x.tpoNo === editNo) : null;
  const nextNo = 'CCDC-2026-' + String(1 + db.toolPurchases.length).padStart(3, '0');
  openModal(t ? `Sửa Đơn Mua Công Cụ Dụng Cụ (${t.tpoNo})` : 'Tạo Đơn Mua Công Cụ Dụng Cụ (CCDC)', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Mã đơn CCDC</label><input id="tl_no" value="${t ? t.tpoNo : nextNo}" ${t?'readonly':''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${t?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Nhà cung cấp</label>
        <select id="tl_sup" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          ${db.suppliers.map(s => `<option value="${s.id}" ${t?.supplierId===s.id?'selected':''}>${s.id} - ${s.name}</option>`).join('')}
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Bộ phận / Tổ sử dụng</label><input id="tl_dept" value="${t ? t.dept : 'Tổ Cắt Laser & Chấn CNC'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Phân loại CCDC</label>
        <select id="tl_cat" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="Dao cụ & Phụ tùng CNC" ${t?.category==='Dao cụ & Phụ tùng CNC'?'selected':''}>Dao cụ & Phụ tùng CNC</option>
          <option value="Vật tư tiêu hao xưởng" ${t?.category==='Vật tư tiêu hao xưởng'?'selected':''}>Vật tư tiêu hao xưởng</option>
          <option value="Dụng cụ đo kiểm QC" ${t?.category==='Dụng cụ đo kiểm QC'?'selected':''}>Dụng cụ đo kiểm QC</option>
          <option value="Bảo hộ lao động & An toàn" ${t?.category==='Bảo hộ lao động & An toàn'?'selected':''}>Bảo hộ lao động & An toàn</option>
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Mã CCDC</label><input id="tl_code" value="${t ? t.toolCode : 'CC-TOOL-01'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono"></div>
      <div><label class="block font-semibold mb-1">Tên Công cụ dụng cụ *</label><input id="tl_name" value="${t ? t.toolName : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
      <div><label class="block font-semibold mb-1">Đơn vị tính</label><input id="tl_unit" value="${t ? t.unit : 'Bộ'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Số lượng</label><input id="tl_qty" type="number" value="${t ? t.qty : 10}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Đơn giá (VNĐ)</label><input id="tl_price" type="number" value="${t ? t.unitPrice : 250000}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Ngày dự kiến nhận</label><input id="tl_due" type="date" value="${t ? t.expectedDate : '2026-12-14'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Trạng thái</label>
        <select id="tl_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="Chờ nhận hàng" ${t?.status==='Chờ nhận hàng'?'selected':''}>Chờ nhận hàng</option>
          <option value="Đã nhập kho" ${t?.status==='Đã nhập kho'?'selected':''}>Đã nhập kho</option>
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Ghi chú</label><input id="tl_note" value="${t ? t.note : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveTool(${t ? `'${t.tpoNo}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Đơn CCDC</button>
  `);
}

function saveTool(editNo) {
  const tpoNo = document.getElementById('tl_no').value.trim();
  const toolName = document.getElementById('tl_name').value.trim();
  if (!tpoNo || !toolName) { showToast('Vui lòng nhập Mã đơn và Tên công cụ dụng cụ!', 'error'); return; }
  const payload = {
    tpoNo,
    supplierId: document.getElementById('tl_sup').value,
    orderDate: editNo ? (db.toolPurchases.find(x => x.tpoNo === editNo)?.orderDate || '2026-12-09') : '2026-12-09',
    dept: document.getElementById('tl_dept').value.trim(),
    category: document.getElementById('tl_cat').value,
    toolCode: document.getElementById('tl_code').value.trim(),
    toolName,
    unit: document.getElementById('tl_unit').value.trim() || 'Bộ',
    qty: Number(document.getElementById('tl_qty').value) || 0,
    unitPrice: Number(document.getElementById('tl_price').value) || 0,
    expectedDate: document.getElementById('tl_due').value,
    status: document.getElementById('tl_status').value,
    note: document.getElementById('tl_note').value.trim()
  };
  if (editNo) {
    const idx = db.toolPurchases.findIndex(x => x.tpoNo === editNo);
    if (idx >= 0) db.toolPurchases[idx] = { ...db.toolPurchases[idx], ...payload };
    logAudit('Quản lý mua hàng', 'Sửa đơn CCDC', `Cập nhật ${tpoNo}`);
  } else {
    db.toolPurchases.unshift(payload);
    logAudit('Quản lý mua hàng', 'Tạo đơn CCDC', `Tạo ${tpoNo} - ${toolName}`);
  }
  saveDB(); closeModal(); renderMain(); showToast(`Đã lưu đơn mua công cụ dụng cụ ${tpoNo}!`, 'success');
}

function deleteTool(tpoNo) {
  db.toolPurchases = db.toolPurchases.filter(t => t.tpoNo !== tpoNo);
  logAudit('Quản lý mua hàng', 'Xóa đơn CCDC', `Xóa ${tpoNo}`);
  saveDB(); renderMain(); showToast(`Đã xóa đơn CCDC ${tpoNo}!`, 'info');
}

function receiveToolToWarehouse(tpoNo) {
  const t = db.toolPurchases.find(x => x.tpoNo === tpoNo);
  if (!t || t.status === 'Đã nhập kho') return;
  t.status = 'Đã nhập kho';

  const inv = db.inventory.find(i => i.matCode === t.toolCode);
  if (inv) {
    inv.inQty += Number(t.qty);
    inv.refDoc = `${t.tpoNo} (${t.dept})`;
  } else {
    db.inventory.unshift({
      matCode: t.toolCode, name: t.toolName, spec: `${t.category} - ${t.dept}`, unit: t.unit || 'Bộ',
      openingQty: 0, inQty: Number(t.qty), outQty: 0, unitCost: t.unitPrice,
      location: 'Kho CCDC & Vật tư phụ D1', refDoc: t.tpoNo
    });
  }

  db.inInvoices.unshift({
    invNo: 'HDV-' + Math.floor(10000 + Math.random()*90000),
    invDate: '2026-12-09', mpoNo: t.tpoNo, supplierId: t.supplierId,
    description: `Mua CCDC: ${t.qty} ${t.unit} ${t.toolName}`,
    amount: Number(t.qty) * Number(t.unitPrice), paidAmount: 0, dueDate: '2027-01-08'
  });

  logAudit('Quản lý mua hàng', 'Nhập kho CCDC', `${tpoNo} -> Nhập kho & ghi nhận công nợ AP`);
  saveDB(); renderMain(); showToast(`Đã nhập kho CCDC ${tpoNo} và ghi nhận công nợ!`, 'success');
}

function openBulkEditToolsModal() {
  const sel = getSelSet('tools');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Đơn CCDC)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Trạng thái</label>
        <select id="bet_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="">-- Giữ nguyên --</option>
          <option value="Chờ nhận hàng">Chờ nhận hàng</option>
          <option value="Đã nhập kho">Đã nhập kho</option>
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Cập nhật Bộ phận sử dụng</label><input id="bet_dept" placeholder="VD: Tổ Cắt Laser & Chấn CNC" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditTools()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditTools() {
  const sel = getSelSet('tools');
  const st = document.getElementById('bet_status').value;
  const dept = document.getElementById('bet_dept').value.trim();
  db.toolPurchases.forEach(t => {
    if (sel.has(t.tpoNo)) {
      if (st) t.status = st;
      if (dept) t.dept = dept;
    }
  });
  logAudit('Quản lý mua hàng', 'Sửa hàng loạt CCDC', `Cập nhật ${sel.size} đơn CCDC`);
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt đơn CCDC!', 'success');
}

function bulkDeleteTools() {
  const sel = getSelSet('tools');
  db.toolPurchases = db.toolPurchases.filter(t => !sel.has(t.tpoNo));
  logAudit('Quản lý mua hàng', 'Xóa hàng loạt CCDC', `Xóa ${sel.size} đơn CCDC`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các đơn CCDC đã chọn!', 'info');
}

function printPurchaseOrderA4(type, docNo) {
  const s = db.sellerInfo || DEFAULT_SELLER_INFO;
  let sup, rowsHtml = '', totalAmt = 0, refCustomerPO = '-';

  if (type === 'MAT') {
    const m = db.purchaseOrders.find(x => x.mpoNo === docNo);
    if (!m) return;
    sup = db.suppliers.find(x => x.id === m.supplierId) || { name: m.supplierId, address: '', phone: '', taxCode: '' };
    totalAmt = m.qty * m.unitPrice;
    refCustomerPO = m.linkedPoNo || '-';
    rowsHtml = `
      <tr>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">1</td>
        <td style="border:1px solid #cbd5e1;padding:8px;"><b>${m.materialCode}</b> - ${m.spec}<br><span style="font-size:11px;color:#64748b;">Quy cách: ${m.dimension || '-'}</span></td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">${m.unit}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtNum(m.qty)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtMoney(m.unitPrice)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;"><b>${fmtMoney(totalAmt)}</b></td>
      </tr>
    `;
  } else if (type === 'COM') {
    const c = db.commercialPurchases.find(x => x.cpoNo === docNo);
    if (!c) return;
    sup = db.suppliers.find(x => x.id === c.supplierId) || { name: c.supplierId, address: '', phone: '', taxCode: '' };
    totalAmt = c.qty * c.unitPrice;
    refCustomerPO = c.linkedPoNo || '-';
    rowsHtml = `
      <tr>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">1</td>
        <td style="border:1px solid #cbd5e1;padding:8px;"><b>${c.itemCode}</b> - ${c.itemName}<br><span style="font-size:11px;color:#64748b;">Hàng thương mại | Ghi chú: ${c.note || '-'}</span></td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">${c.unit}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtNum(c.qty)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtMoney(c.unitPrice)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;"><b>${fmtMoney(totalAmt)}</b></td>
      </tr>
    `;
  } else if (type === 'TOOL') {
    const t = db.toolPurchases.find(x => x.tpoNo === docNo);
    if (!t) return;
    sup = db.suppliers.find(x => x.id === t.supplierId) || { name: t.supplierId, address: '', phone: '', taxCode: '' };
    totalAmt = t.qty * t.unitPrice;
    refCustomerPO = t.dept || '-';
    rowsHtml = `
      <tr>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">1</td>
        <td style="border:1px solid #cbd5e1;padding:8px;"><b>${t.toolCode}</b> - ${t.toolName}<br><span style="font-size:11px;color:#64748b;">Phân loại: ${t.category} | Bộ phận: ${t.dept}</span></td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">${t.unit}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtNum(t.qty)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtMoney(t.unitPrice)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;"><b>${fmtMoney(totalAmt)}</b></td>
      </tr>
    `;
  } else {
    const o = db.outsourceOrders.find(x => x.opoNo === docNo);
    if (!o) return;
    sup = db.suppliers.find(x => x.id === o.supplierId) || { name: o.supplierId, address: '', phone: '', taxCode: '' };
    totalAmt = o.qty * o.unitPrice;
    refCustomerPO = `${o.customerPoNo} (${o.lineCode})`;
    rowsHtml = `
      <tr>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">1</td>
        <td style="border:1px solid #cbd5e1;padding:8px;"><b>${o.itemCode}</b> - ${o.itemName}<br><span style="font-size:11px;color:#64748b;">Nội dung gia công: ${o.processSpec}</span></td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">${o.unit}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtNum(o.qty)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;">${fmtMoney(o.unitPrice)}</td>
        <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;"><b>${fmtMoney(totalAmt)}</b></td>
      </tr>
    `;
  }

  const vatAmt = Math.round(totalAmt * 0.1);
  const grandAmt = totalAmt + vatAmt;

  const cfg = {MAT:PUR_CFG.material, COM:PUR_CFG.commercial, TOOL:PUR_CFG.tools}[type];
  const first = cfg && db[cfg.list].find(x => x[cfg.no] === docNo);
  if (first?.purchaseNo) {
    const group = db[cfg.list].filter(x => x.purchaseNo === first.purchaseNo).sort((x,y) => String(x[cfg.no]).localeCompare(String(y[cfg.no]), undefined, {numeric:true}));
    const td = 'border:1px solid #cbd5e1;padding:8px;';
    totalAmt = group.reduce((n,x) => n + x.qty * x.unitPrice, 0);
    rowsHtml = group.map((x,i) => `<tr><td style="${td}text-align:center;">${i+1}</td><td style="${td}"><b>${x.materialCode || x.itemCode || x.toolCode}</b> - ${x.spec || x.itemName || x.toolName || ''}</td><td style="${td}text-align:center;">${x.unit}</td><td style="${td}text-align:right;">${fmtNum(x.qty)}</td><td style="${td}text-align:right;">${fmtMoney(x.unitPrice)}</td><td style="${td}text-align:right;"><b>${fmtMoney(x.qty*x.unitPrice)}</b></td></tr>`).join('');
  }
  const pa = document.getElementById('print-area');
  pa.classList.remove('hidden');
  pa.innerHTML = `
    <div style="font-family:Inter,Arial,sans-serif;color:#0f172a;max-width:800px;margin:0 auto;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;border-bottom:2px solid #1e3a8a;padding-bottom:12px;margin-bottom:16px;">
        <div style="display:flex;gap:12px;align-items:center;">
          ${s.logoUrl ? `<img src="${s.logoUrl}" style="height:48px;width:auto;">` : `<div style="width:44px;height:44px;background:#1e3a8a;color:#fff;font-weight:800;display:flex;align-items:center;justify-content:center;border-radius:8px;">${s.shortName || 'CTS'}</div>`}
          <div>
            <div style="font-size:16px;font-weight:800;color:#1e3a8a;">${s.companyName}</div>
            <div style="font-size:11px;color:#475569;">MST: ${s.taxCode} • ĐC: ${s.address}</div>
            <div style="font-size:11px;color:#475569;">ĐT: ${s.phone} • Email: ${s.email}</div>
          </div>
        </div>
        <div style="text-align:right;">
          <div style="font-size:18px;font-weight:800;color:#0f172a;">ĐƠN ĐẶT HÀNG (PURCHASE ORDER)</div>
          <div style="font-size:12px;font-weight:700;color:#1e3a8a;">Số PO: ${purNoOf(docNo)}</div>
          <div style="font-size:11px;color:#64748b;">Ngày lập: 2026-12-09 • Tham chiếu: ${refCustomerPO}</div>
        </div>
      </div>

      <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:12px;margin-bottom:16px;font-size:12px;">
        <b>Nhà cung cấp / Đơn vị nhận đặt hàng:</b> ${sup.name} <br>
        <b>Địa chỉ:</b> ${sup.address || '-'} &nbsp;|&nbsp; <b>MST:</b> ${sup.taxCode || '-'} &nbsp;|&nbsp; <b>ĐT:</b> ${sup.phone || '-'}
      </div>

      <table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:14px;">
        <thead>
          <tr style="background:#1e3a8a;color:#fff;">
            <th style="border:1px solid #1e3a8a;padding:8px;width:45px;">STT</th>
            <th style="border:1px solid #1e3a8a;padding:8px;text-align:left;">Tên hàng hóa / Quy cách / Nội dung đặt hàng</th>
            <th style="border:1px solid #1e3a8a;padding:8px;width:65px;">ĐVT</th>
            <th style="border:1px solid #1e3a8a;padding:8px;width:85px;text-align:right;">Số lượng</th>
            <th style="border:1px solid #1e3a8a;padding:8px;width:115px;text-align:right;">Đơn giá</th>
            <th style="border:1px solid #1e3a8a;padding:8px;width:125px;text-align:right;">Thành tiền</th>
          </tr>
        </thead>
        <tbody>
          ${rowsHtml}
          <tr>
            <td colspan="5" style="border:1px solid #cbd5e1;padding:7px;text-align:right;"><b>Cộng tiền hàng (Chưa VAT):</b></td>
            <td style="border:1px solid #cbd5e1;padding:7px;text-align:right;"><b>${fmtMoney(totalAmt)}</b></td>
          </tr>
          <tr>
            <td colspan="5" style="border:1px solid #cbd5e1;padding:7px;text-align:right;">Thuế GTGT (VAT 10%):</td>
            <td style="border:1px solid #cbd5e1;padding:7px;text-align:right;">${fmtMoney(vatAmt)}</td>
          </tr>
          <tr style="background:#eff6ff;">
            <td colspan="5" style="border:1px solid #cbd5e1;padding:8px;text-align:right;color:#1e3a8a;"><b>TỔNG GIÁ TRỊ THANH TOÁN (ĐÃ GỒM VAT):</b></td>
            <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;color:#1e3a8a;"><b>${fmtMoney(grandAmt)}</b></td>
          </tr>
        </tbody>
      </table>

      <div style="border:1px solid #cbd5e1;border-radius:8px;padding:12px;font-size:11.5px;line-height:1.55;margin-bottom:24px;">
        <div style="font-weight:700;color:#1e3a8a;margin-bottom:4px;">ĐIỀU KHOẢN THƯƠNG MẠI & GIAO NHẬN:</div>
        <div>1. <b>Chất lượng & Chứng từ:</b> Hàng hóa phải đúng bản vẽ, quy cách kỹ thuật, kèm biên bản kiểm tra/CO/CQ nếu có.</div>
        <div>2. <b>Giao nhận:</b> Giao hàng đúng tiến độ tại địa chỉ: ${s.address}. Kèm Phiếu giao hàng & Hóa đơn GTGT hợp lệ.</div>
        <div>3. <b>Thanh toán:</b> Theo thỏa thuận công nợ (${sup.paymentTerm || 'Net 30 ngày'}) qua tài khoản: ${s.bankAccount}.</div>
      </div>

      <div style="display:flex;justify-content:space-between;text-align:center;font-size:12px;">
        <div style="width:45%;"><b>ĐẠI DIỆN NHÀ CUNG CẤP</b><br><span style="font-size:11px;color:#64748b;">(Ký, ghi rõ họ tên & đóng dấu)</span></div>
        <div style="width:45%;"><b>ĐẠI DIỆN ${s.shortName || 'CTS'}</b><br><span style="font-size:11px;color:#64748b;">(${s.representative || 'Giám đốc'})</span></div>
      </div>
    </div>
  `;
  window.print();
  setTimeout(() => { pa.classList.add('hidden'); pa.innerHTML = ''; }, 500);
}

// ============================================================================
// MODULE 08: QUẢN LÝ KHO & THIẾT BỊ (FULL ADMIN EDIT/DELETE + PAGINATION)
// ============================================================================
function renderWarehouse(container) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canEdit = isAdmin || can('warehouse', 'edit');
  const canDel = isAdmin || can('warehouse', 'del');

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">08. Quản lý Kho & Thiết bị Sản xuất</h1>
        <p class="text-xs text-slate-500">Tồn kho NVL, Hàng thương mại, CCDC & Thành phẩm tự động tính (Tồn đầu + Nhập - Xuất) và danh mục thiết bị</p>
      </div>
      <div class="flex flex-wrap gap-2">
        ${whExportButton()}
        ${warehouseSubTab === 'trade' || warehouseSubTab === 'slips' ? '' : warehouseSubTab === 'stock' ? `
          <button onclick="openStockMovementModal('IN')" class="px-3 py-1.5 bg-emerald-700 text-white text-xs font-semibold rounded-lg hover:bg-emerald-800">+ Phiếu Nhập kho</button>
          <button onclick="openStockMovementModal('OUT')" class="px-3 py-1.5 bg-amber-600 text-white text-xs font-semibold rounded-lg hover:bg-amber-700">- Phiếu Xuất kho</button>
          ${(isAdmin || can('warehouse', 'add')) ? `<button onclick="openInventoryItemModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Thêm Mã kho</button>` : ''}
        ` : `
          <button onclick="openEquipmentModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Thêm Máy móc / Thiết bị</button>
        `}
      </div>
    </div>

    <div class="flex gap-2 border-b border-slate-200 mb-4">
      <button onclick="warehouseSubTab='stock'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${warehouseSubTab==='stock' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">1. Tồn kho NVL & Thành phẩm (${db.inventory.length})</button>
      <button onclick="warehouseSubTab='trade'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 ${warehouseSubTab==='trade'?'border-blue-800 text-blue-800':'border-transparent text-slate-500'}">Kho hàng thương mại ${(() => { const n = tmIncomingRows().filter(t => t.receivedQty < t.qty).length; return n ? `<span class="ml-1 px-1.5 rounded-full bg-amber-500 text-white text-[10px]">${n} chờ về</span>` : ''; })()}</button>
      <button onclick="warehouseSubTab='equipment'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${warehouseSubTab==='equipment' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">2. Máy móc & Thiết bị sản xuất (${db.equipment.length})</button>
      <button onclick="warehouseSubTab='slips'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${warehouseSubTab==='slips' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">3. Lịch sử Phiếu Nhập / Xuất kho (${(db.stockSlips || []).length})</button>
    </div>

    <div id="warehouseSubContainer"></div>
  `;

  const sub = document.getElementById('warehouseSubContainer');
  if (warehouseSubTab === 'trade') {
    sub.innerHTML = tradeStockHtml().replace('</div></div>', '</div></div>' + tmIncomingHtml());
  } else if (warehouseSubTab === 'slips') {
    renderWhSlips(sub);
  } else if (warehouseSubTab === 'stock') {
    const meta = getPaginatedData('wh_stock', db.inventory.filter(whMatchItem));
    const sel = getSelSet('inventory');
    const allIds = meta.pagedItems.map(i => i.matCode);
    sub.innerHTML = `
      ${whFilterBarHtml()}
      ${renderBulkToolbar('inventory', 'warehouse', 'openBulkEditInventoryModal', 'bulkDeleteInventory')}
      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('inventory', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
                <th>Mã Kho</th>
                <th>Tên Vật tư / Thành phẩm</th>
                <th>Quy cách</th>
                <th>Nhà cung cấp</th>
                <th>ĐVT</th>
                <th class="text-right">Tồn đầu</th>
                <th class="text-right text-emerald-700">Nhập</th>
                <th class="text-right text-amber-700">Xuất</th>
                <th class="text-right text-blue-800">Tồn cuối</th>
                <th class="text-right">Đơn giá</th>
                <th class="text-right">Giá trị tồn</th>
                <th>Vị trí / Chứng từ</th>
                ${(canEdit || canDel) ? `<th class="text-right">Thao tác</th>` : ''}
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.length === 0 ? `<tr><td colspan="14" class="text-center py-6 text-xs text-slate-500">Không có mã kho nào khớp bộ lọc.</td></tr>` : ''}
              ${meta.pagedItems.map(i => {
                const closing = Number(i.openingQty) + Number(i.inQty) - Number(i.outQty);
                const val = closing * Number(i.unitCost || 0);
                return `
                  <tr class="${sel.has(i.matCode)?'row-selected':''}">
                    <td><input type="checkbox" ${sel.has(i.matCode)?'checked':''} onchange="toggleRowSelect('inventory','${i.matCode}',event)"></td>
                    <td class="font-bold text-blue-800">${i.matCode}</td>
                    <td class="font-semibold">${i.name}</td>
                    <td class="text-xs text-slate-500">${i.spec}</td>
                    <td class="text-xs max-w-[160px]">${(() => { const n = whSuppliersOf(i.matCode); return n.length ? `<span title="${accEsc(n.join('; '))}" class="block truncate">${accEsc(n.join('; '))}</span>` : '<span class="text-slate-300">—</span>'; })()}</td>
                    <td>${i.unit}</td>
                    <td class="text-right">${fmtNum(i.openingQty)}</td>
                    <td class="text-right text-emerald-700 font-semibold">+${fmtNum(i.inQty)}</td>
                    <td class="text-right text-amber-700 font-semibold">-${fmtNum(i.outQty)}</td>
                    <td class="text-right font-bold text-blue-900">${fmtNum(closing)}</td>
                    <td class="text-right">${fmtMoney(i.unitCost)}</td>
                    <td class="text-right font-bold">${fmtMoney(val)}</td>
                    <td><div class="text-xs font-medium">${i.location}</div><div class="text-[10px] text-slate-400">${i.refDoc || '-'}</div></td>
                    ${(canEdit || canDel) ? `
                      <td class="text-right space-x-1 whitespace-nowrap">
                        ${canEdit ? `<button onclick="openInventoryItemModal('${i.matCode}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                        ${canDel ? `<button onclick="deleteInventoryItem('${i.matCode}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                      </td>
                    ` : ''}
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('wh_stock', meta)}
      </div>
    `;
  } else {
    const meta = getPaginatedData('wh_equip', db.equipment);
    const sel = getSelSet('equipment');
    const allIds = meta.pagedItems.map(eq => eq.eqCode);
    sub.innerHTML = `
      ${renderBulkToolbar('equipment', 'warehouse', 'openBulkEditEquipmentModal', 'bulkDeleteEquipment')}
      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('equipment', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
                <th>Mã TB</th>
                <th>Tên Máy móc / Thiết bị</th>
                <th>Loại thiết bị</th>
                <th>Ngày mua</th>
                <th>Đơn vị bán / Hóa đơn</th>
                <th class="text-right">Nguyên giá</th>
                <th>Trạng thái</th>
                <th class="text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.map(eq => `
                <tr class="${sel.has(eq.eqCode)?'row-selected':''}">
                  <td><input type="checkbox" ${sel.has(eq.eqCode)?'checked':''} onchange="toggleRowSelect('equipment','${eq.eqCode}',event)"></td>
                  <td class="font-bold text-blue-800">${eq.eqCode}</td>
                  <td class="font-semibold text-slate-900">${eq.name}</td>
                  <td>${eq.type}</td>
                  <td>${eq.buyDate}</td>
                  <td><div>${eq.vendor}</div><div class="text-[11px] text-slate-500 font-mono">HĐ: ${eq.invoiceNo}</div></td>
                  <td class="text-right font-bold text-slate-900">${fmtMoney(eq.cost)}</td>
                  <td><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${eq.status==='Đang hoạt động'?'bg-emerald-100 text-emerald-800':'bg-amber-100 text-amber-800'}">${eq.status}</span></td>
                  <td class="text-right space-x-1 whitespace-nowrap">
                    <button onclick="openEquipmentModal('${eq.eqCode}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold">Sửa</button>
                    <button onclick="deleteEquipment('${eq.eqCode}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold">Xóa</button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('wh_equip', meta)}
      </div>
    `;
  }
}

function openInventoryItemModal(editCode = null) {
  const it = editCode ? db.inventory.find(x => x.matCode === editCode) : null;
  openModal(it ? `Sửa Mã Tồn Kho (${it.matCode})` : 'Thêm Mã Tồn Kho Mới', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Mã Kho *</label><input id="iv_code" value="${it ? it.matCode : 'VL-NEW-01'}" ${it?'readonly':''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${it?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Đơn vị tính</label><input id="iv_unit" value="${it ? it.unit : 'Tấm'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Tên Vật tư / Thành phẩm *</label><input id="iv_name" value="${it ? it.name : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Quy cách</label><input id="iv_spec" value="${it ? it.spec : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Tồn đầu kỳ</label><input id="iv_open" type="number" value="${it ? it.openingQty : 0}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Tổng Nhập</label><input id="iv_in" type="number" value="${it ? it.inQty : 0}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Tổng Xuất</label><input id="iv_out" type="number" value="${it ? it.outQty : 0}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Đơn giá tồn (VNĐ)</label><input id="iv_cost" type="number" value="${it ? it.unitCost : 0}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Vị trí kho</label><input id="iv_loc" value="${it ? it.location : 'Kho NVL A1'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Chứng từ tham chiếu</label><input id="iv_ref" value="${it ? (it.refDoc || '') : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveInventoryItem(${it ? `'${it.matCode}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Mã Kho</button>
  `);
}

function saveInventoryItem(editCode) {
  const matCode = document.getElementById('iv_code').value.trim();
  const name = document.getElementById('iv_name').value.trim();
  if (!matCode || !name) { showToast('Vui lòng nhập Mã kho và Tên vật tư!', 'error'); return; }
  const payload = {
    matCode,
    name,
    spec: document.getElementById('iv_spec').value.trim(),
    unit: document.getElementById('iv_unit').value.trim() || 'Cái',
    openingQty: Number(document.getElementById('iv_open').value) || 0,
    inQty: Number(document.getElementById('iv_in').value) || 0,
    outQty: Number(document.getElementById('iv_out').value) || 0,
    unitCost: Number(document.getElementById('iv_cost').value) || 0,
    location: document.getElementById('iv_loc').value.trim(),
    refDoc: document.getElementById('iv_ref').value.trim()
  };
  if (editCode) {
    const idx = db.inventory.findIndex(x => x.matCode === editCode);
    if (idx >= 0) db.inventory[idx] = payload;
    logAudit('Quản lý kho', 'Sửa mã tồn kho', `Cập nhật ${matCode} - ${name}`);
  } else {
    db.inventory.unshift(payload);
    logAudit('Quản lý kho', 'Thêm mã tồn kho', `Thêm ${matCode} - ${name}`);
  }
  saveDB(); closeModal(); renderMain(); showToast('Đã lưu thông tin tồn kho!', 'success');
}

function deleteInventoryItem(matCode) {
  db.inventory = db.inventory.filter(i => i.matCode !== matCode);
  logAudit('Quản lý kho', 'Xóa mã tồn kho', `Xóa ${matCode}`);
  saveDB(); renderMain(); showToast(`Đã xóa mã kho ${matCode}!`, 'info');
}

function openBulkEditInventoryModal() {
  const sel = getSelSet('inventory');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Mã tồn kho)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Vị trí kho mới</label><input id="bei_loc" placeholder="VD: Kho Thành Phẩm C1" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditInventory()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditInventory() {
  const sel = getSelSet('inventory');
  const loc = document.getElementById('bei_loc').value.trim();
  if (loc) {
    db.inventory.forEach(i => { if (sel.has(i.matCode)) i.location = loc; });
    logAudit('Quản lý kho', 'Sửa hàng loạt tồn kho', `Cập nhật vị trí kho cho ${sel.size} mã`);
  }
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt vị trí kho!', 'success');
}

function bulkDeleteInventory() {
  const sel = getSelSet('inventory');
  db.inventory = db.inventory.filter(i => !sel.has(i.matCode));
  logAudit('Quản lý kho', 'Xóa hàng loạt', `Xóa ${sel.size} mã tồn kho`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các mã tồn kho đã chọn!', 'info');
}

function openBulkEditEquipmentModal() {
  const sel = getSelSet('equipment');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Thiết bị)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Trạng thái hoạt động</label>
        <select id="beeq_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="">-- Giữ nguyên --</option>
          <option value="Đang hoạt động">Đang hoạt động</option>
          <option value="Bảo trì định kỳ">Bảo trì định kỳ</option>
          <option value="Ngừng hoạt động">Ngừng hoạt động</option>
        </select>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditEquipment()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditEquipment() {
  const sel = getSelSet('equipment');
  const st = document.getElementById('beeq_status').value;
  if (st) {
    db.equipment.forEach(eq => { if (sel.has(eq.eqCode)) eq.status = st; });
    logAudit('Quản lý kho & Thiết bị', 'Sửa hàng loạt thiết bị', `Cập nhật trạng thái ${sel.size} thiết bị`);
  }
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt thiết bị!', 'success');
}

function bulkDeleteEquipment() {
  const sel = getSelSet('equipment');
  db.equipment = db.equipment.filter(eq => !sel.has(eq.eqCode));
  logAudit('Quản lý kho & Thiết bị', 'Xóa hàng loạt thiết bị', `Xóa ${sel.size} thiết bị`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các thiết bị đã chọn!', 'info');
}

function openEquipmentModal(eqCode = null) {
  const eq = eqCode ? db.equipment.find(x => x.eqCode === eqCode) : null;
  const nextCode = 'TB-' + String(db.equipment.length + 1).padStart(3, '0');
  openModal(eq ? `Sửa Máy móc / Thiết bị (${eq.eqCode})` : 'Thêm Máy móc / Thiết bị Sản xuất', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Mã thiết bị</label><input id="eq_code" value="${eq ? eq.eqCode : nextCode}" ${eq?'readonly':''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${eq?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Loại thiết bị</label><input id="eq_type" value="${eq ? eq.type : 'Máy cắt Laser / Chấn CNC'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Tên Máy móc / Thiết bị *</label><input id="eq_name" value="${eq ? eq.name : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
      <div><label class="block font-semibold mb-1">Ngày mua</label><input id="eq_date" type="date" value="${eq ? eq.buyDate : '2026-12-09'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Số Hóa đơn mua</label><input id="eq_inv" value="${eq ? eq.invoiceNo : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono"></div>
      <div><label class="block font-semibold mb-1">Đơn vị bán / Nhà cung cấp</label><input id="eq_vendor" value="${eq ? eq.vendor : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Nguyên giá (VNĐ)</label><input id="eq_cost" type="number" value="${eq ? eq.cost : 500000000}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Trạng thái</label>
        <select id="eq_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="Đang hoạt động" ${eq?.status==='Đang hoạt động'?'selected':''}>Đang hoạt động</option>
          <option value="Bảo trì định kỳ" ${eq?.status==='Bảo trì định kỳ'?'selected':''}>Bảo trì định kỳ</option>
          <option value="Ngừng hoạt động" ${eq?.status==='Ngừng hoạt động'?'selected':''}>Ngừng hoạt động</option>
        </select>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveEquipment(${eq ? `'${eq.eqCode}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Thiết bị</button>
  `);
}

function saveEquipment(editCode) {
  const eqCode = document.getElementById('eq_code').value.trim();
  const name = document.getElementById('eq_name').value.trim();
  if (!eqCode || !name) { showToast('Vui lòng nhập Mã và Tên thiết bị!', 'error'); return; }
  const payload = {
    eqCode,
    name,
    type: document.getElementById('eq_type').value.trim(),
    buyDate: document.getElementById('eq_date').value,
    invoiceNo: document.getElementById('eq_inv').value.trim(),
    vendor: document.getElementById('eq_vendor').value.trim(),
    cost: Number(document.getElementById('eq_cost').value) || 0,
    status: document.getElementById('eq_status').value
  };
  if (editCode) {
    const idx = db.equipment.findIndex(x => x.eqCode === editCode);
    if (idx >= 0) db.equipment[idx] = payload;
    logAudit('Quản lý kho & Thiết bị', 'Sửa thiết bị', `Cập nhật ${eqCode} - ${name}`);
  } else {
    db.equipment.unshift(payload);
    logAudit('Quản lý kho & Thiết bị', 'Thêm thiết bị', `Thêm ${eqCode} - ${name}`);
  }
  saveDB(); closeModal(); renderMain(); showToast('Đã lưu thông tin máy móc thiết bị!', 'success');
}

function deleteEquipment(eqCode) {
  db.equipment = db.equipment.filter(x => x.eqCode !== eqCode);
  logAudit('Quản lý kho & Thiết bị', 'Xóa thiết bị', `Xóa thiết bị ${eqCode}`);
  saveDB(); renderMain(); showToast(`Đã xóa thiết bị ${eqCode}!`, 'info');
}




// ============================================================================
// BỔ SUNG: KHO (bộ lọc, phiếu nhập/xuất nhiều mã, lịch sử phiếu), CHI PHÍ MUA THEO PO, XUẤT EXCEL
// ============================================================================
let whFilters = { code: '', name: '', supplier: '' };
let whSlipFilters = { type: 'ALL', slipNo: '', item: '', ref: '', from: '', to: '' };
let whSlip = { mode: 'OUT', no: '', date: '', ref: '', receiver: '', note: '', rows: [] };

function whSuppliersOf(matCode) {
  const ids = new Set();
  (db.purchaseOrders || []).forEach(x => { if (x.materialCode === matCode && x.supplierId) ids.add(x.supplierId); });
  (db.commercialPurchases || []).forEach(x => { if (x.itemCode === matCode && x.supplierId) ids.add(x.supplierId); });
  (db.toolPurchases || []).forEach(x => { if (x.toolCode === matCode && x.supplierId) ids.add(x.supplierId); });
  return [...ids].map(id => db.suppliers.find(s => s.id === id)?.name || id);
}
function whMatchItem(i) {
  const f = whFilters, has = (a, b) => !b.trim() || String(a || '').toLowerCase().includes(b.trim().toLowerCase());
  if (!has(i.matCode, f.code)) return false;
  if (!has((i.name || '') + ' ' + (i.spec || ''), f.name)) return false;
  if (f.supplier.trim() && !whSuppliersOf(i.matCode).some(n => has(n, f.supplier))) return false;
  return true;
}
function whSet(key, val, inputId) {
  whFilters[key] = val;
  ['wh_stock'].forEach(k => { if (paginationState[k]) paginationState[k].page = 1; });
  renderMain();
  const inp = inputId ? document.getElementById(inputId) : null;
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function whFilterBarHtml() {
  const f = whFilters, has = !!(f.code.trim() || f.name.trim() || f.supplier.trim());
  const inp = (key, id, label, ph) => `<div><label class="block font-semibold text-slate-600 mb-1">${label}</label><input id="${id}" value="${accEsc(f[key])}" oninput="whSet('${key}', this.value, '${id}')" placeholder="${ph}" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white focus:outline-none focus:border-blue-600"></div>`;
  return `<div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200"><div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 items-end text-xs">
    ${inp('code', 'whf_code', 'Lọc theo Mã hàng', 'VD: VL-SPCC-2.0')}
    ${inp('name', 'whf_name', 'Lọc theo Tên hàng / Quy cách', 'VD: Thép tấm SPCC')}
    ${inp('supplier', 'whf_sup', 'Lọc theo Nhà cung cấp', 'VD: Công ty CP Thép...')}
    <div class="flex items-center gap-2">${has ? `<button onclick="whFilters={code:'',name:'',supplier:''}; renderMain()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100">Xóa lọc</button>` : ''}</div>
  </div></div>`;
}
function whExportButton() {
  return `<button onclick="whExport()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📥 Xuất Excel</button>`;
}
function whExport() {
  const tab = warehouseSubTab;
  if (tab === 'stock') {
    const rows = db.inventory.filter(whMatchItem).map(i => { const c = Number(i.openingQty) + Number(i.inQty) - Number(i.outQty); return [i.matCode, i.name, i.spec, whSuppliersOf(i.matCode).join('; '), i.unit, i.openingQty, i.inQty, i.outQty, c, i.unitCost, c * Number(i.unitCost || 0), i.location, i.refDoc || '']; });
    if (!rows.length) { showToast('Không có dữ liệu để xuất theo bộ lọc!', 'error'); return; }
    exportExcelXLSX('CTS_Ton_Kho.xlsx', 'TonKho', ['Mã kho', 'Tên vật tư / thành phẩm', 'Quy cách', 'Nhà cung cấp', 'ĐVT', 'Tồn đầu', 'Nhập', 'Xuất', 'Tồn cuối', 'Đơn giá', 'Giá trị tồn', 'Vị trí', 'Chứng từ'], rows);
  } else if (tab === 'trade') {
    const rows = getTradeStock().filter(whMatchItem).map(x => [x.matCode, x.name, whSuppliersOf(x.matCode).join('; '), x.stock, x.waiting, x.free]);
    if (!rows.length) { showToast('Không có dữ liệu để xuất theo bộ lọc!', 'error'); return; }
    exportExcelXLSX('CTS_Kho_Hang_Thuong_Mai.xlsx', 'KhoThuongMai', ['Mã hàng', 'Tên hàng', 'Nhà cung cấp', 'Tồn kho', 'Chờ giao', 'Còn xuất được'], rows);
  } else if (tab === 'equipment') {
    if (!db.equipment.length) { showToast('Chưa có thiết bị để xuất!', 'error'); return; }
    exportExcelXLSX('CTS_May_Moc_Thiet_Bi.xlsx', 'ThietBi', ['Mã TB', 'Tên thiết bị', 'Loại', 'Ngày mua', 'Đơn vị bán', 'Số hóa đơn', 'Nguyên giá', 'Trạng thái'], db.equipment.map(e => [e.eqCode, e.name, e.type, e.buyDate, e.vendor, e.invoiceNo, e.cost, e.status]));
  } else {
    whExportSlips();
  }
}

// ---- Phiếu nhập / xuất kho nhiều mã hàng ----
function whNextSlipNo(mode) {
  const pre = mode === 'IN' ? 'PNK-2026-' : 'PXK-2026-';
  let i = 1, no;
  do { no = pre + String(i++).padStart(3, '0'); } while ((db.stockSlips || []).some(s => s.slipNo === no));
  return no;
}
function openStockMovementModal(mode) {
  whSlip = { mode, no: whNextSlipNo(mode), date: new Date().toLocaleDateString('en-CA'), ref: '', receiver: '', note: '', rows: [{ code: '', qty: '' }] };
  whRenderSlipModal();
}
function whItemStock(code) { const i = db.inventory.find(x => x.matCode === code); return i ? Number(i.openingQty) + Number(i.inQty) - Number(i.outQty) : 0; }
function whResolveCode(v) {
  v = String(v || '').trim(); if (!v) return '';
  const ex = db.inventory.find(i => i.matCode.toLowerCase() === v.toLowerCase()); if (ex) return ex.matCode;
  const part = v.split(' — ')[0].trim().toLowerCase();
  const ex2 = db.inventory.find(i => i.matCode.toLowerCase() === part); if (ex2) return ex2.matCode;
  const m = db.inventory.filter(i => (i.matCode + ' ' + i.name + ' ' + (i.spec || '')).toLowerCase().includes(v.toLowerCase()));
  return m.length === 1 ? m[0].matCode : '';
}
function whSlipSet(key, val) { whSlip[key] = val; }
function whSlipSetCode(i, val) { const c = whResolveCode(val); whSlip.rows[i].code = c; if (!c && val.trim()) showToast('Không tìm thấy mã hàng "' + val + '" trong kho!', 'error'); whRenderSlipModal(); }
function whSlipSetQty(i, val) {
  whSlip.rows[i].qty = val;
  const r = whSlip.rows[i], el = document.getElementById('whs_after_' + i);
  if (el && r.code) {
    const left = whItemStock(r.code) + (whSlip.mode === 'IN' ? 1 : -1) * (Number(val) || 0);
    el.textContent = fmtNum(left); el.className = 'font-bold ' + (left < 0 ? 'text-rose-700' : 'text-blue-900');
  }
}
function whSlipAddRow() { whSlip.rows.push({ code: '', qty: '' }); whRenderSlipModal(); }
function whSlipDelRow(i) { whSlip.rows.splice(i, 1); if (!whSlip.rows.length) whSlip.rows.push({ code: '', qty: '' }); whRenderSlipModal(); }
function whRenderSlipModal() {
  const isIn = whSlip.mode === 'IN', s = whSlip;
  const cls = 'w-full border border-slate-300 rounded-lg px-3 py-1.5';
  openModal(isIn ? 'Lập Phiếu Nhập kho (nhiều mã hàng)' : 'Lập Phiếu Xuất kho (nhiều mã hàng)', `
    <div class="space-y-3 text-xs">
      <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
        <label><span class="block font-semibold mb-1">Số phiếu <span class="text-rose-600">*</span></span><input value="${accEsc(s.no)}" oninput="whSlipSet('no', this.value)" class="${cls} font-mono font-bold text-blue-800"></label>
        <label><span class="block font-semibold mb-1">Ngày ${isIn ? 'nhập' : 'xuất'} <span class="text-rose-600">*</span></span><input type="date" value="${accEsc(s.date)}" onchange="whSlipSet('date', this.value)" class="${cls}"></label>
        <label><span class="block font-semibold mb-1">PO / Lệnh SX tham chiếu</span><input value="${accEsc(s.ref)}" oninput="whSlipSet('ref', this.value)" placeholder="VD: PO-2026-015 / LSX-2026-041" class="${cls}"></label>
        <label><span class="block font-semibold mb-1">${isIn ? 'Người giao / NCC' : 'Người nhận / Bộ phận nhận'}</span><input value="${accEsc(s.receiver)}" oninput="whSlipSet('receiver', this.value)" class="${cls}"></label>
        <label class="md:col-span-2"><span class="block font-semibold mb-1">Ghi chú</span><input value="${accEsc(s.note)}" oninput="whSlipSet('note', this.value)" class="${cls}"></label>
      </div>
      <datalist id="whs_items">${db.inventory.map(i => `<option value="${accEsc(i.matCode)}">${accEsc(i.name)} (Tồn: ${fmtNum(whItemStock(i.matCode))} ${accEsc(i.unit)})</option>`).join('')}</datalist>
      <div class="overflow-x-auto"><table class="w-full table-dense text-left">
        <thead><tr><th class="w-8">#</th><th>Mã hàng (gõ mã hoặc tên để tìm)</th><th>Tên vật tư</th><th>ĐVT</th><th class="text-right">Tồn hiện tại</th><th class="text-right w-28">SL ${isIn ? 'nhập' : 'xuất'} *</th><th class="text-right">Tồn sau ${isIn ? 'nhập' : 'xuất'}</th><th></th></tr></thead>
        <tbody>
          ${s.rows.map((r, i) => {
    const it = db.inventory.find(x => x.matCode === r.code), st = it ? whItemStock(r.code) : 0;
    const after = st + (isIn ? 1 : -1) * (Number(r.qty) || 0);
    return `<tr>
            <td>${i + 1}</td>
            <td><input list="whs_items" value="${accEsc(r.code)}" onchange="whSlipSetCode(${i}, this.value)" placeholder="Chọn / gõ mã hàng..." class="${cls} font-bold text-blue-800 min-w-[170px]"></td>
            <td class="max-w-[200px]">${it ? accEsc(it.name) : '<span class="text-slate-400">—</span>'}${it && it.spec ? `<div class="text-[10px] text-slate-400">${accEsc(it.spec)}</div>` : ''}</td>
            <td>${it ? accEsc(it.unit) : ''}</td>
            <td class="text-right">${it ? fmtNum(st) : ''}</td>
            <td class="text-right"><input type="number" min="0" step="any" value="${accEsc(r.qty)}" oninput="whSlipSetQty(${i}, this.value)" class="w-24 border border-amber-300 rounded px-2 py-1 text-right font-bold"></td>
            <td class="text-right">${it ? `<span id="whs_after_${i}" class="font-bold ${after < 0 ? 'text-rose-700' : 'text-blue-900'}">${fmtNum(after)}</span>` : ''}</td>
            <td class="text-right"><button onclick="whSlipDelRow(${i})" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-[11px] font-semibold">Xóa</button></td></tr>`;
  }).join('')}
        </tbody></table></div>
      <button onclick="whSlipAddRow()" class="px-3 py-1.5 border border-slate-300 rounded-lg font-semibold hover:bg-slate-50">+ Thêm mã hàng</button>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveStockMovement()" class="px-4 py-1.5 ${isIn ? 'bg-emerald-700' : 'bg-amber-600'} text-white rounded-lg text-xs font-semibold">Xác nhận ${isIn ? 'Nhập kho' : 'Xuất kho'}</button>
  `);
}
function saveStockMovement() {
  const s = whSlip, isIn = s.mode === 'IN';
  const no = s.no.trim();
  if (!no) { showToast('Vui lòng nhập Số phiếu!', 'error'); return; }
  if (!s.date) { showToast('Vui lòng chọn ngày!', 'error'); return; }
  if ((db.stockSlips || []).some(x => x.slipNo === no)) { showToast(`Số phiếu ${no} đã tồn tại!`, 'error'); return; }
  const rows = s.rows.filter(r => String(r.code).trim() || Number(r.qty) > 0);
  if (!rows.length) { showToast('Phiếu chưa có mã hàng nào!', 'error'); return; }
  const sum = {};
  for (const r of rows) {
    if (!r.code || !db.inventory.some(i => i.matCode === r.code)) { showToast('Có dòng chưa chọn mã hàng hợp lệ!', 'error'); return; }
    if (!(Number(r.qty) > 0)) { showToast(`Mã ${r.code}: số lượng phải lớn hơn 0!`, 'error'); return; }
    sum[r.code] = (sum[r.code] || 0) + Number(r.qty);
  }
  if (!isIn) for (const code of Object.keys(sum)) {
    if (sum[code] > whItemStock(code)) { showToast(`Mã ${code}: xuất ${fmtNum(sum[code])} vượt tồn kho hiện tại (${fmtNum(whItemStock(code))})!`, 'error'); return; }
  }
  const lines = Object.keys(sum).map(code => { const it = db.inventory.find(i => i.matCode === code); return { matCode: code, name: it.name, unit: it.unit, qty: sum[code], unitCost: Number(it.unitCost || 0) }; });
  lines.forEach(l => { const it = db.inventory.find(i => i.matCode === l.matCode); if (isIn) it.inQty = Number(it.inQty) + l.qty; else it.outQty = Number(it.outQty) + l.qty; it.refDoc = s.ref.trim() || no; });
  if (!Array.isArray(db.stockSlips)) db.stockSlips = [];
  db.stockSlips.unshift({ id: 'SL' + Date.now().toString(36), slipNo: no, type: s.mode, date: s.date, ref: s.ref.trim(), receiver: s.receiver.trim(), note: s.note.trim(), user: getCurrentUser()?.name || '', time: new Date().toISOString().slice(0, 19).replace('T', ' '), lines });
  logAudit('Quản lý kho', isIn ? 'Phiếu nhập kho' : 'Phiếu xuất kho', `${no}: ${lines.map(l => l.matCode + ' x' + l.qty).join('; ')}${s.ref ? ' (' + s.ref + ')' : ''}`);
  saveDB(); closeModal(); renderMain();
  showToast(`Đã lập phiếu ${no} (${lines.length} mã hàng) và cập nhật tồn kho!`, 'success');
}
function whSlipValue(s) { return s.lines.reduce((a, l) => a + l.qty * l.unitCost, 0); }
function whSlipMatch(s) {
  const f = whSlipFilters, has = (a, b) => !b.trim() || String(a || '').toLowerCase().includes(b.trim().toLowerCase());
  if (f.type !== 'ALL' && s.type !== f.type) return false;
  if (!has(s.slipNo, f.slipNo)) return false;
  if (f.item.trim() && !s.lines.some(l => has(l.matCode, f.item) || has(l.name, f.item))) return false;
  if (f.ref.trim() && !(has(s.ref, f.ref) || has(s.receiver, f.ref) || has(s.note, f.ref))) return false;
  if (f.from && s.date < f.from) return false;
  if (f.to && s.date > f.to) return false;
  return true;
}
function whSlipFilter(key, val, inputId) {
  whSlipFilters[key] = val;
  if (paginationState.wh_slips) paginationState.wh_slips.page = 1;
  renderMain();
  const inp = inputId ? document.getElementById(inputId) : null;
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function renderWhSlips(sub) {
  const f = whSlipFilters, isAdmin = getCurrentUser()?.role === 'Admin', canDel = isAdmin || can('warehouse', 'del');
  const list = (db.stockSlips || []).filter(whSlipMatch);
  const meta = getPaginatedData('wh_slips', list);
  const has = f.type !== 'ALL' || f.slipNo || f.item || f.ref || f.from || f.to;
  const inp = (key, id, label, ph) => `<div><label class="block font-semibold text-slate-600 mb-1">${label}</label><input id="${id}" value="${accEsc(f[key])}" oninput="whSlipFilter('${key}', this.value, '${id}')" placeholder="${ph}" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white"></div>`;
  sub.innerHTML = `
    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200"><div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 items-end text-xs">
      <div><label class="block font-semibold text-slate-600 mb-1">Loại phiếu</label><select onchange="whSlipFilter('type', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">${[['ALL', 'Tất cả'], ['OUT', 'Phiếu xuất kho'], ['IN', 'Phiếu nhập kho']].map(([v, l]) => `<option value="${v}" ${f.type === v ? 'selected' : ''}>${l}</option>`).join('')}</select></div>
      ${inp('slipNo', 'whsf_no', 'Số phiếu', 'VD: PXK-2026-001')}
      ${inp('item', 'whsf_item', 'Mã hàng / Tên hàng', 'VD: VL-SPCC')}
      ${inp('ref', 'whsf_ref', 'PO / LSX / Người nhận', 'VD: PO-2026-015')}
      <div><label class="block font-semibold text-slate-600 mb-1">Từ ngày</label><input type="date" value="${accEsc(f.from)}" onchange="whSlipFilter('from', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white"></div>
      <div><label class="block font-semibold text-slate-600 mb-1">Đến ngày</label><input type="date" value="${accEsc(f.to)}" onchange="whSlipFilter('to', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white"></div>
    </div>${has ? `<div class="mt-2"><button onclick="whSlipFilters={type:'ALL',slipNo:'',item:'',ref:'',from:'',to:''}; renderMain()" class="px-3 py-1 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg text-xs font-semibold">Xóa lọc</button> <span class="text-[11px] text-slate-500">Khớp ${list.length} phiếu</span></div>` : ''}</div>
    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden"><div class="overflow-x-auto"><table class="w-full table-dense text-left">
      <thead><tr><th>Ngày</th><th>Số phiếu</th><th>Loại</th><th>PO / LSX tham chiếu</th><th>Người nhận / giao</th><th>Mã hàng trên phiếu</th><th class="text-right">Giá trị</th><th>Người lập</th><th class="text-right">Thao tác</th></tr></thead>
      <tbody>${meta.pagedItems.length === 0 ? `<tr><td colspan="9" class="text-center py-6 text-xs text-slate-500">Chưa có phiếu nhập / xuất kho nào${has ? ' khớp bộ lọc' : ''}. Phiếu lập ở tab 1 sẽ được lưu tại đây.</td></tr>` : meta.pagedItems.map(s => `
        <tr><td class="whitespace-nowrap">${accEsc(s.date)}</td><td class="font-mono font-bold text-blue-800">${accEsc(s.slipNo)}</td>
        <td><span class="px-2 py-0.5 rounded border text-[11px] font-semibold ${s.type === 'IN' ? 'bg-emerald-50 text-emerald-800 border-emerald-200' : 'bg-amber-50 text-amber-800 border-amber-200'}">${s.type === 'IN' ? 'Nhập kho' : 'Xuất kho'}</span></td>
        <td class="text-xs">${accEsc(s.ref || '-')}</td><td class="text-xs">${accEsc(s.receiver || '-')}</td>
        <td><div class="flex flex-wrap gap-1">${s.lines.map(l => `<span class="px-1.5 py-0.5 rounded bg-slate-100 border border-slate-200 text-[11px] whitespace-nowrap"><b class="text-indigo-700">${accEsc(l.matCode)}</b> × ${fmtNum(l.qty)} ${accEsc(l.unit)}</span>`).join('')}</div></td>
        <td class="text-right font-semibold">${fmtMoney(whSlipValue(s))}</td><td class="text-xs">${accEsc(s.user)}</td>
        <td class="text-right space-x-1 whitespace-nowrap"><button onclick="whViewSlip('${accJs(s.id)}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Xem</button>
        ${canDel ? `<button onclick="whCancelSlip('${accJs(s.id)}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Hủy phiếu</button>` : ''}</td></tr>`).join('')}
      </tbody></table></div>${renderPaginationFooter('wh_slips', meta)}</div>`;
}
function whViewSlip(id) {
  const s = (db.stockSlips || []).find(x => x.id === id); if (!s) return;
  openModal(`${s.type === 'IN' ? 'Phiếu Nhập kho' : 'Phiếu Xuất kho'} ${s.slipNo}`, `
    <div class="space-y-3 text-xs">
      <div class="grid grid-cols-2 gap-2"><div>Ngày: <b>${accEsc(s.date)}</b></div><div>Người lập: <b>${accEsc(s.user)}</b></div><div>PO / LSX: <b>${accEsc(s.ref || '-')}</b></div><div>${s.type === 'IN' ? 'Người giao' : 'Người nhận'}: <b>${accEsc(s.receiver || '-')}</b></div><div class="col-span-2">Ghi chú: ${accEsc(s.note || '-')}</div></div>
      <table class="w-full table-dense text-left"><thead><tr><th>#</th><th>Mã hàng</th><th>Tên vật tư</th><th>ĐVT</th><th class="text-right">Số lượng</th><th class="text-right">Đơn giá</th><th class="text-right">Thành tiền</th></tr></thead><tbody>
      ${s.lines.map((l, i) => `<tr><td>${i + 1}</td><td class="font-bold text-blue-800">${accEsc(l.matCode)}</td><td>${accEsc(l.name)}</td><td>${accEsc(l.unit)}</td><td class="text-right font-bold">${fmtNum(l.qty)}</td><td class="text-right">${fmtMoney(l.unitCost)}</td><td class="text-right">${fmtMoney(l.qty * l.unitCost)}</td></tr>`).join('')}
      <tr><td colspan="6" class="text-right font-bold">Tổng giá trị</td><td class="text-right font-bold text-blue-900">${fmtMoney(whSlipValue(s))}</td></tr></tbody></table>
    </div>`, `<button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Đóng</button>`);
}
function whCancelSlip(id) {
  const s = (db.stockSlips || []).find(x => x.id === id); if (!s) return;
  if (s.type === 'IN') for (const l of s.lines) { if (whItemStock(l.matCode) < l.qty) { showToast(`Không thể hủy: tồn ${l.matCode} hiện không đủ để hoàn lại phiếu nhập!`, 'error'); return; } }
  s.lines.forEach(l => { const it = db.inventory.find(i => i.matCode === l.matCode); if (!it) return; if (s.type === 'IN') it.inQty = Math.max(0, Number(it.inQty) - l.qty); else it.outQty = Math.max(0, Number(it.outQty) - l.qty); });
  db.stockSlips = db.stockSlips.filter(x => x.id !== id);
  logAudit('Quản lý kho', 'Hủy phiếu ' + (s.type === 'IN' ? 'nhập' : 'xuất') + ' kho', `${s.slipNo}: hoàn lại tồn kho`);
  saveDB(); renderMain(); showToast(`Đã hủy phiếu ${s.slipNo} và hoàn lại tồn kho!`, 'info');
}
function whExportSlips() {
  const rows = [];
  (db.stockSlips || []).filter(whSlipMatch).forEach(s => s.lines.forEach(l => rows.push([s.date, s.slipNo, s.type === 'IN' ? 'Nhập kho' : 'Xuất kho', s.ref, s.receiver, l.matCode, l.name, l.unit, l.qty, l.unitCost, l.qty * l.unitCost, s.note, s.user])));
  if (!rows.length) { showToast('Chưa có phiếu nào để xuất!', 'error'); return; }
  exportExcelXLSX('CTS_Lich_Su_Phieu_Kho.xlsx', 'PhieuKho', ['Ngày', 'Số phiếu', 'Loại', 'PO / LSX', 'Người nhận / giao', 'Mã hàng', 'Tên vật tư', 'ĐVT', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Ghi chú', 'Người lập'], rows);
}

// ---- Mục 11: Báo cáo chi tiết cả đơn hàng PO & đầy đủ chi phí liên quan ----
function rptPoCosts(poNo) {
  const qts = [...new Set(db.poLines.filter(p => p.poNo === poNo).map(p => p.quotationNo))];
  const wos = db.productionOrders.filter(w => w.poNo === poNo).map(w => w.woNo);
  const via = link => {
    if (!link) return null;
    const s = String(link);
    if (s === poNo || s.includes(poNo)) return 'Trực tiếp PO ' + poNo;
    const matchedQt = qts.find(q => s === q || s.includes(q));
    if (matchedQt) return 'Báo giá ' + matchedQt;
    const matchedWo = wos.find(w => s.includes(w));
    if (matchedWo) return 'Lệnh SX ' + matchedWo;
    return null;
  };
  const sup = id => db.suppliers.find(s => s.id === id)?.name || id || '-';
  const out = [];
  const add = (group, cls, doc, purchaseNo, date, supId, code, name, qty, unit, price, vat, status, v) => {
    const amount = Number(qty) * Number(price), vatAmt = amount * (Number(vat) || 0) / 100;
    out.push({ group, cls, doc, purchaseNo: purchaseNo || doc, date, supplier: sup(supId), code, name, qty, unit, price, amount, vat: Number(vat) || 0, vatAmt, total: amount + vatAmt, status, via: v });
  };
  (db.purchaseOrders || []).forEach(m => { const v = via(m.linkedPoNo); if (v) add('1. Mua Nguyên liệu vật tư', 'bg-blue-50 text-blue-800 border-blue-200', m.mpoNo, m.purchaseNo, m.orderDate, m.supplierId, m.materialCode, m.spec, m.qty, m.unit, m.unitPrice, m.vat, m.warehouseStatus, v); });
  (db.commercialPurchases || []).forEach(c => { const v = via(c.linkedPoNo); if (v) add('2. Mua Hàng thương mại', 'bg-emerald-50 text-emerald-800 border-emerald-200', c.cpoNo, c.purchaseNo, c.orderDate, c.supplierId, c.itemCode, c.itemName, c.qty, c.unit, c.unitPrice, c.vat, c.status, v); });
  (db.toolPurchases || []).forEach(x => { const v = via(x.linkedPoNo); if (v) add('3. Mua Công cụ dụng cụ', 'bg-purple-50 text-purple-800 border-purple-200', x.tpoNo, x.purchaseNo, x.orderDate, x.supplierId, x.toolCode, x.toolName, x.qty, x.unit, x.unitPrice, x.vat, x.status, v); });
  (db.outsourceOrders || []).forEach(o => { if (o.customerPoNo === poNo || via(o.customerPoNo)) add('4. Gia công ngoài', 'bg-amber-50 text-amber-800 border-amber-200', o.opoNo, o.opoNo, o.orderDate, o.supplierId, o.itemCode, `${o.itemName} - ${o.processSpec}`, o.qty, o.unit, o.unitPrice, 0, o.status, 'PO (dòng ' + (o.lineCode || '-') + ')'); });

  // Phiếu xuất kho vật tư thực tế tham chiếu tới PO hoặc Lệnh SX của PO
  (db.warehouseSlips || []).forEach(sl => {
    if (sl.type === 'OUT' && via(sl.ref)) {
      (sl.lines || []).forEach(l => {
        if (!String(l.matCode || '').startsWith('TP-')) {
          add('5. Xuất kho vật tư SX', 'bg-rose-50 text-rose-800 border-rose-200', sl.slipNo, sl.slipNo, sl.date, sl.receiver || 'Kho CTS', l.matCode, l.name, l.qty, l.unit, l.unitCost || 0, 0, 'Đã xuất kho', sl.ref);
        }
      });
    }
  });

  return out.sort((a, b) => (b.date || '').localeCompare(a.date || ''));
}

function rptShowPoCost(poNo) {
  const costs = rptPoCosts(poNo);
  const poRows = db.poLines.filter(p => p.poNo === poNo).map(p => {
    const r = resolvePOLineFull(p);
    const invs = db.outInvoices.filter(i => i.poNo === r.poNo && i.lineCode === r.lineCode);
    const invoiced = invs.reduce((s, i) => s + Number(i.amount || 0), 0);
    const collected = invs.reduce((s, i) => s + Number(i.paidAmount || 0), 0);
    return { ...r, invoiced, collected };
  });

  const poValue = poRows.reduce((s, r) => s + r.amount, 0);
  const totalInvoiced = poRows.reduce((s, r) => s + r.invoiced, 0);
  const totalCollected = poRows.reduce((s, r) => s + r.collected, 0);
  const totalQty = poRows.reduce((s, r) => s + r.qty, 0);
  const totalDeliv = poRows.reduce((s, r) => s + Math.min(r.totalDelivered, r.qty), 0);
  const custName = poRows[0]?.customerName || '-';
  const custTax = poRows[0]?.customerTax || '-';
  const project = [...new Set(poRows.map(r => r.project).filter(Boolean))].join('; ') || '-';
  const quoteNos = [...new Set(poRows.map(r => r.quotationNo).filter(Boolean))].join(', ') || '-';
  const poDate = poRows[0]?.poDate || '-';

  const sub = costs.reduce((s, c) => s + c.amount, 0);
  const vat = costs.reduce((s, c) => s + c.vatAmt, 0);
  const tot = sub + vat;
  const grossProfit = poValue - sub;
  const grossMargin = poValue > 0 ? (grossProfit / poValue * 100) : 0;

  const groups = {};
  costs.forEach(c => {
    groups[c.group] = (groups[c.group] || { cls: c.cls, count: 0, amount: 0, vatAmt: 0, total: 0 });
    groups[c.group].count += 1;
    groups[c.group].amount += c.amount;
    groups[c.group].vatAmt += c.vatAmt;
    groups[c.group].total += c.total;
  });

  const delivSlips = db.deliveries.filter(d => d.poNo === poNo);
  const outInvs = db.outInvoices.filter(i => i.poNo === poNo);

  openModal(`BÁO CÁO CHI TIẾT ĐƠN HÀNG & CHI PHÍ: ${poNo}`, `
    <div class="space-y-4 text-xs">
      <!-- 1. THÔNG TIN CHUNG ĐƠN HÀNG -->
      <div class="p-3.5 bg-slate-50 border border-slate-200 rounded-xl grid grid-cols-1 md:grid-cols-3 gap-2.5">
        <div><span class="text-slate-500">Số PO / Ngày PO:</span><div class="font-bold text-blue-900 text-sm">${accEsc(poNo)} <span class="text-xs font-normal text-slate-500">(${accEsc(poDate)})</span></div></div>
        <div><span class="text-slate-500">Khách hàng:</span><div class="font-bold text-slate-900">${accEsc(custName)}</div><div class="text-[11px] text-slate-500">MST: ${accEsc(custTax)}</div></div>
        <div><span class="text-slate-500">Báo giá / Dự án:</span><div class="font-bold text-indigo-800">${accEsc(quoteNos)}</div><div class="text-[11px] text-slate-600 truncate">${accEsc(project)}</div></div>
      </div>

      <!-- 2. KPI TÀI CHÍNH & LÃI GỘP CỦA CẢ ĐƠN HÀNG -->
      <div class="grid grid-cols-2 md:grid-cols-5 gap-2.5 text-center">
        <div class="p-2.5 rounded-xl bg-blue-50 border border-blue-200">
          <div class="text-[11px] text-slate-500">Tổng giá trị PO</div>
          <div class="font-bold text-blue-900 text-sm mt-0.5">${fmtMoney(poValue)}</div>
          <div class="text-[10px] text-blue-700 mt-0.5">${poRows.length} mã • Giao ${fmtNum(totalDeliv)}/${fmtNum(totalQty)}</div>
        </div>
        <div class="p-2.5 rounded-xl bg-emerald-50 border border-emerald-200">
          <div class="text-[11px] text-slate-500">Doanh thu đã xuất HĐ</div>
          <div class="font-bold text-emerald-800 text-sm mt-0.5">${fmtMoney(totalInvoiced)}</div>
          <div class="text-[10px] text-emerald-700 mt-0.5">Đã thu: ${fmtMoney(totalCollected)}</div>
        </div>
        <div class="p-2.5 rounded-xl bg-indigo-50 border border-indigo-200">
          <div class="text-[11px] text-slate-500">Tổng chi phí (chưa VAT)</div>
          <div class="font-bold text-indigo-800 text-sm mt-0.5">${fmtMoney(sub)}</div>
          <div class="text-[10px] text-indigo-700 mt-0.5">${costs.length} khoản chi phí</div>
        </div>
        <div class="p-2.5 rounded-xl bg-slate-50 border border-slate-200">
          <div class="text-[11px] text-slate-500">Tổng chi phí (gồm VAT)</div>
          <div class="font-bold text-slate-900 text-sm mt-0.5">${fmtMoney(tot)}</div>
          <div class="text-[10px] text-slate-500 mt-0.5">VAT đầu vào: ${fmtMoney(vat)}</div>
        </div>
        <div class="p-2.5 rounded-xl border ${grossProfit >= 0 ? 'bg-teal-50 border-teal-300' : 'bg-rose-50 border-rose-300'}">
          <div class="text-[11px] text-slate-500">Lãi gộp ước tính (PO - CP)</div>
          <div class="font-bold text-sm mt-0.5 ${grossProfit >= 0 ? 'text-teal-800' : 'text-rose-700'}">${fmtMoney(grossProfit)}</div>
          <div class="text-[10px] font-semibold mt-0.5 ${grossProfit >= 0 ? 'text-teal-700' : 'text-rose-700'}">Biên LN: ${grossMargin.toFixed(1)}%</div>
        </div>
      </div>

      <!-- 3. CƠ CẤU CHI PHÍ THEO NHÓM -->
      ${Object.keys(groups).length ? `
        <div class="p-3 bg-white border border-slate-200 rounded-xl">
          <div class="font-bold text-slate-800 mb-2">Cơ cấu Chi phí trực tiếp của Đơn hàng ${accEsc(poNo)}:</div>
          <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2">
            ${Object.entries(groups).map(([g, x]) => {
              const pct = sub > 0 ? (x.amount / sub * 100).toFixed(1) : 0;
              return `
                <div class="p-2 rounded-lg border ${x.cls}">
                  <div class="font-bold text-[11px]">${accEsc(g)} (${x.count})</div>
                  <div class="font-bold text-sm mt-0.5">${fmtMoney(x.amount)}</div>
                  <div class="text-[10px] opacity-80">Chiếm ${pct}% tổng chi phí • Sau VAT: ${fmtMoney(x.total)}</div>
                </div>
              `;
            }).join('')}
          </div>
        </div>
      ` : ''}

      <!-- 4. BẢNG CHI TIẾT CÁC MÃ HÀNG TRONG ĐƠN HÀNG PO -->
      <div class="border border-slate-200 rounded-xl overflow-hidden">
        <div class="px-3 py-2 bg-slate-100 font-bold text-slate-800">I. Danh sách Chi tiết Các mã hàng thuộc Đơn hàng ${accEsc(poNo)} (${poRows.length} mã)</div>
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th>Dòng</th>
                <th>Mã SP / Bản vẽ</th>
                <th>Tên hàng hóa</th>
                <th class="text-right">SL Đặt</th>
                <th class="text-right">Đơn giá</th>
                <th class="text-right">Thành tiền PO</th>
                <th>Tiến độ SX</th>
                <th>Đã giao / Còn lại</th>
                <th>Hóa đơn & Thu tiền</th>
              </tr>
            </thead>
            <tbody>
              ${poRows.map(r => `
                <tr>
                  <td class="font-bold text-indigo-700">${accEsc(r.lineCode)}</td>
                  <td><b>${accEsc(r.itemCode)}</b><div class="text-[10px] text-slate-400">${accEsc(r.drawingNo)}</div></td>
                  <td class="font-semibold">${accEsc(r.itemName)}</td>
                  <td class="text-right font-semibold">${fmtNum(r.qty)}</td>
                  <td class="text-right">${fmtMoney(r.unitPrice)}</td>
                  <td class="text-right font-bold text-blue-900">${fmtMoney(r.amount)}</td>
                  <td>${r.wo ? `<span class="font-semibold text-blue-800">${accEsc(r.wo.woNo)}</span> (${accEsc(r.wo.currentStage)})` : '<span class="text-slate-400">Chưa có LSX</span>'}</td>
                  <td><b class="text-emerald-700">${fmtNum(r.totalDelivered)}</b> / <span class="text-slate-500">${fmtNum(Math.max(0, r.qty - r.totalDelivered))}</span></td>
                  <td><div class="font-mono text-[11px]">${accEsc(r.invoiceNo)}</div><div class="text-[10px] text-emerald-700">Thu: ${fmtMoney(r.collected)}</div></td>
                </tr>
              `).join('')}
              <tr class="bg-slate-50 font-bold">
                <td colspan="3" class="text-right">Tổng cộng đơn hàng ${accEsc(poNo)}:</td>
                <td class="text-right">${fmtNum(totalQty)}</td>
                <td></td>
                <td class="text-right text-blue-900">${fmtMoney(poValue)}</td>
                <td></td>
                <td class="text-emerald-700">${fmtNum(totalDeliv)} / ${fmtNum(Math.max(0, totalQty - totalDeliv))}</td>
                <td class="text-emerald-800">${fmtMoney(totalCollected)} / ${fmtMoney(totalInvoiced)}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <!-- 5. BẢNG ĐẦY ĐỦ CÁC CHI PHÍ LIÊN QUAN ĐẾN PO -->
      <div class="border border-slate-200 rounded-xl overflow-hidden">
        <div class="px-3 py-2 bg-slate-100 font-bold text-slate-800">II. Chi tiết Toàn bộ Chi phí liên quan đến Đơn hàng ${accEsc(poNo)} (${costs.length} khoản)</div>
        <div class="overflow-x-auto max-h-[38vh]">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th>Hạng mục chi phí</th>
                <th>Số Chứng từ</th>
                <th>Ngày</th>
                <th>Nhà cung cấp / Đơn vị</th>
                <th>Mã hàng / Vật tư</th>
                <th>Nội dung / Quy cách</th>
                <th class="text-right">SL</th>
                <th class="text-right">Đơn giá</th>
                <th class="text-right">Thành tiền</th>
                <th class="text-right">VAT</th>
                <th>Nguồn liên kết</th>
                <th>Trạng thái</th>
              </tr>
            </thead>
            <tbody>
              ${costs.length === 0 ? `<tr><td colspan="12" class="text-center py-6 text-slate-500">Chưa có khoản chi phí mua hàng / gia công / xuất kho nào liên kết với PO ${accEsc(poNo)}.</td></tr>` : costs.map(c => `
                <tr>
                  <td><span class="px-1.5 py-0.5 rounded border text-[11px] font-semibold whitespace-nowrap ${c.cls}">${accEsc(c.group)}</span></td>
                  <td class="font-mono text-xs"><b>${accEsc(c.purchaseNo)}</b>${c.doc !== c.purchaseNo ? `<div class="text-[10px] text-slate-400">${accEsc(c.doc)}</div>` : ''}</td>
                  <td class="whitespace-nowrap">${accEsc(c.date)}</td>
                  <td class="max-w-[160px] truncate" title="${accEsc(c.supplier)}">${accEsc(c.supplier)}</td>
                  <td class="font-bold text-indigo-700">${accEsc(c.code)}</td>
                  <td class="max-w-[220px] truncate" title="${accEsc(c.name)}">${accEsc(c.name)}</td>
                  <td class="text-right">${fmtNum(c.qty)} ${accEsc(c.unit)}</td>
                  <td class="text-right">${fmtMoney(c.price)}</td>
                  <td class="text-right font-bold">${fmtMoney(c.amount)}</td>
                  <td class="text-right">${c.vat ? c.vat + '%' : '-'}</td>
                  <td class="text-[11px]">${accEsc(c.via)}</td>
                  <td class="text-[11px]">${accEsc(c.status || '')}</td>
                </tr>
              `).join('')}
              ${costs.length ? `<tr class="bg-slate-50 font-bold"><td colspan="8" class="text-right">Tổng cộng chi phí:</td><td class="text-right text-indigo-800">${fmtMoney(sub)}</td><td colspan="3" class="text-right">${fmtMoney(tot)} (sau VAT)</td></tr>` : ''}
            </tbody>
          </table>
        </div>
      </div>

      <!-- 6. LỊCH SỬ GIAO HÀNG & HÓA ĐƠN CỦA PO -->
      <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
        <div class="p-3 border border-slate-200 rounded-xl">
          <div class="font-bold text-slate-800 mb-1.5">III. Phiếu giao hàng của ${accEsc(poNo)} (${delivSlips.length} phiếu)</div>
          ${delivSlips.length ? delivSlips.map(d => `<div class="py-0.5 border-b border-slate-100 last:border-0">• <b>${accEsc(d.dnNo)}</b> (${accEsc(d.date)}) — ${accEsc(d.lineCode)}: <b>${fmtNum(d.deliveredQty)}</b> (${accEsc(d.driverName || '-')})</div>`).join('') : '<div class="text-slate-400">Chưa có phiếu giao hàng</div>'}
        </div>
        <div class="p-3 border border-slate-200 rounded-xl">
          <div class="font-bold text-slate-800 mb-1.5">IV. Hóa đơn & Thanh toán của ${accEsc(poNo)} (${outInvs.length} HĐ)</div>
          ${outInvs.length ? outInvs.map(i => `<div class="py-0.5 border-b border-slate-100 last:border-0">• HĐ <b>${accEsc(i.invNo)}</b> (${accEsc(i.invDate)}) — ${accEsc(i.lineCode)}: <b>${fmtMoney(i.amount)}</b> (Đã thu: <b class="text-emerald-700">${fmtMoney(i.paidAmount)}</b>)</div>`).join('') : '<div class="text-slate-400">Chưa xuất hóa đơn đầu ra</div>'}
        </div>
      </div>
    </div>`, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Đóng</button>
    <button onclick="rptExportFullPoReport('${accJs(poNo)}')" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">📥 Xuất Excel Báo cáo chi tiết PO</button>`);
}

function rptExportFullPoReport(poNo) {
  const wb = XLSX.utils.book_new();
  const poRows = db.poLines.filter(p => p.poNo === poNo).map(p => {
    const r = resolvePOLineFull(p);
    const invs = db.outInvoices.filter(i => i.poNo === r.poNo && i.lineCode === r.lineCode);
    const invoiced = invs.reduce((s, i) => s + Number(i.amount || 0), 0);
    const collected = invs.reduce((s, i) => s + Number(i.paidAmount || 0), 0);
    return [r.poNo, r.quotationNo, r.lineCode, r.customerName, r.itemCode, r.itemName, r.qty, r.unitPrice, r.amount, r.totalDelivered, Math.max(0, r.qty - r.totalDelivered), r.deliveryStatus, r.invoiceNo, invoiced, collected];
  });
  const ws1 = XLSX.utils.aoa_to_sheet([
    ['Số PO', 'Báo Giá', 'Dòng Hàng', 'Khách Hàng', 'Mã SP', 'Tên Hàng', 'SL PO', 'Đơn Giá', 'Thành Tiền PO', 'Đã Giao', 'Còn Lại', 'Trạng Thái Giao', 'Số HĐ', 'Giá Trị HĐ', 'Đã Thu'],
    ...poRows
  ]);
  XLSX.utils.book_append_sheet(wb, ws1, 'ChiTiet_DonHang_PO');

  const costRows = rptPoCosts(poNo).map(c => [c.group, c.purchaseNo, c.doc, c.date, c.supplier, c.code, c.name, c.qty, c.unit, c.price, c.amount, c.vat, c.vatAmt, c.total, c.via, c.status || '']);
  const ws2 = XLSX.utils.aoa_to_sheet([
    ['Hạng Mục Chi Phí', 'Số Purchase', 'Chứng Từ', 'Ngày', 'Nhà Cung Cấp', 'Mã Hàng', 'Nội Dung', 'SL', 'ĐVT', 'Đơn Giá', 'Thành Tiền (Chưa VAT)', 'VAT %', 'Tiền VAT', 'Tổng Sau VAT', 'Liên Kết', 'Trạng Thái'],
    ...costRows
  ]);
  XLSX.utils.book_append_sheet(wb, ws2, 'ChiPhi_LienQuan_PO');

  XLSX.writeFile(wb, `CTS_Bao_Cao_Chi_Tiet_PO_${poNo}.xlsx`);
  showToast(`Đã xuất file Excel báo cáo chi tiết PO ${poNo}!`, 'success');
}

function rptExportPoCost(poNo) {
  rptExportFullPoReport(poNo);
}

// ---- Nút Xuất Excel cho các tab còn thiếu ----
function prodExport() {
  const f = prodFilters, has = (a, b) => !b.trim() || String(a || '').toLowerCase().includes(b.trim().toLowerCase());
  const rows = [];
  db.productionOrders.forEach(wo => {
    const pol = db.poLines.find(p => p.poNo === wo.poNo && p.lineCode === wo.lineCode);
    const info = pol ? resolvePOLineFull(pol) : { itemName: '-', itemCode: '-', customerName: '-' };
    const left = getDaysUntilDue(wo.dueDate), packed = !!(wo.stages && wo.stages['Đóng gói']), urgent = !packed && left <= 3;
    if (!has(wo.poNo, f.poNo) || !has(wo.woNo, f.woNo) || !has(info.itemCode, f.itemCode) || !has(info.itemName, f.itemName)) return;
    if (f.urgency === 'URGENT' && !urgent) return;
    rows.push([wo.woNo, wo.poNo, wo.lineCode, info.customerName, info.itemCode, info.itemName, wo.targetQty, wo.completedQty, wo.ngQty, wo.currentStage, Object.keys(wo.stages || {}).filter(k => wo.stages[k]).join(', '), wo.startDate, wo.dueDate, packed ? 'Đã đóng gói' : urgent ? 'Gấp' : 'Đang sản xuất', wo.note || '', ...PROD_STAGES.flatMap(s => { const r = ensureStageQty(wo)[s]; return [r.done, r.ok, r.ng]; })]);
  });
  if (!rows.length) { showToast('Không có lệnh sản xuất để xuất!', 'error'); return; }
  exportExcelXLSX('CTS_Lenh_San_Xuat.xlsx', 'LenhSX', ['Lệnh SX', 'Số PO', 'Dòng', 'Khách hàng', 'Mã SP', 'Tên hàng', 'SL kế hoạch', 'SL hoàn thành', 'SL NG', 'Công đoạn hiện tại', 'Công đoạn đã xong', 'Ngày bắt đầu', 'Hạn giao', 'Trạng thái', 'Ghi chú', ...PROD_STAGES.flatMap(s => [s + ' - HT', s + ' - Đạt', s + ' - NG'])], rows);
}
function exportPurListExcel(tab) {
  const c = PUR_CFG[tab]; if (!c) return;
  const rows = db[c.list].map(x => {
    const code = x.materialCode || x.itemCode || x.toolCode || '', name = x.spec || x.itemName || x.toolName || '';
    const amount = Number(x.qty) * Number(x.unitPrice), vat = Number(x.vat) || 0;
    return [x.purchaseNo || x[c.no], x[c.no], db.suppliers.find(s => s.id === x.supplierId)?.name || x.supplierId, x.orderDate, x.expectedDate, x.linkedPoNo || '', x.warehouse || c.kho, code, name, x.material || '', x.unit, x.qty, x.unitPrice, amount, vat, amount * (1 + vat / 100), x.debtDate || '', x.warehouseStatus || x.status || '', x.note || ''];
  });
  if (!rows.length) { showToast('Chưa có đơn mua nào để xuất!', 'error'); return; }
  exportExcelXLSX(`CTS_Don_Mua_${tab}.xlsx`, 'DonMua', ['Số Purchase', 'Số dòng', 'Nhà cung cấp', 'Ngày đặt', 'Ngày giao', 'Liên kết PO / Báo giá', 'Kho', 'Mã hàng', 'Tên hàng / Quy cách', 'Chất liệu', 'ĐVT', 'SL', 'Đơn giá', 'Thành tiền (chưa VAT)', 'VAT %', 'Tổng sau VAT', 'Ngày công nợ', 'Trạng thái', 'Ghi chú'], rows);
}
function exportDeliveryHistory(useFilter = true) {
  const f = dlvFilter, kw = (f.kw || '').toLowerCase();
  const rows = [...db.deliveries].sort((a, b) => String(b.date).localeCompare(String(a.date))).filter(d => {
    if (!useFilter) return true;
    if (f.po && d.poNo !== f.po) return false;
    if (f.bg && (d.quotationNo || '') !== f.bg) return false;
    const r = dlvInfo(d);
    return !kw || [d.slipNo, d.dnNo, d.poNo, d.quotationNo, d.lineCode, d.tmName, r?.itemName, d.date].join(' ').toLowerCase().includes(kw);
  }).map(d => { const r = dlvInfo(d) || {}; return [d.date, d.slipNo || d.dnNo, d.dnNo, d.poNo || '', d.quotationNo || '', d.lineCode, d.tmName ? d.lineCode : (r.itemCode || ''), d.tmName || r.itemName || '', r.customerName || '', d.deliveredQty, d.driverName || '', d.driverPhone || '', d.truckPlate || '', d.statusNote || '']; });
  if (!rows.length) { showToast('Không có phiếu giao hàng để xuất!', 'error'); return; }
  exportExcelXLSX('CTS_Lich_Su_Giao_Hang.xlsx', 'GiaoHang', ['Ngày giao', 'Số phiếu', 'Mã dòng phiếu', 'Số PO', 'Báo giá', 'Dòng hàng', 'Mã hàng', 'Tên hàng', 'Khách hàng', 'SL giao', 'Tài xế', 'SĐT', 'Biển số xe', 'Ghi chú'], rows);
}
function exportUsersExcel() {
  exportExcelXLSX('CTS_Nhan_Vien.xlsx', 'NhanVien', ['Mã NV', 'Họ và tên', 'Email / Tên đăng nhập', 'Phòng ban', 'Vai trò', 'Trạng thái'], db.users.map(u => [u.id, u.name, u.username, u.dept, u.role, u.status]));
}
// ===== LỌC NHẬT KÝ THAO TÁC (Từ ngày – Đến ngày, Người dùng) =====
let auditFilters = { from: '', to: '', user: '' };
function getFilteredAuditLogs() {
  const f = auditFilters;
  return (db.auditLogs || []).filter(l => {
    const day = String(l.time || '').slice(0, 10);
    if (f.from && day < f.from) return false;
    if (f.to && day > f.to) return false;
    if (f.user && l.user !== f.user) return false;
    return true;
  });
}
function updateAuditFilter(field, val) {
  auditFilters[field] = val;
  if (paginationState['hr_audit']) paginationState['hr_audit'].page = 1;
  renderMain();
}
function resetAuditFilters() { auditFilters = { from: '', to: '', user: '' }; renderMain(); }
function renderAuditFilterBar() {
  const names = [...new Set([...(db.users || []).map(u => u.name), ...(db.auditLogs || []).map(l => l.user)].filter(Boolean))].sort((a, b) => a.localeCompare(b, 'vi'));
  const unameOf = n => (db.users || []).find(u => u.name === n)?.username;
  const inp = 'border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white';
  return `
    <div class="bg-white rounded-xl border border-slate-200 p-3 mb-3 flex flex-wrap items-end gap-3 text-xs">
      <div><label class="block font-semibold text-slate-600 mb-1">Từ ngày</label><input type="date" class="${inp}" value="${auditFilters.from}" onchange="updateAuditFilter('from', this.value)"></div>
      <div><label class="block font-semibold text-slate-600 mb-1">Đến ngày</label><input type="date" class="${inp}" value="${auditFilters.to}" onchange="updateAuditFilter('to', this.value)"></div>
      <div><label class="block font-semibold text-slate-600 mb-1">Người dùng / Tên nhân viên</label>
        <select class="${inp} min-w-[220px]" onchange="updateAuditFilter('user', this.value)">
          <option value="">-- Tất cả --</option>
          ${names.map(n => `<option value="${n.replace(/"/g, '&quot;')}" ${auditFilters.user === n ? 'selected' : ''}>${n}${unameOf(n) ? ' (' + unameOf(n) + ')' : ''}</option>`).join('')}
        </select></div>
      <button onclick="resetAuditFilters()" class="px-3 py-1.5 border border-slate-300 rounded-lg font-semibold hover:bg-slate-50">Xóa lọc</button>
      <div class="ml-auto text-slate-500">Hiển thị <b>${getFilteredAuditLogs().length}</b> / ${(db.auditLogs || []).length} bản ghi</div>
    </div>`;
}
function exportAuditExcel() {
  const logs = getFilteredAuditLogs();
  if (!logs.length) { showToast('Chưa có nhật ký để xuất!', 'error'); return; }
  exportExcelXLSX('CTS_Nhat_Ky_Thao_Tac.xlsx', 'NhatKy', ['Thời gian', 'Người dùng', 'Vai trò', 'Phân hệ', 'Thao tác', 'Chi tiết'], logs.map(a => [a.time, a.user, a.role, a.module, a.action, a.detail]));
}

// ============================================================================
// MODULE 09: QUẢN LÝ GIAO HÀNG (FULL ADMIN EDIT/DELETE + PAGINATION)
// ============================================================================
let deliverySubTab='main', dlvFilter={po:'',bg:'',kw:''}, dlvRows=[];
const deliveredOf=r=>db.deliveries.filter(d=>d.poNo===r.poNo&&d.lineCode===r.lineCode&&(r.poNo||d.quotationNo===r.quotationNo)).reduce((a,d)=>a+Number(d.deliveredQty),0);
function purNoOf(no){for(const c of Object.values(PUR_CFG)){const x=db[c.list].find(x=>x[c.no]===no);if(x)return x.purchaseNo||no;}return no;}
function quoteLine(q,l){const c=db.customers.find(c=>c.id===q.customerId);return {id:q.quotationNo+'|'+l.lineCode,poNo:'',quotationNo:q.quotationNo,lineCode:l.lineCode,itemCode:l.itemCode,itemName:l.itemName,qty:Number(l.qty),customerName:c?.name||'-',customerAddress:c?.address||'-'};}
function dlvLines(){const pos=db.poLines.map(resolvePOLineFull),has=new Set(pos.map(p=>p.quotationNo));
return [...pos,...db.quotations.filter(q=>!has.has(q.quotationNo)).flatMap(q=>q.lines.map(l=>quoteLine(q,l)))];}
function dlvInfo(d){const p=db.poLines.find(p=>p.poNo===d.poNo&&p.lineCode===d.lineCode);if(p)return resolvePOLineFull(p);
const q=db.quotations.find(q=>q.quotationNo===d.quotationNo),l=q?.lines.find(l=>l.lineCode===d.lineCode);
return l?quoteLine(q,l):{customerName:'-',customerAddress:'-',itemCode:d.lineCode,itemName:d.lineCode,qty:0};}
const dlvProject=d=>db.quotations.find(q=>q.quotationNo===d.quotationNo)?.project||'-';
function openDeliveryModal(editDnNo=null,pendingId=null){
if(editDnNo){if(!db.deliveries.find(x=>x.dnNo===editDnNo)?.poNo)return showToast('Phiếu giao theo báo giá: hãy xóa rồi lập lại','error');return openDeliveryEdit(editDnNo);}
const pd=db.pendingDeliveries.find(x=>x.id===pendingId);
const uniq=k=>[...new Set(dlvLines().map(p=>p[k]).filter(Boolean))];
const cls='w-full border border-slate-300 rounded-lg px-3 py-1.5';
const inp=(id,label,val,type='text')=>`<label><span class="block font-semibold mb-1">${label}</span><input id="${id}" type="${type}" value="${val}" class="${cls}"></label>`;
let i=102,no;do{no='PGH-2026-'+(i++);}while(db.deliveries.some(d=>(d.slipNo||d.dnNo)===no));
openModal('Lập Phiếu Giao Hàng (nhiều dòng)',`<div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
${inp('dn_no','Số phiếu giao',no)}${inp('dn_date','Ngày giao',new Date().toLocaleDateString('en-CA'),'date')}
<label class="md:col-span-2"><span class="block font-semibold mb-1">Giao theo PO / Số báo giá</span><select id="dn_group" onchange="fillDeliveryLines(this.value)" class="${cls}"><option value="">— Chọn —</option>
<optgroup label="Theo PO">${uniq('poNo').map(v=>`<option value="poNo|${v}" ${pd?.poNo===v?'selected':''}>${v}</option>`).join('')}</optgroup>
<optgroup label="Theo báo giá">${uniq('quotationNo').map(v=>`<option value="quotationNo|${v}">${v}</option>`).join('')}</optgroup></select></label>
<div id="dn_lines" class="md:col-span-2 overflow-x-auto"></div>
${inp('dn_plate','Biển số xe','')}${inp('dn_driver','Tên tài xế','')}${inp('dn_phone','SĐT tài xế','')}${inp('dn_note','Ghi chú','')}</div>`,
`<button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button><button onclick="saveMultiDelivery()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu phiếu</button>`);
fillDeliveryLines(pd?'poNo|'+pd.poNo:'');}
function fillDeliveryLines(v){const [k,val]=v.split('|');dlvRows=[];
dlvLines().filter(p=>val&&p[k]===val).forEach(r=>{let left=Math.max(r.qty-deliveredOf(r),0);
const pds=db.pendingDeliveries.filter(x=>x.poNo===r.poNo&&x.lineCode===r.lineCode);
const add=(pd)=>{const q=pd?Math.min(pd.readyQty,left):0;left-=q;dlvRows.push({r,pd,q});};
pds.forEach(add);if(!pds.some(x=>!x.tmCode))add(null);});
document.getElementById('dn_lines').innerHTML=dlvRows.length?`<table class="w-full table-dense text-left"><thead><tr><th>PO / Dòng</th><th>Tên hàng</th><th>SL PO</th><th>Còn lại</th><th>SL giao</th></tr></thead><tbody>${dlvRows.map((x,i)=>`<tr><td>${x.r.poNo||x.r.quotationNo} • ${x.r.lineCode}</td><td>${x.pd?.tmName||x.r.itemName}${x.pd?.tmCode?' (kho TM)':''}</td><td>${fmtNum(x.r.qty)}</td><td>${fmtNum(Math.max(x.r.qty-deliveredOf(x.r),0))}</td><td><input id="dn_q${i}" type="number" min="0" value="${x.q}" class="w-20 border border-slate-300 rounded px-2 py-1"></td></tr>`).join('')}</tbody></table>`:'Chọn PO hoặc báo giá để hiện các dòng hàng.';}
function syncDeliveryCompletionState(affectedPoNos = null) {
  const poSet = affectedPoNos ? new Set(affectedPoNos.filter(Boolean)) : new Set(db.poLines.map(p => p.poNo));
  const newlyCompletedPOs = [];

  // 1. Đồng bộ số lượng còn chờ giao cho từng dòng hàng
  db.poLines.forEach(pol => {
    const r = resolvePOLineFull(pol);
    const remaining = Math.max(0, r.qty - r.totalDelivered);
    pol.deliveredQty = r.totalDelivered;
    pol.deliveryCompletionStatus = r.deliveryStatus;
    if (remaining === 0 && r.qty > 0) {
      // Đã giao đủ dòng hàng này -> xóa khỏi hàng chờ giao hàng
      db.pendingDeliveries = db.pendingDeliveries.filter(pd => !(!pd.tmCode && pd.poNo === pol.poNo && pd.lineCode === pol.lineCode));
      const wo = db.productionOrders.find(w => w.poNo === pol.poNo && w.lineCode === pol.lineCode);
      if (wo) wo.pushedToDelivery = true;
    } else {
      db.pendingDeliveries.forEach(pd => {
        if (!pd.tmCode && pd.poNo === pol.poNo && pd.lineCode === pol.lineCode && pd.readyQty > remaining) {
          pd.readyQty = remaining;
        }
      });
    }
  });

  // 2. Kiểm tra từng PO: nếu TẤT CẢ mã hàng trong PO đều đã giao đủ -> tự động cập nhật PO sang "Đã giao đủ"
  poSet.forEach(poNo => {
    const lines = db.poLines.filter(p => p.poNo === poNo).map(resolvePOLineFull);
    if (!lines.length) return;
    const allDelivered = lines.every(l => l.qty > 0 && l.totalDelivered >= l.qty);
    const anyDelivered = lines.some(l => l.totalDelivered > 0);
    const totalPoQty = lines.reduce((s, l) => s + l.qty, 0);
    const totalPoDeliv = lines.reduce((s, l) => s + Math.min(l.totalDelivered, l.qty), 0);

    lines.forEach(l => {
      const rawPol = db.poLines.find(p => p.id === l.id);
      if (!rawPol) return;
      const prevStatus = rawPol.poFulfillmentStatus;
      if (allDelivered) {
        rawPol.poFulfillmentStatus = 'Đã giao đủ';
        if (prevStatus !== 'Đã giao đủ' && !newlyCompletedPOs.includes(poNo)) {
          newlyCompletedPOs.push(poNo);
        }
      } else if (anyDelivered) {
        rawPol.poFulfillmentStatus = `Giao một phần (${fmtNum(totalPoDeliv)}/${fmtNum(totalPoQty)})`;
      } else {
        rawPol.poFulfillmentStatus = 'Chưa giao';
      }
    });

    // Đồng bộ sang Báo giá gốc nếu tất cả PO thuộc báo giá đó đã giao đủ
    const qNos = [...new Set(lines.map(l => l.quotationNo).filter(Boolean))];
    qNos.forEach(qNo => {
      const qPols = db.poLines.filter(p => p.quotationNo === qNo).map(resolvePOLineFull);
      if (qPols.length && qPols.every(l => l.qty > 0 && l.totalDelivered >= l.qty)) {
        const qObj = db.quotations.find(q => q.quotationNo === qNo);
        if (qObj && qObj.status !== 'Hủy') qObj.status = 'Đã hoàn thành giao hàng';
      }
    });
  });

  if (newlyCompletedPOs.length) {
    logAudit('Đồng bộ Giao hàng & PO', 'Tự động cập nhật PO giao đủ', `PO ${newlyCompletedPOs.join(', ')} đã giao đủ 100% và đồng bộ sang Quản lý đơn hàng, Kho & Báo cáo`);
  }
  return newlyCompletedPOs;
}

function getPoGroupDeliverySummary() {
  const map = new Map();
  db.poLines.map(resolvePOLineFull).forEach(r => {
    if (!map.has(r.poNo)) {
      map.set(r.poNo, {
        poNo: r.poNo,
        customerName: r.customerName,
        quotationNos: new Set(),
        lines: [],
        totalQty: 0,
        deliveredQty: 0
      });
    }
    const g = map.get(r.poNo);
    g.quotationNos.add(r.quotationNo);
    g.lines.push(r);
    g.totalQty += r.qty;
    g.deliveredQty += Math.min(r.totalDelivered, r.qty);
  });
  return [...map.values()].map(g => ({
    ...g,
    remainingQty: Math.max(0, g.totalQty - g.deliveredQty),
    isFull: g.totalQty > 0 && g.deliveredQty >= g.totalQty,
    pct: g.totalQty > 0 ? Math.min(100, Math.round(g.deliveredQty / g.totalQty * 100)) : 0
  }));
}

function saveMultiDelivery(){const g=id=>document.getElementById(id).value.trim(),no=g('dn_no');
const picked=dlvRows.map((x,i)=>({...x,q:Number(g('dn_q'+i))||0})).filter(x=>x.q>0);
if(!no||!picked.length)return showToast('Nhập số phiếu và số lượng ít nhất 1 dòng','error');
if(db.deliveries.some(d=>(d.slipNo||d.dnNo)===no))return showToast('Số phiếu đã tồn tại','error');
const total={};
for(const x of picked){const key=x.r.id;total[key]=(total[key]||0)+x.q;
if(total[key]>x.r.qty-deliveredOf(x.r))return showToast(`${x.r.lineCode}: vượt số lượng còn lại của PO`,'error');
if(x.pd?.tmCode&&x.q>x.pd.readyQty)return showToast(`${x.r.lineCode}: vượt số đã chuyển từ kho thương mại`,'error');}
const touchedPos = [];
picked.forEach((x,i)=>{const dnNo=picked.length>1?`${no}-${i+1}`:no,tm=x.pd?.tmCode;
if(x.r.poNo) touchedPos.push(x.r.poNo);
db.deliveries.unshift({dnNo,slipNo:no,date:g('dn_date'),poNo:x.r.poNo,lineCode:x.r.lineCode,quotationNo:x.r.quotationNo,deliveredQty:x.q,driverName:g('dn_driver'),driverPhone:g('dn_phone'),truckPlate:g('dn_plate'),statusNote:g('dn_note'),...(tm?{tmCode:tm,tmName:x.pd.tmName}:{})});
const st=db.inventory.find(v=>v.matCode===(tm||'TP-'+x.r.itemCode));
if(st){st.outQty+=x.q;st.refDoc=`${dnNo} / ${x.r.poNo}`;}
if(x.pd)x.pd.readyQty-=x.q;});
db.pendingDeliveries=db.pendingDeliveries.filter(p=>p.readyQty>0);
const donePos = syncDeliveryCompletionState(touchedPos);
logAudit('Quản lý giao hàng','Lập phiếu giao hàng',`${no}: ${picked.length} dòng`);saveDB();closeModal();renderSidebar();renderMain();
if(donePos.length) showToast(`Đã lưu phiếu ${no} & tự động cập nhật PO ${donePos.join(', ')} sang trạng thái ĐÃ GIAO ĐỦ!`,'success');
else showToast(`Đã lưu phiếu ${no}`,'success');}
function renderDelivery(container){
if(deliverySubTab==='main')renderDeliveryMain(container);else renderDeliveryHistory(container);
container.insertAdjacentHTML('afterbegin',`<div class="flex gap-2 border-b border-slate-200 mb-4">${[['main','Giao hàng'],['history','Lịch sử giao hàng']].map(([k,n])=>`<button onclick="deliverySubTab='${k}';renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 ${deliverySubTab===k?'border-blue-800 text-blue-800':'border-transparent text-slate-500'}">${n}</button>`).join('')}</div>`);}
function renderDeliveryHistory(container){const cls='border border-slate-300 rounded-lg px-3 py-1.5 text-xs';
const sel=(k,field,label)=>`<select onchange="dlvFilter.${k}=this.value;applyDlvFilter()" class="${cls}"><option value="">${label}</option>${[...new Set(db.deliveries.map(d=>d[field]).filter(Boolean))].map(v=>`<option ${dlvFilter[k]===v?'selected':''}>${v}</option>`).join('')}</select>`;
container.innerHTML=`<div class="flex flex-wrap gap-2 mb-3">${sel('po','poNo','Tất cả PO')}${sel('bg','quotationNo','Tất cả báo giá')}<input placeholder="Tìm số phiếu, PO, báo giá, tên hàng" value="${dlvFilter.kw.replace(/"/g,'&quot;')}" oninput="dlvFilter.kw=this.value;applyDlvFilter()" class="${cls} flex-1"><button onclick="exportDeliveryHistory(true)" class="${cls} font-semibold bg-white hover:bg-slate-50">📥 Xuất Excel</button></div>
<div class="bg-white rounded-xl border border-slate-200 overflow-x-auto"><table class="w-full table-dense text-left"><thead><tr><th>Ngày</th><th>Số phiếu</th><th>PO</th><th>Báo giá</th><th>Dòng / Tên hàng</th><th>SL giao</th><th>Còn lại hiện tại</th><th></th></tr></thead><tbody>
${[...db.deliveries].sort((a,b)=>String(b.date).localeCompare(String(a.date))).map(d=>{const r=dlvInfo(d);
return `<tr class="dlv-row" data-po="${d.poNo}" data-bg="${d.quotationNo||''}"><td>${d.date}</td><td>${d.slipNo||d.dnNo}</td><td>${d.poNo}</td><td>${d.quotationNo||'-'}</td><td>${d.lineCode} — ${d.tmName||r?.itemName||''}</td><td>${fmtNum(d.deliveredQty)}</td><td>${r.qty?fmtNum(r.qty-deliveredOf({...r,poNo:d.poNo,lineCode:d.lineCode})):'-'}</td><td><button onclick="printDeliveryNoteA4('${d.dnNo}')" class="text-blue-800 font-semibold">In phiếu</button></td></tr>`;}).join('')}
</tbody></table></div>`;applyDlvFilter();}
function applyDlvFilter(){const f=dlvFilter,kw=f.kw.toLowerCase();document.querySelectorAll('.dlv-row').forEach(t=>{t.style.display=(!f.po||t.dataset.po===f.po)&&(!f.bg||t.dataset.bg===f.bg)&&t.textContent.toLowerCase().includes(kw)?'':'none';});}

function renderDeliveryMain(container) {
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canEdit = isAdmin || can('delivery', 'edit');
  const canDel = isAdmin || can('delivery', 'del');
  const meta = getPaginatedData('deliveries', db.deliveries);
  const sel = getSelSet('deliveries');
  const allIds = meta.pagedItems.map(d => d.dnNo);

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">09. Quản lý Giao hàng & Phiếu Giao Hàng A4</h1>
        <p class="text-xs text-slate-500">Tiếp nhận PO hoàn thành từ Sản xuất, tạo Phiếu giao hàng, trừ tồn thành phẩm & In Phiếu giao hàng A4 chuẩn CTS</p>
      </div>
      <div class="flex gap-2">
        <button onclick="exportDeliveryHistory(false)" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📥 Xuất Excel</button>
        ${(isAdmin || can('delivery', 'add')) ? `<button onclick="openDeliveryModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Lập Phiếu giao hàng</button>` : ''}
      </div>
    </div>

    ${(() => {
      syncDeliveryCompletionState();
      const poGroups = getPoGroupDeliverySummary();
      const fullCount = poGroups.filter(g => g.isFull).length;
      return poGroups.length ? `
        <div class="mb-4 p-3.5 rounded-xl bg-white border border-slate-200 shadow-2xs">
          <div class="flex flex-wrap items-center justify-between gap-2 mb-2.5">
            <div class="font-bold text-slate-800 text-xs uppercase tracking-wide">
              Tổng hợp Tiến độ Giao hàng theo Đơn hàng PO (Tự động đồng bộ trạng thái Giao đủ: <span class="text-emerald-700">${fullCount}/${poGroups.length} PO</span>)
            </div>
          </div>
          <div class="grid grid-cols-1 md:grid-cols-3 gap-2.5 text-xs">
            ${poGroups.map(g => `
              <div class="p-2.5 rounded-lg border ${g.isFull ? 'bg-emerald-50/70 border-emerald-300' : 'bg-slate-50 border-slate-200'}">
                <div class="flex items-center justify-between gap-2 mb-1">
                  <span class="font-bold text-blue-900">${accEsc(g.poNo)}</span>
                  ${g.isFull
                    ? `<span class="px-2 py-0.5 rounded-full bg-emerald-700 text-white text-[10px] font-bold">✓ ĐÃ GIAO ĐỦ 100%</span>`
                    : `<span class="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 text-[10px] font-bold">Còn ${fmtNum(g.remainingQty)} (${g.pct}%)</span>`}
                </div>
                <div class="text-[11px] text-slate-600 truncate">${accEsc(g.customerName)}</div>
                <div class="w-full bg-slate-200 h-1.5 rounded-full overflow-hidden my-1.5">
                  <div class="${g.isFull ? 'bg-emerald-600' : 'bg-blue-700'} h-full" style="width:${g.pct}%"></div>
                </div>
                <div class="flex justify-between text-[11px] text-slate-600">
                  <span>Đã giao: <b>${fmtNum(g.deliveredQty)}/${fmtNum(g.totalQty)}</b></span>
                  <span>${g.lines.length} mã hàng</span>
                </div>
              </div>
            `).join('')}
          </div>
        </div>
      ` : '';
    })()}

    ${db.pendingDeliveries.length > 0 ? `
      <div class="mb-5 p-4 rounded-xl bg-amber-50 border border-amber-300 shadow-2xs">
        <div class="font-bold text-amber-900 text-xs uppercase tracking-wide mb-2.5 flex items-center gap-1.5">
          <span class="w-2.5 h-2.5 rounded-full bg-amber-500 animate-pulse"></span>
          Danh sách PO đã hoàn thành đóng gói tại Xưởng — Chờ xuất lệnh giao hàng (${db.pendingDeliveries.length})
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          ${db.pendingDeliveries.map(pd => {
            const pol = db.poLines.find(p => p.poNo === pd.poNo && p.lineCode === pd.lineCode);
            const info = pol ? resolvePOLineFull(pol) : { itemName: pd.lineCode, customerName: '-' };
            return `
              <div class="p-3 bg-white rounded-lg border border-amber-200 flex items-center justify-between gap-2 text-xs">
                <div>
                  <div class="font-bold text-blue-800">${pd.poNo} • ${pd.lineCode} <span class="text-slate-500 font-normal">(${pd.woNo})</span></div>
                  <div class="font-semibold text-slate-800">${pd.tmName || info.itemName} — <span class="text-emerald-700">Sẵn sàng: ${fmtNum(pd.readyQty)}</span></div>
                  <div class="text-[11px] text-slate-500">KH: ${info.customerName}</div>
                </div>
                <div class="flex items-center gap-1">
                  <button onclick="openDeliveryModal(null, '${pd.id}')" class="px-3 py-1.5 bg-amber-600 hover:bg-amber-700 text-white font-semibold rounded-lg whitespace-nowrap">Xuất lệnh giao</button>
                  ${canDel ? `<button onclick="deletePendingDelivery('${pd.id}')" class="px-2 py-1.5 bg-rose-50 border border-rose-200 text-rose-700 font-semibold rounded-lg hover:bg-rose-100" title="Xóa lệnh chờ giao">Xóa</button>` : ''}
                </div>
              </div>
            `;
          }).join('')}
        </div>
      </div>
    ` : ''}

    ${renderBulkToolbar('deliveries', 'delivery', 'openBulkEditDeliveriesModal', 'bulkDeleteDeliveries')}

    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead>
            <tr>
              <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('deliveries', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
              <th>Số Phiếu GH</th>
              <th>Ngày giao</th>
              <th>Số PO & Dòng</th>
              <th>Khách hàng & Sản phẩm</th>
              <th class="text-right">SL Giao</th>
              <th>Tài xế & Biển số xe</th>
              <th>Ghi chú</th>
              <th class="text-right">Thao tác</th>
            </tr>
          </thead>
          <tbody>
            ${meta.pagedItems.map(d => {
              const pol = db.poLines.find(p => p.poNo === d.poNo && p.lineCode === d.lineCode);
              const info = dlvInfo(d);
              return `
                <tr class="${sel.has(d.dnNo)?'row-selected':''}">
                  <td><input type="checkbox" ${sel.has(d.dnNo)?'checked':''} onchange="toggleRowSelect('deliveries','${d.dnNo}',event)"></td>
                  <td class="font-bold text-blue-800">${d.dnNo}</td>
                  <td>${d.date}</td>
                  <td><span class="font-bold">${d.poNo}</span> • <span class="font-bold text-indigo-700">${d.lineCode}</span></td>
                  <td><div class="font-semibold">${info.customerName}</div><div class="text-[11px] text-slate-500">${info.itemName}</div></td>
                  <td class="text-right font-bold text-emerald-700">${fmtNum(d.deliveredQty)}</td>
                  <td><div>${d.driverName} (${d.driverPhone})</div><div class="text-[11px] font-mono text-slate-600">Xe: ${d.truckPlate}</div></td>
                  <td class="text-xs text-slate-600">${d.statusNote}</td>
                  <td class="text-right space-x-1 whitespace-nowrap">
                    <button onclick="printDeliveryNoteA4('${d.dnNo}')" class="px-2 py-1 bg-slate-800 text-white rounded text-xs font-semibold hover:bg-slate-900">In Phiếu A4</button>
                    ${canEdit ? `<button onclick="openDeliveryModal('${d.dnNo}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                    ${canDel ? `<button onclick="deleteDelivery('${d.dnNo}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                  </td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('deliveries', meta)}
    </div>
  `;
}

function deletePendingDelivery(pdId) {
  db.pendingDeliveries = db.pendingDeliveries.filter(x => x.id !== pdId);
  logAudit('Quản lý giao hàng', 'Xóa lệnh chờ giao', `Xóa lệnh chờ giao ${pdId}`);
  saveDB(); renderSidebar(); renderMain(); showToast('Đã xóa lệnh chờ giao hàng!', 'info');
}

function deleteDelivery(dnNo) {
  const target = db.deliveries.find(d => d.dnNo === dnNo);
  db.deliveries = db.deliveries.filter(d => d.dnNo !== dnNo);
  syncDeliveryCompletionState(target ? [target.poNo] : null);
  logAudit('Quản lý giao hàng', 'Xóa phiếu giao hàng', `Xóa ${dnNo}`);
  saveDB(); renderSidebar(); renderMain(); showToast(`Đã xóa phiếu giao hàng ${dnNo} và đồng bộ lại tiến độ PO!`, 'info');
}

function openBulkEditDeliveriesModal() {
  const sel = getSelSet('deliveries');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Phiếu giao hàng)`, `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Tên tài xế</label><input id="bed_driver" placeholder="Để trống nếu giữ nguyên" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Cập nhật Biển số xe</label><input id="bed_plate" placeholder="VD: 29H-712.88" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Cập nhật Ghi chú giao hàng</label><input id="bed_note" placeholder="Để trống nếu giữ nguyên" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditDeliveries()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}

function saveBulkEditDeliveries() {
  const sel = getSelSet('deliveries');
  const drv = document.getElementById('bed_driver').value.trim();
  const plt = document.getElementById('bed_plate').value.trim();
  const note = document.getElementById('bed_note').value.trim();
  db.deliveries.forEach(d => {
    if (sel.has(d.dnNo)) {
      if (drv) d.driverName = drv;
      if (plt) d.truckPlate = plt;
      if (note) d.statusNote = note;
    }
  });
  logAudit('Quản lý giao hàng', 'Sửa hàng loạt PGH', `Cập nhật ${sel.size} phiếu giao hàng`);
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt phiếu giao hàng!', 'success');
}

function bulkDeleteDeliveries() {
  const sel = getSelSet('deliveries');
  const posAffected = db.deliveries.filter(d => sel.has(d.dnNo)).map(d => d.poNo);
  db.deliveries = db.deliveries.filter(d => !sel.has(d.dnNo));
  syncDeliveryCompletionState(posAffected);
  logAudit('Quản lý giao hàng', 'Xóa hàng loạt', `Xóa ${sel.size} phiếu giao hàng`);
  sel.clear(); saveDB(); renderSidebar(); renderMain(); showToast('Đã xóa các phiếu giao hàng và đồng bộ lại tiến độ PO!', 'info');
}

function openDeliveryEdit(editDnNo = null, pendingId = null) {
  const existing = editDnNo ? db.deliveries.find(x => x.dnNo === editDnNo) : null;
  const pd = pendingId ? db.pendingDeliveries.find(x => x.id === pendingId) : null;
  const nextDn = 'PGH-2026-' + String(102 + db.deliveries.length).padStart(3, '0');
  const pos = db.poLines.map(resolvePOLineFull);
  const prePol = existing
    ? pos.find(r => r.poNo === existing.poNo && r.lineCode === existing.lineCode)
    : (pd ? pos.find(r => r.poNo === pd.poNo && r.lineCode === pd.lineCode) : null);

  openModal(existing ? `Sửa Phiếu Giao Hàng (${existing.dnNo})` : 'Lập Phiếu Giao Hàng (Đồng bộ Trừ kho & In A4)', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Số Phiếu Giao Hàng</label><input id="dn_no" value="${existing ? existing.dnNo : nextDn}" ${existing?'readonly':''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${existing?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Ngày giao hàng</label><input id="dn_date" type="date" value="${existing ? existing.date : '2026-12-09'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Chọn PO & Dòng hàng giao *</label>
        <select id="dn_pol" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          ${pos.map(r => `<option value="${r.id}" ${prePol && prePol.id===r.id?'selected':''}>${r.poNo} • ${r.lineCode} — ${r.itemName} (SL PO: ${r.qty} | Đã giao: ${r.totalDelivered})</option>`).join('')}
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Số lượng giao *</label><input id="dn_qty" type="number" value="${existing ? existing.deliveredQty : (pd ? pd.readyQty : 200)}" min="1" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-emerald-700"></div>
      <div><label class="block font-semibold mb-1">Biển số xe tải</label><input id="dn_plate" value="${existing ? existing.truckPlate : '29H-712.88'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono"></div>
      <div><label class="block font-semibold mb-1">Tên tài xế</label><input id="dn_driver" value="${existing ? existing.driverName : 'Trần Văn Bình'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">SĐT tài xế</label><input id="dn_phone" value="${existing ? existing.driverPhone : '0987 654 321'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Ghi chú giao hàng</label><input id="dn_note" value="${existing ? existing.statusNote : (pd ? pd.note : 'Giao đủ hàng, kèm biên bản bàn giao')}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveDelivery(${existing ? `'${existing.dnNo}'` : 'null'}, ${pendingId ? `'${pendingId}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Phiếu Giao Hàng</button>
  `);
}

function saveDelivery(editDnNo, pendingId) {
  const dnNo = document.getElementById('dn_no').value.trim();
  const r = resolvePOLineFull(db.poLines.find(p => p.id === document.getElementById('dn_pol').value));
  const qty = Number(document.getElementById('dn_qty').value) || 0;
  if (!dnNo || qty <= 0) { showToast('Vui lòng nhập Số phiếu giao và Số lượng hợp lệ!', 'error'); return; }

  const payload = {
    dnNo, date: document.getElementById('dn_date').value,
    poNo: r.poNo, lineCode: r.lineCode, quotationNo: r.quotationNo,
    deliveredQty: qty,
    driverName: document.getElementById('dn_driver').value.trim(),
    driverPhone: document.getElementById('dn_phone').value.trim(),
    truckPlate: document.getElementById('dn_plate').value.trim(),
    statusNote: document.getElementById('dn_note').value.trim()
  };

  if (editDnNo) {
    const idx = db.deliveries.findIndex(x => x.dnNo === editDnNo);
    if (idx >= 0) db.deliveries[idx] = { ...db.deliveries[idx], ...payload };
    logAudit('Quản lý giao hàng', 'Sửa phiếu giao hàng', `Cập nhật ${dnNo}`);
  } else {
    db.deliveries.unshift(payload);
    const tm = db.pendingDeliveries.find(x => x.id === pendingId)?.tmCode;
    if (tm) payload.tmCode = tm;
    const tpStock = tm ? db.inventory.find(i => i.matCode === tm) : (db.inventory.find(i => i.matCode === 'TP-' + r.itemCode) || db.inventory.find(i => i.matCode.startsWith('TP-')));
    if (tpStock) { tpStock.outQty += qty; tpStock.refDoc = `${dnNo} / ${r.poNo}`; }
    if (pendingId) {
      db.pendingDeliveries = db.pendingDeliveries.filter(x => x.id !== pendingId);
    }
    logAudit('Quản lý giao hàng', 'Lập phiếu giao hàng', `${dnNo}: Giao ${qty} ${r.itemCode} cho ${r.poNo}/${r.lineCode}`);
  }

  const donePos = syncDeliveryCompletionState([r.poNo]);
  saveDB(); closeModal(); renderSidebar(); renderMain();
  if (donePos.length) showToast(`Đã lưu phiếu ${dnNo} & tự động cập nhật PO ${donePos.join(', ')} ĐÃ GIAO ĐỦ!`, 'success');
  else showToast(`Đã lưu phiếu giao hàng ${dnNo}!`, 'success');
}

function printDeliveryNoteA4(dnNo) {
  const d = db.deliveries.find(x => x.dnNo === dnNo);
  const head = d;
  if (!d) return;
  const s = db.sellerInfo || DEFAULT_SELLER_INFO;
  const pol = db.poLines.find(p => p.poNo === d.poNo && p.lineCode === d.lineCode);
  const info = dlvInfo(d);

  const pa = document.getElementById('print-area');
  pa.classList.remove('hidden');
  pa.innerHTML = `
    <div style="font-family:Inter,Arial,sans-serif;color:#0f172a;max-width:800px;margin:0 auto;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;border-bottom:2px solid #1e3a8a;padding-bottom:12px;margin-bottom:16px;">
        <div style="display:flex;gap:12px;align-items:center;">
          ${s.logoUrl ? `<img src="${s.logoUrl}" style="height:48px;width:auto;">` : `<div style="width:44px;height:44px;background:#1e3a8a;color:#fff;font-weight:800;display:flex;align-items:center;justify-content:center;border-radius:8px;">${s.shortName || 'CTS'}</div>`}
          <div>
            <div style="font-size:16px;font-weight:800;color:#1e3a8a;">${s.companyName}</div>
            <div style="font-size:11px;color:#475569;">MST: ${s.taxCode} • ĐC: ${s.address}</div>
            <div style="font-size:11px;color:#475569;">ĐT: ${s.phone} • Email: ${s.email}</div>
          </div>
        </div>
        <div style="text-align:right;">
          <div style="font-size:18px;font-weight:800;color:#0f172a;">PHIẾU GIAO HÀNG KIÊM BIÊN BẢN BÀN GIAO</div>
          <div style="font-size:12px;font-weight:700;color:#1e3a8a;">Số phiếu: ${d.slipNo || d.dnNo}</div>
          <div style="font-size:11px;color:#64748b;">Ngày giao: ${d.date} • Số PO / Báo giá: ${[...new Set(db.deliveries.filter(x => (x.slipNo || x.dnNo) === (d.slipNo || d.dnNo)).map(x => x.poNo || x.quotationNo))].join(', ')}</div>
        </div>
      </div>

      <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:12px;margin-bottom:16px;font-size:12px;line-height:1.6;">
        <b>Đơn hàng / Dự án:</b> ${[...new Set(db.deliveries.filter(x => (x.slipNo || x.dnNo) === (d.slipNo || d.dnNo)).map(x => `${x.poNo || x.quotationNo} — ${dlvProject(x)}`))].join('; ')} <br>
        <b>Số PO:</b> ${[...new Set(db.deliveries.filter(x => (x.slipNo || x.dnNo) === (d.slipNo || d.dnNo)).map(x => x.poNo).filter(Boolean))].join(', ') || '-'} <br>
        <b>Khách hàng nhận hàng:</b> ${info.customerName} <br>
        <b>Địa chỉ giao hàng:</b> ${info.customerAddress || '-'} <br>
        <b>Thông tin vận chuyển:</b> Xe biển số <b>${d.truckPlate}</b> — Tài xế: <b>${d.driverName}</b> (${d.driverPhone})
      </div>

      <table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:16px;">
        <thead>
          <tr style="background:#1e3a8a;color:#fff;">
            <th style="border:1px solid #1e3a8a;padding:8px;width:45px;">STT</th>
            <th style="border:1px solid #1e3a8a;padding:8px;text-align:left;">Mã dòng / Mã SP</th>
            <th style="border:1px solid #1e3a8a;padding:8px;text-align:left;">Tên hàng hóa / Quy cách</th>
            <th style="border:1px solid #1e3a8a;padding:8px;text-align:right;width:100px;">SL Giao</th>
            <th style="border:1px solid #1e3a8a;padding:8px;text-align:left;">Ghi chú</th>
          </tr>
        </thead>
        <tbody>
          ${db.deliveries.filter(x => (x.slipNo || x.dnNo) === (head.slipNo || head.dnNo)).sort((x,y) => x.dnNo.localeCompare(y.dnNo, undefined, {numeric:true})).map((d, n) => {
            const p = db.poLines.find(p => p.poNo === d.poNo && p.lineCode === d.lineCode);
            const info = dlvInfo(d);
            return `<tr>
            <td style="border:1px solid #cbd5e1;padding:8px;text-align:center;">${n+1}</td>
            <td style="border:1px solid #cbd5e1;padding:8px;"><b>${d.lineCode}</b> • ${info.itemCode}</td>
            <td style="border:1px solid #cbd5e1;padding:8px;"><b>${d.tmName || info.itemName}</b><br><span style="font-size:11px;color:#64748b;">Báo giá: ${d.quotationNo} | PO: ${d.poNo}</span></td>
            <td style="border:1px solid #cbd5e1;padding:8px;text-align:right;"><b>${fmtNum(d.deliveredQty)}</b></td>
            <td style="border:1px solid #cbd5e1;padding:8px;">${d.statusNote || '-'}</td>
          </tr>`; }).join('')}
        </tbody>
      </table>

      <div style="display:flex;justify-content:space-between;text-align:center;font-size:12px;margin-top:28px;">
        <div style="width:32%;"><b>NGƯỜI LẬP PHIẾU</b><br><span style="font-size:11px;color:#64748b;">(Ký, ghi rõ họ tên)</span></div>
        <div style="width:32%;"><b>NGƯỜI VẬN CHUYỂN</b><br><span style="font-size:11px;color:#64748b;">(${d.driverName})</span></div>
        <div style="width:32%;"><b>ĐẠI DIỆN KHÁCH HÀNG NHẬN</b><br><span style="font-size:11px;color:#64748b;">(Ký nhận, ghi rõ họ tên)</span></div>
      </div>
    </div>
  `;
  window.print();
  setTimeout(() => { pa.classList.add('hidden'); pa.innerHTML = ''; }, 500);
}

// ============================================================================
// MODULE 10: KẾ TOÁN (HÓA ĐƠN ĐẦU RA & ĐẦU VÀO)
// Nguồn dữ liệu duy nhất: db.poLines (dòng PO) + db.outInvoices (mỗi bản ghi = 1 dòng PO trên 1 hóa đơn)
// Mọi con số (đã xuất HĐ, còn xuất được, số HĐ ở 05. Đơn hàng PO, công nợ AR...) đều được TÍNH LẠI từ db.outInvoices
// nên không lưu trùng & tự đồng bộ giữa các mục.
// ============================================================================
let accFilters = { poNo: '', quotationNo: '', itemCode: '', invNo: '', status: 'ALL', onlyOpen: true };
let accListFilters = { invNo: '', customer: '', poNo: '', status: 'ALL' };
let accDraft = { lines: {}, invNo: '', invDate: '', dueDate: '', dueTouched: false, status: 'UNPAID', paid: '' };

function accToday() {
  const d = new Date(), p = x => String(x).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}
function accAddDays(dateStr, n) {
  const d = new Date(dateStr + 'T00:00:00'); if (isNaN(d)) return '';
  d.setDate(d.getDate() + n);
  const p = x => String(x).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}
function accEsc(s) { return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function accJs(s) { return String(s ?? '').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/"/g, '&quot;'); }
function accNextInvNo() {
  const nums = db.outInvoices.map(i => String(i.invNo)).filter(s => /^\d+$/.test(s)).map(Number);
  const next = (nums.length ? Math.max(...nums) : 418) + 1;
  return String(next).padStart(7, '0');
}

// --- Tính toán từ nguồn dữ liệu gốc ---------------------------------------
function accBilledQty(poNo, lineCode, excludeInvNo = null) {
  return db.outInvoices
    .filter(i => i.poNo === poNo && i.lineCode === lineCode && i.invNo !== excludeInvNo)
    .reduce((s, i) => s + Number(i.qtyBilled || 0), 0);
}
function accLineRows() {
  return db.poLines.map(p => {
    const r = resolvePOLineFull(p);
    const billed = accBilledQty(r.poNo, r.lineCode);
    const remaining = Math.max(0, r.qty - billed);
    return { ...r, billed, remaining };
  });
}
function accItemOfInvoice(rec) {
  const q = db.quotations.find(x => x.quotationNo === rec.quotationNo);
  const line = q ? q.lines.find(l => l.lineCode === rec.lineCode) : null;
  return { itemCode: line ? line.itemCode : rec.lineCode, itemName: line ? line.itemName : '' };
}
function accGroupOut() {
  const m = new Map();
  db.outInvoices.forEach(r => { if (!m.has(r.invNo)) m.set(r.invNo, []); m.get(r.invNo).push(r); });
  const today = accToday();
  return [...m.entries()].map(([invNo, rows]) => {
    const amount = rows.reduce((s, x) => s + Number(x.amount || 0), 0);
    const paid = rows.reduce((s, x) => s + Number(x.paidAmount || 0), 0);
    const rem = amount - paid;
    const dueDate = rows[0].dueDate || '';
    const status = rem <= 0 ? 'PAID' : paid > 0 ? 'PARTIAL' : 'UNPAID';
    return {
      invNo, rows, invDate: rows[0].invDate, dueDate, customerId: rows[0].customerId,
      amount, paid, rem, status, overdue: rem > 0 && !!dueDate && dueDate < today,
      qtyTotal: rows.reduce((s, x) => s + Number(x.qtyBilled || 0), 0)
    };
  });
}
const ACC_STATUS = {
  UNPAID: { label: 'Chưa thanh toán', cls: 'bg-slate-100 text-slate-700 border-slate-300' },
  PARTIAL: { label: 'Thanh toán một phần', cls: 'bg-amber-50 text-amber-800 border-amber-200' },
  PAID: { label: 'Đã thanh toán', cls: 'bg-emerald-50 text-emerald-800 border-emerald-200' }
};
function accStatusBadge(g) {
  const s = ACC_STATUS[g.status];
  return `<span class="px-2 py-0.5 rounded border text-[11px] font-semibold ${s.cls}">${s.label}</span>` +
    (g.overdue ? ` <span class="px-2 py-0.5 rounded border text-[11px] font-semibold bg-rose-50 text-rose-700 border-rose-200">Quá hạn</span>` : '');
}
// Chia số tiền đã thu cho các dòng theo thứ tự (không vượt quá giá trị từng dòng)
function accAllocatePaid(rows, totalPaid) {
  let left = Math.max(0, Number(totalPaid) || 0);
  rows.forEach(r => { const take = Math.min(Number(r.amount || 0), left); r.paidAmount = take; left -= take; });
}



// --- Lọc & xuất Excel cho tab Hóa đơn đầu vào / đầu ra ---------------------------------
function accInStatus(i) {
  const rem = Number(i.amount) - Number(i.paidAmount || 0);
  return { status: rem <= 0 ? 'PAID' : Number(i.paidAmount) > 0 ? 'PARTIAL' : 'UNPAID', overdue: rem > 0 && !!i.dueDate && i.dueDate < accToday(), rem };
}
function accMatchIn(i) {
  const f = accInFilters, has = (a, b) => !b.trim() || String(a || '').toLowerCase().includes(b.trim().toLowerCase());
  if (!has(i.invNo, f.invNo) || !has(accParty('IN', i.supplierId), f.supplier) || !has(i.mpoNo, f.mpoNo)) return false;
  const s = accInStatus(i);
  return f.status === 'ALL' || (f.status === 'OVERDUE' ? s.overdue : s.status === f.status);
}
function updateAccIn(key, val, inputId) {
  accInFilters[key] = val;
  if (paginationState.acc_in) paginationState.acc_in.page = 1;
  renderMain();
  const inp = inputId ? document.getElementById(inputId) : null;
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function resetAccIn() { accInFilters = { invNo: '', supplier: '', mpoNo: '', status: 'ALL' }; renderMain(); }
function accExportOut() {
  const rows = [];
  accGroupOut().filter(accMatchGroup).forEach(g => {
    const cust = accParty('OUT', g.customerId);
    g.rows.forEach(i => {
      const it = accItemOfInvoice(i);
      rows.push([g.invNo, i.invDate, cust, i.poNo, i.quotationNo, it.itemCode, it.itemName, i.qtyBilled, i.amount, i.paidAmount, i.amount - i.paidAmount, g.dueDate || '', ACC_STATUS[g.status].label + (g.overdue ? ' (Quá hạn)' : '')]);
    });
  });
  if (!rows.length) { showToast('Không có hóa đơn nào để xuất theo bộ lọc hiện tại!', 'error'); return; }
  exportExcelXLSX('CTS_Hoa_Don_Dau_Ra.xlsx', 'HoaDonDauRa',
    ['Số HĐ', 'Ngày HĐ', 'Khách hàng', 'Số PO', 'Báo giá', 'Mã hàng', 'Tên hàng', 'SL xuất HĐ', 'Giá trị', 'Đã thu', 'Còn phải thu', 'Hạn TT', 'Trạng thái'], rows);
}
function accExportIn() {
  const rows = db.inInvoices.filter(accMatchIn).map(i => {
    const s = accInStatus(i);
    return [i.invNo, i.invDate, accParty('IN', i.supplierId), i.mpoNo || '', i.description || '', i.amount, i.paidAmount || 0, s.rem, i.dueDate || '', ACC_STATUS[s.status].label + (s.overdue ? ' (Quá hạn)' : '')];
  });
  if (!rows.length) { showToast('Không có hóa đơn nào để xuất theo bộ lọc hiện tại!', 'error'); return; }
  exportExcelXLSX('CTS_Hoa_Don_Dau_Vao.xlsx', 'HoaDonDauVao',
    ['Số HĐ đầu vào', 'Ngày HĐ', 'Nhà cung cấp', 'PO mua / Chứng từ', 'Diễn giải', 'Giá trị', 'Đã trả', 'Còn phải trả', 'Hạn TT', 'Trạng thái'], rows);
}

// --- Sổ thanh toán & lịch sử hóa đơn (db.payments, db.accHistory) -------------------
let accHistFilters = { kind: 'ALL', invNo: '', ref: '', from: '', to: '' };
function accId(p) { return p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
function accNow() {
  const d = new Date(), p = x => String(x).padStart(2, '0');
  return `${accToday()} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}
function accParty(type, id) {
  const o = type === 'OUT' ? db.customers.find(c => c.id === id) : db.suppliers.find(s => s.id === id);
  return o ? o.name : (id || '-');
}
function accLog(kind, invNo, party, refs, detail, amount) {
  if (!Array.isArray(db.accHistory)) db.accHistory = [];
  db.accHistory.push({ id: accId('H'), time: accNow(), date: accToday(), user: getCurrentUser()?.name || 'Hệ thống', kind, invNo, party, refs: refs || '', detail: detail || '', amount: Number(amount) || 0 });
}
function accAddPayment(type, invNo, party, amount, opt = {}) {
  if (!Array.isArray(db.payments)) db.payments = [];
  db.payments.push({
    id: accId('PAY'), type, invNo, party, amount: Number(amount) || 0,
    date: opt.date || accToday(), method: opt.method || 'Chuyển khoản', note: opt.note || '',
    user: opt.user || getCurrentUser()?.name || 'Hệ thống', time: opt.time || accNow()
  });
}
function accReversePaid(rows, amount) {
  let left = Math.max(0, Number(amount) || 0);
  for (let k = rows.length - 1; k >= 0 && left > 0; k--) { const take = Math.min(Number(rows[k].paidAmount || 0), left); rows[k].paidAmount -= take; left -= take; }
}
function accItemsText(rows) {
  return rows.map(r => `${r.poNo} • ${accItemOfInvoice(r).itemCode} × ${fmtNum(r.qtyBilled)}`).join('; ');
}
// Bổ sung dữ liệu có sẵn vào sổ (chạy 1 lần, không trùng): số đã thu cũ → "Số dư đầu kỳ", HĐ cũ → 1 dòng lịch sử
function accEnsureLedger() {
  let changed = false;
  if (!Array.isArray(db.payments)) { db.payments = []; changed = true; }
  if (!Array.isArray(db.accHistory)) { db.accHistory = []; changed = true; }
  const paidOf = (t, n) => db.payments.filter(p => p.type === t && p.invNo === n).reduce((s, p) => s + Number(p.amount || 0), 0);
  const hasIssue = (k, n) => db.accHistory.some(h => h.kind === k && h.invNo === n);
  accGroupOut().forEach(g => {
    const party = accParty('OUT', g.customerId);
    if (!hasIssue('OUT_ISSUE', g.invNo)) {
      db.accHistory.push({ id: accId('H'), time: g.invDate + ' 00:00:00', date: g.invDate, user: 'Hệ thống', kind: 'OUT_ISSUE', invNo: g.invNo, party, refs: [...new Set(g.rows.map(r => r.poNo))].join(', '), detail: accItemsText(g.rows) + ' (dữ liệu có sẵn)', amount: g.amount }); changed = true;
    }
    const gap = g.paid - paidOf('OUT', g.invNo);
    if (gap > 0) { accAddPayment('OUT', g.invNo, party, gap, { date: g.invDate, method: 'Số dư đầu kỳ', note: 'Số đã thu có sẵn trước khi có sổ thu tiền', user: 'Hệ thống', time: g.invDate + ' 00:00:00' }); changed = true; }
  });
  db.inInvoices.forEach(i => {
    const party = accParty('IN', i.supplierId);
    if (!hasIssue('IN_ADD', i.invNo)) {
      db.accHistory.push({ id: accId('H'), time: i.invDate + ' 00:00:00', date: i.invDate, user: 'Hệ thống', kind: 'IN_ADD', invNo: i.invNo, party, refs: i.mpoNo || '', detail: (i.description || '') + ' (dữ liệu có sẵn)', amount: i.amount }); changed = true;
    }
    const gap = Number(i.paidAmount || 0) - paidOf('IN', i.invNo);
    if (gap > 0) { accAddPayment('IN', i.invNo, party, gap, { date: i.invDate, method: 'Số dư đầu kỳ', note: 'Số đã trả có sẵn trước khi có sổ thanh toán', user: 'Hệ thống', time: i.invDate + ' 00:00:00' }); changed = true; }
  });
  if (changed) saveDB();
}
function accInvInfo(type, invNo) {
  if (type === 'OUT') {
    const g = accGroupOut().find(x => x.invNo === invNo); if (!g) return null;
    return { amount: g.amount, paid: g.paid, party: accParty('OUT', g.customerId), dueDate: g.dueDate };
  }
  const i = db.inInvoices.find(x => x.invNo === invNo); if (!i) return null;
  return { amount: Number(i.amount), paid: Number(i.paidAmount || 0), party: accParty('IN', i.supplierId), dueDate: i.dueDate };
}
function accRemoveOut(invNo) {
  const rows = db.outInvoices.filter(i => i.invNo === invNo);
  if (!rows.length) return;
  accLog('OUT_DELETE', invNo, accParty('OUT', rows[0].customerId), [...new Set(rows.map(r => r.poNo))].join(', '), 'Xóa hóa đơn: ' + accItemsText(rows), rows.reduce((s, r) => s + Number(r.amount || 0), 0));
  db.outInvoices = db.outInvoices.filter(i => i.invNo !== invNo);
  db.payments = (db.payments || []).filter(p => !(p.type === 'OUT' && p.invNo === invNo));
}
function accRemoveIn(invNo) {
  const i = db.inInvoices.find(x => x.invNo === invNo);
  if (!i) return;
  accLog('IN_DELETE', invNo, accParty('IN', i.supplierId), i.mpoNo || '', 'Xóa hóa đơn: ' + (i.description || ''), i.amount);
  db.inInvoices = db.inInvoices.filter(x => x.invNo !== invNo);
  db.payments = (db.payments || []).filter(p => !(p.type === 'IN' && p.invNo === invNo));
}

// --- Bộ lọc ---------------------------------------------------------------
function updateAccFilter(key, val, inputId) {
  accFilters[key] = val;
  if (paginationState.acc_lines) paginationState.acc_lines.page = 1;
  if (paginationState.acc_out) paginationState.acc_out.page = 1;
  renderMain();
  const inp = inputId ? document.getElementById(inputId) : null;
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function resetAccFilters() {
  accFilters = { poNo: '', quotationNo: '', itemCode: '', invNo: '', status: 'ALL', onlyOpen: true };
  renderMain();
}
function updateAccInvoiceFilter(val) {
  accInvoiceFilter = val;
  renderMain();
  const inp = document.getElementById('accInvFilterInput');
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function accMatchLine(r) {
  const f = accFilters, has = (a, b) => !b.trim() || String(a || '').toLowerCase().includes(b.trim().toLowerCase());
  return has(r.poNo, f.poNo) && has(r.quotationNo, f.quotationNo) && has(r.itemCode, f.itemCode);
}
function accMatchGroup(g) {
  const f = accListFilters, has = (a, b) => !b.trim() || String(a || '').toLowerCase().includes(b.trim().toLowerCase());
  if (!has(g.invNo, f.invNo)) return false;
  if (!has(accParty('OUT', g.customerId), f.customer)) return false;
  if (f.status === 'OVERDUE' ? !g.overdue : (f.status !== 'ALL' && g.status !== f.status)) return false;
  return !f.poNo.trim() || g.rows.some(rec => has(rec.poNo, f.poNo));
}

// --- Bản nháp hóa đơn đang lập (các dòng đã chọn + thông tin HĐ) ---------------
function accToggleLine(polId, checked) {
  const row = accLineRows().find(r => r.id === polId);
  if (!row || row.remaining <= 0) return;
  if (checked) {
    const delivered = Math.max(0, row.totalDelivered - row.billed);
    accDraft.lines[polId] = delivered > 0 ? Math.min(delivered, row.remaining) : row.remaining;
    if (!accDraft.invNo) accDraft.invNo = accNextInvNo();
    if (!accDraft.invDate) accDraft.invDate = accToday();
    if (!accDraft.dueTouched && !accDraft.dueDate) accDraft.dueDate = accAddDays(accDraft.invDate, 30);
  } else {
    delete accDraft.lines[polId];
  }
  renderMain();
}
function accToggleAllLines(ids, checked) {
  ids.forEach(id => {
    if (checked && accDraft.lines[id] === undefined) {
      const row = accLineRows().find(r => r.id === id);
      if (row && row.remaining > 0) {
        const delivered = Math.max(0, row.totalDelivered - row.billed);
        accDraft.lines[id] = delivered > 0 ? Math.min(delivered, row.remaining) : row.remaining;
      }
    } else if (!checked) delete accDraft.lines[id];
  });
  if (checked && Object.keys(accDraft.lines).length) {
    if (!accDraft.invNo) accDraft.invNo = accNextInvNo();
    if (!accDraft.invDate) accDraft.invDate = accToday();
    if (!accDraft.dueTouched && !accDraft.dueDate) accDraft.dueDate = accAddDays(accDraft.invDate, 30);
  }
  renderMain();
}
function accSetQty(polId, val) {
  accDraft.lines[polId] = val === '' ? 0 : Number(val);
  const row = accLineRows().find(r => r.id === polId);
  const cell = document.getElementById('accamt_' + polId);
  if (cell && row) cell.textContent = fmtMoney((Number(val) || 0) * row.unitPrice);
  accRefreshSummary();
}
function accSetField(key, val) {
  accDraft[key] = val;
  if (key === 'dueDate') accDraft.dueTouched = true;
  if (key === 'invDate' && !accDraft.dueTouched) {
    accDraft.dueDate = accAddDays(val, 30);
    const d = document.getElementById('acc_due'); if (d) d.value = accDraft.dueDate;
  }
  if (key === 'status') {
    const box = document.getElementById('acc_paid_box'); if (box) box.style.display = val === 'PARTIAL' ? '' : 'none';
  }
  accRefreshSummary();
}
function accClearDraft() {
  accDraft = { lines: {}, invNo: '', invDate: '', dueDate: '', dueTouched: false, status: 'UNPAID', paid: '' };
  renderMain();
}
function accComputeDraft() {
  const all = accLineRows();
  const items = Object.keys(accDraft.lines).map(id => {
    const r = all.find(x => x.id === id); if (!r) return null;
    const qty = Number(accDraft.lines[id]) || 0;
    return { r, qty, amount: qty * r.unitPrice };
  }).filter(Boolean);
  const total = items.reduce((s, x) => s + x.amount, 0);
  const errors = [], infos = [];
  const custSet = new Set(items.map(x => x.r.customerId));
  if (items.length === 0) errors.push('Chọn ít nhất 1 dòng hàng ở bảng phía trên.');
  if (custSet.size > 1) errors.push('Một hóa đơn chỉ xuất cho 1 khách hàng — hiện đang chọn ' + custSet.size + ' khách hàng khác nhau.');
  items.forEach(x => {
    if (x.qty <= 0) errors.push(`${x.r.poNo} • ${x.r.lineCode}: số lượng xuất phải > 0.`);
    else if (x.qty > x.r.remaining) errors.push(`${x.r.poNo} • ${x.r.lineCode}: SL xuất (${fmtNum(x.qty)}) vượt số còn được xuất HĐ (${fmtNum(x.r.remaining)}).`);
    else if (x.qty > Math.max(0, x.r.totalDelivered - x.r.billed)) infos.push(`${x.r.poNo} • ${x.r.lineCode}: SL xuất HĐ lớn hơn SL đã giao thực tế (${fmtNum(x.r.totalDelivered)}).`);
  });
  const invNo = accDraft.invNo.trim();
  const existing = invNo ? db.outInvoices.filter(i => i.invNo === invNo) : [];
  const append = existing.length > 0;
  if (!invNo) errors.push('Chưa nhập Số hóa đơn (*).');
  if (!accDraft.invDate) errors.push('Chưa nhập Ngày hóa đơn (*).');
  if (accDraft.dueDate && accDraft.invDate && accDraft.dueDate < accDraft.invDate) errors.push('Hạn thanh toán không được trước Ngày hóa đơn.');
  if (append) {
    if (items.length && existing[0].customerId !== items[0].r.customerId) errors.push(`Số HĐ ${invNo} đã tồn tại cho khách hàng khác.`);
    else infos.push(`Số HĐ ${invNo} đã có — các dòng đang chọn sẽ được THÊM vào hóa đơn này (giữ nguyên ngày HĐ, hạn TT và số tiền đã thu của HĐ gốc).`);
  }
  if (!append && accDraft.status === 'PARTIAL') {
    const p = Number(accDraft.paid) || 0;
    if (p <= 0 || (total > 0 && p >= total)) errors.push('Thanh toán một phần: số tiền đã thu phải > 0 và nhỏ hơn tổng giá trị hóa đơn.');
  }
  return { items, total, errors, infos, append, invNo };
}
function accRefreshSummary() {
  const box = document.getElementById('accSummaryBox');
  if (box) box.innerHTML = accSummaryHtml();
}
function accSummaryHtml() {
  const d = accComputeDraft();
  const cust = d.items.length ? db.customers.find(c => c.id === d.items[0].r.customerId) : null;
  return `
    <div class="flex flex-wrap items-center gap-x-6 gap-y-1 text-xs mb-2">
      <div>Đã chọn: <b class="text-blue-800">${d.items.length}</b> dòng hàng</div>
      <div>Khách hàng: <b>${accEsc(cust ? cust.name : '-')}</b></div>
      <div>Tổng giá trị HĐ: <b class="text-emerald-700 text-sm">${fmtMoney(d.total)}</b></div>
    </div>
    ${d.errors.length ? `<ul class="text-[11px] text-rose-700 list-disc pl-5 mb-2 space-y-0.5">${d.errors.map(e => `<li>${accEsc(e)}</li>`).join('')}</ul>` : ''}
    ${d.infos.length ? `<ul class="text-[11px] text-amber-800 list-disc pl-5 mb-2 space-y-0.5">${d.infos.map(e => `<li>${accEsc(e)}</li>`).join('')}</ul>` : ''}
    <div class="flex gap-2">
      <button onclick="saveOutInvoiceFromDraft()" ${d.errors.length ? 'disabled' : ''} class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold hover:bg-blue-900 disabled:opacity-40 disabled:cursor-not-allowed">${d.append ? 'Thêm vào hóa đơn ' + accEsc(d.invNo) : 'Xuất hóa đơn đầu ra'}</button>
      <button onclick="accClearDraft()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 rounded-lg text-xs font-semibold">Bỏ chọn / Làm mới</button>
    </div>`;
}

function saveOutInvoiceFromDraft() {
  const d = accComputeDraft();
  if (d.errors.length) { showToast(d.errors[0], 'error'); return; }
  const invNo = d.invNo;
  const ex = d.append ? db.outInvoices.find(i => i.invNo === invNo) : null;
  const header = ex ? { invDate: ex.invDate, dueDate: ex.dueDate } : { invDate: accDraft.invDate, dueDate: accDraft.dueDate };
  d.items.forEach(x => {
    const dup = db.outInvoices.find(i => i.invNo === invNo && i.poNo === x.r.poNo && i.lineCode === x.r.lineCode);
    if (dup) { dup.qtyBilled = Number(dup.qtyBilled) + x.qty; dup.amount = Number(dup.amount) + x.amount; }
    else db.outInvoices.unshift({
      invNo, invDate: header.invDate, poNo: x.r.poNo, lineCode: x.r.lineCode, quotationNo: x.r.quotationNo,
      customerId: x.r.customerId, qtyBilled: x.qty, amount: x.amount, paidAmount: 0, dueDate: header.dueDate
    });
  });
  const party = accParty('OUT', d.items[0].r.customerId);
  const refs = [...new Set(d.items.map(x => x.r.poNo))].join(', ');
  const itemsTxt = d.items.map(x => `${x.r.poNo} • ${x.r.itemCode} × ${fmtNum(x.qty)}`).join('; ');
  if (!d.append) {
    const paidTotal = accDraft.status === 'PAID' ? d.total : accDraft.status === 'PARTIAL' ? Number(accDraft.paid) || 0 : 0;
    accAllocatePaid(db.outInvoices.filter(i => i.invNo === invNo), paidTotal);
    if (paidTotal > 0) accAddPayment('OUT', invNo, party, paidTotal, { date: header.invDate, method: 'Chuyển khoản', note: 'Thu khi xuất hóa đơn' });
  }
  accLog(d.append ? 'OUT_APPEND' : 'OUT_ISSUE', invNo, party, refs, itemsTxt, d.total);
  logAudit('Kế toán', d.append ? 'Thêm dòng vào HĐ đầu ra' : 'Xuất HĐ đầu ra', `HĐ ${invNo}: ${itemsTxt} (${fmtMoney(d.total)})`);
  accDraft = { lines: {}, invNo: '', invDate: '', dueDate: '', dueTouched: false, status: 'UNPAID', paid: '' };
  saveDB(); renderMain();
  showToast(`Đã lưu hóa đơn ${invNo} — Số HĐ tự cập nhật sang 05. Đơn hàng PO!`, 'success');
}

// --- Giao diện chính ------------------------------------------------------
function renderAccounting(container) {
  accEnsureLedger();
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canAdd = isAdmin || can('accounting', 'add');
  const canEdit = isAdmin || can('accounting', 'edit');
  const canDel = isAdmin || can('accounting', 'del');
  const groups = accGroupOut();
  const totalAR = groups.reduce((s, g) => s + g.rem, 0);
  const overdueAR = groups.filter(g => g.overdue).reduce((s, g) => s + g.rem, 0);
  const totalAP = db.inInvoices.reduce((s, i) => s + (i.amount - i.paidAmount), 0);
  const unbilledLines = accLineRows().filter(r => r.remaining > 0).length;

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">10. Kế toán: Hóa đơn Đầu ra, Đầu vào & Công nợ AR/AP</h1>
        <p class="text-xs text-slate-500">Chọn dòng hàng theo PO / Báo giá / Mã hàng → nhập thông tin hóa đơn một lần. Số HĐ, SL đã xuất, công nợ tự đồng bộ sang 05. Đơn hàng PO, Báo cáo & Dashboard.</p>
      </div>
      ${accountingSubTab === 'in_inv' && canAdd ? `<button onclick="openInInvoiceModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Nhập Hóa đơn đầu vào</button>` : ''}
    </div>

    <div class="grid grid-cols-1 md:grid-cols-4 gap-3 mb-5">
      <div class="bg-white p-3.5 rounded-xl border border-slate-200"><div class="text-[11px] text-slate-500">Phải thu khách hàng (AR)</div><div class="text-lg font-bold text-blue-800 mt-0.5">${fmtMoney(totalAR)}</div><div class="text-[11px] text-slate-500">${groups.length} hóa đơn đầu ra</div></div>
      <div class="bg-white p-3.5 rounded-xl border border-slate-200"><div class="text-[11px] text-slate-500">AR quá hạn</div><div class="text-lg font-bold ${overdueAR > 0 ? 'text-rose-700' : 'text-slate-700'} mt-0.5">${fmtMoney(overdueAR)}</div><div class="text-[11px] text-slate-500">${groups.filter(g => g.overdue).length} hóa đơn</div></div>
      <div class="bg-white p-3.5 rounded-xl border border-slate-200"><div class="text-[11px] text-slate-500">Phải trả nhà cung cấp (AP)</div><div class="text-lg font-bold text-rose-700 mt-0.5">${fmtMoney(totalAP)}</div><div class="text-[11px] text-slate-500">${db.inInvoices.length} hóa đơn đầu vào</div></div>
      <div class="bg-white p-3.5 rounded-xl border border-slate-200"><div class="text-[11px] text-slate-500">Dòng PO còn có thể xuất HĐ</div><div class="text-lg font-bold text-indigo-700 mt-0.5">${unbilledLines}</div><div class="text-[11px] text-slate-500">chưa xuất đủ số lượng</div></div>
    </div>

    <div class="flex gap-2 border-b border-slate-200 mb-4">
      <button onclick="accountingSubTab='out_new'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${accountingSubTab === 'out_new' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">1. Xuất Hóa đơn Đầu ra</button>
      <button onclick="accountingSubTab='out_inv'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${accountingSubTab === 'out_inv' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">2. Danh sách HĐ Đầu ra & Công nợ AR (${groups.length})</button>
      <button onclick="accountingSubTab='in_inv'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${accountingSubTab === 'in_inv' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">3. Hóa đơn Đầu vào & Công nợ AP (${db.inInvoices.length})</button>
      <button onclick="accountingSubTab='history'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${accountingSubTab === 'history' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">4. Lịch sử Hóa đơn & Thanh toán (${(db.accHistory || []).length + (db.payments || []).length})</button>
    </div>

    <div id="accountingSubContainer"></div>
  `;

  const sub = document.getElementById('accountingSubContainer');
  if (accountingSubTab === 'out_new') renderAccNew(sub, { canAdd });
  else if (accountingSubTab === 'out_inv') renderAccList(sub, { canEdit, canDel, groups });
  else if (accountingSubTab === 'history') renderAccHistory(sub);
  else renderAccIn(sub, { canEdit, canDel });
}

// Tab 1: Xuất hóa đơn đầu ra (lọc PO / Báo giá / Mã hàng → chọn dòng → nhập thông tin hóa đơn)
function renderAccNew(sub, { canAdd }) {
  const f = accFilters;
  const hasFilter = !!(f.poNo.trim() || f.quotationNo.trim() || f.itemCode.trim());
  let lineRows = accLineRows().filter(accMatchLine);
  if (f.onlyOpen) lineRows = lineRows.filter(r => r.remaining > 0 || accDraft.lines[r.id] !== undefined);
  if (!paginationState.acc_lines) paginationState.acc_lines = { page: 1, pageSize: 10 };
  const lm = getPaginatedData('acc_lines', lineRows);
  const selectableIds = lm.pagedItems.filter(r => r.remaining > 0).map(r => r.id);
  const allChecked = selectableIds.length > 0 && selectableIds.every(id => accDraft.lines[id] !== undefined);
  const filterInput = (key, id, label, ph) => `
    <div><label class="block font-semibold text-slate-600 mb-1">${label}</label>
    <input id="${id}" type="text" value="${accEsc(f[key])}" oninput="updateAccFilter('${key}', this.value, '${id}')" placeholder="${ph}" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white focus:outline-none focus:border-blue-600"></div>`;
  sub.innerHTML = `
    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 items-end text-xs">
        ${filterInput('poNo', 'accf_po', 'Lọc theo Số PO', 'VD: PO-2026-015')}
        ${filterInput('quotationNo', 'accf_qt', 'Lọc theo Số báo giá', 'VD: QT-2026-001')}
        ${filterInput('itemCode', 'accf_code', 'Lọc theo Mã hàng', 'VD: ITEM-001')}
        <div class="flex items-center gap-2">
          ${hasFilter ? `<button onclick="resetAccFilters()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100">Xóa lọc</button>` : ''}
          <span class="text-[11px] text-slate-500">Khớp <b>${lineRows.length}</b> dòng hàng</span>
        </div>
      </div>
    </div>
    ${canAdd ? '' : `<div class="p-3 rounded-xl bg-amber-50 border border-amber-200 text-xs text-amber-800 mb-4">Bạn chưa có quyền xuất hóa đơn đầu ra. Xem danh sách hóa đơn ở tab 2.</div>`}
    ${canAdd ? `
    <div class="mb-5 bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
        <div class="text-xs font-bold text-slate-800">Bước 1 — Chọn dòng hàng cần xuất hóa đơn <span class="font-normal text-slate-500">(theo kết quả lọc ở trên)</span></div>
        <label class="flex items-center gap-1.5 text-xs text-slate-600 cursor-pointer"><input type="checkbox" ${f.onlyOpen ? 'checked' : ''} onchange="updateAccFilter('onlyOpen', this.checked)"> Chỉ hiện dòng chưa xuất đủ HĐ</label>
      </div>
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead><tr>
            <th class="w-8"><input type="checkbox" ${allChecked ? 'checked' : ''} ${selectableIds.length ? '' : 'disabled'} onchange="accToggleAllLines(${JSON.stringify(selectableIds).replace(/"/g, "'")}, this.checked)"></th>
            <th>Số PO</th><th>Báo giá</th><th>Mã hàng / Tên hàng</th><th>Khách hàng</th>
            <th class="text-right">SL PO</th><th class="text-right">Đã giao</th><th class="text-right">Đã xuất HĐ</th><th class="text-right">Còn xuất được</th>
            <th class="text-right">Đơn giá</th><th class="text-right w-28">SL xuất HĐ lần này</th><th class="text-right">Thành tiền</th>
          </tr></thead>
          <tbody>
            ${lm.pagedItems.length === 0 ? `<tr><td colspan="12" class="text-center py-6 text-xs text-slate-500">Không có dòng hàng nào khớp bộ lọc${f.onlyOpen ? ' (đang ẩn các dòng đã xuất đủ HĐ)' : ''}.</td></tr>` : lm.pagedItems.map(r => {
    const checked = accDraft.lines[r.id] !== undefined;
    const qty = checked ? accDraft.lines[r.id] : '';
    const done = r.remaining <= 0;
    return `
              <tr class="${checked ? 'row-selected' : ''} ${done ? 'opacity-60' : ''}">
                <td><input type="checkbox" ${checked ? 'checked' : ''} ${done ? 'disabled' : ''} onchange="accToggleLine('${accJs(r.id)}', this.checked)"></td>
                <td class="font-bold text-blue-800">${accEsc(r.poNo)}</td>
                <td class="text-xs">${accEsc(r.quotationNo)}</td>
                <td><div class="font-bold text-indigo-700">${accEsc(r.itemCode)} <span class="text-slate-400 font-normal">(${accEsc(r.lineCode)})</span></div><div class="text-[11px] text-slate-500 max-w-[220px] truncate">${accEsc(r.itemName)}</div></td>
                <td class="max-w-[150px] truncate">${accEsc(r.customerName)}</td>
                <td class="text-right">${fmtNum(r.qty)}</td>
                <td class="text-right">${fmtNum(r.totalDelivered)}</td>
                <td class="text-right">${fmtNum(r.billed)}</td>
                <td class="text-right font-bold ${done ? 'text-emerald-700' : 'text-rose-700'}">${done ? 'Đã xuất đủ' : fmtNum(r.remaining)}</td>
                <td class="text-right">${fmtMoney(r.unitPrice)}</td>
                <td class="text-right">${checked ? `<input type="number" min="0" max="${r.remaining}" step="any" value="${qty}" oninput="accSetQty('${accJs(r.id)}', this.value)" class="w-24 border border-blue-300 rounded px-2 py-1 text-right font-bold text-blue-800 bg-white">` : '<span class="text-slate-300">—</span>'}</td>
                <td class="text-right font-semibold text-emerald-700" id="accamt_${accEsc(r.id)}">${checked ? fmtMoney((Number(qty) || 0) * r.unitPrice) : ''}</td>
              </tr>`;
  }).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('acc_lines', lm)}
    </div>

    <div class="mb-5 bg-white rounded-xl border-2 ${Object.keys(accDraft.lines).length ? 'border-blue-300' : 'border-slate-200'} p-4">
      <div class="text-xs font-bold text-slate-800 mb-3">Bước 2 — Thông tin hóa đơn cho các mã hàng đã chọn</div>
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 text-xs mb-3">
        <div><label class="block font-semibold mb-1">Số hóa đơn <span class="text-rose-600">*</span></label>
          <input id="acc_invno" value="${accEsc(accDraft.invNo)}" oninput="accSetField('invNo', this.value)" placeholder="Gợi ý: ${accNextInvNo()}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono font-bold text-blue-800"></div>
        <div><label class="block font-semibold mb-1">Ngày hóa đơn <span class="text-rose-600">*</span></label>
          <input id="acc_invdate" type="date" value="${accEsc(accDraft.invDate)}" onchange="accSetField('invDate', this.value)" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Hạn thanh toán <span class="font-normal text-slate-400">(mặc định +30 ngày)</span></label>
          <input id="acc_due" type="date" value="${accEsc(accDraft.dueDate)}" onchange="accSetField('dueDate', this.value)" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
        <div><label class="block font-semibold mb-1">Trạng thái thanh toán</label>
          <select onchange="accSetField('status', this.value)" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 bg-white">
            ${Object.entries(ACC_STATUS).map(([k, v]) => `<option value="${k}" ${accDraft.status === k ? 'selected' : ''}>${v.label}</option>`).join('')}
          </select></div>
        <div id="acc_paid_box" style="${accDraft.status === 'PARTIAL' ? '' : 'display:none'}"><label class="block font-semibold mb-1">Số tiền đã thu (VNĐ)</label>
          <input id="acc_paid" type="number" min="0" value="${accEsc(accDraft.paid)}" oninput="accSetField('paid', this.value)" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      </div>
      <div id="accSummaryBox">${accSummaryHtml()}</div>
    </div>` : ''}
  `;
}

// Tab 2: Danh sách hóa đơn đầu ra & công nợ AR (lọc theo Số hóa đơn, Tên khách hàng, Số PO, Trạng thái)
function renderAccList(sub, { canEdit, canDel, groups }) {
  const f = accListFilters;
  const hasFilter = !!(f.invNo.trim() || f.customer.trim() || f.poNo.trim() || f.status !== 'ALL');
  const filtered = groups.filter(accMatchGroup);
  const gm = getPaginatedData('acc_out', filtered);
  const sel = getSelSet('out_inv');
  const gIds = gm.pagedItems.map(g => g.invNo);
  const inp = (key, id, label, ph) => `
    <div><label class="block font-semibold text-slate-600 mb-1">${label}</label>
    <input id="${id}" type="text" value="${accEsc(f[key])}" oninput="updateAccList('${key}', this.value, '${id}')" placeholder="${ph}" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white focus:outline-none focus:border-blue-600"></div>`;
  sub.innerHTML = `
    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 items-end text-xs">
        ${inp('invNo', 'accl_inv', 'Lọc theo Số hóa đơn', 'VD: 0000418')}
        ${inp('customer', 'accl_cus', 'Lọc theo Tên khách hàng', 'VD: Công ty TNHH Điện...')}
        ${inp('poNo', 'accl_po', 'Lọc theo Số PO', 'VD: PO-2026-015')}
        <div><label class="block font-semibold text-slate-600 mb-1">Trạng thái HĐ</label>
          <select onchange="updateAccList('status', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">
            ${[['ALL', 'Tất cả'], ['UNPAID', 'Chưa thanh toán'], ['PARTIAL', 'Thanh toán một phần'], ['PAID', 'Đã thanh toán'], ['OVERDUE', 'Quá hạn']].map(([v, l]) => `<option value="${v}" ${f.status === v ? 'selected' : ''}>${l}</option>`).join('')}
          </select></div>
        <div class="flex items-center gap-2 lg:col-span-2">
          ${hasFilter ? `<button onclick="resetAccList()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100">Xóa lọc</button>` : ''}
          <button onclick="accExportOut()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 rounded-lg font-semibold hover:bg-slate-50">Xuất Excel</button>
          <span class="text-[11px] text-slate-500">Khớp <b>${filtered.length}</b> hóa đơn</span>
        </div>
      </div>
    </div>
    <div class="text-xs font-bold text-slate-800 mb-2">Danh sách hóa đơn đầu ra đã xuất</div>
    ${renderBulkToolbar('out_inv', 'accounting', 'openBulkEditOutInvoicesModal', 'bulkDeleteOutInvoices')}
    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead><tr>
            <th class="w-8"><input type="checkbox" ${sel.size === gIds.length && gIds.length > 0 ? 'checked' : ''} onchange="toggleSelectAll('out_inv', ${JSON.stringify(gIds).replace(/"/g, "'")})"></th>
            <th>Số Hóa đơn</th><th>Ngày HĐ</th><th>Khách hàng</th><th>Dòng hàng trên hóa đơn</th>
            <th class="text-right">Giá trị HĐ</th><th class="text-right">Đã thu</th><th class="text-right">Còn phải thu</th><th>Hạn TT</th><th>Trạng thái</th><th class="text-right">Thao tác</th>
          </tr></thead>
          <tbody>
            ${gm.pagedItems.length === 0 ? `<tr><td colspan="11" class="text-center py-6 text-xs text-slate-500">Không có hóa đơn đầu ra nào khớp bộ lọc.</td></tr>` : gm.pagedItems.map(g => {
    const cust = db.customers.find(c => c.id === g.customerId);
    return `
              <tr class="${sel.has(g.invNo) ? 'row-selected' : ''}">
                <td><input type="checkbox" ${sel.has(g.invNo) ? 'checked' : ''} onchange="toggleRowSelect('out_inv','${accJs(g.invNo)}',event)"></td>
                <td class="font-bold text-blue-800 font-mono">${accEsc(g.invNo)}</td>
                <td>${accEsc(g.invDate)}</td>
                <td class="font-semibold max-w-[160px] truncate">${accEsc(cust?.name || g.customerId)}</td>
                <td><div class="flex flex-wrap gap-1">${g.rows.map(rec => `<span class="px-1.5 py-0.5 rounded bg-slate-100 border border-slate-200 text-[11px] whitespace-nowrap"><b>${accEsc(rec.poNo)}</b> • <span class="text-indigo-700 font-semibold">${accEsc(accItemOfInvoice(rec).itemCode)}</span> × ${fmtNum(rec.qtyBilled)}</span>`).join('')}</div></td>
                <td class="text-right font-bold">${fmtMoney(g.amount)}</td>
                <td class="text-right text-emerald-700 font-semibold">${fmtMoney(g.paid)}</td>
                <td class="text-right font-bold ${g.rem > 0 ? 'text-rose-700' : 'text-emerald-700'}">${fmtMoney(g.rem)}</td>
                <td>${accEsc(g.dueDate || '-')}</td>
                <td class="whitespace-nowrap">${accStatusBadge(g)}</td>
                <td class="text-right space-x-1 whitespace-nowrap">
                  ${g.rem > 0 && canEdit ? `<button onclick="openPaymentModal('OUT','${accJs(g.invNo)}')" class="px-2 py-1 bg-emerald-700 text-white rounded text-xs font-semibold hover:bg-emerald-800">Thu tiền</button>` : `<button onclick="openPaymentModal('OUT','${accJs(g.invNo)}')" class="px-2 py-1 bg-white border border-emerald-300 text-emerald-800 rounded text-xs font-semibold hover:bg-emerald-50">Lịch sử thu</button>`}
                  ${canEdit ? `<button onclick="openOutInvoiceModal('${accJs(g.invNo)}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                  ${canDel ? `<button onclick="deleteOutInvoice('${accJs(g.invNo)}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                </td>
              </tr>`;
  }).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('acc_out', gm)}
    </div>
  `;
}

function updateAccList(key, val, inputId) {
  accListFilters[key] = val;
  if (paginationState.acc_out) paginationState.acc_out.page = 1;
  renderMain();
  const inp = inputId ? document.getElementById(inputId) : null;
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function resetAccList() {
  accListFilters = { invNo: '', customer: '', poNo: '', status: 'ALL' };
  renderMain();
}

function renderAccIn(sub, { canEdit, canDel }) {
  const filteredIn = db.inInvoices.filter(accMatchIn);
  const meta = getPaginatedData('acc_in', filteredIn);
  const sel = getSelSet('in_inv');
  const allIds = meta.pagedItems.map(i => i.invNo);
  sub.innerHTML = `
    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 items-end text-xs">
        <div><label class="block font-semibold text-slate-600 mb-1">Lọc theo Số hóa đơn</label><input id="acci_inv" value="${accEsc(accInFilters.invNo)}" oninput="updateAccIn('invNo', this.value, 'acci_inv')" placeholder="VD: HDV-99102" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white focus:outline-none focus:border-blue-600"></div>
        <div><label class="block font-semibold text-slate-600 mb-1">Lọc theo Tên nhà cung cấp</label><input id="acci_sup" value="${accEsc(accInFilters.supplier)}" oninput="updateAccIn('supplier', this.value, 'acci_sup')" placeholder="VD: Công ty CP Thép..." class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white focus:outline-none focus:border-blue-600"></div>
        <div><label class="block font-semibold text-slate-600 mb-1">Lọc theo Số PO mua</label><input id="acci_mpo" value="${accEsc(accInFilters.mpoNo)}" oninput="updateAccIn('mpoNo', this.value, 'acci_mpo')" placeholder="VD: MPO-2026-088" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white focus:outline-none focus:border-blue-600"></div>
        <div><label class="block font-semibold text-slate-600 mb-1">Trạng thái HĐ</label>
          <select onchange="updateAccIn('status', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">
            ${[['ALL', 'Tất cả'], ['UNPAID', 'Chưa thanh toán'], ['PARTIAL', 'Thanh toán một phần'], ['PAID', 'Đã thanh toán'], ['OVERDUE', 'Quá hạn']].map(([v, l]) => `<option value="${v}" ${accInFilters.status === v ? 'selected' : ''}>${l}</option>`).join('')}
          </select></div>
        <div class="flex items-center gap-2 lg:col-span-2">
          ${(accInFilters.invNo.trim() || accInFilters.supplier.trim() || accInFilters.mpoNo.trim() || accInFilters.status !== 'ALL') ? `<button onclick="resetAccIn()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100">Xóa lọc</button>` : ''}
          <button onclick="accExportIn()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 rounded-lg font-semibold hover:bg-slate-50">Xuất Excel</button>
          <span class="text-[11px] text-slate-500">Khớp <b>${filteredIn.length}</b> hóa đơn</span>
        </div>
      </div>
    </div>
    ${renderBulkToolbar('in_inv', 'accounting', 'openBulkEditInInvoicesModal', 'bulkDeleteInInvoices')}
    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead><tr>
            <th class="w-8"><input type="checkbox" ${sel.size === allIds.length && allIds.length > 0 ? 'checked' : ''} onchange="toggleSelectAll('in_inv', ${JSON.stringify(allIds).replace(/"/g, "'")})"></th>
            <th>Số HĐ Đầu vào</th><th>Ngày HĐ</th><th>PO Mua / Chứng từ</th><th>Nhà cung cấp</th><th>Diễn giải</th>
            <th class="text-right">Giá trị HĐ</th><th class="text-right">Đã trả</th><th class="text-right">Còn phải trả</th><th>Hạn TT</th><th>Trạng thái</th><th class="text-right">Thao tác</th>
          </tr></thead>
          <tbody>
            ${meta.pagedItems.length === 0 ? `<tr><td colspan="12" class="text-center py-6 text-xs text-slate-500">Không tìm thấy hóa đơn đầu vào khớp bộ lọc.</td></tr>` : meta.pagedItems.map(i => {
    const sup = db.suppliers.find(s => s.id === i.supplierId);
    const rem = i.amount - i.paidAmount;
    const g = { status: rem <= 0 ? 'PAID' : i.paidAmount > 0 ? 'PARTIAL' : 'UNPAID', overdue: rem > 0 && !!i.dueDate && i.dueDate < accToday() };
    return `
              <tr class="${sel.has(i.invNo) ? 'row-selected' : ''}">
                <td><input type="checkbox" ${sel.has(i.invNo) ? 'checked' : ''} onchange="toggleRowSelect('in_inv','${accJs(i.invNo)}',event)"></td>
                <td class="font-bold text-blue-800 font-mono">${accEsc(i.invNo)}</td>
                <td>${accEsc(i.invDate)}</td>
                <td class="font-bold text-indigo-700">${accEsc(i.mpoNo)}</td>
                <td class="font-semibold max-w-[160px] truncate">${accEsc(sup?.name || i.supplierId)}</td>
                <td class="text-xs text-slate-600">${accEsc(i.description)}</td>
                <td class="text-right font-bold">${fmtMoney(i.amount)}</td>
                <td class="text-right text-emerald-700 font-semibold">${fmtMoney(i.paidAmount)}</td>
                <td class="text-right font-bold ${rem > 0 ? 'text-rose-700' : 'text-emerald-700'}">${fmtMoney(rem)}</td>
                <td>${accEsc(i.dueDate || '-')}</td>
                <td class="whitespace-nowrap">${accStatusBadge(g)}</td>
                <td class="text-right space-x-1 whitespace-nowrap">
                  ${rem > 0 && canEdit ? `<button onclick="openPaymentModal('IN','${accJs(i.invNo)}')" class="px-2 py-1 bg-blue-800 text-white rounded text-xs font-semibold hover:bg-blue-900">Thanh toán</button>` : `<button onclick="openPaymentModal('IN','${accJs(i.invNo)}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Lịch sử trả</button>`}
                  ${canEdit ? `<button onclick="openInInvoiceModal('${accJs(i.invNo)}')" class="px-2 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>` : ''}
                  ${canDel ? `<button onclick="deleteInInvoice('${accJs(i.invNo)}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                </td>
              </tr>`;
  }).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('acc_in', meta)}
    </div>
  `;
}

// --- Xóa / sửa hàng loạt (theo Số HĐ) ------------------------------------

function deleteOutInvoice(invNo) {
  accRemoveOut(invNo);
  logAudit('Kế toán', 'Xóa HĐ đầu ra', `Xóa HĐ ${invNo} — SL đã xuất HĐ của các dòng PO được trả lại`);
  saveDB(); renderMain(); showToast(`Đã xóa hóa đơn đầu ra ${invNo}!`, 'info');
}

function deleteInInvoice(invNo) {
  accRemoveIn(invNo);
  logAudit('Kế toán', 'Xóa HĐ đầu vào', `Xóa HĐ ${invNo}`);
  saveDB(); renderMain(); showToast(`Đã xóa hóa đơn đầu vào ${invNo}!`, 'info');
}
function openBulkEditOutInvoicesModal() {
  const sel = getSelSet('out_inv');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Hóa đơn đầu ra)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Hạn thanh toán mới</label><input id="beo_due" type="date" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditOutInvoices()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}
function saveBulkEditOutInvoices() {
  const sel = getSelSet('out_inv');
  const due = document.getElementById('beo_due').value;
  if (due) {
    db.outInvoices.forEach(i => { if (sel.has(i.invNo)) i.dueDate = due; });
    logAudit('Kế toán', 'Sửa hàng loạt HĐ đầu ra', `Cập nhật hạn TT cho ${sel.size} HĐ đầu ra`);
  }
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt hóa đơn đầu ra!', 'success');
}
function openBulkEditInInvoicesModal() {
  const sel = getSelSet('in_inv');
  if (sel.size === 0) return;
  openModal(`Sửa hàng loạt (${sel.size} Hóa đơn đầu vào)`, `
    <div class="space-y-3 text-xs">
      <div><label class="block font-semibold mb-1">Cập nhật Hạn thanh toán mới</label><input id="bei_inv_due" type="date" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveBulkEditInInvoices()" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Áp dụng hàng loạt</button>
  `);
}
function saveBulkEditInInvoices() {
  const sel = getSelSet('in_inv');
  const due = document.getElementById('bei_inv_due').value;
  if (due) {
    db.inInvoices.forEach(i => { if (sel.has(i.invNo)) i.dueDate = due; });
    logAudit('Kế toán', 'Sửa hàng loạt HĐ đầu vào', `Cập nhật hạn TT cho ${sel.size} HĐ đầu vào`);
  }
  sel.clear(); saveDB(); closeModal(); renderMain(); showToast('Đã cập nhật hàng loạt hóa đơn đầu vào!', 'success');
}

function bulkDeleteOutInvoices() {
  const sel = getSelSet('out_inv');
  [...sel].forEach(accRemoveOut);
  logAudit('Kế toán', 'Xóa hàng loạt HĐ đầu ra', `Xóa ${sel.size} hóa đơn đầu ra`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các hóa đơn đầu ra đã chọn!', 'info');
}

function bulkDeleteInInvoices() {
  const sel = getSelSet('in_inv');
  [...sel].forEach(accRemoveIn);
  logAudit('Kế toán', 'Xóa hàng loạt HĐ đầu vào', `Xóa ${sel.size} hóa đơn đầu vào`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các hóa đơn đầu vào đã chọn!', 'info');
}

// --- Sửa hóa đơn đầu ra (cả hóa đơn, gồm tất cả dòng hàng) ----------------
function openOutInvoiceModal(invNo) {
  const g = accGroupOut().find(x => x.invNo === invNo);
  if (!g) return;
  const cust = db.customers.find(c => c.id === g.customerId);
  openModal(`Sửa Hóa Đơn Đầu Ra (${g.invNo}) — ${cust ? cust.name : g.customerId}`, `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Số hóa đơn <span class="text-rose-600">*</span></label><input id="oiv_no" value="${accEsc(g.invNo)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono font-bold text-blue-800"></div>
      <div><label class="block font-semibold mb-1">Ngày hóa đơn <span class="text-rose-600">*</span></label><input id="oiv_date" type="date" value="${accEsc(g.invDate)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Hạn thanh toán</label><input id="oiv_due" type="date" value="${accEsc(g.dueDate)}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Trạng thái thanh toán</label>
        <select id="oiv_status" onchange="accEditStatusChange(${g.amount})" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 bg-white">
          ${Object.entries(ACC_STATUS).map(([k, v]) => `<option value="${k}" ${g.status === k ? 'selected' : ''}>${v.label}</option>`).join('')}
        </select></div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Tổng số tiền đã thu (VNĐ)</label><input id="oiv_paid" type="number" min="0" value="${g.paid}" oninput="accEditPaidChange(${g.amount})" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold"></div>
      <div class="md:col-span-2">
        <label class="block font-semibold mb-1">Các dòng hàng trên hóa đơn <span class="font-normal text-slate-500">(đặt SL = 0 để gỡ dòng khỏi hóa đơn)</span></label>
        <table class="w-full table-dense text-left"><thead><tr><th>Số PO</th><th>Mã hàng</th><th class="text-right">SL tối đa</th><th class="text-right w-28">SL xuất HĐ</th></tr></thead><tbody>
          ${g.rows.map((rec, idx) => {
    const pol = db.poLines.find(p => p.poNo === rec.poNo && p.lineCode === rec.lineCode);
    const r = pol ? resolvePOLineFull(pol) : null;
    const max = r ? Math.max(0, r.qty - accBilledQty(rec.poNo, rec.lineCode, g.invNo)) : Number(rec.qtyBilled);
    return `<tr><td class="font-bold">${accEsc(rec.poNo)}</td><td>${accEsc(accItemOfInvoice(rec).itemCode)}</td><td class="text-right">${fmtNum(max)}</td>
              <td class="text-right"><input id="oiv_q${idx}" type="number" min="0" max="${max}" step="any" value="${rec.qtyBilled}" class="w-24 border border-slate-300 rounded px-2 py-1 text-right font-bold"></td></tr>`;
  }).join('')}
        </tbody></table>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveOutInvoice('${accJs(g.invNo)}')" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Hóa Đơn Đầu Ra</button>
  `);
}
function accEditStatusChange(total) {
  const st = document.getElementById('oiv_status').value, p = document.getElementById('oiv_paid');
  if (st === 'PAID') p.value = total; else if (st === 'UNPAID') p.value = 0;
}
function accEditPaidChange(total) {
  const p = Number(document.getElementById('oiv_paid').value) || 0;
  document.getElementById('oiv_status').value = p <= 0 ? 'UNPAID' : p >= total ? 'PAID' : 'PARTIAL';
}

function saveOutInvoice(oldInvNo) {
  const recs = db.outInvoices.filter(i => i.invNo === oldInvNo);
  if (!recs.length) return;
  const newNo = document.getElementById('oiv_no').value.trim();
  const date = document.getElementById('oiv_date').value;
  const due = document.getElementById('oiv_due').value;
  if (!newNo) { showToast('Vui lòng nhập Số hóa đơn (*)!', 'error'); return; }
  if (!date) { showToast('Vui lòng nhập Ngày hóa đơn (*)!', 'error'); return; }
  if (due && due < date) { showToast('Hạn thanh toán không được trước Ngày hóa đơn!', 'error'); return; }
  if (newNo !== oldInvNo && db.outInvoices.some(i => i.invNo === newNo)) { showToast(`Số hóa đơn ${newNo} đã tồn tại!`, 'error'); return; }

  const newQtys = recs.map((rec, idx) => Number(document.getElementById('oiv_q' + idx).value) || 0);
  for (let k = 0; k < recs.length; k++) {
    const pol = db.poLines.find(p => p.poNo === recs[k].poNo && p.lineCode === recs[k].lineCode);
    if (!pol) continue;
    const r = resolvePOLineFull(pol);
    const max = Math.max(0, r.qty - accBilledQty(recs[k].poNo, recs[k].lineCode, oldInvNo));
    if (newQtys[k] > max) { showToast(`${recs[k].poNo} • ${r.itemCode}: SL xuất HĐ vượt quá ${fmtNum(max)}!`, 'error'); return; }
  }
  if (newQtys.every(q => q <= 0)) { showToast('Hóa đơn phải còn ít nhất 1 dòng hàng (hoặc dùng nút Xóa).', 'error'); return; }

  const oldPaid = recs.reduce((s, r) => s + Number(r.paidAmount || 0), 0);
  const oldAmount = recs.reduce((s, r) => s + Number(r.amount || 0), 0);
  const party = accParty('OUT', recs[0].customerId);
  const kept = [];
  recs.forEach((rec, k) => {
    if (newQtys[k] <= 0) { db.outInvoices.splice(db.outInvoices.indexOf(rec), 1); return; }
    if (newQtys[k] !== Number(rec.qtyBilled)) {
      const pol = db.poLines.find(p => p.poNo === rec.poNo && p.lineCode === rec.lineCode);
      const unit = pol ? resolvePOLineFull(pol).unitPrice : (Number(rec.amount) / (Number(rec.qtyBilled) || 1));
      rec.qtyBilled = newQtys[k]; rec.amount = newQtys[k] * unit;
    }
    rec.invNo = newNo; rec.invDate = date; rec.dueDate = due;
    kept.push(rec);
  });
  accAllocatePaid(kept, Number(document.getElementById('oiv_paid').value) || 0);
  const newPaid = kept.reduce((s, r) => s + Number(r.paidAmount || 0), 0);
  const newAmount = kept.reduce((s, r) => s + Number(r.amount || 0), 0);
  // đồng bộ sổ thu tiền: đổi số HĐ → đổi theo; đổi tổng đã thu → ghi 1 khoản điều chỉnh
  if (newNo !== oldInvNo) (db.payments || []).forEach(p => { if (p.type === 'OUT' && p.invNo === oldInvNo) p.invNo = newNo; });
  if (newPaid !== oldPaid) accAddPayment('OUT', newNo, party, newPaid - oldPaid, { date: accToday(), method: 'Điều chỉnh', note: 'Điều chỉnh khi sửa hóa đơn' });
  accLog('OUT_EDIT', newNo, party, [...new Set(kept.map(r => r.poNo))].join(', '),
    `${newNo !== oldInvNo ? 'Đổi số HĐ ' + oldInvNo + ' → ' + newNo + '; ' : ''}Giá trị ${fmtMoney(oldAmount)} → ${fmtMoney(newAmount)}; ${accItemsText(kept)}`, newAmount);
  logAudit('Kế toán', 'Sửa HĐ đầu ra', `Cập nhật HĐ ${oldInvNo}${newNo !== oldInvNo ? ' → ' + newNo : ''}`);
  saveDB(); closeModal(); renderMain(); showToast(`Đã cập nhật hóa đơn ${newNo} & đồng bộ sang 05. Đơn hàng PO!`, 'success');
}

// --- Hóa đơn đầu vào -------------------------------------------------------
function openInInvoiceModal(editInvNo = null) {
  const inv = editInvNo ? db.inInvoices.find(x => x.invNo === editInvNo) : null;
  const nextInv = 'HDV-' + Math.floor(10000 + Math.random() * 90000);
  openModal(inv ? `Sửa Hóa Đơn Đầu Vào (${inv.invNo})` : 'Nhập Hóa Đơn Đầu Vào (Công nợ AP)', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Số HĐ Đầu vào <span class="text-rose-600">*</span></label><input id="iiv_no" value="${accEsc(inv ? inv.invNo : nextInv)}" ${inv ? 'readonly' : ''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono font-bold text-blue-800 ${inv ? 'bg-slate-50' : ''}"></div>
      <div><label class="block font-semibold mb-1">Ngày HĐ <span class="text-rose-600">*</span></label><input id="iiv_date" type="date" value="${accEsc(inv ? inv.invDate : accToday())}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Nhà cung cấp</label>
        <select id="iiv_sup" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          ${db.suppliers.map(s => `<option value="${s.id}" ${inv?.supplierId === s.id ? 'selected' : ''}>${s.id} - ${accEsc(s.name)}</option>`).join('')}
        </select>
      </div>
      <div><label class="block font-semibold mb-1">Số PO Mua / Chứng từ LK</label>
        <input id="iiv_mpo" list="iiv_mpo_list" value="${accEsc(inv ? inv.mpoNo : '')}" placeholder="Chọn hoặc nhập số PO mua..." class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
        <datalist id="iiv_mpo_list">${[...new Set((db.purchaseOrders || []).map(m => m.mpoNo).filter(Boolean))].map(n => `<option value="${accEsc(n)}">`).join('')}</datalist>
      </div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Diễn giải nội dung <span class="text-rose-600">*</span></label><input id="iiv_desc" value="${accEsc(inv ? inv.description : '')}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Giá trị HĐ (VNĐ)</label><input id="iiv_amt" type="number" value="${inv ? inv.amount : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold"></div>
      <div><label class="block font-semibold mb-1">Đã thanh toán (VNĐ)</label><input id="iiv_paid" type="number" value="${inv ? inv.paidAmount : 0}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Hạn thanh toán</label><input id="iiv_due" type="date" value="${accEsc(inv ? (inv.dueDate || '') : accAddDays(accToday(), 30))}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveInInvoice(${inv ? `'${accJs(inv.invNo)}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Hóa Đơn Đầu Vào</button>
  `);
}

function saveInInvoice(editInvNo) {
  const invNo = document.getElementById('iiv_no').value.trim();
  const amt = Number(document.getElementById('iiv_amt').value) || 0;
  const paid = Number(document.getElementById('iiv_paid').value) || 0;
  const date = document.getElementById('iiv_date').value;
  const due = document.getElementById('iiv_due').value;
  const supplierId = document.getElementById('iiv_sup').value;
  if (!invNo || !date || amt <= 0) { showToast('Vui lòng nhập Số hóa đơn, Ngày hóa đơn và Giá trị hợp lệ!', 'error'); return; }
  if (paid > amt) { showToast('Số tiền đã thanh toán không được lớn hơn giá trị hóa đơn!', 'error'); return; }
  if (due && due < date) { showToast('Hạn thanh toán không được trước Ngày hóa đơn!', 'error'); return; }
  if (!editInvNo && db.inInvoices.some(i => i.invNo === invNo && i.supplierId === supplierId)) {
    showToast(`Hóa đơn ${invNo} của nhà cung cấp này đã tồn tại!`, 'error'); return;
  }
  const payload = {
    invNo, invDate: date, mpoNo: document.getElementById('iiv_mpo').value.trim(),
    supplierId, description: document.getElementById('iiv_desc').value.trim(),
    amount: amt, paidAmount: paid, dueDate: due
  };
  const party = accParty('IN', supplierId);
  if (editInvNo) {
    const idx = db.inInvoices.findIndex(x => x.invNo === editInvNo);
    const oldPaid = idx >= 0 ? Number(db.inInvoices[idx].paidAmount || 0) : 0;
    if (idx >= 0) db.inInvoices[idx] = payload;
    if (paid !== oldPaid) accAddPayment('IN', invNo, party, paid - oldPaid, { date: accToday(), method: 'Điều chỉnh', note: 'Điều chỉnh khi sửa hóa đơn' });
    accLog('IN_EDIT', invNo, party, payload.mpoNo, `Giá trị ${fmtMoney(amt)}; ${payload.description}`, amt);
    logAudit('Kế toán', 'Sửa HĐ đầu vào', `Cập nhật HĐ ${invNo}`);
  } else {
    db.inInvoices.unshift(payload);
    if (paid > 0) accAddPayment('IN', invNo, party, paid, { date, method: 'Chuyển khoản', note: 'Thanh toán khi nhập hóa đơn' });
    accLog('IN_ADD', invNo, party, payload.mpoNo, payload.description, amt);
    logAudit('Kế toán', 'Thêm HĐ đầu vào', `Thêm HĐ ${invNo} (${fmtMoney(amt)})`);
  }
  saveDB(); closeModal(); renderMain(); showToast(`Đã lưu hóa đơn đầu vào ${invNo}!`, 'success');
}

// --- Thu / chi tiền --------------------------------------------------------

function openPaymentModal(type, invNo) {
  const info = accInvInfo(type, invNo);
  if (!info) return;
  const isOut = type === 'OUT';
  const rem = info.amount - info.paid;
  const isAdmin = getCurrentUser()?.role === 'Admin';
  const canEdit = isAdmin || can('accounting', 'edit');
  const canDel = isAdmin || can('accounting', 'del');
  const pays = (db.payments || []).filter(p => p.type === type && p.invNo === invNo).sort((a, b) => a.time < b.time ? 1 : a.time > b.time ? -1 : 0);
  const verb = isOut ? 'thu' : 'trả';
  openModal(`${isOut ? 'Thu tiền khách hàng' : 'Thanh toán nhà cung cấp'} — HĐ ${invNo}`, `
    <div class="space-y-3 text-xs">
      <div class="text-slate-600">${isOut ? 'Khách hàng' : 'Nhà cung cấp'}: <b>${accEsc(info.party)}</b>${info.dueDate ? ` • Hạn TT: <b>${accEsc(info.dueDate)}</b>` : ''}</div>
      <div class="grid grid-cols-3 gap-2 text-center">
        <div class="p-2 rounded-lg bg-slate-50 border border-slate-200"><div class="text-slate-500">Giá trị HĐ</div><div class="font-bold">${fmtMoney(info.amount)}</div></div>
        <div class="p-2 rounded-lg bg-emerald-50 border border-emerald-200"><div class="text-slate-500">Đã ${verb}</div><div class="font-bold text-emerald-700">${fmtMoney(info.paid)}</div></div>
        <div class="p-2 rounded-lg bg-rose-50 border border-rose-200"><div class="text-slate-500">Còn lại</div><div class="font-bold text-rose-700">${fmtMoney(rem)}</div></div>
      </div>
      ${rem > 0 && canEdit ? `
      <div class="p-3 rounded-xl border border-blue-200 bg-blue-50/40">
        <div class="font-bold text-slate-800 mb-2">Ghi nhận khoản ${verb} mới (có thể ${verb} từng phần)</div>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
          <div><label class="block font-semibold mb-1">Ngày ${verb}</label><input id="pay_date" type="date" value="${accToday()}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 bg-white"></div>
          <div><label class="block font-semibold mb-1">Số tiền ${verb} lần này (VNĐ)</label><input id="pay_amt" type="number" min="1" max="${rem}" value="${rem}" oninput="document.getElementById('pay_after').textContent=fmtMoney(${rem}-(Number(this.value)||0))" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold bg-white"></div>
          <div><label class="block font-semibold mb-1">Hình thức</label>
            <select id="pay_method" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 bg-white">${['Chuyển khoản', 'Tiền mặt', 'Bù trừ công nợ', 'Khác'].map(m => `<option>${m}</option>`).join('')}</select></div>
          <div><label class="block font-semibold mb-1">Ghi chú / Số chứng từ</label><input id="pay_note" placeholder="VD: UNC 1234, đợt 2..." class="w-full border border-slate-300 rounded-lg px-3 py-1.5 bg-white"></div>
        </div>
        <div class="mt-2 text-slate-600">Còn lại sau lần ${verb} này: <b id="pay_after" class="text-rose-700">${fmtMoney(0)}</b></div>
      </div>` : `<div class="p-2 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 font-semibold">${rem <= 0 ? 'Hóa đơn đã tất toán.' : 'Bạn không có quyền ghi nhận thanh toán.'}</div>`}
      <div>
        <div class="font-bold text-slate-800 mb-1">Lịch sử ${verb} tiền theo hóa đơn ${accEsc(invNo)} (${pays.length})</div>
        <div class="max-h-56 overflow-auto border border-slate-200 rounded-lg">
          <table class="w-full table-dense text-left"><thead><tr><th>Ngày</th><th class="text-right">Số tiền</th><th>Hình thức</th><th>Ghi chú</th><th>Người ghi</th><th></th></tr></thead><tbody>
            ${pays.length === 0 ? `<tr><td colspan="6" class="text-center py-4 text-slate-500">Chưa có khoản ${verb} nào.</td></tr>` : pays.map(p => `
              <tr><td>${accEsc(p.date)}</td><td class="text-right font-bold ${p.amount < 0 ? 'text-rose-700' : 'text-emerald-700'}">${fmtMoney(p.amount)}</td><td>${accEsc(p.method)}</td><td class="max-w-[160px] truncate">${accEsc(p.note)}</td><td>${accEsc(p.user)}</td>
              <td class="text-right">${canDel ? `<button onclick="deletePayment('${accJs(p.id)}')" class="px-2 py-0.5 bg-rose-50 border border-rose-200 text-rose-700 rounded text-[11px] font-semibold hover:bg-rose-100">Hủy</button>` : ''}</td></tr>`).join('')}
          </tbody></table>
        </div>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Đóng</button>
    ${rem > 0 && canEdit ? `<button onclick="recordPayment('${type}','${accJs(invNo)}')" class="px-4 py-1.5 ${isOut ? 'bg-emerald-700' : 'bg-blue-800'} text-white rounded-lg text-xs font-semibold">Ghi nhận khoản ${verb}</button>` : ''}
  `);
}

function recordPayment(type, invNo) {
  const info = accInvInfo(type, invNo);
  if (!info) return;
  const pay = Number(document.getElementById('pay_amt').value) || 0;
  const date = document.getElementById('pay_date').value;
  const rem = info.amount - info.paid;
  if (!date) { showToast('Vui lòng chọn ngày thanh toán!', 'error'); return; }
  if (pay <= 0) { showToast('Số tiền phải lớn hơn 0!', 'error'); return; }
  if (pay > rem) { showToast(`Số tiền vượt quá số còn lại (${fmtMoney(rem)})!`, 'error'); return; }
  if (type === 'OUT') {
    let left = pay;
    db.outInvoices.filter(x => x.invNo === invNo).forEach(r => { const take = Math.min(r.amount - r.paidAmount, left); r.paidAmount += take; left -= take; });
  } else {
    const inv = db.inInvoices.find(x => x.invNo === invNo);
    inv.paidAmount = Number(inv.paidAmount || 0) + pay;
  }
  accAddPayment(type, invNo, info.party, pay, { date, method: document.getElementById('pay_method').value, note: document.getElementById('pay_note').value.trim() });
  logAudit('Kế toán', type === 'OUT' ? 'Thu tiền AR' : 'Thanh toán AP', `HĐ ${invNo}: ${fmtMoney(pay)} (${date})`);
  saveDB(); renderMain(); openPaymentModal(type, invNo);
  showToast(`Đã ghi nhận ${fmtMoney(pay)} cho hóa đơn ${invNo}!`, 'success');
}

function deletePayment(payId) {
  const p = (db.payments || []).find(x => x.id === payId);
  if (!p) return;
  if (p.type === 'OUT') accReversePaid(db.outInvoices.filter(x => x.invNo === p.invNo), p.amount);
  else { const inv = db.inInvoices.find(x => x.invNo === p.invNo); if (inv) inv.paidAmount = Math.max(0, Number(inv.paidAmount || 0) - p.amount); }
  db.payments = db.payments.filter(x => x.id !== payId);
  accLog('PAY_DEL', p.invNo, p.party, '', `Hủy khoản ${p.type === 'OUT' ? 'thu' : 'trả'} ${fmtMoney(p.amount)} ngày ${p.date} (${p.method})`, -p.amount);
  logAudit('Kế toán', 'Hủy khoản thanh toán', `HĐ ${p.invNo}: ${fmtMoney(p.amount)}`);
  saveDB(); renderMain(); openPaymentModal(p.type, p.invNo);
  showToast('Đã hủy khoản thanh toán & cập nhật lại công nợ!', 'info');
}

// --- Tab 3: Lịch sử xuất hóa đơn & thanh toán -------------------------------
const ACC_KIND = {
  OUT_ISSUE: ['Xuất HĐ đầu ra', 'bg-blue-50 text-blue-800 border-blue-200', 'ISSUE'],
  OUT_APPEND: ['Thêm dòng vào HĐ', 'bg-blue-50 text-blue-800 border-blue-200', 'ISSUE'],
  OUT_PAY: ['Thu tiền khách hàng', 'bg-emerald-50 text-emerald-800 border-emerald-200', 'PAY_OUT'],
  OUT_EDIT: ['Sửa HĐ đầu ra', 'bg-amber-50 text-amber-800 border-amber-200', 'EDIT'],
  OUT_DELETE: ['Xóa HĐ đầu ra', 'bg-rose-50 text-rose-700 border-rose-200', 'EDIT'],
  IN_ADD: ['Nhập HĐ đầu vào', 'bg-indigo-50 text-indigo-800 border-indigo-200', 'ISSUE'],
  IN_PAY: ['Trả tiền nhà cung cấp', 'bg-teal-50 text-teal-800 border-teal-200', 'PAY_IN'],
  IN_EDIT: ['Sửa HĐ đầu vào', 'bg-amber-50 text-amber-800 border-amber-200', 'EDIT'],
  IN_DELETE: ['Xóa HĐ đầu vào', 'bg-rose-50 text-rose-700 border-rose-200', 'EDIT'],
  PAY_DEL: ['Hủy khoản thanh toán', 'bg-rose-50 text-rose-700 border-rose-200', 'EDIT']
};
function accHistoryRows() {
  const ev = (db.accHistory || []).map(h => ({ ...h }));
  (db.payments || []).forEach(p => ev.push({
    id: p.id, time: p.time, date: p.date, user: p.user, kind: p.type === 'OUT' ? 'OUT_PAY' : 'IN_PAY', invNo: p.invNo, party: p.party, refs: '',
    detail: p.method + (p.note ? ' — ' + p.note : ''), amount: p.amount
  }));
  return ev.sort((a, b) => a.time < b.time ? 1 : a.time > b.time ? -1 : 0);
}
function updateAccHist(key, val, inputId) {
  accHistFilters[key] = val;
  if (paginationState.acc_hist) paginationState.acc_hist.page = 1;
  renderMain();
  const inp = inputId ? document.getElementById(inputId) : null;
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function renderAccHistory(sub) {
  const f = accHistFilters, lc = s => String(s || '').toLowerCase();
  const all = accHistoryRows();
  const rows = all.filter(h => {
    const grp = (ACC_KIND[h.kind] || [])[2];
    if (f.kind !== 'ALL' && grp !== f.kind) return false;
    if (f.invNo.trim() && !lc(h.invNo).includes(lc(f.invNo.trim()))) return false;
    if (f.ref.trim() && !(lc(h.refs).includes(lc(f.ref.trim())) || lc(h.detail).includes(lc(f.ref.trim())) || lc(h.party).includes(lc(f.ref.trim())))) return false;
    if (f.from && h.date < f.from) return false;
    if (f.to && h.date > f.to) return false;
    return true;
  });
  const meta = getPaginatedData('acc_hist', rows);
  const hasFilter = f.kind !== 'ALL' || f.invNo || f.ref || f.from || f.to;
  const inp = (key, id, label, ph) => `<div><label class="block font-semibold text-slate-600 mb-1">${label}</label><input id="${id}" value="${accEsc(f[key])}" oninput="updateAccHist('${key}', this.value, '${id}')" placeholder="${ph}" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white"></div>`;
  sub.innerHTML = `
    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 items-end text-xs">
        <div><label class="block font-semibold text-slate-600 mb-1">Loại nghiệp vụ</label>
          <select onchange="updateAccHist('kind', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">
            ${[['ALL', 'Tất cả'], ['ISSUE', 'Xuất / nhập hóa đơn'], ['PAY_OUT', 'Thu tiền khách hàng'], ['PAY_IN', 'Trả tiền nhà cung cấp'], ['EDIT', 'Sửa / xóa / hủy']].map(([v, l]) => `<option value="${v}" ${f.kind === v ? 'selected' : ''}>${l}</option>`).join('')}
          </select></div>
        ${inp('invNo', 'acch_inv', 'Số hóa đơn', 'VD: 0000418')}
        ${inp('ref', 'acch_ref', 'Số PO / KH / NCC / nội dung', 'VD: PO-2026-015')}
        <div><label class="block font-semibold text-slate-600 mb-1">Từ ngày</label><input type="date" value="${accEsc(f.from)}" onchange="updateAccHist('from', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white"></div>
        <div><label class="block font-semibold text-slate-600 mb-1">Đến ngày</label><input type="date" value="${accEsc(f.to)}" onchange="updateAccHist('to', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white"></div>
        <div class="flex items-center gap-2">
          ${hasFilter ? `<button onclick="accHistFilters={kind:'ALL',invNo:'',ref:'',from:'',to:''}; renderMain()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100">Xóa lọc</button>` : ''}
          <button onclick="accExportHistory()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 rounded-lg font-semibold">Xuất Excel</button>
        </div>
      </div>
    </div>
    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead><tr><th>Thời gian</th><th>Nghiệp vụ</th><th>Số hóa đơn</th><th>Khách hàng / NCC</th><th>Số PO / Chứng từ</th><th>Nội dung</th><th class="text-right">Số tiền</th><th>Người thực hiện</th></tr></thead>
          <tbody>
            ${meta.pagedItems.length === 0 ? `<tr><td colspan="8" class="text-center py-6 text-xs text-slate-500">Chưa có dữ liệu lịch sử khớp bộ lọc.</td></tr>` : meta.pagedItems.map(h => {
    const k = ACC_KIND[h.kind] || [h.kind, 'bg-slate-100 text-slate-700 border-slate-300'];
    return `<tr>
                <td class="whitespace-nowrap text-xs">${accEsc(h.time.slice(0, 16))}</td>
                <td class="whitespace-nowrap"><span class="px-2 py-0.5 rounded border text-[11px] font-semibold ${k[1]}">${k[0]}</span></td>
                <td class="font-mono font-bold text-blue-800">${accEsc(h.invNo)}</td>
                <td class="max-w-[160px] truncate">${accEsc(h.party)}</td>
                <td class="text-xs">${accEsc(h.refs)}</td>
                <td class="text-xs text-slate-600 max-w-[320px]">${accEsc(h.detail)}</td>
                <td class="text-right font-bold ${h.amount < 0 ? 'text-rose-700' : ''}">${fmtMoney(h.amount)}</td>
                <td class="text-xs">${accEsc(h.user)}</td>
              </tr>`;
  }).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('acc_hist', meta)}
    </div>`;
}
function accExportHistory() {
  const f = accHistFilters;
  const rows = accHistoryRows();
  exportExcelXLSX('CTS_Lich_Su_Hoa_Don_Thanh_Toan.xlsx', 'LichSu',
    ['Thời gian', 'Nghiệp vụ', 'Số hóa đơn', 'Khách hàng / NCC', 'Số PO / Chứng từ', 'Nội dung', 'Số tiền', 'Người thực hiện'],
    rows.map(h => [h.time, (ACC_KIND[h.kind] || [h.kind])[0], h.invNo, h.party, h.refs, h.detail, h.amount, h.user]));
}

// ============================================================================
// MODULE 11: BÁO CÁO TỔNG HỢP (PAGINATION)
// ============================================================================
let rptFilters = { customer: 'ALL', poNo: '', poStatus: 'ALL', delivery: 'ALL', billing: 'ALL' };
const RPT_COLORS = ['#1E40AF', '#059669', '#D97706', '#7C3AED', '#DB2777', '#0891B2', '#65A30D', '#EA580C', '#64748B'];
function rptBuildRows() {
  return db.poLines.map(p => {
    const r = resolvePOLineFull(p);
    const invs = db.outInvoices.filter(i => i.poNo === r.poNo && i.lineCode === r.lineCode);
    const invoiced = invs.reduce((s, i) => s + Number(i.amount || 0), 0);
    const collected = invs.reduce((s, i) => s + Number(i.paidAmount || 0), 0);
    const billing = invoiced <= 0 ? 'NONE' : collected >= invoiced ? 'PAID' : collected > 0 ? 'PARTIAL' : 'UNPAID';
    const delivery = r.totalDelivered >= r.qty && r.qty > 0 ? 'FULL' : r.totalDelivered > 0 ? 'PART' : 'NONE';
    return { ...r, invoiced, collected, billing, delivery };
  });
}
function rptSet(key, val, inputId) {
  rptFilters[key] = val;
  if (paginationState.reports_po) paginationState.reports_po.page = 1;
  renderMain();
  const inp = inputId ? document.getElementById(inputId) : null;
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}
function rptReset() { rptFilters = { customer: 'ALL', poNo: '', poStatus: 'ALL', delivery: 'ALL', billing: 'ALL' }; renderMain(); }
function rptMatch(r) {
  const f = rptFilters;
  if (f.customer !== 'ALL' && r.customerId !== f.customer) return false;
  if (f.poNo.trim() && !r.poNo.toLowerCase().includes(f.poNo.trim().toLowerCase())) return false;
  if (f.poStatus !== 'ALL' && r.poStatus !== f.poStatus) return false;
  if (f.delivery !== 'ALL' && r.delivery !== f.delivery) return false;
  if (f.billing !== 'ALL' && r.billing !== f.billing) return false;
  return true;
}
const RPT_BILLING = { NONE: 'Chưa xuất HĐ', UNPAID: 'Đã xuất HĐ – chưa thu', PARTIAL: 'Thu một phần', PAID: 'Đã thu đủ' };
const RPT_DELIVERY = { NONE: 'Chưa giao', PART: 'Giao một phần', FULL: 'Đã giao đủ' };
function rptGroup(rows, keyFn, labelFn, valFn) {
  const m = new Map();
  rows.forEach(r => { const k = keyFn(r); if (!m.has(k)) m.set(k, { key: k, label: labelFn(r), value: 0 }); m.get(k).value += valFn(r); });
  let arr = [...m.values()].filter(x => x.value > 0).sort((a, b) => b.value - a.value);
  if (arr.length > 8) { const rest = arr.slice(8).reduce((s, x) => s + x.value, 0); arr = arr.slice(0, 8); arr.push({ key: '__other', label: 'Khác', value: rest }); }
  return arr;
}
function rptDonut(title, subtitle, items, clickable) {
  const total = items.reduce((s, x) => s + x.value, 0);
  if (total <= 0) return `<div class="bg-white rounded-xl border border-slate-200 p-4"><div class="text-xs font-bold text-slate-800">${title}</div><div class="text-[11px] text-slate-500 mb-3">${subtitle}</div><div class="py-10 text-center text-xs text-slate-400">Chưa có dữ liệu để vẽ biểu đồ.</div></div>`;
  const R = 70, C = 2 * Math.PI * R; let cum = 0;
  const segs = items.map((x, i) => {
    const len = x.value / total * C, color = RPT_COLORS[i % RPT_COLORS.length];
    const s = `<circle cx="100" cy="100" r="${R}" fill="none" stroke="${color}" stroke-width="30" stroke-dasharray="${len.toFixed(2)} ${(C - len).toFixed(2)}" stroke-dashoffset="${(-cum).toFixed(2)}" transform="rotate(-90 100 100)"><title>${accEsc(x.label)}: ${fmtMoney(x.value)} (${(x.value / total * 100).toFixed(1)}%)</title></circle>`;
    cum += len; return s;
  }).join('');
  const legend = items.map((x, i) => {
    const pct = x.value / total * 100;
    const click = clickable && x.key !== '__other' ? `onclick="rptSet('customer','${accJs(x.key)}')" class="flex items-center gap-2 py-1 cursor-pointer hover:bg-slate-50 rounded px-1"` : `class="flex items-center gap-2 py-1 px-1"`;
    return `<div ${click}><span class="inline-block w-2.5 h-2.5 rounded-sm shrink-0" style="background:${RPT_COLORS[i % RPT_COLORS.length]}"></span><span class="flex-1 truncate" title="${accEsc(x.label)}">${accEsc(x.label)}</span><span class="font-semibold text-slate-800 whitespace-nowrap">${fmtMoney(x.value)}</span><span class="w-12 text-right font-bold text-blue-800">${pct.toFixed(1)}%</span></div>`;
  }).join('');
  return `<div class="bg-white rounded-xl border border-slate-200 p-4">
    <div class="text-xs font-bold text-slate-800">${title}</div><div class="text-[11px] text-slate-500 mb-2">${subtitle}</div>
    <div class="flex flex-wrap items-center gap-4">
      <svg viewBox="0 0 200 200" class="w-40 h-40 shrink-0">${segs}<text x="100" y="96" text-anchor="middle" font-size="11" fill="#64748B">Tổng</text><text x="100" y="114" text-anchor="middle" font-size="12" font-weight="700" fill="#0F172A">${fmtNum(total)}</text></svg>
      <div class="flex-1 min-w-[220px] text-xs">${legend}</div>
    </div></div>`;
}
function rptExport() {
  const rows = rptBuildRows().filter(rptMatch);
  if (!rows.length) { showToast('Không có dữ liệu để xuất theo bộ lọc hiện tại!', 'error'); return; }
  exportExcelXLSX('CTS_Bao_Cao_Tong_Hop.xlsx', 'BaoCao',
    ['Số PO', 'Báo Giá', 'Dòng Hàng', 'Khách Hàng', 'Mã SP', 'Tên Hàng', 'SL PO', 'Thành Tiền PO', 'Đã Giao', 'Trạng Thái Giao Hàng', 'Số Hóa Đơn', 'Giá Trị HĐ', 'Đã Thu', 'Còn Phải Thu', 'Trạng Thái Hóa Đơn', 'Trạng Thái PO'],
    rows.map(r => [r.poNo, r.quotationNo, r.lineCode, r.customerName, r.itemCode, r.itemName, r.qty, r.amount, r.totalDelivered, RPT_DELIVERY[r.delivery], r.invoiceNo, r.invoiced, r.collected, r.invoiced - r.collected, RPT_BILLING[r.billing], r.poStatus]));
}
function renderReports(container) {
  const all = rptBuildRows();
  const f = rptFilters;
  const rows = all.filter(rptMatch);
  const totalPO = rows.reduce((s, r) => s + r.amount, 0);
  const totalInv = rows.reduce((s, r) => s + r.invoiced, 0);
  const totalCol = rows.reduce((s, r) => s + r.collected, 0);
  const totalPurchaseCost = buildPurchasingHistoryList().reduce((s, x) => s + x.amount, 0);
  const meta = getPaginatedData('reports_po', rows);
  const hasFilter = f.customer !== 'ALL' || f.poNo.trim() || f.poStatus !== 'ALL' || f.delivery !== 'ALL' || f.billing !== 'ALL';
  const custName = f.customer !== 'ALL' ? (db.customers.find(c => c.id === f.customer)?.name || f.customer) : '';

  // Biểu đồ tỉ trọng: toàn bộ khách hàng → theo khách hàng; đã chọn 1 khách → theo mã hàng của khách đó
  const byCustomer = f.customer === 'ALL';
  const keyFn = byCustomer ? r => r.customerId : r => r.itemCode;
  const labelFn = byCustomer ? r => r.customerName : r => r.itemCode + ' - ' + r.itemName;
  const donut1 = rptDonut('Tỉ trọng Giá trị Đơn hàng PO', byCustomer ? 'Theo từng khách hàng (bấm vào khách hàng để lọc)' : 'Theo mã hàng của ' + accEsc(custName), rptGroup(rows, keyFn, labelFn, r => r.amount), byCustomer);
  const donut2 = rptDonut('Tỉ trọng Doanh thu Hóa đơn xuất', byCustomer ? 'Theo từng khách hàng (bấm vào khách hàng để lọc)' : 'Theo mã hàng của ' + accEsc(custName), rptGroup(rows, keyFn, labelFn, r => r.invoiced), byCustomer);

  // Tổng hợp theo từng khách hàng
  const cm = new Map();
  rows.forEach(r => {
    if (!cm.has(r.customerId)) cm.set(r.customerId, { id: r.customerId, name: r.customerName, pos: new Set(), amount: 0, invoiced: 0, collected: 0, qty: 0, delivered: 0 });
    const c = cm.get(r.customerId);
    c.pos.add(r.poNo); c.amount += r.amount; c.invoiced += r.invoiced; c.collected += r.collected; c.qty += r.qty; c.delivered += Math.min(r.totalDelivered, r.qty);
  });
  const custRows = [...cm.values()].sort((a, b) => b.amount - a.amount);

  const sel = (id, key, label, opts) => `<div><label class="block font-semibold text-slate-600 mb-1">${label}</label><select id="${id}" onchange="rptSet('${key}', this.value)" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">${opts.map(([v, l]) => `<option value="${accEsc(v)}" ${f[key] === v ? 'selected' : ''}>${accEsc(l)}</option>`).join('')}</select></div>`;

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">11. Báo cáo Tổng hợp Sản xuất, Doanh thu & Công nợ</h1>
        <p class="text-xs text-slate-500">Tổng hợp dữ liệu liên kết theo PO, Báo giá, Dòng hàng và Sản phẩm — lọc theo khách hàng / trạng thái, xem tỉ trọng từng khách hàng</p>
      </div>
      <button onclick="rptExport()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">Xuất Báo cáo Excel</button>
    </div>

    <div class="mb-4 p-3.5 bg-white rounded-xl border border-slate-200">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 items-end text-xs">
        ${sel('rptf_cus', 'customer', 'Khách hàng', [['ALL', 'Tất cả khách hàng'], ...db.customers.map(c => [c.id, c.name])])}
        <div><label class="block font-semibold text-slate-600 mb-1">Số PO</label><input id="rptf_po" value="${accEsc(f.poNo)}" oninput="rptSet('poNo', this.value, 'rptf_po')" placeholder="VD: PO-2026-020" class="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white focus:outline-none focus:border-blue-600"></div>
        ${sel('rptf_ps', 'poStatus', 'Trạng thái PO', [['ALL', 'Tất cả'], ['Chờ xác nhận', 'Chờ xác nhận'], ['Đã xác nhận', 'Đã xác nhận']])}
        ${sel('rptf_dl', 'delivery', 'Trạng thái giao hàng', [['ALL', 'Tất cả'], ...Object.entries(RPT_DELIVERY)])}
        ${sel('rptf_bl', 'billing', 'Trạng thái hóa đơn / thu tiền', [['ALL', 'Tất cả'], ...Object.entries(RPT_BILLING)])}
        <div class="flex items-center gap-2">
          ${hasFilter ? `<button onclick="rptReset()" class="px-3 py-1.5 bg-rose-50 text-rose-700 border border-rose-200 rounded-lg font-semibold hover:bg-rose-100">Xóa lọc</button>` : ''}
          <span class="text-[11px] text-slate-500">Khớp <b>${rows.length}</b> dòng</span>
        </div>
      </div>
    </div>

    <div class="grid grid-cols-1 md:grid-cols-5 gap-3 mb-5">
      <div class="bg-white p-4 rounded-xl border border-slate-200"><div class="text-xs text-slate-500">Giá trị Đơn hàng PO</div><div class="text-lg font-bold text-blue-800 mt-1">${fmtMoney(totalPO)}</div></div>
      <div class="bg-white p-4 rounded-xl border border-slate-200"><div class="text-xs text-slate-500">Doanh thu Hóa đơn xuất</div><div class="text-lg font-bold text-emerald-700 mt-1">${fmtMoney(totalInv)}</div></div>
      <div class="bg-white p-4 rounded-xl border border-slate-200"><div class="text-xs text-slate-500">Đã thu</div><div class="text-lg font-bold text-teal-700 mt-1">${fmtMoney(totalCol)}</div></div>
      <div class="bg-white p-4 rounded-xl border border-slate-200"><div class="text-xs text-slate-500">Còn phải thu (AR)</div><div class="text-lg font-bold text-rose-700 mt-1">${fmtMoney(totalInv - totalCol)}</div></div>
      <div class="bg-white p-4 rounded-xl border border-slate-200"><div class="text-xs text-slate-500">Chi phí Mua hàng (toàn công ty)</div><div class="text-lg font-bold text-indigo-700 mt-1">${fmtMoney(totalPurchaseCost)}</div></div>
    </div>

    <div class="grid grid-cols-1 xl:grid-cols-2 gap-4 mb-5">${donut1}${donut2}</div>

    <div class="mb-5 bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-800">Tổng hợp theo từng khách hàng <span class="font-normal text-slate-500">(bấm vào dòng để lọc riêng khách hàng đó)</span></div>
      <div class="overflow-x-auto"><table class="w-full table-dense text-left">
        <thead><tr><th>Khách hàng</th><th class="text-right">Số PO</th><th class="text-right">Giá trị PO</th><th class="w-44">Tỉ trọng</th><th class="text-right">Doanh thu HĐ</th><th class="text-right">Đã thu</th><th class="text-right">Còn phải thu</th><th class="text-right">% giao hàng</th></tr></thead>
        <tbody>
          ${custRows.length === 0 ? `<tr><td colspan="8" class="text-center py-5 text-xs text-slate-500">Không có dữ liệu khớp bộ lọc.</td></tr>` : custRows.map((c, i) => {
    const pct = totalPO > 0 ? c.amount / totalPO * 100 : 0;
    return `<tr class="cursor-pointer" onclick="rptSet('customer','${accJs(c.id)}')">
            <td class="font-semibold max-w-[240px] truncate" title="${accEsc(c.name)}"><span class="inline-block w-2.5 h-2.5 rounded-sm mr-1.5 align-middle" style="background:${RPT_COLORS[Math.min(i, RPT_COLORS.length - 1)]}"></span>${accEsc(c.name)}</td>
            <td class="text-right">${c.pos.size}</td>
            <td class="text-right font-bold">${fmtMoney(c.amount)}</td>
            <td><div class="flex items-center gap-2"><div class="flex-1 h-2 bg-slate-100 rounded"><div class="h-2 rounded bg-blue-700" style="width:${pct.toFixed(1)}%"></div></div><span class="w-12 text-right font-bold text-blue-800 text-xs">${pct.toFixed(1)}%</span></div></td>
            <td class="text-right text-emerald-700 font-semibold">${fmtMoney(c.invoiced)}</td>
            <td class="text-right text-teal-700">${fmtMoney(c.collected)}</td>
            <td class="text-right font-bold ${c.invoiced - c.collected > 0 ? 'text-rose-700' : 'text-emerald-700'}">${fmtMoney(c.invoiced - c.collected)}</td>
            <td class="text-right">${c.qty > 0 ? (c.delivered / c.qty * 100).toFixed(0) : 0}%</td></tr>`;
  }).join('')}
        </tbody></table></div>
    </div>

    <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full table-dense text-left">
          <thead>
            <tr><th>Số PO <span class="normal-case font-normal text-slate-400">(bấm xem chi phí mua)</span></th><th>Báo giá & Dòng</th><th>Khách hàng</th><th>Sản phẩm</th><th class="text-right">SL PO</th><th class="text-right">Thành tiền</th><th>Đã giao</th><th>Số Hóa đơn</th><th class="text-right">Giá trị HĐ</th><th class="text-right">Còn phải thu</th><th>Trạng thái</th></tr>
          </thead>
          <tbody>
            ${meta.pagedItems.length === 0 ? `<tr><td colspan="11" class="text-center py-6 text-xs text-slate-500">Không có dòng nào khớp bộ lọc.</td></tr>` : meta.pagedItems.map(r => `
              <tr>
                <td><button onclick="rptShowPoCost('${accJs(r.poNo)}')" title="Bấm để xem chi phí mua hàng liên quan PO này" class="font-bold text-blue-800 underline decoration-dotted underline-offset-2 hover:text-blue-950 text-left">${accEsc(r.poNo)}</button></td>
                <td>${accEsc(r.quotationNo)} • <b>${accEsc(r.lineCode)}</b></td>
                <td class="font-semibold max-w-[160px] truncate">${accEsc(r.customerName)}</td>
                <td><b>${accEsc(r.itemCode)}</b> - ${accEsc(r.itemName)}</td>
                <td class="text-right">${fmtNum(r.qty)}</td>
                <td class="text-right font-bold">${fmtMoney(r.amount)}</td>
                <td class="font-semibold text-emerald-700">${fmtNum(r.totalDelivered)}</td>
                <td class="font-mono text-xs">${accEsc(r.invoiceNo)}</td>
                <td class="text-right">${fmtMoney(r.invoiced)}</td>
                <td class="text-right font-bold ${r.invoiced - r.collected > 0 ? 'text-rose-700' : 'text-slate-500'}">${fmtMoney(r.invoiced - r.collected)}</td>
                <td class="text-[11px] whitespace-nowrap"><div>${RPT_DELIVERY[r.delivery]}</div><div class="text-slate-500">${RPT_BILLING[r.billing]}</div></td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
      ${renderPaginationFooter('reports_po', meta)}
    </div>
  `;
}

// ============================================================================
// MODULE 12: NHÂN SỰ, PHÂN QUYỀN & THÔNG TIN DOANH NGHIỆP (ADMIN FULL EDIT/DELETE + PAGINATION)
// ============================================================================
function renderHRAdmin(container) {
  if (!can('hr_admin', 'view')) {
    container.innerHTML = `<div class="p-6 bg-rose-50 border border-rose-200 rounded-xl text-rose-800 text-sm font-semibold">Chỉ tài khoản Admin mới có quyền truy cập phân hệ 12. Nhân sự & Phân quyền.</div>`;
    return;
  }

  container.innerHTML = `
    <div class="mb-4 flex flex-wrap items-center justify-between gap-3">
      <div>
        <h1 class="text-lg font-bold text-slate-900">12. Nhân sự, Phân quyền & Thông tin Doanh nghiệp</h1>
        <p class="text-xs text-slate-500">Quản lý nhân viên & mật khẩu đăng nhập, cấu hình thông tin công ty CTS, phân quyền chi tiết & Nhật ký thao tác</p>
      </div>
      <div class="flex gap-2">
        ${hrSubTab === 'users' ? `<button onclick="exportUsersExcel()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📥 Xuất Excel</button>` : ''}
        ${hrSubTab === 'audit' ? `<button onclick="exportAuditExcel()" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 text-xs font-semibold rounded-lg hover:bg-slate-50">📥 Xuất Excel</button>` : ''}
        ${hrSubTab === 'users' ? `<button onclick="openUserModal()" class="px-3 py-1.5 bg-blue-800 text-white text-xs font-semibold rounded-lg hover:bg-blue-900">+ Thêm Nhân viên / Tài khoản</button>` : ''}
      </div>
    </div>

    <div class="flex gap-2 border-b border-slate-200 mb-4 flex-wrap">
      <button onclick="hrSubTab='users'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${hrSubTab==='users' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">1. Danh sách Nhân viên & Mật khẩu (${db.users.length})</button>
      <button onclick="hrSubTab='company'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${hrSubTab==='company' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">2. Thông tin Doanh nghiệp CTS</button>
      <button onclick="hrSubTab='perms'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${hrSubTab==='perms' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">3. Phân quyền Chi tiết</button>
      <button onclick="hrSubTab='audit'; renderMain()" class="px-4 py-2 text-xs font-semibold border-b-2 transition ${hrSubTab==='audit' ? 'border-blue-800 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}">4. Nhật ký Thao tác (${db.auditLogs.length})</button>
    </div>

    <div id="hrSubContainer"></div>
  `;

  const sub = document.getElementById('hrSubContainer');
  if (hrSubTab === 'users') {
    const meta = getPaginatedData('hr_users', db.users);
    const sel = getSelSet('users');
    const allIds = meta.pagedItems.filter(u => u.role !== 'Admin').map(u => u.id);
    sub.innerHTML = `
      ${renderBulkToolbar('users', 'hr_admin', null, 'bulkDeleteUsers')}
      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('users', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
                <th>Mã NV</th>
                <th>Họ và tên</th>
                <th>Email / Tên đăng nhập</th>
                <th>Mật khẩu</th>
                <th>Phòng ban</th>
                <th>Vai trò</th>
                <th>Trạng thái</th>
                <th class="text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.map(u => `
                <tr class="${sel.has(u.id)?'row-selected':''}">
                  <td>${u.role !== 'Admin' ? `<input type="checkbox" ${sel.has(u.id)?'checked':''} onchange="toggleRowSelect('users','${u.id}',event)">` : ''}</td>
                  <td class="font-bold text-blue-800">${u.id}</td>
                  <td class="font-semibold">${u.name}</td>
                  <td class="font-mono text-xs">${u.username}</td>
                  <td class="text-xs text-slate-500">•••••••• ${u.mustChangePw ? '<span class="ml-1 px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 text-[10px] font-semibold">Chờ đổi MK</span>' : ''}</td>
                  <td>${u.dept}</td>
                  <td><span class="px-2 py-0.5 rounded bg-blue-50 text-blue-800 text-[11px] font-bold">${u.role}</span></td>
                  <td><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${u.status==='Hoạt động'?'bg-emerald-100 text-emerald-800':'bg-rose-100 text-rose-800'}">${u.status}</span></td>
                  <td class="text-right space-x-1 whitespace-nowrap">
                    <button onclick="openUserModal('${u.id}')" class="px-2.5 py-1 bg-white border border-blue-300 text-blue-800 rounded text-xs font-semibold hover:bg-blue-50">Sửa</button>
                    ${u.role !== 'Admin' ? `<button onclick="deleteUserAccount('${u.id}')" class="px-2.5 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>` : ''}
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('hr_users', meta)}
      </div>
    `;
  } else if (hrSubTab === 'company') {
    const s = db.sellerInfo || DEFAULT_SELLER_INFO;
    sub.innerHTML = `
      <div class="bg-white rounded-xl border border-slate-200 p-5 max-w-3xl text-xs space-y-4">
        <div class="font-bold text-sm text-slate-900 border-b border-slate-100 pb-2">Thông tin Pháp nhân CTS (Hiển thị trên Header & Phiếu PO / Phiếu Giao Hàng A4)</div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="block font-semibold mb-1">Tên đầy đủ Công ty *</label><input id="co_name" value="${s.companyName}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold"></div>
          <div><label class="block font-semibold mb-1">Tên viết tắt / Logo chữ</label><input id="co_short" value="${s.shortName || 'CTS'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800"></div>
          <div><label class="block font-semibold mb-1">Mã số thuế</label><input id="co_tax" value="${s.taxCode}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono"></div>
          <div><label class="block font-semibold mb-1">Người đại diện pháp luật</label><input id="co_rep" value="${s.representative || ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
          <div class="md:col-span-2"><label class="block font-semibold mb-1">Địa chỉ trụ sở / Nhà máy</label><input id="co_addr" value="${s.address}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
          <div><label class="block font-semibold mb-1">Điện thoại / Hotline</label><input id="co_phone" value="${s.phone}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
          <div><label class="block font-semibold mb-1">Email liên hệ</label><input id="co_email" value="${s.email}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
          <div class="md:col-span-2"><label class="block font-semibold mb-1">Tài khoản Ngân hàng thanh toán</label><input id="co_bank" value="${s.bankAccount}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
          <div class="md:col-span-2">
            <label class="block font-semibold mb-1">Logo Công ty (Tải ảnh hoặc dán URL)</label>
            <div class="flex flex-wrap items-center gap-3">
              <input id="co_logo" value="${s.logoUrl || ''}" placeholder="Dán link ảnh logo hoặc chọn file..." class="flex-1 border border-slate-300 rounded-lg px-3 py-1.5">
              <label class="px-3 py-1.5 bg-slate-100 border border-slate-300 rounded-lg font-semibold cursor-pointer hover:bg-slate-200">
                Chọn file Logo
                <input type="file" accept="image/*" onchange="handleCompanyLogoUpload(event)" class="hidden">
              </label>
            </div>
            ${s.logoUrl ? `<img src="${s.logoUrl}" class="h-12 mt-2 rounded border border-slate-200 p-1 bg-white">` : ''}
          </div>
        </div>
        <div class="pt-2">
          <button onclick="saveCompanyInfo()" class="px-4 py-2 bg-blue-800 text-white rounded-lg font-semibold hover:bg-blue-900">Lưu thông tin Doanh nghiệp</button>
        </div>
      </div>
    `;
  } else if (hrSubTab === 'perms') {
    const nonAdmins = db.users.filter(u => u.role !== 'Admin');
    const selectedUserId = nonAdmins[0]?.id || '';
    sub.innerHTML = `
      <div class="bg-white rounded-xl border border-slate-200 p-4 text-xs">
        <div class="flex flex-wrap items-center justify-between gap-3 mb-3">
          <div class="font-bold text-slate-800">Ma trận Phân quyền Chi tiết theo Nhân viên (Xem / Thêm / Sửa / Xóa)</div>
          <select id="permUserSelect" onchange="renderPermMatrix(this.value)" class="border border-slate-300 rounded-lg px-3 py-1.5 font-semibold">
            ${nonAdmins.map(u => `<option value="${u.id}">${u.name} (${u.role} - ${u.dept})</option>`).join('')}
          </select>
        </div>
        <div id="permMatrixTable" class="overflow-x-auto"></div>
      </div>
    `;
    if (selectedUserId) renderPermMatrix(selectedUserId);
  } else {
    const meta = getPaginatedData('hr_audit', getFilteredAuditLogs());
    const sel = getSelSet('audit_logs');
    const allIds = meta.pagedItems.map(l => String(l.id));
    sub.innerHTML = `
      ${renderAuditFilterBar()}
      ${renderBulkToolbar('audit_logs', 'hr_admin', null, 'bulkDeleteAuditLogs')}
      <div class="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full table-dense text-left">
            <thead>
              <tr>
                <th class="w-8"><input type="checkbox" ${sel.size===allIds.length && allIds.length>0?'checked':''} onchange="toggleSelectAll('audit_logs', ${JSON.stringify(allIds).replace(/"/g,"'")})"></th>
                <th>Thời gian</th>
                <th>Người thao tác</th>
                <th>Vai trò</th>
                <th>Phân hệ</th>
                <th>Hành động</th>
                <th>Chi tiết</th>
                <th class="text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${meta.pagedItems.map(l => `
                <tr class="${sel.has(String(l.id))?'row-selected':''}">
                  <td><input type="checkbox" ${sel.has(String(l.id))?'checked':''} onchange="toggleRowSelect('audit_logs','${String(l.id)}',event)"></td>
                  <td class="font-mono text-[11px] text-slate-500 whitespace-nowrap">${l.time}</td>
                  <td class="font-semibold">${l.user}</td>
                  <td><span class="px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 text-[10px] font-semibold">${l.role}</span></td>
                  <td class="font-medium text-blue-800">${l.module}</td>
                  <td><span class="px-2 py-0.5 rounded bg-blue-50 text-blue-800 text-[11px] font-semibold">${l.action}</span></td>
                  <td class="text-xs text-slate-700">${l.detail}</td>
                  <td class="text-right whitespace-nowrap">
                    <button onclick="deleteAuditLogItem('${String(l.id)}')" class="px-2 py-1 bg-rose-50 border border-rose-200 text-rose-700 rounded text-xs font-semibold hover:bg-rose-100">Xóa</button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
        ${renderPaginationFooter('hr_audit', meta)}
      </div>
    `;
  }
}

function bulkDeleteUsers() {
  const sel = getSelSet('users');
  db.users = db.users.filter(u => u.role === 'Admin' || !sel.has(u.id));
  logAudit('Nhân sự & Phân quyền', 'Xóa hàng loạt nhân sự', `Xóa ${sel.size} tài khoản`);
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các tài khoản đã chọn!', 'info');
}

function deleteAuditLogItem(idStr) {
  db.auditLogs = db.auditLogs.filter(l => String(l.id) !== idStr);
  saveDB(); renderMain(); showToast('Đã xóa dòng nhật ký!', 'info');
}

function bulkDeleteAuditLogs() {
  const sel = getSelSet('audit_logs');
  db.auditLogs = db.auditLogs.filter(l => !sel.has(String(l.id)));
  sel.clear(); saveDB(); renderMain(); showToast('Đã xóa các dòng nhật ký đã chọn!', 'info');
}

function handleCompanyLogoUpload(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function(e) {
    const inp = document.getElementById('co_logo');
    if (inp) inp.value = e.target.result;
  };
  reader.readAsDataURL(file);
}

function saveCompanyInfo() {
  db.sellerInfo = {
    companyName: document.getElementById('co_name').value.trim() || DEFAULT_SELLER_INFO.companyName,
    shortName: document.getElementById('co_short').value.trim() || 'CTS',
    taxCode: document.getElementById('co_tax').value.trim(),
    representative: document.getElementById('co_rep').value.trim(),
    address: document.getElementById('co_addr').value.trim(),
    phone: document.getElementById('co_phone').value.trim(),
    email: document.getElementById('co_email').value.trim(),
    bankAccount: document.getElementById('co_bank').value.trim(),
    logoUrl: document.getElementById('co_logo').value.trim()
  };
  logAudit('Nhân sự & Phân quyền', 'Cập nhật DN', `Cập nhật thông tin doanh nghiệp ${db.sellerInfo.companyName}`);
  saveDB(); renderTopbarBrand(); renderMain(); showToast('Đã lưu thông tin doanh nghiệp CTS!', 'success');
}

function renderPermMatrix(userId) {
  const box = document.getElementById('permMatrixTable');
  const u = db.users.find(x => x.id === userId);
  if (!box || !u) return;

  box.innerHTML = `
    <table class="w-full table-dense text-left border border-slate-200">
      <thead>
        <tr>
          <th>Phân hệ ERP</th>
          <th class="text-center">Xem</th>
          <th class="text-center">Thêm</th>
          <th class="text-center">Sửa</th>
          <th class="text-center">Xóa</th>
        </tr>
      </thead>
      <tbody>
        ${MODULES_CONFIG.filter(m => m.id !== 'hr_admin').map(m => {
          const p = getUserModulePerm(u, m.id);
          return `
            <tr>
              <td class="font-semibold">${m.code}. ${m.name}</td>
              ${['view', 'add', 'edit', 'del'].map(act => `
                <td class="text-center">
                  <input type="checkbox" ${p[act]?'checked':''} onchange="setUserPerm('${u.id}','${m.id}','${act}',this.checked)" class="w-4 h-4 accent-blue-800 cursor-pointer">
                </td>
              `).join('')}
            </tr>
          `;
        }).join('')}
      </tbody>
    </table>
  `;
}

function setUserPerm(userId, modId, act, val) {
  const u = db.users.find(x => x.id === userId);
  if (!u) return;
  if (!db.userPermissions[userId]) {
    db.userPermissions[userId] = {};
    MODULES_CONFIG.forEach(m => { db.userPermissions[userId][m.id] = { ...getDefaultRolePerm(u.role, m.id) }; });
  }
  if (!db.userPermissions[userId][modId]) {
    db.userPermissions[userId][modId] = { ...getDefaultRolePerm(u.role, modId) };
  }
  db.userPermissions[userId][modId][act] = val;
  logAudit('Phân quyền', 'Cập nhật quyền', `${u.name} - ${modId}.${act} = ${val}`);
  saveDB();
  showToast('Đã cập nhật quyền hạn!', 'success');
}

function openUserModal(userId = null) {
  const u = userId ? db.users.find(x => x.id === userId) : null;
  const nextId = 'USR-' + String(db.users.length + 1).padStart(2, '0');
  openModal(u ? `Sửa Nhân viên & Tài khoản (${u.id})` : 'Thêm Nhân viên & Tài khoản mới', `
    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
      <div><label class="block font-semibold mb-1">Mã NV</label><input id="usr_id" value="${u ? u.id : nextId}" ${u?'readonly':''} class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-bold text-blue-800 ${u?'bg-slate-50':''}"></div>
      <div><label class="block font-semibold mb-1">Họ và tên *</label><input id="usr_name" value="${u ? u.name : ''}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-semibold"></div>
      <div><label class="block font-semibold mb-1">Email / Tên đăng nhập *</label><input id="usr_user" value="${u ? u.username : ''}" placeholder="ten@ctsmec.vn" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono"></div>
      <div><label class="block font-semibold mb-1">${u ? 'Đặt lại mật khẩu (để trống = giữ nguyên)' : 'Mật khẩu ban đầu *'}</label><input id="usr_pwd" type="password" autocomplete="new-password" value="" placeholder="${u ? 'Không đổi' : 'Tối thiểu 8 ký tự, có chữ và số'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5 font-mono">
        <label class="inline-flex items-center gap-1.5 mt-1 text-[11px] text-slate-600"><input id="usr_mustchg" type="checkbox" checked> Bắt buộc nhân viên đổi MK ở lần đăng nhập tới</label></div>
      <div><label class="block font-semibold mb-1">Phòng ban</label><input id="usr_dept" value="${u ? u.dept : 'Phòng Kinh Doanh'}" class="w-full border border-slate-300 rounded-lg px-3 py-1.5"></div>
      <div><label class="block font-semibold mb-1">Vai trò</label>
        <select id="usr_role" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          ${['Admin', 'Kinh doanh', 'Kế hoạch SX', 'Thủ kho', 'Kế toán'].map(r => `<option value="${r}" ${u?.role===r?'selected':''}>${r}</option>`).join('')}
        </select>
      </div>
      <div class="md:col-span-2"><label class="block font-semibold mb-1">Trạng thái tài khoản</label>
        <select id="usr_status" class="w-full border border-slate-300 rounded-lg px-3 py-1.5">
          <option value="Hoạt động" ${u?.status==='Hoạt động'?'selected':''}>Hoạt động</option>
          <option value="Tạm khóa" ${u?.status==='Tạm khóa'?'selected':''}>Tạm khóa</option>
        </select>
      </div>
    </div>
  `, `
    <button onclick="closeModal()" class="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-semibold">Hủy</button>
    <button onclick="saveUserAccount(${u ? `'${u.id}'` : 'null'})" class="px-4 py-1.5 bg-blue-800 text-white rounded-lg text-xs font-semibold">Lưu Tài khoản</button>
  `);
}

function saveUserAccount(editId) {
  const id = document.getElementById('usr_id').value.trim();
  const name = document.getElementById('usr_name').value.trim();
  const username = document.getElementById('usr_user').value.trim();
  const newPw = document.getElementById('usr_pwd').value;
  const mustChg = document.getElementById('usr_mustchg').checked;
  if (!id || !name || !username) { showToast('Vui lòng nhập đầy đủ Mã NV, Họ tên và Email đăng nhập!', 'error'); return; }
  if (db.users.some(x => x.id !== editId && (x.username || '').trim().toLowerCase() === username.toLowerCase())) { showToast('Email / Tên đăng nhập đã được dùng cho tài khoản khác!', 'error'); return; }
  if (!editId && !newPw) { showToast('Vui lòng nhập mật khẩu ban đầu!', 'error'); return; }
  if (newPw) { const e = checkPasswordPolicy(newPw, null); if (e) { showToast(e, 'error'); return; } }
  const oldU = editId ? db.users.find(x => x.id === editId) : null;
  const payload = {
    id, name, username,
    pwHash: oldU?.pwHash, pwSalt: oldU?.pwSalt, pwChangedAt: oldU?.pwChangedAt, mustChangePw: !!oldU?.mustChangePw,
    dept: document.getElementById('usr_dept').value.trim(),
    role: document.getElementById('usr_role').value,
    status: document.getElementById('usr_status').value
  };
  if (newPw) { setUserPassword(payload, newPw); payload.mustChangePw = mustChg; }
  if (editId) {
    const idx = db.users.findIndex(x => x.id === editId);
    if (idx >= 0) db.users[idx] = payload;
    logAudit('Nhân sự & Phân quyền', 'Sửa tài khoản', `Cập nhật ${name} (${username})`);
  } else {
    db.users.push(payload);
    logAudit('Nhân sự & Phân quyền', 'Thêm tài khoản', `Tạo tài khoản ${name} (${username})`);
  }
  saveDB(); closeModal(); renderMain(); showToast('Đã lưu thông tin nhân viên & tài khoản!', 'success');
}

function deleteUserAccount(userId) {
  const u = db.users.find(x => x.id === userId);
  if (!u || u.role === 'Admin') return;
  db.users = db.users.filter(x => x.id !== userId);
  if (db.currentUserId === userId) {
    db.currentUserId = null;
    clearAuthSession();
  }
  logAudit('Nhân sự & Phân quyền', 'Xóa tài khoản', `Xóa tài khoản ${u.name} (${u.username})`);
  saveDB();
  if (!db.currentUserId) {
    document.getElementById('app').classList.add('hidden');
    document.getElementById('loginScreen').classList.remove('hidden');
    renderLoginScreen();
  } else {
    renderMain();
  }
  showToast(`Đã xóa tài khoản ${u.name}!`, 'info');
}

// ============================================================================
// MODAL & BOOTSTRAP
// ============================================================================
function openModal(title, bodyHtml, footerHtml) {
  document.getElementById('modalTitle').innerText = title;
  document.getElementById('modalBody').innerHTML = bodyHtml;
  document.getElementById('modalFooter').innerHTML = footerHtml || '';
  document.getElementById('modalBackdrop').classList.remove('hidden');
}

function closeModal() {
  document.getElementById('modalBackdrop').classList.add('hidden');
}

function renderApp() {
  document.getElementById('resetDemoBtn')?.classList.toggle('hidden', getCurrentUser()?.role !== 'Admin');
  if (typeof syncDeliveryCompletionState === 'function') syncDeliveryCompletionState();
  renderTopbarBrand();
  renderCurrentUserBadge();
  renderSidebar();
  renderMain();
}

function bootAuthOrApp() {
  const savedUserId = getSavedSessionUserId();
  const validUser = savedUserId ? db.users.find(u => u.id === savedUserId && u.status === 'Hoạt động') : null;

  if (validUser) {
    db.currentUserId = validUser.id;
    saveDB();
    document.getElementById('loginScreen').classList.add('hidden');
    document.getElementById('app').classList.remove('hidden');
    renderApp();
  } else {
    db.currentUserId = null;
    document.getElementById('app').classList.add('hidden');
    document.getElementById('loginScreen').classList.remove('hidden');
    renderLoginScreen();
  }
}

document.addEventListener('click', function(e) {
  const searchWrap = document.getElementById('globalSearchInput')?.parentElement;
  const resBox = document.getElementById('globalSearchResults');
  if (searchWrap && resBox && !searchWrap.contains(e.target)) {
    resBox.classList.add('hidden');
  }
});

(async function startApp() {
  if (CLOUD_ON) {
    try {
      const remote = await cloudLoad();
      if (remote) applyCloudData(remote);
      else window.saveDbToSupabase(db); // lần đầu: đẩy dữ liệu hiện có lên máy chủ
    } catch (e) { console.error(e); alert('Không kết nối được máy chủ dữ liệu (Supabase). Dữ liệu sẽ chỉ lưu trên máy này.'); }
    // tự cập nhật dữ liệu người khác nhập mỗi 30 giây khi không có hộp thoại đang mở
    setInterval(async () => {
      const modalOpen = document.querySelector('#modalBackdrop:not(.hidden)');
      if (!db.currentUserId || modalOpen || document.activeElement?.tagName === 'INPUT') return;
      if (await cloudPull()) renderApp();
    }, 30000);
  }
  bootAuthOrApp();
})();
</script>
</body>
</html>
