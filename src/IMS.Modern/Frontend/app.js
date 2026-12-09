(() => {
  'use strict';
  const $ = (s, root = document) => root.querySelector(s);
  const $$ = (s, root = document) => [...root.querySelectorAll(s)];
  const state = { status: null, user: null, page: 'dashboard', rows: [], dashboard: null, dashboardPeriod: '12M', lookups: {}, cart: [], transaction: null, report: null };
  const pending = new Map();
  let nextId = 0;

  function api(action, payload = {}) {
    return new Promise((resolve, reject) => {
      const id = `m${++nextId}`;
      pending.set(id, { resolve, reject });
      window.chrome.webview.postMessage({ id, action, payload });
    });
  }
  window.chrome.webview.addEventListener('message', event => {
    const message = event.data || {};
    const task = pending.get(message.id);
    if (!task) return;
    pending.delete(message.id);
    if (message.ok) task.resolve(message.data);
    else if (message.cancelled) task.resolve({ cancelled: true });
    else task.reject(new Error(message.error || 'The request failed.'));
  });

  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const num = value => { const parsed = Number(value ?? 0); return Number.isFinite(parsed) ? parsed : 0; };
  const fmt = value => num(value).toLocaleString(undefined, { maximumFractionDigits: 2 });
  const money = value => `${esc(state.dashboard?.settings?.CurrencySymbol || 'Rs')} ${fmt(value)}`;
  const localDate = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0,10); };
  const dateText = value => { if (!value) return '—'; const d = new Date(value); return isNaN(d) ? esc(value) : d.toLocaleDateString(); };
  const toast = (message, type = 'success') => {
    const item = document.createElement('div'); item.className = `toast ${type}`; item.textContent = message;
    $('#toastRegion').append(item); setTimeout(() => item.remove(), 3800);
  };
  const show = (id, on = true) => $(id).classList.toggle('hidden', !on);
  const statusPill = value => {
    const v = String(value || 'Active').toUpperCase();
    const cls = v.includes('OUT') ? 'out' : v.includes('LOW') ? 'low' : v.includes('DISABLED') ? 'disabled' : v.includes('INACTIVE') ? 'inactive' : '';
    return `<span class="status-pill ${cls}">${esc(value || 'Active')}</span>`;
  };
  const modal = (title, subtitle, body, options = {}) => {
    $('#modalCard').className = `modal-card ${options.wide ? 'wide' : ''}`;
    $('#modalCard').innerHTML = `<div class="modal-header"><div><h3>${esc(title)}</h3><p>${esc(subtitle || '')}</p></div><button class="close-button" data-action="close-modal">×</button></div>${body}`;
    show('#modalLayer');
  };
  const closeModal = () => { show('#modalLayer', false); $('#modalCard').innerHTML = ''; state.cart = []; state.transaction = null; };

  async function boot() {
    $('#todayLabel').textContent = new Date().toLocaleDateString(undefined, { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' });
    try { state.status = await api('app.status'); renderConnectionState(); }
    catch (e) { toast(e.message, 'error'); }
  }
  function renderConnectionState() {
    if (!state.status?.connected) { show('#connectScreen'); show('#authScreen', false); show('#appShell', false); return; }
    show('#connectScreen', false); show('#appShell', false); show('#authScreen');
    $('#backendLabel').textContent = `${state.status.backend || 'DATA SOURCE'} CONNECTED`;
    $('#authContext').textContent = state.status.location || '';
    show('#loginForm', !state.status.setupRequired && !state.status.inconsistent);
    show('#setupForm', !!state.status.setupRequired);
    show('#inconsistentBox', !!state.status.inconsistent);
  }
  async function connect(action) {
    try {
      const result = await api(action);
      if (result?.cancelled) return;
      state.status = result; renderConnectionState();
      toast('Data source connected.');
    } catch (e) { toast(e.message, 'error'); }
  }
  async function login(form) {
    const data = Object.fromEntries(new FormData(form));
    try {
      const result = await api('auth.login', data);
      state.user = result.user; await enterApp();
    } catch (e) { toast(e.message, 'error'); }
  }
  async function setup(form) {
    const data = Object.fromEntries(new FormData(form));
    try {
      const result = await api('auth.setup', data);
      state.user = result.user; await enterApp(); toast('Administrator account created.');
    } catch (e) { toast(e.message, 'error'); }
  }
  async function enterApp() {
    show('#authScreen', false); show('#connectScreen', false); show('#appShell');
    $('#userName').textContent = state.user?.fullName || state.user?.username || 'User';
    $('#userRole').textContent = state.user?.role || '';
    $('#userAvatar').textContent = ($('#userName').textContent[0] || 'U').toUpperCase();
    $('#topAvatar').textContent = $('#userAvatar').textContent;
    $('#connectionChip').textContent = state.status?.backend?.includes('Excel') ? 'Excel connected' : 'Local database';
    renderNav(); await navigate('dashboard');
  }
  async function logout() {
    try { await api('auth.logout'); } catch (_) {}
    state.user = null; state.dashboard = null; state.rows = [];
    state.status = await api('app.status'); renderConnectionState(); toast('Signed out.');
  }

  const navGroups = [
    { label: 'OVERVIEW', items: [['dashboard','Dashboard','◫']] },
    { label: 'INVENTORY', items: [['products','Products','▦'],['categories','Categories','◈'],['stock','Stock control','⇅'],['suppliers','Suppliers','▤']] },
    { label: 'COMMERCE', items: [['sales','Sales & POS','⌁'],['purchases','Purchases','↧'],['customers','Customers','♙'],['expenses','Expenses','◌']] },
    { label: 'INSIGHTS', items: [['reports','Reports & charts','▥']] },
    { label: 'DATA TOOLS', items: [['databridge','DataBridge & AI','⇄']] },
    { label: 'ADMINISTRATION', items: [['users','User accounts','♧'],['audit','Audit log','☷'],['settings','Settings & backup','⚙']] }
  ];
  function pageAllowed(page) {
    const role = state.user?.role || '';
    if (role === 'ADMIN') return true;
    if (role === 'MANAGER') return !['users','audit','settings'].includes(page);
    return ['dashboard','products','sales','customers'].includes(page);
  }
  function renderNav() {
    let html = '';
    for (const group of navGroups) {
      const items = group.items.filter(item => pageAllowed(item[0]));
      if (!items.length) continue;
      html += `<div class="nav-caption">${group.label}</div>`;
      html += items.map(([key, label, icon]) => `<button class="nav-item ${state.page === key ? 'active' : ''}" data-page="${key}"><span class="nav-icon">${icon}</span><span>${label}</span></button>`).join('');
    }
    $('#mainNav').innerHTML = html;
  }
  async function navigate(page) {
    if (!pageAllowed(page)) { toast('Your account cannot open that section.', 'error'); return; }
    state.page = page; renderNav();
    const names = {dashboard:'Dashboard',products:'Products',categories:'Categories',stock:'Stock control',sales:'Sales & POS',purchases:'Purchases',customers:'Customers',suppliers:'Suppliers',expenses:'Expenses',reports:'Reports & charts',databridge:'DataBridge & AI',users:'User accounts',audit:'Audit log',settings:'Settings & backup'};
    $('#pageTitle').textContent = names[page] || 'Dashboard';
    $('#breadcrumb').textContent = `IMS MODERN / ${page.toUpperCase()}`;
    try {
      if (page === 'dashboard') await renderDashboard();
      else if (page === 'reports') renderReportsHome();
      else if (page === 'settings') await renderSettings();
      else if (page === 'stock') await renderStock();
      else if (page === 'sales') await renderSales();
      else if (page === 'purchases') await renderPurchases();
      else if (page === 'users') await renderUsers();
      else if (page === 'audit') await renderAudit();
      else if (page === 'databridge') renderDataBridgeHome();
      else await renderTablePage(page);
    } catch (e) { toast(e.message, 'error'); $('#pageContent').innerHTML = `<div class="panel empty-state"><strong>Could not load this section</strong>${esc(e.message)}</div>`; }
  }
  async function loadRows(table, search = '') {
    const result = await api('table.list', { table, search }); return result.rows || [];
  }

  async function renderDashboard() {
    const data = await api('dashboard.get', { period: state.dashboardPeriod }); state.dashboard = data;
    const s = data.stats;
    const isStaff = state.user?.role === 'STAFF';
    const cards = [
      ['Active products', fmt(s.products), 'Products in your catalogue', 'cyan', '▦'],
      ['Units in stock', fmt(s.stockUnits), 'Across all product categories', 'blue', '⇅'],
      ['Sales today', money(s.revenueToday), 'Recorded sales revenue', 'green', '↗'],
      ['Profit today', money(s.profitToday), 'Gross margin less today’s expenses', 'orange', '◌'],
      ['Low stock', fmt(s.lowStock), 'Products at or below minimum', 'orange', '⌁'],
      ['Out of stock', fmt(s.outOfStock), 'Active products with zero stock', 'orange', '○'],
      ['Monthly purchases', money(s.purchasesMonth), 'Purchases recorded this month', 'blue', '↧'],
      ['Inventory cost value', money(s.inventoryCost), 'Current stock × purchase price', 'cyan', '◈']
    ].filter(card => !isStaff || !['Sales today','Profit today','Monthly purchases','Inventory cost value'].includes(card[0]));
    const maxTrend = Math.max(1, ...data.trend.map(x => num(x.value)));
    const bars = data.trend.map(x => `<div class="bar-column"><span class="bar-value">${num(x.value) ? fmt(x.value) : ''}</span><div class="bar-track"><div class="bar-fill" style="height:${Math.max(2, num(x.value)/maxTrend*100)}%"></div></div><span class="bar-label">${esc(x.label)}</span></div>`).join('');
    const maxCat = Math.max(1, ...data.byCategory.map(x => num(isStaff ? x.stockUnits : x.stockValue)));
    const cats = data.byCategory.map(x => `<div class="category-row"><span class="category-name">${esc(x.category)} <small>· ${fmt(x.stockUnits)} units</small></span><span class="category-value">${isStaff ? fmt(x.stockUnits) + ' units' : money(x.stockValue)}</span><div class="progress-track"><div class="progress-fill" style="width:${num(isStaff ? x.stockUnits : x.stockValue)/maxCat*100}%"></div></div></div>`).join('') || '<div class="empty-state">No categories yet.</div>';
    const maxSalesCat = Math.max(1, ...data.categorySales.map(x => num(x.revenue)));
    const salesCats = data.categorySales.map(x => `<div class="category-row"><span class="category-name">${esc(x.category)}</span><span class="category-value">${money(x.revenue)}</span><div class="progress-track"><div class="progress-fill" style="width:${num(x.revenue)/maxSalesCat*100}%"></div></div></div>`).join('') || '<div class="empty-state">No category sales in this period.</div>';
    const recent = data.recentSales.map(x => `<tr><td>${esc(x.invoice)}</td><td>${esc(x.customer)}</td><td>${esc(x.date)}</td><td>${isStaff ? '—' : money(x.total)}</td><td><button class="small-button" data-action="open-invoice" data-id="${esc(x.saleId)}">View</button></td></tr>`).join('');
    const low = data.lowRows.map(x => `<tr><td>${esc(x.product)}</td><td>${esc(x.category)}</td><td>${fmt(x.stock)}</td><td>${fmt(x.min)}</td><td>${statusPill(x.status)}</td></tr>`).join('');
    const periods = [['TODAY','Today'],['7D','7 days'],['30D','30 days'],['90D','90 days'],['MTD','MTD'],['LASTM','Last month'],['12M','12 months'],['YTD','YTD'],['ALL','All time']];
    const periodButtons = periods.map(([key,label]) => `<button class="small-button ${state.dashboardPeriod===key?'period-active':''}" data-action="dashboard-period" data-period="${key}">${label}</button>`).join('');
    const financialCharts = isStaff ? '' : `<div class="period-toolbar"><span>SALES ANALYTICS · ${esc(data.periodLabel.toUpperCase())}</span><div class="period-buttons">${periodButtons}</div></div>
      <div class="dashboard-grid"><section class="panel"><div class="panel-header"><div><h3>Sales over time</h3><p>Revenue grouped by ${['TODAY','7D','30D','90D'].includes(data.period)?'hour or day':'month'} for ${esc(data.periodLabel.toLowerCase())}</p></div><span class="panel-tag">${esc(state.dashboardPeriod)}</span></div><div class="bar-chart">${bars || '<div class="empty-state">No sales in this period.</div>'}</div></section>
      <section class="panel"><div class="panel-header"><div><h3>Sales by product category</h3><p>Revenue from completed sale lines in the selected period</p></div></div><div class="category-list">${salesCats}</div></section></div>`;
    const stockNavigationButton = isStaff ? '' : '<button class="small-button" data-page="stock">Open stock</button>';
    $('#pageContent').innerHTML = `
      <div class="page-heading"><div><h3>Good ${greeting()}, ${esc(state.user?.fullName?.split(' ')[0] || 'there')}.</h3><p>Here is what is happening across your inventory today.</p></div><div class="page-actions"><button class="secondary-button" data-action="refresh">↻ Refresh overview</button><button class="primary-button" data-action="new-sale">New sale <span>＋</span></button></div></div>
      <div class="stats-grid">${cards.map(c => `<div class="stat-card ${c[3]}"><span class="stat-icon">${c[4]}</span><div class="stat-label">${c[0]}</div><div class="stat-value">${c[1]}</div><div class="stat-note">${c[2]}</div></div>`).join('')}</div>
      ${financialCharts}
      <div class="panel category-inventory-panel"><div class="panel-header"><div><h3>Inventory by category</h3><p>${isStaff ? 'Current units for each product category' : 'Current units and cost value for each category'}</p></div></div><div class="category-list category-columns">${cats}</div></div>
      <div class="split-panels"><section class="panel"><div class="panel-header"><div><h3>Recent sales</h3><p>Latest invoices added to the system</p></div><button class="small-button" data-page="sales">View all</button></div>${recent ? `<div class="data-table-wrap"><table class="data-table"><thead><tr><th>Invoice</th><th>Customer</th><th>Date</th><th>Total</th><th></th></tr></thead><tbody>${recent}</tbody></table></div>` : '<div class="empty-state">No sales recorded yet.</div>'}</section>
      <section class="panel"><div class="panel-header"><div><h3>Stock attention</h3><p>Products that may need restocking</p></div>${stockNavigationButton}</div>${low ? `<div class="data-table-wrap"><table class="data-table"><thead><tr><th>Product</th><th>Category</th><th>Stock</th><th>Minimum</th><th>Status</th></tr></thead><tbody>${low}</tbody></table></div>` : '<div class="empty-state">Your active products are above their minimum stock.</div>'}</section></div>`;
  }
  const greeting = () => { const h = new Date().getHours(); return h < 12 ? 'morning' : h < 18 ? 'afternoon' : 'evening'; };

  const pageConfig = {
    products: { table:'Products', title:'Product catalogue', subtitle:'Maintain products, prices, categories and stock limits.', add:'Add product', fields:[['ProductName','Product name','text',true],['Barcode','Barcode','text'],['Category','Category','select','Categories'],['Brand','Brand','text'],['SupplierID','Supplier','select','Suppliers'],['PurchasePrice','Purchase price','number'],['SellingPrice','Selling price','number'],['Stock','Opening stock','number'],['MinStock','Minimum stock','number'],['MaxStock','Maximum stock','number'],['Unit','Unit','text'],['ExpiryDate','Expiry date','date'],['Description','Description','textarea'],['Status','Status','select',['Active','Inactive']]] },
    categories: { table:'Categories', title:'Product categories', subtitle:'Group products for clearer stock summaries and reporting.', add:'Add category', fields:[['CategoryName','Category name','text',true],['Description','Description','textarea']] },
    customers: { table:'Customers', title:'Customer directory', subtitle:'Keep customer contact details and spending history together.', add:'Add customer', fields:[['CustomerName','Customer name','text',true],['Phone','Phone','text'],['Email','Email','email'],['Address','Address','textarea']] },
    suppliers: { table:'Suppliers', title:'Supplier directory', subtitle:'Manage supplier contacts and purchase relationships.', add:'Add supplier', fields:[['SupplierName','Supplier name','text',true],['ContactPerson','Contact person','text'],['Phone','Phone','text'],['Email','Email','email'],['Address','Address','textarea']] },
    expenses: { table:'Expenses', title:'Expense register', subtitle:'Record operating expenses and review their effect on profit.', add:'Add expense', fields:[['ExpenseDate','Expense date','date',true],['Category','Category','text',true],['Description','Description','textarea'],['Amount','Amount','number',true]] }
  };

  async function renderTablePage(page) {
    const cfg = pageConfig[page]; if (!cfg) return;
    const rows = await loadRows(cfg.table); state.rows = rows;
    drawTablePage(page, rows);
  }
  function drawTablePage(page, rows) {
    const cfg = pageConfig[page];
    const readOnlyProducts = cfg.table === 'Products' && state.user?.role === 'STAFF';
    const canDeleteCustomers = state.user?.role === 'ADMIN';
    const canDeleteProducts = state.user?.role === 'ADMIN';
    const addControl = readOnlyProducts ? '<span class="muted-cell">Read-only access for Staff</span>' : `<button class="primary-button" data-action="add-record" data-table="${cfg.table}">${cfg.add} <span>＋</span></button>`;
    const head = `<div class="page-heading"><div><h3>${cfg.title}</h3><p>${cfg.subtitle}</p></div><div class="page-actions">${addControl}</div></div>`;
    let columns = cfg.table === 'Products' ? [['ProductID','ID'],['ProductName','Product'],['Category','Category'],['SellingPrice','Selling price'],['Stock','Stock'],['MinStock','Minimum'],['Status','Status']] :
      cfg.table === 'Categories' ? [['CategoryID','ID'],['CategoryName','Category'],['Description','Description']] :
      cfg.table === 'Customers' ? [['CustomerID','ID'],['CustomerName','Customer'],['Phone','Phone'],['Email','Email'],['TotalSpent','Total spent']] :
      cfg.table === 'Suppliers' ? [['SupplierID','ID'],['SupplierName','Supplier'],['ContactPerson','Contact'],['Phone','Phone'],['TotalPurchases','Purchases']] :
      [['ExpenseID','ID'],['ExpenseDate','Date'],['Category','Category'],['Description','Description'],['Amount','Amount']];
    const body = rows.map(r => `<tr>${columns.map(([key]) => `<td>${key === 'Status' ? statusPill(r[key]) : key === 'SellingPrice' || key === 'TotalSpent' || key === 'TotalPurchases' || key === 'Amount' ? money(r[key]) : key.endsWith('Date') ? dateText(r[key]) : esc(r[key] ?? '—')}</td>`).join('')}<td>${readOnlyProducts ? '<span class="muted-cell">View only</span>' : `<button class="small-button" data-action="edit-record" data-table="${cfg.table}" data-id="${esc(r[ImsKey(cfg.table)])}">Edit</button>`} ${(cfg.table === 'Products' && canDeleteProducts) || cfg.table === 'Expenses' || cfg.table === 'Categories' || cfg.table === 'Suppliers' || (cfg.table === 'Customers' && canDeleteCustomers && r.CustomerID !== 'CUS-00000') ? `<button class="small-button" data-action="delete-record" data-table="${cfg.table}" data-id="${esc(r[ImsKey(cfg.table)])}">Delete</button>` : ''}</td></tr>`).join('');
    $('#pageContent').innerHTML = `${head}<div class="panel"><div class="table-tools"><input class="search-input" id="tableSearch" placeholder="Search ${cfg.table.toLowerCase()}…"><span class="table-count">${rows.length} records</span></div><div class="data-table-wrap"><table class="data-table"><thead><tr>${columns.map(c=>`<th>${c[1]}</th>`).join('')}<th>Actions</th></tr></thead><tbody id="recordRows">${body || `<tr><td colspan="${columns.length+1}"><div class="empty-state"><strong>No records yet</strong>Use “${cfg.add}” to add your first record.</div></td></tr>`}</tbody></table></div></div>`;
    $('#tableSearch').addEventListener('input', e => {
      const q = e.target.value.toLowerCase(); const filtered = rows.filter(r => Object.values(r).some(v => String(v ?? '').toLowerCase().includes(q)));
      $('#recordRows').innerHTML = filtered.map(r => `<tr>${columns.map(([key]) => `<td>${key === 'Status' ? statusPill(r[key]) : ['SellingPrice','TotalSpent','TotalPurchases','Amount'].includes(key) ? money(r[key]) : key.endsWith('Date') ? dateText(r[key]) : esc(r[key] ?? '—')}</td>`).join('')}<td>${readOnlyProducts ? '<span class="muted-cell">View only</span>' : `<button class="small-button" data-action="edit-record" data-table="${cfg.table}" data-id="${esc(r[ImsKey(cfg.table)])}">Edit</button>`} ${(cfg.table === 'Products' && canDeleteProducts) || cfg.table === 'Expenses' || cfg.table === 'Categories' || cfg.table === 'Suppliers' || (cfg.table === 'Customers' && canDeleteCustomers && r.CustomerID !== 'CUS-00000') ? `<button class="small-button" data-action="delete-record" data-table="${cfg.table}" data-id="${esc(r[ImsKey(cfg.table)])}">Delete</button>` : ''}</td></tr>`).join('') || `<tr><td colspan="${columns.length+1}"><div class="empty-state">No matching records.</div></td></tr>`;
    });
  }
  const ImsKey = table => ({Products:'ProductID',Categories:'CategoryID',Customers:'CustomerID',Suppliers:'SupplierID',Expenses:'ExpenseID',Users:'UserID'})[table] || 'ID';

  async function openRecordForm(table, id = '') {
    const page = Object.keys(pageConfig).find(k => pageConfig[k].table === table); if (!page) return;
    const cfg = pageConfig[page];
    const existing = id ? (state.rows.find(x => String(x[ImsKey(table)]) === id) || (await loadRows(table)).find(x => String(x[ImsKey(table)]) === id)) : {};
    if (table === 'Customers' && id === 'CUS-00000') { toast('The built-in Walk-in Customer is read-only.', 'error'); return; }
    const fields = [];
    for (const [key,label,type,requiredOrOptions] of cfg.fields) {
      let required = requiredOrOptions === true;
      let options = Array.isArray(requiredOrOptions) ? requiredOrOptions : [];
      if (type === 'select' && typeof requiredOrOptions === 'string') {
        const lookupTable = requiredOrOptions;
        const lookup = await loadRows(lookupTable);
        options = lookupTable === 'Categories' ? lookup.map(x=>x.CategoryName) : lookup.map(x=>({value:x.SupplierID,label:x.SupplierName}));
      }
      let value = existing?.[key] ?? (type === 'date' ? localDate() : '');
      if (type === 'date' && value) value = String(value).slice(0, 10);
      if (key === 'Status' && !value) value = 'Active';
      if (key === 'Unit' && !value) value = 'pcs';
      if (type === 'select') {
        const optionHtml = options.map(opt => { const val = typeof opt === 'string' ? opt : opt.value; const labelText = typeof opt === 'string' ? opt : opt.label; return `<option value="${esc(val)}" ${String(value)===String(val)?'selected':''}>${esc(labelText)}</option>`; }).join('');
        fields.push(`<label class="form-field"><span>${label}${required?' *':''}</span><select class="field-select" name="${key}" ${required?'required':''}><option value="">Select…</option>${optionHtml}</select></label>`);
      } else if (type === 'textarea') fields.push(`<label class="form-field full-span"><span>${label}</span><textarea class="field-textarea" name="${key}">${esc(value)}</textarea></label>`);
      else fields.push(`<label class="form-field"><span>${label}${required?' *':''}</span><input class="field-input" name="${key}" type="${type}" value="${esc(value)}" ${required?'required':''} step="0.01" ${table==='Products'&&key==='Stock'&&id?'disabled':''}></label>`);
    }
    let extra = '';
    if (table === 'Products' && id) extra = `<p class="field-hint">On existing products, stock is changed through Stock control so every change is logged.</p>`;
    modal(id ? `Edit ${page.slice(0,-1)}` : cfg.add, cfg.subtitle, `<form id="recordForm"><input type="hidden" name="${ImsKey(table)}" value="${esc(id)}"><div class="form-grid">${fields.join('')}</div>${extra}<div class="modal-actions"><button type="button" class="secondary-button" data-action="close-modal">Cancel</button><button class="primary-button" type="submit">Save record</button></div></form>`);
    $('#recordForm').addEventListener('submit', async e => {
      e.preventDefault(); const row = Object.fromEntries(new FormData(e.currentTarget));
      if (table === 'Products') ['PurchasePrice','SellingPrice','Stock','MinStock','MaxStock'].forEach(k => row[k] = num(row[k]));
      if (table === 'Expenses') row.Amount = num(row.Amount);
      try { await api('record.save',{table,row}); closeModal(); toast('Record saved.'); await navigate(page); }
      catch(err){toast(err.message,'error');}
    });
  }

  async function deleteRecord(table,id) {
    if (!confirm(`Delete this ${table.toLowerCase()} record?`)) return;
    try { await api('record.delete',{table,id}); toast('Record deleted.'); await navigate(state.page); }
    catch(e){toast(e.message,'error');}
  }

  async function renderStock() {
    const [products,movements] = await Promise.all([loadRows('Products'),loadRows('Inventory')]);
    state.rows = products;
    const sorted = [...products].sort((a,b)=>num(a.Stock)-num(b.Stock));
    const body = sorted.map(p=>`<tr><td>${esc(p.ProductID)}</td><td>${esc(p.ProductName)}</td><td>${esc(p.Category)}</td><td>${fmt(p.Stock)} ${esc(p.Unit||'')}</td><td>${fmt(p.MinStock)}</td><td>${statusPill(num(p.Stock)<=0?'OUT OF STOCK':num(p.Stock)<=num(p.MinStock)?'LOW STOCK':'IN STOCK')}</td><td><button class="small-button" data-action="adjust-stock" data-id="${esc(p.ProductID)}">Adjust</button></td></tr>`).join('');
    const moves = [...movements].sort((a,b)=>new Date(b.MovementDate)-new Date(a.MovementDate)).slice(0,15).map(m=>{const prod=products.find(p=>p.ProductID===m.ProductID);return `<tr><td>${dateText(m.MovementDate)}</td><td>${esc(prod?.ProductName||m.ProductID)}</td><td>${esc(m.MovementType)}</td><td>${num(m.Quantity)>0?'+':''}${fmt(m.Quantity)}</td><td>${fmt(m.StockAfter)}</td><td>${esc(m.ReferenceID)}</td></tr>`}).join('');
    $('#pageContent').innerHTML = `<div class="page-heading"><div><h3>Stock control</h3><p>Review live quantities, spot low stock and post a counted-stock adjustment.</p></div><button class="secondary-button" data-action="refresh">↻ Refresh</button></div><div class="panel"><div class="panel-header"><div><h3>Current inventory</h3><p>${products.length} products · stock changes are recorded in the movement ledger</p></div></div><div class="data-table-wrap"><table class="data-table"><thead><tr><th>Product ID</th><th>Product</th><th>Category</th><th>On hand</th><th>Minimum</th><th>Status</th><th>Action</th></tr></thead><tbody>${body||'<tr><td colspan="7">No products.</td></tr>'}</tbody></table></div></div><div class="panel" style="margin-top:14px"><div class="panel-header"><div><h3>Recent stock movements</h3><p>Sales, purchases, opening stock and manual adjustments</p></div></div><div class="data-table-wrap"><table class="data-table"><thead><tr><th>Date</th><th>Product</th><th>Type</th><th>Change</th><th>Stock after</th><th>Reference</th></tr></thead><tbody>${moves||'<tr><td colspan="6">No stock movements.</td></tr>'}</tbody></table></div></div>`;
  }
  async function openAdjustForm(id) {
    const p = state.rows.find(x=>x.ProductID===id) || (await loadRows('Products')).find(x=>x.ProductID===id);
    modal('Adjust stock', `Current quantity: ${fmt(p.Stock)} ${p.Unit||'units'}`, `<form id="adjustForm"><label class="form-field"><span>Product</span><input class="field-input" disabled value="${esc(p.ProductName)}"></label><label class="form-field"><span>Physical counted quantity *</span><input class="field-input" name="countedQuantity" type="number" min="0" step="0.01" required value="${fmt(p.Stock)}"></label><label class="form-field"><span>Reason *</span><select class="field-select" name="reason" required><option value="">Choose reason…</option><option>Physical count</option><option>Damaged goods</option><option>Correction</option><option>Opening balance</option><option>Other</option></select></label><label class="form-field"><span>Note</span><textarea class="field-textarea" name="note"></textarea></label><div class="modal-actions"><button type="button" class="secondary-button" data-action="close-modal">Cancel</button><button class="primary-button">Save adjustment</button></div></form>`);
    $('#adjustForm').addEventListener('submit',async e=>{e.preventDefault();const form=Object.fromEntries(new FormData(e.currentTarget));form.productId=id;form.countedQuantity=num(form.countedQuantity);try{await api('stock.adjust',form);closeModal();toast('Stock adjustment recorded.');await renderStock();}catch(err){toast(err.message,'error')}});
  }

  async function renderSales() {
    const [sales,customers,products] = await Promise.all([loadRows('Sales'),loadRows('Customers'),loadRows('Products')]);
    state.lookups={customers,products};
    const sorted=[...sales].sort((a,b)=>new Date(b.SaleDate)-new Date(a.SaleDate));
    const body=sorted.map(s=>{const c=customers.find(x=>x.CustomerID===s.CustomerID);return `<tr><td>${esc(s.InvoiceNo)}</td><td>${esc(c?.CustomerName||'—')}</td><td>${esc(dateText(s.SaleDate))}</td><td>${money(s.Subtotal)}</td><td>${money(s.Discount)}</td><td>${money(s.GrandTotal)}</td><td>${esc(s.UserID)}</td><td><button class="small-button" data-action="open-invoice" data-id="${esc(s.SaleID)}">View / print</button></td></tr>`}).join('');
    $('#pageContent').innerHTML=`<div class="page-heading"><div><h3>Sales & point of sale</h3><p>Create invoices, deduct stock and keep customer totals up to date.</p></div><button class="primary-button" data-action="new-sale">Start a sale <span>＋</span></button></div><div class="panel"><div class="panel-header"><div><h3>Sales history</h3><p>${sales.length} completed transactions</p></div></div><div class="data-table-wrap"><table class="data-table"><thead><tr><th>Invoice</th><th>Customer</th><th>Date</th><th>Subtotal</th><th>Discount</th><th>Total</th><th>Cashier</th><th></th></tr></thead><tbody>${body||'<tr><td colspan="8"><div class="empty-state">No sales yet. Start a sale to create your first invoice.</div></td></tr>'}</tbody></table></div></div>`;
  }
  async function renderPurchases() {
    const [purchases,suppliers] = await Promise.all([loadRows('Purchases'),loadRows('Suppliers')]);
    const body=[...purchases].sort((a,b)=>new Date(b.PurchaseDate)-new Date(a.PurchaseDate)).map(p=>{const s=suppliers.find(x=>x.SupplierID===p.SupplierID);return `<tr><td>${esc(p.PurchaseID)}</td><td>${esc(s?.SupplierName||'—')}</td><td>${dateText(p.PurchaseDate)}</td><td>${money(p.TotalCost)}</td><td>${esc(p.UserID)}</td></tr>`}).join('');
    $('#pageContent').innerHTML=`<div class="page-heading"><div><h3>Purchases</h3><p>Receive stock from suppliers and update purchase costs and supplier totals.</p></div><button class="primary-button" data-action="new-purchase">Record purchase <span>＋</span></button></div><div class="panel"><div class="panel-header"><div><h3>Purchase history</h3><p>${purchases.length} recorded purchases</p></div></div><div class="data-table-wrap"><table class="data-table"><thead><tr><th>Purchase ID</th><th>Supplier</th><th>Date</th><th>Total cost</th><th>Recorded by</th></tr></thead><tbody>${body||'<tr><td colspan="5"><div class="empty-state">No purchases recorded yet.</div></td></tr>'}</tbody></table></div></div>`;
  }

  async function startTransaction(kind) {
    const [products,customers,suppliers]=await Promise.all([
      loadRows('Products'),
      loadRows('Customers'),
      kind === 'purchase' ? loadRows('Suppliers') : Promise.resolve([])
    ]);
    state.lookups={products,customers,suppliers}; state.cart=[]; state.transaction=kind;
    const saleCustomer = customers.find(c => c.CustomerID === 'CUS-00000') || customers[0] || null;
    const defaultSupplier = suppliers.find(s => String(s.Status || 'Active').toLowerCase() === 'active') || suppliers[0] || null;
    const partyOptions = kind === 'sale'
      ? customers.map(c => `<option value="${esc(c.CustomerID)}" ${c.CustomerID === saleCustomer?.CustomerID ? 'selected' : ''}>${esc(c.CustomerName)}</option>`).join('')
      : suppliers.map(s => `<option value="${esc(s.SupplierID)}" ${s.SupplierID === defaultSupplier?.SupplierID ? 'selected' : ''}>${esc(s.SupplierName)}</option>`).join('');
    const partyMissing = kind === 'sale' ? !saleCustomer : !defaultSupplier;
    const productOptions=products.filter(p=>p.Status==='Active').map(p=>`<option value="${esc(p.ProductID)}">${esc(p.ProductName)} · ${fmt(p.Stock)} available</option>`).join('');
    const dateField=kind==='purchase'?`<label class="form-field"><span>Purchase date</span><input class="field-input" type="date" name="purchaseDate" value="${localDate()}"></label>`:'';
    const lineFields=kind==='sale'?`<label class="form-field product-choice"><span>Product</span><select class="field-select" id="lineProduct"><option value="">Select product…</option>${productOptions}</select></label><label class="form-field"><span>Qty</span><input class="field-input" id="lineQty" type="number" step="0.01" min="0.01" value="1"></label><label class="form-field"><span>Unit price</span><input class="field-input" id="linePrice" type="number" step="0.01" min="0" value="0"></label><label class="form-field"><span>Discount</span><input class="field-input" id="lineDiscount" type="number" step="0.01" min="0" value="0"></label>`:`<label class="form-field product-choice"><span>Product</span><select class="field-select" id="lineProduct"><option value="">Select product…</option>${productOptions}</select></label><label class="form-field"><span>Qty</span><input class="field-input" id="lineQty" type="number" step="0.01" min="0.01" value="1"></label><label class="form-field"><span>Unit cost</span><input class="field-input" id="linePrice" type="number" step="0.01" min="0" value="0"></label>`;
    modal(kind==='sale'?'New sale':'New purchase',kind==='sale'?'Build an invoice. Stock is checked again before it is saved.':'Record supplier stock received.',`<form id="transactionForm">${kind==='sale'?`<div class="barcode-scanner"><label class="form-field"><span>Barcode scanner / quick add</span><input class="field-input" id="barcodeScan" inputmode="none" autocomplete="off" placeholder="Scan barcode and press Enter"></label><small>Scans add one unit at the current selling price.</small></div>`:''}<div class="form-grid"><label class="form-field"><span>${kind==='sale'?'Customer':'Supplier'} *</span><select class="field-select" name="partyId" required><option value="">Select ${kind==='sale'?'customer':'supplier'}…</option>${partyOptions}</select></label>${dateField}</div><div class="line-entry ${kind==='purchase'?'purchase':''}">${lineFields}<button class="secondary-button" type="button" data-action="add-cart-line">Add line</button></div><div id="cartArea" class="cart-list"><div class="empty-state">Your cart is empty.</div></div>${kind==='sale'?`<div class="form-grid"><label class="form-field"><span>Invoice discount</span><input class="field-input" name="invoiceDiscount" type="number" min="0" step="0.01" value="0"></label></div>`:''}<div class="cart-total"><span>Subtotal</span><strong id="cartSubtotal">${money(0)}</strong></div><div class="modal-actions"><button type="button" class="secondary-button" data-action="close-modal">Cancel</button><button class="primary-button" type="submit">${kind==='sale'?'Complete sale':'Complete purchase'}</button></div></form>`,{wide:true});
    const partySelect = $('#transactionForm select[name=partyId]');
    // Set the actual DOM value after modal insertion. This is more reliable than
    // relying only on an <option selected> attribute when the modal is reused.
    if (!partyMissing && partySelect) {
      partySelect.value = kind === 'sale' ? String(saleCustomer?.CustomerID || '') : String(defaultSupplier?.SupplierID || '');
    }
    $('#lineProduct').addEventListener('change',e=>{const p=products.find(x=>x.ProductID===e.target.value);$('#linePrice').value=kind==='sale'?num(p?.SellingPrice):num(p?.PurchasePrice)});
    if (kind === 'sale') {
      $('#barcodeScan').addEventListener('keydown', e => {
        if (e.key !== 'Enter') return;
        e.preventDefault();
        const barcode = e.currentTarget.value.trim();
        if (!barcode) return;
        const match = products.find(p => String(p.Barcode || '').trim().toLowerCase() === barcode.toLowerCase() && p.Status === 'Active');
        if (!match) { toast('No active product matches that barcode.', 'error'); e.currentTarget.select(); return; }
        $('#lineProduct').value = match.ProductID;
        $('#lineQty').value = '1';
        $('#linePrice').value = num(match.SellingPrice);
        $('#lineDiscount').value = '0';
        addCartLine();
        e.currentTarget.value = '';
        e.currentTarget.focus();
      });
    }
    if (partyMissing) {
      const select = $('#transactionForm select[name=partyId]');
      select.innerHTML = `<option value="">No ${kind === 'sale' ? 'customer' : 'supplier'} records available — add one first</option>`;
      select.disabled = true;
      toast(kind === 'sale' ? 'No customer record is available. Create a customer first.' : 'No supplier is available. Create a supplier before recording a purchase.', 'error');
    }
    $('#transactionForm').addEventListener('submit', async e => {
      e.preventDefault();
      const formElement = e.currentTarget;
      const submitButton = formElement.querySelector('button[type="submit"]');
      if (submitButton.disabled) return;
      const partySelect = formElement.querySelector('select[name="partyId"]');
      const partyId = String(partySelect?.value || '').trim();
      const partyRows = kind === 'sale' ? state.lookups.customers : state.lookups.suppliers;
      const partyKey = kind === 'sale' ? 'CustomerID' : 'SupplierID';
      const selectedParty = partyRows.find(row => String(row[partyKey] || '').trim() === partyId);
      if (!partyId || !selectedParty) {
        toast(kind === 'sale' ? 'Choose a valid customer from the customer list before completing the sale.' : 'Choose a valid supplier from the supplier list before completing the purchase.', 'error');
        partySelect?.focus();
        return;
      }
      if (!state.cart.length) { toast('Add at least one product to the cart first.', 'error'); return; }

      // Freeze a copy for this request. The visible cart is preserved if validation or saving fails.
      const form = Object.fromEntries(new FormData(formElement));
      const lines = state.cart.map(x => ({ ...x }));
      const payload = kind === 'sale'
        ? { customerId: partyId, invoiceDiscount: num(form.invoiceDiscount), lines: lines.map(x => ({ productId: x.productId, quantity: x.quantity, price: x.price, discount: x.discount })) }
        : { supplierId: partyId, purchaseDate: form.purchaseDate, lines: lines.map(x => ({ productId: x.productId, quantity: x.quantity, unitCost: x.price })) };

      submitButton.disabled = true;
      const originalText = submitButton.textContent;
      submitButton.textContent = kind === 'sale' ? 'Saving sale…' : 'Saving purchase…';
      try {
        const result = await api(kind === 'sale' ? 'sales.complete' : 'purchases.complete', payload);
        closeModal();
        if (kind === 'sale') await showInvoice(result.saleId);
        else toast(`Purchase ${result.purchaseId} saved.`);
        await navigate(kind === 'sale' ? 'sales' : 'purchases');
      } catch (err) {
        submitButton.disabled = false;
        submitButton.textContent = originalText;
        toast(err.message, 'error');
      }
    });
    renderCart(kind);
  }
  function addCartLine() {
    const id=$('#lineProduct').value; const product=state.lookups.products.find(p=>p.ProductID===id);
    if(!product){toast('Select a product first.','error');return;}
    const qty=num($('#lineQty').value),price=num($('#linePrice').value),discount=num($('#lineDiscount')?.value);
    if (!Number.isFinite(qty) || !Number.isFinite(price) || qty <= 0 || price < 0 || discount < 0) {
      toast('Enter a valid quantity, price and discount.', 'error'); return;
    }
    const existing=state.cart.find(x=>x.productId===id && num(x.price)===price);
    const alreadyInCart = state.cart.filter(x=>x.productId===id).reduce((sum,line)=>sum+num(line.quantity),0);
    if (state.transaction === 'sale' && qty + alreadyInCart > num(product.Stock)) {
      toast(`Only ${fmt(product.Stock)} units are available in total for that item.`, 'error'); return;
    }
    if (state.transaction === 'sale' && discount > qty * price) {
      toast('The line discount cannot exceed this line amount.', 'error'); return;
    }
    // Merge only lines with the same unit price; changing price must not rewrite the old cart quantity.
    if(existing){existing.quantity+=qty;existing.discount+=discount;}
    else state.cart.push({productId:id,name:product.ProductName,quantity:qty,price,discount});
    renderCart(state.transaction);
  }
  function renderCart(kind) {
    const total=state.cart.reduce((a,x)=>a+x.quantity*x.price-x.discount,0);
    $('#cartSubtotal').textContent=money(total);
    $('#cartArea').innerHTML=state.cart.length?`<div class="cart-row cart-head"><span>PRODUCT</span><span>QTY</span><span>PRICE</span><span>LINE TOTAL</span><span></span></div>${state.cart.map((x,i)=>`<div class="cart-row"><span>${esc(x.name)}</span><span>${fmt(x.quantity)}</span><span>${money(x.price)}</span><span>${money(x.quantity*x.price-x.discount)}</span><button class="small-button" type="button" data-action="remove-cart-line" data-index="${i}">×</button></div>`).join('')}`:'<div class="empty-state">Your cart is empty.</div>';
  }
  async function showInvoice(saleId) {
    try {
      const invoice = await api('sales.invoice.get', { saleId });
      const items = invoice.items.map(x=>`<tr><td>${esc(x.productName)}</td><td>${fmt(x.quantity)}</td><td>${money(x.price)}</td><td>${money(x.discount)}</td><td>${money(x.total)}</td></tr>`).join('');
      modal('Invoice', `Invoice ${invoice.invoiceNo} · saved transaction`, `<div class="invoice-sheet" id="invoicePrintable"><div class="invoice-brand"><div><h2>${esc(invoice.shopName)}</h2><p>${esc(invoice.shopAddress)}${invoice.shopPhone?` · ${esc(invoice.shopPhone)}`:''}</p></div><div class="invoice-number"><strong>${esc(invoice.invoiceNo)}</strong><small>${esc(invoice.date)}</small></div></div><div class="invoice-meta"><div><small>BILLED TO</small><strong>${esc(invoice.customer)}</strong><span>${esc(invoice.customerPhone||'')}</span></div><div><small>CASHIER</small><strong>${esc(invoice.cashier)}</strong></div></div><div class="data-table-wrap"><table class="data-table invoice-table"><thead><tr><th>Item</th><th>Qty</th><th>Price</th><th>Discount</th><th>Total</th></tr></thead><tbody>${items}</tbody></table></div><div class="invoice-totals"><div><span>Subtotal</span><strong>${money(invoice.subtotal)}</strong></div><div><span>Discount</span><strong>${money(invoice.discount)}</strong></div><div><span>Tax</span><strong>${money(invoice.tax)}</strong></div><div class="invoice-grand-total"><span>Grand total</span><strong>${money(invoice.grandTotal)}</strong></div></div><p class="invoice-footer">${esc(invoice.footer||'Thank you for shopping with us!')}</p></div><div class="modal-actions"><button class="secondary-button" data-action="close-modal">Close</button><button class="primary-button" data-action="print-invoice">Print invoice</button></div>`,{wide:true});
    } catch (error) { toast(error.message,'error'); }
  }

  async function renderUsers() {
    const users=await loadRows('Users'); state.rows=users;
    const body=users.map(u=>`<tr><td>${esc(u.UserID)}</td><td>${esc(u.Username)}</td><td>${esc(u.FullName)}</td><td>${esc(u.Role)}</td><td>${statusPill(u.Status)}</td><td>${dateText(u.CreatedDate)}</td><td><button class="small-button" data-action="edit-user" data-id="${esc(u.UserID)}">Edit</button></td></tr>`).join('');
    $('#pageContent').innerHTML=`<div class="page-heading"><div><h3>User administration</h3><p>Create accounts and control whether they are administrators, managers or staff.</p></div><button class="primary-button" data-action="add-user">Create user <span>＋</span></button></div><div class="panel"><div class="panel-header"><div><h3>Accounts</h3><p>Password hashes are never displayed in the interface.</p></div></div><div class="data-table-wrap"><table class="data-table"><thead><tr><th>User ID</th><th>Username</th><th>Full name</th><th>Role</th><th>Status</th><th>Created</th><th>Actions</th></tr></thead><tbody>${body}</tbody></table></div></div>`;
  }
  async function openUserForm(id='') {
    const existing=id?state.rows.find(x=>x.UserID===id)||{}:{};
    modal(id?'Edit user':'Create user','New accounts must use a strong password. Existing passwords are not shown.',`<form id="userForm"><input type="hidden" name="UserID" value="${esc(id)}"><div class="form-grid"><label class="form-field"><span>Username *</span><input class="field-input" name="Username" required minlength="3" maxlength="30" value="${esc(existing.Username||'')}" ${id?'disabled':''}></label><label class="form-field"><span>Full name *</span><input class="field-input" name="FullName" required value="${esc(existing.FullName||'')}"></label><label class="form-field"><span>Role</span><select class="field-select" name="Role"><option ${existing.Role==='STAFF'?'selected':''}>STAFF</option><option ${existing.Role==='MANAGER'?'selected':''}>MANAGER</option><option ${existing.Role==='ADMIN'?'selected':''}>ADMIN</option></select></label><label class="form-field"><span>Status</span><select class="field-select" name="Status"><option ${!existing.Status||existing.Status==='Active'?'selected':''}>Active</option><option ${existing.Status==='Disabled'?'selected':''}>Disabled</option></select></label><label class="form-field full-span"><span>${id?'New password (leave blank to keep current)':'Initial password *'}</span><input class="field-input" type="password" name="Password" ${id?'':'required'} minlength="10" maxlength="128" autocomplete="new-password"></label></div><div class="modal-actions"><button type="button" class="secondary-button" data-action="close-modal">Cancel</button><button class="primary-button">Save account</button></div></form>`);
    $('#userForm').addEventListener('submit',async e=>{e.preventDefault();const row=Object.fromEntries(new FormData(e.currentTarget));if(id)row.Username=existing.Username;try{await api('users.save',{row});closeModal();toast('User account saved.');await renderUsers();}catch(err){toast(err.message,'error')}});
  }

  const reportOptions=[['SALES_DAY','Sales · Daily'],['SALES_WEEK','Sales · Weekly'],['SALES_MONTH','Sales · Monthly'],['SALES_YEAR','Sales · Yearly'],['SALES_PRODUCT','Sales · By product'],['SALES_CUSTOMER','Sales · By customer'],['PUR_DAY','Purchases · Daily'],['PUR_MONTH','Purchases · Monthly'],['PUR_SUPPLIER','Purchases · By supplier'],['INV_CURRENT','Inventory · Current inventory'],['INV_LOW','Inventory · Low stock'],['INV_OUT','Inventory · Out of stock'],['INV_MOVES','Inventory · Stock movement'],['FIN_PL','Financial · Profit and loss']];
  function renderReportsHome() {
    $('#pageContent').innerHTML=`<div class="page-heading"><div><h3>Reports & charts</h3><p>Run the reporting set included in your IMS workbook design.</p></div></div><div class="panel"><div class="report-filters"><label>Report<select id="reportKey">${reportOptions.map(([k,v])=>`<option value="${k}">${v}</option>`).join('')}</select></label><label>From<input id="reportFrom" type="date" value="${localDate().slice(0,7) + '-01'}"></label><label>To<input id="reportTo" type="date" value="${localDate()}"></label><button class="primary-button" data-action="run-report">Generate report</button></div><div id="reportResult" class="empty-state"><strong>Select a report</strong>Choose a report type and date range, then generate it.</div></div>`;
  }
  async function runReport() {
    try { const result=await api('report.run',{key:$('#reportKey').value,from:$('#reportFrom').value,to:$('#reportTo').value});state.report=result;drawReport(result); }
    catch(e){toast(e.message,'error')}
  }
  function drawReport(result) {
    const rows=result.rows||[]; if(!rows.length){$('#reportResult').innerHTML='<div class="empty-state">No records matched this report and date range.</div>';return;}
    const columns=Object.keys(rows[0]);
    const body=rows.map(r=>`<tr>${columns.map(c=>`<td>${typeof r[c]==='number'&&/Amount|Revenue|Total|Cost|Value|Profit|Discount|Tax/i.test(c)?money(r[c]):r[c] instanceof Date?dateText(r[c]):esc(r[c])}</td>`).join('')}</tr>`).join('');
    $('#reportResult').innerHTML=`<div class="panel-header"><div><h3>${esc(result.title)}</h3><p>${esc(result.from)} — ${esc(result.to)} · ${result.count} rows</p></div><button class="small-button" data-action="print-report">Print</button></div><div class="data-table-wrap"><table class="data-table"><thead><tr>${columns.map(c=>`<th>${esc(c)}</th>`).join('')}</tr></thead><tbody>${body}</tbody></table></div>`;
  }

  async function renderSettings() {
    const [d, backupData]=await Promise.all([api('dashboard.get'),api('backup.list')]); state.dashboard=d;
    const s=d.settings||{};
    const backupRows=backupData.backups.map(b=>`<tr><td>${esc(b.name)}</td><td>${esc(b.modified)}</td><td>${esc(b.sizeLabel)}</td><td><button class="small-button danger-button" data-action="delete-backup" data-name="${esc(b.name)}">Delete</button></td></tr>`).join('');
    $('#pageContent').innerHTML=`<div class="page-heading"><div><h3>Settings & backup</h3><p>Store identity, tax configuration and local backup controls.</p></div></div><div class="settings-grid"><section class="panel"><div class="panel-header"><div><h3>Store settings</h3><p>These values appear in totals and invoices.</p></div></div><form id="settingsForm"><div class="form-grid"><label class="form-field full-span"><span>Shop name</span><input class="field-input" name="ShopName" value="${esc(s.ShopName)}"></label><label class="form-field full-span"><span>Address</span><textarea class="field-textarea" name="ShopAddress">${esc(s.ShopAddress)}</textarea></label><label class="form-field"><span>Phone</span><input class="field-input" name="ShopPhone" value="${esc(s.ShopPhone)}"></label><label class="form-field"><span>Currency symbol</span><input class="field-input" name="CurrencySymbol" value="${esc(s.CurrencySymbol)}"></label><label class="form-field"><span>Enable tax</span><select class="field-select" name="TaxEnabled"><option ${s.TaxEnabled==='No'?'selected':''}>No</option><option ${s.TaxEnabled==='Yes'?'selected':''}>Yes</option></select></label><label class="form-field"><span>Tax rate (%)</span><input class="field-input" name="TaxRate" type="number" min="0" max="100" step="0.01" value="${esc(s.TaxRate)}"></label><label class="form-field"><span>Auto backup</span><select class="field-select" name="AutoBackup"><option ${s.AutoBackup==='Yes'?'selected':''}>Yes</option><option ${s.AutoBackup==='No'?'selected':''}>No</option></select></label><label class="form-field full-span"><span>Invoice footer</span><input class="field-input" name="InvoiceFooter" value="${esc(s.InvoiceFooter)}"></label></div><div class="modal-actions"><button class="primary-button">Save settings</button></div></form></section><section class="panel"><div class="panel-header"><div><h3>Backups</h3><p>Make a timestamped backup of the connected data source.</p></div></div><p class="muted-cell" style="font-size:12px;line-height:1.7">Backups are placed in your Documents folder under <strong>IMS Backups</strong>. For Excel mode, a copy of the workbook is saved. For SQLite mode, a database copy is saved.</p><button class="primary-button" data-action="create-backup">Create backup now <span>↗</span></button><p class="muted-cell" style="font-size:11px">Backup folder: ${esc(backupData.folder)}</p><div class="data-table-wrap backup-table"><table class="data-table"><thead><tr><th>Backup file</th><th>Modified</th><th>Size</th><th></th></tr></thead><tbody>${backupRows||'<tr><td colspan="4">No backup files yet.</td></tr>'}</tbody></table></div><div style="height:20px"></div><div class="panel-header"><div><h3>Security</h3><p>Change your own sign-in password.</p></div></div><button class="secondary-button" data-action="password">Change password</button><div style="height:20px"></div><div class="panel-header"><div><h3>System health</h3><p>Check IDs, stock values and transaction references.</p></div></div><button class="secondary-button" data-action="health-check">Run health check</button></section></div>`;
    $('#settingsForm').addEventListener('submit',async e=>{e.preventDefault();const values=Object.fromEntries(new FormData(e.currentTarget));try{await api('settings.save',{values});toast('Settings saved.');await renderSettings();}catch(err){toast(err.message,'error')}});
  }
  function renderDataBridgeHome() {
    $('#pageContent').innerHTML = `<div class="page-heading"><div><h3>IMS DataBridge</h3><p>Import, inspect, clean, combine and analyze business data without modifying the live IMS store.</p></div></div>
      <div class="stats-grid">
        <div class="stat-card cyan"><span class="stat-icon">⇄</span><div class="stat-label">DATA PREPARATION</div><div class="stat-value">Import & combine</div><div class="stat-note">CSV, Excel, JSON, Parquet and SQL source datasets</div></div>
        <div class="stat-card blue"><span class="stat-icon">⌕</span><div class="stat-label">IMS INTEGRATION</div><div class="stat-value">Schema-aware</div><div class="stat-note">Inspect actual tables, map fields and validate copy imports</div></div>
        <div class="stat-card green"><span class="stat-icon">✦</span><div class="stat-label">LOCAL AI ANALYST</div><div class="stat-value">Ask your data</div><div class="stat-note">Read-only SQL analysis through a local Ollama model</div></div>
      </div>
      <section class="panel"><div class="panel-header"><div><h3>Analyze the connected IMS data</h3><p>A sanitized, read-only snapshot of products, categories, customers (without contact details), suppliers (without contact details), sales, purchases, stock movements and expenses is sent to the local DataBridge workspace. User accounts, password hashes, settings and audit log are excluded.</p></div></div>
      <div class="modal-actions"><button class="primary-button" data-action="open-databridge">Open DataBridge <span>↗</span></button></div>
      <p class="muted-cell" style="font-size:12px;line-height:1.7">DataBridge runs locally on this PC in a temporary, ticket-protected session. Imports and exports produce staged copies; they do not automatically edit the live workbook or database. The AI Analyst requires Ollama and a model to be installed locally.</p></section>`;
  }

  async function renderAudit() {
    const rows = await loadRows('AuditLog');
    state.rows = rows;
    const draw = (filteredRows) => {
      const body = filteredRows.slice(0, 500).map(x => `<tr><td>${dateText(x.LogDate)}</td><td>${esc(x.LogTime)}</td><td>${esc(x.Username)}</td><td>${esc(x.Action)}</td><td>${esc(x.RecordID)}</td><td>${esc(x.Description)}</td></tr>`).join('');
      $('#auditRows').innerHTML = body || '<tr><td colspan="6">No matching audit records.</td></tr>';
      $('#auditCount').textContent = `${filteredRows.length} records`;
    };
    $('#pageContent').innerHTML = `<div class="page-heading"><div><h3>Audit log</h3><p>Recent system activity recorded by the modern client and transaction services.</p></div><div class="page-actions"><input class="search-input" id="auditSearch" type="search" placeholder="Search activity…" aria-label="Search audit log"><button class="secondary-button" data-action="refresh">Refresh</button><button class="secondary-button" data-action="export-table" data-table="AuditLog">Export CSV</button></div></div><div class="panel"><div class="table-tools"><span id="auditCount" class="table-count"></span><span class="muted-cell">Newest first · showing up to 500 rows</span></div><div class="data-table-wrap"><table class="data-table"><thead><tr><th>Date</th><th>Time</th><th>User</th><th>Action</th><th>Record</th><th>Description</th></tr></thead><tbody id="auditRows"></tbody></table></div></div>`;
    draw(rows);
    $('#auditSearch').addEventListener('input', e => {
      const query = e.currentTarget.value.trim().toLowerCase();
      draw(query ? rows.filter(row => [row.LogDate, row.LogTime, row.Username, row.Action, row.RecordID, row.Description]
        .some(value => String(value ?? '').toLowerCase().includes(query))) : rows);
    });
  }

  function openPasswordForm() {
    modal('Change password','Use a strong passphrase that you do not use for another account.',`<form id="passwordForm"><label class="form-field"><span>Current password</span><input class="field-input" type="password" name="currentPassword" required autocomplete="current-password"></label><label class="form-field"><span>New password</span><input class="field-input" type="password" name="newPassword" required minlength="10" maxlength="128" autocomplete="new-password"></label><div class="modal-actions"><button type="button" class="secondary-button" data-action="close-modal">Cancel</button><button class="primary-button">Update password</button></div></form>`);
    $('#passwordForm').addEventListener('submit',async e=>{e.preventDefault();try{await api('password.change',Object.fromEntries(new FormData(e.currentTarget)));closeModal();toast('Password changed.');}catch(err){toast(err.message,'error')}});
  }

  async function exportTable(table) {
    try {
      const result=await api('export.csv',{table});
      const blob=new Blob([result.content],{type:'text/csv;charset=utf-8'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=result.fileName;a.click();URL.revokeObjectURL(url);toast('CSV export prepared.');
    } catch(e){toast(e.message,'error')}
  }

  document.addEventListener('click', async event => {
    const pageBtn=event.target.closest('[data-page]');
    if(pageBtn){await navigate(pageBtn.dataset.page);return;}
    const btn=event.target.closest('[data-action]'); if(!btn)return;
    const action=btn.dataset.action;
    switch(action){
      case 'connect-excel': await connect('connection.chooseExcel');break;
      case 'connect-sqlite': await connect('connection.chooseSqlite');break;
      case 'change-source': state.status=null;renderConnectionState();break;
      case 'logout': await logout();break;
      case 'refresh': await navigate(state.page);break;
      case 'dashboard-period': state.dashboardPeriod=btn.dataset.period||'12M'; await renderDashboard(); break;
      case 'open-invoice': await showInvoice(btn.dataset.id); break;
      case 'close-modal': closeModal();break;
      case 'add-record': await openRecordForm(btn.dataset.table);break;
      case 'edit-record': await openRecordForm(btn.dataset.table,btn.dataset.id);break;
      case 'delete-record': await deleteRecord(btn.dataset.table,btn.dataset.id);break;
      case 'adjust-stock': await openAdjustForm(btn.dataset.id);break;
      case 'new-sale': await startTransaction('sale');break;
      case 'new-purchase': await startTransaction('purchase');break;
      case 'add-cart-line': addCartLine();break;
      case 'remove-cart-line': state.cart.splice(num(btn.dataset.index),1);renderCart(state.transaction);break;
      case 'add-user': await openUserForm();break;
      case 'edit-user': await openUserForm(btn.dataset.id);break;
      case 'run-report': await runReport();break;
      case 'open-databridge':
        btn.disabled = true; btn.textContent = 'Starting DataBridge…';
        try { await api('databridge.open'); }
        catch (err) { toast(err.message, 'error'); btn.disabled = false; btn.textContent = 'Open DataBridge ↗'; }
        break;
      case 'password': openPasswordForm();break;
      case 'create-backup': try{const x=await api('backup.create');toast(`Backup created: ${x.path}`);await renderSettings();}catch(e){toast(e.message,'error');}break;
      case 'delete-backup': if(confirm(`Delete backup ${btn.dataset.name}? This cannot be undone.`)){try{await api('backup.delete',{name:btn.dataset.name});toast('Backup deleted.');await renderSettings();}catch(e){toast(e.message,'error');}}break;
      case 'health-check': try{const x=await api('health.run');toast(x.healthy?'Health check passed.':`${x.issueCount} issue(s): ${x.issues.join(' ')}`,x.healthy?'success':'error');}catch(e){toast(e.message,'error');}break;
      case 'export-table': await exportTable(btn.dataset.table);break;
      case 'print-invoice': document.body.classList.add('printing-invoice'); window.addEventListener('afterprint',()=>document.body.classList.remove('printing-invoice'),{once:true}); window.print();break;
      case 'print-report': window.print();break;
    }
  });
  $('#loginForm').addEventListener('submit',e=>{e.preventDefault();login(e.currentTarget)});
  $('#setupForm').addEventListener('submit',e=>{e.preventDefault();setup(e.currentTarget)});
  $('#modalLayer').addEventListener('click',e=>{if(e.target===$('#modalLayer'))closeModal()});
  boot();
})();
