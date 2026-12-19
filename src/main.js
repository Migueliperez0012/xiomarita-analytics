import './styles.css';
import * as echarts from 'echarts';
import * as XLSX from 'xlsx-js-style';
import { jsPDF } from 'jspdf';

const STORAGE_KEY = 'xiomarita_ultra_v1';
const $ = (s, root = document) => root.querySelector(s);
const $$ = (s, root = document) => [...root.querySelectorAll(s)];
const escapeHtml = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid = () => `${Date.now()}${Math.random().toString(36).slice(2, 7)}`;
const money = n => new Intl.NumberFormat('es-PE', { style: 'currency', currency: 'PEN' }).format(Number(n) || 0);
const shortDate = s => new Date(s).toLocaleDateString('es-PE', { day: '2-digit', month: 'short' });
const longDate = s => new Date(s).toLocaleString('es-PE', { dateStyle: 'medium', timeStyle: 'short' });

const daysAgo = n => {
  const d = new Date();
  d.setDate(d.getDate() - n);
  return d.toISOString();
};

function seed() {
  const products = [
    { id: 'p1', name: 'Alimento para perro adulto', category: 'Perros y gatos', price: 8.5, cost: 6.2, stock: 53, min: 12, unit: 'kg', image: '/products/dog-food.svg' },
    { id: 'p2', name: 'Alimento para gato', category: 'Perros y gatos', price: 10, cost: 7.1, stock: 32, min: 10, unit: 'kg', image: '/products/cat-food.svg' },
    { id: 'p3', name: 'Alimento para pollo crecimiento', category: 'Animales de granja', price: 3.8, cost: 2.6, stock: 72, min: 20, unit: 'kg', image: '/products/chicken-feed.svg' },
    { id: 'p4', name: 'Alimento para chancho', category: 'Animales de granja', price: 3.5, cost: 2.4, stock: 16, min: 20, unit: 'kg', image: '/products/pig-feed.svg' },
    { id: 'p5', name: 'Alimento para conejo', category: 'Animales de granja', price: 6.4, cost: 4.6, stock: 24, min: 9, unit: 'kg', image: '/products/rabbit-feed.svg' },
    { id: 'p6', name: 'Huevo por unidad', category: 'Consumo humano', price: 0.65, cost: 0.45, stock: 180, min: 40, unit: 'unid.', image: '/products/eggs.svg' },
    { id: 'p7', name: 'Pollo por kilogramo', category: 'Consumo humano', price: 10.5, cost: 8.1, stock: 8, min: 12, unit: 'kg', image: '/products/chicken-meat.svg' },
    { id: 'p8', name: 'Comedero plástico', category: 'Complementos', price: 12, cost: 7.5, stock: 13, min: 5, unit: 'unid.', image: '/products/feeder.svg' }
  ];

  const clients = [
    { id: 'c1', name: 'María Rodríguez', phone: '987654321', note: 'Cliente frecuente' },
    { id: 'c2', name: 'José Ramírez', phone: '987654322', note: 'Compra alimento de granja' },
    { id: 'c3', name: 'Ana Castillo', phone: '987654323', note: 'Compra semanal' },
    { id: 'c4', name: 'Luis Pérez', phone: '987654324', note: 'Fiado ocasional' }
  ];

  const makeItems = (...arr) => arr.map(([id, qty]) => {
    const p = products.find(x => x.id === id);
    return { productId: id, qty, price: p.price, subtotal: +(p.price * qty).toFixed(2) };
  });

  const sales = [
    { id: uid(), date: daysAgo(9), mode: 'contado', clientId: null, items: makeItems(['p1', 3], ['p6', 12]), total: 33.3 },
    { id: uid(), date: daysAgo(8), mode: 'credito', clientId: 'c1', items: makeItems(['p3', 12], ['p4', 4]), total: 59.6 },
    { id: uid(), date: daysAgo(7), mode: 'contado', clientId: null, items: makeItems(['p7', 2], ['p6', 24]), total: 36.6 },
    { id: uid(), date: daysAgo(6), mode: 'credito', clientId: 'c2', items: makeItems(['p1', 8], ['p8', 1]), total: 80 },
    { id: uid(), date: daysAgo(5), mode: 'contado', clientId: null, items: makeItems(['p2', 3], ['p5', 2]), total: 42.8 },
    { id: uid(), date: daysAgo(4), mode: 'contado', clientId: null, items: makeItems(['p3', 10], ['p6', 30]), total: 57.5 },
    { id: uid(), date: daysAgo(3), mode: 'credito', clientId: 'c3', items: makeItems(['p1', 6], ['p2', 2]), total: 71 },
    { id: uid(), date: daysAgo(2), mode: 'contado', clientId: null, items: makeItems(['p8', 2], ['p6', 12]), total: 31.8 },
    { id: uid(), date: daysAgo(1), mode: 'contado', clientId: null, items: makeItems(['p3', 15], ['p4', 5]), total: 74.5 },
    { id: uid(), date: new Date().toISOString(), mode: 'credito', clientId: 'c4', items: makeItems(['p7', 1], ['p6', 18]), total: 22.2 }
  ];

  const payments = [
    { id: uid(), date: daysAgo(2), clientId: 'c1', amount: 20, method: 'efectivo' },
    { id: uid(), date: daysAgo(1), clientId: 'c2', amount: 30, method: 'yape' }
  ];

  return {
    products,
    clients,
    sales,
    payments,
    suppliers: [],
    purchases: [],
    stockMovements: [],
    expenses: [],
    cashClosings: [],
    returns: [],
    voids: [],
    settings: {
      business: 'Tienda Xiomarita',
      address: 'Av. Pumacahua 1338, Trujillo',
      theme: 'dark'
    }
  };
}


const PAYMENT_METHODS = ['efectivo','yape','plin','transferencia'];

let db = load();
let remoteAuthenticated = false;
let remoteSaveTimer = null;
let currentOwner = '';
let state = {
  page: 'dashboard',
  filter: '',
  category: 'all',
  saleMode: 'contado',
  paymentMethod: 'efectivo',
  historySearch: '',
  historyMode: 'all',
  historyPeriod: 'all',
  selectedClient: '',
  cart: [],
  charts: [],
  toastTimer: null,
  detail: null,
  saleSuccess: null,
  saleFxTimer: null,
  flyFxTimer: null,
  pendingPaymentClient: null
};

function load() {
  try {
    const stored = JSON.parse(localStorage.getItem(STORAGE_KEY));
    if (!stored) return seed();
    // Migración no destructiva: conserva ventas, clientes, productos y fotografías ya guardadas.
    stored.products ||= [];
    stored.clients ||= [];
    stored.sales ||= [];
    stored.payments ||= [];
    stored.suppliers ||= [];
    stored.purchases ||= [];
    stored.stockMovements ||= [];
    stored.expenses ||= [];
    stored.cashClosings ||= [];
    stored.returns ||= [];
    stored.voids ||= [];
    // Normaliza estructuras heredadas para evitar que un registro antiguo bloquee módulos.
    for (const key of ['products','clients','sales','payments','suppliers','purchases','stockMovements','expenses','cashClosings','returns','voids']) {
      if (!Array.isArray(stored[key])) stored[key] = [];
    }
    stored.expenses = stored.expenses.map(x => ({ ...x, method: ['efectivo','yape','plin','transferencia'].includes(x.method) ? x.method : 'efectivo' }));
    stored.payments = stored.payments.map(x => ({ ...x, method: ['efectivo','yape','plin','transferencia'].includes(x.method) ? x.method : 'efectivo' }));
    stored.settings = { business: 'Tienda Xiomarita', address: 'Trujillo, Perú', theme: 'dark', ...(stored.settings || {}) };
    return stored;
  } catch {
    return seed();
  }
}

function save() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
  if (remoteAuthenticated) {
    clearTimeout(remoteSaveTimer);
    remoteSaveTimer = setTimeout(async () => {
      try {
        const response = await fetch('/api/data', { method:'PUT', headers:{'Content-Type':'application/json'}, credentials:'same-origin', body:JSON.stringify({data:db}) });
        if (!response.ok) throw new Error('No se pudo sincronizar la base central.');
        document.documentElement.dataset.sync = 'ok';
      } catch (error) {
        console.error('Error de sincronización:', error);
        document.documentElement.dataset.sync = 'error';
        notify('Guardado local. No se pudo sincronizar con la base central.');
      }
    }, 250);
  }
}

function clientName(id) {
  return db.clients.find(c => c.id === id)?.name || 'Sin cliente';
}

function getProduct(id) {
  return db.products.find(p => p.id === id);
}

function debtFor(clientId) {
  const sales = db.sales.filter(s => s.mode === 'credito' && s.clientId === clientId && s.status !== 'anulada').reduce((a,s)=>a+Number(s.total||0),0);
  const pay = db.payments.filter(p => p.clientId === clientId).reduce((a,p)=>a+Number(p.amount||0),0);
  const creditReturns = (db.returns||[]).filter(r=>r.clientId===clientId && db.sales.find(s=>s.id===r.saleId)?.mode==='credito').reduce((a,r)=>a+Number(r.amount||0),0);
  return +Math.max(0,sales-pay-creditReturns).toFixed(2);
}

// Historial comercial: una compra al contado es una venta pagada, NO una deuda.
function salesForClient(clientId) {
  return db.sales.filter(s => s.clientId === clientId);
}
function clientSummary(clientId) {
  const sales = salesForClient(clientId).filter(s=>s.status!=='anulada');
  const cash = sales.filter(s => s.mode === 'contado').reduce((n, s) => n + Number(s.total || 0), 0);
  const credit = sales.filter(s => s.mode === 'credito').reduce((n, s) => n + Number(s.total || 0), 0);
  const payments = db.payments.filter(p => p.clientId === clientId).reduce((n, p) => n + Number(p.amount || 0), 0);
  const creditReturns=(db.returns||[]).filter(r=>r.clientId===clientId&&db.sales.find(s=>s.id===r.saleId)?.mode==='credito').reduce((n,r)=>n+Number(r.amount||0),0);
  return { count: sales.length, cash, credit, payments, purchases: cash + credit, debt: Math.max(0, credit - payments-creditReturns) };
}

function totalDebt() {
  return db.clients.reduce((a, c) => a + Math.max(0, debtFor(c.id)), 0);
}

function lowStock() {
  return db.products.filter(p => p.stock <= p.min);
}

function todaysSales() {
  const today = new Date().toDateString();
  return db.sales.filter(s => s.status !== 'anulada' && new Date(s.date).toDateString() === today);
}

function todayRevenue() {
  return todaysSales().reduce((a, s) => a + s.total, 0);
}

function totalInventoryValue() {
  return db.products.reduce((a, p) => a + (p.stock * p.cost), 0);
}

function totalMonthlyRevenue() {
  const now = new Date();
  return db.sales.filter(s => s.status !== 'anulada' && (() => {
    const d = new Date(s.date);
    return d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear();
  })()).reduce((a, s) => a + s.total, 0);
}

function sameDay(a, b = new Date()) { return new Date(a).toDateString() === new Date(b).toDateString(); }
function monthSales() { const n=new Date(); return db.sales.filter(s=>s.status!=='anulada' && (()=>{const d=new Date(s.date);return d.getMonth()===n.getMonth()&&d.getFullYear()===n.getFullYear();})()); }
function monthExpenses() { const n = new Date(); return db.expenses.filter(x => { const d = new Date(x.date); return d.getMonth()===n.getMonth() && d.getFullYear()===n.getFullYear(); }); }
function saleCost(sale) { return (sale.items || []).reduce((sum, it) => sum + Number(it.qty || 0) * Number(it.cost ?? getProduct(it.productId)?.cost ?? 0), 0); }
function currentProfitSummary() {
  const sales = monthSales();
  const revenue = sales.reduce((n,s)=>n+Number(s.total||0),0);
  const cogs = sales.reduce((n,s)=>n+saleCost(s),0);
  const expenses = monthExpenses().reduce((n,x)=>n+Number(x.amount||0),0);
  const gross = revenue-cogs;
  return { revenue, cogs, gross, expenses, net: gross-expenses, margin: revenue>0 ? gross/revenue*100 : 0 };
}
function todayPayments() { return db.payments.filter(p => sameDay(p.date)); }
function todayExpenses() { return db.expenses.filter(x => sameDay(x.date)); }
function cashTotalsToday() {
  const sales=db.sales.filter(s=>sameDay(s.date)&&s&&Number.isFinite(Number(s.total)));
  const payments=todayPayments().filter(p=>p&&Number.isFinite(Number(p.amount)));
  const expenses=todayExpenses().filter(x=>x&&Number.isFinite(Number(x.amount)));
  const refunds=(db.returns||[]).filter(r=>sameDay(r.date)&&r.method!=='ajuste_credito');
  const voids=(db.voids||[]).filter(v=>sameDay(v.date));
  const byMethod=Object.fromEntries(PAYMENT_METHODS.map(m=>[m,{sales:0,payments:0,expenses:0,refunds:0,net:0}]));
  sales.filter(s=>s.mode==='contado').forEach(s=>{const m=s.paymentMethod||'efectivo';if(byMethod[m])byMethod[m].sales+=Number(s.total||0);});
  payments.forEach(p=>{const m=p.method||'efectivo';if(byMethod[m])byMethod[m].payments+=Number(p.amount||0);});
  expenses.forEach(x=>{const m=x.method||'efectivo';if(byMethod[m])byMethod[m].expenses+=Number(x.amount||0);});
  refunds.forEach(r=>{const m=r.method||'efectivo';if(byMethod[m])byMethod[m].refunds+=Number(r.amount||0);});
  voids.forEach(v=>{const m=v.method||'efectivo';if(byMethod[m])byMethod[m].refunds+=Number(v.amount||0);});
  Object.values(byMethod).forEach(x=>x.net=+(x.sales+x.payments-x.expenses-x.refunds).toFixed(2));
  const cashSales=byMethod.efectivo.sales,digitalSales=byMethod.yape.sales+byMethod.plin.sales+byMethod.transferencia.sales;
  const creditSales=sales.filter(s=>s.mode==='credito'&&s.status!=='anulada').reduce((n,s)=>n+Number(s.total||0),0);
  const cashPayments=byMethod.efectivo.payments,digitalPayments=byMethod.yape.payments+byMethod.plin.payments+byMethod.transferencia.payments;
  const cashExpenses=byMethod.efectivo.expenses,cashRefunds=byMethod.efectivo.refunds;
  const allExpenses=expenses.reduce((n,x)=>n+Number(x.amount||0),0),allRefunds=refunds.reduce((n,x)=>n+Number(x.amount||0),0)+voids.filter(v=>v.method!=='ajuste_credito').reduce((n,x)=>n+Number(x.amount||0),0);
  const operatingNet=Object.values(byMethod).reduce((n,x)=>n+x.net,0);
  const totalInflow=sales.filter(s=>s.mode==='contado').reduce((n,s)=>n+Number(s.total||0),0)+payments.reduce((n,p)=>n+Number(p.amount||0),0);
  const closure=db.cashClosings.find(x=>x.day===new Date().toDateString()),opening=Number(closure?.openingCash||0);
  const expected=opening+cashSales+cashPayments-cashExpenses-cashRefunds;
  return {cashSales,digitalSales,creditSales,cashPayments,digitalPayments,cashExpenses,cashRefunds,allExpenses,allRefunds,opening,expected,closure,byMethod,operatingNet,totalInflow};
}

function recordStockMovement(productId, type, qty, note, reference='manual') {
  const p=getProduct(productId); if(!p) return;
  db.stockMovements.push({id:uid(),date:new Date().toISOString(),productId,type,qty:Number(qty),stockAfter:Number(p.stock),note:note||'',reference});
}

function formatQty(qty) {
  return Number.isInteger(qty) ? String(qty) : qty.toFixed(1);
}

function kpi(type, label, value, hint, accent, icon, isCurrency = true) {
  return `<button type="button" class="kpi reveal hover-lift" data-kpi="${type}" aria-label="Ver detalle de ${label}">
    <span class="kpi__top"><span>${label}</span><span class="chip ${accent}" aria-hidden="true">${icon}</span></span>
    <span class="kpi__value countup" data-money="${isCurrency}" data-target="${Number(value).toFixed(2)}">${isCurrency ? money(value) : Math.round(value)}</span>
    <span class="kpi__bottom"><small>${hint}</small><span class="kpi__detail">Ver detalle ↗</span></span>
    <span class="kpi__glow ${accent}" aria-hidden="true"></span>
  </button>`;
}

function detailRows(rows, emptyMessage) {
  return rows.length ? `<div class="detail-list">${rows.map(r => `<div class="detail-row"><div><strong>${escapeHtml(r.title)}</strong><small>${escapeHtml(r.subtitle || '')}</small></div><b>${escapeHtml(r.amount)}</b></div>`).join('')}</div>` : `<div class="empty-state">${emptyMessage}</div>`;
}

function detailContent(type) {
  if (type.startsWith('cliente:')) {
    const id = type.slice(8);
    const client = db.clients.find(c => c.id === id);
    if (!client) return { title: 'Cliente no encontrado', subtitle: '', total: '', rows: [], empty: 'No hay datos.', go: 'clientes', action: 'Volver a clientes' };
    const summary = clientSummary(id);
    const transactions = [
      ...salesForClient(id).map(s => ({
        date: s.date, title: s.mode === 'contado' ? 'Venta al contado · pagada' : 'Venta al fiado',
        subtitle: `${longDate(s.date)} · ${(s.items || []).length} producto(s)`, amount: money(s.total)
      })),
      ...db.payments.filter(p => p.clientId === id).map(p => ({
        date: p.date, title: 'Abono de deuda', subtitle: longDate(p.date), amount: `− ${money(p.amount)}`
      }))
    ].sort((a,b) => new Date(b.date) - new Date(a.date));
    return {
      title: client.name,
      subtitle: `Total comprado: ${money(summary.purchases)} · Contado: ${money(summary.cash)} · Fiado: ${money(summary.credit)} · Abonos: ${money(summary.payments)} · Saldo pendiente: ${money(summary.debt)}`,
      total: `${summary.count} compra(s) registrada(s)`, rows: transactions,
      empty: 'Este cliente todavía no tiene compras registradas.', go: 'clientes', action: 'Volver a clientes'
    };
  }
  if (type === 'ventas') {
    const items = [...todaysSales()].reverse();
    return { title: 'Ventas de hoy', subtitle: 'Detalle de operaciones registradas durante el día actual', total: money(todayRevenue()), rows: items.map(s => ({title: s.mode === 'credito' ? `Fiado · ${clientName(s.clientId)}` : `Contado · ${s.clientId ? clientName(s.clientId) : 'Cliente general'}`, subtitle: `${longDate(s.date)} · ${s.items.length} producto(s)`, amount: money(s.total)})), empty: 'Todavía no se han registrado ventas hoy.', go: 'ventas', action: 'Registrar una venta' };
  }
  if (type === 'inventario') {
    return { title: 'Valor del inventario', subtitle: 'Valor calculado según existencias × costo unitario; no es el precio de venta', total: money(totalInventoryValue()), rows: [...db.products].sort((a,b)=>b.stock*b.cost-a.stock*a.cost).map(p => ({title:p.name, subtitle:`${formatQty(p.stock)} ${p.unit} × ${money(p.cost)} de costo`,amount:money(p.stock*p.cost)})), empty:'No hay productos registrados.', go:'inventario', action:'Ir al inventario' };
  }
  if (type === 'creditos') {
    return { title: 'Cuentas por cobrar', subtitle: 'Saldos pendientes de los clientes; se descuentan los abonos recibidos', total: money(totalDebt()), rows: db.clients.filter(c=>debtFor(c.id)>0).sort((a,b)=>debtFor(b.id)-debtFor(a.id)).map(c => ({title:c.name,subtitle:c.phone ? `Teléfono: ${c.phone}` : 'Cliente registrado',amount:money(debtFor(c.id))})), empty:'No existen deudas pendientes.', go:'creditos', action:'Gestionar fiados' };
  }
  return {title:'Alertas de stock',subtitle:'Productos con existencias iguales o menores al mínimo configurado',total:`${lowStock().length} producto(s)`, rows: lowStock().map(p=>({title:p.name,subtitle:`Mínimo: ${formatQty(p.min)} ${p.unit}`,amount:`${formatQty(p.stock)} ${p.unit}`})), empty:'Todos los productos tienen existencias por encima de su mínimo.', go:'inventario', action:'Revisar inventario' };
}

function detailModal() {
  if (!state.detail) return '';
  const d = detailContent(state.detail);
  return `<div class="modal-backdrop" data-close-detail-backdrop>
    <section role="dialog" aria-modal="true" aria-labelledby="detail-title" class="detail-modal glass">
      <div class="detail-head"><div><p class="eyebrow accent">INFORMACIÓN DETALLADA</p><h2 id="detail-title">${d.title}</h2><p>${d.subtitle}</p></div><button type="button" class="modal-close" aria-label="Cerrar detalles" data-close-detail>✕</button></div>
      <div class="detail-total">${d.total}</div>
      ${detailRows(d.rows,d.empty)}
      <div class="detail-footer"><button type="button" class="ghost-btn" data-close-detail>Cerrar</button><button type="button" class="primary-btn" data-detail-go="${d.go}">${d.action} ↗</button></div>
    </section>
  </div>`;
}

function chartCard(id, title, subtitle, big = false) {
  return `<section class="panel reveal ${big ? 'panel--big' : ''}"><div class="panel__head"><div><h3>${title}</h3><p>${subtitle}</p></div></div><div id="${id}" class="chart"></div></section>`;
}

function saleSuccessOverlay() {
  if (!state.saleSuccess) return '';
  const s = state.saleSuccess;
  return `<div class="success-backdrop" data-close-sale-success>
    <section class="success-modal glass" role="dialog" aria-modal="true" aria-labelledby="sale-success-title">
      <div class="success-confetti" aria-hidden="true">
        <span></span><span></span><span></span><span></span><span></span><span></span>
      </div>
      <div class="success-badge">✓</div>
      <p class="eyebrow accent">VENTA REGISTRADA</p>
      <h2 id="sale-success-title">¡Operación completada con éxito!</h2>
      <p class="success-lead">${s.mode === 'credito' ? 'Fiado guardado correctamente' : 'Venta al contado guardada correctamente'}</p>
      <div class="success-metrics">
        <div><small>Total registrado</small><strong>${money(s.total)}</strong></div>
        <div><small>Cliente</small><strong>${escapeHtml(s.client)}</strong></div>
      </div>
      <div class="success-actions"><button type="button" class="ghost-btn" data-print-sale="${escapeHtml(s.id)}">🖨 Imprimir ticket</button><button type="button" class="primary-btn" data-close-sale-success>Seguir vendiendo</button></div>
    </section>
  </div>`;
}

function renderShell() {
  const pages = [
    ['dashboard', 'Panel general', '◈'],
    ['ventas', 'Punto de venta', '🛒'],
    ['historial', 'Historial de ventas', '🧾'],
    ['inventario', 'Inventario', '📦'],
    ['clientes', 'Clientes', '👥'],
    ['creditos', 'Fiados', '💳'],
    ['caja', 'Cierre de caja', '💰'],
    ['compras', 'Compras y proveedores', '🚚'],
    ['movimientos', 'Movimientos de stock', '🔄'],
    ['rentabilidad', 'Rentabilidad', '📈'],
    ['devoluciones', 'Devoluciones', '↩️'],
    ['intelligence', 'Xiomarita Intelligence', '✦'],
    ['reportes', 'Reportes', '📊'],
    ['ajustes', 'Ajustes', '⚙️']
  ];
  return `
  <div class="shell">
    <aside class="sidebar glass">
      <div class="brand">
        <div class="brand__badge">XM</div>
        <div><strong>Xiomarita</strong><small>ANALYTICS PRO</small></div>
      </div>
      <nav class="menu">
        ${pages.map(([id, label, icon]) => `<button class="menu__item ${state.page === id ? 'active' : ''}" data-page="${id}"><span>${icon}</span>${label}</button>`).join('')}
      </nav>
      <div class="sidebar__foot">
        <div class="signal"></div>
        <div>
          <b>Base de datos central</b>
          <p>Sincronización protegida · ${escapeHtml(currentOwner || 'Propietario')}</p>
        </div>
      </div>
    </aside>

    <section class="workspace">
      <header class="topbar glass">
        <div>
          <p class="eyebrow">${escapeHtml((db.settings.business || 'Mi negocio').toUpperCase())} · TRUJILLO</p>
          <h1>${pageTitle()}</h1>
        </div>
        <div class="topbar__actions">
          <div class="appearance-control">
            <label for="appearanceSelect" class="appearance-label">Apariencia</label>
            <select id="appearanceSelect" class="appearance-select" aria-label="Seleccionar apariencia del sistema">
              <option value="dark" ${db.settings.theme === 'dark' ? 'selected' : ''}>☾ Oscuro</option>
              <option value="light" ${db.settings.theme === 'light' ? 'selected' : ''}>☀ Claro</option>
            </select>
          </div>
          <span class="owner-session">● ${escapeHtml(currentOwner || 'Propietario')}</span><button class="ghost-btn small" type="button" data-logout>Cerrar sesión</button><button class="icon-btn" data-page="dashboard">🏠</button>
        </div>
      </header>
      <main class="view">${renderPage()}</main>
    </section>
  </div>
  <div id="toast" class="toast hidden" role="status" aria-live="polite"></div>
  ${detailModal()}
  ${saleSuccessOverlay()}
  ${paymentModal()}`;
}

function pageTitle() {
  return ({
    dashboard: 'Mi panel de control',
    ventas: 'Punto de venta interactivo',
    historial: 'Historial de operaciones',
    inventario: 'Inventario visual',
    clientes: 'Gestión de clientes',
    creditos: 'Cuentas por cobrar',
    caja: 'Cierre y control de caja',
    compras: 'Compras y proveedores',
    movimientos: 'Movimientos de inventario',
    rentabilidad: 'Análisis de rentabilidad',
    devoluciones: 'Devoluciones y anulaciones',
    intelligence: 'Xiomarita Intelligence',
    reportes: 'Analítica y tendencias',
    ajustes: 'Ajustes y respaldo'
  })[state.page];
}

function renderPage() {
  const pageRenderers = {
    dashboard: dashboardPage,
    ventas: salesPage,
    historial: historyPage,
    inventario: inventoryPage,
    clientes: clientsPage,
    creditos: creditsPage,
    caja: cashPage,
    compras: purchasesPage,
    movimientos: movementsPage,
    rentabilidad: profitabilityPage,
    devoluciones: returnsPage,
    intelligence: intelligencePage,
    reportes: reportsPage,
    ajustes: settingsPage
  };
  const renderer = pageRenderers[state.page] || dashboardPage;
  try {
    return renderer();
  } catch (error) {
    console.error(`Error al abrir el módulo ${state.page}:`, error);
    return `<section class="panel module-error"><div class="module-error__icon">⚠️</div><h2>No se pudo abrir este módulo</h2><p>Ocurrió un error al cargar <b>${escapeHtml(pageTitle() || state.page)}</b>. Tus datos guardados no se han eliminado.</p><div class="module-error__actions"><button class="primary-btn" type="button" data-retry-page="${escapeHtml(state.page)}">Reintentar</button><button class="ghost-btn" type="button" data-page="dashboard">Volver al panel</button></div><small>Si vuelve a ocurrir, abre la consola del navegador (F12) para revisar el detalle técnico.</small></section>`;
  }
}

function dashboardPage() {
  return `
  <section class="hero glass reveal">
    <div class="hero__copy">
      <p class="eyebrow accent">MI NEGOCIO · VENTAS · INVENTARIO · FIADOS</p>
      <h2 class="typewriter" data-typewriter="Mi negocio, mis ventas y mi control en un solo panel.">Mi negocio, mis ventas y mi control en un solo panel.</h2>
      <p>Administro mi negocio desde una sola pantalla: controlo ventas, reviso stock, detecto fiados pendientes y sigo el rendimiento con gráficas animadas y una experiencia más moderna.</p>
      <div class="hero__actions">
        <button class="primary-btn" data-page="ventas">Registrar venta</button>
        <button class="ghost-btn" data-page="reportes">Ver analítica</button>
      </div>
      <div class="hero__microstats">
        <div class="hero-mini glass"><small>Stock bajo</small><strong>${lowStock().length}</strong></div>
        <div class="hero-mini glass"><small>Clientes activos</small><strong>${db.clients.length}</strong></div>
      </div>
    </div>
    <div class="hero__orbit">
      <div class="orb orb--one"></div>
      <div class="orb orb--two"></div>
      <div class="orb orb--three"></div>
      <div class="hero-ring" aria-hidden="true"></div>
      <div class="hero-card glass tilt">
        <span>Ventas del mes</span>
        <b>${money(totalMonthlyRevenue())}</b>
        <small>${db.sales.length} operaciones registradas</small>
        <div class="hero-card__footer"><span class="badge ok">+ Dashboard activo</span><span class="hero-card__pulse"></span></div>
      </div>
    </div>
  </section>

  <section class="kpis">
    ${kpi('ventas', 'Ventas de hoy', todayRevenue(), `${todaysSales().length} operación(es) hoy`, 'cyan', '↗')}
    ${kpi('inventario', 'Valor de inventario', totalInventoryValue(), `${db.products.length} productos activos`, 'violet', '◎')}
    ${kpi('creditos', 'Cuentas por cobrar', totalDebt(), `${db.clients.filter(c => debtFor(c.id) > 0).length} cliente(s) con saldo`, 'orange', '◔')}
    ${kpi('alertas', 'Alertas de stock', lowStock().length, `mínimos detectados`, 'green', '!', false)}
  </section>

  ${smartInsights()}
  <section class="quick-modules reveal"><div class="panel__head"><div><h3>Gestión del negocio</h3><p>Accesos rápidos a los nuevos módulos de control</p></div></div><div class="quick-module-grid"><button class="quick-module" data-page="caja"><span>💰</span><strong>Cierre de caja</strong><small>Ingresos, gastos y arqueo</small></button><button class="quick-module" data-page="compras"><span>🚚</span><strong>Compras</strong><small>Proveedores y reposición</small></button><button class="quick-module" data-page="movimientos"><span>🔄</span><strong>Movimientos</strong><small>Entradas, salidas y mermas</small></button><button class="quick-module" data-page="rentabilidad"><span>📈</span><strong>Rentabilidad</strong><small>Costos y utilidad estimada</small></button></div></section>

  <section class="grid grid--2">
    ${chartCard('salesTrendChart', 'Tendencia de ventas', 'Últimos 10 días · gráfico animado', true)}
    ${chartCard('categoryDonutChart', 'Distribución por categoría', 'Qué líneas de producto venden más')}
  </section>

  <section class="grid grid--2">
    <section class="panel reveal">
      <div class="panel__head"><div><h3>Alertas inteligentes</h3><p>Productos a reponer con prioridad</p></div></div>
      <div class="alert-list">
        ${lowStock().length ? lowStock().map(p => `
        <article class="alert-card hover-lift">
          <img src="${p.image}" alt="${p.name}">
          <div>
            <h4>${escapeHtml(p.name)}</h4>
            <p>Quedan ${formatQty(p.stock)} ${p.unit} · mínimo ${p.min}</p>
          </div>
          <button class="ghost-btn small" data-restock="${p.id}">Reponer</button>
        </article>`).join('') : `<div class="empty-state">No hay productos con stock bajo. Buen trabajo.</div>`}
      </div>
    </section>

    <section class="panel reveal">
      <div class="panel__head"><div><h3>Últimas operaciones</h3><p>Movimientos recientes del negocio</p></div></div>
      <div class="activity-list">
        ${[...db.sales].reverse().slice(0, 6).map(s => `<article class="activity-item"><div class="activity-dot"></div><div><strong>${s.mode === 'credito' ? 'Venta al crédito' : 'Venta al contado'}</strong><p>${longDate(s.date)} · ${s.clientId ? clientName(s.clientId) : 'Cliente general'}</p></div><span>${money(s.total)}</span></article>`).join('')}
      </div>
    </section>
  </section>`;
}

function filteredProducts() {
  return db.products.filter(p => {
    const byText = p.name.toLowerCase().includes(state.filter.toLowerCase());
    const byCategory = state.category === 'all' || p.category === state.category;
    return byText && byCategory;
  });
}

function salesPage() {
  const cats = ['all', ...new Set(db.products.map(p => p.category))];
  const cartTotal = state.cart.reduce((a, item) => a + item.qty * item.price, 0);
  return `
  <section class="split-layout">
    <div class="catalog-side">
      <section class="panel reveal">
        <div class="panel__head"><div><h3>Catálogo de productos</h3><p>Presiona una tarjeta para añadirla al carrito</p></div><span class="pill">${filteredProducts().length} disponibles</span></div>
        <div class="filters">
          <input id="searchProducts" class="input" value="${state.filter}" placeholder="Buscar producto...">
          <select id="categoryProducts" class="input">
            ${cats.map(c => `<option value="${c}" ${state.category === c ? 'selected' : ''}>${c === 'all' ? 'Todas las categorías' : c}</option>`).join('')}
          </select>
        </div>
        <div class="product-grid">
          ${filteredProducts().map(p => `
            <article class="product-card tilt reveal" data-add="${p.id}">
              <div class="shine"></div>
              <div class="product-card__media"><img src="${p.image}" alt="${p.name}"></div>
              <div class="product-card__body">
                <span class="tag">${p.category}</span>
                <h4>${escapeHtml(p.name)}</h4>
                <p>Stock: ${formatQty(p.stock)} ${p.unit}</p>
                <div class="product-card__foot"><strong>${money(p.price)} / ${p.unit}</strong><button class="small-btn" data-add="${p.id}">Añadir</button></div>
              </div>
            </article>`).join('')}
        </div>
      </section>
    </div>
    <aside class="cart-side">
      <section class="panel panel--sticky reveal">
        <div class="panel__head"><div><h3>Venta actual</h3><p>Completa la operación</p></div></div>
        <div class="segmented">
          <button class="${state.saleMode === 'contado' ? 'active' : ''}" data-sale-mode="contado">Contado</button>
          <button class="${state.saleMode === 'credito' ? 'active' : ''}" data-sale-mode="credito">Fiado</button>
        </div>
        <div class="sale-customer">
          <div class="sale-customer__head"><label for="saleClient">Cliente ${state.saleMode === 'credito' ? '<strong class="required-mark">(obligatorio para fiado)</strong>' : '<span class="muted-hint">(opcional)</span>'}</label><button type="button" class="customer-add" data-new-sale-client>+ Nuevo cliente</button></div>
          <select id="saleClient" class="input compact" aria-label="Elegir cliente para la venta" ${state.saleMode === 'credito' ? 'required' : ''}>
            <option value="">${state.saleMode === 'credito' ? 'Selecciona un cliente para continuar' : 'Cliente general (sin registrar)'}</option>
            ${db.clients.map(c => `<option value="${escapeHtml(c.id)}" ${state.selectedClient === c.id ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
          ${state.saleMode === 'credito' ? '<p class="customer-tip">Selecciona un cliente para asociar la deuda a su cuenta.</p>' : '<p class="customer-tip">Puedes registrar una venta al contado con o sin cliente.</p>'}
        </div>
        ${state.saleMode === 'contado' ? `<div class="payment-method"><label for="paymentMethod">Método de pago</label><select id="paymentMethod" class="input compact"><option value="efectivo" ${state.paymentMethod==='efectivo'?'selected':''}>Efectivo</option><option value="yape" ${state.paymentMethod==='yape'?'selected':''}>Yape</option><option value="plin" ${state.paymentMethod==='plin'?'selected':''}>Plin</option><option value="transferencia" ${state.paymentMethod==='transferencia'?'selected':''}>Transferencia</option></select></div>` : `<div class="payment-note">Esta operación quedará registrada como crédito pendiente.</div>`}
        <div class="cart-list">
          ${state.cart.length ? state.cart.map(item => `
            <article class="cart-item">
              <div>
                <strong>${item.name}</strong>
                <p>${money(item.price)} x ${item.qty}</p>
              </div>
              <div class="stepper">
                <button data-cart-minus="${item.id}">−</button>
                <span>${item.qty}</span>
                <button data-cart-plus="${item.id}">+</button>
                <button class="trash" data-cart-remove="${item.id}">✕</button>
              </div>
            </article>`).join('') : `<div class="empty-state">Tu carrito está vacío. Selecciona un producto del catálogo.</div>`}
        </div>
        <div class="summary">
          <div><span>Productos</span><b>${state.cart.reduce((a, i) => a + i.qty, 0)}</b></div>
          <div><span>Total</span><b>${money(cartTotal)}</b></div>
        </div>
        <button class="primary-btn full" data-save-sale ${!state.cart.length ? 'disabled' : ''}>Confirmar venta</button>
      </section>
    </aside>
  </section>`;
}

function paymentLabel(s) {
  return s.mode === 'credito' ? 'Fiado' : ({efectivo:'Efectivo', yape:'Yape', plin:'Plin', transferencia:'Transferencia'}[s.paymentMethod] || 'Contado');
}
function historyPage() {
  const term=state.historySearch.toLocaleLowerCase('es').trim();
  const now=new Date();
  const filtered=[...db.sales].filter(s => {
    if (state.historyMode!=='all' && s.mode!==state.historyMode) return false;
    const d=new Date(s.date);
    if(state.historyPeriod==='today' && d.toDateString()!==now.toDateString())return false;
    if(state.historyPeriod==='month' && (d.getMonth()!==now.getMonth() || d.getFullYear()!==now.getFullYear()))return false;
    const name=(s.clientId?clientName(s.clientId):'Cliente general').toLowerCase();
    return !term || name.includes(term) || String(s.id).includes(term) || paymentLabel(s).toLowerCase().includes(term);
  }).sort((a,b)=>new Date(b.date)-new Date(a.date));
  const total=filtered.filter(s=>s.status!=='anulada').reduce((acc,s)=>acc+Number(s.total||0),0);
  return `<section class="panel reveal history-panel">
    <div class="panel__head"><div><h3>Historial de ventas</h3><p>Consulta tus movimientos y vuelve a imprimir un comprobante cuando lo necesites.</p></div><span class="pill">${filtered.length} operaciones</span></div>
    <div class="history-controls">
      <input class="input" id="historySearch" aria-label="Buscar venta" placeholder="Buscar cliente, pago o código..." value="${escapeHtml(state.historySearch)}">
      <select class="input" id="historyMode" aria-label="Tipo de venta"><option value="all" ${state.historyMode==='all'?'selected':''}>Todas las ventas</option><option value="contado" ${state.historyMode==='contado'?'selected':''}>Contado</option><option value="credito" ${state.historyMode==='credito'?'selected':''}>Fiado</option></select>
      <select class="input" id="historyPeriod" aria-label="Periodo"><option value="all" ${state.historyPeriod==='all'?'selected':''}>Todo el historial</option><option value="today" ${state.historyPeriod==='today'?'selected':''}>Hoy</option><option value="month" ${state.historyPeriod==='month'?'selected':''}>Este mes</option></select>
    </div>
    <div class="history-total"><span>Importe de ventas filtradas</span><strong>${money(total)}</strong></div>
    <div class="table-wrap"><table class="clients-table history-table"><thead><tr><th>Fecha</th><th>Cliente</th><th>Tipo</th><th>Método</th><th>Total</th><th>Comprobante</th></tr></thead><tbody>
      ${filtered.map(x=>`<tr><td>${escapeHtml(longDate(x.date))}</td><td><strong>${escapeHtml(x.clientId?clientName(x.clientId):'Cliente general')}</strong></td><td>${x.status==='anulada'?'<span class="pill pill--danger">Anulada</span>':x.mode==='credito'?'Fiado':'Contado'}</td><td>${escapeHtml(paymentLabel(x))}</td><td><strong>${money(x.total)}</strong></td><td><button class="ghost-btn small" data-print-sale="${escapeHtml(x.id)}">Imprimir ↗</button>${x.status!=='anulada'?` <button class="danger-btn small" data-void-sale="${escapeHtml(x.id)}">Anular</button>`:''}</td></tr>`).join('') || '<tr><td colspan="6" class="empty-state">No hay ventas que coincidan con los filtros.</td></tr>'}
    </tbody></table></div>
  </section>`;
}
function smartInsights() {
  const alerts=lowStock().length;
  const due=db.clients.filter(c=>debtFor(c.id)>0).length;
  const recent=db.sales.filter(s=>s.status!=='anulada'&&new Date(s.date)>=new Date(Date.now()-7*864e5));
  const counter={};
  recent.flatMap(s=>s.items||[]).forEach(item=>{ counter[item.productId]=(counter[item.productId]||0)+Number(item.qty||0); });
  const top=Object.entries(counter).sort((a,b)=>b[1]-a[1])[0];
  const items=[
    {icon:'📦', title:alerts ? `${alerts} producto(s) por reponer`:'Inventario en buen estado',desc:alerts?'Hay productos en el mínimo o por debajo.':'No hay alertas de existencias en este momento.',go:'inventario'},
    {icon:'💳',title:due?`${due} cliente(s) con saldo pendiente`:'Sin saldos pendientes',desc:due?'Revisa las cuentas por cobrar y los abonos registrados.':'Las cuentas por cobrar están al día.',go:'creditos'},
    {icon:'📈',title:top?`${getProduct(top[0])?.name||'Producto'} destaca esta semana`:'Aún no hay ventas recientes',desc:top?`${formatQty(top[1])} unidades de medida vendidas en los últimos 7 días.`:'Registra operaciones para obtener recomendaciones.',go:'reportes'}
  ];
  return `<section class="panel reveal insights-panel"><div class="panel__head"><div><h3>✦ Xiomarita Smart Insights</h3><p>Observaciones automáticas basadas en las operaciones del negocio</p></div><span class="pill">En tiempo real</span></div><div class="insights-grid">${items.map(i=>`<button type="button" class="insight-card tilt" data-page="${i.go}"><span class="insight-icon">${i.icon}</span><strong>${escapeHtml(i.title)}</strong><small>${escapeHtml(i.desc)}</small><em>Ver información ↗</em></button>`).join('')}</div></section>`;
}
function inventoryPage() {
  return `
  <section class="panel reveal">
    <div class="panel__head"><div><h3>Inventario visual</h3><p>Consulta existencias, costos y reposición. También puedes subir una foto real por producto.</p></div></div>
    <input type="file" id="productPhotoInput" accept="image/png,image/jpeg,image/webp" hidden>
    <div class="inventory-grid">
      ${db.products.map(p => {
        const percent = Math.min(100, Math.max(5, (p.stock / Math.max(p.min * 3, p.stock)) * 100));
        const level = p.stock <= p.min ? 'danger' : p.stock <= p.min * 1.5 ? 'warn' : 'ok';
        return `<article class="inventory-card tilt reveal">
          <img src="${p.image}" alt="${p.name}">
          <div class="inventory-card__body">
            <div class="inventory-card__title"><h4>${escapeHtml(p.name)}</h4><span class="badge ${level}">${p.stock <= p.min ? 'Bajo' : 'Estable'}</span></div>
            <p>${p.category}</p>
            <div class="progress"><div class="progress__bar ${level}" style="width:${percent}%"></div></div>
            <div class="inventory-meta"><span>${formatQty(p.stock)} ${p.unit}</span><span>Mínimo ${p.min}</span></div>
            <div class="inventory-actions"><strong>${money(p.price)}</strong><div class="inventory-buttons"><button class="ghost-btn small" data-photo="${p.id}">Cambiar foto</button><button class="ghost-btn small" data-restock="${p.id}">Agregar stock</button></div></div>
          </div>
        </article>`;
      }).join('')}
    </div>
  </section>`;
}

function clientsPage() {
  const totalPurchases = db.clients.reduce((n,c) => n + clientSummary(c.id).purchases, 0);
  const totalCash = db.clients.reduce((n,c) => n + clientSummary(c.id).cash, 0);
  return `
  <section class="panel reveal">
    <div class="panel__head"><div><h3>Clientes registrados</h3><p>Consulta compras pagadas, fiados y saldos de cada cliente de forma clara y profesional.</p></div><button class="ghost-btn" data-new-client>Nuevo cliente</button></div>
    <div class="client-overview" aria-label="Resumen de clientes">
      <div><small>Compras asociadas a clientes</small><strong>${money(totalPurchases)}</strong></div>
      <div><small>Ventas al contado asociadas</small><strong>${money(totalCash)}</strong></div>
      <div><small>Deuda pendiente</small><strong>${money(totalDebt())}</strong></div>
    </div>
    <div class="table-wrap">
      <table class="clients-table">
        <thead><tr><th>Cliente</th><th>Teléfono</th><th>Compras</th><th>Total comprado</th><th>Pagado al contado</th><th>Deuda pendiente</th><th>Detalle</th></tr></thead>
        <tbody>
          ${db.clients.map(c => {
            const x = clientSummary(c.id);
            return `<tr>
              <td><strong>${escapeHtml(c.name)}</strong><span class="client-note">${escapeHtml(c.note || 'Cliente registrado')}</span></td>
              <td>${escapeHtml(c.phone || '—')}</td>
              <td>${x.count}</td>
              <td><strong>${money(x.purchases)}</strong></td>
              <td class="cash-text">${money(x.cash)}</td>
              <td class="${x.debt > 0 ? 'warn-text' : 'cash-text'}">${money(x.debt)}</td>
              <td><button type="button" class="ghost-btn small" data-client-detail="${escapeHtml(c.id)}" aria-label="Ver historial de ${escapeHtml(c.name)}">Ver historial ↗</button></td>
            </tr>`;
          }).join('')}
        </tbody>
      </table>
    </div>
    <p class="client-footnote">Solo se muestran compras vinculadas a cada cliente. Las ventas con «Cliente general» se contabilizan en el panel de ventas, sin asociarse a una persona.</p>
  </section>`;
}

function creditsPage() {
  const debtors = db.clients.filter(c => debtFor(c.id) > 0).sort((a,b) => debtFor(b.id) - debtFor(a.id));
  const payments = [...db.payments].sort((a,b) => new Date(b.date) - new Date(a.date));
  const paid = db.payments.reduce((n,p) => n + Number(p.amount || 0),0);
  const total = totalDebt();
  return `
  <section class="credit-hero reveal">
    <div class="credit-hero__title"><div class="credit-hero__icon">◈</div><div><p class="eyebrow accent">GESTIÓN DE COBRANZAS</p><h2>Fiados bajo control</h2><p>Consulta saldos, registra abonos y conoce cómo te pagan tus clientes.</p></div></div>
    <div class="credit-hero__metrics">
      <div class="credit-metric"><span>Por cobrar</span><strong>${money(total)}</strong><small>Saldo pendiente total</small></div>
      <div class="credit-metric"><span>Clientes deudores</span><strong>${debtors.length}</strong><small>Con saldo activo</small></div>
      <div class="credit-metric"><span>Abonos registrados</span><strong>${money(paid)}</strong><small>Histórico de pagos</small></div>
    </div>
  </section>
  <section class="credit-layout">
    <section class="panel reveal credit-customers">
      <div class="panel__head"><div><h3>Clientes con saldo pendiente</h3><p>Ordenados por importe de deuda</p></div><span class="pill">${debtors.length} pendientes</span></div>
      <div class="credit-customer-list">
        ${debtors.length ? debtors.map((client, i) => {
          const debt = debtFor(client.id);
          const initials = client.name.trim().split(/\s+/).slice(0,2).map(x=>x[0]).join('').toUpperCase();
          return `<article class="credit-customer">
            <div class="credit-avatar" aria-hidden="true">${escapeHtml(initials)}</div>
            <div class="credit-customer__info"><strong>${escapeHtml(client.name)}</strong><small>${escapeHtml(client.note || client.phone || 'Cliente registrado')}</small></div>
            <div class="credit-customer__amount"><small>Deuda actual</small><strong>${money(debt)}</strong></div>
            <button type="button" class="primary-btn small credit-pay-btn" data-pay-client="${escapeHtml(client.id)}">Registrar abono <span aria-hidden="true">↗</span></button>
          </article>`;
        }).join('') : `<div class="empty-state">¡Excelente! No hay saldos pendientes por cobrar.</div>`}
      </div>
    </section>
    <section class="panel reveal credit-payments">
      <div class="panel__head"><div><h3>Movimientos recientes</h3><p>Historial de abonos recibidos</p></div><span class="pill">${payments.length} abonos</span></div>
      <div class="credit-payment-list">
        ${payments.length ? payments.slice(0,12).map(p=>`<article class="credit-payment-row">
          <div class="credit-payment-icon">${({efectivo:'S/',yape:'Y',plin:'P',transferencia:'↗'})[p.method] || '✓'}</div>
          <div class="credit-payment-info"><strong>${escapeHtml(clientName(p.clientId))}</strong><small>${longDate(p.date)} · ${paymentMethodLabel(p.method)}</small></div>
          <strong class="credit-payment-amount">+ ${money(p.amount)}</strong>
        </article>`).join('') : '<div class="empty-state">Todavía no hay abonos registrados.</div>'}
      </div>
    </section>
  </section>`;
}

function paymentMethodLabel(method) {
  return ({efectivo:'Efectivo',yape:'Yape',plin:'Plin',transferencia:'Transferencia',ajuste_credito:'Ajuste de deuda'})[method] || 'Método no registrado';
}

// Clase visual para identificar el método de pago en el resumen de caja y el historial.
function paymentMethodTone(method) {
  return ({
    efectivo: 'is-cash',
    yape: 'is-yape',
    plin: 'is-plin',
    transferencia: 'is-transfer'
  })[method] || '';
}

function paymentModal() {
  if (!state.pendingPaymentClient) return '';
  const client = db.clients.find(c => c.id === state.pendingPaymentClient);
  if (!client) return '';
  const debt = Math.max(0,debtFor(client.id));
  return `<div class="modal-backdrop payment-backdrop" data-payment-backdrop>
    <section class="payment-dialog glass" role="dialog" aria-modal="true" aria-labelledby="payment-title">
      <div class="payment-dialog__head"><div><p class="eyebrow accent">NUEVO ABONO</p><h2 id="payment-title">Registrar pago</h2><p>Cliente: <strong>${escapeHtml(client.name)}</strong></p></div><button class="modal-close" type="button" data-payment-cancel aria-label="Cerrar">✕</button></div>
      <div class="payment-balance"><span>Saldo pendiente</span><strong>${money(debt)}</strong></div>
      <form id="paymentForm" class="payment-form">
        <label for="paymentAmount">Importe recibido (S/)</label>
        <input class="input" id="paymentAmount" type="number" min="0.01" step="0.01" max="${debt.toFixed(2)}" value="${debt.toFixed(2)}" required>
        <span class="payment-label">Método de pago</span>
        <div class="payment-options" role="radiogroup" aria-label="Método de pago">
          <label><input type="radio" name="abonoMethod" value="efectivo" checked><span>💵 Efectivo</span></label>
          <label><input type="radio" name="abonoMethod" value="yape"><span>📱 Yape</span></label>
          <label><input type="radio" name="abonoMethod" value="plin"><span>📲 Plin</span></label>
          <label><input type="radio" name="abonoMethod" value="transferencia"><span>🏦 Transferencia</span></label>
        </div>
        <div class="payment-dialog__footer"><button type="button" class="ghost-btn" data-payment-cancel>Cancelar</button><button type="submit" class="primary-btn">Confirmar abono</button></div>
      </form>
    </section>
  </div>`;
}


function cashPage() {
  const t = cashTotalsToday();
  const close = t.closure;
  const methodRows = PAYMENT_METHODS.map(m => {
    const row = t.byMethod[m];
    return `<div class="cash-method-row ${paymentMethodTone(m)}">
      <div class="cash-method-main"><span class="cash-method-name">${paymentMethodLabel(m)}</span><small>Ingresos ${money(row.sales + row.payments)} · Gastos ${money(row.expenses)} · Reembolsos ${money(row.refunds)}</small></div>
      <div class="cash-method-side"><strong>${money(row.net)}</strong><em class="cash-method-caption">Saldo neto</em></div>
      <div class="cash-method-bar"><i style="width:${Math.max(8, Math.min(100, t.totalInflow > 0 ? ((row.sales + row.payments) / t.totalInflow) * 100 : (row.expenses>0?20:8)))}%"></i></div>
    </div>`;
  }).join('');
  const closeDifference = close ? Number(close.countedCash) - Number(close.expectedCash) : null;
  return `<section class="cash-hero reveal"><div><p class="eyebrow accent">CONTROL DIARIO</p><h2>Arqueo de caja</h2><p>Controla el dinero del día con una vista más clara: efectivo esperado, saldo operativo por método y gastos registrados.</p></div><div class="cash-hero-metrics"><div class="cash-hero-total"><small>Efectivo esperado en caja</small><strong>${money(t.expected)}</strong><span>Solo considera movimientos en efectivo</span></div><div class="cash-hero-total cash-hero-total--alt"><small>Saldo operativo del día</small><strong>${money(t.operatingNet)}</strong><span>Incluye efectivo, Yape, Plin y transferencia</span></div></div></section>
  <section class="cash-kpis"><article><small>Ventas en efectivo</small><strong>${money(t.cashSales)}</strong></article><article><small>Ingresos digitales</small><strong>${money(t.digitalSales + t.digitalPayments)}</strong></article><article><small>Gastos del día</small><strong>− ${money(t.allExpenses)}</strong></article><article><small>Reembolsos</small><strong>− ${money(t.allRefunds)}</strong></article><article><small>Ventas fiadas (no cobradas)</small><strong>${money(t.creditSales)}</strong></article></section>
  <section class="grid grid--2 cash-layout">
    <section class="panel reveal"><div class="panel__head"><div><h3>Resumen por método</h3><p>Saldo neto de ingresos y gastos por cada canal de pago</p></div><span class="pill">Interactivo</span></div><div class="cash-method-list">${methodRows}<div class="cash-method-row cash-method-row--total"><div class="cash-method-main"><span>Total operativo del día</span><small>Ingresos totales ${money(t.totalInflow)} · Gastos ${money(t.allExpenses)} · Reembolsos ${money(t.allRefunds)}</small></div><div class="cash-method-side"><strong>${money(t.operatingNet)}</strong><em class="cash-method-caption">Saldo neto</em></div></div></div></section>
    <section class="panel reveal"><div class="panel__head"><div><h3>Registrar gasto</h3><p>Registra salidas de dinero y asígnalas al método correcto</p></div></div><form id="expenseForm" class="form-grid"><label>Concepto<input class="input" name="description" required maxlength="90" placeholder="Ej. movilidad, bolsas, limpieza"></label><label>Categoría<select class="input" name="category"><option>Operativo</option><option>Transporte</option><option>Servicios</option><option>Mantenimiento</option><option>Otro</option></select></label><label>Importe (S/)<input class="input" name="amount" type="number" min="0.01" step="0.01" required></label><label>Método de salida<select class="input" name="method"><option value="efectivo">Efectivo</option><option value="yape">Yape</option><option value="plin">Plin</option><option value="transferencia">Transferencia</option></select></label><button class="primary-btn" type="submit">Guardar gasto</button></form><div class="cash-form-note"><span class="dot"></span> Si el gasto fue por Yape, Plin o transferencia, se descuenta del <b>saldo operativo</b>, no del efectivo físico en caja.</div></section>

    <section class="panel reveal"><div class="panel__head"><div><h3>Cierre del día</h3><p>El efectivo esperado considera ventas, abonos, gastos y reembolsos realizados en efectivo.</p></div><span class="pill ${close ? 'pill--ok' : ''}">${close?'Registrado':'Abierto'}</span></div><form id="cashCloseForm" class="form-grid"><label>Fondo inicial (S/)<input class="input" name="openingCash" type="number" min="0" step="0.01" value="${Number(close?.openingCash||0).toFixed(2)}" required></label><label>Efectivo contado (S/)<input class="input" name="countedCash" type="number" min="0" step="0.01" value="${close?Number(close.countedCash||0).toFixed(2):''}" placeholder="Ingresa el efectivo contado" required></label><div class="cash-reconcile"><span>Esperado en caja: <b>${money(t.expected)}</b></span><span>Diferencia actual: <b class="${closeDifference === null ? '' : closeDifference === 0 ? 'cash-good' : closeDifference > 0 ? 'cash-good' : 'cash-bad'}">${closeDifference === null ? 'Pendiente' : money(closeDifference)}</b></span></div><button class="primary-btn" type="submit">${close?'Actualizar cierre':'Guardar cierre diario'}</button></form></section>
    <section class="panel reveal"><div class="panel__head"><div><h3>Gastos de hoy</h3><p>${todayExpenses().length} movimiento(s) registrados</p></div><strong>${money(t.allExpenses)}</strong></div><div class="compact-list cash-expense-list">${todayExpenses().slice().reverse().map(x=>`<div class="compact-row"><div><strong>${escapeHtml(x.description)}</strong><small>${escapeHtml(x.category)} · <span class="method-tag ${paymentMethodTone(x.method)}">${paymentMethodLabel(x.method)}</span> · ${longDate(x.date)}</small></div><b>− ${money(x.amount)}</b></div>`).join('')||'<div class="empty-state">Todavía no hay gastos registrados hoy.</div>'}</div></section>
  </section>`;
}

function purchasesPage() {
  const recent=[...db.purchases].sort((a,b)=>new Date(b.date)-new Date(a.date)).slice(0,20);
  return `<section class="purchase-hero reveal"><div><p class="eyebrow accent">ABASTECIMIENTO</p><h2>Compras y proveedores</h2><p>Registra compras de mercadería, actualiza el stock y conserva el costo de adquisición.</p></div><div class="purchase-stats"><div><small>Compras registradas</small><strong>${db.purchases.length}</strong></div><div><small>Inversión acumulada</small><strong>${money(db.purchases.reduce((n,p)=>n+Number(p.total||0),0))}</strong></div><div><small>Proveedores</small><strong>${db.suppliers.length}</strong></div></div></section>
  <section class="grid grid--2"><section class="panel reveal"><div class="panel__head"><div><h3>Registrar compra</h3><p>Al guardar, el inventario se actualizará automáticamente.</p></div></div><form id="purchaseForm" class="form-grid"><label>Proveedor<input class="input" name="supplier" list="supplierOptions" required maxlength="90" placeholder="Nombre del proveedor"><datalist id="supplierOptions">${db.suppliers.map(s=>`<option value="${escapeHtml(s.name)}"></option>`).join('')}</datalist></label><label>Teléfono del proveedor<input class="input" name="supplierPhone" maxlength="20" placeholder="Opcional"></label><label>Producto<select class="input" name="productId" required>${db.products.map(p=>`<option value="${p.id}">${escapeHtml(p.name)} (${escapeHtml(p.unit)})</option>`).join('')}</select></label><label>Cantidad comprada<input class="input" name="qty" type="number" min="0.01" step="0.01" required></label><label>Costo por unidad (S/)<input class="input" name="unitCost" type="number" min="0.01" step="0.01" required></label><label>Referencia / nota<input class="input" name="note" maxlength="120" placeholder="Factura, guía o comentario"></label><button class="primary-btn" type="submit">Registrar compra y actualizar stock</button></form></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Proveedores registrados</h3><p>Se agregan al registrar su primera compra.</p></div><span class="pill">${db.suppliers.length} proveedores</span></div><div class="supplier-list">${db.suppliers.map(s=>`<article class="supplier-row"><div class="supplier-avatar">${escapeHtml(s.name.slice(0,2).toUpperCase())}</div><div><strong>${escapeHtml(s.name)}</strong><small>${escapeHtml(s.phone||'Sin teléfono')} · ${db.purchases.filter(p=>p.supplierId===s.id).length} compra(s)</small></div></article>`).join('')||'<div class="empty-state">Aún no hay proveedores. Registra una compra para crear el primero.</div>'}</div></section></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Historial de compras</h3><p>Últimas adquisiciones de mercadería</p></div><span class="pill">${db.purchases.length} registros</span></div><div class="table-wrap"><table class="clients-table"><thead><tr><th>Fecha</th><th>Proveedor</th><th>Producto</th><th>Cantidad</th><th>Costo unitario</th><th>Total</th></tr></thead><tbody>${recent.map(p=>`<tr><td>${longDate(p.date)}</td><td>${escapeHtml(db.suppliers.find(s=>s.id===p.supplierId)?.name||'Proveedor')}</td><td>${escapeHtml(getProduct(p.productId)?.name||'Producto')}</td><td>${formatQty(p.qty)}</td><td>${money(p.unitCost)}</td><td><strong>${money(p.total)}</strong></td></tr>`).join('')||'<tr><td colspan="6" class="empty-state">No hay compras registradas todavía.</td></tr>'}</tbody></table></div></section>`;
}

function movementsPage() {
  const rows=[...db.stockMovements].sort((a,b)=>new Date(b.date)-new Date(a.date)).slice(0,100);
  const labels={entrada:'Entrada',salida:'Salida',merma:'Merma',ajuste:'Ajuste'};
  return `<section class="panel reveal"><div class="panel__head"><div><h3>Registrar movimiento manual</h3><p>Registra entradas, salidas o mermas con un motivo.</p></div></div><form id="movementForm" class="movement-form"><label>Producto<select class="input" name="productId" required>${db.products.map(p=>`<option value="${p.id}">${escapeHtml(p.name)} · stock ${formatQty(p.stock)} ${escapeHtml(p.unit)}</option>`).join('')}</select></label><label>Tipo<select class="input" name="type"><option value="entrada">Entrada</option><option value="salida">Salida</option><option value="merma">Merma / daño</option></select></label><label>Cantidad<input class="input" name="qty" type="number" min="0.01" step="0.01" required></label><label>Motivo<input class="input" name="note" maxlength="120" placeholder="Ej. producto dañado, ajuste físico" required></label><button class="primary-btn" type="submit">Registrar movimiento</button></form></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Historial de movimientos</h3><p>Ventas, compras, reposiciones y ajustes manuales.</p></div><span class="pill">${db.stockMovements.length} movimientos</span></div><div class="table-wrap"><table class="clients-table movement-table"><thead><tr><th>Fecha</th><th>Producto</th><th>Movimiento</th><th>Cantidad</th><th>Stock resultante</th><th>Motivo</th></tr></thead><tbody>${rows.map(m=>`<tr><td>${longDate(m.date)}</td><td><strong>${escapeHtml(getProduct(m.productId)?.name||'Producto')}</strong></td><td><span class="movement-badge ${m.type}">${labels[m.type]||m.type}</span></td><td>${formatQty(m.qty)} ${escapeHtml(getProduct(m.productId)?.unit||'')}</td><td>${formatQty(m.stockAfter??0)}</td><td>${escapeHtml(m.note||'—')}</td></tr>`).join('')||'<tr><td colspan="6" class="empty-state">No hay movimientos registrados todavía. Las nuevas ventas y compras aparecerán aquí.</td></tr>'}</tbody></table></div></section>`;
}

function profitabilityPage() {
  const p=currentProfitSummary();
  const products=db.products.map(prod=>{
    let qty=0,revenue=0,cost=0;
    db.sales.filter(s=>s.status!=='anulada').forEach(s=>(s.items||[]).filter(i=>i.productId===prod.id).forEach(i=>{qty+=Number(i.qty||0);revenue+=Number(i.subtotal||i.qty*i.price||0);cost+=Number(i.qty||0)*Number(i.cost??prod.cost??0);}));
    return {name:prod.name,qty,revenue,cost,profit:revenue-cost};
  }).sort((a,b)=>b.profit-a.profit);
  return `<section class="profit-hero reveal"><div><p class="eyebrow accent">RESULTADO DEL MES</p><h2>Rentabilidad del negocio</h2><p>Estimación de utilidad bruta a partir de ventas, costo de productos vendidos y gastos registrados.</p></div><div class="profit-main"><small>Utilidad neta estimada</small><strong class="${p.net>=0?'profit-positive':'profit-negative'}">${money(p.net)}</strong><span>Margen bruto ${p.margin.toFixed(1)}%</span></div></section>
  <section class="profit-kpis"><article><small>Ventas registradas</small><strong>${money(p.revenue)}</strong></article><article><small>Costo de mercadería vendida</small><strong>${money(p.cogs)}</strong></article><article><small>Utilidad bruta</small><strong>${money(p.gross)}</strong></article><article><small>Gastos del mes</small><strong>${money(p.expenses)}</strong></article></section>
  <section class="grid grid--2">${chartCard('profitTrendChart', 'Ventas y utilidad bruta', 'Últimos 10 días · estimación con costos disponibles')}<section class="panel reveal"><div class="panel__head"><div><h3>Rentabilidad por producto</h3><p>Histórico de ventas; usa costo guardado en cada operación cuando esté disponible.</p></div></div><div class="table-wrap"><table class="clients-table"><thead><tr><th>Producto</th><th>Unidades</th><th>Ventas</th><th>Utilidad bruta</th></tr></thead><tbody>${products.map(x=>`<tr><td><strong>${escapeHtml(x.name)}</strong></td><td>${formatQty(x.qty)}</td><td>${money(x.revenue)}</td><td class="${x.profit>=0?'cash-text':'warn-text'}"><strong>${money(x.profit)}</strong></td></tr>`).join('')}</tbody></table></div></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Cómo se calcula</h3><p>Transparencia en los indicadores del negocio.</p></div></div><div class="profit-equation"><div><span>Ventas del mes</span><b>${money(p.revenue)}</b></div><div><span>− Costo de mercadería vendida</span><b>${money(p.cogs)}</b></div><div><span>= Utilidad bruta</span><b>${money(p.gross)}</b></div><div><span>− Gastos registrados</span><b>${money(p.expenses)}</b></div><div class="profit-equation__total"><span>Utilidad neta estimada</span><b>${money(p.net)}</b></div></div><p class="client-footnote">Las compras de mercadería se consideran inventario, no gasto inmediato. La utilidad usa costo histórico guardado en ventas nuevas; en ventas antiguas sin costo guardado se usa el costo actual del producto como aproximación.</p></section></section>`;
}


function remainingReturnQty(sale,itemIndex){
  const item=sale.items?.[itemIndex];if(!item)return 0;
  const already=(db.returns||[]).filter(r=>r.saleId===sale.id&&Number(r.itemIndex)===itemIndex).reduce((n,r)=>n+Number(r.qty||0),0);
  return Math.max(0,Number(item.qty||0)-already);
}
function returnsPage(){
  const options=db.sales.filter(s=>s.status!=='anulada').flatMap(s=>(s.items||[]).map((it,index)=>{
    const remaining=remainingReturnQty(s,index);if(remaining<=0)return '';
    const product=getProduct(it.productId);
    return `<option value="${escapeHtml(s.id)}::${index}">${escapeHtml(shortDate(s.date))} · ${escapeHtml(clientName(s.clientId))} · ${escapeHtml(product?.name||'Producto')} · ${formatQty(remaining)} disponibles · ${money(it.price)} c/u</option>`;
  })).join('');
  const total=(db.returns||[]).reduce((n,r)=>n+Number(r.amount||0),0),today=(db.returns||[]).filter(r=>sameDay(r.date));
  return `<section class="premium-hero reveal"><div><p class="eyebrow accent">POSTVENTA · CONTROL DE OPERACIONES</p><h2>Devoluciones y anulaciones</h2><p>Registra devoluciones parciales o completas, controla reembolsos y decide si el producto vuelve al inventario.</p></div><div class="premium-hero-stat"><small>Reembolsos acumulados</small><strong>${money(total)}</strong><span>${db.returns.length} devolución(es) registradas</span></div></section>
  <section class="feature-kpis"><article><small>Devoluciones hoy</small><strong>${today.length}</strong></article><article><small>Reembolsado hoy</small><strong>${money(today.reduce((n,r)=>n+Number(r.amount||0),0))}</strong></article><article><small>Unidades reincorporadas</small><strong>${formatQty(today.filter(r=>r.restock).reduce((n,r)=>n+Number(r.qty||0),0))}</strong></article><article><small>Ventas con artículos disponibles</small><strong>${db.sales.filter(s=>(s.items||[]).some((it,i)=>remainingReturnQty(s,i)>0)).length}</strong></article></section>
  <section class="grid grid--2"><section class="panel reveal"><div class="panel__head"><div><h3>Registrar devolución</h3><p>Selecciona el artículo de una venta anterior.</p></div><span class="pill">Validación de cantidades</span></div><form id="returnForm" class="form-grid"><label class="form-span-2">Venta y producto<select class="input" name="saleLine" required><option value="">Selecciona una operación</option>${options}</select></label><label>Cantidad devuelta<input class="input" name="qty" type="number" min="0.01" step="0.01" required placeholder="Ej. 1"></label><label>Método de reembolso<select class="input" name="method"><option value="efectivo">Efectivo</option><option value="yape">Yape</option><option value="plin">Plin</option><option value="transferencia">Transferencia</option><option value="ajuste_credito">Ajuste de deuda (venta fiada)</option></select></label><label class="form-span-2">Motivo<input class="input" name="reason" required maxlength="140" placeholder="Ej. producto defectuoso, cambio de producto"></label><label class="check-row form-span-2"><input type="checkbox" name="restock" checked> Reincorporar el producto al inventario si está en condiciones de venta</label><button class="primary-btn form-span-2" type="submit">Registrar devolución y reembolso</button></form></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Control de postventa</h3><p>Trazabilidad de cada devolución.</p></div></div><div class="insight-stack"><div class="insight-line"><span>↩️</span><div><b>Reembolso trazable</b><small>Se registra el importe y método de devolución.</small></div></div><div class="insight-line"><span>📦</span><div><b>Inventario controlado</b><small>Solo se repone stock si el producto puede volver a venderse.</small></div></div><div class="insight-line"><span>🧾</span><div><b>Historial conservado</b><small>La venta original no se borra; la devolución queda separada.</small></div></div></div></section></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Historial de devoluciones</h3><p>Reembolsos y productos devueltos</p></div><span class="pill">${db.returns.length} registros</span></div><div class="table-wrap"><table class="clients-table"><thead><tr><th>Fecha</th><th>Cliente</th><th>Producto</th><th>Cantidad</th><th>Reembolso</th><th>Método</th><th>Inventario</th><th>Motivo</th></tr></thead><tbody>${[...(db.returns||[])].sort((a,b)=>new Date(b.date)-new Date(a.date)).map(r=>`<tr><td>${escapeHtml(longDate(r.date))}</td><td>${escapeHtml(r.clientName||'Cliente general')}</td><td><strong>${escapeHtml(r.productName)}</strong></td><td>${formatQty(r.qty)}</td><td><strong>${money(r.amount)}</strong></td><td>${paymentMethodLabel(r.method)}</td><td>${r.restock?'Reincorporado':'No reincorporado'}</td><td>${escapeHtml(r.reason)}</td></tr>`).join('')||'<tr><td colspan="8" class="empty-state">Todavía no hay devoluciones registradas.</td></tr>'}</tbody></table></div></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Anulaciones de ventas</h3><p>Operaciones canceladas con reversión de stock y ajuste financiero.</p></div><span class="pill">${(db.voids||[]).length} anulaciones</span></div><div class="table-wrap"><table class="clients-table"><thead><tr><th>Fecha</th><th>Cliente</th><th>Venta</th><th>Importe revertido</th><th>Método</th><th>Tipo</th></tr></thead><tbody>${[...(db.voids||[])].sort((a,b)=>new Date(b.date)-new Date(a.date)).map(v=>`<tr><td>${escapeHtml(longDate(v.date))}</td><td>${escapeHtml(v.clientName)}</td><td>${escapeHtml(v.saleId)}</td><td>${money(v.amount)}</td><td>${v.method==='ajuste_credito'?'Ajuste de deuda':paymentMethodLabel(v.method)}</td><td>${v.saleMode==='credito'?'Anulación de fiado':'Anulación al contado'}</td></tr>`).join('')||'<tr><td colspan="6" class="empty-state">No hay anulaciones registradas.</td></tr>'}</tbody></table></div></section>`;
}
function intelligencePage(){
  const now=new Date(),monthSales=db.sales.filter(s=>s.status!=='anulada'&&(()=>{const d=new Date(s.date);return d.getMonth()===now.getMonth()&&d.getFullYear()===now.getFullYear();})());
  const monthReturns=(db.returns||[]).filter(r=>{const d=new Date(r.date);return d.getMonth()===now.getMonth()&&d.getFullYear()===now.getFullYear();});
  const gross=monthSales.reduce((n,s)=>n+Number(s.total||0),0),refundTotal=monthReturns.reduce((n,r)=>n+Number(r.amount||0),0),low=lowStock();
  const debtors=db.clients.map(c=>({client:c,debt:debtFor(c.id)})).filter(x=>x.debt>0).sort((a,b)=>b.debt-a.debt);
  const sold={};monthSales.forEach(s=>(s.items||[]).forEach(i=>sold[i.productId]=(sold[i.productId]||0)+Number(i.qty||0)));
  const top=Object.entries(sold).sort((a,b)=>b[1]-a[1])[0],topProduct=top?getProduct(top[0]):null;
  const margins=db.products.map(p=>({...p,margin:p.price>0?(p.price-p.cost)/p.price*100:0})).sort((a,b)=>b.margin-a.margin);
  const insights=[];
  insights.push(low.length?{level:'warning',icon:'📦',title:`${low.length} producto(s) necesitan reposición`,body:`${low.slice(0,3).map(p=>p.name).join(', ')}. Revisa los mínimos antes de quedarte sin existencias.`,go:'inventario',action:'Revisar inventario'}:{level:'good',icon:'✅',title:'Inventario sin alertas críticas',body:'Ningún producto está por debajo de su stock mínimo registrado.',go:'inventario',action:'Ver inventario'});
  insights.push(debtors.length?{level:'warning',icon:'💳',title:`${debtors.length} clientes tienen saldo pendiente`,body:`La cuenta más alta es ${debtors[0].client.name} con ${money(debtors[0].debt)}.`,go:'creditos',action:'Gestionar fiados'}:{level:'good',icon:'🤝',title:'Cuentas por cobrar al día',body:'No se detectan saldos pendientes en los clientes registrados.',go:'creditos',action:'Ver cuentas'});
  if(topProduct)insights.push({level:'info',icon:'🏆',title:`${topProduct.name} lidera las ventas del mes`,body:`Se han vendido ${formatQty(top[1])} unidades en el periodo actual. Mantén disponibilidad suficiente.`,go:'reportes',action:'Ver reportes'});
  if(refundTotal>0)insights.push({level:'info',icon:'↩️',title:`${money(refundTotal)} en devoluciones este mes`,body:'Revisa los motivos para detectar productos o procesos que podrían mejorarse.',go:'devoluciones',action:'Analizar devoluciones'});
  const best=margins[0];if(best)insights.push({level:'good',icon:'📈',title:`Mayor margen estimado: ${best.name}`,body:`Margen bruto unitario aproximado de ${best.margin.toFixed(1)}%, usando costo y precio actuales.`,go:'rentabilidad',action:'Ver rentabilidad'});
  const priorities=low.slice(0,4).map(p=>({label:`Reponer ${p.name}`,desc:`Stock actual ${formatQty(p.stock)} · mínimo ${formatQty(p.min)}`,go:'inventario'})).concat(debtors.slice(0,3).map(x=>({label:`Contactar a ${x.client.name}`,desc:`Saldo pendiente ${money(x.debt)}`,go:'creditos'}))).concat([{label:'Revisar rentabilidad',desc:'Compara ventas, costos y gastos del periodo.',go:'rentabilidad'},{label:'Analizar devoluciones',desc:'Busca motivos repetidos y productos devueltos.',go:'devoluciones'}]).slice(0,6);
  return `<section class="premium-hero intelligence-hero reveal"><div><p class="eyebrow accent">CENTRO DE DECISIONES · DATOS DEL NEGOCIO</p><h2>Xiomarita Intelligence</h2><p>Recomendaciones automáticas basadas en ventas, inventario, devoluciones y cuentas por cobrar.</p></div><div class="premium-hero-stat"><small>Ventas netas del mes</small><strong>${money(gross-refundTotal)}</strong><span>${monthSales.length} ventas · ${monthReturns.length} devoluciones</span></div></section>
  <section class="feature-kpis"><article><small>Alertas de stock</small><strong>${low.length}</strong></article><article><small>Clientes con deuda</small><strong>${debtors.length}</strong></article><article><small>Producto líder</small><strong>${escapeHtml(topProduct?.name||'—')}</strong></article><article><small>Devoluciones del mes</small><strong>${money(refundTotal)}</strong></article></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>✦ Recomendaciones inteligentes</h3><p>Motor de reglas local, explicable y actualizado con tus registros.</p></div><span class="pill">En tiempo real</span></div><div class="intelligence-grid">${insights.map(i=>`<article class="intelligence-card ${i.level}"><div class="intelligence-icon">${i.icon}</div><div><strong>${escapeHtml(i.title)}</strong><p>${escapeHtml(i.body)}</p><button class="ghost-btn small" data-page="${i.go}">${i.action} ↗</button></div></article>`).join('')}</div></section>
  <section class="panel reveal"><div class="panel__head"><div><h3>Prioridades sugeridas</h3><p>Acciones ordenadas para atender el negocio.</p></div></div><div class="insight-stack">${priorities.map(x=>`<button class="priority-row" data-page="${x.go}"><span>→</span><div><b>${escapeHtml(x.label)}</b><small>${escapeHtml(x.desc)}</small></div><em>Ver ↗</em></button>`).join('')}</div></section>`;
}

function reportsPage() {
  return `<section class="panel reveal report-export-panel"><div class="panel__head"><div><h3>Exportar informes</h3><p>Descarga reportes del negocio para presentar, revisar o archivar.</p></div><span class="pill">PDF · Excel</span></div><div class="report-export-actions"><button class="primary-btn" type="button" data-export-pdf>📄 Descargar informe PDF</button><button class="ghost-btn" type="button" data-export-excel>📊 Exportar Excel</button></div><small class="client-footnote">Incluye ventas, devoluciones, inventario, clientes y gastos registrados.</small></section><section class="grid grid--2">${chartCard('reportWeeklyChart','Ventas semanales','Comparación diaria con efecto de crecimiento',true)}${chartCard('reportProductsChart','Top productos','Los más vendidos por volumen')}</section><section class="grid grid--2">${chartCard('reportCreditChart','Estado de cuentas por cobrar','Saldo por cliente con animación')}${chartCard('reportInventoryChart','Salud del inventario','Nivel de stock por producto')}</section>`;
}

function settingsPage() {
  return `
  <section class="grid grid--2">
    <section class="panel reveal">
      <div class="panel__head"><div><h3>Datos del negocio</h3><p>Información principal del sistema</p></div></div>
      <div class="settings-box">
        <label>Nombre del negocio<input id="businessName" class="input" value="${db.settings.business}"></label>
        <label>Dirección<input id="businessAddress" class="input" value="${db.settings.address}"></label>
        <div class="settings-actions">
          <button class="primary-btn" data-save-settings>Guardar cambios</button>
          <button class="ghost-btn" data-export>Descargar respaldo JSON</button>
          <label class="ghost-btn" for="backupImportFile">Restaurar respaldo JSON</label>
          <input id="backupImportFile" type="file" accept=".json,application/json" hidden>
        </div>
        <div class="backup-tools">
          <div><b>Copias seguras de la base SQLite</b><p id="serverBackupStatus" class="client-footnote">Consultando estado de las copias…</p></div>
          <button class="ghost-btn" type="button" data-server-backup>Crear copia segura SQLite</button>
        </div>
        <p class="client-footnote">La restauración reemplaza los datos actuales. Descarga primero un respaldo JSON y conserva las copias SQLite en la carpeta data/backups.</p>
      </div>
    </section>
    <section class="panel reveal">
      <div class="panel__head"><div><h3>Seguridad y almacenamiento</h3><p>Cuenta de propietario y base de datos central</p></div><span class="pill">Protegido</span></div>
      <div class="settings-box">
        <div class="stat-line"><span>Registros de ventas</span><b>${db.sales.length}</b></div>
        <div class="stat-line"><span>Pagos</span><b>${db.payments.length}</b></div>
        <div class="stat-line"><span>Clientes</span><b>${db.clients.length}</b></div>
        <div class="stat-line"><span>Productos</span><b>${db.products.length}</b></div>
        <div class="stat-line"><span>Compras</span><b>${db.purchases.length}</b></div>
        <div class="stat-line"><span>Movimientos de stock</span><b>${db.stockMovements.length}</b></div>
        <div class="stat-line"><span>Gastos registrados</span><b>${db.expenses.length}</b></div><div class="stat-line"><span>Devoluciones y anulaciones</span><b>${(db.returns||[]).length+(db.voids||[]).length}</b></div><div class="stat-line"><span>Base de datos</span><b>SQLite central</b></div><div class="stat-line"><span>Sesión propietaria</span><b>${escapeHtml(currentOwner||"—")}</b></div><p class="client-footnote">La información se sincroniza con la base SQLite del equipo que ejecuta el servidor. Conserva la carpeta data y realiza respaldos periódicos.</p>
        <button class="danger-btn" data-reset>Restablecer demo</button>
      </div>
    </section>
  </section>`;
}

function render() {
  disposeCharts();
  document.documentElement.dataset.theme = db.settings.theme;
  $('#app').innerHTML = renderShell();
  bindInputs();
  initReveal();
  initCountUp();
  initTilt();
  initTypewriter();
  initCharts();
  if(state.page==='ajustes'&&remoteAuthenticated)refreshServerBackupStatus();
}

function bindInputs() {
  const search = $('#searchProducts');
  const category = $('#categoryProducts');
  const saleClient = $('#saleClient');
  if (search) search.addEventListener('input', e => { state.filter = e.target.value; render(); });
  if (category) category.addEventListener('change', e => { state.category = e.target.value; render(); });
  if (saleClient) saleClient.addEventListener('change', e => { state.selectedClient = e.target.value; });
  const backupInput=$('#backupImportFile');
  if(backupInput)backupInput.addEventListener('change',async e=>{const file=e.target.files?.[0];await restoreBackupFile(file);e.target.value='';});
  const method=$('#paymentMethod');
  if(method)method.addEventListener('change',e=>{state.paymentMethod=e.target.value;});
  const historySearch=$('#historySearch');
  if(historySearch)historySearch.addEventListener('input',e=>{const at=e.target.selectionStart;state.historySearch=e.target.value;render();const next=$('#historySearch');if(next){next.focus();next.setSelectionRange(at,at);}});
  const historyMode=$('#historyMode');
  if(historyMode)historyMode.addEventListener('change',e=>{state.historyMode=e.target.value;render();});
  const historyPeriod=$('#historyPeriod');
  if(historyPeriod)historyPeriod.addEventListener('change',e=>{state.historyPeriod=e.target.value;render();});
  const paymentForm = $('#paymentForm');
  if (paymentForm) paymentForm.addEventListener('submit', e => { e.preventDefault(); confirmPayment(); });
  const returnForm=$('#returnForm');
  if(returnForm) returnForm.addEventListener('submit',e=>{e.preventDefault();saveReturn(new FormData(returnForm));});
  const expenseForm=$('#expenseForm');
  if(expenseForm) expenseForm.addEventListener('submit',e=>{e.preventDefault();saveExpense(new FormData(expenseForm));});
  const cashCloseForm=$('#cashCloseForm');
  if(cashCloseForm) cashCloseForm.addEventListener('submit',e=>{e.preventDefault();saveCashClose(new FormData(cashCloseForm));});
  const purchaseForm=$('#purchaseForm');
  if(purchaseForm) purchaseForm.addEventListener('submit',e=>{e.preventDefault();savePurchase(new FormData(purchaseForm));});
  const movementForm=$('#movementForm');
  if(movementForm) movementForm.addEventListener('submit',e=>{e.preventDefault();saveMovement(new FormData(movementForm));});
  const appearanceSelect = $('#appearanceSelect');
  if (appearanceSelect) appearanceSelect.addEventListener('change', e => { setTheme(e.target.value); });
}

function notify(text) {
  const el = $('#toast');
  if (!el) return;
  el.textContent = text;
  el.classList.remove('hidden');
  clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(() => el.classList.add('hidden'), 2600);
}

function addToCart(id) {
  const p = getProduct(id);
  if (!p || p.stock <= 0) return notify('Ese producto no tiene stock disponible.');
  const item = state.cart.find(i => i.id === id);
  if (item) {
    if (item.qty + 1 > p.stock) return notify('No puedes superar el stock disponible.');
    item.qty += 1;
  } else {
    state.cart.push({ id: p.id, name: p.name, price: p.price, qty: 1, unit: p.unit });
  }
  render();
  notify(`${p.name} añadido al carrito.`);
  animateCartArrival(p);
}

function changeQty(id, delta) {
  const item = state.cart.find(i => i.id === id);
  const p = getProduct(id);
  if (!item || !p) return;
  item.qty += delta;
  if (item.qty <= 0) state.cart = state.cart.filter(i => i.id !== id);
  if (item.qty > p.stock) item.qty = p.stock;
  render();
}

function removeCart(id) {
  state.cart = state.cart.filter(i => i.id !== id);
  render();
}

function saveSale() {
  if (!state.cart.length) return notify('Agrega productos antes de guardar la venta.');
  if (state.saleMode === 'credito' && (!state.selectedClient || !db.clients.some(c => c.id === state.selectedClient))) return notify('Selecciona un cliente válido para registrar el fiado.');
  const total = +state.cart.reduce((a, item) => a + item.qty * item.price, 0).toFixed(2);
  for (const item of state.cart) {
    const p = getProduct(item.id);
    if (!p || item.qty > p.stock) return notify(`Stock insuficiente para ${item.name}.`);
  }
  state.cart.forEach(item => {
    const p = getProduct(item.id);
    p.stock = +(p.stock - item.qty).toFixed(2);
    recordStockMovement(item.id, 'salida', item.qty, `Venta ${state.saleMode === 'credito' ? 'fiada' : 'al contado'}`, 'sale');
  });
  const saleId=uid();
  db.sales.push({
    id: saleId,
    date: new Date().toISOString(),
    mode: state.saleMode,
    paymentMethod: state.saleMode==='contado'?state.paymentMethod:null,
    clientId: state.selectedClient || null,
    items: state.cart.map(i => ({ productId: i.id, qty: i.qty, price: i.price, cost: Number(getProduct(i.id)?.cost || 0), subtotal: +(i.qty * i.price).toFixed(2) })),
    total
  });
  save();
  const saleClientName = state.selectedClient ? clientName(state.selectedClient) : 'Cliente general';
  state.saleSuccess = { id:saleId, total, mode: state.saleMode, client: saleClientName };
  clearTimeout(state.saleFxTimer);
  // La confirmación permanece visible hasta que el usuario decida continuar o imprimir.
  state.cart = [];
  state.selectedClient = '';
  state.saleMode = 'contado';
  render();
  notify('Venta registrada correctamente.');
}

function animateCartArrival(product) {
  const cart=$('.cart-side');
  const target=cart?.getBoundingClientRect();
  if(!target || window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const flight=document.createElement('div');
  flight.className='cart-fly';
  flight.innerHTML=`<img src="${escapeHtml(product.image)}" alt="">`;
  document.body.appendChild(flight);
  const startX=Math.min(window.innerWidth*.58,window.innerWidth-90);
  const startY=Math.min(window.innerHeight*.42,window.innerHeight-90);
  const dx=Math.min(window.innerWidth-65, target.left+target.width/2)-startX;
  const dy=Math.min(window.innerHeight-65, target.top+100)-startY;
  flight.style.left=`${startX}px`;flight.style.top=`${startY}px`;
  flight.animate([{transform:'translate(0,0) scale(1)',opacity:1},{transform:`translate(${dx*.48}px,${dy*.25-60}px) scale(.8)`,opacity:1,offset:.5},{transform:`translate(${dx}px,${dy}px) scale(.25)`,opacity:0}],{duration:720,easing:'cubic-bezier(.22,.8,.22,1)'}).onfinish=()=>flight.remove();
  setTimeout(()=>flight.remove(),850);
}
function printSale(id) {
  const sale=db.sales.find(s=>s.id===id);
  if(!sale)return notify('No se encontró la venta.');
  const receiptWindow=window.open('','_blank','width=440,height=680');
  if(!receiptWindow){notify('Habilita las ventanas emergentes para imprimir.');return;}
  const rows=(sale.items||[]).map(it=>{
    const product=getProduct(it.productId);
    return `<tr><td>${escapeHtml(product?.name||'Producto')}</td><td style="text-align:center">${Number(it.qty)}</td><td style="text-align:right">${money(it.subtotal)}</td></tr>`;
  }).join('');
  receiptWindow.document.open();
  receiptWindow.document.write(`<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Ticket Xiomarita</title><style>body{font-family:Arial,sans-serif;max-width:330px;margin:30px auto;color:#1d293b;font-size:13px}h1{text-align:center;margin:0;font-size:22px}p{text-align:center;font-size:12px}table{width:100%;border-collapse:collapse;margin-top:20px}th,td{padding:8px 2px;border-bottom:1px dashed #aaa;text-align:left} .total{text-align:right;font-size:19px;margin-top:18px;font-weight:700}.notice{font-size:11px;margin-top:25px}button{display:block;margin:24px auto;padding:10px 16px;border:0;border-radius:10px;background:#087b72;color:white;cursor:pointer}@media print{button{display:none}}</style></head><body><h1>${escapeHtml(db.settings.business||'Xiomarita')}</h1><p>${escapeHtml(db.settings.address||'Trujillo, Perú')}<br>COMPROBANTE INTERNO · NO TRIBUTARIO</p><p>Fecha: ${escapeHtml(longDate(sale.date))}<br>Operación: ${escapeHtml(sale.id.slice(-10))}<br>Cliente: ${escapeHtml(sale.clientId?clientName(sale.clientId):'Cliente general')}<br>Tipo: ${escapeHtml(sale.mode==='credito'?'Fiado':'Contado')}<br>Método: ${escapeHtml(paymentLabel(sale))}</p><table><thead><tr><th>Producto</th><th>Cant.</th><th>Importe</th></tr></thead><tbody>${rows}</tbody></table><div class="total">TOTAL: ${money(sale.total)}</div><p class="notice">Documento de control interno. No es boleta ni factura electrónica.</p><button onclick="window.print()">Imprimir / Guardar PDF</button></body></html>`);
  receiptWindow.document.close();
}
function restockProduct(id) {
  const p = getProduct(id);
  if (!p) return;
  const qty = Number(prompt(`¿Cuánto stock deseas agregar a "${p.name}"?`, '10'));
  if (!Number.isFinite(qty) || qty <= 0) return notify('Ingresa una cantidad válida mayor que cero.');
  p.stock = +(p.stock + qty).toFixed(2);
  recordStockMovement(id, 'entrada', qty, 'Reposición manual', 'restock');
  save();
  notify(`Se agregaron ${qty} ${p.unit} a ${p.name}.`)
  render();
}

function uploadPhoto(productId) {
  const input = $('#productPhotoInput');
  if (!input) return;
  input.value = '';
  input.onchange = () => {
    const file = input.files?.[0];
    if (!file) return;
    if (!['image/jpeg','image/png','image/webp'].includes(file.type)) return notify('Usa una foto JPG, PNG o WebP.');
    if (file.size > 6 * 1024 * 1024) return notify('Elige una fotografía de menos de 6 MB.');
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const canvas = document.createElement('canvas');
        const scale = Math.min(1, 640 / Math.max(img.width, img.height));
        canvas.width = Math.max(1, Math.round(img.width * scale));
        canvas.height = Math.max(1, Math.round(img.height * scale));
        canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
        const p = getProduct(productId);
        if (!p) return;
        const previousImage = p.image;
        p.image = canvas.toDataURL('image/jpeg', 0.72);
        try { save(); render(); notify('Fotografía del producto actualizada.'); }
        catch { p.image = previousImage; notify('El navegador no tiene espacio para guardar más fotos.'); }
      };
      img.onerror = () => notify('No se pudo leer la imagen.');
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  };
  input.click();
}

function registerPayment(clientId) {
  const client = db.clients.find(c => c.id === clientId);
  if (!client || debtFor(clientId) <= 0) return notify('Este cliente no tiene deuda pendiente.');
  state.pendingPaymentClient = clientId;
  render();
  requestAnimationFrame(() => $('#paymentAmount')?.focus());
}

function confirmPayment() {
  const clientId = state.pendingPaymentClient;
  const debt = debtFor(clientId);
  const amount = Number($('#paymentAmount')?.value);
  const method = $('input[name="abonoMethod"]:checked')?.value;
  if (!clientId || !db.clients.some(c => c.id === clientId)) return notify('Cliente no válido.');
  if (!Number.isFinite(amount) || amount <= 0 || Math.round(amount * 100) > Math.round(debt * 100)) return notify('El monto debe ser mayor que cero y no superar la deuda.');
  if (!['efectivo','yape','plin','transferencia'].includes(method)) return notify('Selecciona un método de pago.');
  db.payments.push({id: uid(), date: new Date().toISOString(), clientId, amount: +amount.toFixed(2), method });
  save();
  state.pendingPaymentClient = null;
  render();
  notify(`Abono de ${money(amount)} recibido por ${paymentMethodLabel(method)}.`);
}


function voidSale(saleId){
  const sale=db.sales.find(s=>s.id===saleId);
  if(!sale||sale.status==='anulada')return notify('Esta venta ya está anulada o no existe.');
  if((db.returns||[]).some(r=>r.saleId===saleId))return notify('Esta venta ya tiene devoluciones parciales. Registra la devolución del saldo restante en lugar de anularla completa.');
  if(sale.mode==='credito' && db.payments.some(p=>p.clientId===sale.clientId))return notify('No se puede anular automáticamente: el cliente tiene abonos registrados y no están vinculados a una venta específica. Gestiona una devolución parcial.');
  if(!confirm(`¿Anular la venta ${saleId} por ${money(sale.total)}? Se revertirá el stock${sale.mode==='contado'?' y se registrará un reembolso por el mismo método de pago':''}.`))return;
  const method=sale.mode==='contado'?(sale.paymentMethod||'efectivo'):'ajuste_credito';
  sale.status='anulada';sale.voidedAt=new Date().toISOString();
  (sale.items||[]).forEach(item=>{const product=getProduct(item.productId);if(product){product.stock=+(Number(product.stock||0)+Number(item.qty||0)).toFixed(2);recordStockMovement(product.id,'entrada',item.qty,`Anulación de venta ${saleId}`,'void');}});
  db.voids||=[];db.voids.push({id:uid(),saleId,date:new Date().toISOString(),clientName:sale.clientId?clientName(sale.clientId):'Cliente general',clientId:sale.clientId||null,amount:Number(sale.total||0),method,saleMode:sale.mode});
  save();render();notify('Venta anulada y movimientos revertidos.');
}

function saveReturn(form){
  const [saleId,rawIndex]=String(form.get('saleLine')||'').split('::'),itemIndex=Number(rawIndex),sale=db.sales.find(s=>s.id===saleId),item=sale?.items?.[itemIndex];
  const qty=Number(form.get('qty'));let method=String(form.get('method')||'efectivo');const reason=String(form.get('reason')||'').trim();
  if(!sale||!item||!Number.isInteger(itemIndex)||sale.status==='anulada')return notify('Selecciona una línea de venta válida y activa.');
  const remaining=remainingReturnQty(sale,itemIndex);if(!Number.isFinite(qty)||qty<=0||qty>remaining+1e-8)return notify(`La cantidad debe ser mayor que cero y no superar ${formatQty(remaining)}.`);
  if(sale.mode==='credito')method='ajuste_credito';
  if((sale.mode==='contado'&&!['efectivo','yape','plin','transferencia'].includes(method))||!reason)return notify('Completa un método de reembolso válido y el motivo.');
  const product=getProduct(item.productId),restock=form.get('restock')==='on',amount=+(qty*Number(item.price||0)).toFixed(2);db.returns||=[];
  db.returns.push({id:uid(),date:new Date().toISOString(),saleId,clientId:sale.clientId||null,clientName:sale.clientId?clientName(sale.clientId):'Cliente general',itemIndex,productId:item.productId,productName:product?.name||'Producto',qty:+qty.toFixed(2),unitPrice:Number(item.price||0),amount,method,reason,restock});
  if(restock&&product){product.stock=+(Number(product.stock||0)+qty).toFixed(2);recordStockMovement(product.id,'entrada',qty,`Devolución de venta ${saleId} · ${reason}`,'return');}
  save();render();notify(`Devolución registrada por ${money(amount)}.`);
}

function saveExpense(form) {
  const description=String(form.get('description')||'').trim();
  const amount=Number(form.get('amount'));
  const method=String(form.get('method')||'efectivo');
  if(!description || !Number.isFinite(amount) || amount<=0) return notify('Completa el concepto y un importe válido.');
  db.expenses.push({id:uid(),date:new Date().toISOString(),description,category:String(form.get('category')||'Operativo'),amount:+amount.toFixed(2),method});
  save();render();notify(`Gasto registrado por ${paymentMethodLabel(method)}.`);
}
function saveCashClose(form) {
  const openingCash=Number(form.get('openingCash'));
  const countedCash=Number(form.get('countedCash'));
  if(!Number.isFinite(openingCash)||openingCash<0||!Number.isFinite(countedCash)||countedCash<0) return notify('Ingresa importes válidos para el cierre.');
  const totals=cashTotalsToday();
  const record={id:totals.closure?.id||uid(),day:new Date().toDateString(),date:new Date().toISOString(),openingCash:+openingCash.toFixed(2),countedCash:+countedCash.toFixed(2),expectedCash:+(openingCash+totals.cashSales+totals.cashPayments-totals.cashExpenses-totals.cashRefunds).toFixed(2),cashSales:totals.cashSales,cashPayments:totals.cashPayments,cashExpenses:totals.cashExpenses,cashRefunds:totals.cashRefunds};
  const idx=db.cashClosings.findIndex(x=>x.day===record.day);
  if(idx>=0)db.cashClosings[idx]=record;else db.cashClosings.push(record);
  save();render();notify(`Cierre guardado. Diferencia: ${money(record.countedCash-record.expectedCash)}.`);
}
function savePurchase(form) {
  const supplierName=String(form.get('supplier')||'').trim();
  const productId=String(form.get('productId')||'');
  const qty=Number(form.get('qty'));
  const unitCost=Number(form.get('unitCost'));
  const product=getProduct(productId);
  if(!supplierName||!product||!Number.isFinite(qty)||qty<=0||!Number.isFinite(unitCost)||unitCost<=0) return notify('Revisa proveedor, producto, cantidad y costo.');
  let supplier=db.suppliers.find(s=>s.name.toLowerCase()===supplierName.toLowerCase());
  const supplierPhone=String(form.get('supplierPhone')||'').trim();
  if(!supplier){supplier={id:uid(),name:supplierName,phone:supplierPhone};db.suppliers.push(supplier);} else if(supplierPhone){supplier.phone=supplierPhone;}
  const oldStock=Number(product.stock||0),oldCost=Number(product.cost||0),newStock=oldStock+qty;
  product.cost=+(((oldStock*oldCost)+(qty*unitCost))/newStock).toFixed(2);
  product.stock=+newStock.toFixed(2);
  const purchase={id:uid(),date:new Date().toISOString(),supplierId:supplier.id,productId,qty:+qty.toFixed(2),unitCost:+unitCost.toFixed(2),total:+(qty*unitCost).toFixed(2),note:String(form.get('note')||'').trim()};
  db.purchases.push(purchase);
  recordStockMovement(productId,'entrada',qty,`Compra a ${supplier.name}${purchase.note?` · ${purchase.note}`:''}`,'purchase');
  save();render();notify('Compra registrada: inventario y costo promedio actualizados.');
}
function saveMovement(form) {
  const productId=String(form.get('productId')||''),type=String(form.get('type')||''),qty=Number(form.get('qty')),note=String(form.get('note')||'').trim();
  const product=getProduct(productId);
  if(!product||!['entrada','salida','merma'].includes(type)||!Number.isFinite(qty)||qty<=0||!note) return notify('Completa todos los datos del movimiento.');
  if(type==='entrada') product.stock=+(Number(product.stock)+qty).toFixed(2);
  else { if(qty>Number(product.stock)) return notify('La cantidad supera el stock disponible.'); product.stock=+(Number(product.stock)-qty).toFixed(2); }
  recordStockMovement(productId,type,qty,note,'manual');
  save();render();notify('Movimiento de inventario registrado.');
}

function addClient() {
  const name = prompt('Nombre del nuevo cliente:');
  if (!name?.trim()) return;
  const phone = prompt('Teléfono del cliente:', '') || '';
  const note = prompt('Nota breve:', '') || '';
  const created = { id: uid(), name: name.trim(), phone: phone.trim(), note: note.trim() };
  db.clients.push(created);
  if (state.page === 'ventas') state.selectedClient = created.id;
  save();
  notify('Cliente agregado correctamente.');
  render();
}


function reportRows(){
  const activeSales=(db.sales||[]).filter(s=>s&&s.status!=='anulada');
  const returns=(db.returns||[]), voids=(db.voids||[]), expenses=(db.expenses||[]), payments=(db.payments||[]);
  const productById=new Map((db.products||[]).map(p=>[p.id,p]));
  const returnedByLine=new Map();
  returns.forEach(r=>{
    const key=`${r.saleId}::${Number(r.itemIndex)}`;
    const current=returnedByLine.get(key)||{qty:0,restockedQty:0,amount:0};
    current.qty+=Number(r.qty||0);
    if(r.restock)current.restockedQty+=Number(r.qty||0);
    current.amount+=Number(r.amount||0);
    returnedByLine.set(key,current);
  });
  const sales=activeSales.map(s=>({
    ID:s.id,Fecha:longDate(s.date),Cliente:s.clientId?clientName(s.clientId):'Cliente general',
    Tipo:s.mode==='credito'?'Fiado':'Contado',
    Metodo:s.mode==='credito'?'No aplica (fiado)':(s.paymentMethod?paymentMethodLabel(s.paymentMethod):'No registrado'),
    Lineas:(s.items||[]).length,
    Total:Number(s.total||0)
  }));
  const detailSales=[];
  let missingCostLines=0, estimatedFallbackCost=0;
  activeSales.forEach(s=>(s.items||[]).forEach((it,index)=>{
    const p=productById.get(it.productId),ret=returnedByLine.get(`${s.id}::${index}`)||{qty:0,restockedQty:0,amount:0};
    const qty=Number(it.qty||0),unitPrice=Number(it.price||0);
    const hasStoredCost=it.cost!==undefined&&it.cost!==null&&it.cost!==''&&Number.isFinite(Number(it.cost))&&Number(it.cost)>=0;
    const unitCost=hasStoredCost?Number(it.cost):Number(p?.cost||0);
    if(!hasStoredCost){missingCostLines++;estimatedFallbackCost+=Math.max(0,qty-Number(ret.restockedQty||0))*unitCost;}
    const gross=Number(it.subtotal??(qty*unitPrice));
    const netRevenue=+(gross-Number(ret.amount||0)).toFixed(2);
    const recognizedCost=+(Math.max(0,qty-Number(ret.restockedQty||0))*unitCost).toFixed(2);
    detailSales.push({
      'ID venta':s.id,Fecha:longDate(s.date),Cliente:s.clientId?clientName(s.clientId):'Cliente general',
      Producto:p?.name||'Producto no disponible',Categoria:p?.category||'—',
      Cantidad:qty,'Unidades devueltas':Number(ret.qty||0),'Unidades netas':Math.max(0,qty-Number(ret.qty||0)),
      'Precio unitario':unitPrice,'Venta bruta':gross,Reembolso:Number(ret.amount||0),
      'Venta neta':netRevenue,'Costo unitario':unitCost,'Costo reconocido':recognizedCost,
      'Utilidad bruta estimada':+(netRevenue-recognizedCost).toFixed(2),
      'Origen del costo':hasStoredCost?'Costo guardado en venta':'Costo actual referencial'
    });
  }));
  const returnRows=returns.map(r=>({
    ID:r.id,'ID venta':r.saleId,Fecha:longDate(r.date),Cliente:r.clientName||'Cliente general',
    Producto:r.productName||productById.get(r.productId)?.name||'Producto',
    Cantidad:Number(r.qty||0),'Precio unitario':Number(r.unitPrice||0),
    Reembolso:Number(r.amount||0),Metodo:paymentMethodLabel(r.method),
    Motivo:r.reason||'Sin motivo indicado',Inventario:r.restock?'Reincorporado':'No reincorporado'
  }));
  const voidRows=voids.map(v=>({
    ID:v.id,Fecha:longDate(v.date),Cliente:v.clientName||'Cliente general',
    'ID venta':v.saleId||'—','Importe revertido':Number(v.amount||0),
    Metodo:paymentMethodLabel(v.method),Tipo:v.saleMode==='credito'?'Fiado':'Contado'
  }));
  const inventory=(db.products||[]).map(p=>({
    ID:p.id,Producto:p.name,Categoria:p.category,Stock:Number(p.stock||0),Unidad:p.unit,
    Costo:Number(p.cost||0),Precio:Number(p.price||0),'Stock mínimo':Number(p.min||0),
    'Valor inventario':+(Number(p.stock||0)*Number(p.cost||0)).toFixed(2),
    Estado:Number(p.stock||0)<=Number(p.min||0)?'Reponer':'Disponible'
  }));
  const clientRows=(db.clients||[]).map(c=>{
    const clientSales=activeSales.filter(s=>s.mode==='credito'&&s.clientId===c.id);
    const clientPayments=payments.filter(p=>p.clientId===c.id);
    const clientReturns=returns.filter(r=>r.clientId===c.id&&db.sales.find(s=>s.id===r.saleId)?.mode==='credito');
    return {
      Cliente:c.name,Telefono:c.phone||'—',
      'Compras fiadas':+clientSales.reduce((n,s)=>n+Number(s.total||0),0).toFixed(2),
      Abonos:+clientPayments.reduce((n,p)=>n+Number(p.amount||0),0).toFixed(2),
      'Devoluciones fiadas':+clientReturns.reduce((n,r)=>n+Number(r.amount||0),0).toFixed(2),
      Deuda:debtFor(c.id)
    };
  });
  const paymentRows=payments.map(p=>({
    ID:p.id,Fecha:longDate(p.date),Cliente:clientName(p.clientId),
    Metodo:paymentMethodLabel(p.method),Importe:Number(p.amount||0)
  }));
  const expenseRows=expenses.map(x=>({
    ID:x.id,Fecha:longDate(x.date),Concepto:x.description||'Gasto',
    Categoria:x.category||'Sin categoría',Metodo:paymentMethodLabel(x.method),
    Importe:Number(x.amount||0)
  }));
  const stockRows=(db.stockMovements||[]).map(m=>({
    ID:m.id,Fecha:longDate(m.date),Producto:productById.get(m.productId)?.name||'Producto',
    Tipo:m.type==='entrada'?'Entrada':m.type==='salida'?'Salida':m.type==='merma'?'Merma':'Ajuste',
    Cantidad:Number(m.qty||0),'Stock resultante':Number(m.stockAfter||0),
    Referencia:m.reference||'Manual',Motivo:m.note||'—'
  }));
  const cashMethods=['efectivo','yape','plin','transferencia','no_registrado'];
  const cashMap=Object.fromEntries(cashMethods.map(m=>[m,{sales:0,payments:0,expenses:0,refunds:0,voids:0}]));
  const methodKey=m=>cashMethods.includes(m)?m:'no_registrado';
  activeSales.filter(s=>s.mode==='contado').forEach(s=>cashMap[methodKey(s.paymentMethod)].sales+=Number(s.total||0));
  payments.forEach(p=>cashMap[methodKey(p.method)].payments+=Number(p.amount||0));
  expenses.forEach(x=>cashMap[methodKey(x.method)].expenses+=Number(x.amount||0));
  returns.filter(r=>r.method!=='ajuste_credito').forEach(r=>cashMap[methodKey(r.method)].refunds+=Number(r.amount||0));
  voids.filter(v=>v.method!=='ajuste_credito').forEach(v=>cashMap[methodKey(v.method)].voids+=Number(v.amount||0));
  const cashByMethod=cashMethods.map(m=>{
    const x=cashMap[m];
    return {
      Metodo:m==='no_registrado'?'No registrado':paymentMethodLabel(m),
      'Ventas al contado':+x.sales.toFixed(2),Abonos:+x.payments.toFixed(2),
      Gastos:+x.expenses.toFixed(2),Reembolsos:+x.refunds.toFixed(2),
      Anulaciones:+x.voids.toFixed(2),
      'Saldo neto':+(x.sales+x.payments-x.expenses-x.refunds-x.voids).toFixed(2)
    };
  });
  const movementRows=[];
  activeSales.forEach(s=>movementRows.push({
    ID:s.id,Fecha:longDate(s.date),Tipo:s.mode==='credito'?'Venta fiada':'Venta al contado',
    Referencia:s.id,Cliente:s.clientId?clientName(s.clientId):'Cliente general',
    Metodo:s.mode==='credito'?'No aplica (fiado)':(s.paymentMethod?paymentMethodLabel(s.paymentMethod):'No registrado'),
    Importe:Number(s.total||0),'Impacto en caja':s.mode==='credito'?0:Number(s.total||0),
    Nota:s.mode==='credito'?'Aumenta cuentas por cobrar':'Ingreso de venta'
  }));
  payments.forEach(p=>movementRows.push({
    ID:p.id,Fecha:longDate(p.date),Tipo:'Abono de fiado',Referencia:p.id,Cliente:clientName(p.clientId),
    Metodo:paymentMethodLabel(p.method),Importe:Number(p.amount||0),'Impacto en caja':Number(p.amount||0),Nota:'Cobro de deuda'
  }));
  expenses.forEach(x=>movementRows.push({
    ID:x.id,Fecha:longDate(x.date),Tipo:'Gasto',Referencia:x.id,Cliente:'—',
    Metodo:paymentMethodLabel(x.method),Importe:Number(x.amount||0),'Impacto en caja':-Number(x.amount||0),Nota:x.description||'Gasto'
  }));
  returns.forEach(r=>movementRows.push({
    ID:r.id,Fecha:longDate(r.date),Tipo:r.method==='ajuste_credito'?'Devolución / ajuste de deuda':'Reembolso por devolución',
    Referencia:r.saleId||r.id,Cliente:r.clientName||'Cliente general',
    Metodo:paymentMethodLabel(r.method),Importe:Number(r.amount||0),
    'Impacto en caja':r.method==='ajuste_credito'?0:-Number(r.amount||0),
    Nota:`${r.productName||'Producto'} · ${r.reason||'Sin motivo'}`
  }));
  voids.forEach(v=>movementRows.push({
    ID:v.id,Fecha:longDate(v.date),Tipo:'Anulación de venta',Referencia:v.saleId||v.id,
    Cliente:v.clientName||'Cliente general',Metodo:paymentMethodLabel(v.method),
    Importe:Number(v.amount||0),'Impacto en caja':v.method==='ajuste_credito'?0:-Number(v.amount||0),
    Nota:'Venta anulada y stock revertido'
  }));
  // Se conserva el orden por tipo de registro; las fechas se muestran en cada fila.
  const productProfit=(db.products||[]).map(p=>{
    let sold=0,returned=0,restocked=0,revenue=0,refund=0,cost=0;
    activeSales.forEach(s=>(s.items||[]).forEach((it,index)=>{
      if(it.productId!==p.id)return;
      const ret=returnedByLine.get(`${s.id}::${index}`)||{qty:0,restockedQty:0,amount:0};
      const qty=Number(it.qty||0),storedCost=Number(it.cost),unitCost=it.cost!==undefined&&it.cost!==null&&Number.isFinite(storedCost)?storedCost:Number(p.cost||0);
      sold+=qty;returned+=Number(ret.qty||0);restocked+=Number(ret.restockedQty||0);
      revenue+=Number(it.subtotal??qty*Number(it.price||0));refund+=Number(ret.amount||0);
      cost+=Math.max(0,qty-Number(ret.restockedQty||0))*unitCost;
    }));
    const netRevenue=+(revenue-refund).toFixed(2),profit=+(netRevenue-cost).toFixed(2);
    return {
      Producto:p.name,'Unidades vendidas':sold,'Unidades devueltas':returned,
      'Unidades netas':Math.max(0,sold-returned),'Venta neta':netRevenue,
      'Costo reconocido':+cost.toFixed(2),'Utilidad bruta estimada':profit,
      'Margen estimado':netRevenue>0?profit/netRevenue:0
    };
  }).filter(p=>p['Unidades vendidas']>0||p['Unidades devueltas']>0);
  const revenue=activeSales.reduce((n,s)=>n+Number(s.total||0),0);
  const refundTotal=returns.reduce((n,r)=>n+Number(r.amount||0),0);
  const netRevenue=+(revenue-refundTotal).toFixed(2);
  const cogs=+detailSales.reduce((n,x)=>n+Number(x['Costo reconocido']||0),0).toFixed(2);
  const expenseTotal=expenses.reduce((n,x)=>n+Number(x.amount||0),0);
  const receivables=clientRows.reduce((n,c)=>n+Number(c.Deuda||0),0);
  const inventoryValue=inventory.reduce((n,p)=>n+Number(p['Valor inventario']||0),0);
  const cashIn=activeSales.filter(s=>s.mode==='contado').reduce((n,s)=>n+Number(s.total||0),0)+payments.reduce((n,p)=>n+Number(p.amount||0),0);
  const cashOut=expenseTotal+returns.filter(r=>r.method!=='ajuste_credito').reduce((n,r)=>n+Number(r.amount||0),0)+voids.filter(v=>v.method!=='ajuste_credito').reduce((n,v)=>n+Number(v.amount||0),0);
  const missingPaymentMethods=activeSales.filter(s=>s.mode==='contado'&&!s.paymentMethod).length;
  const trendMap=new Map();
  const dayKey=value=>{const d=new Date(value);return Number.isNaN(d.getTime())?'Fecha no válida':d.toISOString().slice(0,10);};
  activeSales.forEach(s=>{const k=dayKey(s.date),x=trendMap.get(k)||{Fecha:k,Ventas_brutas:0,Devoluciones:0};x.Ventas_brutas+=Number(s.total||0);trendMap.set(k,x);});
  returns.forEach(ret=>{const k=dayKey(ret.date),x=trendMap.get(k)||{Fecha:k,Ventas_brutas:0,Devoluciones:0};x.Devoluciones+=Number(ret.amount||0);trendMap.set(k,x);});
  const dailySales=[...trendMap.values()].sort((a,b)=>a.Fecha.localeCompare(b.Fecha)).map(x=>({
    Fecha:x.Fecha,'Ventas brutas':+x.Ventas_brutas.toFixed(2),Devoluciones:+x.Devoluciones.toFixed(2),
    'Ventas netas':+(x.Ventas_brutas-x.Devoluciones).toFixed(2)
  }));
  const topProducts=productProfit.slice().sort((a,b)=>b['Unidades vendidas']-a['Unidades vendidas']);
  const summary=[
    {Indicador:'Ventas brutas',Valor:revenue},
    {Indicador:'Devoluciones y ajustes',Valor:refundTotal},
    {Indicador:'Ventas netas',Valor:netRevenue},
    {Indicador:'Gastos registrados',Valor:expenseTotal},
    {Indicador:'Costo de ventas reconocido',Valor:cogs},
    {Indicador:'Utilidad bruta estimada',Valor:+(netRevenue-cogs).toFixed(2)},
    {Indicador:'Resultado operativo estimado',Valor:+(netRevenue-cogs-expenseTotal).toFixed(2)},
    {Indicador:'Valor de inventario',Valor:inventoryValue},
    {Indicador:'Cuentas por cobrar',Valor:receivables},
    {Indicador:'Ingresos cobrados',Valor:cashIn},
    {Indicador:'Salidas de caja',Valor:cashOut},
    {Indicador:'Saldo operativo estimado',Valor:+(cashIn-cashOut).toFixed(2)},
    {Indicador:'Operaciones de venta',Valor:activeSales.length},
    {Indicador:'Devoluciones registradas',Valor:returns.length},
    {Indicador:'Anulaciones registradas',Valor:voids.length},
    {Indicador:'Ventas sin método de pago registrado',Valor:missingPaymentMethods},
    {Indicador:'Líneas sin costo histórico guardado',Valor:missingCostLines},
    {Indicador:'Costo referencial aplicado a líneas históricas',Valor:+estimatedFallbackCost.toFixed(2)}
  ];
  return {sales,detailSales,returns:returnRows,voids:voidRows,inventory,clients:clientRows,payments:paymentRows,expenses:expenseRows,stockMovements:stockRows,cashByMethod,movements:movementRows,profitability:productProfit,dailySales,topProducts,summary,meta:{revenue,refundTotal,netRevenue,cogs,expenseTotal,receivables,inventoryValue,cashIn,cashOut,missingPaymentMethods,missingCostLines,estimatedFallbackCost:+estimatedFallbackCost.toFixed(2)}};
}

function exportReportExcel(){
  const r=reportRows(),wb=XLSX.utils.book_new();
  const navy='10263D',teal='10BFA5',cyan='19BBD4',pale='EAF5F7',white='FFFFFF',ink='18324A',muted='647F98',line='D8E5EC',orange='F59E0B';
  const border={top:{style:'thin',color:{rgb:line}},bottom:{style:'thin',color:{rgb:line}},left:{style:'thin',color:{rgb:line}},right:{style:'thin',color:{rgb:line}}};
  const headerStyle={font:{bold:true,color:{rgb:white},sz:10},fill:{fgColor:{rgb:navy}},alignment:{vertical:'center',horizontal:'center',wrapText:true},border};
  const bodyStyle={font:{color:{rgb:ink},sz:10},alignment:{vertical:'center'},border};
  const moneyFmt='"S/" #,##0.00;[Red]-"S/" #,##0.00';
  const numberFmt='#,##0.00';
  const addSheet=(name,headers,rows,widths,opts={})=>{
    const data=[headers,...rows.map(row=>headers.map(h=>row[h]??''))];
    const ws=XLSX.utils.aoa_to_sheet(data);
    ws['!cols']=widths.map(w=>({wch:w}));
    ws['!rows']=[{hpt:30},...rows.map(()=>({hpt:22}))];
    if(rows.length)ws['!autofilter']={ref:`A1:${XLSX.utils.encode_col(headers.length-1)}${rows.length+1}`};
    const range=XLSX.utils.decode_range(ws['!ref']||'A1');
    for(let c=range.s.c;c<=range.e.c;c++){const cell=ws[XLSX.utils.encode_cell({r:0,c})];if(cell)cell.s=headerStyle;}
    for(let rr=1;rr<=range.e.r;rr++){
      for(let c=0;c<=range.e.c;c++){
        const cell=ws[XLSX.utils.encode_cell({r:rr,c})];if(!cell)continue;
        cell.s={...bodyStyle,fill:{fgColor:{rgb:rr%2===0?'F4F8FA':white}}};
        const h=headers[c];
        if(opts.currency?.includes(h))cell.z=moneyFmt;
        else if(opts.percent?.includes(h))cell.z='0.0%';
        else if(opts.number?.includes(h))cell.z=numberFmt;
        if(opts.center?.includes(h))cell.s.alignment={...cell.s.alignment,horizontal:'center'};
        if(opts.emphasis?.includes(h))cell.s.font={bold:true,color:{rgb:ink},sz:10};
      }
    }
    ws['!sheetViews']=[{showGridLines:false}];
    XLSX.utils.book_append_sheet(wb,ws,name);
    return ws;
  };
  const addTableSheet=addSheet;
  const addFormulaSheet=(name,rows,widths)=>{
    const ws=XLSX.utils.aoa_to_sheet(rows);
    ws['!cols']=widths.map(w=>({wch:w}));
    ws['!sheetViews']=[{showGridLines:false}];
    const range=XLSX.utils.decode_range(ws['!ref']||'A1');
    for(let c=0;c<=range.e.c;c++){const cell=ws[XLSX.utils.encode_cell({r:0,c})];if(cell)cell.s=headerStyle;}
    for(let rr=1;rr<=range.e.r;rr++)for(let c=0;c<=range.e.c;c++){
      const cell=ws[XLSX.utils.encode_cell({r:rr,c})];if(!cell)continue;
      cell.s={...bodyStyle,fill:{fgColor:{rgb:rr%2===0?'F4F8FA':white}}};
      if(c===1&&typeof cell.f==='string')cell.z=rr>=13?numberFmt:moneyFmt;
    }
    XLSX.utils.book_append_sheet(wb,ws,name);
    return ws;
  };
  const business=db.settings?.business||'Tienda Xiomarita';
  const stamp=new Date().toLocaleString('es-PE');
  const dashboard=[
    ['XIOMARITA ANALYTICS PRO','BUSINESS INTELLIGENCE'],
    [business,`Reporte generado: ${stamp}`],
    ['Indicador','Resultado'],
    ['Ventas netas',{f:'Resumen!B4'}],
    ['Utilidad bruta estimada',{f:'Resumen!B7'}],
    ['Resultado operativo estimado',{f:'Resumen!B8'}],
    ['Cuentas por cobrar',{f:'Resumen!B10'}],
    ['Valor del inventario',{f:'Resumen!B9'}],
    ['Saldo operativo estimado',{f:'Resumen!B13'}],
    [],
    ['TOP PRODUCTOS','Unidades vendidas'],
    ...r.topProducts.slice(0,8).map(p=>[p.Producto,p['Unidades vendidas']]),
    [],
    ['NOTA DE CALIDAD DE DATOS'],
    [`Ventas al contado sin método registrado: ${r.meta.missingPaymentMethods}. Los registros históricos no se completan por inferencia.`]
  ];
  const dash=XLSX.utils.aoa_to_sheet(dashboard);
  dash['!cols']=[{wch:38},{wch:28}];dash['!rows']=dashboard.map((_,i)=>({hpt:[0,1,2,10].includes(i)?28:22}));
  for(let rr=0;rr<dashboard.length;rr++)for(let c=0;c<2;c++){
    const cell=dash[XLSX.utils.encode_cell({r:rr,c})];if(!cell)continue;
    cell.s={font:{color:{rgb:ink},sz:11},alignment:{vertical:'center',wrapText:true},border};
    if(rr===0)cell.s={font:{bold:true,color:{rgb:white},sz:16},fill:{fgColor:{rgb:navy}},alignment:{vertical:'center'}};
    else if(rr===2||rr===10||rr===20)cell.s={font:{bold:true,color:{rgb:white},sz:10},fill:{fgColor:{rgb:teal}},alignment:{vertical:'center'}};
    else if(rr>=3&&rr<=8)cell.s={font:{bold:true,color:{rgb:ink},sz:12},fill:{fgColor:{rgb:rr%2?'EAF7F5':'F1F7FA'}},border};
    if(cell.f&&rr>=3&&rr<=8)cell.z=moneyFmt;
  }
  XLSX.utils.book_append_sheet(wb,dash,'Dashboard');
  addFormulaSheet('Resumen',[
    ['Indicador','Valor','Detalle'],
    ['Ventas brutas',{f:'SUM(Ventas!G:G)'},'Ventas activas, antes de devoluciones'],
    ['Devoluciones y ajustes',{f:'SUM(Devoluciones!H:H)'},'Incluye ajustes de deuda y reembolsos'],
    ['Ventas netas',{f:'B2-B3'},'Ventas brutas menos devoluciones'],
    ['Gastos registrados',{f:'SUM(Gastos!F:F)'},'Gastos registrados en el sistema'],
    ['Costo de ventas reconocido',{f:"SUM('Detalle ventas'!N:N)"},'Costo neto de unidades no reincorporadas'],
    ['Utilidad bruta estimada',{f:'B4-B6'},'Ventas netas menos costo reconocido'],
    ['Resultado operativo estimado',{f:'B7-B5'},'Utilidad bruta menos gastos'],
    ['Valor de inventario',{f:'SUM(Inventario!I:I)'},'Stock actual por costo unitario'],
    ['Cuentas por cobrar',{f:'SUM(Clientes!F:F)'},'Saldo pendiente de clientes'],
    ['Ingresos cobrados',{f:"SUM('Caja por metodo'!B:C)"},'Ventas al contado y abonos'],
    ['Salidas de caja',{f:"SUM('Caja por metodo'!D:F)"},'Gastos, reembolsos y anulaciones'],
    ['Saldo operativo estimado',{f:'B11-B12'},'Ingresos cobrados menos salidas'],
    ['Operaciones de venta',{f:'COUNTA(Ventas!A:A)-1'},'Ventas activas exportadas'],
    ['Devoluciones registradas',{f:'COUNTA(Devoluciones!A:A)-1'},'Operaciones de devolución'],
    ['Anulaciones registradas',{f:'COUNTA(Anulaciones!A:A)-1'},'Operaciones anuladas']
  ],[34,20,58]);
  addTableSheet('Ventas',['ID','Fecha','Cliente','Tipo','Metodo','Lineas','Total'],r.sales,[24,24,26,16,22,14,18],{currency:['Total'],number:['Lineas']});
  addTableSheet('Detalle ventas',['ID venta','Fecha','Cliente','Producto','Categoria','Cantidad','Unidades devueltas','Unidades netas','Precio unitario','Venta bruta','Reembolso','Venta neta','Costo unitario','Costo reconocido','Utilidad bruta estimada','Origen del costo'],r.detailSales,[24,23,24,34,23,13,18,15,17,17,15,17,17,18,23,28],{currency:['Precio unitario','Venta bruta','Reembolso','Venta neta','Costo unitario','Costo reconocido','Utilidad bruta estimada'],number:['Cantidad','Unidades devueltas','Unidades netas']});
  addTableSheet('Abonos',['ID','Fecha','Cliente','Metodo','Importe'],r.payments,[24,24,28,22,18],{currency:['Importe']});
  addTableSheet('Devoluciones',['ID','ID venta','Fecha','Cliente','Producto','Cantidad','Precio unitario','Reembolso','Metodo','Motivo','Inventario'],r.returns,[24,24,24,25,34,13,17,17,22,28,20],{currency:['Precio unitario','Reembolso'],number:['Cantidad']});
  addTableSheet('Anulaciones',['ID','Fecha','Cliente','ID venta','Importe revertido','Metodo','Tipo'],r.voids,[24,24,26,24,20,22,16],{currency:['Importe revertido']});
  addTableSheet('Inventario',['ID','Producto','Categoria','Stock','Unidad','Costo','Precio','Stock mínimo','Valor inventario','Estado'],r.inventory,[18,34,24,13,12,15,15,16,19,16],{currency:['Costo','Precio','Valor inventario'],number:['Stock','Stock mínimo']});
  addTableSheet('Clientes',['Cliente','Telefono','Compras fiadas','Abonos','Devoluciones fiadas','Deuda'],r.clients,[28,18,19,17,23,17],{currency:['Compras fiadas','Abonos','Devoluciones fiadas','Deuda']});
  addTableSheet('Gastos',['ID','Fecha','Concepto','Categoria','Metodo','Importe'],r.expenses,[24,24,34,20,22,18],{currency:['Importe']});
  addTableSheet('Caja por metodo',['Metodo','Ventas al contado','Abonos','Gastos','Reembolsos','Anulaciones','Saldo neto'],r.cashByMethod,[23,20,18,18,18,18,18],{currency:['Ventas al contado','Abonos','Gastos','Reembolsos','Anulaciones','Saldo neto']});
  addTableSheet('Movimientos',['ID','Fecha','Tipo','Referencia','Cliente','Metodo','Importe','Impacto en caja','Nota'],r.movements,[24,24,27,24,25,22,17,19,42],{currency:['Importe','Impacto en caja']});
  addTableSheet('Rentabilidad',['Producto','Unidades vendidas','Unidades devueltas','Unidades netas','Venta neta','Costo reconocido','Utilidad bruta estimada','Margen estimado'],r.profitability,[34,18,19,17,18,20,24,18],{currency:['Venta neta','Costo reconocido','Utilidad bruta estimada'],number:['Unidades vendidas','Unidades devueltas','Unidades netas'],percent:['Margen estimado']});
  addTableSheet('Movimientos stock',['ID','Fecha','Producto','Tipo','Cantidad','Stock resultante','Referencia','Motivo'],r.stockMovements,[24,24,34,16,14,18,18,40],{number:['Cantidad','Stock resultante']});
  addTableSheet('Tendencias',['Fecha','Ventas brutas','Devoluciones','Ventas netas'],r.dailySales,[18,20,20,20],{currency:['Ventas brutas','Devoluciones','Ventas netas']});
  addTableSheet('Top productos',['Producto','Unidades vendidas','Unidades devueltas','Unidades netas','Venta neta','Utilidad bruta estimada'],r.topProducts,[34,18,19,17,18,24],{currency:['Venta neta','Utilidad bruta estimada'],number:['Unidades vendidas','Unidades devueltas','Unidades netas']});

  addTableSheet('Notas',['Tema','Detalle'],[
    {Tema:'Métodos históricos',Detalle:`${r.meta.missingPaymentMethods} ventas al contado no contienen método de pago en sus registros originales. Se exportan como "No registrado"; no se inventa un método.`},
    {Tema:'Rentabilidad',Detalle:'La utilidad es estimada. Si una línea histórica no guardó el costo unitario, se usa el costo actual del producto como referencia y se identifica en la hoja Detalle ventas.'},
    {Tema:'Líneas sin costo histórico',Detalle:`${r.meta.missingCostLines} línea(s) no guardaron el costo unitario al momento de la venta. Costo referencial aplicado: ${money(r.meta.estimatedFallbackCost)}.`},
    {Tema:'Devoluciones',Detalle:'Los ajustes de deuda se separan de los reembolsos que afectan caja.'},
    {Tema:'Alcance',Detalle:'El reporte incluye el histórico disponible en la base de datos al momento de exportar.'}
  ],[24,110]);
  wb.Props={Title:'Xiomarita Analytics PRO - Business Intelligence',Subject:'Reporte comercial y financiero',Author:business,Company:business};
  wb.Workbook=wb.Workbook||{};wb.Workbook.CalcPr={calcMode:'auto',fullCalcOnLoad:true,forceFullCalc:true};
  XLSX.writeFile(wb,`Xiomarita_Business_Intelligence_${new Date().toISOString().slice(0,10)}.xlsx`);
  notify('Libro Business Intelligence exportado correctamente.');
}

function exportReportPDF(){
  const r=reportRows(),doc=new jsPDF({unit:'mm',format:'a4'}),W=doc.internal.pageSize.getWidth(),H=doc.internal.pageSize.getHeight();
  const margin=14,contentW=W-margin*2,footerY=H-10,brand=db.settings?.business||'Tienda Xiomarita';
  let y=0,page=1;
  const navy=[16,38,61],teal=[16,191,165],cyan=[25,187,212],ink=[24,50,74],muted=[100,127,152],pale=[239,247,249],line=[218,231,237],white=[255,255,255];
  const drawHeader=(cover=false)=>{
    doc.setFillColor(...navy);doc.rect(0,0,W,cover?43:25,'F');
    doc.setFillColor(...teal);doc.rect(0,cover?40:22,W,3,'F');
    doc.setTextColor(...white);doc.setFont('helvetica','bold');doc.setFontSize(cover?17:11);
    doc.text('XIOMARITA ANALYTICS PRO 2.2',margin,cover?16:16);
    doc.setFont('helvetica','normal');doc.setFontSize(cover?9:7.5);
    doc.text(cover?'BUSINESS INTELLIGENCE · INFORME EJECUTIVO':brand,margin,cover?24:21);
    if(cover){doc.setFont('helvetica','bold');doc.setFontSize(13);doc.text('REPORTE COMERCIAL Y FINANCIERO',margin,34);}
    else {doc.setTextColor(180,205,220);doc.text('REPORTE EJECUTIVO',W-margin,16,{align:'right'});}
    y=cover?52:34;
  };
  const addPage=()=>{doc.addPage();page++;drawHeader(false);};
  const ensure=(h=8)=>{if(y+h>H-18)addPage();};
  const section=(title,subtitle='')=>{
    ensure(subtitle?15:10);doc.setFillColor(...teal);doc.roundedRect(margin,y-4,2.2,8,1,1,'F');
    doc.setTextColor(...ink);doc.setFont('helvetica','bold');doc.setFontSize(11);doc.text(title,margin+6,y+1);
    if(subtitle){doc.setFont('helvetica','normal');doc.setFontSize(7.5);doc.setTextColor(...muted);doc.text(subtitle,margin+6,y+6);}
    y+=subtitle?13:10;
  };
  const drawTable=(title,headers,rows,widths,opts={})=>{
    // Evita que un título quede aislado al final de la página.
    ensure(rows.length?27:24);
    section(title,opts.subtitle||'');
    const total=widths.reduce((a,b)=>a+b,0),colW=widths.map(v=>v/total*contentW);
    const drawHead=()=>{
      ensure(10);doc.setFillColor(...navy);doc.roundedRect(margin,y-5,contentW,8,1,1,'F');
      let x=margin;headers.forEach((h,i)=>{doc.setFont('helvetica','bold');doc.setFontSize(6.8);doc.setTextColor(...white);doc.text(String(h),x+2,y,{maxWidth:colW[i]-4});x+=colW[i];});y+=6;
    };
    if(!rows.length){ensure(10);doc.setFillColor(...pale);doc.roundedRect(margin,y-4,contentW,9,1,1,'F');doc.setFont('helvetica','italic');doc.setFontSize(7.5);doc.setTextColor(...muted);doc.text(opts.empty||'Sin registros para este periodo.',margin+4,y+2);y+=12;return;}
    drawHead();
    rows.forEach((row,index)=>{
      const cells=row.map(v=>String(v??'—'));
      doc.setFont('helvetica','normal');doc.setFontSize(6.6);
      const lines=cells.map((v,i)=>doc.splitTextToSize(v,colW[i]-4));
      const maxLines=Math.max(1,...lines.map(a=>a.length)),rowH=Math.max(7,maxLines*3.2+3);
      if(y+rowH>H-18){addPage();section(title+' · continuación');drawHead();}
      if(index%2===0){doc.setFillColor(...pale);doc.rect(margin,y-4,contentW,rowH,'F');}
      let x=margin;
      cells.forEach((v,i)=>{
        doc.setFont('helvetica',opts.boldCols?.includes(i)?'bold':'normal');
        doc.setFontSize(6.6);doc.setTextColor(...(opts.mutedCols?.includes(i)?muted:ink));
        const textLines=lines[i].slice(0,3);
        const align=opts.rightCols?.includes(i)?'right':'left';
        doc.text(textLines,x+(align==='right'?colW[i]-2:2),y,{align,lineHeightFactor:1.05});
        x+=colW[i];
      });
      y+=rowH;
    });
    y+=5;
  };
  drawHeader(true);
  doc.setTextColor(...ink);doc.setFont('helvetica','bold');doc.setFontSize(9);doc.text(brand,margin,y);
  doc.setFont('helvetica','normal');doc.setFontSize(8);doc.setTextColor(...muted);
  if(db.settings?.address)doc.text(String(db.settings.address),margin,y+5);
  doc.text(`Generado: ${new Date().toLocaleString('es-PE')}`,W-margin,y,{align:'right'});
  y+=16;
  const kpis=[
    ['VENTAS BRUTAS',money(r.meta.revenue)],['DEVOLUCIONES',money(r.meta.refundTotal)],['VENTAS NETAS',money(r.meta.netRevenue)],
    ['UTILIDAD BRUTA EST.',money(r.meta.netRevenue-r.meta.cogs)],['CUENTAS POR COBRAR',money(r.meta.receivables)],['VALOR INVENTARIO',money(r.meta.inventoryValue)]
  ];
  const gap=4,cardW=(contentW-gap*2)/3,cardH=19;
  kpis.forEach((k,i)=>{
    const row=Math.floor(i/3),col=i%3,x=margin+col*(cardW+gap),cy=y+row*(cardH+4);
    doc.setFillColor(...pale);doc.roundedRect(x,cy,cardW,cardH,2,2,'F');
    doc.setFillColor(...(i===2?teal:cyan));doc.roundedRect(x,cy,1.6,cardH,1,1,'F');
    doc.setFont('helvetica','bold');doc.setFontSize(6.3);doc.setTextColor(...muted);doc.text(k[0],x+5,cy+6);
    doc.setFontSize(10);doc.setTextColor(...ink);doc.text(k[1],x+5,cy+14);
  });
  y+=cardH*2+14;
  section('Resumen financiero','Cifras acumuladas del histórico disponible');
  const countIndicators=new Set(['Operaciones de venta','Devoluciones registradas','Anulaciones registradas','Ventas sin método de pago registrado','Líneas sin costo histórico guardado']);
  const summaryRows=r.summary.map(x=>[x.Indicador,countIndicators.has(x.Indicador)?String(x.Valor):money(x.Valor)]);
  drawTable('Indicadores', ['Indicador','Importe'],summaryRows,[72,28],{rightCols:[1],boldCols:[1]});
  section('Comportamiento por método de pago','Saldo neto acumulado por canal');
  const chartRows=r.cashByMethod.filter(x=>x.Metodo!=='No registrado');
  const chartMax=Math.max(1,...chartRows.map(x=>Math.abs(Number(x['Saldo neto']||0))));
  chartRows.forEach((item,i)=>{
    ensure(9);
    const yy=y,barW=contentW-58,value=Number(item['Saldo neto']||0),w=Math.max(0,Math.abs(value)/chartMax*barW);
    doc.setFont('helvetica','normal');doc.setFontSize(7.5);doc.setTextColor(...ink);doc.text(item.Metodo,margin,yy);
    doc.setFillColor(...pale);doc.roundedRect(margin+34,yy-4,barW,4,1,1,'F');
    doc.setFillColor(...(value<0?[239,118,91]:teal));if(w>0)doc.roundedRect(margin+34,yy-4,w,4,1,1,'F');
    doc.setFont('helvetica','bold');doc.setTextColor(...ink);doc.text(money(value),W-margin,yy,{align:'right'});
    y+=8;
  });
  y+=3;
  section('Saldo por método de pago','Histórico acumulado: ventas al contado + abonos - gastos - reembolsos - anulaciones');
  const methodRows=r.cashByMethod.map(x=>[x.Metodo,money(x['Ventas al contado']),money(x.Abonos),money(x.Gastos),money(x.Reembolsos),money(x.Anulaciones),money(x['Saldo neto'])]);
  drawTable('Canales de pago',['Método','Ventas','Abonos','Gastos','Reemb.','Anul.','Neto'],methodRows,[18,14,14,14,14,14,14],{rightCols:[1,2,3,4,5,6]});
  if(r.meta.missingPaymentMethods>0||r.meta.missingCostLines>0){
    section('Calidad de datos históricos');
    doc.setFont('helvetica','normal');doc.setFontSize(8);doc.setTextColor(...muted);
    const notes=[];
    if(r.meta.missingPaymentMethods>0)notes.push(`${r.meta.missingPaymentMethods} venta(s) al contado no tienen método de pago guardado. Se identifican como "No registrado"; no se infiere el método.`);
    if(r.meta.missingCostLines>0)notes.push(`${r.meta.missingCostLines} línea(s) de venta no guardaron el costo histórico. Se usa el costo actual como referencia (${money(r.meta.estimatedFallbackCost)} en costo referencial), por lo que la rentabilidad es estimada.`);
    const noteLines=notes.flatMap((note,i)=>[...(i?['']:[]),...doc.splitTextToSize(note,contentW)]);
    ensure(noteLines.length*4+4);doc.text(noteLines,margin,y);y+=noteLines.length*4+5;
  }
  drawTable('Ventas registradas · últimas 35',['Fecha','Cliente','Tipo','Método','Total'],
    r.sales.slice().reverse().slice(0,35).map(x=>[x.Fecha,x.Cliente,x.Tipo,x.Metodo,money(x.Total)]),
    [23,30,15,23,15],{rightCols:[4],boldCols:[4],empty:'No hay ventas registradas.'});
  drawTable('Inventario actual',['Producto','Stock','Unidad','Costo','Precio','Valor'],
    r.inventory.map(x=>[x.Producto,String(x.Stock),x.Unidad,money(x.Costo),money(x.Precio),money(x['Valor inventario'])]),
    [38,12,12,15,15,18],{rightCols:[1,3,4,5],boldCols:[0]});
  drawTable('Detalle de devoluciones',['Fecha','Cliente','Producto','Cant.','Reembolso','Método','Inventario'],
    r.returns.map(x=>[x.Fecha,x.Cliente,x.Producto,String(x.Cantidad),money(x.Reembolso),x.Metodo,x.Inventario]),
    [23,25,33,10,17,19,20],{rightCols:[3,4],empty:'No hay devoluciones registradas.'});
  drawTable('Anulaciones',['Fecha','Cliente','ID venta','Importe','Método','Tipo'],
    r.voids.map(x=>[x.Fecha,x.Cliente,x['ID venta'],money(x['Importe revertido']),x.Metodo,x.Tipo]),
    [23,28,35,18,22,14],{rightCols:[3],empty:'No hay anulaciones registradas.'});
  drawTable('Cuentas por cobrar',['Cliente','Teléfono','Compras fiadas','Abonos','Devoluciones','Deuda'],
    r.clients.map(x=>[x.Cliente,x.Telefono,money(x['Compras fiadas']),money(x.Abonos),money(x['Devoluciones fiadas']),money(x.Deuda)]),
    [28,20,22,18,22,16],{rightCols:[2,3,4,5]});
  drawTable('Abonos recibidos',['Fecha','Cliente','Método','Importe'],
    r.payments.map(x=>[x.Fecha,x.Cliente,x.Metodo,money(x.Importe)]),
    [28,38,25,18],{rightCols:[3],empty:'No hay abonos registrados.'});
  drawTable('Gastos registrados',['Fecha','Concepto','Categoría','Método','Importe'],
    r.expenses.map(x=>[x.Fecha,x.Concepto,x.Categoria,x.Metodo,money(x.Importe)]),
    [24,42,24,22,18],{rightCols:[4],empty:'No hay gastos registrados.'});
  drawTable('Rentabilidad estimada por producto',['Producto','Unid. netas','Venta neta','Costo','Utilidad','Margen'],
    r.profitability.map(x=>[x.Producto,String(x['Unidades netas']),money(x['Venta neta']),money(x['Costo reconocido']),money(x['Utilidad bruta estimada']),`${(x['Margen estimado']*100).toFixed(1)}%`]),
    [42,18,24,22,24,16],{rightCols:[1,2,3,4,5],empty:'Todavía no hay ventas para calcular rentabilidad.'});
  const totalPages=doc.internal.getNumberOfPages();
  for(let p=1;p<=totalPages;p++){
    doc.setPage(p);doc.setDrawColor(...line);doc.line(margin,footerY-4,W-margin,footerY-4);
    doc.setFont('helvetica','normal');doc.setFontSize(7);doc.setTextColor(...muted);
    doc.text(`${brand} · Informe confidencial`,margin,footerY);
    doc.text(`Página ${p} de ${totalPages}`,W-margin,footerY,{align:'right'});
  }
  doc.save(`Xiomarita_Informe_Ejecutivo_${new Date().toISOString().slice(0,10)}.pdf`);
  notify('Informe ejecutivo PDF generado correctamente.');
}


function exportBackup() {
  const backup={format:'xiomarita-backup',version:2,application:'Xiomarita Analytics PRO',createdAt:new Date().toISOString(),data:db};
  const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `xiomarita-respaldo-${new Date().toISOString().slice(0,10)}.json`;
  document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
  notify('Respaldo JSON descargado. Guárdalo fuera del equipo.');
}

function validateBackupData(raw){
  if(!raw||typeof raw!=='object'||Array.isArray(raw))throw new Error('El archivo no contiene un respaldo válido.');
  const data=raw.format==='xiomarita-backup'?raw.data:raw;
  if(!data||typeof data!=='object'||Array.isArray(data))throw new Error('No se encontró la información del negocio dentro del respaldo.');
  for(const key of ['products','clients','sales','payments']){
    if(!Array.isArray(data[key]))throw new Error(`El respaldo no contiene una lista válida de ${key}.`);
  }
  const next={...data};
  for(const key of ['suppliers','purchases','stockMovements','expenses','cashClosings','returns','voids']){
    if(next[key]===undefined)next[key]=[];
    if(!Array.isArray(next[key]))throw new Error(`La sección ${key} del respaldo está dañada.`);
  }
  if(next.settings!==undefined&&(!next.settings||typeof next.settings!=='object'||Array.isArray(next.settings)))throw new Error('La configuración del negocio no es válida.');
  next.settings={business:'Tienda Xiomarita',address:'Trujillo, Perú',theme:'dark',...(next.settings||{})};
  return next;
}

async function restoreBackupFile(file){
  if(!file)return;
  if(file.size>65*1024*1024){notify('El respaldo supera el límite de 65 MB.');return;}
  try{
    const parsed=JSON.parse(await file.text());
    const restored=validateBackupData(parsed);
    const counts=`${restored.products.length} productos, ${restored.clients.length} clientes y ${restored.sales.length} ventas`;
    if(!confirm(`Vas a reemplazar los datos actuales por el respaldo (${counts}). Esta acción no se puede deshacer. ¿Ya descargaste un respaldo de seguridad de los datos actuales?`))return;
    const response=await fetch('/api/data',{method:'PUT',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({data:restored})});
    const result=await response.json().catch(()=>({}));
    if(!response.ok)throw new Error(result.error||'No se pudo restaurar la base de datos central.');
    db=restored;
    localStorage.setItem(STORAGE_KEY,JSON.stringify(db));
    state.cart=[];state.selectedClient='';state.detail=null;state.pendingPaymentClient=null;
    render();notify(`Respaldo restaurado correctamente: ${counts}.`);
  }catch(error){console.error('Restauración de Xiomarita:',error);notify(error.message||'No se pudo leer el archivo de respaldo.');}
}

async function createServerBackup(){
  const button=$('[data-server-backup]');
  if(button){button.disabled=true;button.textContent='Creando copia segura…';}
  try{
    const response=await fetch('/api/backup/create',{method:'POST',credentials:'same-origin'});
    const result=await response.json();
    if(!response.ok)throw new Error(result.error||'No se pudo crear la copia SQLite.');
    notify(`Copia segura creada: ${result.file}`);
    await refreshServerBackupStatus();
  }catch(error){notify(error.message||'No se pudo crear la copia segura.');}
  finally{const current=$('[data-server-backup]');if(current){current.disabled=false;current.textContent='Crear copia segura SQLite';}}
}

async function refreshServerBackupStatus(){
  const target=$('#serverBackupStatus');
  if(!target||!remoteAuthenticated)return;
  try{
    const response=await fetch('/api/backup/status',{credentials:'same-origin'});
    if(!response.ok)throw new Error('No disponible');
    const result=await response.json();
    target.textContent=result.latest?`Última copia: ${longDate(result.latest.createdAt)} · ${result.count} respaldo(s) guardado(s)`:'Todavía no hay copias SQLite automáticas.';
  }catch{target.textContent='No se pudo consultar el estado de las copias SQLite.';}
}

function saveSettings() {
  db.settings.business = $('#businessName')?.value || db.settings.business;
  db.settings.address = $('#businessAddress')?.value || db.settings.address;
  save();
  notify('Cambios guardados.');
  render();
}

function resetDemo() {
  if (!confirm('¿Deseas restablecer el sistema a los datos iniciales de demostración?')) return;
  db = seed();
  state.cart = [];
  state.selectedClient = '';
  save();
  render();
  notify('Se restableció la demostración.');
}

function setTheme(theme) {
  if (!['dark', 'light'].includes(theme) || db.settings.theme === theme) return;
  db.settings.theme = theme;
  save();
  render();
  notify(theme === 'dark' ? 'Modo oscuro activado.' : 'Modo claro activado.');
}

function initReveal() {
  const obs = new IntersectionObserver(entries => {
    entries.forEach(entry => {
      if (entry.isIntersecting) entry.target.classList.add('visible');
    });
  }, { threshold: 0.12 });
  $$('.reveal').forEach((el, i) => {
    el.style.transitionDelay = `${Math.min(i * 35, 260)}ms`;
    obs.observe(el);
  });
}

function initCountUp() {
  $$('.countup').forEach(el => {
    const target = Number(el.dataset.target);
    const isMoney = el.dataset.money === 'true';
    if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
      el.textContent = isMoney ? money(target) : String(Math.round(target));
      return;
    }
    const start = performance.now();
    function tick(now) {
      if (!el.isConnected) return;
      const p = Math.min(1, (now - start) / 650);
      const value = target * (1 - Math.pow(1 - p, 3));
      el.textContent = isMoney ? money(value) : String(Math.round(value));
      if (p < 1) requestAnimationFrame(tick);
      else el.textContent = isMoney ? money(target) : String(Math.round(target));
    }
    requestAnimationFrame(tick);
  });
}

function initTilt() {
  $$('.tilt').forEach(card => {
    card.addEventListener('mousemove', e => {
      const r = card.getBoundingClientRect();
      const x = e.clientX - r.left;
      const y = e.clientY - r.top;
      const rx = ((y / r.height) - 0.5) * -8;
      const ry = ((x / r.width) - 0.5) * 10;
      card.style.setProperty('--rx', `${rx}deg`);
      card.style.setProperty('--ry', `${ry}deg`);
      card.style.setProperty('--mx', `${(x / r.width) * 100}%`);
      card.style.setProperty('--my', `${(y / r.height) * 100}%`);
    });
    card.addEventListener('mouseleave', () => {
      card.style.setProperty('--rx', '0deg');
      card.style.setProperty('--ry', '0deg');
      card.style.setProperty('--mx', '50%');
      card.style.setProperty('--my', '50%');
    });
  });
}

function initTypewriter() {
  const el = $('[data-typewriter]');
  if (!el) return;
  const text = el.dataset.typewriter || '';
  if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
    el.textContent = text;
    return;
  }
  el.textContent = '';
  let i = 0;
  const tick = () => {
    if (!el.isConnected) return;
    el.textContent = text.slice(0, i);
    i += 1;
    if (i <= text.length) setTimeout(tick, i < 6 ? 24 : 36);
    else el.classList.add('typing-done');
  };
  tick();
}

function disposeCharts() {
  state.charts.forEach(ch => ch.dispose());
  state.charts = [];
}

function initCharts() {
  const theme = db.settings.theme === 'dark' ? darkChartTheme() : lightChartTheme();
  if ($('#salesTrendChart')) state.charts.push(buildSalesTrend($('#salesTrendChart'), theme));
  if ($('#categoryDonutChart')) state.charts.push(buildCategoryDonut($('#categoryDonutChart'), theme));
  if ($('#reportWeeklyChart')) state.charts.push(buildSalesTrend($('#reportWeeklyChart'), theme, true));
  if ($('#reportProductsChart')) state.charts.push(buildTopProducts($('#reportProductsChart'), theme));
  if ($('#reportCreditChart')) state.charts.push(buildDebtChart($('#reportCreditChart'), theme));
  if ($('#reportInventoryChart')) state.charts.push(buildInventoryChart($('#reportInventoryChart'), theme));
  if ($('#profitTrendChart')) state.charts.push(buildProfitTrend($('#profitTrendChart'), theme));
}

function resizeCharts() {
  state.charts.forEach(ch => ch.resize());
}

function dailySeries() {
  const labels = [];
  const data = [];
  for (let i = 9; i >= 0; i--) {
    const d = new Date();
    d.setDate(d.getDate() - i);
    const key = d.toDateString();
    labels.push(shortDate(d));
    const gross=db.sales.filter(s=>s.status!=='anulada'&&new Date(s.date).toDateString()===key).reduce((a,s)=>a+Number(s.total||0),0);
    const refunds=(db.returns||[]).filter(r=>new Date(r.date).toDateString()===key).reduce((a,r)=>a+Number(r.amount||0),0);
    data.push(+(gross-refunds).toFixed(2));
  }
  return { labels, data };
}

function categorySeries() {
  const map = {};
  db.sales.filter(s=>s.status!=='anulada').forEach(s => s.items.forEach(it => {
    const p = getProduct(it.productId);
    if (!p) return;
    const returned=(db.returns||[]).filter(r=>r.productId===it.productId&&r.saleId===s.id).reduce((n,r)=>n+Number(r.amount||0),0);
    map[p.category] = (map[p.category] || 0) + Math.max(0,Number(it.subtotal||0)-returned);
  }));
  return Object.entries(map).map(([name, value]) => ({ name, value: +value.toFixed(2) }));
}

function productVolumeSeries() {
  const map = {};
  db.sales.filter(s=>s.status!=='anulada').forEach(s => s.items.forEach(it => {
    const returned=(db.returns||[]).filter(r=>r.productId===it.productId&&r.saleId===s.id).reduce((n,r)=>n+Number(r.qty||0),0);
    map[it.productId] = (map[it.productId] || 0) + Math.max(0,Number(it.qty||0)-returned);
  }));
  return Object.entries(map).map(([id, qty]) => ({ name: getProduct(id)?.name || id, qty })).sort((a, b) => b.qty - a.qty).slice(0, 6);
}

function debtSeries() {
  return db.clients.map(c => ({ name: c.name, value: Math.max(0, debtFor(c.id)) })).filter(x => x.value > 0);
}

function inventorySeries() {
  return db.products.map(p => ({ name: p.name, value: +p.stock.toFixed(2), min: p.min }));
}

function lightChartTheme() {
  return { text: '#21354d', sub: '#6f86a0', grid: '#e8eef6' };
}
function darkChartTheme() {
  return { text: '#eef7ff', sub: '#8aa6c6', grid: '#2b4360' };
}

function buildSalesTrend(el, theme, stronger = false) {
  const { labels, data } = dailySeries();
  const chart = echarts.init(el);
  chart.setOption({
    animationDuration: 1200,
    animationEasing: 'cubicOut',
    grid: { left: 36, right: 18, top: 26, bottom: 28 },
    tooltip: { trigger: 'axis', valueFormatter: v => money(v) },
    xAxis: {
      type: 'category', data: labels,
      axisLine: { lineStyle: { color: theme.grid } },
      axisLabel: { color: theme.sub }
    },
    yAxis: {
      type: 'value', axisLabel: { color: theme.sub, formatter: value => `S/ ${value}` },
      splitLine: { lineStyle: { color: theme.grid, opacity: .5 } }
    },
    series: [{
      data,
      type: 'line',
      smooth: true,
      symbol: 'circle',
      symbolSize: 10,
      lineStyle: { width: 4, color: stronger ? '#3de0ff' : '#5de8b6' },
      itemStyle: { color: stronger ? '#7b7bff' : '#31d4ad', shadowBlur: 16, shadowColor: 'rgba(61,224,255,.35)' },
      areaStyle: {
        color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
          { offset: 0, color: stronger ? 'rgba(61,224,255,.35)' : 'rgba(93,232,182,.40)' },
          { offset: 1, color: 'rgba(93,232,182,0.02)' }
        ])
      }
    }]
  });
  return chart;
}

function buildCategoryDonut(el, theme) {
  const chart = echarts.init(el);
  chart.setOption({
    animationDuration: 1200,
    tooltip: { trigger: 'item', valueFormatter: v => money(v) },
    legend: { bottom: 0, textStyle: { color: theme.sub } },
    series: [{
      type: 'pie',
      radius: ['46%', '72%'],
      center: ['50%', '45%'],
      roseType: 'radius',
      itemStyle: {
        borderRadius: 12,
        borderWidth: 5,
        borderColor: db.settings.theme === 'dark' ? '#15263a' : '#ffffff'
      },
      label: { color: theme.text, formatter: '{b}\n{d}%' },
      data: categorySeries().map((x, i) => ({ ...x, itemStyle: { color: ['#34e0c0', '#5d7dff', '#ff9d4d', '#9c7bff'][i % 4] } }))
    }]
  });
  return chart;
}

function buildTopProducts(el, theme) {
  const top = productVolumeSeries();
  const chart = echarts.init(el);
  chart.setOption({
    animationDuration: 1400,
    tooltip: { trigger: 'axis' },
    grid: { left: 20, right: 20, top: 20, bottom: 65, containLabel: true },
    xAxis: {
      type: 'category',
      data: top.map(x => x.name),
      axisLabel: { color: theme.sub, rotate: 18, interval: 0 },
      axisLine: { lineStyle: { color: theme.grid } }
    },
    yAxis: { type: 'value', axisLabel: { color: theme.sub }, splitLine: { lineStyle: { color: theme.grid, opacity: .5 } } },
    series: [
      {
        type: 'bar',
        data: top.map(x => x.qty),
        barWidth: 24,
        itemStyle: {
          borderRadius: [8, 8, 0, 0],
          color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
            { offset: 0, color: '#7b7bff' },
            { offset: 1, color: '#38d8ff' }
          ]),
          shadowBlur: 16,
          shadowColor: 'rgba(56,216,255,.35)'
        }
      }
    ]
  });
  return chart;
}

function buildDebtChart(el, theme) {
  const items = debtSeries();
  const chart = echarts.init(el);
  chart.setOption({
    animationDuration: 1200,
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    grid: { left: 20, right: 16, top: 20, bottom: 20, containLabel: true },
    xAxis: { type: 'value', axisLabel: { color: theme.sub, formatter: value => `S/ ${value}` }, splitLine: { lineStyle: { color: theme.grid, opacity: .45 } } },
    yAxis: { type: 'category', data: items.map(x => x.name), axisLabel: { color: theme.sub } },
    series: [{
      type: 'bar',
      data: items.map(x => x.value),
      barWidth: 18,
      itemStyle: {
        borderRadius: 20,
        color: new echarts.graphic.LinearGradient(1, 0, 0, 0, [
          { offset: 0, color: '#ff7c58' },
          { offset: 1, color: '#ffd265' }
        ])
      }
    }]
  });
  return chart;
}

function buildInventoryChart(el, theme) {
  const items = inventorySeries();
  const chart = echarts.init(el);
  chart.setOption({
    animationDuration: 1300,
    tooltip: {
      trigger: 'axis',
      axisPointer: { type: 'shadow' },
      formatter: params => {
        const p = params[0];
        const item = items[p.dataIndex];
        return `<strong>${item.name}</strong><br>Stock: ${item.value}<br>Mínimo: ${item.min}`;
      }
    },
    grid: { left: 120, right: 28, top: 24, bottom: 24 },
    xAxis: { type: 'value', axisLabel: { color: theme.sub }, splitLine: { lineStyle: { color: theme.grid, opacity: .4 } } },
    yAxis: { type: 'category', data: items.map(x => x.name), axisLabel: { color: theme.sub, width: 110, overflow: 'truncate' }, axisLine: { show: false } },
    series: [{
      type: 'bar',
      data: items.map(x => ({
        value: x.value,
        itemStyle: {
          color: x.value <= x.min ? '#ff6e66' : x.value <= x.min * 1.5 ? '#ffbd59' : '#33ddb2'
        }
      })),
      barWidth: 18,
      showBackground: true,
      backgroundStyle: { color: db.settings.theme === 'dark' ? 'rgba(255,255,255,.05)' : 'rgba(20,40,60,.04)' },
      itemStyle: { borderRadius: [0, 14, 14, 0], shadowBlur: 16, shadowColor: 'rgba(51,221,178,.18)' },
      label: { show: true, position: 'right', color: theme.text }
    }]
  });
  return chart;
}


function buildProfitTrend(el, theme) {
  const labels=[], revenue=[], profit=[];
  for(let i=9;i>=0;i--){const d=new Date();d.setDate(d.getDate()-i);const day=db.sales.filter(s=>s.status!=='anulada'&&sameDay(s.date,d));const rev=day.reduce((n,s)=>n+Number(s.total||0),0);const cogs=day.reduce((n,s)=>n+saleCost(s),0);labels.push(shortDate(d));revenue.push(+rev.toFixed(2));profit.push(+(rev-cogs).toFixed(2));}
  const chart=echarts.init(el);
  chart.setOption({animationDuration:1300,tooltip:{trigger:'axis',valueFormatter:v=>money(v)},legend:{bottom:0,textStyle:{color:theme.sub}},grid:{left:38,right:18,top:24,bottom:45},xAxis:{type:'category',data:labels,axisLabel:{color:theme.sub},axisLine:{lineStyle:{color:theme.grid}}},yAxis:{type:'value',axisLabel:{color:theme.sub,formatter:v=>`S/ ${v}`},splitLine:{lineStyle:{color:theme.grid,opacity:.45}}},series:[{name:'Ventas',type:'bar',data:revenue,barWidth:18,itemStyle:{borderRadius:[7,7,0,0],color:'#38c9e8'}},{name:'Utilidad bruta',type:'line',data:profit,smooth:true,symbolSize:7,lineStyle:{width:3,color:'#32d6a6'},itemStyle:{color:'#32d6a6'},areaStyle:{color:'rgba(50,214,166,.10)'}}]});
  return chart;
}


function renderAuthScreen(setupRequired=false,message=''){
  $('#app').innerHTML=`<main class="auth-screen"><div class="auth-orb auth-orb-a"></div><div class="auth-orb auth-orb-b"></div><section class="auth-card"><div class="brand__badge auth-logo">XM</div><p class="eyebrow accent">XIOMARITA ANALYTICS PRO · OWNER</p><h1>${setupRequired?'Configura tu cuenta de propietario':'Bienvenido de nuevo'}</h1><p class="auth-subtitle">${setupRequired?'Crea la cuenta que tendrá acceso al sistema y a la base de datos central.':'Inicia sesión para acceder a tus ventas, inventario y reportes.'}</p><form id="ownerAuthForm" class="auth-form"><label>Usuario<input class="input" name="username" required minlength="3" maxlength="24" autocomplete="username" placeholder="Ej. propietario"></label><label>Contraseña<input class="input" name="password" type="password" required minlength="${setupRequired?10:1}" autocomplete="${setupRequired?'new-password':'current-password'}" placeholder="${setupRequired?'Mínimo 10 caracteres':'Tu contraseña'}"></label>${setupRequired?'<label>Confirmar contraseña<input class="input" name="confirmPassword" type="password" required minlength="10" autocomplete="new-password"></label>':''}<button class="primary-btn" type="submit">${setupRequired?'Crear cuenta y proteger Xiomarita':'Entrar al sistema'}</button><p class="auth-error" id="authError">${escapeHtml(message)}</p></form><small>La base SQLite se almacena en el equipo servidor. No compartas tus credenciales.</small></section></main>`;
  $('#ownerAuthForm')?.addEventListener('submit',async e=>{
    e.preventDefault();const form=e.currentTarget,data=new FormData(form),username=String(data.get('username')||'').trim(),password=String(data.get('password')||'');
    if(setupRequired&&password!==String(data.get('confirmPassword')||''))return $('#authError').textContent='Las contraseñas no coinciden.';
    const button=form.querySelector('button[type=submit]');button.disabled=true;button.textContent='Verificando…';
    try{const response=await fetch(setupRequired?'/api/auth/setup':'/api/auth/login',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({username,password})});const result=await response.json();if(!response.ok)throw new Error(result.error||'No se pudo iniciar sesión.');await initializeSecureApp();}
    catch(error){$('#authError').textContent=error.message;button.disabled=false;button.textContent=setupRequired?'Crear cuenta y proteger Xiomarita':'Entrar al sistema';}
  });
}
async function initializeSecureApp(){
  try{
    const authResponse=await fetch('/api/auth/me',{credentials:'same-origin'});if(!authResponse.ok)throw new Error('No se pudo contactar el servicio de autenticación.');
    const auth=await authResponse.json();if(!auth.authenticated){remoteAuthenticated=false;renderAuthScreen(auth.setupRequired);return;}
    remoteAuthenticated=true;currentOwner=auth.username||'Propietario';
    const dataResponse=await fetch('/api/data',{credentials:'same-origin'});if(!dataResponse.ok)throw new Error('No se pudo leer la base de datos central.');
    const payload=await dataResponse.json();
    if(payload.data){const base=load();db={...base,...payload.data};for(const key of ['products','clients','sales','payments','suppliers','purchases','stockMovements','expenses','cashClosings','returns','voids'])if(!Array.isArray(db[key]))db[key]=[];db.settings={...base.settings,...(payload.data.settings||{})};localStorage.setItem(STORAGE_KEY,JSON.stringify(db));}
    else{const response=await fetch('/api/data',{method:'PUT',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({data:db})});if(!response.ok)throw new Error('No se pudo migrar el respaldo local a la base central.');}
    render();
  }catch(error){console.error(error);$('#app').innerHTML=`<main class="auth-screen"><section class="auth-card"><div class="module-error__icon">⚠️</div><h1>No se pudo conectar con Xiomarita</h1><p class="auth-subtitle">${escapeHtml(error.message)}</p><p>Verifica que el servidor esté iniciado y vuelve a intentarlo.</p><button class="primary-btn" id="retryConnection">Reintentar conexión</button></section></main>`;$('#retryConnection')?.addEventListener('click',initializeSecureApp);}
}
async function logoutOwner(){try{await fetch('/api/auth/logout',{method:'POST',credentials:'same-origin'});}catch{}remoteAuthenticated=false;currentOwner='';renderAuthScreen(false,'Sesión cerrada.');}

document.addEventListener('click', e => {
  const pageButton = e.target.closest('[data-page]');
  if (pageButton) {
    const nextPage = pageButton.getAttribute('data-page');
    const validPages = ['dashboard','ventas','historial','inventario','clientes','creditos','caja','compras','movimientos','rentabilidad','devoluciones','intelligence','reportes','ajustes'];
    if (validPages.includes(nextPage)) {
      e.preventDefault();
      state.page = nextPage;
      state.detail = null;
      state.pendingPaymentClient = null;
      render();
      return;
    }
  }
  if (e.target.matches('[data-close-detail-backdrop]')) { state.detail = null; render(); return; }
  if (e.target.matches('[data-payment-backdrop]')) { state.pendingPaymentClient = null; render(); return; }
  if (e.target.matches('[data-close-sale-success]')) { state.saleSuccess = null; clearTimeout(state.saleFxTimer); render(); return; }
  const btn = e.target.closest('[data-kpi],[data-client-detail],[data-close-detail],[data-detail-go],[data-page],[data-add],[data-cart-plus],[data-cart-minus],[data-cart-remove],[data-sale-mode],[data-save-sale],[data-restock],[data-pay-client],[data-new-client],[data-new-sale-client],[data-photo],[data-export],[data-server-backup],[data-export-pdf],[data-export-excel],[data-logout],[data-void-sale],[data-save-settings],[data-reset],[data-close-sale-success],[data-print-sale],[data-payment-cancel],[data-retry-page]');
  if (!btn) return;
  if (btn.hasAttribute('data-payment-cancel')) { state.pendingPaymentClient = null; render(); return; }
  if (btn.dataset.retryPage) { state.page = btn.dataset.retryPage; render(); return; }
  if (btn.dataset.printSale) { printSale(btn.dataset.printSale); return; }
  if (btn.dataset.voidSale) { voidSale(btn.dataset.voidSale); return; }
  if (btn.dataset.closeSaleSuccess !== undefined) { state.saleSuccess = null; clearTimeout(state.saleFxTimer); render(); return; }
  if (btn.dataset.kpi) { state.detail = btn.dataset.kpi; render(); requestAnimationFrame(() => $('.modal-close')?.focus()); return; }
  if (btn.dataset.clientDetail) { state.detail = `cliente:${btn.dataset.clientDetail}`; render(); requestAnimationFrame(() => $('.modal-close')?.focus()); return; }
  if (btn.hasAttribute('data-close-detail')) { state.detail = null; render(); return; }
  if (btn.dataset.detailGo) { state.page = btn.dataset.detailGo; state.detail = null; render(); return; }
  if (btn.dataset.add) { addToCart(btn.dataset.add); return; }
  if (btn.dataset.cartPlus) { changeQty(btn.dataset.cartPlus, 1); return; }
  if (btn.dataset.cartMinus) { changeQty(btn.dataset.cartMinus, -1); return; }
  if (btn.dataset.cartRemove) { removeCart(btn.dataset.cartRemove); return; }
  if (btn.dataset.saleMode) { state.saleMode = btn.dataset.saleMode; render(); return; }
  if (btn.hasAttribute('data-save-sale')) { saveSale(); return; }
  if (btn.dataset.restock) { restockProduct(btn.dataset.restock); return; }
  if (btn.dataset.photo) { uploadPhoto(btn.dataset.photo); return; }
  if (btn.dataset.payClient) { registerPayment(btn.dataset.payClient); return; }
  if (btn.hasAttribute('data-new-client') || btn.hasAttribute('data-new-sale-client')) { addClient(); return; }
  if (btn.hasAttribute('data-export')) { exportBackup(); return; }
  if (btn.hasAttribute('data-server-backup')) { createServerBackup(); return; }
  if (btn.hasAttribute('data-export-pdf')) { exportReportPDF(); return; }
  if (btn.hasAttribute('data-export-excel')) { exportReportExcel(); return; }
  if (btn.hasAttribute('data-logout')) { logoutOwner(); return; }
  if (btn.hasAttribute('data-save-settings')) { saveSettings(); return; }
  if (btn.hasAttribute('data-reset')) { resetDemo(); return; }
});

document.addEventListener('keydown', e => { if (e.key === 'Escape') { if (state.pendingPaymentClient) { state.pendingPaymentClient = null; render(); } else if (state.detail) { state.detail = null; render(); } } });

window.addEventListener('resize', resizeCharts, { passive: true });
window.addEventListener('beforeunload', save);
initializeSecureApp();
