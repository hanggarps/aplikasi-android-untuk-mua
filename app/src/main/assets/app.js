{
'use strict';
const A = window.Android || null;
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const num = v => parseInt(String(v ?? '').replace(/[^\d]/g, ''), 10) || 0;
const rp = n => 'Rp ' + Math.round(n || 0).toLocaleString('id-ID');
const pad = n => String(n).padStart(2, '0');
const ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const parseYmd = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const uid = p => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
const HARI = ['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'];
const fmtDate = s => { const d = parseYmd(s); return HARI[d.getDay()] + ', ' + d.getDate() + ' ' + BULAN[d.getMonth()] + ' ' + d.getFullYear(); };
const EVENTS = ['Wedding / Resepsi','Akad Nikah','Lamaran / Engagement','Prewedding','Wisuda','Photoshoot','Pesta / Party','Makeup Keluarga','Lainnya'];

const DEFAULT_PKG = [
  {id:'p1', name:'Makeup Akad', price:1500000},
  {id:'p2', name:'Makeup Resepsi', price:2000000},
  {id:'p3', name:'Makeup Wisuda', price:450000},
  {id:'p4', name:'Makeup Lamaran', price:800000},
  {id:'p5', name:'Makeup Keluarga (per orang)', price:250000},
  {id:'p6', name:'Hairdo / Hijab do', price:150000},
  {id:'p7', name:'Softlens', price:75000},
  {id:'p8', name:'Retouch / standby', price:300000}
];

let db = { customers: [], jobs: [], settings: { nick: '', biz: '', phone: '', ig: '', addr: '', bank: '', foot: 'Terima kasih telah mempercayakan riasan Anda kepada kami.\nDP tidak dapat dikembalikan bila acara dibatalkan.', packages: DEFAULT_PKG }, backup: null };

// ---------- Penyimpanan ----------
function load() {
  let raw = '';
  try { raw = A ? A.loadData() : (localStorage.getItem('mua-db') || ''); } catch (e) {}
  if (raw) {
    try {
      const d = JSON.parse(raw);
      db.customers = d.customers || [];
      db.jobs = d.jobs || [];
      db.settings = Object.assign(db.settings, d.settings || {});
      db.backup = d.backup || null;
    } catch (e) { toast('Data utama rusak, pulihkan dari Excel di Pengaturan'); }
  }
}
let bTimer = null;
function save() {
  const json = JSON.stringify(db);
  let r = 'OK';
  try { if (A) r = A.saveData(json); else localStorage.setItem('mua-db', json); } catch (e) { r = 'ERR:' + e.message; }
  if (r !== 'OK') toast('Gagal menyimpan: ' + r);
  clearTimeout(bTimer);
  bTimer = setTimeout(backupExcel, 600);
}

// ---------- Excel ----------
const custName = id => (db.customers.find(c => c.id === id) || {}).name || '';
function jobTotals(j) {
  const sub = (j.items || []).reduce((s, it) => s + num(it.qty) * num(it.price), 0);
  const total = Math.max(0, sub + num(j.transport) - num(j.disc));
  const paid = num(j.paid);
  return { sub, total, paid, due: Math.max(0, total - paid) };
}
function status(j) {
  if (j.cancel) return 'Batal';
  const t = jobTotals(j);
  if (t.total > 0 && t.paid >= t.total) return 'Lunas';
  if (t.paid > 0) return 'DP';
  return 'Belum bayar';
}
const sCls = s => ({ 'Lunas': 's-lunas', 'DP': 's-dp', 'Batal': 's-batal' }[s] || '');

function buildWorkbooks() {
  const XL = window.XLSX;
  const cRows = [['ID', 'Nama', 'No WhatsApp', 'Instagram', 'Alamat', 'Catatan', 'Jumlah Job', 'Total Transaksi', 'Dibuat']];
  db.customers.forEach(c => {
    const js = db.jobs.filter(j => j.customerId === c.id && !j.cancel);
    cRows.push([c.id, c.name, c.phone, c.ig, c.addr, c.notes, js.length, js.reduce((s, j) => s + jobTotals(j).total, 0), c.created || '']);
  });
  const wbC = XL.utils.book_new();
  const shC = XL.utils.aoa_to_sheet(cRows);
  shC['!cols'] = [{wch:16},{wch:24},{wch:16},{wch:16},{wch:30},{wch:30},{wch:10},{wch:16},{wch:12}];
  XL.utils.book_append_sheet(wbC, shC, 'Customer');

  const jobs = db.jobs.slice().sort((a, b) => (a.date + a.start).localeCompare(b.date + b.start));
  const jRows = [['ID', 'No Invoice', 'Tanggal', 'Jam Mulai', 'Jam Selesai', 'ID Customer', 'Nama Customer', 'Jenis Acara', 'Lokasi', 'Jumlah Orang', 'Paket Layanan', 'Subtotal', 'Transport', 'Diskon', 'Total', 'Dibayar', 'Sisa', 'Status', 'Catatan', 'Dibuat']];
  const iRows = [['ID Job', 'No Invoice', 'Layanan', 'Qty', 'Harga', 'Jumlah']];
  jobs.forEach(j => {
    const t = jobTotals(j);
    jRows.push([j.id, j.inv, j.date, j.start, j.end, j.customerId, custName(j.customerId), j.event, j.loc, num(j.pax) || 1,
      (j.items || []).map(it => it.name + ' x' + num(it.qty)).join('; '), t.sub, num(j.transport), num(j.disc), t.total, t.paid, t.due, status(j), j.notes, j.created || '']);
    (j.items || []).forEach(it => iRows.push([j.id, j.inv, it.name, num(it.qty), num(it.price), num(it.qty) * num(it.price)]));
  });
  const pRows = [['ID', 'Nama Paket', 'Harga']].concat(db.settings.packages.map(p => [p.id, p.name, num(p.price)]));
  const s = db.settings;
  const sRows = [['Kunci', 'Nilai'], ['nick', s.nick], ['biz', s.biz], ['phone', s.phone], ['ig', s.ig], ['addr', s.addr], ['bank', s.bank], ['foot', s.foot]];
  const wbJ = XL.utils.book_new();
  const shJ = XL.utils.aoa_to_sheet(jRows);
  shJ['!cols'] = [{wch:16},{wch:16},{wch:11},{wch:8},{wch:8},{wch:16},{wch:22},{wch:18},{wch:24},{wch:8},{wch:40},{wch:12},{wch:10},{wch:10},{wch:12},{wch:12},{wch:12},{wch:11},{wch:30}];
  XL.utils.book_append_sheet(wbJ, shJ, 'Jadwal');
  XL.utils.book_append_sheet(wbJ, XL.utils.aoa_to_sheet(iRows), 'Item Layanan');
  XL.utils.book_append_sheet(wbJ, XL.utils.aoa_to_sheet(pRows), 'Paket Layanan');
  XL.utils.book_append_sheet(wbJ, XL.utils.aoa_to_sheet(sRows), 'Pengaturan');
  return [['Database_Customer.xlsx', wbC], ['Database_Jadwal.xlsx', wbJ]];
}

function backupExcel(manual) {
  if (!window.XLSX) return;
  const res = [];
  let ok = true;
  for (const [name, wb] of buildWorkbooks()) {
    const b64 = window.XLSX.write(wb, { type: 'base64', bookType: 'xlsx' });
    let r;
    try { r = A ? A.writeExcel(name, b64) : 'Documents/MUA Jadwal/' + name + ' (pratinjau browser)'; } catch (e) { r = 'ERR:' + e.message; }
    if (String(r).startsWith('ERR:')) ok = false;
    res.push(r);
  }
  const now = new Date();
  db.backup = { at: ymd(now) + ' ' + pad(now.getHours()) + ':' + pad(now.getMinutes()), ok, msg: res.join('\n') };
  try { const json = JSON.stringify(db); if (A) A.saveData(json); else localStorage.setItem('mua-db', json); } catch (e) {}
  renderBackup();
  if (manual) toast(ok ? 'Backup Excel tersimpan' : 'Backup gagal: ' + res.join(' '));
}
function renderBackup() {
  const b = db.backup;
  const el = $('bstat');
  if (!b) { el.textContent = 'Belum ada backup.'; el.className = 'note'; return; }
  el.className = 'note ' + (b.ok ? 'ok' : 'err');
  el.textContent = (b.ok ? 'Backup terakhir: ' : 'Backup gagal: ') + b.at + (b.ok ? '' : '\n' + b.msg);
}

function importWorkbooks(files) {
  const XL = window.XLSX;
  let customers = null, jobs = null, items = null, pkgs = null, sets = null;
  for (const f of files) {
    const wb = XL.read(f.b64, { type: 'base64' });
    const rows = n => wb.Sheets[n] ? XL.utils.sheet_to_json(wb.Sheets[n], { defval: '', raw: false }) : null;
    customers = rows('Customer') || customers;
    jobs = rows('Jadwal') || jobs;
    items = rows('Item Layanan') || items;
    pkgs = rows('Paket Layanan') || pkgs;
    sets = rows('Pengaturan') || sets;
  }
  if (!customers && !jobs) { dialog('File yang dipilih bukan backup MUA Jadwal.\nPilih Database_Customer.xlsx dan/atau Database_Jadwal.xlsx.', [['Tutup']]); return; }
  const parts = [];
  if (customers) parts.push(customers.length + ' customer');
  if (jobs) parts.push(jobs.length + ' job');
  dialog('Pulihkan ' + parts.join(' dan ') + ' dari Excel?\nData yang sama di aplikasi akan diganti dengan isi file.', [['Batal'], ['Pulihkan', () => {
    const str = v => String(v ?? '');
    if (customers) db.customers = customers.filter(r => r['ID'] || r['Nama']).map(r => ({ id: str(r['ID']) || uid('c'), name: str(r['Nama']), phone: str(r['No WhatsApp']), ig: str(r['Instagram']), addr: str(r['Alamat']), notes: str(r['Catatan']), created: str(r['Dibuat']) }));
    if (jobs) {
      db.jobs = jobs.filter(r => r['ID'] && r['Tanggal']).map(r => {
        const id = str(r['ID']);
        let its = (items || []).filter(i => str(i['ID Job']) === id).map(i => ({ name: str(i['Layanan']), qty: num(i['Qty']) || 1, price: num(i['Harga']) }));
        if (!items && r['Paket Layanan']) its = str(r['Paket Layanan']).split(';').filter(Boolean).map(t => ({ name: t.replace(/ x\d+$/, '').trim(), qty: num((t.match(/ x(\d+)$/) || [])[1]) || 1, price: 0 }));
        let cid = str(r['ID Customer']);
        if (!db.customers.find(c => c.id === cid) && r['Nama Customer']) {
          const ex = db.customers.find(c => c.name.toLowerCase() === str(r['Nama Customer']).toLowerCase());
          if (ex) cid = ex.id; else { cid = cid || uid('c'); db.customers.push({ id: cid, name: str(r['Nama Customer']), phone: '', ig: '', addr: '', notes: '' }); }
        }
        return { id, inv: str(r['No Invoice']), date: normDate(r['Tanggal']), start: str(r['Jam Mulai']), end: str(r['Jam Selesai']), customerId: cid, event: str(r['Jenis Acara']), loc: str(r['Lokasi']), pax: num(r['Jumlah Orang']) || 1, items: its, transport: num(r['Transport']), disc: num(r['Diskon']), paid: num(r['Dibayar']), cancel: str(r['Status']) === 'Batal', notes: str(r['Catatan']), created: str(r['Dibuat']) || undefined };
      });
    }
    if (pkgs && pkgs.length) db.settings.packages = pkgs.filter(p => p['Nama Paket']).map(p => ({ id: str(p['ID']) || uid('p'), name: str(p['Nama Paket']), price: num(p['Harga']) }));
    if (sets) sets.forEach(r => { if (r['Kunci'] in db.settings && r['Kunci'] !== 'packages') db.settings[r['Kunci']] = str(r['Nilai']); });
    save(); renderAll(); fillSettings(); toast('Data berhasil dipulihkan');
  }]]);
}
function normDate(v) {
  const s = String(v || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (m) { const y = m[3].length === 2 ? 2000 + +m[3] : +m[3]; return y + '-' + pad(m[1]) + '-' + pad(m[2]); }
  const d = new Date(s); return isNaN(d) ? ymd(new Date()) : ymd(d);
}
window.__mua = { build: () => buildWorkbooks().map(([n, wb]) => ({ name: n, b64: window.XLSX.write(wb, { type: 'base64', bookType: 'xlsx' }) })), wipe: () => { db.customers = []; db.jobs = []; renderAll(); }, data: () => db };
window.onExcelPicked = files => { if (files && files.length) importWorkbooks(files); };

// ---------- UI umum ----------
let tTimer;
function toast(m) {
  const t = $('toast'); t.textContent = m; t.style.display = 'block';
  clearTimeout(tTimer); tTimer = setTimeout(() => t.style.display = 'none', 2600);
}
function dialog(text, buttons) {
  $('dlgt').textContent = text;
  const b = $('dlgb'); b.innerHTML = '';
  buttons.forEach(([label, fn], i) => {
    const el = document.createElement('button');
    el.className = 'btn' + (i === buttons.length - 1 ? ' pri' : '');
    el.textContent = label;
    el.onclick = () => { $('dlg').classList.remove('on'); fn && fn(); };
    b.appendChild(el);
  });
  $('dlg').classList.add('on');
}
const stack = [];
function openSheet(id) { $(id).style.zIndex = 20 + stack.length; $(id).classList.add('on'); stack.push(id); $(id).querySelector('.body').scrollTop = 0; }
function closeSheet() { const id = stack.pop(); if (id) $(id).classList.remove('on'); }
document.querySelectorAll('[data-close]').forEach(b => b.onclick = closeSheet);
window.onBack = () => {
  if ($('dlg').classList.contains('on')) { $('dlg').classList.remove('on'); return true; }
  if (stack.length) { closeSheet(); return true; }
  if (view !== 'home') { setView('home'); return true; }
  return false;
};
function moneyInput(el) {
  el.addEventListener('blur', () => { const n = num(el.value); el.value = n ? n.toLocaleString('id-ID') : '0'; });
  el.addEventListener('focus', () => { if (el.value === '0') el.value = ''; });
}

// ---------- Kalender ----------
let cur = new Date(); cur.setDate(1);
let sel = ymd(new Date());
let view = 'home';
function setView(v) {
  view = v;
  document.querySelectorAll('.view').forEach(s => s.classList.toggle('on', s.id === 'v-' + v));
  document.querySelectorAll('#nav button').forEach(b => b.classList.toggle('on', b.dataset.v === v));
  const monthNav = v === 'cal' || v === 'sum';
  ['prev', 'next', 'todayb'].forEach(i => $(i).style.display = monthNav ? '' : 'none');
  $('fab').style.display = v === 'set' || v === 'home' ? 'none' : '';
  $('mainhead').style.display = v === 'home' ? 'none' : '';
  if (A && A.setStatusBar) { try { A.setStatusBar(v === 'home' ? '#FCE4EC' : '#7A1F45', v === 'home'); } catch (e) {} }
  if (v === 'home') renderHome();
  renderTitle();
  if (v === 'cust') renderCust();
  if (v === 'sum') renderSum();
  $('main').scrollTop = 0;
}
function renderTitle() {
  $('htitle').textContent = view === 'cust' ? 'Customer' : view === 'set' ? 'Pengaturan' : BULAN[cur.getMonth()] + ' ' + cur.getFullYear();
}
const jobsOn = d => db.jobs.filter(j => j.date === d).sort((a, b) => (a.start || '').localeCompare(b.start || ''));
function renderCal() {
  const first = new Date(cur.getFullYear(), cur.getMonth(), 1);
  const off = (first.getDay() + 6) % 7;
  const start = new Date(first); start.setDate(1 - off);
  const today = ymd(new Date());
  const weeks = Math.ceil((off + new Date(cur.getFullYear(), cur.getMonth() + 1, 0).getDate()) / 7);
  let h = '';
  for (let i = 0; i < weeks * 7; i++) {
    const d = new Date(start); d.setDate(start.getDate() + i);
    const k = ymd(d), js = jobsOn(k);
    const cls = ['d', d.getMonth() !== cur.getMonth() ? 'out' : '', k === today ? 'today' : '', k === sel ? 'sel' : ''].join(' ');
    h += '<button class="' + cls + '" data-d="' + k + '" aria-label="' + esc(fmtDate(k) + ', ' + js.length + ' job') + '"><span class="n">' + d.getDate() + '</span>' +
      js.slice(0, 3).map(j => '<span class="chip ' + sCls(status(j)) + '">' + esc(custName(j.customerId).split(' ')[0] || j.start) + '</span>').join('') +
      (js.length > 3 ? '<span class="more">+' + (js.length - 3) + ' lagi</span>' : '') + '</button>';
  }
  $('grid').innerHTML = h;
  renderDay();
}
function jobCard(j, showDate) {
  const t = jobTotals(j), st = status(j);
  return '<button class="card" data-job="' + esc(j.id) + '"><div class="time">' + esc(j.start || '--:--') + (j.end ? '<small>' + esc(j.end) + '</small>' : '') + '</div>' +
    '<div class="b"><div class="t">' + esc(custName(j.customerId) || 'Tanpa nama') + '</div><div class="s">' + esc([showDate ? fmtDate(j.date) : '', j.event, j.loc].filter(Boolean).join(' · ')) + '</div>' +
    '<div class="s">' + esc((j.items || []).map(i => i.name + (num(i.qty) > 1 ? ' x' + num(i.qty) : '')).join(', ')) + '</div></div>' +
    '<div class="r"><div>' + rp(t.total) + '</div><span class="badge ' + sCls(st) + '">' + st + '</span></div></button>';
}
function renderDay() {
  const js = jobsOn(sel);
  $('dtitle').textContent = fmtDate(sel);
  $('dcount').textContent = js.length ? js.length + ' job' : '';
  $('daylist').innerHTML = js.length ? js.map(j => jobCard(j)).join('') :
    '<div class="empty"><b>Belum ada job di tanggal ini</b>Tekan tombol + untuk menambah jadwal makeup.</div>';
}

// ---------- Ringkasan ----------
function renderSum() {
  const y = cur.getFullYear(), m = cur.getMonth();
  const pre = y + '-' + pad(m + 1);
  const js = db.jobs.filter(j => j.date.startsWith(pre) && !j.cancel);
  const tot = js.reduce((a, j) => { const t = jobTotals(j); a.total += t.total; a.paid += t.paid; a.due += t.due; return a; }, { total: 0, paid: 0, due: 0 });
  const done = js.filter(j => j.date < ymd(new Date())).length;
  $('stats').innerHTML = [
    ['Jumlah job', js.length + '', ''], ['Sudah lewat', done + ' dari ' + js.length, ''],
    ['Total nilai job', rp(tot.total), 'hl'], ['Sudah diterima', rp(tot.paid), ''],
    ['Sisa tagihan', rp(tot.due), 'hl'], ['Batal', db.jobs.filter(j => j.date.startsWith(pre) && j.cancel).length + ' job', '']
  ].map(([a, b, c]) => '<div class="' + c + '"><small>' + a + '</small><strong>' + esc(b) + '</strong></div>').join('');
  const last = new Date(y, m + 1, 0).getDate();
  const wk = [];
  for (let s = 1; s <= last; s += 7) {
    const e = Math.min(last, s + 6);
    const v = js.filter(j => { const d = +j.date.slice(8); return d >= s && d <= e; }).reduce((a, j) => a + jobTotals(j).total, 0);
    wk.push([s + '–' + e, v]);
  }
  const mx = Math.max(1, ...wk.map(w => w[1]));
  $('bars').innerHTML = wk.map(([l, v]) => '<div class="bar"><span>Tgl ' + l + '</span><span><i style="width:' + (v / mx * 100).toFixed(1) + '%"></i></span><span>' + rp(v) + '</span></div>').join('');
  const up = db.jobs.filter(j => !j.cancel && jobTotals(j).due > 0).sort((a, b) => a.date.localeCompare(b.date));
  $('unpaid').innerHTML = up.length ? up.map(j => jobCard(j, true)).join('') : '<div class="empty">Semua job sudah lunas.</div>';
}

// ---------- Customer ----------
function renderCust() {
  const q = $('csearch').value.trim().toLowerCase();
  const list = db.customers.filter(c => !q || c.name.toLowerCase().includes(q) || (c.phone || '').includes(q)).sort((a, b) => a.name.localeCompare(b.name));
  $('custlist').innerHTML = list.length ? list.map(c => {
    const js = db.jobs.filter(j => j.customerId === c.id && !j.cancel);
    const next = js.filter(j => j.date >= ymd(new Date())).sort((a, b) => a.date.localeCompare(b.date))[0];
    return '<button class="card" data-cust="' + esc(c.id) + '"><div class="b"><div class="t">' + esc(c.name) + '</div><div class="s">' + esc([c.phone, c.ig].filter(Boolean).join(' · ')) + '</div>' +
      (next ? '<div class="s">Berikutnya: ' + esc(fmtDate(next.date)) + '</div>' : '') + '</div><div class="r"><div>' + js.length + ' job</div><div class="s">' + rp(js.reduce((s, j) => s + jobTotals(j).total, 0)) + '</div></div></button>';
  }).join('') : '<div class="empty"><b>' + (q ? 'Tidak ditemukan' : 'Belum ada customer') + '</b>' + (q ? '' : 'Customer otomatis tersimpan saat membuat job, atau tekan + untuk menambah.') + '</div>';
}
let editCust = null;
function openCust(id) {
  editCust = id ? db.customers.find(c => c.id === id) : null;
  const c = editCust || {};
  $('ctitle').textContent = editCust ? 'Data customer' : 'Customer baru';
  ['name', 'phone', 'ig', 'addr', 'notes'].forEach(k => $('c-' + k).value = c[k] || '');
  $('cdel').style.display = editCust ? '' : 'none';
  $('cnewjob').style.display = editCust ? '' : 'none';
  const js = editCust ? db.jobs.filter(j => j.customerId === c.id).sort((a, b) => b.date.localeCompare(a.date)) : [];
  $('c-hist').innerHTML = js.length ? '<h3 class="sec" style="margin:20px 0 10px">Riwayat job (' + js.length + ')</h3><div class="list" style="padding:0">' + js.map(j => jobCard(j, true)).join('') + '</div>' : '';
  openSheet('s-cust');
}
$('csave').onclick = () => {
  const v = {}; ['name', 'phone', 'ig', 'addr', 'notes'].forEach(k => v[k] = $('c-' + k).value.trim());
  if (!v.name) { toast('Nama customer wajib diisi'); return; }
  if (editCust) Object.assign(editCust, v); else db.customers.push(Object.assign({ id: uid('c'), created: ymd(new Date()) }, v));
  save(); closeSheet(); renderAll(); toast('Customer tersimpan');
};
$('cdel').onclick = () => {
  const n = db.jobs.filter(j => j.customerId === editCust.id).length;
  if (n) { dialog('Customer ini masih punya ' + n + ' job. Hapus atau pindahkan job-nya dulu.', [['Tutup']]); return; }
  dialog('Hapus customer ' + editCust.name + '?', [['Batal'], ['Hapus', () => { db.customers = db.customers.filter(c => c !== editCust); save(); closeSheet(); renderAll(); }]]);
};
$('cnewjob').onclick = () => { const id = editCust.id; closeSheet(); openJob(null, id); };
$('csearch').oninput = renderCust;

// ---------- Form job ----------
let editJob = null, jItems = [], jCustId = null, jNewCust = null;
function openJob(id, custId) {
  editJob = id ? db.jobs.find(j => j.id === id) : null;
  const j = editJob || { date: sel, start: '06:00', end: '', event: EVENTS[0], pax: 1, transport: 0, disc: 0, paid: 0, items: [], loc: '', notes: '' };
  $('jtitle').textContent = editJob ? 'Ubah job' : 'Job baru';
  $('j-event').innerHTML = EVENTS.concat(j.event && !EVENTS.includes(j.event) ? [j.event] : []).map(e => '<option' + (e === j.event ? ' selected' : '') + '>' + esc(e) + '</option>').join('');
  $('j-date').value = j.date; $('j-start').value = j.start || ''; $('j-end').value = j.end || '';
  $('j-pax').value = j.pax || 1; $('j-loc').value = j.loc || ''; $('j-notes').value = j.notes || '';
  $('j-transport').value = num(j.transport).toLocaleString('id-ID');
  $('j-disc').value = num(j.disc).toLocaleString('id-ID');
  $('j-paid').value = num(j.paid).toLocaleString('id-ID');
  $('j-cancel').checked = !!j.cancel;
  $('jdel').style.display = editJob ? '' : 'none';
  jItems = (j.items || []).map(i => Object.assign({}, i));
  jCustId = j.customerId || custId || null; jNewCust = null;
  renderCustPick(''); renderItems(); renderPkgButtons();
  openSheet('s-job');
}
function renderCustPick(q) {
  const box = $('jcust');
  if (jCustId) {
    const c = db.customers.find(x => x.id === jCustId) || {};
    box.innerHTML = '<div class="picked"><div><b>' + esc(c.name) + '</b><br><small>' + esc(c.phone || '') + '</small></div><button id="jcchg">Ganti</button></div>';
    $('jcchg').onclick = () => { jCustId = null; renderCustPick(''); $('jcq').focus(); };
    return;
  }
  box.innerHTML = '<input class="inp" id="jcq" autocomplete="off" placeholder="Ketik nama customer" value="' + esc(q) + '"><div id="jcsug"></div>' +
    '<div class="row" id="jcnew" style="display:none"><input class="inp" id="jcphone" inputmode="tel" placeholder="No. WhatsApp (opsional)"><span class="note" style="align-self:center;margin:0">Customer baru akan dibuat</span></div>';
  const inp = $('jcq');
  const upd = () => {
    const v = inp.value.trim().toLowerCase();
    const m = v ? db.customers.filter(c => c.name.toLowerCase().includes(v) || (c.phone || '').includes(v)).slice(0, 6) : db.customers.slice().sort((a, b) => (b.created || '').localeCompare(a.created || '')).slice(0, 5);
    $('jcsug').innerHTML = m.length ? '<div class="sug">' + m.map(c => '<button data-pick="' + esc(c.id) + '">' + esc(c.name) + ' <small>' + esc(c.phone || '') + '</small></button>').join('') + '</div>' : '';
    const exact = db.customers.some(c => c.name.toLowerCase() === v);
    $('jcnew').style.display = v && !exact ? '' : 'none';
  };
  inp.oninput = upd; upd();
  $('jcsug').onclick = e => { const b = e.target.closest('[data-pick]'); if (b) { jCustId = b.dataset.pick; renderCustPick(''); } };
}
function renderItems() {
  $('j-items').innerHTML = jItems.length ? jItems.map((it, i) =>
    '<div class="it"><div class="nm">' + esc(it.name) + '<small>' + rp(num(it.price)) + ' · <a href="#" data-ep="' + i + '" style="color:var(--berry)">ubah harga</a></small></div>' +
    '<input data-q="' + i + '" inputmode="numeric" value="' + num(it.qty) + '" aria-label="Jumlah"><button class="x" data-rm="' + i + '" aria-label="Hapus">&#215;</button></div>').join('') :
    '<div class="it" style="display:block;color:var(--mute);font-size:14px">Pilih paket di bawah ini.</div>';
  renderTot();
}
function renderPkgButtons() {
  $('j-addpk').innerHTML = db.settings.packages.map(p => '<button data-add="' + esc(p.id) + '">+ ' + esc(p.name) + '</button>').join('') + '<button data-add="_custom">+ Layanan lain</button>';
}
function renderTot() {
  const t = jobTotals({ items: jItems, transport: $('j-transport').value, disc: $('j-disc').value, paid: $('j-paid').value });
  $('j-tot').innerHTML = '<div><span>Subtotal paket</span><span>' + rp(t.sub) + '</span></div>' +
    (num($('j-transport').value) ? '<div><span>Transport</span><span>' + rp(num($('j-transport').value)) + '</span></div>' : '') +
    (num($('j-disc').value) ? '<div><span>Diskon</span><span>−' + rp(num($('j-disc').value)) + '</span></div>' : '') +
    '<div class="g"><span>Total</span><span>' + rp(t.total) + '</span></div>' +
    '<div><span>Sudah dibayar</span><span>' + rp(t.paid) + '</span></div><div><span><b>Sisa</b></span><span><b>' + rp(t.due) + '</b></span></div>';
}
$('j-addpk').onclick = e => {
  const b = e.target.closest('[data-add]'); if (!b) return;
  if (b.dataset.add === '_custom') { priceDialog(null); return; }
  const p = db.settings.packages.find(x => x.id === b.dataset.add);
  const ex = jItems.find(i => i.name === p.name);
  if (ex) ex.qty = num(ex.qty) + 1; else jItems.push({ name: p.name, qty: 1, price: num(p.price) });
  renderItems();
};
$('j-items').oninput = e => { const i = e.target.dataset.q; if (i != null) { jItems[i].qty = num(e.target.value); renderTot(); } };
$('j-items').onclick = e => {
  const rm = e.target.closest('[data-rm]');
  if (rm) { jItems.splice(+rm.dataset.rm, 1); renderItems(); return; }
  const ep = e.target.closest('[data-ep]');
  if (ep) { e.preventDefault(); priceDialog(+ep.dataset.ep); }
};
function priceDialog(i) {
  const it = i == null ? { name: '', price: 0 } : jItems[i];
  $('dlgt').textContent = i == null ? 'Tambah layanan lain' : 'Ubah harga: ' + it.name;
  const b = $('dlgb');
  b.innerHTML = (i == null ? '<input class="inp" id="pd-n" placeholder="Nama layanan" style="flex-basis:100%">' : '') +
    '<input class="inp" id="pd-p" inputmode="numeric" placeholder="Harga" value="' + (num(it.price) || '') + '" style="flex-basis:100%"><button class="btn" id="pd-c">Batal</button><button class="btn pri" id="pd-o">Simpan</button>';
  $('dlg').classList.add('on');
  $('pd-c').onclick = () => $('dlg').classList.remove('on');
  $('pd-o').onclick = () => {
    if (i == null) { const n = $('pd-n').value.trim(); if (!n) { toast('Isi nama layanan'); return; } jItems.push({ name: n, qty: 1, price: num($('pd-p').value) }); }
    else it.price = num($('pd-p').value);
    $('dlg').classList.remove('on'); renderItems();
  };
}
['j-transport', 'j-disc', 'j-paid'].forEach(i => { moneyInput($(i)); $(i).addEventListener('input', renderTot); });

$('jsave').onclick = () => {
  if (!jCustId) {
    const name = ($('jcq') ? $('jcq').value : '').trim();
    if (!name) { toast('Pilih atau ketik nama customer'); return; }
    const ex = db.customers.find(c => c.name.toLowerCase() === name.toLowerCase());
    if (ex) jCustId = ex.id;
    else { const c = { id: uid('c'), name, phone: ($('jcphone') || {}).value || '', ig: '', addr: '', notes: '', created: ymd(new Date()) }; db.customers.push(c); jCustId = c.id; }
  }
  const date = $('j-date').value;
  if (!date) { toast('Tanggal wajib diisi'); return; }
  if (!jItems.length) { toast('Pilih minimal satu paket layanan'); return; }
  const v = { customerId: jCustId, event: $('j-event').value, date, start: $('j-start').value, end: $('j-end').value, pax: num($('j-pax').value) || 1, loc: $('j-loc').value.trim(),
    items: jItems.filter(i => num(i.qty) > 0), transport: num($('j-transport').value), disc: num($('j-disc').value), paid: num($('j-paid').value), notes: $('j-notes').value.trim(), cancel: $('j-cancel').checked };
  const clash = db.jobs.filter(j => j !== editJob && !j.cancel && j.date === date && j.start && j.start === v.start);
  const finish = () => {
    if (editJob) Object.assign(editJob, v);
    else {
      const pre = date.slice(0, 7).replace('-', '');
      const seq = db.jobs.filter(j => (j.inv || '').includes('/' + pre + '/')).length + 1;
      db.jobs.push(Object.assign({ id: uid('j'), inv: 'INV/' + pre + '/' + String(seq).padStart(3, '0'), created: ymd(new Date()) }, v));
    }
    sel = date; const d = parseYmd(date); cur = new Date(d.getFullYear(), d.getMonth(), 1);
    save(); closeSheet(); renderAll(); toast('Job tersimpan');
    if (stack.includes('s-detail') && editJob) renderInvoice(editJob);
  };
  if (clash.length) dialog('Sudah ada job lain di ' + fmtDate(date) + ' jam ' + v.start + ' (' + custName(clash[0].customerId) + '). Tetap simpan?', [['Batal'], ['Tetap simpan', finish]]);
  else finish();
};
$('jdel').onclick = () => dialog('Hapus job ini? Job yang dihapus juga hilang dari backup Excel.', [['Batal'], ['Hapus', () => {
  db.jobs = db.jobs.filter(j => j !== editJob); save(); while (stack.length) closeSheet(); renderAll(); toast('Job dihapus');
}]]);

// ---------- Detail & invoice ----------
let detJob = null;
function openDetail(id) { detJob = db.jobs.find(j => j.id === id); if (!detJob) return; renderInvoice(detJob); openSheet('s-detail'); }
function renderInvoice(j) {
  const s = db.settings, c = db.customers.find(x => x.id === j.customerId) || {}, t = jobTotals(j), st = status(j);
  $('invoice').innerHTML = '<div class="inv"><div class="top"><div><div class="biz">' + esc(s.biz || 'Nama usaha MUA') + '</div><div class="note" style="margin-top:2px">' + esc([s.phone, s.ig, s.addr].filter(Boolean).join(' · ') || 'Lengkapi profil usaha di Pengaturan') + '</div></div>' +
    '<div class="meta"><b>INVOICE</b>' + esc(j.inv || '') + '<br>Dibuat ' + esc(fmtDate(j.created || ymd(new Date()))) + '</div></div>' +
    '<div class="two"><div><small>Ditagihkan kepada</small><b>' + esc(c.name || '') + '</b><br>' + esc(c.phone || '') + '</div>' +
    '<div><small>Acara</small><b>' + esc(j.event || '') + '</b><br>' + esc(fmtDate(j.date)) + (j.start ? ', ' + esc(j.start) + (j.end ? '–' + esc(j.end) : '') : '') + '<br>' + esc(j.loc || '') + '</div></div>' +
    '<table><thead><tr><th>Layanan</th><th class="n">Qty</th><th class="n">Harga</th><th class="n">Jumlah</th></tr></thead><tbody>' +
    (j.items || []).map(i => '<tr><td>' + esc(i.name) + '</td><td class="n">' + num(i.qty) + '</td><td class="n">' + rp(num(i.price)) + '</td><td class="n">' + rp(num(i.qty) * num(i.price)) + '</td></tr>').join('') +
    '</tbody></table><div class="sum"><div><span>Subtotal</span><span>' + rp(t.sub) + '</span></div>' +
    (num(j.transport) ? '<div><span>Transport</span><span>' + rp(num(j.transport)) + '</span></div>' : '') +
    (num(j.disc) ? '<div><span>Diskon</span><span>−' + rp(num(j.disc)) + '</span></div>' : '') +
    '<div class="g"><span>Total</span><span>' + rp(t.total) + '</span></div><div><span>Sudah dibayar</span><span>' + rp(t.paid) + '</span></div>' +
    '<div class="due"><span>Sisa pembayaran</span><span>' + rp(t.due) + '</span></div>' + (st === 'Lunas' ? '<div style="justify-content:flex-end"><span class="paid">LUNAS</span></div>' : '') + (st === 'Batal' ? '<div style="justify-content:flex-end"><span class="badge s-batal">DIBATALKAN</span></div>' : '') + '</div>' +
    (s.bank ? '<div class="foot"><b style="color:var(--ink)">Pembayaran ke:</b>\n' + esc(s.bank) + '</div>' : '') +
    (j.notes ? '<div class="foot"><b style="color:var(--ink)">Catatan:</b> ' + esc(j.notes) + '</div>' : '') +
    (s.foot ? '<div class="foot">' + esc(s.foot) + '</div>' : '') + '</div>';
}
function invoiceText(j) {
  const s = db.settings, c = db.customers.find(x => x.id === j.customerId) || {}, t = jobTotals(j);
  return ['*INVOICE ' + (j.inv || '') + '*', s.biz, '', 'Kepada: ' + (c.name || ''), 'Acara: ' + j.event, 'Tanggal: ' + fmtDate(j.date) + (j.start ? ', jam ' + j.start : ''), 'Lokasi: ' + (j.loc || '-'), '',
    ...(j.items || []).map(i => '- ' + i.name + ' x' + num(i.qty) + ' = ' + rp(num(i.qty) * num(i.price))),
    num(j.transport) ? 'Transport: ' + rp(num(j.transport)) : '', num(j.disc) ? 'Diskon: -' + rp(num(j.disc)) : '',
    '*Total: ' + rp(t.total) + '*', 'Sudah dibayar: ' + rp(t.paid), '*Sisa: ' + rp(t.due) + '*', '', s.bank ? 'Pembayaran ke:\n' + s.bank : '', '', s.foot || ''].filter((l, i, a) => l !== '' || a[i - 1] !== '').join('\n').trim();
}
$('dedit').onclick = () => openJob(detJob.id);
$('dprint').onclick = () => { if (A) A.printPage('Invoice ' + (detJob.inv || '').replace(/\//g, '-')); else window.print(); };
$('dwa').onclick = () => {
  const c = db.customers.find(x => x.id === detJob.customerId) || {};
  let p = String(c.phone || '').replace(/[^\d]/g, '');
  if (p.startsWith('0')) p = '62' + p.slice(1);
  const url = 'https://wa.me/' + p + '?text=' + encodeURIComponent(invoiceText(detJob));
  if (A) A.openUrl(url); else window.open(url, '_blank');
};
$('dcopy').onclick = async () => {
  const txt = invoiceText(detJob);
  try { await navigator.clipboard.writeText(txt); toast('Teks invoice disalin'); }
  catch (e) { const ta = document.createElement('textarea'); ta.value = txt; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); toast('Teks invoice disalin'); }
};

// ---------- Pengaturan ----------
const SKEYS = ['nick', 'biz', 'phone', 'ig', 'addr', 'bank', 'foot'];
function fillSettings() { SKEYS.forEach(k => $('s-' + k).value = db.settings[k] || ''); renderPk(); renderBackup(); }
$('ssave').onclick = () => { SKEYS.forEach(k => db.settings[k] = $('s-' + k).value.trim()); save(); toast('Profil tersimpan'); };
function renderPk() {
  $('pklist').innerHTML = db.settings.packages.map((p, i) => '<div class="it" style="grid-template-columns:minmax(0,1fr) 120px 34px"><div class="nm">' + esc(p.name) + '</div>' +
    '<input data-pp="' + i + '" inputmode="numeric" value="' + num(p.price).toLocaleString('id-ID') + '" aria-label="Harga ' + esc(p.name) + '" style="text-align:right"><button class="x" data-pr="' + i + '" aria-label="Hapus">&#215;</button></div>').join('') ||
    '<div class="it" style="display:block;color:var(--mute)">Belum ada paket.</div>';
}
$('pklist').addEventListener('change', e => { const i = e.target.dataset.pp; if (i != null) { db.settings.packages[i].price = num(e.target.value); e.target.value = num(e.target.value).toLocaleString('id-ID'); save(); } });
$('pklist').onclick = e => { const b = e.target.closest('[data-pr]'); if (b) { const p = db.settings.packages[+b.dataset.pr]; dialog('Hapus paket ' + p.name + '? Job lama tidak berubah.', [['Batal'], ['Hapus', () => { db.settings.packages.splice(+b.dataset.pr, 1); save(); renderPk(); }]]); } };
$('pk-add').onclick = () => {
  const n = $('pk-name').value.trim(); if (!n) { toast('Isi nama paket'); return; }
  db.settings.packages.push({ id: uid('p'), name: n, price: num($('pk-price').value) });
  $('pk-name').value = ''; $('pk-price').value = ''; save(); renderPk();
};
moneyInput($('pk-price'));
$('bnow').onclick = () => backupExcel(true);
$('brestore').onclick = () => {
  if (A) A.pickExcel();
  else { const i = document.createElement('input'); i.type = 'file'; i.multiple = true; i.accept = '.xlsx';
    i.onchange = async () => { const out = []; for (const f of i.files) { const b = new Uint8Array(await f.arrayBuffer()); let s = ''; b.forEach(x => s += String.fromCharCode(x)); out.push({ name: f.name, b64: btoa(s) }); } window.onExcelPicked(out); }; i.click(); }
};

// ---------- Navigasi & event ----------
function renderAll() { renderTitle(); renderCal(); if (view === 'home') renderHome(); if (view === 'cust') renderCust(); if (view === 'sum') renderSum(); }
$('grid').onclick = e => {
  const b = e.target.closest('[data-d]'); if (!b) return;
  if (sel === b.dataset.d && jobsOn(sel).length === 0) { openJob(null); return; }
  sel = b.dataset.d;
  const d = parseYmd(sel);
  if (d.getMonth() !== cur.getMonth()) { cur = new Date(d.getFullYear(), d.getMonth(), 1); renderTitle(); }
  renderCal();
};
document.addEventListener('click', e => {
  const j = e.target.closest('[data-job]'); if (j) { openDetail(j.dataset.job); return; }
  const c = e.target.closest('[data-cust]'); if (c) openCust(c.dataset.cust);
});
$('prev').onclick = () => { cur.setMonth(cur.getMonth() - 1); renderAll(); };
$('next').onclick = () => { cur.setMonth(cur.getMonth() + 1); renderAll(); };
$('todayb').onclick = () => { const t = new Date(); cur = new Date(t.getFullYear(), t.getMonth(), 1); sel = ymd(t); renderAll(); };
$('nav').onclick = e => { const b = e.target.closest('[data-v]'); if (b) setView(b.dataset.v); };
$('fab').onclick = () => view === 'cust' ? openCust(null) : openJob(null);
let sx = null;
$('grid').addEventListener('touchstart', e => sx = e.touches[0].clientX, { passive: true });
$('grid').addEventListener('touchend', e => { if (sx == null) return; const dx = e.changedTouches[0].clientX - sx; sx = null; if (Math.abs(dx) > 70) (dx < 0 ? $('next') : $('prev')).click(); });

// ---------- Beranda / launcher ----------
function nowHM() { const d = new Date(); return pad(d.getHours()) + ':' + pad(d.getMinutes()); }
function greetWord() { const h = new Date().getHours(); return h < 4 ? 'Selamat malam' : h < 11 ? 'Selamat pagi' : h < 15 ? 'Selamat siang' : h < 18 ? 'Selamat sore' : 'Selamat malam'; }
const CUTE = [
  'Jangan lupa cuci kuas & sponge, ya!',
  'Minum air putih dulu sebelum berangkat.',
  'Cek kit makeup: foundation, lashes, setting spray.',
  'Senyum dulu, hari ini pasti cantik hasilnya.',
  'Baterai ring light sudah dicas?'
];
function renderClock() {
  const d = new Date();
  $('h-clock').textContent = pad(d.getHours()) + '.' + pad(d.getMinutes());
  $('h-date').textContent = HARI[d.getDay()] + ', ' + d.getDate() + ' ' + BULAN[d.getMonth()];
}
function daysUntil(s) { const t = new Date(); t.setHours(0, 0, 0, 0); return Math.round((parseYmd(s) - t) / 86400000); }
function renderHome() {
  renderClock();
  const nick = (db.settings.nick || '').trim();
  const today = ymd(new Date());
  const tj = jobsOn(today).filter(j => !j.cancel);
  const tip = CUTE[new Date().getDate() % CUTE.length];
  $('h-greet').innerHTML = esc(greetWord() + (nick ? ', ' + nick : '') + '!') + '<small>' + esc(tj.length ? 'Ada ' + tj.length + ' job hari ini. Semangat!' : tip) + '</small>';
  $('h-cnt').textContent = tj.length ? tj.length + ' job' : '';
  const hm = nowHM();
  $('h-today').innerHTML = tj.length ? tj.map(j => {
    const live = j.start && j.start <= hm && (j.end ? hm < j.end : false);
    return '<button class="tj" data-job="' + esc(j.id) + '"><span class="tm' + (live ? ' now' : '') + '">' + esc(j.start || '--:--') + '</span><span><b>' + esc(custName(j.customerId) || 'Tanpa nama') + (live ? ' <span class="pill">sedang jalan</span>' : '') + '</b><small>' + esc([j.event, j.loc].filter(Boolean).join(' · ')) + '</small></span></button>';
  }).join('') : '<div class="hempty"><svg viewBox="0 0 60 60" aria-hidden="true"><circle cx="30" cy="32" r="22" fill="#f8bbd0"/><path d="M19 30q3-3 6 0M35 30q3-3 6 0" stroke="#3b2230" stroke-width="2.4" fill="none" stroke-linecap="round"/><ellipse cx="18" cy="37" rx="4" ry="2.6" fill="#f48fb1"/><ellipse cx="42" cy="37" rx="4" ry="2.6" fill="#f48fb1"/><path d="M27 39q3 2.5 6 0" stroke="#3b2230" stroke-width="2.2" fill="none" stroke-linecap="round"/><path d="M44 8l1.5 4 4 1.5-4 1.5-1.5 4-1.5-4-4-1.5 4-1.5z" fill="#c2185b"/></svg><span>Belum ada job hari ini.<br>Waktunya istirahat dan rapikan kit makeup.</span></div>';
  const nx = db.jobs.filter(j => !j.cancel && j.date > today).sort((a, b) => (a.date + a.start).localeCompare(b.date + b.start))[0];
  $('h-next').style.display = nx ? '' : 'none';
  if (nx) {
    const n = daysUntil(nx.date);
    $('h-next').innerHTML = '<div class="hc-head"><h3>Berikutnya</h3><span>' + (n === 1 ? 'besok' : n + ' hari lagi') + '</span></div><button class="tj" data-job="' + esc(nx.id) + '"><span class="tm">' + esc(nx.start || '--:--') + '</span><span><b>' + esc(custName(nx.customerId)) + '</b><small>' + esc(fmtDate(nx.date) + (nx.event ? ' · ' + nx.event : '')) + '</small></span></button>';
  }
  const pre = today.slice(0, 7);
  const mj = db.jobs.filter(j => j.date.startsWith(pre) && !j.cancel);
  const due = db.jobs.filter(j => !j.cancel).reduce((a, j) => a + jobTotals(j).due, 0);
  $('h-stat').innerHTML = 'Bulan ini <span class="pill">' + mj.length + ' job</span>' + (due ? ' Belum dibayar <span class="pill">' + esc(rp(due)) + '</span>' : '');
  renderBanner();
  renderDock();
}
function renderBanner() {
  let show = false;
  try { show = !!(A && A.isDefaultLauncher && !A.isDefaultLauncher() && !db.settings.hideLauncherTip); } catch (e) {}
  $('h-banner').innerHTML = show ? '<div class="hbanner"><div>Jadikan MUA Jadwal sebagai layar utama HP?</div><button class="go" id="hb-go">Atur</button><button class="no" id="hb-no" aria-label="Sembunyikan">&#215;</button></div>' : '';
  if (show) {
    $('hb-go').onclick = () => A.openHomeSettings();
    $('hb-no').onclick = () => { db.settings.hideLauncherTip = true; save(); renderBanner(); };
  }
}
let apps = [];
const PREF = [/^com\.whatsapp$/, /^com\.whatsapp\.w4b$/, /^com\.instagram\.android$/, /camera|kamera/i, /photos|gallery|galeri/i, /^com\.zhiliaoapp\.musically$|^com\.ss\.android\.ugc/];
window.onApps = list => {
  apps = (list || []).slice().sort((a, b) => a.label.localeCompare(b.label, 'id'));
  if (!Array.isArray(db.settings.dock) && apps.length) {
    const pick = [];
    PREF.forEach(re => { const a = apps.find(x => (re.test(x.pkg) || re.test(x.label)) && !pick.includes(x.pkg)); if (a && pick.length < 5) pick.push(a.pkg); });
    db.settings.dock = pick; save();
  }
  renderDock(); if (stack.includes('s-apps')) renderApps();
};
const appBtn = a => '<button class="app" data-app="' + esc(a.pkg) + '"><img alt="" src="' + (String(a.icon).startsWith('data:image/') ? a.icon : '') + '"><span>' + esc(a.label) + '</span></button>';
function renderDock() {
  const dock = (db.settings.dock || []).map(p => apps.find(a => a.pkg === p)).filter(Boolean).slice(0, 5);
  $('dock').innerHTML = dock.map(appBtn).join('') + '<button class="app all" id="dock-all" aria-label="Semua aplikasi"><span class="ph"><svg viewBox="0 0 24 24" fill="#fff"><circle cx="6" cy="6" r="2.2"/><circle cx="12" cy="6" r="2.2"/><circle cx="18" cy="6" r="2.2"/><circle cx="6" cy="12" r="2.2"/><circle cx="12" cy="12" r="2.2"/><circle cx="18" cy="12" r="2.2"/><circle cx="6" cy="18" r="2.2"/><circle cx="12" cy="18" r="2.2"/><circle cx="18" cy="18" r="2.2"/></svg></span><span>Semua</span></button>';
  $('dock').style.gridTemplateColumns = 'repeat(' + (dock.length + 1) + ',minmax(0,1fr))';
}
function renderApps() {
  const q = $('asearch').value.trim().toLowerCase();
  const list = apps.filter(a => !q || a.label.toLowerCase().includes(q));
  $('agrid').innerHTML = list.length ? list.map(appBtn).join('') : '<div class="empty" style="grid-column:1/-1">' + (apps.length ? 'Aplikasi tidak ditemukan' : 'Memuat aplikasi…') + '</div>';
}
function openApps() { $('asearch').value = ''; renderApps(); openSheet('s-apps'); }
$('asearch').oninput = renderApps;
function launch(pkg) {
  const a = apps.find(x => x.pkg === pkg); if (!a) return;
  if (A && A.launchApp) A.launchApp(a.pkg, a.cls); else toast('Membuka ' + a.label);
}
function appMenu(pkg) {
  const a = apps.find(x => x.pkg === pkg); if (!a) return;
  const d = db.settings.dock || [];
  const inDock = d.includes(pkg);
  const btns = [['Batal']];
  if (A && A.appInfo) btns.push(['Info aplikasi', () => A.appInfo(pkg)]);
  btns.push([inDock ? 'Hapus dari dock' : 'Tambah ke dock', () => {
    if (inDock) db.settings.dock = d.filter(p => p !== pkg);
    else { if (d.length >= 5) { toast('Dock penuh (maks 5). Hapus satu dulu.'); return; } db.settings.dock = d.concat(pkg); }
    save(); renderDock(); toast(inDock ? 'Dihapus dari dock' : 'Ditambahkan ke dock');
  }]);
  dialog(a.label, btns);
}
let lpTimer = null, lpFired = false;
document.addEventListener('pointerdown', e => {
  const b = e.target.closest('[data-app]'); if (!b) return;
  lpFired = false; clearTimeout(lpTimer);
  lpTimer = setTimeout(() => { lpFired = true; if (navigator.vibrate) try { navigator.vibrate(20); } catch (x) {} appMenu(b.dataset.app); }, 520);
});
['pointerup', 'pointercancel', 'pointermove'].forEach(t => document.addEventListener(t, e => { if (t !== 'pointermove' || Math.abs(e.movementY) + Math.abs(e.movementX) > 6) clearTimeout(lpTimer); }));
document.addEventListener('contextmenu', e => { if (e.target.closest('[data-app]')) e.preventDefault(); });
document.addEventListener('click', e => {
  if (e.target.closest('#dock-all')) { openApps(); return; }
  const b = e.target.closest('[data-app]'); if (!b) return;
  if (lpFired) { lpFired = false; return; }
  launch(b.dataset.app);
  if (stack.includes('s-apps')) setTimeout(() => { while (stack.length) closeSheet(); }, 400);
});
$('v-home').addEventListener('click', e => {
  const q = e.target.closest('[data-qa]'); if (!q) return;
  const k = q.dataset.qa;
  if (k === 'job') { sel = ymd(new Date()); openJob(null); }
  else setView(k);
});
window.goHome = () => { $('dlg').classList.remove('on'); while (stack.length) closeSheet(); setView('home'); };
window.onResumeApp = () => { if (view === 'home') renderHome(); if (A && A.requestApps) A.requestApps(); };
setInterval(() => { if (view === 'home' && !document.hidden) renderClock(); }, 10000);
document.addEventListener('visibilitychange', () => { if (!document.hidden && view === 'home') renderHome(); });
function sampleApps() {
  const mk = (pkg, label, c1, c2, ch) => ({ pkg, cls: pkg, label, icon: 'data:image/svg+xml;base64,' + btoa('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48"><defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="' + c1 + '"/><stop offset="1" stop-color="' + c2 + '"/></linearGradient></defs><rect width="48" height="48" rx="14" fill="url(#g)"/><text x="24" y="31" font-family="sans-serif" font-size="20" font-weight="700" fill="#fff" text-anchor="middle">' + ch + '</text></svg>') });
  return [mk('com.whatsapp', 'WhatsApp', '#5be37b', '#1ea952', 'W'), mk('com.instagram.android', 'Instagram', '#feda75', '#d62976', 'I'), mk('com.sec.android.app.camera', 'Kamera', '#90a4ae', '#455a64', 'K'),
    mk('com.google.android.apps.photos', 'Foto', '#ffd54f', '#f06292', 'F'), mk('com.zhiliaoapp.musically', 'TikTok', '#333', '#000', 'T'), mk('com.android.chrome', 'Chrome', '#64b5f6', '#1e88e5', 'C'),
    mk('com.google.android.gm', 'Gmail', '#ef9a9a', '#e53935', 'G'), mk('com.shopee.id', 'Shopee', '#ffab91', '#f4511e', 'S'), mk('com.google.android.apps.maps', 'Maps', '#a5d6a7', '#43a047', 'M'), mk('com.android.settings', 'Setelan', '#b0bec5', '#607d8b', 'S')];
}

load();
fillSettings();
renderCal();
setView('home');
if (A && A.requestApps) A.requestApps(); else setTimeout(() => window.onApps(sampleApps()), 50);
}
