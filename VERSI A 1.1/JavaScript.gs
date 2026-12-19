<script>
'use strict';
/* =====================================================================
   LIWET SQUADRT — JavaScript.html
   Prinsip instant UX: (1) SPA murni, navigasi 0ms dari memori; (2) Optimistic UI + localStorage
   (stale-while-revalidate); (3) server hanya dipanggil untuk data (1 panggilan komposit `bootstrap`);
   (4) tulis ke server di latar belakang, rollback otomatis bila gagal.
   ===================================================================== */
const $ = (s, r) => (r || document).querySelector(s);
const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
const rp = n => 'Rp ' + Math.round(Number(n) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
const rpS = n => { n = Number(n) || 0; return Math.abs(n) >= 1e6 ? 'Rp ' + (n / 1e6).toFixed(1).replace('.', ',') + ' Jt' : rp(n); };
const BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
const BLN_F = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const perLbl = p => { const a = String(p || '').split('-'); return a.length === 2 ? BLN[+a[1] - 1] + ' ' + a[0] : p || ''; };
const tglI = s => { const a = String(s || '').split('-'); return a.length === 3 ? (+a[2]) + ' ' + BLN[+a[1] - 1] + ' ' + a[0] : (s || '-'); };
const pad2 = n => ('0' + n).slice(-2);
const todayStr = () => { const d = new Date(); return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); };
const umur = s => { const b = new Date(s); if (isNaN(b)) return 0; const n = new Date(); let a = n.getFullYear() - b.getFullYear(); if (n < new Date(n.getFullYear(), b.getMonth(), b.getDate())) a--; return Math.max(a, 0); };
const sum = (a, f) => a.reduce((t, x) => t + (+f(x) || 0), 0);
const uniq = a => Array.from(new Set(a));
const PAL = ['#2152E0', '#16A34A', '#6D28D9', '#F97316', '#0E7F96', '#DC2626', '#F59E0B', '#64748B'];
const cssv = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();

const LS = {
  get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } },
  set(k, v) { try { localStorage.setItem(k, v); } catch (e) {} },
  del(k) { try { localStorage.removeItem(k); } catch (e) {} },
  json(k) { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } }
};

/* ---------------- State ---------------- */
const now0 = new Date();
const S = { token: null, d: null, page: 'beranda', charts: {}, dirty: new Set(), logos: { perumahan: '', daerah: '' }, brand: {}, msubmit: null, busy: 0,
  ui: { tahun: now0.getFullYear(), bulan: now0.getMonth() + 1, wq: '', wblok: '', whunian: '', wtab: 'kk', rq: '', rjk: '', ragama: '', rstatus: '', rhub: '',
    iper: '', ist: '', kastab: 'bulanan', ktipe: '', kkat: '', sst: '', sjenis: '', vq: '', vkat: '', lst: '', limit: {} } };
const ROLE_LBL = { warga: 'Warga', bendahara: 'Bendahara', sekretaris: 'Sekretaris', ketua: 'Ketua RT', admin: 'Admin IT' };
const role = () => S.d && S.d.user.peran;
const isP = (...r) => r.includes(role());
const D = () => S.d;

/* ---------------- Panggilan server ---------------- */
function call(fn, ...args) {
  return new Promise((res, rej) => {
    if (typeof google === 'undefined' || !google.script) return rej(new Error('Harus dijalankan sebagai Web App.'));
    google.script.run
      .withSuccessHandler(r => { if (r && r.sesi === false) { forceLogout(r.message); return rej(new Error('Sesi berakhir')); } res(r); })
      .withFailureHandler(e => rej(e))[fn](...args);
  });
}
function syncBar(on) {
  S.busy += on ? 1 : -1; if (S.busy < 0) S.busy = 0;
  const b = $('#sync'); if (!b) return;
  b.style.opacity = S.busy ? 1 : 0; b.style.width = S.busy ? '70%' : '100%';
  if (!S.busy) setTimeout(() => { b.style.width = '0'; }, 300);
}
function toast(msg, kind) {
  const t = document.createElement('div'); t.className = 'toast ' + (kind || 'ok'); t.setAttribute('role', 'status');
  t.innerHTML = `<span class="ms">${kind === 'err' ? 'error' : kind === 'sync' ? 'sync' : 'check_circle'}</span><span>${esc(msg)}</span>`;
  $('#toasts').appendChild(t); setTimeout(() => t.remove(), kind === 'err' ? 6000 : 3200);
}
function saveCache() { if (S.d) LS.set('lw_cache', JSON.stringify({ token: S.token, d: S.d })); }
const COLL = ['kk', 'warga', 'tagihan', 'pembayaran', 'kas', 'surat', 'laporan', 'konten', 'inventaris', 'peminjaman', 'users', 'log'];
const snap = () => JSON.stringify({ c: COLL.reduce((o, k) => (o[k] = S.d[k], o), {}), dash: S.d.dash, cfg: S.d.cfg });
function restore(s) { const x = JSON.parse(s); Object.assign(S.d, x.c); S.d.dash = x.dash; S.d.cfg = x.cfg; }
function merge(data) {
  if (!data) return;
  if (data.c) Object.assign(S.d, data.c);
  if (data.dash) S.d.dash = data.dash;
  if (data.cfg) S.d.cfg = Object.assign(S.d.cfg || {}, data.cfg);
  saveCache();
}
/** Optimistic mutation: apply() dijalankan seketika, server menyusul di latar belakang. */
function mut(fn, args, o) {
  o = o || {};
  const before = snap();
  if (o.apply) { o.apply(); if (['bendahara', 'ketua'].includes(role())) recalcDash(); }
  dirtyAll(); render(S.page);
  syncBar(true);
  call(fn, S.token, ...args).then(r => {
    if (!r.success) {
      restore(before); dirtyAll(); render(S.page);
      if (r.warning && o.onWarn) return o.onWarn(r);
      toast(r.message, 'err'); if (o.reopen) o.reopen();
      return;
    }
    merge(r.data); dirtyAll(); render(S.page); toast(r.message || 'Tersimpan.', 'ok');
    if (o.done) o.done(r.data);
  }).catch(e => {
    restore(before); dirtyAll(); render(S.page); toast('Koneksi gagal: ' + (e.message || e) + ' — perubahan dibatalkan.', 'err'); if (o.reopen) o.reopen();
  }).finally(() => syncBar(false));
}
/** Panggilan non-optimistic dengan indikator pada tombol. */
function act(fn, args, o) {
  o = o || {}; syncBar(true);
  return call(fn, S.token, ...args).then(r => {
    if (!r.success) { toast(r.message, 'err'); if (o.fail) o.fail(r); return r; }
    merge(r.data); dirtyAll(); render(S.page); if (r.message && !o.quiet) toast(r.message, 'ok'); if (o.done) o.done(r.data); return r;
  }).catch(e => { toast('Koneksi gagal: ' + (e.message || e), 'err'); if (o.fail) o.fail(e); }).finally(() => syncBar(false));
}
const tmp = p => p + Math.random().toString(36).slice(2, 9);

/* Hitung ulang agregat beranda secara lokal untuk Bendahara/Ketua (mirip dash_ server). */
function recalcDash() {
  const kk = {}; D().kk.forEach(k => kk[k.kk_id] = k); const per = {};
  D().tagihan.forEach(t => {
    if (t.jenis !== 'Iuran Bulanan' || !kk[t.kk_id]) return;
    const p = per[t.periode] = per[t.periode] || { total: 0, lunas: 0, menunggu: 0, blok: {} };
    const b = p.blok[kk[t.kk_id].blok] = p.blok[kk[t.kk_id].blok] || { total: 0, lunas: 0 };
    p.total++; b.total++; if (t.status === 'Lunas') { p.lunas++; b.lunas++; } else if (t.status === 'Menunggu Verifikasi') p.menunggu++;
  });
  D().dash = { periode: per, kkAktif: D().kk.filter(k => k.aktif === 'ya').length };
}

/* ---------------- Render terjadwal (0ms, dari memori) ---------------- */
const RENDER = {};      // diisi per halaman
const dirtyAll = () => Object.keys(PAGES).forEach(p => S.dirty.add(p));
function render(p) {
  if (!S.d || !PAGES[p]) return;
  const el = $('#p-' + p); if (!el) return;
  if (p === S.page || S.dirty.has(p)) {
    try { PAGES[p].render(el); S.dirty.delete(p); } catch (e) { console.error(e); el.innerHTML = `<div class="panel"><div class="note w">Gagal menampilkan halaman: ${esc(e.message)}</div></div>`; }
  }
  if (p === S.page) { renderTopR(); }
}

/* ---------------- Chart helper ---------------- */
const centerPlugin = { id: 'ct', afterDraw(c) {
  const o = c.options.plugins && c.options.plugins.ct; if (!o) return; const { ctx, chartArea: a } = c, x = (a.left + a.right) / 2, y = (a.top + a.bottom) / 2;
  ctx.save(); ctx.textAlign = 'center'; ctx.fillStyle = cssv('--ink'); ctx.font = '700 20px Poppins, sans-serif'; ctx.fillText(o.main, x, y + 2);
  ctx.font = '600 11px Inter, sans-serif'; ctx.fillStyle = cssv('--muted'); ctx.fillText(o.sub, x, y + 18); ctx.restore();
} };
if (typeof Chart !== 'undefined') { Chart.register(centerPlugin); Chart.defaults.font.family = 'Inter, sans-serif'; Chart.defaults.animation.duration = matchMedia('(prefers-reduced-motion: reduce)').matches ? 0 : 350; }
function mkChart(id, cfg) {
  if (S.charts[id]) { S.charts[id].destroy(); delete S.charts[id]; }
  const cv = document.getElementById(id); if (!cv) return;
  if (typeof Chart === 'undefined') { cv.parentNode.innerHTML = '<div class="empty">Grafik tidak tersedia (CDN Chart.js tidak termuat).</div>'; return; }
  cfg.options = Object.assign({ responsive: true, maintainAspectRatio: false }, cfg.options || {});
  S.charts[id] = new Chart(cv, cfg);
}
const donut = (id, labels, data, main, sub, colors) => mkChart(id, { type: 'doughnut', data: { labels, datasets: [{ data, backgroundColor: colors || PAL, borderWidth: 2, borderColor: cssv('--surface') }] },
  options: { cutout: '62%', plugins: { legend: { display: false }, ct: { main, sub }, tooltip: { callbacks: { label: c => ` ${c.label}: ${c.raw}` } } } } });
const legend = (labels, colors, vals) => `<div class="legend">${labels.map((l, i) => `<span><i style="background:${(colors || PAL)[i % 8]}"></i>${esc(l)}${vals ? ' — ' + vals[i] : ''}</span>`).join('')}</div>`;
const spark = (v, w, h) => {
  w = w || 70; h = h || 22; if (v.length < 2) return '<span class="num">—</span>';
  const mn = Math.min(...v), mx = Math.max(...v), r = mx - mn || 1, up = v[v.length - 1] >= v[0];
  const pts = v.map((x, i) => `${(i * (w - 4) / (v.length - 1) + 2).toFixed(1)},${(h - 3 - (x - mn) / r * (h - 6)).toFixed(1)}`).join(' ');
  return `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" aria-hidden="true"><polyline points="${pts}" fill="none" stroke="${up ? '#16A34A' : '#DC2626'}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
};

/* ---------------- Komponen HTML kecil ---------------- */
const BADGE = { 'Lunas': 'ok', 'Disetujui': 'ok', 'Selesai': 'ok', 'Baik': 'ok', 'Dikembalikan': 'ok', 'Menunggu Verifikasi': 'warn', 'Diajukan': 'info', 'Draf Sekretaris': 'warn', 'Diproses': 'warn', 'Rusak Ringan': 'warn', 'Dipinjam': 'info', 'Baru': 'info', 'Belum Bayar': 'mute', 'Ditolak': 'bad', 'Rusak Berat': 'bad', 'Tetap': 'ok', 'Kontrak/Kos': 'warn', 'Rumah kosong': 'mute', 'Otomatis': 'info', 'Manual': 'mute' };
const badge = (s, lbl) => `<span class="badge b-${BADGE[s] || 'mute'}">${esc(lbl || s)}</span>`;
const stat = (cls, ic, lb, nm, nt) => `<article class="stat s-${cls}"><div class="ic"><span class="ms">${ic}</span></div><div style="min-width:0"><span class="lb">${esc(lb)}</span><span class="nm">${nm}</span><span class="nt">${nt || '&nbsp;'}</span></div></article>`;
const empty = (ic, t) => `<div class="empty"><span class="ms">${ic}</span>${esc(t)}</div>`;
const btn = (act, txt, ic, cls, data) => `<button class="btn ${cls || ''}" data-act="${act}" ${Object.entries(data || {}).map(([k, v]) => `data-${k}="${esc(v)}"`).join(' ')}>${ic ? `<span class="ms">${ic}</span>` : ''}${esc(txt)}</button>`;
const sel = (name, opts, val, o) => { o = o || {}; return `<select class="in" name="${name}" ${o.bind ? `data-bind="${o.bind}" data-r="${o.r || ''}"` : ''} ${o.req ? 'data-req="1"' : ''} aria-label="${esc(o.label || name)}">${o.blank !== undefined ? `<option value="">${esc(o.blank)}</option>` : ''}${opts.map(x => { const v = Array.isArray(x) ? x[0] : x, l = Array.isArray(x) ? x[1] : x; return `<option value="${esc(v)}" ${String(v) === String(val) ? 'selected' : ''}>${esc(l)}</option>`; }).join('')}</select>`; };
function fld(label, name, o) {
  o = o || {}; const t = o.type || 'text', v = o.val == null ? '' : o.val;
  let inp;
  if (t === 'select') inp = sel(name, o.opts, v, { req: o.req, blank: o.blank, label });
  else if (t === 'textarea') inp = `<textarea class="in" name="${name}" ${o.req ? 'data-req="1"' : ''} placeholder="${esc(o.ph || '')}">${esc(v)}</textarea>`;
  else if (t === 'file') inp = `<input class="in" type="file" name="${name}" accept="${o.accept || 'image/*'}" style="padding-top:9px" ${o.req ? 'data-req="1"' : ''}>`;
  else inp = `<input class="in" type="${t}" name="${name}" value="${esc(v)}" ${o.req ? 'data-req="1"' : ''} ${o.max ? `maxlength="${o.max}"` : ''} ${o.pat ? `data-pat="${o.pat}"` : ''} ${o.inputmode ? `inputmode="${o.inputmode}"` : ''} ${o.min !== undefined ? `min="${o.min}"` : ''} placeholder="${esc(o.ph || '')}" autocomplete="off">`;
  return `<div class="fld ${o.full ? 'full' : ''}"><label>${esc(label)}${o.req ? ' <b>*</b>' : ''}</label>${inp}<span class="err" role="alert">${esc(o.msg || 'Wajib diisi.')}</span></div>`;
}
/** Validasi inline & baca nilai form. */
function readForm(root) {
  const out = {}; let ok = true, first = null;
  $$('[name]', root).forEach(el => {
    const f = el.closest('.fld'); let v = el.type === 'file' ? (el.files[0] || null) : el.value.trim(), bad = false;
    if (el.dataset.req && !v) bad = true;
    if (v && el.dataset.pat && !new RegExp(el.dataset.pat).test(v)) bad = true;
    if (el.type === 'number' && v !== '' && el.min !== '' && +v < +el.min) bad = true;
    if (f) f.classList.toggle('e', bad);
    if (bad && !first) first = el; if (bad) ok = false;
    out[el.name] = v;
  });
  if (first) first.focus();
  return ok ? out : null;
}
/* Kompres gambar di browser (maks ±1 MB). PDF diteruskan apa adanya bila kecil. */
function fileToData(file, o) {
  o = o || {};
  return new Promise((res, rej) => {
    if (!file) return res('');
    if (file.type === 'application/pdf') { if (file.size > 1.8e6) return rej(new Error('PDF maksimal ±1,8 MB.')); const r = new FileReader(); r.onload = () => res(r.result); r.onerror = () => rej(new Error('Gagal membaca berkas.')); return r.readAsDataURL(file); }
    if (!/^image\//.test(file.type)) return rej(new Error('Pilih berkas gambar (JPG/PNG) atau PDF.'));
    const img = new Image(), url = URL.createObjectURL(file);
    img.onload = () => {
      const max = o.max || 1280, k = Math.min(1, max / Math.max(img.width, img.height)), c = document.createElement('canvas');
      c.width = Math.round(img.width * k); c.height = Math.round(img.height * k); c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(url);
      res(o.png ? c.toDataURL('image/png') : c.toDataURL('image/jpeg', o.q || 0.72));
    };
    img.onerror = () => rej(new Error('Gambar tidak dapat dibaca.')); img.src = url;
  });
}

/* ---------------- Modal ---------------- */
function openModal(o) {
  $('#mTitle').textContent = o.title; $('#mBody').innerHTML = o.body;
  $('#mFoot').innerHTML = (o.foot === undefined ? [{ t: 'Batal', act: 'mclose', cls: 'ghost' }, { t: o.submit || 'Simpan', act: 'msubmit', cls: o.cls || '' }] : o.foot)
    .map(f => btn(f.act, f.t, f.ic, f.cls, f.data)).join('');
  S.msubmit = o.onSubmit || null; $('#modal').classList.add('on'); document.body.style.overflow = 'hidden';
  const f = $('#mBody input:not([type=hidden]),#mBody select,#mBody textarea'); if (f && !o.nofocus) setTimeout(() => f.focus(), 60);
}
function closeModal() { $('#modal').classList.remove('on'); document.body.style.overflow = ''; S.msubmit = null; if (S.mrev) { URL.revokeObjectURL(S.mrev); S.mrev = null; } }
const confirmBox = (title, msg, onYes, o) => openModal({ title, body: `<p style="margin:0">${msg}</p>${o && o.reason ? `<div class="fld" style="margin-top:12px"><label>${esc(o.reason)} <b>*</b></label><textarea class="in" name="alasan" data-req="1"></textarea><span class="err">Wajib diisi.</span></div>` : ''}`, submit: (o && o.yes) || 'Ya, lanjutkan', cls: (o && o.cls) || '',
  onSubmit: () => { const v = readForm($('#mBody')); if (!v) return; closeModal(); onYes(v); } });

/* ---------------- Berkas (selalu lewat server + hak akses, tampil di modal) ---------------- */
function b64Blob(b64, mime) { const bin = atob(b64), a = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) a[i] = bin.charCodeAt(i); return new Blob([a], { type: mime }); }
function showBlob(title, blob, name) {
  const url = URL.createObjectURL(blob); S.mrev = url;
  const body = blob.type === 'application/pdf'
    ? `<div class="prev"><iframe src="${url}" title="${esc(title)}"></iframe></div><div class="note" style="margin-top:10px">Jika pratinjau PDF kosong di HP, gunakan tombol Unduh.</div>`
    : `<div class="prev"><img src="${url}" alt="${esc(title)}"></div>`;
  openModal({ title, body, foot: [{ t: 'Tutup', act: 'mclose', cls: 'ghost' }, { t: 'Unduh', act: 'dl', ic: 'download', data: { name: name || title } }], nofocus: true });
  S.dlBlob = { url, name: name || title };
}
function viewFile(kind, id, title) {
  toast('Membuka berkas…', 'sync'); syncBar(true);
  call('getFile', S.token, kind, id).then(r => { if (!r.success) return toast(r.message, 'err'); const f = r.data; showBlob(title || f.name, b64Blob(f.data, f.mime), f.name + (f.mime === 'application/pdf' ? '.pdf' : '.jpg')); })
    .catch(e => toast('Gagal membuka berkas: ' + e.message, 'err')).finally(() => syncBar(false));
}
function downloadUrl(url, name) { const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove(); }
function downloadText(name, text, mime) { const b = new Blob(['\ufeff' + text], { type: mime || 'text/csv;charset=utf-8' }), u = URL.createObjectURL(b); downloadUrl(u, name); setTimeout(() => URL.revokeObjectURL(u), 3000); }
const csvCell = v => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
const toCsv = (head, rows) => [head, ...rows].map(r => r.map(csvCell).join(',')).join('\r\n');
function paged(key, list, per) { const n = S.ui.limit[key] || (per || 25); return { rows: list.slice(0, n), more: list.length > n, total: list.length }; }
const moreBtn = (key, p) => p.more ? `<div style="text-align:center;padding:10px">${btn('more', `Tampilkan lebih banyak (${p.total - p.rows.length} lagi)`, 'expand_more', 'ghost sm', { k: key })}</div>` : '';
/* ====================== NAVIGASI, LOGIN, BOOT ====================== */
const PAGES = {};
const ALLR = ['warga', 'bendahara', 'sekretaris', 'ketua', 'admin'];
const MENU = [
  { id: 'beranda', ic: 'home', t: 'Beranda', r: ALLR },
  { id: 'warga', ic: 'groups', t: 'Warga & KK', r: ['warga', 'bendahara', 'sekretaris', 'ketua'] },
  { id: 'iuran', ic: 'payments', t: 'Iuran', r: ['warga', 'bendahara', 'ketua'] },
  { id: 'kas', ic: 'account_balance_wallet', t: 'Kas & Laporan', r: ['warga', 'bendahara', 'sekretaris', 'ketua'] },
  { id: 'surat', ic: 'description', t: 'Surat', r: ['warga', 'sekretaris', 'ketua'] },
  { id: 'bsurat', ic: 'dashboard', t: 'Beranda Surat', r: ['warga', 'sekretaris', 'ketua'] },
  { id: 'inv', ic: 'inventory_2', t: 'Inventaris RT', r: ['warga', 'bendahara', 'sekretaris', 'ketua'] },
  { id: 'lapor', ic: 'campaign', t: 'Lapor Lingkungan', r: ['warga', 'bendahara', 'sekretaris', 'ketua'] },
  { id: 'info', ic: 'diversity_3', t: 'Pengurus & Info', r: ALLR },
  { id: 'set', ic: 'settings', t: 'Pengaturan', r: ALLR }
];
function buildNav() {
  $('#nav').innerHTML = MENU.filter(m => m.r.includes(role())).map(m => `<a data-act="go" data-p="${m.id}" role="link" tabindex="0" id="nv-${m.id}"><span class="ms">${m.ic}</span>${m.t}</a>`).join('') +
    `<a class="out" data-act="logout" role="link" tabindex="0"><span class="ms">logout</span>Keluar</a>`;
}
function go(p) {
  if (!PAGES[p] || !MENU.find(m => m.id === p && m.r.includes(role()))) p = 'beranda';
  S.page = p; LS.set('lw_page', p);
  $$('.page').forEach(e => e.classList.toggle('on', e.id === 'p-' + p));
  $$('.nav a').forEach(a => a.classList.toggle('on', a.id === 'nv-' + p));
  $('#ttl').textContent = PAGES[p].title; $('#sub').textContent = PAGES[p].sub || '';
  S.dirty.add(p); render(p); drawer(false); window.scrollTo(0, 0);
}
function drawer(v) { $('#sb').classList.toggle('open', v); $('#scrim').classList.toggle('on', v); }
function renderTopR() {
  const dark = document.documentElement.dataset.theme === 'dark';
  let h = '';
  if (S.page === 'beranda' && role() !== 'admin') {
    h += sel('tahun', yearList(), S.ui.tahun, { bind: 'tahun', r: 'page:beranda', label: 'Tahun' }) + sel('bulan', BLN_F.map((b, i) => [i + 1, b]), S.ui.bulan, { bind: 'bulan', r: 'page:beranda', label: 'Bulan' }) + btn('print', 'Cetak', 'print', 'violet');
  }
  h += `<button class="icon-btn" data-act="theme" aria-label="Ganti tema terang/gelap"><span class="ms">${dark ? 'light_mode' : 'dark_mode'}</span></button>`;
  h += `<span class="badge b-info" title="${esc(D().user.nama)}" style="min-height:32px">${esc(D().user.nama.split(' ')[0])} · ${ROLE_LBL[role()]}</span>`;
  const t = $('#topR'); t.innerHTML = h; $$('#topR select').forEach(s => { s.style.width = 'auto'; });
}
const yearList = () => { const y = new Set([now0.getFullYear(), S.ui.tahun]); D().kas.forEach(k => y.add(+kPer(k).substr(0, 4))); Object.keys(D().dash.periode).forEach(p => y.add(+p.substr(0, 4))); return Array.from(y).sort(); };
function setTheme(t) { document.documentElement.dataset.theme = t; LS.set('lw_theme', t); }
function showOnly(id) { ['boot', 'vLogin', 'vVerify', 'vApp'].forEach(x => $('#' + x).classList.toggle('hide', x !== id)); }
function forceLogout(msg) {
  const t = S.token; S.token = null; S.d = null; LS.del('lw_token'); LS.del('lw_cache'); LS.del('lw_page'); if (t) call('logout', t).catch(() => {});
  Object.values(S.charts).forEach(c => c.destroy()); S.charts = {}; $$('.page').forEach(p => p.innerHTML = ''); closeModal();
  showOnly('vLogin'); $('#inPin').value = ''; if (msg) { const e = $('#lgErr'); e.textContent = msg; e.classList.remove('hide'); }
}
function applyBrand() {
  const nm = (S.d && S.d.cfg.nama_perumahan) || S.brand.nama || '';
  const short = nm ? nm.replace(/^PERUMAHAN\s+/i, '') : 'SQUADRT';
  ['#sbSub', '#lgSub'].forEach(s => { $(s).textContent = short; });
  const lg = S.logos.perumahan || S.brand.logo;
  ['#sbLogo', '#lgLogo'].forEach(s => { $(s).innerHTML = lg ? `<img src="${lg}" alt="Logo perumahan">` : '<span class="ms" style="color:#fff;font-size:22px">apartment</span>'; });
}
function enterApp() {
  showOnly('vApp'); buildNav(); applyBrand(); S.ui.tahun = Math.max(S.ui.tahun, 0);
  initPeriod(); dirtyAll(); go(LS.get('lw_page') || 'beranda');
  $('#foot').innerHTML = `Data diperbarui ${new Date(D().serverTime).toLocaleString('id-ID')} &nbsp;|&nbsp; Sumber: Google Sheets LIWET SQUADRT`;
}
/** Periode default = bulan berjalan; bila belum ada data, pakai periode data terbaru. */
function initPeriod() {
  const cur = now0.getFullYear() + '-' + pad2(now0.getMonth() + 1);
  const ps = uniq([...D().kas.map(kPer), ...Object.keys(D().dash.periode)]).sort();
  const p = ps.includes(cur) || !ps.length ? cur : ps[ps.length - 1];
  S.ui.tahun = +p.substr(0, 4); S.ui.bulan = +p.substr(5, 2); S.ui.kasTahun = S.ui.tahun; S.ui.kasBulan = S.ui.bulan;
}
function refresh(silent) {
  syncBar(true);
  return call('bootstrap', S.token).then(r => {
    if (!r.success) { if (!silent) toast(r.message, 'err'); return; }
    const first = !S.d; S.d = r.data; saveCache(); if (first) enterApp(); else { buildNav(); applyBrand(); dirtyAll(); render(S.page); $('#foot').innerHTML = `Data diperbarui ${new Date(D().serverTime).toLocaleString('id-ID')} &nbsp;|&nbsp; Sumber: Google Sheets LIWET SQUADRT`; }
    call('getLogos', S.token).then(l => { if (l.success) { S.logos = l.data; LS.set('lw_logos', JSON.stringify(l.data)); applyBrand(); } }).catch(() => {});
  }).catch(e => { if (!S.d) { showOnly('vLogin'); $('#lgErr').textContent = 'Tidak dapat terhubung: ' + e.message; $('#lgErr').classList.remove('hide'); } else if (!silent) toast('Gagal memuat ulang: ' + e.message, 'err'); })
    .finally(() => syncBar(false));
}
function doLogin() {
  const v = readForm($('#vLogin')); const e = $('#lgErr'); e.classList.add('hide'); if (!v) return;
  const b = $('#btnLogin'); b.disabled = true; b.innerHTML = '<span class="ms">hourglass_top</span>Memeriksa…';
  call('login', v.inHp || $('#inHp').value, $('#inPin').value).then(r => {
    if (!r.success) { e.textContent = r.message; e.classList.remove('hide'); return; }
    S.token = r.data.token; LS.set('lw_token', S.token); S.d = null; showOnly('boot'); return refresh(false);
  }).catch(x => { e.textContent = 'Koneksi gagal: ' + x.message; e.classList.remove('hide'); })
    .finally(() => { b.disabled = false; b.innerHTML = '<span class="ms">login</span>Masuk'; });
}
function showVerify(code) {
  showOnly('vVerify'); const b = $('#vvBody'); b.innerHTML = '<div class="spin" style="margin:30px auto"></div>';
  call('verifySurat', code).then(r => {
    const d = r.data;
    if (!r.success || !d || !d.valid) { b.innerHTML = `<div class="big"><span class="ms" style="font-size:60px;color:#DC2626">cancel</span></div><h2>Surat Tidak Valid</h2><p style="color:var(--muted)">${esc(r.message || 'Kode tidak ditemukan atau surat belum disetujui.')}</p>`; return; }
    b.innerHTML = `${d.logo ? `<img src="${d.logo}" alt="Logo" style="height:64px;margin-bottom:8px">` : ''}<div style="font:700 13px var(--f-head)">${esc(d.perumahan)}</div>
      <div class="big"><span class="ms" style="font-size:60px;color:#16A34A">verified</span></div><h2>Surat Asli & Terdaftar</h2>
      <dl class="kv" style="text-align:left;margin-top:14px"><dt>Nomor</dt><dd>${esc(d.nomor)}</dd><dt>Jenis</dt><dd>${esc(d.jenis)}</dd><dt>Pemohon</dt><dd>${esc(d.pemohon)}</dd><dt>Disetujui</dt><dd>${tglI(d.tanggal)}</dd></dl>
      <p style="font-size:12px;color:var(--muted);margin-top:14px">Verifikasi ini bukan tanda tangan elektronik tersertifikasi.</p>`;
  }).catch(e => { b.innerHTML = `<h2>Gagal memeriksa</h2><p>${esc(e.message)}</p>`; });
}

/* ====================== BERANDA ====================== */
const kPer = k => k.periode || String(k.tanggal).substr(0, 7);
const awalKas = () => Number(D().cfg.saldo_awal) || 0;
const saldoBefore = per => awalKas() + sum(D().kas.filter(k => kPer(k) < per), k => k.tipe === 'Masuk' ? k.nominal : -k.nominal);
const monthKas = per => D().kas.filter(k => kPer(k) === per);
const perKey = (y, m) => y + '-' + pad2(m);
const prevKey = (y, m) => m === 1 ? perKey(y - 1, 12) : perKey(y, m - 1);
const dashP = per => D().dash.periode[per] || { total: 0, lunas: 0, menunggu: 0, blok: {} };
const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 : 0;
const fmtPct = n => String(n).replace('.', ',') + '%';
const delta = (a, b) => b ? (a - b) / Math.abs(b) * 100 : 0;
const arrow = (d, unit) => `${d >= 0 ? '↑' : '↓'} ${Math.abs(Math.round(d * 10) / 10).toString().replace('.', ',')}${unit || '%'}`;

PAGES.beranda = { title: 'Beranda', sub: 'Ringkasan lingkungan RT dalam sekilas', render(el) {
  if (role() === 'admin') return berandaAdmin(el);
  const y = S.ui.tahun, m = S.ui.bulan, per = perKey(y, m), pv = prevKey(y, m), p = dashP(per), pp = dashP(pv);
  const kasM = monthKas(per), masuk = sum(kasM.filter(k => k.tipe === 'Masuk'), k => k.nominal), keluar = sum(kasM.filter(k => k.tipe === 'Keluar'), k => k.nominal);
  const s0 = saldoBefore(per), s1 = s0 + masuk - keluar, kep = pct(p.lunas, p.total), kepP = pct(pp.lunas, pp.total), tung = p.total ? Math.round((100 - kep) * 10) / 10 : 0, tungP = pp.total ? 100 - kepP : 0;
  const hasSurat = isP('warga', 'sekretaris', 'ketua'), sp = D().surat.filter(s => ['Diajukan', 'Draf Sekretaris'].includes(s.status)).length;
  const menunggu = D().pembayaran.filter(x => x.status === 'Menunggu Verifikasi').length;
  const cards = [
    stat('blue', 'groups', 'Total KK', D().dash.kkAktif, `${p.total} KK ditagih ${perLbl(per)}`),
    stat('green', 'verified', 'KK Lunas Iuran', p.lunas, `${fmtPct(kep)} kepatuhan · ${arrow(kep - kepP, ' poin')}`),
    stat('violet', 'account_balance_wallet', 'Saldo Kas', rpS(s1), `${arrow(delta(s1, s0))} dari awal bulan`),
    hasSurat ? stat('orange', 'description', 'Surat Diproses', sp, `${D().surat.filter(s => s.status === 'Disetujui').length} sudah disetujui`) : stat('orange', 'pending_actions', 'Menunggu Verifikasi', menunggu, 'pembayaran iuran'),
    stat('teal', 'percent', 'Tingkat Tunggakan', fmtPct(tung), `${arrow(tung - tungP, ' poin')} vs bulan lalu`)
  ].join('');
  const keluarKat = {}; kasM.filter(k => k.tipe === 'Keluar').forEach(k => keluarKat[k.kategori] = (keluarKat[k.kategori] || 0) + k.nominal);
  const kl = Object.keys(keluarKat), kv = kl.map(k => keluarKat[k]), recent = D().kas.slice().sort((a, b) => (b.tanggal > a.tanggal ? 1 : b.tanggal < a.tanggal ? -1 : 0)).slice(0, 5);
  const bloks = Object.keys(p.blok).sort();
  const trend = b => { const ps = Object.keys(D().dash.periode).filter(x => x <= per).sort().slice(-4); return ps.map(x => { const q = D().dash.periode[x].blok[b]; return q ? pct(q.lunas, q.total) : 0; }); };
  const ann = D().konten.filter(k => k.tipe === 'pengumuman').sort((a, b) => (b.tanggal > a.tanggal ? 1 : -1))[0];
  const myBills = role() === 'warga' ? D().tagihan.filter(t => ['Belum Bayar', 'Ditolak'].includes(t.status)) : [];
  el.innerHTML = `
  ${myBills.length ? `<div class="panel" style="border-left:4px solid var(--orange)"><div class="ph">Tagihan Anda yang belum lunas</div><div class="bar">${myBills.map(t => `<span class="badge b-warn">${perLbl(t.periode)} · ${rp(t.nominal)}</span>`).join('')}<span style="flex:1"></span>${btn('go', 'Bayar Sekarang', 'payments', 'sm', { p: 'iuran' })}</div></div>` : ''}
  <section class="grid g5" aria-label="Metrik utama RT">${cards}</section>
  <section class="grid g3">
    <div class="panel"><h3>Alokasi Pengeluaran</h3>${kl.length ? `<div class="cv"><canvas id="chA" role="img" aria-label="Donut alokasi pengeluaran"></canvas></div>${legend(kl, PAL, kv.map(v => fmtPct(pct(v, keluar))))}` : empty('donut_large', 'Belum ada pengeluaran bulan ini')}</div>
    <div class="panel"><h3>Pemasukan per Bulan (${y})</h3><div class="cv"><canvas id="chB" role="img" aria-label="Grafik batang pemasukan per bulan"></canvas></div></div>
    <div class="panel"><h3>5 Transaksi Kas Terbaru</h3>${recent.length ? `<ul class="rank">${recent.map((k, i) => `<li><span class="dot" style="background:${k.tipe === 'Masuk' ? '#16A34A' : '#DC2626'}"><span class="ms" style="font-size:15px">${k.tipe === 'Masuk' ? 'south_west' : 'north_east'}</span></span><span class="t" title="${esc(k.keterangan)}">${esc(k.keterangan || k.kategori)}<br><small style="color:var(--muted)">${tglI(k.tanggal)} · ${esc(k.kategori)}</small></span><b class="num ${k.tipe === 'Masuk' ? 'pos' : 'neg'}">${k.tipe === 'Masuk' ? '+' : '−'}${rpS(k.nominal)}</b></li>`).join('')}</ul>` : empty('receipt_long', 'Belum ada transaksi')}</div>
  </section>
  <section class="grid g21">
    <div class="panel"><h3>Rekap Iuran per Blok — ${perLbl(per)}</h3>${bloks.length ? `<div class="tw"><table class="t"><thead><tr><th>Blok</th><th class="r">KK</th><th class="r">Lunas</th><th class="r">Belum</th><th>Kepatuhan</th><th>Tren</th></tr></thead><tbody>${bloks.map(b => { const q = p.blok[b]; return `<tr><td><b>Blok ${esc(b)}</b></td><td class="r">${q.total}</td><td class="r">${q.lunas}</td><td class="r">${q.total - q.lunas}</td><td style="min-width:110px"><div class="prog"><i style="width:${pct(q.lunas, q.total)}%"></i></div><small>${fmtPct(pct(q.lunas, q.total))}</small></td><td>${spark(trend(b))}</td></tr>`; }).join('')}</tbody></table></div>` : empty('table_chart', 'Belum ada tagihan pada periode ini')}</div>
    <div style="display:flex;flex-direction:column;gap:14px">
      <div class="panel"><h3>Kepatuhan Iuran per Blok</h3>${bloks.length ? `<div class="cv s"><canvas id="chC" role="img" aria-label="Donut kepatuhan iuran per blok"></canvas></div>${legend(bloks.map(b => 'Blok ' + b), PAL, bloks.map(b => fmtPct(pct(p.blok[b].lunas, p.blok[b].total))))}` : empty('donut_small', 'Belum ada data')}</div>
      <div class="panel motiv"><span class="ms">campaign</span><div><b style="font-family:var(--f-head)">${ann ? esc(ann.judul) : 'Terus rukun, terus peduli!'}</b><p style="margin:4px 0 8px;font-size:13px;opacity:.95">${ann ? esc(ann.isi) : 'Belum ada pengumuman terbaru.'}</p>${btn('go', 'Lihat semua', 'arrow_forward', 'ghost sm', { p: 'info' })}</div></div>
    </div>
  </section>`;
  const ms = Array.from({ length: 12 }, (_, i) => sum(D().kas.filter(k => k.tipe === 'Masuk' && kPer(k) === perKey(y, i + 1)), k => k.nominal));
  if (kl.length) donut('chA', kl, kv, rpS(keluar), 'Total keluar');
  mkChart('chB', { type: 'bar', data: { labels: BLN, datasets: [{ data: ms, backgroundColor: ms.map((_, i) => PAL[i % 5]), borderRadius: 6 }] },
    options: { plugins: { legend: { display: false }, tooltip: { callbacks: { label: c => ' ' + rp(c.raw) } } }, scales: { y: { ticks: { callback: v => rpS(v) }, grid: { color: cssv('--border') } }, x: { grid: { display: false } } } } });
  if (bloks.length) donut('chC', bloks.map(b => 'Blok ' + b), bloks.map(b => pct(p.blok[b].lunas, p.blok[b].total)), fmtPct(kep), 'Kepatuhan');
} };
function berandaAdmin(el) {
  el.innerHTML = `<section class="grid g4">${stat('blue', 'groups', 'KK Terdaftar', D().dash.kkAktif, 'data ringkas')}${stat('green', 'manage_accounts', 'Akun Aktif', D().users.filter(u => u.aktif === 'ya').length, `${D().users.length} akun total`)}${stat('violet', 'history', 'Aktivitas Log', D().log.length, '150 terakhir')}${stat('teal', 'backup', 'Cadangan Terakhir', `<span style="font-size:15px">${esc(D().cfg.backup_terakhir || 'Belum ada')}</span>`, 'mingguan otomatis')}</section>
  <div class="panel"><h3>Aktivitas Terbaru</h3>${logTable(D().log.slice(0, 12))}</div>`;
}
function logTable(rows) { return rows.length ? `<div class="tw"><table class="t"><thead><tr><th>Waktu</th><th>Pengguna</th><th>Aksi</th><th>Objek</th></tr></thead><tbody>${rows.map(l => { const u = (D().users || []).find(x => x.user_id === l.user_id); return `<tr><td class="num">${esc(l.waktu)}</td><td>${esc(u ? u.nama : l.user_id)}</td><td><span class="badge b-info">${esc(l.aksi)}</span></td><td>${esc(l.objek)}</td></tr>`; }).join('')}</tbody></table></div>` : empty('history', 'Belum ada aktivitas'); }

/* ====================== WARGA & KK ====================== */
const jiwaMap = () => { const m = {}; D().warga.forEach(w => { if (w.aktif === 'ya') m[w.kk_id] = (m[w.kk_id] || 0) + 1; }); return m; };
PAGES.warga = { title: 'Warga & KK', sub: 'Data kartu keluarga dan anggota', render(el) {
  const rek = isP('sekretaris', 'ketua'), tab = rek ? S.ui.wtab : 'kk';
  el.innerHTML = `${rek ? `<div class="tabs" role="tablist">${[['kk', 'Daftar KK'], ['rekap', 'Rekap Warga']].map(t => `<button role="tab" class="${tab === t[0] ? 'on' : ''}" data-act="tab" data-k="wtab" data-v="${t[0]}" data-p="warga">${t[1]}</button>`).join('')}</div>` : ''}
  <div id="wbody"></div>`;
  tab === 'kk' ? wargaKK($('#wbody')) : wargaRekap($('#wbody'));
} };
function wargaKK(el) {
  const bl = uniq(D().kk.map(k => k.blok)).sort();
  el.innerHTML = `<div class="panel"><div class="bar" style="margin-bottom:12px"><input class="in" data-bind="wq" data-r="kkTable" placeholder="Cari nama / nomor KK / rumah" value="${esc(S.ui.wq)}" aria-label="Cari KK" style="flex:2">${sel('wblok', bl.map(b => [b, 'Blok ' + b]), S.ui.wblok, { bind: 'wblok', r: 'kkTable', blank: 'Semua blok', label: 'Blok' })}${sel('whunian', ['Tetap', 'Kontrak/Kos', 'Rumah kosong'], S.ui.whunian, { bind: 'whunian', r: 'kkTable', blank: 'Semua hunian', label: 'Hunian' })}${isP('sekretaris') ? btn('kkNew', 'Tambah KK', 'add') : ''}</div><div id="kkTbl"></div></div>`;
  RENDER.kkTable();
}
RENDER.kkTable = () => {
  const el = $('#kkTbl'); if (!el) return; const q = S.ui.wq.toLowerCase(), jm = jiwaMap(), sek = isP('sekretaris');
  const list = D().kk.filter(k => (!q || (k.kepala_keluarga + ' ' + k.no_kk + ' ' + k.blok + k.no_rumah).toLowerCase().includes(q)) && (!S.ui.wblok || k.blok === S.ui.wblok) && (!S.ui.whunian || k.status_hunian === S.ui.whunian))
    .sort((a, b) => (a.blok + a.no_rumah).localeCompare(b.blok + b.no_rumah));
  const pg = paged('kk', list);
  el.innerHTML = list.length ? `<div class="tw"><table class="t"><thead><tr><th>No. KK</th><th>Kepala Keluarga</th><th>Blok / Rumah</th><th class="c">Jiwa</th><th>Status Hunian</th>${role() !== 'bendahara' ? '<th>No. HP</th>' : ''}<th class="r">Aksi</th></tr></thead><tbody>${pg.rows.map(k => `<tr${k.aktif !== 'ya' ? ' style="opacity:.55"' : ''}><td class="num">${esc(k.no_kk)}</td><td><b>${esc(k.kepala_keluarga)}</b>${k.aktif !== 'ya' ? ' <span class="badge b-mute">Nonaktif</span>' : ''}</td><td>Blok ${esc(k.blok)} / No. ${esc(k.no_rumah)}</td><td class="c num">${jm[k.kk_id] || (role() === 'bendahara' ? '–' : 0)}</td><td>${badge(k.status_hunian)}</td>${role() !== 'bendahara' ? `<td>${esc(k.no_hp || '-')}</td>` : ''}<td class="r"><div class="acts">${role() !== 'bendahara' ? btn('kkDet', 'Detail', 'visibility', 'ghost sm', { id: k.kk_id }) : ''}</div></td></tr>`).join('')}</tbody></table></div>${moreBtn('kk', pg)}<div style="color:var(--muted);font-size:12px;padding-top:8px">${list.length} KK ditampilkan${sek ? '' : ' · nomor KK disamarkan'}</div>` : empty('search_off', 'Tidak ada KK yang cocok');
};
const AGAMA = ['Islam', 'Kristen', 'Katolik', 'Hindu', 'Buddha', 'Konghucu', 'Lainnya'], NIKAH = ['Belum Kawin', 'Kawin', 'Cerai Hidup', 'Cerai Mati'], HUB = ['Kepala Keluarga', 'Istri', 'Anak', 'Famili lain'];
const kelUmur = u => u <= 5 ? '0–5 th' : u <= 12 ? '6–12 th' : u <= 17 ? '13–17 th' : u <= 59 ? '18–59 th' : '60+ th';
function wargaRekap(el) {
  const w = D().warga.filter(x => x.aktif === 'ya'), kkAktif = D().kk.filter(k => k.aktif === 'ya');
  const cnt = (arr, f) => { const o = {}; arr.forEach(x => { const k = f(x); o[k] = (o[k] || 0) + 1; }); return o; };
  const blk = (title, o, order) => { const ks = order || Object.keys(o); return `<div class="panel"><h3>${title}</h3>${ks.map(k => `<div style="margin-bottom:8px"><div style="display:flex;justify-content:space-between;font-size:13px"><span>${esc(k)}</span><b class="num">${o[k] || 0} <small style="color:var(--muted)">(${fmtPct(pct(o[k] || 0, w.length))})</small></b></div><div class="prog"><i style="width:${pct(o[k] || 0, w.length)}%"></i></div></div>`).join('')}</div>`; };
  el.innerHTML = `<section class="grid g4">${stat('blue', 'home', 'Kepala Keluarga', kkAktif.length, 'KK aktif')}${stat('green', 'groups', 'Jumlah Jiwa', w.length, `rata-rata ${(w.length / (kkAktif.length || 1)).toFixed(1).replace('.', ',')} jiwa/KK`)}${stat('violet', 'man', 'Laki-laki', w.filter(x => x.jenis_kelamin === 'Laki-laki').length, fmtPct(pct(w.filter(x => x.jenis_kelamin === 'Laki-laki').length, w.length)))}${stat('orange', 'woman', 'Perempuan', w.filter(x => x.jenis_kelamin === 'Perempuan').length, fmtPct(pct(w.filter(x => x.jenis_kelamin === 'Perempuan').length, w.length)))}</section>
  <section class="grid g4">${blk('Jenis Kelamin', cnt(w, x => x.jenis_kelamin), ['Laki-laki', 'Perempuan'])}${blk('Agama', cnt(w, x => x.agama), AGAMA.filter(a => w.some(x => x.agama === a)))}${blk('Status Pernikahan', cnt(w, x => x.status_pernikahan), NIKAH)}${blk('Kelompok Umur', cnt(w, x => kelUmur(umur(x.tgl_lahir))), ['0–5 th', '6–12 th', '13–17 th', '18–59 th', '60+ th'])}</section>
  <div class="panel"><div class="ph">Data Seluruh Warga ${btn('csvWarga', 'Unduh CSV', 'download', 'ghost sm')}</div><div class="bar" style="margin-bottom:12px"><input class="in" data-bind="rq" data-r="rekapTable" placeholder="Cari nama / NIK" value="${esc(S.ui.rq)}" aria-label="Cari warga" style="flex:2">${sel('rjk', ['Laki-laki', 'Perempuan'], S.ui.rjk, { bind: 'rjk', r: 'rekapTable', blank: 'Semua JK', label: 'Jenis kelamin' })}${sel('ragama', AGAMA, S.ui.ragama, { bind: 'ragama', r: 'rekapTable', blank: 'Semua agama', label: 'Agama' })}${sel('rstatus', NIKAH, S.ui.rstatus, { bind: 'rstatus', r: 'rekapTable', blank: 'Semua status', label: 'Status' })}${sel('rhub', HUB, S.ui.rhub, { bind: 'rhub', r: 'rekapTable', blank: 'Semua hubungan', label: 'Hubungan' })}</div><div id="rekTbl"></div></div>`;
  RENDER.rekapTable();
}
const rekapRows = () => { const q = S.ui.rq.toLowerCase(), kk = {}; D().kk.forEach(k => kk[k.kk_id] = k);
  return D().warga.filter(x => x.aktif === 'ya' && (!q || (x.nama + x.nik).toLowerCase().includes(q)) && (!S.ui.rjk || x.jenis_kelamin === S.ui.rjk) && (!S.ui.ragama || x.agama === S.ui.ragama) && (!S.ui.rstatus || x.status_pernikahan === S.ui.rstatus) && (!S.ui.rhub || x.hubungan_kk === S.ui.rhub))
    .map(x => Object.assign({ kk: kk[x.kk_id] }, x)).sort((a, b) => ((a.kk ? a.kk.blok + a.kk.no_rumah : '') + a.hubungan_kk).localeCompare((b.kk ? b.kk.blok + b.kk.no_rumah : '') + b.hubungan_kk)); };
RENDER.rekapTable = () => { const el = $('#rekTbl'); if (!el) return; const list = rekapRows(), pg = paged('rek', list);
  el.innerHTML = list.length ? `<div class="tw"><table class="t" style="min-width:900px"><thead><tr><th>Nama</th><th>NIK</th><th>Blok/Rumah</th><th>JK</th><th class="c">Umur</th><th>Agama</th><th>Status</th><th>Hubungan</th></tr></thead><tbody>${pg.rows.map(x => `<tr><td><b>${esc(x.nama)}</b></td><td class="num">${esc(x.nik)}</td><td>${x.kk ? esc(x.kk.blok + '/' + x.kk.no_rumah) : '-'}</td><td>${x.jenis_kelamin === 'Laki-laki' ? 'L' : 'P'}</td><td class="c num">${umur(x.tgl_lahir)}</td><td>${esc(x.agama)}</td><td>${esc(x.status_pernikahan)}</td><td>${esc(x.hubungan_kk)}</td></tr>`).join('')}</tbody></table></div>${moreBtn('rek', pg)}<div style="color:var(--muted);font-size:12px;padding-top:8px">${list.length} jiwa · ${isP('sekretaris') ? 'NIK lengkap (hak Sekretaris)' : 'NIK ditutup sebagian'}</div>` : empty('search_off', 'Tidak ada data yang cocok'); };

/* ---- Form KK & anggota ---- */
const wargaFields = (w, pre) => {
  w = w || {}; return [
    fld('Nama lengkap', pre + 'nama', { req: 1, val: w.nama }), fld('NIK (16 digit)', pre + 'nik', { req: 1, val: w.nik, max: 16, pat: '^[0-9]{16}$', inputmode: 'numeric', msg: 'NIK harus 16 digit angka.' }),
    fld('Tanggal lahir', pre + 'tgl_lahir', { type: 'date', req: 1, val: w.tgl_lahir }), fld('Jenis kelamin', pre + 'jenis_kelamin', { type: 'select', opts: ['Laki-laki', 'Perempuan'], req: 1, blank: 'Pilih…', val: w.jenis_kelamin }),
    fld('Agama', pre + 'agama', { type: 'select', opts: AGAMA, req: 1, val: w.agama || 'Islam' }), fld('Status pernikahan', pre + 'status_pernikahan', { type: 'select', opts: NIKAH, req: 1, val: w.status_pernikahan || 'Belum Kawin' }),
    fld('No. HP', pre + 'no_hp', { type: 'tel', val: w.no_hp, inputmode: 'numeric' }), fld('Kontak darurat', pre + 'kontak_darurat', { val: w.kontak_darurat, ph: 'Nama – No. HP' })].join('');
};
const sub = (v, pre) => { const o = {}; Object.keys(v).forEach(k => { if (k.indexOf(pre) === 0) o[k.slice(pre.length)] = v[k]; }); return o; };
function kkForm(k) {
  const edit = !!k, mem = edit ? D().warga.filter(w => w.kk_id === k.kk_id && w.aktif === 'ya') : [];
  openModal({ title: edit ? 'Ubah Data KK' : 'Tambah KK', submit: 'Simpan Data KK', body: `<div class="frm c2">
    ${fld('Nomor KK (16 digit)', 'no_kk', { req: 1, val: k && k.no_kk, max: 16, pat: '^[0-9]{16}$', inputmode: 'numeric', msg: 'Nomor KK harus 16 digit.', })}
    ${fld('Status hunian', 'status_hunian', { type: 'select', opts: ['Tetap', 'Kontrak/Kos', 'Rumah kosong'], req: 1, val: k && k.status_hunian || 'Tetap' })}
    ${fld('Blok', 'blok', { req: 1, val: k && k.blok, max: 3 })}${fld('Nomor rumah', 'no_rumah', { req: 1, val: k && k.no_rumah, max: 5 })}
    ${fld('Alamat', 'alamat', { val: k && k.alamat })}${fld('No. HP keluarga', 'no_hp', { type: 'tel', val: k && k.no_hp, inputmode: 'numeric' })}
    ${fld('Foto / scan KK (opsional)', 'foto', { type: 'file', accept: 'image/*,application/pdf', full: 1 })}
    ${edit ? fld('Kepala keluarga (pilih dari anggota)', 'kepala_warga_id', { type: 'select', opts: mem.map(w => [w.warga_id, w.nama]), val: (mem.find(w => w.hubungan_kk === 'Kepala Keluarga') || {}).warga_id, full: 1 }) : `<div class="fsec">Data Kepala Keluarga</div>${wargaFields({}, 'kp_')}`}</div>
    ${edit ? '' : '<p style="font-size:12px;color:var(--muted);margin:10px 0 0">Anggota keluarga lain ditambahkan satu per satu dari halaman detail KK.</p>'}`,
    onSubmit() {
      const v = readForm($('#mBody')); if (!v) return;
      fileToData(v.foto).catch(e => { toast(e.message, 'err'); return null; }).then(foto => {
        if (foto === null) return; closeModal();
        const data = { kk_id: k && k.kk_id, no_kk: v.no_kk, blok: v.blok, no_rumah: v.no_rumah, status_hunian: v.status_hunian, alamat: v.alamat, no_hp: v.no_hp, foto, kepala_warga_id: v.kepala_warga_id, kepala: edit ? null : sub(v, 'kp_') };
        const reopen = () => kkForm(k);
        mut('saveKK', [data], { reopen, apply() {
          if (edit) { Object.assign(D().kk.find(x => x.kk_id === k.kk_id), { no_kk: v.no_kk, blok: v.blok.toUpperCase(), no_rumah: v.no_rumah, status_hunian: v.status_hunian, alamat: v.alamat, no_hp: v.no_hp }); }
          else { const id = tmp('KK'); D().kk.push({ kk_id: id, no_kk: v.no_kk, kepala_keluarga: v.kp_nama, blok: v.blok.toUpperCase(), no_rumah: v.no_rumah, status_hunian: v.status_hunian, alamat: v.alamat, no_hp: v.no_hp, aktif: 'ya' }); D().warga.push(Object.assign({ warga_id: tmp('W'), kk_id: id, aktif: 'ya', hubungan_kk: 'Kepala Keluarga' }, sub(v, 'kp_'))); }
        } });
      });
    } });
}
function anggotaForm(kkId, w) {
  openModal({ title: w ? 'Ubah Anggota Keluarga' : 'Tambah Anggota Keluarga', submit: 'Simpan Anggota', body: `<div class="frm c2">${wargaFields(w, '')}${fld('Hubungan dalam KK', 'hubungan_kk', { type: 'select', opts: HUB, req: 1, val: w && w.hubungan_kk || 'Anak' })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; closeModal(); const rec = Object.assign({}, v, { kk_id: kkId, warga_id: w && w.warga_id });
      mut('saveWarga', [rec], { reopen: () => anggotaForm(kkId, w), apply() { if (w) Object.assign(D().warga.find(x => x.warga_id === w.warga_id), v); else D().warga.push(Object.assign({ warga_id: tmp('W'), kk_id: kkId, aktif: 'ya' }, v)); } }); } });
}
function kkDetail(id) {
  const k = D().kk.find(x => x.kk_id === id); if (!k) return; const mem = D().warga.filter(w => w.kk_id === id).sort((a, b) => HUB.indexOf(a.hubungan_kk) - HUB.indexOf(b.hubungan_kk)), sek = isP('sekretaris');
  openModal({ title: 'Detail KK — ' + k.kepala_keluarga, foot: [{ t: 'Tutup', act: 'mclose', cls: 'ghost' }, ...(sek ? [{ t: 'Ubah KK', act: 'kkEdit', ic: 'edit', data: { id } }, { t: k.aktif === 'ya' ? 'Nonaktifkan' : 'Aktifkan', act: 'kkToggle', cls: k.aktif === 'ya' ? 'red' : 'green', data: { id } }] : [])],
    body: `<dl class="kv"><dt>No. KK</dt><dd class="num">${esc(k.no_kk)}</dd><dt>Rumah</dt><dd>Blok ${esc(k.blok)} No. ${esc(k.no_rumah)}</dd><dt>Status hunian</dt><dd>${badge(k.status_hunian)}</dd><dt>Alamat</dt><dd>${esc(k.alamat || '-')}</dd><dt>No. HP</dt><dd>${esc(k.no_hp || '-')}</dd><dt>Scan KK</dt><dd>${k.ada_foto ? btn('viewKK', 'Lihat berkas', 'description', 'ghost sm', { id }) : '<span style="color:var(--muted)">Belum ada</span>'}</dd></dl>
    <div class="ph" style="margin-top:16px">Anggota Keluarga (${mem.filter(w => w.aktif === 'ya').length} jiwa) ${sek ? btn('wNew', 'Tambah Anggota', 'person_add', 'sm', { id }) : ''}</div>
    <div class="tw"><table class="t" style="min-width:560px"><thead><tr><th>Nama</th><th>NIK</th><th>JK</th><th class="c">Umur</th><th>Hubungan</th>${sek ? '<th></th>' : ''}</tr></thead><tbody>${mem.map(w => `<tr${w.aktif !== 'ya' ? ' style="opacity:.5"' : ''}><td><b>${esc(w.nama)}</b><br><small style="color:var(--muted)">${esc(w.agama)} · ${esc(w.status_pernikahan)}</small></td><td class="num">${esc(w.nik)}</td><td>${w.jenis_kelamin === 'Laki-laki' ? 'L' : 'P'}</td><td class="c num">${umur(w.tgl_lahir)}</td><td>${esc(w.hubungan_kk)}</td>${sek ? `<td class="r"><div class="acts">${btn('wEdit', '', 'edit', 'ghost sm', { id: w.warga_id, kk: id })}${btn('wToggle', '', w.aktif === 'ya' ? 'person_off' : 'person_check', 'ghost sm', { id: w.warga_id })}</div></td>` : ''}</tr>`).join('') || '<tr><td colspan="6">Belum ada anggota</td></tr>'}</tbody></table></div>` });
  $$('#mBody .btn .ms').forEach(e => { if (!e.nextSibling) e.parentNode.setAttribute('aria-label', 'Aksi'); });
}
/* ====================== IURAN ====================== */
const lastBayar = tid => D().pembayaran.filter(p => p.tagihan_id === tid).slice(-1)[0];
const kkOf = id => D().kk.find(k => k.kk_id === id) || {};
const kkOpts = () => D().kk.filter(k => k.aktif === 'ya').map(k => [k.kk_id, `${k.kepala_keluarga} (Blok ${k.blok}/${k.no_rumah})`]);
PAGES.iuran = { title: 'Iuran', sub: 'Tagihan bulanan dan verifikasi pembayaran', render(el) { role() === 'warga' ? iuranWarga(el) : iuranPengurus(el); } };
function iuranWarga(el) {
  const rows = D().tagihan.slice().sort((a, b) => b.periode.localeCompare(a.periode));
  el.innerHTML = `<div class="note">Bayar lewat <b>QRIS RT</b>, lalu unggah bukti transfer. Bendahara akan memverifikasi, dan status berubah menjadi <b>Lunas</b>.</div>
  <div class="panel"><h3>Tagihan Keluarga Anda</h3>${rows.length ? `<div class="tw"><table class="t"><thead><tr><th>Periode</th><th>Jenis</th><th class="r">Nominal</th><th>Status</th><th class="r">Aksi</th></tr></thead><tbody>${rows.map(t => { const b = lastBayar(t.tagihan_id); return `<tr><td><b>${perLbl(t.periode)}</b></td><td>${esc(t.jenis)}</td><td class="r">${rp(t.nominal)}</td><td>${badge(t.status)}${t.status === 'Ditolak' && b ? `<br><small style="color:var(--danger)">${esc(b.alasan)}</small>` : ''}</td><td class="r"><div class="acts">${['Belum Bayar', 'Ditolak'].includes(t.status) ? btn('bayar', 'Bayar & Unggah Bukti', 'upload', 'sm', { id: t.tagihan_id }) : b ? btn('lihatBukti', 'Lihat Bukti', 'image', 'ghost sm', { id: b.bayar_id }) : ''}</div></td></tr>`; }).join('')}</tbody></table></div>` : empty('receipt_long', 'Belum ada tagihan untuk Anda')}</div>`;
}
function iuranPengurus(el) {
  const T = D().tagihan, pers = uniq(T.map(t => t.periode)).sort().reverse(), bend = isP('bendahara');
  if (!S.ui.iper || !pers.includes(S.ui.iper)) S.ui.iper = pers[0] || '';
  const inP = T.filter(t => t.periode === S.ui.iper), nL = inP.filter(t => t.status === 'Lunas').length, nW = inP.filter(t => t.status === 'Menunggu Verifikasi').length, nB = inP.length - nL - nW;
  const queue = D().pembayaran.filter(p => p.status === 'Menunggu Verifikasi');
  el.innerHTML = `<section class="grid g5">${stat('blue', 'receipt_long', 'Total Tagihan', inP.length, perLbl(S.ui.iper))}${stat('green', 'verified', 'Lunas', nL, fmtPct(pct(nL, inP.length)))}${stat('orange', 'hourglass_top', 'Menunggu', nW, 'perlu verifikasi')}${stat('red', 'pending', 'Belum Bayar', nB, 'termasuk ditolak')}${stat('violet', 'savings', 'Terkumpul', rpS(sum(inP.filter(t => t.status === 'Lunas'), t => t.nominal)), 'bulan ini')}</section>
  ${queue.length ? `<div class="panel" style="border-left:4px solid var(--orange)"><h3>Antrean Verifikasi (${queue.length})</h3><ul class="rank">${queue.map(p => { const t = D().tagihan.find(x => x.tagihan_id === p.tagihan_id) || {}, k = kkOf(t.kk_id); return `<li><span class="t"><b>${esc(k.kepala_keluarga)}</b> · Blok ${esc(k.blok)}/${esc(k.no_rumah)}<br><small style="color:var(--muted)">${perLbl(t.periode)} · ${rp(t.nominal)} · diunggah ${tglI(p.tanggal)}</small></span><div class="acts">${btn('lihatBukti', 'Bukti', 'image', 'ghost sm', { id: p.bayar_id })}${bend ? btn('vok', 'Setujui', 'check', 'green sm', { id: p.bayar_id }) + btn('vtolak', 'Tolak', 'close', 'red sm', { id: p.bayar_id }) : ''}</div></li>`; }).join('')}</ul></div>` : ''}
  <div class="panel"><div class="bar" style="margin-bottom:12px">${sel('iper', pers.map(p => [p, perLbl(p)]), S.ui.iper, { bind: 'iper', r: 'iuranTable', label: 'Periode' })}${sel('ist', ['Lunas', 'Menunggu Verifikasi', 'Belum Bayar', 'Ditolak'], S.ui.ist, { bind: 'ist', r: 'iuranTable', blank: 'Semua status', label: 'Status' })}<input class="in" data-bind="vq" data-r="iuranTable" placeholder="Cari nama / blok" value="${esc(S.ui.vq)}" aria-label="Cari" style="flex:2">${bend ? btn('terbit', 'Terbitkan Tagihan', 'add_card') : ''}</div><div id="iuTbl"></div></div>`;
  $$('select[data-bind="iper"]', el).forEach(s => s.dataset.r = 'page:iuran'); RENDER.iuranTable();
}
RENDER.iuranTable = () => { const el = $('#iuTbl'); if (!el) return; const q = S.ui.vq.toLowerCase(), bend = isP('bendahara');
  const rows = D().tagihan.filter(t => t.periode === S.ui.iper && (!S.ui.ist || t.status === S.ui.ist)).map(t => Object.assign({ k: kkOf(t.kk_id) }, t)).filter(t => !q || (t.k.kepala_keluarga + ' ' + t.k.blok + t.k.no_rumah).toLowerCase().includes(q)).sort((a, b) => (a.k.blok + a.k.no_rumah).localeCompare(b.k.blok + b.k.no_rumah));
  const pg = paged('iu', rows);
  el.innerHTML = rows.length ? `<div class="tw"><table class="t"><thead><tr><th>Kepala Keluarga</th><th>Blok / Rumah</th><th class="r">Nominal</th><th>Status</th><th class="r">Aksi</th></tr></thead><tbody>${pg.rows.map(t => { const b = lastBayar(t.tagihan_id); return `<tr><td><b>${esc(t.k.kepala_keluarga)}</b></td><td>Blok ${esc(t.k.blok)} / ${esc(t.k.no_rumah)}</td><td class="r">${rp(t.nominal)}</td><td>${badge(t.status)}${t.status === 'Ditolak' && b ? `<br><small style="color:var(--danger)">${esc(b.alasan)}</small>` : ''}</td><td class="r"><div class="acts">${b && b.ada_bukti ? btn('lihatBukti', 'Bukti', 'image', 'ghost sm', { id: b.bayar_id }) : ''}${bend && b && t.status === 'Menunggu Verifikasi' ? btn('vok', 'Setujui', 'check', 'green sm', { id: b.bayar_id }) + btn('vtolak', 'Tolak', 'close', 'red sm', { id: b.bayar_id }) : ''}${bend && b && t.status === 'Lunas' ? btn('vbatal', 'Batalkan', 'undo', 'ghost sm', { id: b.bayar_id }) : ''}</div></td></tr>`; }).join('')}</tbody></table></div>${moreBtn('iu', pg)}` : empty('inbox', 'Belum ada tagihan sesuai filter'); };
function terbitForm() {
  const cur = now0.getFullYear() + '-' + pad2(now0.getMonth() + 1);
  openModal({ title: 'Terbitkan Tagihan Massal', submit: 'Terbitkan', body: `<div class="frm c2">${fld('Periode (bulan)', 'periode', { type: 'month', req: 1, val: cur, pat: '^[0-9]{4}-[0-9]{2}$' })}${fld('Jenis', 'jenis', { type: 'select', opts: ['Iuran Bulanan', 'Iuran Khusus'], val: 'Iuran Bulanan' })}${fld('Nominal per KK (Rp)', 'nominal', { type: 'number', req: 1, val: D().cfg.iuran_default || 75000, min: 1, full: 1, inputmode: 'numeric' })}</div><p class="note" style="margin-top:12px">Tagihan hanya dibuat untuk KK aktif yang belum punya tagihan jenis & periode yang sama (tanpa duplikasi). KK dengan status rumah kosong dilewati.</p>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; closeModal(); const ada = {}; D().tagihan.forEach(t => { if (t.periode === v.periode && t.jenis === v.jenis) ada[t.kk_id] = 1; });
      mut('terbitTagihan', [v.periode, v.jenis, +v.nominal], { apply() { D().kk.filter(k => k.aktif === 'ya' && k.status_hunian !== 'Rumah kosong' && !ada[k.kk_id]).forEach(k => D().tagihan.push({ tagihan_id: tmp('T'), kk_id: k.kk_id, periode: v.periode, jenis: v.jenis, nominal: +v.nominal, status: 'Belum Bayar' })); S.ui.iper = v.periode; } }); } });
}
function bayarForm(id) {
  const t = D().tagihan.find(x => x.tagihan_id === id); if (!t) return;
  openModal({ title: `Bayar Iuran ${perLbl(t.periode)}`, submit: 'Kirim Bukti', body: `<div class="note" style="margin-bottom:12px">Total: <b>${rp(t.nominal)}</b> · ${esc(t.jenis)}</div>
    <div id="qrisBox" style="text-align:center;margin-bottom:12px">${D().cfg.qris_ada ? '<div class="sk" style="height:220px"></div>' : '<div class="note w">QRIS RT belum diunggah. Hubungi Bendahara untuk cara pembayaran.</div>'}</div>
    ${D().cfg.rekening_info ? `<p style="font-size:13px;color:var(--muted)">${esc(D().cfg.rekening_info)}</p>` : ''}
    <div class="frm">${fld('Foto bukti pembayaran (JPG/PNG)', 'foto', { type: 'file', req: 1, msg: 'Pilih foto bukti pembayaran.' })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; fileToData(v.foto).then(foto => { closeModal();
      mut('ajukanBukti', [id, foto], { reopen: () => bayarForm(id), apply() { D().pembayaran.push({ bayar_id: tmp('P'), tagihan_id: id, tanggal: todayStr(), status: 'Menunggu Verifikasi', ada_bukti: 1, alasan: '' }); t.status = 'Menunggu Verifikasi'; } }); }).catch(e => toast(e.message, 'err')); } });
  if (D().cfg.qris_ada) { const show = u => { const b = $('#qrisBox'); if (b) b.innerHTML = `<img src="${u}" alt="QRIS RT" style="max-width:260px;width:100%;border-radius:12px;border:1px solid var(--border)">`; };
    if (S.qrisUrl) show(S.qrisUrl); else call('getFile', S.token, 'qris', '').then(r => { if (r.success) { S.qrisUrl = URL.createObjectURL(b64Blob(r.data.data, r.data.mime)); show(S.qrisUrl); } else { const b = $('#qrisBox'); if (b) b.innerHTML = `<div class="note w">${esc(r.message)}</div>`; } }); }
}

/* ====================== KAS & LAPORAN ====================== */
const KAT_IN = ['Iuran Warga', 'Donasi', 'Lain-lain'], KAT_OUT = ['Keamanan', 'Kebersihan', 'Infrastruktur', 'Sosial', 'Lain-lain'];
const saldoNow = () => awalKas() + sum(D().kas, k => k.tipe === 'Masuk' ? k.nominal : -k.nominal);
const byDate = (a, b) => (a.tanggal < b.tanggal ? -1 : a.tanggal > b.tanggal ? 1 : 0);
PAGES.kas = { title: 'Kas & Laporan', sub: 'Pemasukan, pengeluaran, dan rekap kas RT', render(el) {
  const bend = isP('bendahara'), full = isP('bendahara', 'ketua'), tab = S.ui.kastab, y = S.ui.kasTahun, yrs = uniq([...yearList(), y]).sort();
  const kats = uniq([...KAT_IN, ...KAT_OUT]);
  el.innerHTML = `<div class="bar" style="justify-content:space-between"><div class="tabs">${[['bulanan', 'Rincian Bulanan'], ['tahunan', 'Rekap Tahunan']].map(t => `<button class="${tab === t[0] ? 'on' : ''}" data-act="tab" data-k="kastab" data-v="${t[0]}" data-p="kas">${t[1]}</button>`).join('')}</div>
    <div class="bar">${bend ? btn('kasNew', 'Tambah Transaksi', 'add') : ''}${btn('kasCsv', 'Unduh CSV', 'download', 'ghost')}${full ? btn('kasPdf', 'Unduh PDF', 'picture_as_pdf', 'violet') : ''}</div></div>
  ${!full ? '<div class="note">Tampilan ringkasan: nama warga dan lampiran nota hanya terlihat oleh Bendahara dan Ketua RT.</div>' : ''}
  <div class="panel"><div class="bar">${sel('kasTahun', yrs, y, { bind: 'kasTahun', r: 'page:kas', label: 'Tahun' })}${tab === 'bulanan' ? sel('kasBulan', BLN_F.map((b, i) => [i + 1, b]), S.ui.kasBulan, { bind: 'kasBulan', r: 'page:kas', label: 'Bulan' }) : ''}${sel('ktipe', ['Masuk', 'Keluar'], S.ui.ktipe, { bind: 'ktipe', r: 'page:kas', blank: 'Semua jenis', label: 'Jenis' })}${sel('kkat', kats, S.ui.kkat, { bind: 'kkat', r: 'page:kas', blank: 'Semua kategori', label: 'Kategori' })}</div></div>
  <div id="kasBody"></div>`;
  tab === 'bulanan' ? kasBulanan($('#kasBody')) : kasTahunan($('#kasBody'));
} };
const kasFilt = k => (!S.ui.ktipe || k.tipe === S.ui.ktipe) && (!S.ui.kkat || k.kategori === S.ui.kkat);
function kasBulanan(el) {
  const per = perKey(S.ui.kasTahun, S.ui.kasBulan), full = isP('bendahara', 'ketua'), bend = isP('bendahara'), s0 = saldoBefore(per);
  const all = monthKas(per).sort(byDate); let run = s0; const withRun = all.map(k => { run += k.tipe === 'Masuk' ? k.nominal : -k.nominal; return Object.assign({ saldo: run }, k); });
  const rows = withRun.filter(kasFilt), tm = sum(all.filter(k => k.tipe === 'Masuk'), k => k.nominal), tk = sum(all.filter(k => k.tipe === 'Keluar'), k => k.nominal);
  const fm = sum(rows.filter(k => k.tipe === 'Masuk'), k => k.nominal), fk = sum(rows.filter(k => k.tipe === 'Keluar'), k => k.nominal);
  const grp = tipe => { const o = {}; all.filter(k => k.tipe === tipe).forEach(k => o[k.kategori] = (o[k.kategori] || 0) + k.nominal); return o; };
  const gin = grp('Masuk'), gout = grp('Keluar');
  const pbar = (o, tot, col) => Object.keys(o).length ? Object.keys(o).map(k => `<div style="margin-bottom:8px"><div style="display:flex;justify-content:space-between;font-size:13px"><span>${esc(k)}</span><b class="num">${rp(o[k])} <small style="color:var(--muted)">(${fmtPct(pct(o[k], tot))})</small></b></div><div class="prog"><i style="width:${pct(o[k], tot)}%;background:${col}"></i></div></div>`).join('') : '<div class="empty">Belum ada transaksi</div>';
  const sub = {}; rows.forEach(k => { const key = k.tipe + ' — ' + k.kategori; sub[key] = (sub[key] || 0) + k.nominal; });
  el.innerHTML = `<section class="grid g4">${stat('blue', 'account_balance', 'Saldo Awal', rpS(s0), 'awal ' + perLbl(per))}${stat('green', 'south_west', 'Total Masuk', rpS(tm), `${all.filter(k => k.tipe === 'Masuk').length} transaksi`)}${stat('orange', 'north_east', 'Total Keluar', rpS(tk), `${all.filter(k => k.tipe === 'Keluar').length} transaksi`)}${stat('violet', 'account_balance_wallet', 'Saldo Akhir', rpS(s0 + tm - tk), perLbl(per))}</section>
  <section class="grid g2"><div class="panel"><h3>Persentase Pemasukan</h3>${pbar(gin, tm, '#16A34A')}</div><div class="panel"><h3>Persentase Pengeluaran</h3>${pbar(gout, tk, '#F97316')}</div></section>
  <div class="panel"><h3>Rincian Transaksi — ${BLN_F[S.ui.kasBulan - 1]} ${S.ui.kasTahun}</h3>${rows.length ? `<div class="tw"><table class="t" style="min-width:760px"><thead><tr><th>Tanggal</th><th>Kategori</th><th>Keterangan</th><th class="r">Masuk</th><th class="r">Keluar</th><th class="r">Saldo</th><th class="r">Aksi</th></tr></thead><tbody>${rows.map(k => `<tr><td class="num">${tglI(k.tanggal)}</td><td>${esc(k.kategori)}</td><td>${esc(k.keterangan)} ${k.sumber === 'otomatis' ? badge('Otomatis') : ''}</td><td class="r pos">${k.tipe === 'Masuk' ? rp(k.nominal) : ''}</td><td class="r neg">${k.tipe === 'Keluar' ? rp(k.nominal) : ''}</td><td class="r"><b>${rp(k.saldo)}</b></td><td class="r"><div class="acts">${full && k.ada_nota ? btn('lihatNota', '', 'attach_file', 'ghost sm', { id: k.kas_id }) : ''}${bend && k.sumber !== 'otomatis' ? btn('kasEdit', '', 'edit', 'ghost sm', { id: k.kas_id }) + btn('kasDel', '', 'delete', 'ghost sm', { id: k.kas_id }) : ''}</div></td></tr>`).join('')}</tbody><tfoot><tr><td colspan="3">Total (sesuai filter)</td><td class="r">${rp(fm)}</td><td class="r">${rp(fk)}</td><td colspan="2"></td></tr></tfoot></table></div>
    <h3 style="margin-top:16px;font-size:13px">Subtotal per kategori</h3><div class="bar">${Object.keys(sub).map(k => `<span class="badge b-info">${esc(k)}: ${rp(sub[k])}</span>`).join('')}</div>` : empty('receipt_long', 'Tidak ada transaksi pada periode / filter ini')}</div>`;
  $$('#kasBody .acts .btn').forEach(b => { const ic = $('.ms', b); if (ic && !b.textContent.replace(ic.textContent, '').trim()) b.setAttribute('aria-label', { attach_file: 'Lihat nota', edit: 'Ubah transaksi', delete: 'Hapus transaksi' }[ic.textContent] || 'Aksi'); });
}
const yearRows = y => { let saldo = awalKas() + sum(D().kas.filter(k => +kPer(k).substr(0, 4) < y), k => k.tipe === 'Masuk' ? k.nominal : -k.nominal); const open = saldo;
  const rows = Array.from({ length: 12 }, (_, i) => { const p = perKey(y, i + 1), all = monthKas(p), f = all.filter(kasFilt), mi = sum(f.filter(k => k.tipe === 'Masuk'), k => k.nominal), ke = sum(f.filter(k => k.tipe === 'Keluar'), k => k.nominal); saldo += sum(all, k => k.tipe === 'Masuk' ? k.nominal : -k.nominal); return { bln: BLN_F[i], masuk: mi, keluar: ke, selisih: mi - ke, saldo }; });
  return { rows, open }; };
function kasTahunan(el) {
  const y = S.ui.kasTahun, { rows, open } = yearRows(y), tm = sum(rows, r => r.masuk), tk = sum(rows, r => r.keluar);
  el.innerHTML = `<section class="grid g4">${stat('blue', 'account_balance', 'Saldo Awal Tahun', rpS(open), 'per 1 Jan ' + y)}${stat('green', 'south_west', 'Total Masuk', rpS(tm), 'sepanjang ' + y)}${stat('orange', 'north_east', 'Total Keluar', rpS(tk), 'sepanjang ' + y)}${stat('violet', 'account_balance_wallet', 'Saldo Akhir Tahun', rpS(rows[11].saldo), 'per 31 Des ' + y)}</section>
  <div class="panel"><h3>Grafik Masuk vs Keluar per Bulan</h3><div class="cv"><canvas id="chY" role="img" aria-label="Grafik batang pemasukan dan pengeluaran per bulan"></canvas></div></div>
  <div class="panel"><h3>Rekap 12 Bulan — ${y}</h3><div class="tw"><table class="t"><thead><tr><th>Bulan</th><th class="r">Total Masuk</th><th class="r">Total Keluar</th><th class="r">Selisih</th><th class="r">Saldo Akhir</th></tr></thead><tbody>${rows.map(r => `<tr><td>${r.bln}</td><td class="r pos">${rp(r.masuk)}</td><td class="r neg">${rp(r.keluar)}</td><td class="r ${r.selisih >= 0 ? 'pos' : 'neg'}">${rp(r.selisih)}</td><td class="r"><b>${rp(r.saldo)}</b></td></tr>`).join('')}</tbody><tfoot><tr><td>Total ${y}</td><td class="r">${rp(tm)}</td><td class="r">${rp(tk)}</td><td class="r">${rp(tm - tk)}</td><td class="r">${rp(rows[11].saldo)}</td></tr></tfoot></table></div><p style="font-size:12px;color:var(--muted);margin:8px 0 0">Saldo akhir selalu dihitung dari seluruh transaksi (tidak terpengaruh filter jenis/kategori).</p></div>`;
  mkChart('chY', { type: 'bar', data: { labels: BLN, datasets: [{ label: 'Masuk', data: rows.map(r => r.masuk), backgroundColor: '#16A34A', borderRadius: 5 }, { label: 'Keluar', data: rows.map(r => r.keluar), backgroundColor: '#F97316', borderRadius: 5 }] },
    options: { plugins: { tooltip: { callbacks: { label: c => ` ${c.dataset.label}: ${rp(c.raw)}` } } }, scales: { y: { ticks: { callback: v => rpS(v) }, grid: { color: cssv('--border') } }, x: { grid: { display: false } } } } });
}
function kasForm(k) {
  const edit = !!k, tipe0 = k ? k.tipe : 'Masuk';
  openModal({ title: edit ? 'Koreksi Transaksi' : 'Tambah Transaksi', submit: 'Simpan Transaksi', body: `<div class="frm c2">${fld('Tanggal', 'tanggal', { type: 'date', req: 1, val: k ? k.tanggal : todayStr() })}${fld('Periode (bulan)', 'periode', { type: 'month', val: k ? kPer(k) : todayStr().substr(0, 7) })}
    <div class="fld"><label>Jenis <b>*</b></label>${sel('tipe', ['Masuk', 'Keluar'], tipe0, { req: 1 }).replace('<select ', '<select data-change="kasTipe" ')}<span class="err">Wajib diisi.</span></div>
    ${fld('Kategori', 'kategori', { type: 'select', opts: tipe0 === 'Masuk' ? KAT_IN : KAT_OUT, req: 1, val: k && k.kategori })}
    ${fld('Nominal (Rp)', 'nominal', { type: 'number', req: 1, min: 1, val: k && k.nominal, inputmode: 'numeric', msg: 'Nominal harus lebih dari nol.' })}${fld('Foto nota (opsional)', 'nota', { type: 'file' })}${fld('Keterangan', 'keterangan', { type: 'textarea', val: k && k.keterangan, full: 1 })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return;
      const go2 = lanjut => fileToData(v.nota).then(nota => { closeModal();
        const rec = { kas_id: k && k.kas_id, tanggal: v.tanggal, periode: v.periode || v.tanggal.substr(0, 7), tipe: v.tipe, kategori: v.kategori, nominal: +v.nominal, keterangan: v.keterangan, nota, lanjut };
        mut('saveTransaksi', [rec], { reopen: () => kasForm(k), onWarn: r => confirmBox('Peringatan Saldo', esc(r.message) + '<br>Tetap simpan transaksi ini?', () => go2(true), { yes: 'Tetap simpan', cls: 'red' }),
          apply() { const r2 = { kas_id: k ? k.kas_id : tmp('K'), tanggal: rec.tanggal, periode: rec.periode, tipe: rec.tipe, kategori: rec.kategori, nominal: rec.nominal, keterangan: rec.keterangan, sumber: 'manual', ada_nota: nota ? 1 : (k && k.ada_nota) || 0, kk_id: '', bayar_id: '' }; if (k) { const i = D().kas.findIndex(x => x.kas_id === k.kas_id); D().kas[i] = r2; } else D().kas.push(r2); S.ui.kasTahun = +rec.periode.substr(0, 4); S.ui.kasBulan = +rec.periode.substr(5, 2); } });
      }).catch(e => toast(e.message, 'err'));
      const sisa = saldoNow() - (k ? (k.tipe === 'Masuk' ? k.nominal : -k.nominal) : 0);
      if (v.tipe === 'Keluar' && +v.nominal > sisa) return confirmBox('Peringatan Saldo', `Pengeluaran <b>${rp(v.nominal)}</b> melebihi saldo kas <b>${rp(sisa)}</b>. Tetap simpan?`, () => go2(true), { yes: 'Tetap simpan', cls: 'red' });
      go2(false); } });
}
function kasCsv() {
  if (S.ui.kastab === 'tahunan') { const { rows } = yearRows(S.ui.kasTahun); downloadText(`kas-tahunan-${S.ui.kasTahun}.csv`, toCsv(['Bulan', 'Masuk', 'Keluar', 'Selisih', 'Saldo Akhir'], rows.map(r => [r.bln, r.masuk, r.keluar, r.selisih, r.saldo]))); return; }
  const per = perKey(S.ui.kasTahun, S.ui.kasBulan); let run = saldoBefore(per);
  const rows = monthKas(per).sort(byDate).map(k => { run += k.tipe === 'Masuk' ? k.nominal : -k.nominal; return [k, run]; }).filter(x => kasFilt(x[0]));
  downloadText(`kas-bulanan-${per}.csv`, toCsv(['Tanggal', 'Jenis', 'Kategori', 'Keterangan', 'Masuk', 'Keluar', 'Saldo'], rows.map(([k, s]) => [k.tanggal, k.tipe, k.kategori, k.keterangan, k.tipe === 'Masuk' ? k.nominal : '', k.tipe === 'Keluar' ? k.nominal : '', s])));
}

/* ====================== SURAT ====================== */
const JENIS = ['Pengantar KTP', 'Pengantar KK', 'Pengantar Domisili', 'Pengantar SKTM', 'Pengantar Nikah'];
const sCan = { draf: () => isP('sekretaris'), setuju: () => isP('ketua') };
function suratAksi(s) {
  let h = '';
  if (s.status === 'Disetujui') h += btn('pdf', 'PDF', 'picture_as_pdf', 'ghost sm', { id: s.surat_id });
  if (sCan.draf() && ['Diajukan', 'Draf Sekretaris'].includes(s.status)) h += btn('draf', s.status === 'Diajukan' ? 'Buat Draf' : 'Ubah Draf', 'edit_note', 'sm', { id: s.surat_id });
  if (sCan.setuju() && s.status === 'Draf Sekretaris') h += btn('setuju', 'Setujui', 'check', 'green sm', { id: s.surat_id }) + btn('tolakS', 'Tolak', 'close', 'red sm', { id: s.surat_id });
  if (sCan.setuju() && s.status === 'Diajukan') h += btn('tolakS', 'Tolak', 'close', 'red sm', { id: s.surat_id });
  return h;
}
PAGES.surat = { title: 'Surat', sub: 'Pengajuan, draf, persetujuan, dan unduhan surat pengantar', render(el) {
  const antr = isP('ketua') ? D().surat.filter(s => s.status === 'Draf Sekretaris') : isP('sekretaris') ? D().surat.filter(s => s.status === 'Diajukan') : [];
  el.innerHTML = `<div class="bar" style="justify-content:space-between"><div class="note" style="flex:1">${role() === 'warga' ? 'Ajukan surat pengantar dari HP. Alur: Diajukan → Draf Sekretaris → Disetujui/Ditolak Ketua RT → PDF bisa diunduh.' : role() === 'sekretaris' ? 'Buat draf untuk pengajuan baru, lalu diteruskan ke Ketua RT.' : 'Setujui atau tolak draf yang sudah disiapkan Sekretaris.'}</div>${role() === 'warga' ? btn('suratNew', 'Ajukan Surat', 'add') : ''}</div>
  ${antr.length ? `<div class="panel" style="border-left:4px solid var(--orange)"><h3>${isP('ketua') ? 'Antrean Persetujuan' : 'Antrean Draf'} (${antr.length})</h3><ul class="rank">${antr.map(s => `<li><span class="t"><b>${esc(s.pemohon)}</b> · ${esc(s.jenis)}<br><small style="color:var(--muted)">${esc(s.keperluan)} · ${tglI(s.tgl_ajuan)}</small></span><div class="acts">${suratAksi(s)}</div></li>`).join('')}</ul></div>` : ''}
  <div class="panel"><div class="bar" style="margin-bottom:12px">${sel('sst', ['Diajukan', 'Draf Sekretaris', 'Disetujui', 'Ditolak'], S.ui.sst, { bind: 'sst', r: 'suratTable', blank: 'Semua status', label: 'Status' })}${sel('sjenis', JENIS, S.ui.sjenis, { bind: 'sjenis', r: 'suratTable', blank: 'Semua jenis', label: 'Jenis' })}</div><div id="sTbl"></div></div>`;
  RENDER.suratTable();
} };
RENDER.suratTable = () => { const el = $('#sTbl'); if (!el) return; const rows = D().surat.filter(s => (!S.ui.sst || s.status === S.ui.sst) && (!S.ui.sjenis || s.jenis === S.ui.sjenis)).sort((a, b) => b.tgl_ajuan.localeCompare(a.tgl_ajuan)), pg = paged('sr', rows);
  el.innerHTML = rows.length ? `<div class="tw"><table class="t" style="min-width:760px"><thead><tr><th>Nomor</th><th>Pemohon</th><th>Jenis</th><th>Keperluan</th><th>Diajukan</th><th>Status</th><th class="r">Aksi</th></tr></thead><tbody>${pg.rows.map(s => `<tr><td class="num">${esc(s.nomor || '—')}</td><td><b>${esc(s.pemohon)}</b></td><td>${esc(s.jenis)}</td><td>${esc(s.keperluan)}</td><td>${tglI(s.tgl_ajuan)}</td><td>${badge(s.status)}${s.status === 'Ditolak' ? `<br><small style="color:var(--danger)">${esc(s.alasan_tolak)}</small>` : ''}</td><td class="r"><div class="acts">${suratAksi(s)}</div></td></tr>`).join('')}</tbody></table></div>${moreBtn('sr', pg)}` : empty('drafts', 'Belum ada surat'); };
function suratForm() {
  const mem = D().warga.filter(w => w.aktif === 'ya');
  openModal({ title: 'Ajukan Surat Pengantar', submit: 'Kirim Pengajuan', body: `<div class="frm">${fld('Pemohon (anggota keluarga)', 'warga_id', { type: 'select', opts: mem.map(w => [w.warga_id, `${w.nama} (${w.hubungan_kk})`]), req: 1, blank: 'Pilih pemohon…' })}${fld('Jenis surat', 'jenis', { type: 'select', opts: JENIS, req: 1, blank: 'Pilih jenis…' })}${fld('Keperluan', 'keperluan', { type: 'textarea', req: 1, ph: 'Contoh: perpanjangan KTP' })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; closeModal(); mut('ajukanSurat', [v], { reopen: suratForm, apply() { const w = mem.find(x => x.warga_id === v.warga_id); D().surat.push({ surat_id: tmp('S'), warga_id: v.warga_id, pemohon: w.nama, jenis: v.jenis, keperluan: v.keperluan, status: 'Diajukan', nomor: '', tgl_ajuan: todayStr(), kk_id: D().user.kk_id }); } }); } });
}
function drafForm(id) {
  const s = D().surat.find(x => x.surat_id === id); if (!s) return;
  openModal({ title: 'Draf Surat — ' + s.jenis, submit: 'Kirim ke Ketua RT', body: `<dl class="kv"><dt>Pemohon</dt><dd>${esc(s.pemohon)}</dd><dt>Keperluan</dt><dd>${esc(s.keperluan)}</dd></dl><div class="frm" style="margin-top:12px">${fld('Catatan / uraian tambahan pada surat (opsional)', 'catatan', { type: 'textarea', val: s.catatan_draf })}</div><p class="note" style="margin-top:10px">Identitas pemohon diambil otomatis dari data KK dan Warga. Nomor surat dibuat saat Ketua RT menyetujui.</p>`,
    onSubmit() { const v = readForm($('#mBody')); closeModal(); mut('buatDraf', [id, v.catatan], { apply() { s.status = 'Draf Sekretaris'; s.catatan_draf = v.catatan; } }); } });
}
/* ====================== BERANDA SURAT ====================== */
PAGES.bsurat = { title: 'Beranda Surat', sub: 'Statistik dan antrean surat pengantar', render(el) {
  const S0 = D().surat, cnt = st => S0.filter(s => s.status === st).length, ym = now0.getFullYear() + '-' + pad2(now0.getMonth() + 1);
  const antr = isP('ketua') ? S0.filter(s => s.status === 'Draf Sekretaris') : isP('sekretaris') ? S0.filter(s => s.status === 'Diajukan') : [];
  const recent = S0.slice().sort((a, b) => b.tgl_ajuan.localeCompare(a.tgl_ajuan)).slice(0, 8);
  el.innerHTML = `${role() === 'warga' ? `<div class="bar" style="justify-content:flex-end">${btn('suratNew', 'Ajukan Surat', 'add')}</div>` : ''}
  <section class="grid g5">${stat('blue', 'outbox', 'Diajukan', cnt('Diajukan'), 'menunggu draf')}${stat('orange', 'pending_actions', 'Dalam Proses', cnt('Draf Sekretaris'), 'menunggu Ketua RT')}${stat('green', 'task_alt', 'Disetujui', cnt('Disetujui'), 'PDF tersedia')}${stat('red', 'cancel', 'Ditolak', cnt('Ditolak'), 'dengan alasan')}${stat('violet', 'calendar_month', 'Surat Bulan Ini', S0.filter(s => String(s.tgl_ajuan).startsWith(ym)).length, perLbl(ym))}</section>
  <section class="grid g2"><div class="panel"><h3>Surat per Jenis</h3>${S0.length ? '<div class="cv"><canvas id="chS1" role="img" aria-label="Grafik surat per jenis"></canvas></div>' : empty('bar_chart', 'Belum ada data')}</div><div class="panel"><h3>Tren Pengajuan per Bulan</h3>${S0.length ? '<div class="cv"><canvas id="chS2" role="img" aria-label="Grafik tren pengajuan per bulan"></canvas></div>' : empty('show_chart', 'Belum ada data')}</div></section>
  <section class="grid g21"><div class="panel"><h3>Surat Terbaru</h3>${recent.length ? `<div class="tw"><table class="t" style="min-width:600px"><thead><tr><th>Nomor</th><th>Pemohon</th><th>Jenis</th><th>Status</th><th class="r">Aksi</th></tr></thead><tbody>${recent.map(s => `<tr><td class="num">${esc(s.nomor || '—')}</td><td><b>${esc(s.pemohon)}</b></td><td>${esc(s.jenis)}</td><td>${badge(s.status)}</td><td class="r"><div class="acts">${suratAksi(s)}</div></td></tr>`).join('')}</tbody></table></div>` : empty('drafts', 'Belum ada surat')}</div>
  <div class="panel"><h3>${isP('ketua') ? 'Antrean Persetujuan' : isP('sekretaris') ? 'Antrean Draf' : 'Status Pengajuan Anda'}</h3>${antr.length ? `<ul class="rank">${antr.map(s => `<li><span class="t"><b>${esc(s.pemohon)}</b><br><small style="color:var(--muted)">${esc(s.jenis)}</small></span><div class="acts">${suratAksi(s)}</div></li>`).join('')}</ul>` : role() === 'warga' ? `<p style="color:var(--muted);margin:0">${S0.filter(s => !['Disetujui', 'Ditolak'].includes(s.status)).length} surat sedang diproses. Surat yang disetujui dapat diunduh di menu Surat.</p>` : empty('inbox', 'Antrean kosong')}</div></section>`;
  if (S0.length) {
    const jl = JENIS.map(j => j.replace('Pengantar ', '')), jv = JENIS.map(j => S0.filter(s => s.jenis === j).length);
    mkChart('chS1', { type: 'bar', data: { labels: jl, datasets: [{ data: jv, backgroundColor: PAL.slice(0, 5), borderRadius: 6 }] }, options: { plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, ticks: { precision: 0 }, grid: { color: cssv('--border') } }, x: { grid: { display: false } } } } });
    const ms = Array.from({ length: 6 }, (_, i) => { const d = new Date(now0.getFullYear(), now0.getMonth() - 5 + i, 1); return d.getFullYear() + '-' + pad2(d.getMonth() + 1); });
    mkChart('chS2', { type: 'line', data: { labels: ms.map(perLbl), datasets: [{ data: ms.map(m => S0.filter(s => String(s.tgl_ajuan).startsWith(m)).length), borderColor: '#6D28D9', backgroundColor: 'rgba(109,40,217,.15)', fill: true, tension: .3, pointRadius: 4 }] }, options: { plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, ticks: { precision: 0 }, grid: { color: cssv('--border') } }, x: { grid: { display: false } } } } });
  }
} };

/* ====================== INVENTARIS RT ====================== */
const KAT_INV = ['Perlengkapan Acara', 'Elektronik', 'Kebersihan', 'Keamanan', 'Lainnya'], KOND = ['Baik', 'Rusak Ringan', 'Rusak Berat'];
const pinjamAktif = id => sum(D().peminjaman.filter(p => p.barang_id === id && p.status === 'Dipinjam'), p => p.jumlah);
const telat = p => p.status === 'Dipinjam' && p.tgl_kembali < todayStr() ? Math.round((new Date(todayStr()) - new Date(p.tgl_kembali)) / 864e5) : 0;
const kelolaInv = () => isP('sekretaris', 'bendahara');
PAGES.inv = { title: 'Beranda Inventaris RT', sub: 'Aset milik RT dan peminjaman barang', render(el) {
  const I = D().inventaris, units = sum(I, b => b.jumlah), baik = sum(I.filter(b => b.kondisi === 'Baik'), b => b.jumlah), rusak = sum(I.filter(b => b.kondisi !== 'Baik'), b => b.jumlah);
  const pj = sum(D().peminjaman.filter(p => p.status === 'Dipinjam'), p => p.jumlah), kats = uniq(I.map(b => b.kategori));
  el.innerHTML = `<section class="grid g5">${stat('blue', 'category', 'Total Jenis Barang', I.length, 'item terdaftar')}${stat('violet', 'inventory_2', 'Total Unit', units, 'seluruh barang')}${stat('green', 'check_circle', 'Kondisi Baik', baik, fmtPct(pct(baik, units)))}${stat('orange', 'build', 'Rusak / Perbaikan', rusak, 'perlu perhatian')}${stat('teal', 'swap_horiz', 'Sedang Dipinjam', pj, 'unit keluar')}</section>
  <section class="grid g2"><div class="panel"><h3>Kondisi Barang</h3>${I.length ? '<div class="cv s"><canvas id="chI1" role="img" aria-label="Donut kondisi barang"></canvas></div>' + legend(KOND, ['#16A34A', '#F97316', '#DC2626']) : empty('donut_large', 'Belum ada barang')}</div><div class="panel"><h3>Barang per Kategori</h3>${I.length ? '<div class="cv s"><canvas id="chI2" role="img" aria-label="Grafik barang per kategori"></canvas></div>' : empty('bar_chart', 'Belum ada barang')}</div></section>
  <div class="panel"><div class="ph">${role() === 'warga' ? 'Barang yang Bisa Dipinjam' : 'Daftar Inventaris'}${kelolaInv() ? btn('invNew', 'Tambah Barang', 'add', 'sm') : ''}</div><div class="bar" style="margin-bottom:10px"><input class="in" data-bind="vq2" data-r="invTable" placeholder="Cari kode / nama barang" value="${esc(S.ui.vq2 || '')}" aria-label="Cari barang" style="flex:2">${sel('vkat', KAT_INV, S.ui.vkat, { bind: 'vkat', r: 'invTable', blank: 'Semua kategori', label: 'Kategori' })}</div><div id="invTbl"></div></div>
  <div class="panel"><div class="ph">Peminjaman ${isP('sekretaris', 'bendahara') ? btn('pinjamNew', 'Catat Peminjaman', 'add', 'sm') : ''}</div><div id="pjTbl"></div></div>`;
  RENDER.invTable(); RENDER.pjTable();
  if (I.length) { donut('chI1', KOND, KOND.map(k => sum(I.filter(b => b.kondisi === k), b => b.jumlah)), String(units), 'unit', ['#16A34A', '#F97316', '#DC2626']);
    mkChart('chI2', { type: 'bar', data: { labels: kats, datasets: [{ data: kats.map(k => sum(I.filter(b => b.kategori === k), b => b.jumlah)), backgroundColor: PAL, borderRadius: 6 }] }, options: { indexAxis: 'y', plugins: { legend: { display: false } }, scales: { x: { beginAtZero: true, grid: { color: cssv('--border') } }, y: { grid: { display: false } } } } }); }
} };
RENDER.invTable = () => { const el = $('#invTbl'); if (!el) return; const q = (S.ui.vq2 || '').toLowerCase(), w = role() === 'warga', kl = kelolaInv();
  const rows = D().inventaris.filter(b => (!w || b.kondisi !== 'Rusak Berat') && (!q || (b.kode + b.nama).toLowerCase().includes(q)) && (!S.ui.vkat || b.kategori === S.ui.vkat)), pg = paged('inv', rows);
  el.innerHTML = rows.length ? `<div class="tw"><table class="t" style="min-width:820px"><thead><tr><th>Kode</th><th>Nama</th><th>Kategori</th><th class="c">Tersedia/Total</th><th>Kondisi</th><th>Lokasi</th><th>Perolehan</th>${w ? '' : '<th class="r">Nilai</th>'}<th class="r">Aksi</th></tr></thead><tbody>${pg.rows.map(b => { const av = b.jumlah - pinjamAktif(b.barang_id); return `<tr><td class="num">${esc(b.kode)}</td><td><b>${esc(b.nama)}</b></td><td>${esc(b.kategori)}</td><td class="c num">${av}/${b.jumlah}</td><td>${badge(b.kondisi)}</td><td>${esc(b.lokasi)}</td><td>${tglI(b.tgl_perolehan)}</td>${w ? '' : `<td class="r">${b.nilai ? rp(b.nilai) : '-'}</td>`}<td class="r"><div class="acts">${b.ada_foto ? btn('invFoto', '', 'image', 'ghost sm', { id: b.barang_id }) : ''}${av > 0 && b.kondisi !== 'Rusak Berat' ? btn('pinjamNew', 'Pinjam', 'swap_horiz', 'sm', { id: b.barang_id }) : ''}${kl ? btn('invEdit', '', 'edit', 'ghost sm', { id: b.barang_id }) + btn('invDel', '', 'delete', 'ghost sm', { id: b.barang_id }) : ''}</div></td></tr>`; }).join('')}</tbody></table></div>${moreBtn('inv', pg)}` : empty('inventory_2', 'Belum ada barang'); 
  $$('#invTbl .acts .btn').forEach(b => { const ic = $('.ms', b); if (ic && !b.textContent.replace(ic.textContent, '').trim()) b.setAttribute('aria-label', { image: 'Lihat foto', edit: 'Ubah barang', delete: 'Hapus barang' }[ic.textContent] || 'Aksi'); }); };
RENDER.pjTable = () => { const el = $('#pjTbl'); if (!el) return; const kl = kelolaInv(), rows = D().peminjaman.slice().sort((a, b) => b.tgl_pinjam.localeCompare(a.tgl_pinjam));
  el.innerHTML = rows.length ? `<div class="tw"><table class="t" style="min-width:720px"><thead><tr><th>Peminjam</th><th>Barang</th><th class="c">Jml</th><th>Pinjam</th><th>Kembali</th><th>Status</th>${kl ? '<th class="r">Aksi</th>' : ''}</tr></thead><tbody>${rows.map(p => { const b = D().inventaris.find(x => x.barang_id === p.barang_id) || {}, k = kkOf(p.kk_id), t = telat(p); return `<tr><td><b>${esc(k.kepala_keluarga || (role() === 'warga' ? 'Keluarga Anda' : '-'))}</b></td><td>${esc(b.nama)}</td><td class="c num">${p.jumlah}</td><td>${tglI(p.tgl_pinjam)}</td><td>${tglI(p.tgl_kembali)}</td><td>${badge(p.status)} ${t ? `<span class="badge b-red">Terlambat ${t} hari</span>` : ''}</td>${kl ? `<td class="r"><div class="acts">${p.status === 'Diajukan' ? btn('pjSet', 'Setujui', 'check', 'green sm', { id: p.pinjam_id, s: 'Dipinjam' }) + btn('pjSet', 'Tolak', 'close', 'red sm', { id: p.pinjam_id, s: 'Ditolak' }) : ''}${p.status === 'Dipinjam' ? btn('pjSet', 'Kembalikan', 'assignment_return', 'sm', { id: p.pinjam_id, s: 'Dikembalikan' }) : ''}</div></td>` : ''}</tr>`; }).join('')}</tbody></table></div>` : empty('swap_horiz', 'Belum ada peminjaman'); };
function barangForm(b) {
  openModal({ title: b ? 'Ubah Barang' : 'Tambah Barang', submit: 'Simpan Barang', body: `<div class="frm c2">${fld('Kode (otomatis bila kosong)', 'kode', { val: b && b.kode })}${fld('Nama barang', 'nama', { req: 1, val: b && b.nama })}${fld('Kategori', 'kategori', { type: 'select', opts: KAT_INV, val: b && b.kategori })}${fld('Jumlah (unit)', 'jumlah', { type: 'number', req: 1, min: 0, val: b ? b.jumlah : 1, inputmode: 'numeric' })}${fld('Kondisi', 'kondisi', { type: 'select', opts: KOND, req: 1, val: b ? b.kondisi : 'Baik' })}${fld('Lokasi simpan', 'lokasi', { val: b && b.lokasi })}${fld('Tanggal perolehan', 'tgl_perolehan', { type: 'date', val: b && b.tgl_perolehan })}${fld('Nilai (Rp, opsional)', 'nilai', { type: 'number', min: 0, val: b && b.nilai, inputmode: 'numeric' })}${fld('Foto (opsional)', 'foto', { type: 'file', full: 1 })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; fileToData(v.foto).then(foto => { closeModal(); const rec = Object.assign({}, v, { foto, barang_id: b && b.barang_id, jumlah: +v.jumlah, nilai: +v.nilai || 0 });
      mut('saveBarang', [rec], { reopen: () => barangForm(b), apply() { const o = { kode: v.kode || (b && b.kode) || 'INV-…', nama: v.nama, kategori: v.kategori, jumlah: +v.jumlah, kondisi: v.kondisi, lokasi: v.lokasi, tgl_perolehan: v.tgl_perolehan, nilai: +v.nilai || 0 }; if (b) Object.assign(D().inventaris.find(x => x.barang_id === b.barang_id), o); else D().inventaris.push(Object.assign({ barang_id: tmp('B'), ada_foto: foto ? 1 : 0 }, o)); } }); }).catch(e => toast(e.message, 'err')); } });
}
function pinjamForm(barangId) {
  const pengurus = isP('sekretaris', 'bendahara'), av = D().inventaris.filter(b => b.kondisi !== 'Rusak Berat' && b.jumlah - pinjamAktif(b.barang_id) > 0);
  openModal({ title: pengurus ? 'Catat Peminjaman' : 'Ajukan Peminjaman', submit: pengurus ? 'Catat' : 'Ajukan', body: `<div class="frm c2">${fld('Barang', 'barang_id', { type: 'select', opts: av.map(b => [b.barang_id, `${b.nama} (tersedia ${b.jumlah - pinjamAktif(b.barang_id)})`]), req: 1, blank: 'Pilih barang…', val: barangId, full: 1 })}${pengurus ? fld('Peminjam (KK)', 'kk_id', { type: 'select', opts: kkOpts(), req: 1, blank: 'Pilih KK…', full: 1 }) : ''}${fld('Jumlah', 'jumlah', { type: 'number', req: 1, min: 1, val: 1, inputmode: 'numeric' })}${fld('Tanggal pinjam', 'tgl_pinjam', { type: 'date', req: 1, val: todayStr() })}${fld('Tanggal kembali', 'tgl_kembali', { type: 'date', req: 1 })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; if (v.tgl_kembali < v.tgl_pinjam) return toast('Tanggal kembali tidak boleh sebelum tanggal pinjam.', 'err');
      const b = D().inventaris.find(x => x.barang_id === v.barang_id); if (+v.jumlah > b.jumlah - pinjamAktif(b.barang_id)) return toast('Stok tersedia tidak cukup.', 'err'); closeModal();
      mut('pinjamBarang', [Object.assign({}, v, { jumlah: +v.jumlah })], { reopen: () => pinjamForm(barangId), apply() { D().peminjaman.push({ pinjam_id: tmp('M'), barang_id: v.barang_id, kk_id: pengurus ? v.kk_id : D().user.kk_id, jumlah: +v.jumlah, tgl_pinjam: v.tgl_pinjam, tgl_kembali: v.tgl_kembali, status: pengurus ? 'Dipinjam' : 'Diajukan' }); } }); } });
}
/* ====================== LAPOR LINGKUNGAN ====================== */
const KAT_LAP = ['Kebersihan', 'Keamanan', 'Infrastruktur', 'Sosial', 'Lainnya'];
const tindak = () => isP('sekretaris', 'ketua');
PAGES.lapor = { title: 'Lapor Lingkungan', sub: 'Laporkan dan pantau kondisi lingkungan', render(el) {
  const L = D().laporan, c = s => L.filter(x => x.status === s).length;
  el.innerHTML = `<div class="bar" style="justify-content:space-between"><section class="grid g3" style="flex:1">${stat('blue', 'fiber_new', 'Baru', c('Baru'), 'belum ditangani')}${stat('orange', 'autorenew', 'Diproses', c('Diproses'), 'sedang ditindak')}${stat('green', 'task_alt', 'Selesai', c('Selesai'), 'tuntas')}</section></div>
  <div class="panel"><div class="ph">Daftar Laporan ${btn('laporNew', 'Buat Laporan', 'add', 'sm')}</div><div class="bar" style="margin-bottom:10px">${sel('lst', ['Baru', 'Diproses', 'Selesai'], S.ui.lst, { bind: 'lst', r: 'page:lapor', blank: 'Semua status', label: 'Status' })}</div>
  ${L.filter(x => !S.ui.lst || x.status === S.ui.lst).sort((a, b) => b.tanggal.localeCompare(a.tanggal)).map(x => `<article style="border:1px solid var(--border);border-radius:12px;padding:12px;margin-bottom:10px"><div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap"><b>${esc(x.kategori)}</b>${badge(x.status)}</div><p style="margin:6px 0">${esc(x.deskripsi)}</p><small style="color:var(--muted)">${tglI(x.tanggal)}${x.lokasi ? ' · ' + esc(x.lokasi) : ''}${role() !== 'warga' ? ' · oleh ' + esc(x.pelapor) : ''}</small>${x.tanggapan ? `<div class="note" style="margin-top:8px"><b>Tanggapan:</b> ${esc(x.tanggapan)}</div>` : ''}<div class="acts" style="justify-content:flex-start;margin-top:8px">${x.ada_foto ? btn('laporFoto', 'Foto', 'image', 'ghost sm', { id: x.laporan_id }) : ''}${tindak() ? btn('laporSt', 'Tindak Lanjut', 'edit_note', 'sm', { id: x.laporan_id }) : ''}</div></article>`).join('') || empty('campaign', 'Belum ada laporan')}</div>`;
} };
function laporForm() {
  openModal({ title: 'Buat Laporan Lingkungan', submit: 'Kirim Laporan', body: `<div class="frm">${fld('Kategori', 'kategori', { type: 'select', opts: KAT_LAP, req: 1, blank: 'Pilih kategori…' })}${fld('Deskripsi', 'deskripsi', { type: 'textarea', req: 1 })}${fld('Lokasi', 'lokasi', { ph: 'Contoh: Blok B depan No. 4' })}${fld('Foto (opsional)', 'foto', { type: 'file' })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; fileToData(v.foto).then(foto => { closeModal(); mut('kirimLaporan', [Object.assign({}, v, { foto })], { reopen: laporForm, apply() { D().laporan.push({ laporan_id: tmp('L'), user_id: D().user.user_id, pelapor: D().user.nama, kategori: v.kategori, deskripsi: v.deskripsi, lokasi: v.lokasi, status: 'Baru', tanggal: todayStr(), tanggapan: '', ada_foto: foto ? 1 : 0 }); } }); }).catch(e => toast(e.message, 'err')); } });
}
function laporTindak(id) {
  const x = D().laporan.find(l => l.laporan_id === id); if (!x) return;
  openModal({ title: 'Tindak Lanjut Laporan', body: `<p>${esc(x.deskripsi)}</p><div class="frm">${fld('Status', 'status', { type: 'select', opts: ['Baru', 'Diproses', 'Selesai'], val: x.status, req: 1 })}${fld('Tanggapan', 'tanggapan', { type: 'textarea', val: x.tanggapan })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; closeModal(); mut('updateLaporan', [id, v.status, v.tanggapan], { apply() { x.status = v.status; x.tanggapan = v.tanggapan; } }); } });
}

/* ====================== PENGURUS & INFO ====================== */
const kon = t => D().konten.filter(k => k.tipe === t).sort((a, b) => (a.urutan - b.urutan) || b.tanggal.localeCompare(a.tanggal));
const kelolaInfo = () => isP('sekretaris', 'ketua');
const wa = hp => { hp = String(hp || '').replace(/\D/g, ''); return hp ? 'https://wa.me/' + (hp.startsWith('0') ? '62' + hp.slice(1) : hp) : ''; };
const kAct = k => kelolaInfo() ? `<div class="acts">${btn('kontenEdit', '', 'edit', 'ghost sm', { id: k.konten_id })}${btn('kontenDel', '', 'delete', 'ghost sm', { id: k.konten_id })}</div>` : '';
PAGES.info = { title: 'Pengurus & Pengumuman', sub: 'Struktur pengurus, pengumuman, ronda, dan kerja bakti', render(el) {
  const add = t => kelolaInfo() ? btn('kontenNew', 'Tambah', 'add', 'sm', { t }) : '';
  el.innerHTML = `<div class="panel"><div class="ph">Struktur Pengurus ${add('pengurus')}</div><div class="grid g3">${kon('pengurus').map(k => { const [nm, hp] = String(k.isi).split('|'); return `<div style="border:1px solid var(--border);border-radius:12px;padding:12px"><small style="color:var(--muted);text-transform:uppercase;font-weight:600">${esc(k.judul)}</small><div style="font:700 15px var(--f-head);margin:2px 0 8px">${esc(nm)}</div><div class="acts" style="justify-content:flex-start">${wa(hp) ? `<a class="btn green sm" href="${wa(hp)}" target="_blank" rel="noopener"><span class="ms">chat</span>WhatsApp</a>` : ''}${kAct(k)}</div></div>`; }).join('') || empty('diversity_3', 'Belum ada data pengurus')}</div></div>
  <div class="panel"><div class="ph">Papan Pengumuman ${add('pengumuman')}</div>${kon('pengumuman').map(k => `<article style="border-bottom:1px solid var(--border);padding:10px 0"><div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap"><b>${esc(k.judul)}</b><small style="color:var(--muted)">${tglI(k.tanggal)}</small></div><p style="margin:4px 0 6px">${esc(k.isi)}</p>${kAct(k)}</article>`).join('') || empty('campaign', 'Belum ada pengumuman')}</div>
  <section class="grid g2"><div class="panel"><div class="ph">Jadwal Ronda ${add('ronda')}</div>${kon('ronda').map(k => `<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;border-bottom:1px solid var(--border)"><span><b>${esc(k.judul)}</b> — ${esc(k.isi)}</span>${kAct(k)}</div>`).join('') || empty('shield', 'Belum ada jadwal')}</div>
  <div class="panel"><div class="ph">Kerja Bakti ${add('kerjabakti')}</div>${kon('kerjabakti').map(k => `<div style="padding:8px 0;border-bottom:1px solid var(--border)"><b>${esc(k.judul)}</b> · ${tglI(k.tanggal)}<br>${esc(k.isi)}${kAct(k)}</div>`).join('') || empty('cleaning_services', 'Belum ada jadwal')}</div></section>`;
  $$('#p-info .acts .btn').forEach(b => { const ic = $('.ms', b); if (ic && !b.textContent.replace(ic.textContent, '').trim()) b.setAttribute('aria-label', ic.textContent === 'edit' ? 'Ubah' : 'Hapus'); });
} };
function kontenForm(t, k) {
  const L = { pengurus: ['Jabatan', 'Nama pengurus', 'No. HP (WhatsApp)'], pengumuman: ['Judul', 'Isi pengumuman', ''], ronda: ['Hari', 'Blok / petugas', ''], kerjabakti: ['Judul kegiatan', 'Keterangan', ''] }[t];
  const pn = t === 'pengurus' ? String(k ? k.isi : '').split('|') : [];
  openModal({ title: (k ? 'Ubah ' : 'Tambah ') + t, body: `<div class="frm">${fld(L[0], 'judul', { req: 1, val: k && k.judul })}${t === 'pengurus' ? fld(L[1], 'nama', { req: 1, val: pn[0] }) + fld(L[2], 'hp', { type: 'tel', val: pn[1], inputmode: 'numeric' }) : fld(L[1], 'isi', { type: t === 'pengumuman' ? 'textarea' : 'text', req: 1, val: k && k.isi })}${t === 'pengumuman' || t === 'kerjabakti' ? fld('Tanggal', 'tanggal', { type: 'date', val: k ? k.tanggal : todayStr() }) : ''}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; closeModal(); const rec = { konten_id: k && k.konten_id, tipe: t, judul: v.judul, isi: t === 'pengurus' ? v.nama + '|' + (v.hp || '') : v.isi, tanggal: v.tanggal || todayStr(), urutan: k ? k.urutan : D().konten.filter(x => x.tipe === t).length + 1 };
      mut('saveKonten', [rec], { reopen: () => kontenForm(t, k), apply() { if (k) Object.assign(D().konten.find(x => x.konten_id === k.konten_id), rec); else D().konten.push(Object.assign({}, rec, { konten_id: tmp('C') })); } }); } });
}

/* ====================== PENGATURAN ====================== */
PAGES.set = { title: 'Pengaturan', sub: 'Akun, tampilan, dan identitas perumahan', render(el) {
  const adm = isP('admin'), kop = isP('admin', 'sekretaris'), c = D().cfg, dark = document.documentElement.dataset.theme === 'dark';
  el.innerHTML = `<section class="grid g2"><div class="panel"><h3>Akun Saya</h3><dl class="kv"><dt>Nama</dt><dd>${esc(D().user.nama)}</dd><dt>Peran</dt><dd>${ROLE_LBL[role()]}</dd><dt>No. HP</dt><dd>${esc(D().user.no_hp)}</dd></dl><div class="bar" style="margin-top:14px">${btn('pinForm', 'Ganti PIN', 'key')}${btn('theme', dark ? 'Mode Terang' : 'Mode Gelap', dark ? 'light_mode' : 'dark_mode', 'ghost')}${btn('refresh', 'Muat Ulang Data', 'sync', 'ghost')}</div></div>
  ${isP('admin', 'bendahara') ? `<div class="panel"><h3>QRIS Pembayaran Iuran</h3><p style="color:var(--muted);margin-top:0">${c.qris_ada ? 'QRIS sudah diunggah.' : 'Belum ada QRIS.'} Gambar QRIS statis RT ditampilkan kepada warga saat membayar.</p><label class="btn ghost" for="upQris" style="cursor:pointer"><span class="ms">qr_code_2</span>Unggah QRIS</label><input id="upQris" type="file" accept="image/*" class="sr" data-change="upAset" data-j="qris"></div>` : ''}</section>
  ${kop ? `<div class="panel"><h3>Kop Perumahan (PDF surat &amp; laporan)</h3><div class="frm c2" id="kopF">${fld('Nama perumahan', 'nama_perumahan', { val: c.nama_perumahan, req: 1 })}${fld('Kode surat', 'kode_surat', { val: c.kode_surat, ph: 'RT-LWS' })}${fld('RT', 'rt', { val: c.rt })}${fld('RW', 'rw', { val: c.rw })}${fld('Alamat pada kop', 'alamat_kop', { val: c.alamat_kop, full: 1 })}</div><p class="note w" style="margin-top:10px">Nomor RT/RW dan nama kecamatan perlu dikonfirmasi pengurus sebelum surat dicetak.</p><div style="margin-top:12px">${btn('saveKop', 'Simpan Kop', 'save')}</div>
    <h3 style="margin:18px 0 8px">Pratinjau Kop</h3><div style="background:#fff;color:#000;border:1px solid var(--border);border-radius:10px;padding:12px">${kopPreview()}</div>
    ${adm ? `<div class="bar" style="margin-top:12px"><label class="btn ghost" for="upLd" style="cursor:pointer"><span class="ms">upload</span>Logo Daerah (kiri)</label><input id="upLd" type="file" accept="image/*" class="sr" data-change="upAset" data-j="logo_daerah"><label class="btn ghost" for="upLp" style="cursor:pointer"><span class="ms">upload</span>Logo Perumahan (kanan)</label><input id="upLp" type="file" accept="image/*" class="sr" data-change="upAset" data-j="logo_perumahan"></div>` : '<p style="color:var(--muted);font-size:12px">Logo hanya dapat diunggah oleh Admin IT.</p>'}</div>` : ''}
  ${adm ? `<div class="panel"><h3>Keuangan &amp; Cadangan</h3><div class="frm c2" id="sysF">${fld('Saldo awal kas (Rp)', 'saldo_awal', { type: 'number', val: c.saldo_awal, min: 0 })}${fld('Iuran bulanan default (Rp)', 'iuran_default', { type: 'number', val: c.iuran_default, min: 1 })}${fld('Info rekening / catatan pembayaran', 'rekening_info', { val: c.rekening_info, full: 1 })}</div><div class="bar" style="margin-top:12px">${btn('saveSys', 'Simpan', 'save')}${btn('backup', 'Cadangkan Sekarang', 'backup', 'ghost')}<span style="color:var(--muted);font-size:13px">Cadangan terakhir: ${esc(c.backup_terakhir || 'belum ada')}</span></div></div>
  <div class="panel"><div class="ph">Kelola Akun ${btn('userNew', 'Tambah Akun', 'person_add', 'sm')}</div><div class="tw"><table class="t"><thead><tr><th>Nama</th><th>No. HP</th><th>Peran</th><th>Status</th><th class="r">Aksi</th></tr></thead><tbody>${D().users.map(u => `<tr><td><b>${esc(u.nama)}</b></td><td class="num">${esc(u.no_hp)}</td><td>${ROLE_LBL[u.peran]}</td><td>${badge(u.aktif === 'ya' ? 'Lunas' : 'Belum Bayar', u.aktif === 'ya' ? 'Aktif' : 'Nonaktif')}</td><td class="r"><div class="acts">${btn('userEdit', 'Ubah', 'edit', 'ghost sm', { id: u.user_id })}</div></td></tr>`).join('')}</tbody></table></div></div>` : ''}
  ${isP('admin', 'ketua') ? `<div class="panel"><h3>Log Aktivitas</h3>${logTable(D().log.slice(0, 60))}</div>` : ''}`;
} };
function kopPreview() {
  const c = D().cfg, im = u => u ? `<img src="${u}" style="width:56px;height:56px;object-fit:contain" alt="">` : '<div style="width:56px"></div>';
  return `<div style="display:flex;align-items:center;justify-content:space-between;gap:8px;border-bottom:4px double #000;padding-bottom:6px">${im(S.logos.daerah)}<div style="text-align:center;font-family:Arial"><div style="font-weight:700">${esc(c.nama_perumahan)}</div><div style="font-weight:700;font-size:13px">RUKUN TETANGGA ${esc(c.rt || '...')} / RUKUN WARGA ${esc(c.rw || '...')}</div><div style="font-size:12px">${esc(c.alamat_kop)}</div></div>${im(S.logos.perumahan)}</div>`;
}
function pinForm() {
  openModal({ title: 'Ganti PIN', submit: 'Ganti PIN', body: `<div class="frm">${fld('PIN lama', 'lama', { type: 'password', req: 1, max: 6, inputmode: 'numeric', pat: '^[0-9]{6}$', msg: 'PIN 6 digit.' })}${fld('PIN baru (6 digit)', 'baru', { type: 'password', req: 1, max: 6, inputmode: 'numeric', pat: '^[0-9]{6}$', msg: 'PIN baru harus 6 digit angka.' })}${fld('Ulangi PIN baru', 'ulang', { type: 'password', req: 1, max: 6, inputmode: 'numeric', pat: '^[0-9]{6}$' })}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; if (v.baru !== v.ulang) return toast('Ulangi PIN tidak sama.', 'err'); closeModal(); act('changePin', [v.lama, v.baru]); } });
}
function userForm(u) {
  openModal({ title: u ? 'Ubah Akun' : 'Tambah Akun', submit: 'Simpan Akun', body: `<div class="frm c2">${fld('Nama', 'nama', { req: 1, val: u && u.nama })}${fld('No. HP', 'no_hp', { type: 'tel', req: 1, val: u && u.no_hp, inputmode: 'numeric' })}${fld('Peran', 'peran', { type: 'select', opts: ALLR.map(r => [r, ROLE_LBL[r]]), req: 1, val: u && u.peran || 'warga' })}${fld('Tautkan ke KK (peran Warga)', 'kk_id', { type: 'select', opts: kkOpts(), blank: '— tidak ada —', val: u && u.kk_id })}${fld(u ? 'PIN baru (kosongkan bila tidak diganti)' : 'PIN awal (6 digit)', 'pin', { type: 'password', req: !u, max: 6, inputmode: 'numeric', pat: '^[0-9]{6}$', msg: 'PIN harus 6 digit.' })}${u ? fld('Status', 'aktif', { type: 'select', opts: [['ya', 'Aktif'], ['tidak', 'Nonaktif']], val: u.aktif }) : ''}</div>`,
    onSubmit() { const v = readForm($('#mBody')); if (!v) return; if (!u && !v.pin) return; if (v.pin && !/^[0-9]{6}$/.test(v.pin)) return toast('PIN harus 6 digit.', 'err'); closeModal(); act('saveUser', [Object.assign({}, v, { user_id: u && u.user_id })], { fail: () => userForm(u) }); } });
}

/* ====================== AKSI (delegasi klik) ====================== */
const ACT = {
  login: doLogin, go: d => { go(d.p); }, drawer: d => drawer(d.v === '1'), mclose: closeModal, msubmit: () => S.msubmit && S.msubmit(),
  dl: () => S.dlBlob && downloadUrl(S.dlBlob.url, S.dlBlob.name), theme: () => { setTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark'); dirtyAll(); render(S.page); },
  logout: () => forceLogout(''), print: () => window.print(), refresh: () => refresh(false).then(() => toast('Data dimuat ulang.', 'ok')),
  tab: d => { S.ui[d.k] = d.v; S.ui.limit = {}; S.dirty.add(d.p); render(d.p); }, more: d => { S.ui.limit[d.k] = (S.ui.limit[d.k] || 25) + 25; const f = { kk: 'kkTable', rek: 'rekapTable', iu: 'iuranTable', sr: 'suratTable', inv: 'invTable' }[d.k]; RENDER[f](); },
  /* warga & KK */
  kkNew: () => kkForm(), kkDet: d => kkDetail(d.id), kkEdit: d => kkForm(D().kk.find(k => k.kk_id === d.id)),
  kkToggle: d => { const k = D().kk.find(x => x.kk_id === d.id); closeModal(); mut('toggleKK', [d.id], { apply() { k.aktif = k.aktif === 'ya' ? 'tidak' : 'ya'; } }); },
  wNew: d => anggotaForm(d.id), wEdit: d => anggotaForm(d.kk, D().warga.find(w => w.warga_id === d.id)),
  wToggle: d => { const w = D().warga.find(x => x.warga_id === d.id); mut('toggleWarga', [d.id], { apply() { w.aktif = w.aktif === 'ya' ? 'tidak' : 'ya'; } }); setTimeout(() => kkDetail(w.kk_id), 0); },
  viewKK: d => viewFile('kk', d.id, 'Scan KK'),
  csvWarga: () => downloadText('rekap-warga.csv', toCsv(['Nama', 'NIK', 'Blok', 'No Rumah', 'Jenis Kelamin', 'Tgl Lahir', 'Umur', 'Agama', 'Status Pernikahan', 'Hubungan'], rekapRows().map(x => [x.nama, "'" + x.nik, x.kk && x.kk.blok, x.kk && x.kk.no_rumah, x.jenis_kelamin, x.tgl_lahir, umur(x.tgl_lahir), x.agama, x.status_pernikahan, x.hubungan_kk]))),
  /* iuran */
  terbit: terbitForm, bayar: d => bayarForm(d.id), lihatBukti: d => viewFile('bukti', d.id, 'Bukti Pembayaran'),
  vok: d => { const p = D().pembayaran.find(x => x.bayar_id === d.id), t = D().tagihan.find(x => x.tagihan_id === p.tagihan_id), k = kkOf(t.kk_id);
    mut('verifikasiBayar', [d.id, 'Lunas', ''], { apply() { p.status = 'Lunas'; t.status = 'Lunas'; D().kas.push({ kas_id: tmp('K'), tanggal: todayStr(), tipe: 'Masuk', kategori: 'Iuran Warga', nominal: t.nominal, keterangan: `Iuran ${k.kepala_keluarga} • Blok ${k.blok} No. ${k.no_rumah} • ${perLbl(t.periode)}`, periode: t.periode, kk_id: t.kk_id, bayar_id: d.id, sumber: 'otomatis', ada_nota: 0 }); } }); },
  vtolak: d => confirmBox('Tolak Pembayaran', 'Pembayaran akan ditolak dan warga diminta mengunggah ulang.', v => { const p = D().pembayaran.find(x => x.bayar_id === d.id), t = D().tagihan.find(x => x.tagihan_id === p.tagihan_id); mut('verifikasiBayar', [d.id, 'Ditolak', v.alasan], { apply() { p.status = 'Ditolak'; p.alasan = v.alasan; t.status = 'Ditolak'; } }); }, { reason: 'Alasan penolakan', yes: 'Tolak', cls: 'red' }),
  vbatal: d => confirmBox('Batalkan Verifikasi', 'Transaksi kas otomatis akan dihapus dan status kembali <b>Menunggu Verifikasi</b>. Tercatat di Log.', v => { const p = D().pembayaran.find(x => x.bayar_id === d.id), t = D().tagihan.find(x => x.tagihan_id === p.tagihan_id); mut('batalVerifikasi', [d.id, v.alasan], { apply() { p.status = 'Menunggu Verifikasi'; t.status = 'Menunggu Verifikasi'; D().kas = D().kas.filter(k => k.bayar_id !== d.id); } }); }, { reason: 'Alasan pembatalan', yes: 'Batalkan verifikasi', cls: 'red' }),
  /* kas */
  kasNew: () => kasForm(), kasEdit: d => kasForm(D().kas.find(k => k.kas_id === d.id)), lihatNota: d => viewFile('nota', d.id, 'Nota'),
  kasDel: d => confirmBox('Hapus Transaksi', 'Transaksi manual ini akan dihapus dan tercatat di Log.', () => mut('hapusTransaksi', [d.id], { apply() { D().kas = D().kas.filter(k => k.kas_id !== d.id); } }), { yes: 'Hapus', cls: 'red' }),
  kasCsv, kasPdf: () => { toast('Membuat PDF berkop…', 'sync'); syncBar(true); const t = S.ui.kastab; call('getLaporanPdf', S.token, t, S.ui.kasTahun, S.ui.kasBulan).then(r => { if (!r.success) return toast(r.message, 'err'); showBlob('Laporan Kas', b64Blob(r.data.data, 'application/pdf'), r.data.name); }).catch(e => toast(e.message, 'err')).finally(() => syncBar(false)); },
  /* surat */
  suratNew: suratForm, draf: d => drafForm(d.id), pdf: d => viewFile('surat', d.id, 'Surat Pengantar'),
  setuju: d => confirmBox('Setujui Surat', 'Nomor surat dibuat otomatis dan PDF berkop + QR verifikasi dibuat di server.', () => { const s = D().surat.find(x => x.surat_id === d.id); mut('setujuiSurat', [d.id], { apply() { s.status = 'Disetujui'; s.nomor = '(memproses…)'; s.tgl_putus = todayStr(); } }); }, { yes: 'Setujui', cls: 'green' }),
  tolakS: d => confirmBox('Tolak Surat', 'Surat akan ditolak.', v => { const s = D().surat.find(x => x.surat_id === d.id); mut('tolakSurat', [d.id, v.alasan], { apply() { s.status = 'Ditolak'; s.alasan_tolak = v.alasan; } }); }, { reason: 'Alasan penolakan', yes: 'Tolak', cls: 'red' }),
  /* inventaris */
  invNew: () => barangForm(), invEdit: d => barangForm(D().inventaris.find(b => b.barang_id === d.id)), invFoto: d => viewFile('inventaris', d.id, 'Foto Barang'),
  invDel: d => confirmBox('Hapus Barang', 'Barang akan dihapus dari inventaris.', () => mut('hapusBarang', [d.id], { apply() { D().inventaris = D().inventaris.filter(b => b.barang_id !== d.id); } }), { yes: 'Hapus', cls: 'red' }),
  pinjamNew: d => pinjamForm(d && d.id), pjSet: d => { const p = D().peminjaman.find(x => x.pinjam_id === d.id); mut('updatePinjam', [d.id, d.s], { apply() { p.status = d.s; } }); },
  /* lapor & info */
  laporNew: laporForm, laporSt: d => laporTindak(d.id), laporFoto: d => viewFile('laporan', d.id, 'Foto Laporan'),
  kontenNew: d => kontenForm(d.t), kontenEdit: d => { const k = D().konten.find(x => x.konten_id === d.id); kontenForm(k.tipe, k); },
  kontenDel: d => confirmBox('Hapus', 'Item ini akan dihapus.', () => mut('hapusKonten', [d.id], { apply() { D().konten = D().konten.filter(k => k.konten_id !== d.id); } }), { yes: 'Hapus', cls: 'red' }),
  /* pengaturan */
  pinForm, userNew: () => userForm(), userEdit: d => userForm(D().users.find(u => u.user_id === d.id)),
  saveKop: () => { const v = readForm($('#kopF')); if (v) act('saveSettings', [v]); },
  saveSys: () => { const v = readForm($('#sysF')); if (v) act('saveSettings', [v]); },
  backup: () => act('runBackup', [])
};
const CHANGE = {
  kasTipe: el => { const k = $('#mBody [name=kategori]'); if (k) k.innerHTML = (el.value === 'Masuk' ? KAT_IN : KAT_OUT).map(x => `<option>${x}</option>`).join(''); },
  upAset: el => { const f = el.files[0]; if (!f) return; const j = el.dataset.j; fileToData(f, { max: j === 'qris' ? 900 : 400, png: j !== 'qris', q: .85 }).then(data => { toast('Mengunggah…', 'sync'); act('uploadAset', [j, data], { done: () => { S.qrisUrl = null; if (j !== 'qris') call('getLogos', S.token).then(l => { if (l.success) { S.logos = l.data; applyBrand(); dirtyAll(); render(S.page); } }); } }); }).catch(e => toast(e.message, 'err')); el.value = ''; }
};
document.addEventListener('click', e => { const el = e.target.closest('[data-act]'); if (!el || el.disabled) return; const f = ACT[el.dataset.act]; if (f) { e.preventDefault(); f(el.dataset, el); } });
document.addEventListener('keydown', e => { if ((e.key === 'Enter' || e.key === ' ') && e.target.matches('.nav a')) { e.preventDefault(); e.target.click(); } if (e.key === 'Escape') { if ($('#modal').classList.contains('on')) closeModal(); else drawer(false); } if (e.key === 'Enter' && e.target.closest('#vLogin') && e.target.tagName === 'INPUT') doLogin(); });
function bindEv(e) { const el = e.target.closest('[data-bind]'); if (!el) return; if (e.type === 'input' && el.tagName === 'SELECT') return; if (e.type === 'change' && el.tagName === 'INPUT') return;
  const k = el.dataset.bind; S.ui[k] = ['tahun', 'bulan', 'kasTahun', 'kasBulan'].includes(k) ? +el.value : el.value; S.ui.limit = {}; const r = el.dataset.r;
  clearTimeout(S.bt); S.bt = setTimeout(() => { if (r.startsWith('page:')) { S.dirty.add(r.slice(5)); render(r.slice(5)); } else if (RENDER[r]) RENDER[r](); }, el.tagName === 'INPUT' ? 180 : 0); }
document.addEventListener('input', bindEv); document.addEventListener('change', e => { bindEv(e); const el = e.target.closest('[data-change]'); if (el && CHANGE[el.dataset.change]) CHANGE[el.dataset.change](el); });

/* ====================== MULAI ====================== */
(function init() {
  setTheme(LS.get('lw_theme') || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));
  S.logos = LS.json('lw_logos') || S.logos;
  if (VERIFY_CODE) return showVerify(VERIFY_CODE);
  call('getBranding').then(r => { if (r.success) { S.brand = r.data; if (!S.d) applyBrand(); } }).catch(() => {});
  const tok = LS.get('lw_token'), c = LS.json('lw_cache');
  if (tok) { S.token = tok; if (c && c.token === tok && c.d) { S.d = c.d; try { enterApp(); } catch (e) { console.error(e); } refresh(true); } else refresh(false); }
  else showOnly('vLogin');
})();
</script>
