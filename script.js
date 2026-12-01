/* =========================================================
   Dompet Rapi — script.js
   Pengelolaan uang pribadi: pemasukan, pengeluaran, target tabungan,
   akun (masuk/daftar), dan ekspor laporan ke Excel / CSV.

   Halaman (dipilih dari menu samping, disimpan di alamat #...):
   #dashboard · #pemasukan · #pengeluaran · #tabungan · #laporan

   Penyimpanan (localStorage browser):
   - dompet-rapi:users          daftar akun { id, name, email, salt, hash, iter, createdAt }
                                kata sandi tidak disimpan, hanya hash PBKDF2-SHA256 + salt
   - dompet-rapi:session        id akun yang sedang masuk (sessionStorage jika "Ingat saya" tidak dicentang)
   - dompet-rapi:data:<idAkun>  catatan milik akun tersebut { tx: [...], goals: [...] }

   Bentuk data:
   - Transaksi: { id, type: 'in'|'out'|'save', amount, category, note, date: 'YYYY-MM-DD',
                  goalId (khusus 'save'), createdAt, sample? }
     Untuk type 'save', amount positif = setor ke target, negatif = tarik dari target.
   - Target:    { id, name, target, initial, deadline: 'YYYY-MM-DD' | '', createdAt, sample? }

   Saldo tersedia = total pemasukan − total pengeluaran − total setoran tabungan.
   ========================================================= */
(() => {
  'use strict';

  /* ================= Konstanta & fungsi bantu ================= */
  const USERS_KEY = 'dompet-rapi:users';
  const SESSION_KEY = 'dompet-rapi:session';
  const DATA_PREFIX = 'dompet-rapi:data:';
  const LEGACY_KEY = 'dompet-rapi:v1';           // data dari versi tanpa akun
  const PBKDF2_ITER = 50000;
  const EXCELJS_URL = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';

  // [id, nama, emoji]
  const CATS = {
    in: [
      ['gaji', 'Gaji', '💼'], ['bonus', 'Bonus & THR', '🎁'], ['usaha', 'Usaha & Freelance', '🧑‍💻'],
      ['investasi', 'Hasil Investasi', '📈'], ['hadiah', 'Hadiah', '🎀'], ['lain-in', 'Lainnya', '➕']
    ],
    out: [
      ['makan', 'Makan & Minum', '🍜'], ['transport', 'Transportasi', '🛵'], ['belanja', 'Belanja', '🛒'],
      ['tagihan', 'Tagihan & Listrik', '💡'], ['pulsa', 'Pulsa & Internet', '📱'], ['tinggal', 'Kos & Tempat Tinggal', '🏠'],
      ['kesehatan', 'Kesehatan', '💊'], ['hiburan', 'Hiburan', '🎬'], ['pendidikan', 'Pendidikan', '📚'],
      ['sedekah', 'Sedekah & Zakat', '🤲'], ['lain-out', 'Lainnya', '📦']
    ]
  };
  const CAT_LABEL = Object.fromEntries([...CATS.in, ...CATS.out].map(([id, label]) => [id, label]));
  const CAT_EMO = Object.fromEntries([...CATS.in, ...CATS.out].map(([id, , emo]) => [id, emo]));
  const MAX_AMOUNT = 999999999999;

  const PAGES = {
    dashboard: { title: 'Dashboard', sub: 'Ringkasan keuanganmu' },
    pemasukan: { title: 'Pemasukan', sub: 'Uang yang masuk ke dompetmu' },
    pengeluaran: { title: 'Pengeluaran', sub: 'Uang yang keluar dari dompetmu' },
    tabungan: { title: 'Target Tabungan', sub: 'Tujuan menabung dan progresnya' },
    laporan: { title: 'Laporan', sub: 'Rekap keuangan dan ekspor ke Excel atau CSV' }
  };

  const $ = (sel, root = document) => root.querySelector(sel);
  const nf = new Intl.NumberFormat('id-ID');
  const rp = n => 'Rp ' + nf.format(Math.round(Math.abs(n)));
  const signedRp = n => (n < 0 ? '−' : '') + rp(n);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const newId = prefix => prefix + '_' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  const parseMoney = v => Math.min(MAX_AMOUNT, Number(String(v || '').replace(/\D/g, '')) || 0);

  // Angka ringkas untuk sumbu grafik: 7,5 jt · 500 rb · 1,2 M
  function short(n) {
    const a = Math.abs(n);
    const f = (v, d) => v.toLocaleString('id-ID', { maximumFractionDigits: d });
    if (a >= 1e9) return f(n / 1e9, 1) + ' M';
    if (a >= 1e6) return f(n / 1e6, 1) + ' jt';
    if (a >= 1e3) return f(n / 1e3, 0) + ' rb';
    return f(n, 0);
  }

  // ---- Tanggal (format 'YYYY-MM-DD' dan bulan 'YYYY-MM') ----
  const pad = n => String(n).padStart(2, '0');
  const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
  const ymOf = s => String(s).slice(0, 7);
  const toDate = s => { const [y, m, d] = String(s).split('-').map(Number); return new Date(y, (m || 1) - 1, d || 1); };
  const addM = (ym, k) => {
    let [y, m] = ym.split('-').map(Number);
    m += k; y += Math.floor((m - 1) / 12); m = ((m - 1) % 12 + 12) % 12 + 1;
    return `${y}-${pad(m)}`;
  };
  const monthDiff = (a, b) => {
    const [ay, am] = a.split('-').map(Number), [by, bm] = b.split('-').map(Number);
    return (by - ay) * 12 + (bm - am);
  };
  const lastDay = ym => { const [y, m] = ym.split('-').map(Number); return `${ym}-${pad(new Date(y, m, 0).getDate())}`; };
  const validDate = s => /^\d{4}-\d{2}-\d{2}$/.test(s) && !isNaN(toDate(s));

  const dfMonth = new Intl.DateTimeFormat('id-ID', { month: 'long', year: 'numeric' });
  const dfMonthShort = new Intl.DateTimeFormat('id-ID', { month: 'short' });
  const dfMonShortYear = new Intl.DateTimeFormat('id-ID', { month: 'short', year: 'numeric' });
  const dfShort = new Intl.DateTimeFormat('id-ID', { weekday: 'short', day: 'numeric', month: 'short' });
  const dfLong = new Intl.DateTimeFormat('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const fMonth = ym => dfMonth.format(toDate(ym + '-01'));            // "November 2026"
  const fMonthShort = ym => dfMonthShort.format(toDate(ym + '-01')).replace('.', ''); // "Nov"
  const fMonShortYear = s => dfMonShortYear.format(toDate(s));        // "Des 2027"
  const fShort = s => dfShort.format(toDate(s));                      // "Sen, 2 Nov"
  const fDateLong = s => dfLong.format(toDate(s));                    // "2 November 2026"

  const ICON = {
    close: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M6 6l12 12M18 6 6 18"/></svg>',
    prev: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><path d="m15 18-6-6 6-6"/></svg>',
    next: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><path d="m9 18 6-6-6-6"/></svg>',
    search: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>',
    eye: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12Z"/><circle cx="12" cy="12" r="3"/></svg>',
    eyeOff: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10.6 5.1A10.4 10.4 0 0 1 12 5c6.4 0 10 7 10 7a17.6 17.6 0 0 1-3.2 4.2M6.6 6.6A17.4 17.4 0 0 0 2 12s3.6 7 10 7a9.6 9.6 0 0 0 5.4-1.6M3 3l18 18M9.9 9.9a3 3 0 0 0 4.2 4.2"/></svg>'
  };

  /* ================= Akses penyimpanan yang aman ================= */
  // localStorage/sessionStorage bisa melempar error (mode privat, diblokir), jadi selalu dibungkus.
  function sGet(kind, key) { try { return window[kind].getItem(key); } catch (e) { return null; } }
  function sSet(kind, key, val) { try { window[kind].setItem(key, val); return true; } catch (e) { return false; } }
  function sDel(kind, key) { try { window[kind].removeItem(key); } catch (e) { /* abaikan */ } }

  /* ================= Hash kata sandi (PBKDF2-HMAC-SHA256) ================= */
  // Memakai Web Crypto bila tersedia (https, localhost, file://). Jika tidak (misalnya http di jaringan lokal),
  // memakai implementasi JavaScript di bawah ini yang menghasilkan hash yang sama persis.
  const SHA_K = new Uint32Array([
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2
  ]);
  function sha256(bytes) {
    const len = bytes.length;
    const total = ((len + 9 + 63) >> 6) << 6;
    const m = new Uint8Array(total);
    m.set(bytes); m[len] = 0x80;
    const dv = new DataView(m.buffer);
    dv.setUint32(total - 8, Math.floor(len / 0x20000000));
    dv.setUint32(total - 4, (len << 3) >>> 0);
    const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    const w = new Uint32Array(64);
    const ror = (x, n) => (x >>> n) | (x << (32 - n));
    for (let off = 0; off < total; off += 64) {
      for (let i = 0; i < 16; i++) w[i] = dv.getUint32(off + i * 4);
      for (let i = 16; i < 64; i++) {
        const a = w[i - 15], b = w[i - 2];
        w[i] = (w[i - 16] + (ror(a, 7) ^ ror(a, 18) ^ (a >>> 3)) + w[i - 7] + (ror(b, 17) ^ ror(b, 19) ^ (b >>> 10))) | 0;
      }
      let [a, b, c, d, e, f, g, h] = H;
      for (let i = 0; i < 64; i++) {
        const t1 = (h + (ror(e, 6) ^ ror(e, 11) ^ ror(e, 25)) + ((e & f) ^ (~e & g)) + SHA_K[i] + w[i]) | 0;
        const t2 = ((ror(a, 2) ^ ror(a, 13) ^ ror(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
      H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
    }
    const out = new Uint8Array(32);
    const ov = new DataView(out.buffer);
    H.forEach((v, i) => ov.setUint32(i * 4, v >>> 0));
    return out;
  }
  function hmacSha256(key, msg) {
    if (key.length > 64) key = sha256(key);
    const inner = new Uint8Array(64 + msg.length);
    const outer = new Uint8Array(64 + 32);
    for (let i = 0; i < 64; i++) { const k = key[i] || 0; inner[i] = k ^ 0x36; outer[i] = k ^ 0x5c; }
    inner.set(msg, 64);
    outer.set(sha256(inner), 64);
    return sha256(outer);
  }
  function pbkdf2Js(pw, salt, iter) {
    const block = new Uint8Array(salt.length + 4);
    block.set(salt); block[salt.length + 3] = 1;
    let u = hmacSha256(pw, block);
    const t = u.slice();
    for (let i = 1; i < iter; i++) {
      u = hmacSha256(pw, u);
      for (let j = 0; j < 32; j++) t[j] ^= u[j];
    }
    return t;
  }
  async function pbkdf2(pwBytes, salt, iter) {
    const subtle = window.crypto && window.crypto.subtle;
    if (subtle) {
      try {
        const key = await subtle.importKey('raw', pwBytes, 'PBKDF2', false, ['deriveBits']);
        const bits = await subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: iter }, key, 256);
        return new Uint8Array(bits);
      } catch (e) { /* lanjut ke versi JavaScript */ }
    }
    await new Promise(r => setTimeout(r, 0)); // beri kesempatan tombol menampilkan "Memeriksa…"
    return pbkdf2Js(pwBytes, salt, iter);
  }
  const toHex = bytes => Array.from(bytes, b => b.toString(16).padStart(2, '0')).join('');
  const fromHex = hex => new Uint8Array((hex.match(/../g) || []).map(h => parseInt(h, 16)));
  async function hashPassword(password, saltHex, iter) {
    const bytes = await pbkdf2(new TextEncoder().encode(password), fromHex(saltHex), iter);
    return toHex(bytes);
  }
  function randomSaltHex() {
    const b = new Uint8Array(16);
    if (window.crypto && window.crypto.getRandomValues) window.crypto.getRandomValues(b);
    else for (let i = 0; i < 16; i++) b[i] = Math.floor(Math.random() * 256);
    return toHex(b);
  }

  /* ================= Akun & sesi ================= */
  const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
  const normEmail = e => String(e || '').trim().toLowerCase();

  function readUsers() {
    try {
      const list = JSON.parse(sGet('localStorage', USERS_KEY) || '[]');
      return Array.isArray(list) ? list : [];
    } catch (e) { return []; }
  }
  const writeUsers = list => sSet('localStorage', USERS_KEY, JSON.stringify(list));

  async function registerUser({ name, email, password }) {
    const users = readUsers();
    if (users.some(u => u.email === email)) throw new Error('Email ini sudah terdaftar. Silakan masuk.');
    const salt = randomSaltHex();
    const hash = await hashPassword(password, salt, PBKDF2_ITER);
    const user = { id: newId('u'), name, email, salt, hash, iter: PBKDF2_ITER, createdAt: Date.now() };

    // Akun pertama mewarisi catatan dari versi lama (sebelum ada fitur akun), jika ada
    let migrated = false;
    const legacy = !users.length && sGet('localStorage', LEGACY_KEY);
    if (legacy && sSet('localStorage', DATA_PREFIX + user.id, legacy)) {
      sDel('localStorage', LEGACY_KEY);
      migrated = true;
    }
    users.push(user);
    if (!writeUsers(users)) throw new Error('Browser memblokir penyimpanan, jadi akun tidak bisa dibuat.');
    return { user, migrated };
  }

  async function verifyLogin(email, password) {
    const u = readUsers().find(x => x.email === email);
    if (!u) return null;
    const h = await hashPassword(password, u.salt, u.iter || PBKDF2_ITER);
    return h === u.hash ? u : null;
  }

  // "Ingat saya" → localStorage (tetap masuk setelah browser ditutup); tidak dicentang → sessionStorage (per tab)
  function saveSession(userId, remember) {
    sDel('localStorage', SESSION_KEY);
    sDel('sessionStorage', SESSION_KEY);
    sSet(remember ? 'localStorage' : 'sessionStorage', SESSION_KEY, userId);
  }
  const readSession = () => sGet('sessionStorage', SESSION_KEY) || sGet('localStorage', SESSION_KEY);
  function clearSession() {
    sDel('localStorage', SESSION_KEY);
    sDel('sessionStorage', SESSION_KEY);
  }

  /* ================= State ================= */
  const S = {
    user: null,             // { id, name, email } akun yang sedang masuk
    tx: [],
    goals: [],
    month: ymOf(today()),   // bulan yang sedang dilihat
    q: '',                  // kata kunci pencarian
    limit: 30,              // jumlah transaksi yang ditampilkan
    storageOk: true
  };
  const exportPrefs = { format: 'xlsx', period: 'month', sep: ',' };
  const pageId = () => { const h = (location.hash || '').slice(1); return PAGES[h] ? h : 'dashboard'; };

  /* ================= Penyimpanan catatan per akun ================= */
  const dataKey = () => DATA_PREFIX + S.user.id;
  function load() {
    S.tx = []; S.goals = [];
    try {
      const raw = localStorage.getItem(dataKey());
      if (raw) {
        const d = JSON.parse(raw);
        S.tx = Array.isArray(d.tx) ? d.tx : [];
        S.goals = Array.isArray(d.goals) ? d.goals : [];
      }
      S.storageOk = true;
    } catch (e) {
      S.storageOk = false;
    }
  }
  function persist() {
    if (!S.user) return;
    S.storageOk = sSet('localStorage', dataKey(), JSON.stringify({ tx: S.tx, goals: S.goals }));
    render();
  }
  function upsert(arr, obj) {
    const i = arr.findIndex(x => x.id === obj.id);
    if (i >= 0) arr[i] = obj; else arr.push(obj);
  }
  const store = {
    putTx(t) { upsert(S.tx, t); persist(); },
    delTx(id) { S.tx = S.tx.filter(x => x.id !== id); persist(); },
    putGoal(g) { upsert(S.goals, g); persist(); },
    delGoal(id) {
      // menghapus target juga menghapus catatan setorannya (uang kembali ke saldo)
      S.tx = S.tx.filter(t => !(t.type === 'save' && t.goalId === id));
      S.goals = S.goals.filter(x => x.id !== id);
      persist();
    }
  };

  /* ================= Perhitungan ================= */
  const isSample = o => !!(o && o.sample);
  const hasSample = () => S.tx.some(isSample) || S.goals.some(isSample);
  const monthTx = (ym = S.month) => S.tx.filter(t => ymOf(t.date) === ym);
  const newestFirst = (a, b) => b.date.localeCompare(a.date) || (b.createdAt || 0) - (a.createdAt || 0);

  function totals(list) {
    let i = 0, o = 0, s = 0;
    for (const t of list) {
      const a = Number(t.amount) || 0;
      if (t.type === 'in') i += a;
      else if (t.type === 'out') o += a;
      else if (t.type === 'save') s += a;
    }
    return { i, o, s };
  }
  const saldoNow = () => { const t = totals(S.tx); return t.i - t.o - t.s; };
  const goalById = id => S.goals.find(g => g.id === id);
  const goalDeposits = g => S.tx.filter(t => t.type === 'save' && t.goalId === g.id);
  const goalSaved = g => (Number(g.initial) || 0) + goalDeposits(g).reduce((a, t) => a + (Number(t.amount) || 0), 0);
  const effect = t => t.type === 'in' ? t.amount : -t.amount;   // pengaruh ke saldo tersedia

  function txTitle(t) {
    if (t.type === 'save') {
      const g = goalById(t.goalId);
      return (t.amount >= 0 ? 'Setor ke ' : 'Tarik dari ') + (g ? g.name : 'target terhapus');
    }
    return CAT_LABEL[t.category] || 'Lainnya';
  }

  function groupByCat(list, type) {
    const m = new Map();
    for (const t of list) if (t.type === type) m.set(t.category, (m.get(t.category) || 0) + t.amount);
    return [...m.entries()]
      .map(([id, amount]) => ({ id, label: CAT_LABEL[id] || 'Lainnya', emo: CAT_EMO[id] || '•', amount }))
      .sort((a, b) => b.amount - a.amount);
  }

  function goalInfo(g) {
    const saved = goalSaved(g);
    const target = Number(g.target) || 0;
    const pct = target > 0 ? Math.min(100, saved / target * 100) : 0;
    const remaining = Math.max(0, target - saved);
    const done = target > 0 && saved >= target;
    let plan, late = false;
    if (done) {
      plan = 'Target sudah tercapai';
    } else if (g.deadline && validDate(g.deadline)) {
      const monthsLeft = monthDiff(ymOf(today()), ymOf(g.deadline)) + 1;
      if (monthsLeft <= 0) {
        plan = 'Tenggat ' + esc(fMonShortYear(g.deadline)) + ' sudah lewat';
        late = true;
      } else {
        const perMonth = Math.ceil(remaining / monthsLeft / 1000) * 1000;
        plan = `Sisihkan <b>${rp(perMonth)}</b>/bulan sampai ${esc(fMonShortYear(g.deadline))}`;
      }
    } else {
      plan = `Kurang <b>${rp(remaining)}</b>`;
    }
    return { saved, target, pct, remaining, done, plan, late };
  }

  /* ================= Layar masuk / aplikasi ================= */
  function startApp(user) {
    S.user = { id: user.id, name: user.name, email: user.email };
    S.month = ymOf(today());
    S.q = ''; S.limit = 30;
    load();
    document.body.dataset.view = 'app';
    $('#auth').hidden = true;
    $('#app').hidden = false;
    render();
  }

  function showAuth(tab) {
    S.user = null; S.tx = []; S.goals = [];
    closeDialog();
    setDrawer(false);
    document.body.dataset.view = 'auth';
    $('#app').hidden = true;
    $('#auth').hidden = false;
    setAuthTab(tab || (readUsers().length ? 'login' : 'register'), false);
  }

  function setAuthTab(tab, focus) {
    const login = tab === 'login';
    $('#tabLogin').setAttribute('aria-selected', String(login));
    $('#tabRegister').setAttribute('aria-selected', String(!login));
    $('#loginForm').hidden = !login;
    $('#registerForm').hidden = login;
    $('#loginErr').hidden = true;
    $('#registerErr').hidden = true;
    if (focus) setTimeout(() => (login ? $('#login-email') : $('#reg-name')).focus(), 30);
  }

  function logout() {
    const email = S.user ? S.user.email : '';
    clearSession();
    showAuth('login');
    $('#login-email').value = email;
    toast('Kamu sudah keluar.');
  }

  function boot() {
    const id = readSession();
    const user = id && readUsers().find(u => u.id === id);
    if (user) startApp(user);
    else { clearSession(); showAuth(); }
  }

  // ---- Form masuk ----
  $('#loginForm').addEventListener('submit', async e => {
    e.preventDefault();
    const err = $('#loginErr');
    const fail = m => { err.textContent = m; err.hidden = false; };
    err.hidden = true;
    const email = normEmail($('#login-email').value);
    const password = $('#login-password').value;
    if (!EMAIL_RE.test(email)) return fail('Masukkan alamat email yang valid.');
    if (!password) return fail('Masukkan kata sandi.');

    const btn = $('#loginSubmit');
    btn.disabled = true; btn.textContent = 'Memeriksa…';
    try {
      const user = await verifyLogin(email, password);
      if (!user) return fail('Email atau kata sandi salah.');
      saveSession(user.id, $('#login-remember').checked);
      $('#login-password').value = '';
      startApp(user);
      toast(`Selamat datang kembali, ${user.name}!`);
    } catch (ex) {
      fail('Gagal masuk. Muat ulang halaman lalu coba lagi.');
    } finally {
      btn.disabled = false; btn.textContent = 'Masuk';
    }
  });

  // ---- Form daftar ----
  $('#registerForm').addEventListener('submit', async e => {
    e.preventDefault();
    const err = $('#registerErr');
    const fail = m => { err.textContent = m; err.hidden = false; };
    err.hidden = true;
    const name = $('#reg-name').value.trim().replace(/\s+/g, ' ').slice(0, 40);
    const email = normEmail($('#reg-email').value);
    const password = $('#reg-password').value;
    const confirm = $('#reg-confirm').value;
    if (name.length < 2) return fail('Isi nama minimal 2 huruf.');
    if (!EMAIL_RE.test(email)) return fail('Masukkan alamat email yang valid.');
    if (password.length < 8) return fail('Kata sandi minimal 8 karakter.');
    if (!/[A-Za-z]/.test(password) || !/\d/.test(password)) return fail('Kata sandi harus berisi huruf dan angka.');
    if (password !== confirm) return fail('Kedua kata sandi tidak sama.');

    const btn = $('#registerSubmit');
    btn.disabled = true; btn.textContent = 'Membuat akun…';
    try {
      const { user, migrated } = await registerUser({ name, email, password });
      saveSession(user.id, true);
      $('#registerForm').reset();
      startApp(user);
      toast(migrated ? 'Akun dibuat. Catatan lamamu sudah dipindahkan ke akun ini.' : `Akun dibuat. Selamat datang, ${name}!`);
    } catch (ex) {
      fail(ex && ex.message ? ex.message : 'Akun gagal dibuat. Coba lagi.');
    } finally {
      btn.disabled = false; btn.textContent = 'Buat akun';
    }
  });

  // ---- Tombol tampilkan/sembunyikan kata sandi ----
  document.querySelectorAll('[data-act="toggle-pw"]').forEach(b => { b.innerHTML = ICON.eye; });
  function togglePw(btn) {
    const input = document.getElementById(btn.dataset.target);
    const show = input.type === 'password';
    input.type = show ? 'text' : 'password';
    btn.innerHTML = show ? ICON.eyeOff : ICON.eye;
    btn.setAttribute('aria-label', show ? 'Sembunyikan kata sandi' : 'Tampilkan kata sandi');
  }

  // ---- Menu samping ----
  function setDrawer(open) {
    $('#drawer').classList.toggle('open', open);
    $('#scrim').classList.toggle('open', open);
    $('.menu-btn').setAttribute('aria-expanded', String(open));
  }

  /* ================= Potongan tampilan ================= */
  const stat = (cls, label, value, hint = '', neg = false) =>
    `<div class="stat ${cls}"><div class="stat-label">${label}</div><div class="stat-value${neg ? ' neg' : ''}">${value}</div>${hint ? `<div class="stat-hint">${hint}</div>` : ''}</div>`;
  const box = (title, inner, right = '') =>
    `<section class="box"><div class="box-head"><h2>${title}</h2>${right}</div>${inner}</section>`;
  const toolbar = (left, actions) => `<div class="toolbar">${left}<div class="toolbar-actions">${actions}</div></div>`;
  const monthNav = () => `<div class="month-nav">
      <button type="button" class="btn icon" data-act="prev" aria-label="Bulan sebelumnya">${ICON.prev}</button>
      <span class="month-label" aria-live="polite">${esc(fMonth(S.month))}</span>
      <button type="button" class="btn icon" data-act="next" aria-label="Bulan berikutnya">${ICON.next}</button>
      ${S.month !== ymOf(today()) ? '<button type="button" class="btn small" data-act="today">Bulan ini</button>' : ''}
    </div>`;

  function rowHtml(t) {
    const sign = t.type === 'in' ? '+' : (t.type === 'out' ? '−' : (t.amount >= 0 ? '−' : '+'));
    const emo = t.type === 'save' ? '🎯' : (CAT_EMO[t.category] || '•');
    const sub = [t.note ? esc(t.note) : '', esc(fShort(t.date))].filter(Boolean).join(' · ');
    return `<button type="button" class="row" data-act="edit-tx" data-id="${esc(t.id)}" aria-label="Ubah ${esc(txTitle(t))}, ${sign}${esc(rp(t.amount))}">
      <span class="row-emo" aria-hidden="true">${emo}</span>
      <span class="row-main">
        <span class="row-title">${esc(txTitle(t))}${isSample(t) ? '<span class="tag">contoh</span>' : ''}</span>
        <span class="row-sub">${sub}</span>
      </span>
      <span class="row-amt ${t.type}">${sign}${rp(t.amount)}</span>
    </button>`;
  }

  function listHtml(list, emptyMsg) {
    if (!list.length) return `<div class="empty"><p>${emptyMsg}</p></div>`;
    const shown = list.slice(0, S.limit);
    let html = `<div class="list">${shown.map(rowHtml).join('')}</div>`;
    if (list.length > shown.length) {
      html += `<div class="more-row"><button type="button" class="btn small" data-act="more">Tampilkan ${Math.min(30, list.length - shown.length)} lagi</button></div>`;
    }
    return html;
  }

  function catListHtml(groups, emptyMsg) {
    if (!groups.length) return `<div class="empty"><p>${emptyMsg}</p></div>`;
    const total = groups.reduce((a, g) => a + g.amount, 0);
    const max = groups[0].amount;
    return `<ul class="cat-list">${groups.map(g => `<li class="cat-row">
        <span class="n">${g.emo} ${esc(g.label)}</span>
        <span class="a">${rp(g.amount)}<span class="p">${total ? Math.round(g.amount / total * 100) : 0}%</span></span>
        <span class="track"><i style="width:${(g.amount / max * 100).toFixed(1)}%"></i></span>
      </li>`).join('')}</ul>`;
  }

  function goalCard(g) {
    const i = goalInfo(g);
    return `<article class="goal ${i.done ? 'done' : ''}">
      <div class="goal-top">
        <h3>${esc(g.name)}${i.done ? '<span class="pill ok">Tercapai</span>' : ''}${i.late ? '<span class="pill late">Lewat tenggat</span>' : ''}${isSample(g) ? '<span class="tag">contoh</span>' : ''}</h3>
        <button type="button" class="btn small" data-act="edit-goal" data-id="${esc(g.id)}" aria-label="Ubah target ${esc(g.name)}">✏️</button>
      </div>
      <div class="goal-amt">${rp(i.saved)} <span>dari ${rp(i.target)}</span></div>
      <div class="meter" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="${Math.round(i.pct)}" aria-label="Progres ${esc(g.name)}"><i style="width:${i.pct}%"></i></div>
      <div class="goal-meta"><span><b>${Math.floor(i.pct)}%</b> terkumpul</span><span>${i.plan}</span></div>
      <div class="goal-actions">
        <button type="button" class="btn small primary" data-act="move" data-dir="in" data-id="${esc(g.id)}">Setor</button>
        <button type="button" class="btn small" data-act="move" data-dir="out" data-id="${esc(g.id)}" ${i.saved <= 0 ? 'disabled' : ''}>Tarik</button>
      </div>
    </article>`;
  }

  function splitCaption(t) {
    const rest = t.i - t.o - t.s;
    if (t.i <= 0 && t.o <= 0) return 'Belum ada catatan di bulan ini.';
    if (t.i <= 0) return 'Belum ada pemasukan tercatat di bulan ini.';
    if (rest < 0) return `Pengeluaran dan tabungan melebihi pemasukan sebesar ${rp(rest)}.`;
    return `Dari setiap Rp 100 pemasukan: Rp ${Math.round(t.o / t.i * 100)} terpakai, Rp ${Math.max(0, Math.round(t.s / t.i * 100))} ditabung.`;
  }

  function noticesHtml() {
    let html = '';
    if (!S.storageOk) html += `<div class="notice warn"><p>⚠️ Browser ini memblokir penyimpanan, jadi perubahan terakhir belum tersimpan.</p></div>`;
    if (hasSample()) {
      html += `<div class="notice"><p><b>Ini data contoh.</b> Hapus data contoh untuk mulai mencatat keuanganmu sendiri.</p>
        <button type="button" class="btn small" data-act="clear-sample">Hapus data contoh</button></div>`;
    }
    return html;
  }

  /* ================= Halaman ================= */
  function pageDashboard() {
    const list = monthTx();
    const t = totals(list);
    const saldo = saldoNow();
    const inGoals = S.goals.reduce((a, g) => a + goalSaved(g), 0);
    const top = groupByCat(list, 'out')[0];
    const appEmpty = !S.tx.length && !S.goals.length;

    let h = toolbar(monthNav(),
      `<button type="button" class="btn" data-act="add" data-type="in">➕ Pemasukan</button>
       <button type="button" class="btn" data-act="add" data-type="out">➖ Pengeluaran</button>`);

    h += box(`Ringkasan ${esc(fMonth(S.month))}`, `<div class="stat-grid">
        ${stat('cash', 'Saldo tersedia', signedRp(saldo), S.goals.length ? `Di luar ${rp(inGoals)} di tabungan` : 'Total semua waktu', saldo < 0)}
        ${stat('in', 'Pemasukan', rp(t.i), `${list.filter(x => x.type === 'in').length} transaksi`)}
        ${stat('out', 'Pengeluaran', rp(t.o), top ? `Terbesar: ${top.emo} ${esc(top.label)}` : '')}
        ${stat('save', 'Ditabung', signedRp(t.s), t.i > 0 && t.s >= 0 ? `${Math.round(t.s / t.i * 100)}% dari pemasukan` : '')}
      </div><p class="split-cap">${esc(splitCaption(t))}</p>`);

    const goals = [...S.goals].sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
    h += box('Target Tabungan',
      goals.length
        ? `<div class="goal-list">${goals.slice(0, 2).map(goalCard).join('')}</div>`
        : `<div class="empty"><div class="big-emo">🎯</div><p>Belum ada target. Buat tujuan menabung seperti dana darurat, laptop baru, atau liburan.</p>
           <button type="button" class="btn primary" data-act="new-goal">➕ Buat target</button></div>`,
      goals.length ? `<a href="#tabungan">Lihat semua (${goals.length}) →</a>` : '');

    const recent = [...list].sort(newestFirst);
    h += box(`Transaksi ${esc(fMonth(S.month))}`,
      recent.length
        ? listHtml(recent, '')
        : `<div class="empty"><div class="big-emo">📒</div><p>Belum ada transaksi di ${esc(fMonth(S.month))}. Catat pemasukan atau pengeluaran pertamamu.</p>
           <div class="empty-actions">
             <button type="button" class="btn primary" data-act="add" data-type="in">➕ Catat pemasukan</button>
             ${appEmpty ? '<button type="button" class="btn" data-act="load-sample">✨ Isi data contoh</button>' : ''}
           </div></div>`,
      recent.length ? `<span class="sub">${recent.length} transaksi</span>` : '');
    return h;
  }

  // Halaman Pemasukan / Pengeluaran
  function typeList(type) {
    let list = monthTx().filter(t => t.type === type);
    if (S.q) {
      const q = S.q.toLowerCase();
      list = list.filter(t => (t.note || '').toLowerCase().includes(q) || txTitle(t).toLowerCase().includes(q));
    }
    return list.sort(newestFirst);
  }
  function typeListHtml(type) {
    const word = type === 'in' ? 'pemasukan' : 'pengeluaran';
    const msg = S.q ? 'Tidak ada transaksi yang cocok dengan pencarian.' : `Belum ada ${word} di ${esc(fMonth(S.month))}.`;
    return listHtml(typeList(type), msg);
  }
  function pageType(type) {
    const isIn = type === 'in';
    const word = isIn ? 'Pemasukan' : 'Pengeluaran';
    const all = monthTx().filter(t => t.type === type);
    const total = all.reduce((a, t) => a + t.amount, 0);
    const groups = groupByCat(all, type);

    let h = toolbar(monthNav(), `<button type="button" class="btn primary" data-act="add" data-type="${type}">➕ Tambah ${word}</button>`);

    let second;
    if (isIn) {
      second = groups[0]
        ? stat('in', 'Sumber terbesar', `${groups[0].emo} ${esc(groups[0].label)}`, rp(groups[0].amount))
        : stat('in', 'Sumber terbesar', '—');
    } else {
      const nowYm = ymOf(today());
      const days = S.month === nowYm ? Number(today().slice(8, 10)) : (S.month < nowYm ? Number(lastDay(S.month).slice(8, 10)) : 0);
      second = stat('out', 'Rata-rata per hari', days ? rp(total / days) : '—', days ? `Dihitung dari ${days} hari` : 'Bulan belum berjalan');
    }
    h += box(`${word} ${esc(fMonth(S.month))}`, `<div class="stat-grid">
        ${stat(type, `Total ${word.toLowerCase()}`, rp(total), `${all.length} transaksi`)}
        ${second}
      </div>`);

    if (!isIn) h += box('Per Kategori', catListHtml(groups, `Belum ada pengeluaran di ${esc(fMonth(S.month))}.`));

    h += box(`Daftar ${word}`, `
      <label class="search">${ICON.search}<input id="q" type="search" placeholder="Cari catatan atau kategori" aria-label="Cari ${word.toLowerCase()}" value="${esc(S.q)}"></label>
      <div id="txList">${typeListHtml(type)}</div>`);
    return h;
  }

  function pageTabungan() {
    const goals = [...S.goals].sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
    const infos = goals.map(goalInfo);
    const saved = infos.reduce((a, i) => a + i.saved, 0);
    const target = infos.reduce((a, i) => a + i.target, 0);
    const done = infos.filter(i => i.done).length;

    let h = toolbar(`<span class="sub" style="color:var(--muted)">Setor memindahkan uang dari saldo ke target.</span>`,
      `<button type="button" class="btn primary" data-act="new-goal">➕ Target Baru</button>`);
    h += box('Ringkasan Tabungan', `<div class="stat-grid">
        ${stat('save', 'Total terkumpul', rp(saved), target ? `dari ${rp(target)}` : '')}
        ${stat('save', 'Jumlah target', `${goals.length} target`, goals.length ? `${done} tercapai, ${goals.length - done} berjalan` : '')}
      </div>`);
    h += box('Daftar Target',
      goals.length
        ? `<div class="goal-list">${goals.map(goalCard).join('')}</div>`
        : `<div class="empty"><div class="big-emo">🎯</div><p>Belum ada target. Buat tujuan menabung seperti dana darurat, laptop baru, atau liburan.</p>
           <button type="button" class="btn primary" data-act="new-goal">➕ Buat target</button></div>`);
    const history = S.tx.filter(t => t.type === 'save').sort(newestFirst);
    h += box('Riwayat Setoran', listHtml(history, 'Belum ada setoran ke target tabungan.'));
    return h;
  }

  function pageLaporan() {
    const list = monthTx();
    const t = totals(list);
    const rest = t.i - t.o - t.s;
    let h = toolbar(monthNav(),
      `<button type="button" class="btn" data-act="export" data-fmt="xlsx">📊 Ekspor Excel</button>
       <button type="button" class="btn" data-act="export" data-fmt="csv">📄 Ekspor CSV</button>`);
    h += box(`Laporan ${esc(fMonth(S.month))}`, `<div class="stat-grid">
        ${stat('in', 'Pemasukan', rp(t.i))}
        ${stat('out', 'Pengeluaran', rp(t.o))}
        ${stat('save', 'Ditabung', signedRp(t.s))}
        ${stat('cash', 'Sisa', signedRp(rest), 'Pemasukan − pengeluaran − tabungan', rest < 0)}
      </div><p class="split-cap">${esc(splitCaption(t))}</p>`);
    h += box('Arus Kas Bulanan', `
      <div class="chart-card"><div class="flow-wrap" id="flowWrap"><div id="flow"></div><div class="tip" id="tip" role="status"></div></div></div>
      <details class="table-view"><summary>Tampilkan sebagai tabel</summary><div class="tbl-wrap" id="flowTable"></div></details>`,
      `<div class="legend"><span><i class="dot in"></i>Pemasukan</span><span><i class="dot out"></i>Pengeluaran</span></div>`);
    h += box('Pengeluaran per Kategori', catListHtml(groupByCat(list, 'out'), `Belum ada pengeluaran di ${esc(fMonth(S.month))}.`));
    return h;
  }

  /* ================= Render ================= */
  let renderedPage = '';
  function render() {
    if (!S.user) return;
    const page = pageId();
    if (page !== renderedPage) { S.q = ''; S.limit = 30; }

    document.querySelectorAll('.nav-item').forEach(a => {
      const on = a.dataset.page === page;
      a.classList.toggle('active', on);
      if (on) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current');
    });
    $('#drawerName').textContent = S.user.name;
    $('#drawerFoot').innerHTML = `Masuk sebagai <b>${esc(S.user.email)}</b><br>Data tersimpan di browser ini.`;

    const info = PAGES[page];
    let html = noticesHtml();
    html += `<div class="page-head"><h1>${info.title}</h1><p>${info.sub}</p></div>`;
    if (page === 'dashboard') html += pageDashboard();
    else if (page === 'pemasukan') html += pageType('in');
    else if (page === 'pengeluaran') html += pageType('out');
    else if (page === 'tabungan') html += pageTabungan();
    else html += pageLaporan();
    $('#content').innerHTML = html;

    if (page === 'laporan') renderFlow();
    renderedPage = page;
  }

  /* ---------- Grafik arus kas (SVG) ---------- */
  let flowRows = [];

  // Hingga 6 bulan terakhir (berakhir di bulan yang dilihat), mulai dari bulan pertama yang punya data
  function flowData() {
    const dataMonths = S.tx.filter(t => t.type === 'in' || t.type === 'out').map(t => ymOf(t.date)).sort();
    const end = S.month;
    let start = addM(end, -5);
    if (!dataMonths.length) start = end;
    else if (dataMonths[0] > start) start = dataMonths[0] > end ? end : dataMonths[0];
    const rows = [];
    for (let m = start; m <= end && rows.length < 12; m = addM(m, 1)) {
      const t = totals(monthTx(m));
      rows.push({ m, i: t.i, o: t.o });
    }
    return rows;
  }
  function niceStep(raw) {
    const p = Math.pow(10, Math.floor(Math.log10(raw)));
    const f = raw / p;
    return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
  }
  // Batang dengan sudut atas membulat, menempel ke garis dasar
  function barPath(x, y, w, h, r) {
    if (h <= 0.5) return '';
    r = Math.min(r, h, w / 2);
    return `M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z`;
  }
  function renderFlow() {
    const wrap = $('#flowWrap');
    if (!wrap) return;
    const data = flowData();
    flowRows = data;
    const W = Math.max(260, Math.round(wrap.clientWidth || 320));
    const H = 220;
    const padL = 48, padR = 6, padT = 12, padB = 30;
    const pw = W - padL - padR;
    const ph = H - padT - padB;
    const max = Math.max(1, ...data.map(d => Math.max(d.i, d.o)));
    const step = niceStep(max / 4);
    const top = Math.ceil(max / step) * step;
    const y = v => padT + ph - (v / top) * ph;
    const band = pw / data.length;
    const bw = Math.max(6, Math.min(26, (band - 16) / 2));

    let s = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" role="img" aria-label="Grafik pemasukan dan pengeluaran per bulan">`;
    for (let v = 0; v <= top + 0.5; v += step) {
      const yy = y(v).toFixed(1);
      s += `<line x1="${padL}" x2="${W - padR}" y1="${yy}" y2="${yy}" stroke="var(--line)" stroke-width="1"/>`;
      s += `<text x="${padL - 8}" y="${yy}" dy="0.32em" text-anchor="end" fill="var(--muted)" font-size="11">${esc(short(v))}</text>`;
    }
    data.forEach((d, k) => {
      const cx = padL + band * k + band / 2;
      const hi = (d.i / top) * ph;
      const ho = (d.o / top) * ph;
      s += `<path d="${barPath(cx - bw - 1, padT + ph - hi, bw, hi, 4)}" fill="var(--in-mark)"/>`;
      s += `<path d="${barPath(cx + 1, padT + ph - ho, bw, ho, 4)}" fill="var(--out-mark)"/>`;
      const sel = d.m === S.month;
      s += `<text x="${cx}" y="${H - 9}" text-anchor="middle" font-size="12" font-weight="${sel ? 800 : 500}" fill="${sel ? 'var(--ink)' : 'var(--muted)'}">${esc(fMonthShort(d.m))}</text>`;
      if (sel) s += `<line x1="${cx - 10}" x2="${cx + 10}" y1="${H - 2}" y2="${H - 2}" stroke="var(--ink)" stroke-width="2.5" stroke-linecap="round"/>`;
      s += `<rect class="hit" data-k="${k}" x="${padL + band * k}" y="${padT}" width="${band}" height="${ph + padB}" fill="transparent"/>`;
    });
    s += `</svg>`;
    $('#flow').innerHTML = s;

    $('#flowTable').innerHTML = `<table>
      <thead><tr><th>Bulan</th><th>Pemasukan</th><th>Pengeluaran</th><th>Selisih</th></tr></thead>
      <tbody>${data.map(d => `<tr><td>${esc(fMonth(d.m))}</td><td>${rp(d.i)}</td><td>${rp(d.o)}</td><td>${signedRp(d.i - d.o)}</td></tr>`).join('')}</tbody>
    </table>`;
  }
  function showTip(k, evt) {
    const d = flowRows[k];
    const tip = $('#tip');
    const wrap = $('#flowWrap');
    if (!d || !tip || !wrap) return;
    const net = d.i - d.o;
    tip.innerHTML = `<b>${esc(fMonth(d.m))}</b>
      <div><span>Pemasukan</span><span>${rp(d.i)}</span></div>
      <div><span>Pengeluaran</span><span>${rp(d.o)}</span></div>
      <div><span>Selisih</span><span>${net < 0 ? '−' : '+'}${rp(net)}</span></div>`;
    const r = wrap.getBoundingClientRect();
    const tw = tip.offsetWidth || 190;
    let x = evt.clientX - r.left + 12;
    if (x + tw > r.width) x = Math.max(0, evt.clientX - r.left - tw - 12);
    tip.style.left = x + 'px';
    tip.style.top = Math.max(0, evt.clientY - r.top - 76) + 'px';
    tip.classList.add('show');
  }
  const hideTip = () => { const tip = $('#tip'); if (tip) tip.classList.remove('show'); };

  /* ================= Dialog / formulir ================= */
  const dlg = $('#dlg');
  function openDialog(html) {
    setDrawer(false);
    dlg.innerHTML = html;
    if (!dlg.open) {
      try { dlg.showModal(); } catch (e) { dlg.setAttribute('open', ''); }
    }
  }
  function closeDialog() {
    if (!dlg.open) return;
    try { dlg.close(); } catch (e) { dlg.removeAttribute('open'); }
  }
  dlg.addEventListener('click', e => { if (e.target === dlg) closeDialog(); }); // klik di luar formulir

  // Input nominal: otomatis diberi titik ribuan (1.250.000)
  function bindMoney(input) {
    input.addEventListener('input', () => {
      const digits = input.value.replace(/\D/g, '').replace(/^0+(?=\d)/, '').slice(0, 12);
      input.value = digits ? nf.format(Number(digits)) : '';
    });
  }
  // Tanggal bawaan: hari ini jika melihat bulan ini; akhir bulan untuk bulan lalu; awal bulan untuk bulan depan
  function defaultDate() {
    const t = today();
    if (ymOf(t) === S.month) return t;
    return S.month < ymOf(t) ? lastDay(S.month) : S.month + '-01';
  }
  // Tombol hapus dua langkah: ketuk sekali untuk siaga, ketuk lagi untuk menghapus
  function armDelete(btn, label, onConfirm) {
    btn.addEventListener('click', () => {
      if (btn.dataset.armed) { onConfirm(); return; }
      btn.dataset.armed = '1';
      btn.classList.add('armed');
      btn.textContent = 'Ketuk lagi untuk hapus';
      setTimeout(() => {
        if (btn.isConnected) { delete btn.dataset.armed; btn.classList.remove('armed'); btn.textContent = label; }
      }, 3500);
    });
  }
  const focusLater = sel => setTimeout(() => { const el = $(sel, dlg); if (el) el.focus(); }, 30);
  const closeBtn = `<button type="button" class="close-btn" data-act="close" aria-label="Tutup">${ICON.close}</button>`;
  const showError = msg => { const err = $('#formErr', dlg); err.textContent = msg; err.hidden = false; };

  /* ---------- Formulir transaksi ---------- */
  function openTx({ type = 'out', tx = null } = {}) {
    if (tx && tx.type === 'save') return openMove(goalById(tx.goalId), tx.amount >= 0 ? 'in' : 'out', tx);
    const t = tx || { type, amount: 0, category: '', date: defaultDate(), note: '' };

    openDialog(`<form class="sheet" id="txForm" novalidate>
      <div class="sheet-head"><h2 id="dlgTitle">${tx ? 'Ubah transaksi' : 'Catat transaksi'}</h2>${closeBtn}</div>
      <div class="seg" role="radiogroup" aria-label="Jenis transaksi">
        <label><input type="radio" name="type" value="in" ${t.type === 'in' ? 'checked' : ''}><span>💰 Pemasukan</span></label>
        <label><input type="radio" name="type" value="out" ${t.type === 'out' ? 'checked' : ''}><span>🧾 Pengeluaran</span></label>
      </div>
      <label class="field"><span>Nominal</span>
        <div class="money"><b>Rp</b><input id="f-amount" inputmode="numeric" autocomplete="off" placeholder="0" value="${t.amount ? nf.format(t.amount) : ''}"></div>
      </label>
      <fieldset class="field"><legend>Kategori</legend><div class="cat-grid" id="catGrid"></div></fieldset>
      <div class="row2">
        <label class="field"><span>Tanggal</span><input class="input" type="date" id="f-date" value="${esc(t.date)}" required></label>
        <label class="field"><span>Catatan</span><input class="input" id="f-note" maxlength="80" placeholder="Opsional" value="${esc(t.note || '')}"></label>
      </div>
      <p class="form-error" id="formErr" hidden></p>
      <div class="sheet-foot">
        ${tx ? '<button type="button" class="btn danger" id="delBtn">Hapus</button>' : ''}
        <div class="right">
          <button type="button" class="btn" data-act="close">Batal</button>
          <button type="submit" class="btn primary">Simpan</button>
        </div>
      </div>
    </form>`);

    const form = $('#txForm', dlg);
    const grid = $('#catGrid', dlg);
    const drawCats = (ty, selected) => {
      grid.innerHTML = CATS[ty].map(([id, label, emo]) =>
        `<label><input type="radio" name="cat" value="${id}" ${id === selected ? 'checked' : ''}><span>${emo} ${esc(label)}</span></label>`
      ).join('');
    };
    drawCats(t.type, t.category);
    form.querySelectorAll('input[name=type]').forEach(r => r.addEventListener('change', () => drawCats(r.value, '')));
    bindMoney($('#f-amount', dlg));
    if (!tx) focusLater('#f-amount');

    if (tx) {
      armDelete($('#delBtn', dlg), 'Hapus', () => {
        closeDialog();
        store.delTx(tx.id);
        toast('Transaksi dihapus.');
      });
    }

    form.addEventListener('submit', e => {
      e.preventDefault();
      const ty = form.querySelector('input[name=type]:checked').value;
      const amount = parseMoney($('#f-amount', dlg).value);
      const cat = (form.querySelector('input[name=cat]:checked') || {}).value;
      const date = $('#f-date', dlg).value;
      const note = $('#f-note', dlg).value.trim().slice(0, 80);
      if (!amount) return showError('Isi nominal lebih dari Rp 0.');
      if (!cat) return showError('Pilih kategori.');
      if (!validDate(date)) return showError('Isi tanggal dengan benar.');

      const rec = {
        id: tx ? tx.id : newId('t'),
        type: ty, amount, category: cat, date, note,
        createdAt: tx ? (tx.createdAt || Date.now()) : Date.now()
      };
      closeDialog();
      S.month = ymOf(date);   // tampilkan bulan transaksi tersebut
      store.putTx(rec);
      toast(`${ty === 'in' ? 'Pemasukan' : 'Pengeluaran'} ${rp(amount)} ${tx ? 'diperbarui' : 'dicatat'}.`);
    });
  }

  /* ---------- Formulir target tabungan ---------- */
  function openGoal(g = null) {
    const deposits = g ? goalDeposits(g) : [];
    const depSum = deposits.reduce((a, t) => a + t.amount, 0);

    openDialog(`<form class="sheet" id="goalForm" novalidate>
      <div class="sheet-head"><h2 id="dlgTitle">${g ? 'Ubah target' : 'Target tabungan baru'}</h2>${closeBtn}</div>
      <label class="field"><span>Nama target</span>
        <input class="input" id="g-name" maxlength="40" placeholder="Misalnya: Dana darurat" value="${esc(g ? g.name : '')}">
      </label>
      <label class="field"><span>Jumlah yang ingin dikumpulkan</span>
        <div class="money"><b>Rp</b><input id="g-target" inputmode="numeric" autocomplete="off" placeholder="0" value="${g && g.target ? nf.format(g.target) : ''}"></div>
      </label>
      <div class="row2">
        <label class="field"><span>Sudah terkumpul (opsional)</span>
          <input class="input" id="g-initial" inputmode="numeric" autocomplete="off" placeholder="0" value="${g && g.initial ? nf.format(g.initial) : ''}">
        </label>
        <label class="field"><span>Tenggat (opsional)</span>
          <input class="input" type="date" id="g-deadline" value="${esc(g && g.deadline ? g.deadline : '')}">
        </label>
      </div>
      <p class="hint">“Sudah terkumpul” untuk uang yang sudah kamu tabung sebelum memakai aplikasi ini. Jumlah ini tidak mengurangi saldo.</p>
      ${g && deposits.length ? `<p class="hint">Menghapus target juga menghapus ${deposits.length} catatan setoran, dan ${rp(depSum)} kembali ke saldo tersedia.</p>` : ''}
      <p class="form-error" id="formErr" hidden></p>
      <div class="sheet-foot">
        ${g ? '<button type="button" class="btn danger" id="delBtn">Hapus target</button>' : ''}
        <div class="right">
          <button type="button" class="btn" data-act="close">Batal</button>
          <button type="submit" class="btn primary">Simpan</button>
        </div>
      </div>
    </form>`);

    bindMoney($('#g-target', dlg));
    bindMoney($('#g-initial', dlg));
    if (!g) focusLater('#g-name');

    if (g) {
      armDelete($('#delBtn', dlg), 'Hapus target', () => {
        closeDialog();
        store.delGoal(g.id);
        toast(`Target “${g.name}” dihapus.`);
      });
    }

    $('#goalForm', dlg).addEventListener('submit', e => {
      e.preventDefault();
      const name = $('#g-name', dlg).value.trim().slice(0, 40);
      const target = parseMoney($('#g-target', dlg).value);
      const initial = parseMoney($('#g-initial', dlg).value);
      const deadline = $('#g-deadline', dlg).value;
      if (!name) return showError('Beri nama targetnya.');
      if (!target) return showError('Isi jumlah target lebih dari Rp 0.');
      if (deadline && !validDate(deadline)) return showError('Isi tenggat dengan benar atau kosongkan.');

      const rec = {
        id: g ? g.id : newId('g'),
        name, target, initial, deadline: deadline || '',
        createdAt: g ? (g.createdAt || Date.now()) : Date.now()
      };
      closeDialog();
      store.putGoal(rec);
      toast(g ? 'Target diperbarui.' : `Target “${name}” dibuat.`);
    });
  }

  /* ---------- Formulir setor / tarik tabungan ---------- */
  function openMove(g, dir = 'in', tx = null) {
    if (!g) { toast('Target untuk setoran ini sudah dihapus.', true); return; }
    const info = goalInfo(g);
    const saldo = saldoNow();
    // Saat mengubah setoran lama, hitung tanpa setoran itu
    const baseSaved = info.saved - (tx ? tx.amount : 0);
    const baseSaldo = saldo + (tx ? tx.amount : 0);

    openDialog(`<form class="sheet" id="moveForm" novalidate>
      <div class="sheet-head"><h2 id="dlgTitle">${tx ? 'Ubah setoran' : '🎯 ' + esc(g.name)}</h2>${closeBtn}</div>
      <p class="sheet-sub">${tx ? esc(g.name) + ' · ' : ''}Terkumpul ${rp(info.saved)} dari ${rp(info.target)} · Saldo tersedia ${signedRp(saldo)}</p>
      <div class="seg" role="radiogroup" aria-label="Arah">
        <label><input type="radio" name="dir" value="in" ${dir === 'in' ? 'checked' : ''}><span>Setor</span></label>
        <label><input type="radio" name="dir" value="out" ${dir === 'out' ? 'checked' : ''}><span>Tarik</span></label>
      </div>
      <label class="field"><span>Nominal</span>
        <div class="money"><b>Rp</b><input id="m-amount" inputmode="numeric" autocomplete="off" placeholder="0" value="${tx ? nf.format(Math.abs(tx.amount)) : ''}"></div>
      </label>
      <div class="quick" id="quick"></div>
      <p class="hint" id="moveHint"></p>
      <div class="row2">
        <label class="field"><span>Tanggal</span><input class="input" type="date" id="m-date" value="${esc(tx ? tx.date : (pageId() === 'tabungan' ? today() : defaultDate()))}"></label>
        <label class="field"><span>Catatan</span><input class="input" id="m-note" maxlength="80" placeholder="Opsional" value="${esc(tx ? tx.note || '' : '')}"></label>
      </div>
      <p class="form-error" id="formErr" hidden></p>
      <div class="sheet-foot">
        ${tx ? '<button type="button" class="btn danger" id="delBtn">Hapus</button>' : ''}
        <div class="right">
          <button type="button" class="btn" data-act="close">Batal</button>
          <button type="submit" class="btn primary" id="moveSubmit">Simpan</button>
        </div>
      </div>
    </form>`);

    const amt = $('#m-amount', dlg);
    bindMoney(amt);
    const curDir = () => dlg.querySelector('input[name=dir]:checked').value;

    const updateHint = () => {
      const d = curDir();
      const v = parseMoney(amt.value);
      const h = $('#moveHint', dlg);
      h.classList.remove('warn');
      if (d === 'in') {
        if (v > baseSaldo) {
          h.textContent = `Nominal melebihi saldo tersedia (${signedRp(baseSaldo)}). Saldo akan jadi minus.`;
          h.classList.add('warn');
        } else {
          h.textContent = v ? `Saldo tersedia jadi ${rp(baseSaldo - v)}.` : 'Uang dipindahkan dari saldo tersedia ke target ini.';
        }
      } else if (v > baseSaved) {
        h.textContent = `Isi tabungan target ini hanya ${rp(baseSaved)}.`;
        h.classList.add('warn');
      } else {
        h.textContent = 'Uang dipindahkan dari target ini kembali ke saldo tersedia.';
      }
    };
    const drawQuick = () => {
      const d = curDir();
      let html = [50000, 100000, 500000].map(v => `<button type="button" class="btn small" data-q="${v}">${short(v).replace(' ', '')}</button>`).join('');
      const left = info.target - baseSaved;
      if (d === 'in' && left > 0) html += `<button type="button" class="btn small" data-q="${left}">Lunasi ${rp(left)}</button>`;
      if (d === 'out' && baseSaved > 0) html += `<button type="button" class="btn small" data-q="${baseSaved}">Semua ${rp(baseSaved)}</button>`;
      $('#quick', dlg).innerHTML = html;
      $('#moveSubmit', dlg).textContent = d === 'in' ? 'Setor' : 'Tarik';
      updateHint();
    };
    dlg.querySelectorAll('input[name=dir]').forEach(r => r.addEventListener('change', drawQuick));
    $('#quick', dlg).addEventListener('click', e => {
      const b = e.target.closest('[data-q]');
      if (!b) return;
      amt.value = nf.format(Number(b.dataset.q));
      updateHint();
    });
    amt.addEventListener('input', updateHint);
    drawQuick();
    if (!tx) focusLater('#m-amount');

    if (tx) {
      armDelete($('#delBtn', dlg), 'Hapus', () => {
        closeDialog();
        store.delTx(tx.id);
        toast('Catatan setoran dihapus.');
      });
    }

    $('#moveForm', dlg).addEventListener('submit', e => {
      e.preventDefault();
      const d = curDir();
      const v = parseMoney(amt.value);
      const date = $('#m-date', dlg).value;
      const note = $('#m-note', dlg).value.trim().slice(0, 80);
      if (!v) return showError('Isi nominal lebih dari Rp 0.');
      if (d === 'out' && v > baseSaved) return showError(`Tidak bisa menarik lebih dari ${rp(baseSaved)}.`);
      if (!validDate(date)) return showError('Isi tanggal dengan benar.');

      const rec = {
        id: tx ? tx.id : newId('s'),
        type: 'save', goalId: g.id,
        amount: d === 'in' ? v : -v,
        category: 'tabungan', date, note,
        createdAt: tx ? (tx.createdAt || Date.now()) : Date.now()
      };
      closeDialog();
      S.month = ymOf(date);
      store.putTx(rec);
      toast(d === 'in' ? `${rp(v)} disetor ke ${g.name}.` : `${rp(v)} ditarik dari ${g.name}.`);
    });
  }

  /* ================= Ekspor laporan ================= */
  function dataBounds() {
    const dates = S.tx.map(t => t.date).filter(validDate).sort();
    return dates.length ? { first: dates[0], last: dates[dates.length - 1] } : null;
  }

  // Menentukan rentang tanggal laporan
  function resolvePeriod(kind, from, to) {
    if (kind === 'month') {
      return { from: S.month + '-01', to: lastDay(S.month), label: fMonth(S.month), slug: S.month };
    }
    if (kind === 'year') {
      const y = S.month.slice(0, 4);
      return { from: `${y}-01-01`, to: `${y}-12-31`, label: 'Tahun ' + y, slug: y };
    }
    if (kind === 'all') {
      const b = dataBounds();
      const t = today();
      const start = b ? b.first : t;
      const end = b && b.last > t ? b.last : t;
      return { from: start, to: end, label: 'Semua data', slug: 'semua' };
    }
    if (!validDate(from) || !validDate(to)) return { error: 'Isi tanggal awal dan akhir.' };
    if (from > to) return { error: 'Tanggal awal harus sebelum tanggal akhir.' };
    return { from, to, label: `${fDateLong(from)} – ${fDateLong(to)}`, slug: `${from}_sd_${to}` };
  }

  // Menyusun isi laporan: transaksi dengan saldo berjalan, total, rekap bulanan, kategori, target
  function buildReport(p) {
    const sorted = S.tx.filter(t => validDate(t.date))
      .sort((a, b) => a.date.localeCompare(b.date) || (a.createdAt || 0) - (b.createdAt || 0));
    const opening = sorted.filter(t => t.date < p.from).reduce((a, t) => a + effect(t), 0);
    const list = sorted.filter(t => t.date >= p.from && t.date <= p.to);

    let running = opening;
    const rows = list.map(t => {
      running += effect(t);
      const g = t.type === 'save' ? goalById(t.goalId) : null;
      return {
        date: t.date,
        jenis: t.type === 'in' ? 'Pemasukan' : t.type === 'out' ? 'Pengeluaran' : (t.amount >= 0 ? 'Setor tabungan' : 'Tarik tabungan'),
        kategori: t.type === 'save' ? (g ? g.name : 'Target terhapus') : (CAT_LABEL[t.category] || 'Lainnya'),
        note: t.note || '',
        masuk: t.type === 'in' ? t.amount : 0,
        keluar: t.type === 'out' ? t.amount : 0,
        tabungan: t.type === 'save' ? t.amount : 0,
        saldo: running
      };
    });

    const months = [];
    for (let m = ymOf(p.from); m <= ymOf(p.to) && months.length < 600; m = addM(m, 1)) {
      const t = totals(list.filter(x => ymOf(x.date) === m));
      months.push({ ym: m, i: t.i, o: t.o, s: t.s });
    }
    const byCat = type => groupByCat(list, type).map(g => ({ label: g.label, amount: g.amount }));
    const goals = [...S.goals].sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0)).map(g => {
      const i = goalInfo(g);
      return { name: g.name, target: i.target, saved: i.saved, deadline: g.deadline || '', status: i.done ? 'Tercapai' : i.late ? 'Lewat tenggat' : 'Berjalan' };
    });
    return { period: p, opening, closing: running, rows, tot: totals(list), months, catOut: byCat('out'), catIn: byCat('in'), goals };
  }

  // ---- CSV ----
  function csvCell(v, sep) {
    if (typeof v === 'number') return String(v);
    let s = String(v == null ? '' : v);
    if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;                 // cegah teks terbaca sebagai rumus
    if (s.includes(sep) || /["\r\n]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
    return s;
  }
  function buildCsv(r, sep) {
    const lines = [['Tanggal', 'Jenis', 'Kategori / Target', 'Catatan', 'Pemasukan', 'Pengeluaran', 'Tabungan', 'Saldo']];
    lines.push([r.period.from, 'Saldo awal', '', '', '', '', '', r.opening]);
    for (const x of r.rows) {
      lines.push([x.date, x.jenis, x.kategori, x.note, x.masuk || '', x.keluar || '', x.tabungan || '', x.saldo]);
    }
    lines.push(['', 'Total', '', '', r.tot.i, r.tot.o, r.tot.s, r.closing]);
    // BOM agar Excel membaca huruf dengan benar (UTF-8)
    return '﻿' + lines.map(l => l.map(v => csvCell(v, sep)).join(sep)).join('\r\n') + '\r\n';
  }

  // ---- Excel (.xlsx) memakai ExcelJS, dimuat hanya saat dibutuhkan ----
  let excelJsPromise = null;
  function loadExcelJS() {
    if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
    if (!excelJsPromise) {
      excelJsPromise = new Promise((resolve, reject) => {
        const s = document.createElement('script');
        s.src = EXCELJS_URL;
        s.async = true;
        s.onload = () => window.ExcelJS ? resolve(window.ExcelJS) : reject(Object.assign(new Error('ExcelJS'), { code: 'load' }));
        s.onerror = () => { excelJsPromise = null; s.remove(); reject(Object.assign(new Error('ExcelJS'), { code: 'load' })); };
        document.head.appendChild(s);
      });
    }
    return excelJsPromise;
  }

  async function buildXlsx(r) {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Dompet Rapi';
    wb.created = new Date();

    const RP = '"Rp"#,##0;-"Rp"#,##0;"Rp"0';
    const PCT = '0%';
    const DATE = 'dd/mm/yyyy';
    const HEAD = 'FF111827';
    const SOFT = 'FFF3F4F6';
    const GREY = 'FF6B7280';
    // Tanggal dibuat dalam UTC agar tidak bergeser satu hari di Excel
    const xd = s => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };
    const styleHead = cells => cells.forEach(c => {
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEAD } };
      c.alignment = { vertical: 'middle' };
    });
    const styleTotal = cells => cells.forEach(c => {
      c.font = { bold: true };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: SOFT } };
      c.border = { top: { style: 'thin', color: { argb: HEAD } } };
    });
    const rowCells = (ws, rowNum, cols) => cols.map(col => ws.getCell(`${col}${rowNum}`));

    const sSum = wb.addWorksheet('Ringkasan');
    const sTx = wb.addWorksheet('Transaksi');
    const sCat = wb.addWorksheet('Per Kategori');
    const sGoal = wb.addWorksheet('Target Tabungan');

    /* --- Lembar Transaksi --- */
    sTx.columns = [
      { header: 'Tanggal', key: 'date', width: 13, style: { numFmt: DATE } },
      { header: 'Jenis', key: 'jenis', width: 17 },
      { header: 'Kategori / Target', key: 'kat', width: 26 },
      { header: 'Catatan', key: 'note', width: 36 },
      { header: 'Pemasukan', key: 'in', width: 17, style: { numFmt: RP } },
      { header: 'Pengeluaran', key: 'out', width: 17, style: { numFmt: RP } },
      { header: 'Tabungan', key: 'save', width: 17, style: { numFmt: RP } },
      { header: 'Saldo', key: 'saldo', width: 18, style: { numFmt: RP } }
    ];
    styleHead(rowCells(sTx, 1, ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']));
    sTx.getRow(1).height = 20;
    const openRow = sTx.addRow({ date: xd(r.period.from), jenis: 'Saldo awal', saldo: r.opening });
    openRow.font = { italic: true, color: { argb: GREY } };
    r.rows.forEach((x, i) => {
      const n = i + 3;
      sTx.addRow({
        date: xd(x.date), jenis: x.jenis, kat: x.kategori, note: x.note,
        in: x.masuk || null, out: x.keluar || null, save: x.tabungan || null,
        saldo: { formula: `H${n - 1}+E${n}-F${n}-G${n}`, result: x.saldo }
      });
    });
    const lastTx = r.rows.length + 2;
    const totTx = lastTx + 1;
    sTx.addRow({
      jenis: 'Total',
      in: { formula: `SUM(E3:E${lastTx})`, result: r.tot.i },
      out: { formula: `SUM(F3:F${lastTx})`, result: r.tot.o },
      save: { formula: `SUM(G3:G${lastTx})`, result: r.tot.s },
      saldo: { formula: `H${lastTx}`, result: r.closing }
    });
    styleTotal(rowCells(sTx, totTx, ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']));
    sTx.views = [{ state: 'frozen', ySplit: 1 }];
    sTx.autoFilter = { from: 'A1', to: `H${lastTx}` };

    /* --- Lembar Ringkasan --- */
    sSum.columns = [{ width: 32 }, { width: 20 }, { width: 18 }, { width: 18 }, { width: 18 }];
    sSum.getCell('A1').value = 'Laporan Keuangan';
    sSum.getCell('A1').font = { bold: true, size: 18 };
    sSum.getCell('A2').value = `Dompet Rapi · ${S.user.name} (${S.user.email})`;
    sSum.getCell('A2').font = { color: { argb: GREY } };
    const info = [
      ['Periode', r.period.label],
      ['Dari tanggal', xd(r.period.from)],
      ['Sampai tanggal', xd(r.period.to)],
      ['Dibuat pada', xd(today())]
    ];
    info.forEach(([k, v], i) => {
      const n = 4 + i;
      sSum.getCell(`A${n}`).value = k;
      sSum.getCell(`A${n}`).font = { color: { argb: GREY } };
      const c = sSum.getCell(`B${n}`);
      c.value = v;
      if (v instanceof Date) { c.numFmt = DATE; c.alignment = { horizontal: 'left' }; }
    });

    sSum.getCell('A9').value = 'Ringkasan';
    sSum.getCell('A9').font = { bold: true, size: 12 };
    const sumRows = [
      ['Saldo awal', r.opening],
      ['Total pemasukan', { formula: `Transaksi!E${totTx}`, result: r.tot.i }],
      ['Total pengeluaran', { formula: `Transaksi!F${totTx}`, result: r.tot.o }],
      ['Setoran tabungan (bersih)', { formula: `Transaksi!G${totTx}`, result: r.tot.s }],
      ['Saldo akhir', { formula: 'B10+B11-B12-B13', result: r.closing }]
    ];
    sumRows.forEach(([k, v], i) => {
      const n = 10 + i;
      sSum.getCell(`A${n}`).value = k;
      sSum.getCell(`B${n}`).value = v;
      sSum.getCell(`B${n}`).numFmt = RP;
    });
    styleTotal(rowCells(sSum, 14, ['A', 'B']));
    sSum.getCell('A15').value = 'Porsi pemasukan yang ditabung';
    sSum.getCell('B15').value = { formula: 'IF(B11>0,B13/B11,0)', result: r.tot.i > 0 ? r.tot.s / r.tot.i : 0 };
    sSum.getCell('B15').numFmt = PCT;

    sSum.getCell('A17').value = 'Rekap per bulan';
    sSum.getCell('A17').font = { bold: true, size: 12 };
    ['Bulan', 'Pemasukan', 'Pengeluaran', 'Ke tabungan', 'Sisa'].forEach((h, i) => { sSum.getCell(18, i + 1).value = h; });
    styleHead(rowCells(sSum, 18, ['A', 'B', 'C', 'D', 'E']));
    r.months.forEach((m, i) => {
      const n = 19 + i;
      sSum.getCell(`A${n}`).value = fMonth(m.ym);
      sSum.getCell(`B${n}`).value = m.i;
      sSum.getCell(`C${n}`).value = m.o;
      sSum.getCell(`D${n}`).value = m.s;
      sSum.getCell(`E${n}`).value = { formula: `B${n}-C${n}-D${n}`, result: m.i - m.o - m.s };
      ['B', 'C', 'D', 'E'].forEach(c => { sSum.getCell(`${c}${n}`).numFmt = RP; });
    });
    const mLast = 18 + r.months.length;
    const mTot = mLast + 1;
    sSum.getCell(`A${mTot}`).value = 'Total';
    [['B', r.tot.i], ['C', r.tot.o], ['D', r.tot.s], ['E', r.tot.i - r.tot.o - r.tot.s]].forEach(([c, res]) => {
      sSum.getCell(`${c}${mTot}`).value = { formula: `SUM(${c}19:${c}${mLast})`, result: res };
      sSum.getCell(`${c}${mTot}`).numFmt = RP;
    });
    styleTotal(rowCells(sSum, mTot, ['A', 'B', 'C', 'D', 'E']));

    /* --- Lembar Per Kategori --- */
    sCat.columns = [{ width: 28 }, { width: 18 }, { width: 12 }];
    let rr = 1;
    const section = (title, items) => {
      sCat.getCell(`A${rr}`).value = title;
      sCat.getCell(`A${rr}`).font = { bold: true, size: 12 };
      rr++;
      ['Kategori', 'Jumlah', 'Porsi'].forEach((h, i) => { sCat.getCell(rr, i + 1).value = h; });
      styleHead(rowCells(sCat, rr, ['A', 'B', 'C']));
      rr++;
      if (!items.length) {
        sCat.getCell(`A${rr}`).value = 'Tidak ada data di periode ini';
        sCat.getCell(`A${rr}`).font = { italic: true, color: { argb: GREY } };
        rr += 2;
        return;
      }
      const start = rr;
      const end = start + items.length - 1;
      const totalRow = end + 1;
      const sum = items.reduce((a, x) => a + x.amount, 0);
      items.forEach(it => {
        sCat.getCell(`A${rr}`).value = it.label;
        sCat.getCell(`B${rr}`).value = it.amount;
        sCat.getCell(`B${rr}`).numFmt = RP;
        sCat.getCell(`C${rr}`).value = { formula: `B${rr}/B${totalRow}`, result: sum ? it.amount / sum : 0 };
        sCat.getCell(`C${rr}`).numFmt = PCT;
        rr++;
      });
      sCat.getCell(`A${rr}`).value = 'Total';
      sCat.getCell(`B${rr}`).value = { formula: `SUM(B${start}:B${end})`, result: sum };
      sCat.getCell(`B${rr}`).numFmt = RP;
      sCat.getCell(`C${rr}`).value = 1;
      sCat.getCell(`C${rr}`).numFmt = PCT;
      styleTotal(rowCells(sCat, rr, ['A', 'B', 'C']));
      rr += 2;
    };
    section('Pengeluaran', r.catOut);
    section('Pemasukan', r.catIn);

    /* --- Lembar Target Tabungan --- */
    sGoal.columns = [
      { header: 'Target', key: 'name', width: 28 },
      { header: 'Nominal target', key: 'target', width: 18, style: { numFmt: RP } },
      { header: 'Terkumpul', key: 'saved', width: 18, style: { numFmt: RP } },
      { header: 'Progres', key: 'pct', width: 11, style: { numFmt: PCT } },
      { header: 'Kekurangan', key: 'left', width: 18, style: { numFmt: RP } },
      { header: 'Tenggat', key: 'deadline', width: 14, style: { numFmt: DATE } },
      { header: 'Status', key: 'status', width: 16 }
    ];
    styleHead(rowCells(sGoal, 1, ['A', 'B', 'C', 'D', 'E', 'F', 'G']));
    r.goals.forEach((g, i) => {
      const n = i + 2;
      sGoal.addRow({
        name: g.name, target: g.target, saved: g.saved,
        pct: { formula: `IF(B${n}>0,MIN(1,C${n}/B${n}),0)`, result: g.target > 0 ? Math.min(1, g.saved / g.target) : 0 },
        left: { formula: `MAX(0,B${n}-C${n})`, result: Math.max(0, g.target - g.saved) },
        deadline: g.deadline && validDate(g.deadline) ? xd(g.deadline) : null,
        status: g.status
      });
    });
    const noteRow = r.goals.length + 3;
    sGoal.getCell(`A${noteRow}`).value = r.goals.length
      ? `Posisi per ${fDateLong(today())}. Terkumpul sudah termasuk tabungan awal target.`
      : 'Belum ada target tabungan.';
    sGoal.getCell(`A${noteRow}`).font = { italic: true, color: { argb: GREY } };
    sGoal.views = [{ state: 'frozen', ySplit: 1 }];

    const buffer = await wb.xlsx.writeBuffer();
    return new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  // Menyimpan file. Saat halaman dibuka di dalam Claude, unduhan lewat fitur "downloads" milik Claude
  // (pengguna diminta konfirmasi). Di browser biasa, memakai tautan unduh standar.
  async function saveFile(blob, filename) {
    const c = window.claude;
    if (c && typeof c.use === 'function') {
      let downloads = null;
      try { downloads = await c.use('downloads'); } catch (e) { downloads = null; }
      if (downloads) {
        await downloads.save({ filename, data: blob });   // gagal/dibatalkan → melempar { code }
        return;
      }
    }
    downloadBlob(blob, filename);
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }

  // ---- Dialog ekspor ----
  function openExport(fmt) {
    if (fmt === 'xlsx' || fmt === 'csv') exportPrefs.format = fmt;
    const b = dataBounds();
    const y = S.month.slice(0, 4);
    const P = exportPrefs;
    const chk = cond => cond ? 'checked' : '';

    openDialog(`<form class="sheet" id="exportForm" novalidate>
      <div class="sheet-head"><h2 id="dlgTitle">Ekspor laporan</h2>${closeBtn}</div>
      <p class="sheet-sub">Unduh catatan keuanganmu untuk diarsipkan atau diolah di spreadsheet.</p>

      <fieldset class="field"><legend>Format</legend>
        <div class="seg" role="radiogroup" aria-label="Format file">
          <label><input type="radio" name="fmt" value="xlsx" ${chk(P.format === 'xlsx')}><span>📊 Excel (.xlsx)</span></label>
          <label><input type="radio" name="fmt" value="csv" ${chk(P.format === 'csv')}><span>📄 CSV</span></label>
        </div>
        <small class="hint" id="fmtHint"></small>
      </fieldset>

      <fieldset class="field"><legend>Periode</legend>
        <div class="opt-list">
          <label class="opt"><input type="radio" name="period" value="month" ${chk(P.period === 'month')}><b>${esc(fMonth(S.month))}</b><small>Bulan yang sedang kamu lihat</small></label>
          <label class="opt"><input type="radio" name="period" value="year" ${chk(P.period === 'year')}><b>Tahun ${y}</b><small>Januari – Desember ${y}</small></label>
          <label class="opt"><input type="radio" name="period" value="all" ${chk(P.period === 'all')}><b>Semua data</b><small>${b ? esc(fDateLong(b.first) + ' – ' + fDateLong(b.last)) : 'Belum ada transaksi'}</small></label>
          <label class="opt"><input type="radio" name="period" value="custom" ${chk(P.period === 'custom')}><b>Pilih tanggal sendiri</b><small>Tentukan tanggal awal dan akhir</small></label>
        </div>
        <div class="range" id="rangeBox" hidden>
          <label class="field"><span>Dari</span><input class="input" type="date" id="x-from" value="${S.month}-01"></label>
          <label class="field"><span>Sampai</span><input class="input" type="date" id="x-to" value="${lastDay(S.month)}"></label>
        </div>
      </fieldset>

      <label class="field" id="sepBox"><span>Pemisah kolom CSV</span>
        <select class="input" id="x-sep">
          <option value="," ${P.sep === ',' ? 'selected' : ''}>Koma ( , )</option>
          <option value=";" ${P.sep === ';' ? 'selected' : ''}>Titik koma ( ; )</option>
        </select>
        <small class="hint">Pilih titik koma jika Excel menampilkan semua data dalam satu kolom.</small>
      </label>

      <div class="export-sum" id="exportSum" aria-live="polite"></div>
      <p class="form-error" id="formErr" hidden></p>
      <div class="sheet-foot">
        <div class="right">
          <button type="button" class="btn" data-act="close">Batal</button>
          <button type="submit" class="btn primary" id="exportBtn">Unduh</button>
        </div>
      </div>
    </form>`);

    const form = $('#exportForm', dlg);
    const val = name => (form.querySelector(`input[name=${name}]:checked`) || {}).value;
    const currentPeriod = () => resolvePeriod(val('period'), $('#x-from', dlg).value, $('#x-to', dlg).value);

    const refresh = () => {
      const f = val('fmt');
      $('#fmtHint', dlg).textContent = f === 'xlsx'
        ? 'Berisi 4 lembar: Ringkasan, Transaksi, Per Kategori, dan Target Tabungan.'
        : 'Satu tabel transaksi dengan saldo berjalan. Bisa dibuka di Excel, Google Sheets, atau aplikasi lain.';
      $('#sepBox', dlg).hidden = f !== 'csv';
      $('#rangeBox', dlg).hidden = val('period') !== 'custom';
      $('#formErr', dlg).hidden = true;
      const p = currentPeriod();
      const sum = $('#exportSum', dlg);
      if (p.error) { sum.textContent = p.error; return; }
      const r = buildReport(p);
      sum.innerHTML = r.rows.length
        ? `<b>${r.rows.length} transaksi</b> · ${esc(p.label)} · Pemasukan ${rp(r.tot.i)} · Pengeluaran ${rp(r.tot.o)}`
        : `Tidak ada transaksi di ${esc(p.label)}.`;
    };
    form.addEventListener('change', refresh);
    form.addEventListener('input', e => { if (e.target.type === 'date') refresh(); });
    refresh();

    form.addEventListener('submit', async e => {
      e.preventDefault();
      const f = val('fmt');
      const kind = val('period');
      const sep = $('#x-sep', dlg).value;
      Object.assign(exportPrefs, { format: f, period: kind, sep });

      const p = currentPeriod();
      if (p.error) return showError(p.error);
      const r = buildReport(p);
      if (!r.rows.length) return showError('Tidak ada transaksi di periode ini. Pilih periode lain.');
      const base = 'laporan-keuangan-' + p.slug;

      const btn = $('#exportBtn', dlg);
      btn.disabled = true;
      btn.textContent = 'Menyiapkan…';
      let stage = 'build';
      try {
        const blob = f === 'csv'
          ? new Blob([buildCsv(r, sep)], { type: 'text/csv;charset=utf-8' })
          : await buildXlsx(r);
        stage = 'save';
        await saveFile(blob, base + '.' + f);
        closeDialog();
        toast(`Laporan ${f === 'csv' ? 'CSV' : 'Excel'} ${p.label} diunduh.`);
      } catch (err) {
        const code = err && err.code;
        if (code === 'declined') showError('Unduhan dibatalkan.');
        else if (code === 'load') showError('Modul Excel gagal dimuat. Periksa koneksi internet, atau pilih format CSV.');
        else if (stage === 'save') showError('File tidak bisa diunduh di tampilan ini. Coba buka halaman di tab browser baru.');
        else showError('Laporan gagal dibuat. Coba lagi, atau pilih format lain.');
        btn.disabled = false;
        btn.textContent = 'Unduh';
      }
    });
  }

  /* ================= Data contoh ================= */
  // Membuat contoh untuk 4 bulan terakhir (relatif terhadap bulan ini)
  function loadSample() {
    const now = today();
    const cur = ymOf(now);
    const todayNum = Number(now.slice(8, 10));
    const M = k => addM(cur, k - 3);                      // k: 0 = 3 bulan lalu … 3 = bulan ini
    const D = (k, day) => `${M(k)}-${pad(k === 3 ? Math.min(day, todayNum) : day)}`;

    const goals = [
      { id: 'demo_g1', name: 'Dana Darurat', target: 21000000, initial: 4500000, deadline: lastDay(addM(cur, 13)), createdAt: 1, sample: true },
      { id: 'demo_g2', name: 'Laptop Baru', target: 14000000, initial: 0, deadline: lastDay(addM(cur, 7)), createdAt: 2, sample: true },
      { id: 'demo_g3', name: 'Liburan ke Labuan Bajo', target: 7500000, initial: 1000000, deadline: lastDay(addM(cur, 5)), createdAt: 3, sample: true }
    ];

    // [bulan, tanggal, jenis, nominal, kategori/target, catatan]
    const rows = [
      [0, 1, 'in', 7500000, 'gaji', 'Gaji bulanan'], [0, 1, 'out', 1500000, 'tinggal', 'Bayar kos'],
      [0, 3, 'out', 250000, 'tagihan', 'Token listrik'], [0, 5, 'save', 1000000, 'demo_g1', ''],
      [0, 5, 'save', 700000, 'demo_g2', ''], [0, 10, 'out', 620000, 'belanja', 'Belanja bulanan'],
      [0, 17, 'out', 150000, 'hiburan', 'Nonton dan jajan'], [0, 20, 'out', 1150000, 'makan', 'Makan siang kantor sebulan'],
      [0, 25, 'out', 400000, 'transport', 'Bensin dan parkir'],

      [1, 1, 'in', 7500000, 'gaji', 'Gaji bulanan'], [1, 1, 'out', 1500000, 'tinggal', 'Bayar kos'],
      [1, 2, 'out', 250000, 'tagihan', 'Token listrik'], [1, 4, 'out', 150000, 'pulsa', 'Paket internet'],
      [1, 5, 'save', 1000000, 'demo_g1', ''], [1, 5, 'save', 800000, 'demo_g2', ''],
      [1, 9, 'out', 680000, 'belanja', 'Belanja bulanan'], [1, 12, 'in', 1200000, 'usaha', 'Desain logo untuk klien'],
      [1, 14, 'save', 500000, 'demo_g3', 'Dari hasil freelance'], [1, 15, 'out', 1240000, 'makan', 'Makan siang kantor sebulan'],
      [1, 22, 'out', 185000, 'kesehatan', 'Obat dan vitamin'], [1, 26, 'out', 420000, 'transport', 'Bensin dan parkir'],

      [2, 1, 'in', 7500000, 'gaji', 'Gaji bulanan'], [2, 1, 'out', 1500000, 'tinggal', 'Bayar kos'],
      [2, 2, 'out', 250000, 'tagihan', 'Token listrik'], [2, 4, 'out', 150000, 'pulsa', 'Paket internet'],
      [2, 5, 'save', 1000000, 'demo_g1', ''], [2, 5, 'save', 800000, 'demo_g2', ''],
      [2, 8, 'out', 710000, 'belanja', 'Belanja bulanan'], [2, 11, 'out', 120000, 'hiburan', 'Nonton bioskop'],
      [2, 16, 'out', 1310000, 'makan', 'Makan siang kantor sebulan'], [2, 18, 'out', 350000, 'pendidikan', 'Kursus online UI/UX'],
      [2, 20, 'in', 900000, 'usaha', 'Edit video pernikahan'], [2, 21, 'save', 500000, 'demo_g3', ''],
      [2, 23, 'out', 200000, 'sedekah', 'Sedekah Jumat'], [2, 28, 'out', 450000, 'transport', 'Bensin dan parkir'],

      [3, 1, 'in', 7500000, 'gaji', 'Gaji bulanan'], [3, 1, 'out', 1500000, 'tinggal', 'Bayar kos'],
      [3, 1, 'out', 250000, 'tagihan', 'Token listrik'], [3, 2, 'save', 1000000, 'demo_g1', ''],
      [3, 2, 'out', 150000, 'pulsa', 'Paket internet'], [3, 2, 'out', 85000, 'makan', 'Makan siang']
    ];

    let n = 0;
    const tx = rows.map(([k, day, type, amount, catOrGoal, note]) => {
      n += 1;
      const base = { id: 'demo_t' + n, type, amount, date: D(k, day), note, createdAt: n, sample: true };
      return type === 'save'
        ? Object.assign(base, { goalId: catOrGoal, category: 'tabungan' })
        : Object.assign(base, { category: catOrGoal });
    });

    S.tx = S.tx.concat(tx);
    S.goals = S.goals.concat(goals);
    S.month = cur;
    persist();
    toast('Data contoh dimuat.');
  }

  let clearArmedAt = 0;
  function clearSample(btn) {
    if (!clearArmedAt || Date.now() - clearArmedAt > 4000) {
      clearArmedAt = Date.now();
      btn.textContent = 'Ketuk lagi untuk menghapus semua contoh';
      return;
    }
    clearArmedAt = 0;
    S.tx = S.tx.filter(t => !isSample(t));
    S.goals = S.goals.filter(g => !isSample(g));
    persist();
    toast('Data contoh dihapus. Selamat mencatat!');
  }

  /* ================= Toast ================= */
  let toastTimer = 0;
  function toast(msg, isErr) {
    const el = $('#toast');
    el.textContent = msg;
    el.classList.toggle('err', !!isErr);
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), isErr ? 5000 : 3000);
  }

  /* ================= Event ================= */
  document.addEventListener('click', e => {
    const b = e.target.closest('[data-act]');
    if (!b || b.disabled) return;
    switch (b.dataset.act) {
      // akun & menu
      case 'auth-tab': setAuthTab(b.dataset.tab, true); break;
      case 'toggle-pw': togglePw(b); break;
      case 'logout': logout(); break;
      case 'drawer': setDrawer(!$('#drawer').classList.contains('open')); break;
      case 'drawer-close': setDrawer(false); break;
      case 'export': openExport(b.dataset.fmt); break;
      // aplikasi
      case 'prev': S.month = addM(S.month, -1); S.limit = 30; render(); break;
      case 'next': S.month = addM(S.month, 1); S.limit = 30; render(); break;
      case 'today': S.month = ymOf(today()); S.limit = 30; render(); break;
      case 'add': openTx({ type: b.dataset.type || 'out' }); break;
      case 'edit-tx': { const t = S.tx.find(x => x.id === b.dataset.id); if (t) openTx({ tx: t }); break; }
      case 'more': S.limit += 30; render(); break;
      case 'new-goal': openGoal(); break;
      case 'edit-goal': { const g = goalById(b.dataset.id); if (g) openGoal(g); break; }
      case 'move': { const g = goalById(b.dataset.id); if (g) openMove(g, b.dataset.dir); break; }
      case 'load-sample': loadSample(); break;
      case 'clear-sample': clearSample(b); break;
      case 'close': closeDialog(); break;
    }
  });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') setDrawer(false); });

  // Pindah halaman dari menu samping
  window.addEventListener('hashchange', () => {
    setDrawer(false);
    if (!S.user) return;
    render();
    window.scrollTo(0, 0);
  });

  // Pencarian di halaman Pemasukan / Pengeluaran (hanya daftar yang diperbarui supaya kursor tidak hilang)
  let qTimer = 0;
  $('#content').addEventListener('input', e => {
    if (e.target.id !== 'q') return;
    clearTimeout(qTimer);
    qTimer = setTimeout(() => {
      S.q = e.target.value.trim();
      S.limit = 30;
      const page = pageId();
      const list = $('#txList');
      if (list && (page === 'pemasukan' || page === 'pengeluaran')) list.innerHTML = typeListHtml(page === 'pemasukan' ? 'in' : 'out');
    }, 120);
  });

  // Grafik: tooltip saat diarahkan, klik untuk pindah bulan
  $('#content').addEventListener('pointermove', e => {
    const h = e.target.closest && e.target.closest('.hit');
    if (h) showTip(+h.dataset.k, e); else hideTip();
  });
  $('#content').addEventListener('pointerleave', hideTip);
  $('#content').addEventListener('click', e => {
    const h = e.target.closest && e.target.closest('.hit');
    if (!h) return;
    const d = flowRows[+h.dataset.k];
    if (d && d.m !== S.month) { S.month = d.m; S.limit = 30; render(); }
  });
  // Gambar ulang grafik saat lebar berubah
  let lastW = 0;
  if ('ResizeObserver' in window) {
    new ResizeObserver(() => {
      const w = $('#content').clientWidth;
      if (S.user && pageId() === 'laporan' && Math.abs(w - lastW) > 2) { lastW = w; renderFlow(); }
    }).observe($('#content'));
  }

  // Sinkron antar-tab: perubahan data atau keluar di tab lain
  window.addEventListener('storage', e => {
    if (!S.user) {
      if (e.key === SESSION_KEY && e.newValue) boot();
      return;
    }
    if (e.key === DATA_PREFIX + S.user.id) { load(); render(); }
    if (e.key === SESSION_KEY && readSession() !== S.user.id) showAuth('login');
  });

  /* ================= Mulai ================= */
  boot();
})();
