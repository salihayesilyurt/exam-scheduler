/* ===== Çekirdek: docx okuma/yazma, çizelgeleme, kontrol (DOM'suz) ===== */
const DAYS = ['Pazar', 'Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi'];
const DAY_KEYS = { paz: 0, pzr: 0, pazar: 0, pzt: 1, pazartesi: 1, sal: 2, salı: 2, sali: 2, çar: 3, car: 3, çarşamba: 3, carsamba: 3, per: 4, perşembe: 4, persembe: 4, cum: 5, cuma: 5, cmt: 6, cumartesi: 6 };
const enc = new TextEncoder(), dec = new TextDecoder();
const trUp = s => s.toLocaleUpperCase('tr');
const pad = n => String(n).padStart(2, '0');
const toMin = t => { const m = /^(\d{1,2})(?:[:.](\d{2}))?$/.exec(String(t || '').trim()); return m ? (+m[1]) * 60 + (+(m[2] || 0)) : null; };
const fmtMin = m => pad(Math.floor(m / 60)) + ':' + pad(m % 60);
const dow = iso => { const [y, m, d] = iso.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)).getUTCDay(); };
const fmtDate = iso => { const [y, m, d] = iso.split('-'); return `${d}.${m}.${y}`; };
const parseTrDate = s => { const m = /(\d{1,2})[./](\d{1,2})[./](\d{4})/.exec(s || ''); return m ? `${m[3]}-${pad(m[2])}-${pad(m[1])}` : null; };
const addDays = (iso, n) => { const [y, m, d] = iso.split('-').map(Number); const t = new Date(Date.UTC(y, m - 1, d + n)); return `${t.getUTCFullYear()}-${pad(t.getUTCMonth() + 1)}-${pad(t.getUTCDate())}`; };

/* ---------- ZIP ---------- */
async function inflateRaw(u8) {
  const ds = new DecompressionStream('deflate-raw');
  return new Uint8Array(await new Response(new Blob([u8]).stream().pipeThrough(ds)).arrayBuffer());
}
async function unzipText(u8, wanted) {
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let e = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 70000); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
  if (e < 0) throw new Error('Dosya bir Word (.docx) dosyası gibi görünmüyor.');
  const n = dv.getUint16(e + 10, true); let off = dv.getUint32(e + 16, true);
  for (let k = 0; k < n; k++) {
    const method = dv.getUint16(off + 10, true), cs = dv.getUint32(off + 20, true);
    const nl = dv.getUint16(off + 28, true), el = dv.getUint16(off + 30, true), cl = dv.getUint16(off + 32, true), lo = dv.getUint32(off + 42, true);
    const name = dec.decode(u8.subarray(off + 46, off + 46 + nl));
    if (name === wanted) {
      const s = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
      const raw = u8.subarray(s, s + cs);
      return dec.decode(method === 0 ? raw : await inflateRaw(raw));
    }
    off += 46 + nl + el + cl;
  }
  throw new Error(wanted + ' bulunamadı; dosya .docx değil mi?');
}
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = u => { let c = 0xFFFFFFFF; for (let i = 0; i < u.length; i++) c = CRC[(c ^ u[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
function zipStore(files) { // {name: string}
  const parts = [], central = []; let off = 0;
  for (const [name, txt] of Object.entries(files)) {
    const nb = enc.encode(name), data = enc.encode(txt), crc = crc32(data);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);
    h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, nb.length, true);
    parts.push(new Uint8Array(h.buffer), nb, data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
    c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, nb.length, true); c.setUint32(42, off, true);
    central.push(new Uint8Array(c.buffer), nb);
    off += 30 + nb.length + data.length;
  }
  const csize = central.reduce((a, b) => a + b.length, 0);
  const e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, Object.keys(files).length, true); e.setUint16(10, Object.keys(files).length, true);
  e.setUint32(12, csize, true); e.setUint32(16, off, true);
  const all = [...parts, ...central, new Uint8Array(e.buffer)], out = new Uint8Array(all.reduce((a, b) => a + b.length, 0));
  let p = 0; for (const a of all) { out.set(a, p); p += a.length; }
  return out;
}

/* ---------- Word tablosu okuma ---------- */
const unesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&amp;/g, '&');
function paraText(px) {
  let s = ''; const re = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>/g; let m;
  while ((m = re.exec(px))) s += m[1] !== undefined ? unesc(m[1]) : (m[2] === 'tab' ? ' ' : '\n');
  return s;
}
function docTables(xml) {
  const out = [];
  for (const t of xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) || []) {
    const rows = [];
    for (const r of t.match(/<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/g) || []) {
      const cells = [], prev = rows[rows.length - 1] || [];
      for (const c of r.match(/<w:tc(?:\s[^>]*)?>[\s\S]*?<\/w:tc>/g) || []) {
        const span = +((/<w:gridSpan w:val="(\d+)"/.exec(c) || [])[1] || 1);
        const cont = /<w:vMerge\s*\/>|<w:vMerge w:val="continue"/.test(c);
        const txt = cont ? (prev[cells.length] || []) : (c.match(/<w:p(?:\s[^>]*[^/])?>[\s\S]*?<\/w:p>/g) || []).flatMap(p => paraText(p).split('\n')).map(x => x.trim()).filter(Boolean);
        for (let k = 0; k < span; k++) cells.push(txt);
      }
      rows.push(cells);
    }
    out.push(rows);
  }
  return out;
}
const norm = s => trUp(s || '').replace(/\s+/g, ' ').trim();
function findCol(header, keys) { return header.findIndex(h => keys.some(k => norm(h.join(' ')).includes(trUp(k)))); }
const CODE_RE = /^\s*([A-Za-zÇĞİÖŞÜçğıöşü]{2,6})\s?-?(\d{3,4}[A-Za-z]?)(?![0-9])\s*[-–:]?\s*(.*)$/;
function parseCourseItem(s) {
  const m = CODE_RE.exec(s); if (!m) return null;
  const code = trUp(m[1]) + trUp(m[2]);
  const name = m[3].replace(/\[[^\]]*\]/g, '').replace(/\s+/g, ' ').trim();
  return { code, name };
}
function splitCourses(lines) {
  return lines.flatMap(l => l.split(/\s*[\/;,]\s*(?=[A-Za-zÇĞİÖŞÜ]{2,6}\s?\d{3})/)).map(parseCourseItem).filter(Boolean);
}
async function readStudentList(u8) {
  const xml = await unzipText(u8, 'word/document.xml');
  for (const rows of docTables(xml)) {
    const hi = rows.findIndex(r => findCol(r, ['ÖĞRENCİ NO', 'NUMARA']) >= 0 && findCol(r, ['DERS']) >= 0);
    if (hi < 0) continue;
    const H = rows[hi], cNo = findCol(H, ['ÖĞRENCİ NO', 'NUMARA']), cAd = findCol(H, ['ADI', 'AD SOYAD', 'İSİM']), cDers = findCol(H, ['SINAVA GİRECEĞİ', 'DERS']), cGer = findCol(H, ['GEREKÇE']);
    const students = new Map(), names = {};
    for (const r of rows.slice(hi + 1)) {
      const no = ((r[cNo] || []).join('').match(/\d{5,}/) || [])[0]; if (!no) continue;
      const items = splitCourses(r[cDers] || []); if (!items.length) continue;
      const st = students.get(no) || { no, name: (r[cAd] || []).join(' '), reason: cGer >= 0 ? (r[cGer] || []).join(' ') : '', courses: [] };
      for (const it of items) { if (!st.courses.includes(it.code)) st.courses.push(it.code); if (it.name && !names[it.code]) names[it.code] = it.name; }
      students.set(no, st);
    }
    if (students.size) return { students: [...students.values()], names };
  }
  throw new Error('Dosyada "Öğrenci No" ve "Sınava Gireceği Dersler" sütunları olan bir tablo bulunamadı.');
}
/* Daha önce hazırlanmış bir sınav programı (kontrol ve ders bilgisi için) */
async function readProgram(u8) {
  const xml = await unzipText(u8, 'word/document.xml'); const rows_out = [];
  for (const rows of docTables(xml)) {
    const hi = rows.findIndex(r => findCol(r, ['TARİH']) >= 0 && findCol(r, ['SAAT']) >= 0);
    if (hi < 0) continue;
    const H = rows[hi], cNo = findCol(H, ['ÖĞRENCİ NO', 'NUMARA']), cAd = findCol(H, ['ADI']), cD = findCol(H, ['SINAV', 'DERS ADI', 'DERSİ', 'DERS']), cT = findCol(H, ['TARİH']), cS = findCol(H, ['SAAT']),
      cI = findCol(H, ['SORUMLU', 'ÖĞRETİM']), cY = findCol(H, ['YER', 'SALON', 'DERSLİK']), cG = findCol(H, ['GÖZETMEN']);
    const D = H.map((_, i) => i); if (cD === cI) continue;
    for (const r of rows.slice(hi + 1)) {
      const it = splitCourses(r[cD] || [])[0]; if (!it) continue;
      const g = i => i >= 0 ? (r[i] || []).join(' ') : '';
      const no = (g(cNo).match(/\d{5,}/) || [])[0] || null;
      const date = parseTrDate(g(cT)), tm = (g(cS).match(/\d{1,2}[:.]\d{2}/) || [])[0];
      rows_out.push({ no, name: g(cAd), code: it.code, cname: it.name, date, start: tm ? toMin(tm.replace('.', ':')) : null, instructor: g(cI), place: g(cY).replace(/\s*\(\d+\s*öğrenci\)\s*$/i, ''), proctor: g(cG) });
      void D;
    }
  }
  if (!rows_out.length) throw new Error('Programda "Tarih" ve "Saat" sütunları olan bir tablo bulunamadı.');
  return rows_out;
}

/* ---------- Gözetmen uygunluğu ---------- */
function parseUnavail(text) { // "Pzt 13-15; Sal 15:00-17:00; 18.12.2026; 21.12.2026 09-12"
  const out = [];
  for (const raw of String(text || '').split(/[;\n]+/)) {
    const s = raw.trim(); if (!s) continue;
    const date = parseTrDate(s);
    const word = (s.toLocaleLowerCase('tr').match(/^[a-zçğıöşü]+/) || [])[0];
    const day = date ? null : (word && word in DAY_KEYS ? DAY_KEYS[word] : null);
    const tm = /(\d{1,2}(?:[:.]\d{2})?)\s*[-–]\s*(\d{1,2}(?:[:.]\d{2})?)\s*$/.exec(s);
    if (date == null && day == null) { out.push({ bad: s }); continue; }
    out.push({ date, day, from: tm ? toMin(tm[1].replace('.', ':')) : 0, to: tm ? toMin(tm[2].replace('.', ':')) : 24 * 60, text: s });
  }
  return out;
}
const proctorFree = (p, date, s, e) => !p.blocks.some(b => !b.bad && (b.date ? b.date === date : b.day === dow(date)) && s < b.to && b.from < e);

/* ---------- Çizelgeleme ---------- */
function buildSlots(st) {
  const hol = new Set(String(st.holidays || '').split(/[\s,;]+/).map(parseTrDate).filter(Boolean));
  const times = String(st.slotTimes || '').split(/[\s,;]+/).map(toMin).filter(x => x != null).sort((a, b) => a - b);
  const slots = []; if (!st.startDate || !st.endDate) return slots;
  for (let d = st.startDate, guard = 0; d <= st.endDate && guard < 400; d = addDays(d, 1), guard++) {
    const w = dow(d); if ((w === 0 || w === 6) && !st.weekends) continue; if (hol.has(d)) continue;
    for (const t of times) slots.push({ date: d, start: t });
  }
  return slots;
}

function solveOnce(data, opt = {}) {
  const { students, courses, settings: st, proctors: P0 } = data;
  const budgetMs = opt.budgetMs || 6000, t0 = Date.now();
  const relax = !!opt.relax;
  const gap = +st.minGap || 0, maxDay = relax ? 99 : (+st.maxPerDay || 99), cap = +st.capacity || 999;
  const busy = {}; for (const r of data.instructors || []) if (r.name && r.name.trim()) busy[r.name.trim()] = parseUnavail(r.busy);
  const instrFree = (c, date, s, e) => { if (relax) return true; const b = busy[(courses[c].instructor || '').trim()]; return !b || proctorFree({ blocks: b }, date, s, e); };
  const avoid = new Set(String(st.avoidDays || '').split(/[\s,;]+/).map(parseTrDate).filter(Boolean));
  const proctors = P0.filter(p => p.name.trim()).map(p => ({ name: p.name.trim(), blocks: parseUnavail(p.unavail) }));
  const warnings = [];
  for (const p of proctors) for (const b of p.blocks) if (b.bad) warnings.push(`${p.name}: "${b.bad}" anlaşılamadı (örnek: "Pzt 13-15" veya "18.12.2026 09-12").`);
  const need = n => (+st.twoProctorsAbove > 0 && n > +st.twoProctorsAbove) ? 2 : 1;
  const C = code => courses[code];
  const dur = code => +(C(code).duration) || 60;
  const studentsOf = {}; students.forEach((s, i) => s.courses.forEach(c => (studentsOf[c] = studentsOf[c] || []).push(i)));
  const codes = Object.keys(studentsOf);
  const roomC = codes.filter(c => C(c).type === 'room'), onlineC = codes.filter(c => C(c).type === 'online'), fixedC = codes.filter(c => C(c).type === 'fixed');
  let slots = buildSlots(st);
  if (!slots.length) return { ok: false, error: 'Tarih aralığında hiç oturum yok: başlangıç/bitiş tarihlerini ve oturum saatlerini kontrol edin.', warnings };

  // öğrenci başına sabit (dış birim) sınav aralıkları
  const baseIv = students.map(() => []);
  for (const c of fixedC) {
    const x = C(c); if (!x.fixedDate) { warnings.push(`${c}: dış birim sınavı için tarih girilmedi; çakışma kontrolüne katılmadı.`); continue; }
    const s = toMin(x.fixedTime); if (s == null) continue; // saati belli değil: çakışma kontrolü dışı
    for (const i of studentsOf[c]) baseIv[i].push({ date: x.fixedDate, s, e: s + dur(c), code: c });
  }
  // sabitlenmiş (tarih/saat verilmiş) bölüm dersleri
  const slotKey = (d, t) => d + ' ' + t;
  const slotIdx = new Map(slots.map((s, i) => [slotKey(s.date, s.start), i]));
  const ensureSlot = (d, t) => { const k = slotKey(d, t); if (!slotIdx.has(k)) { slots.push({ date: d, start: t }); slotIdx.set(k, slots.length - 1); } return slotIdx.get(k); };
  const pinned = {};
  for (const c of [...roomC, ...onlineC]) { const x = C(c); const t = toMin(x.fixedTime); if (x.fixedDate && t != null) pinned[c] = ensureSlot(x.fixedDate, t); }
  const order = slots.map((s, i) => i).sort((a, b) => (avoid.has(slots[a].date) - avoid.has(slots[b].date)) || slots[a].date < slots[b].date ? -1 : slots[a].date > slots[b].date ? 1 : slots[a].start - slots[b].start);
  const rank = new Array(slots.length); order.forEach((s, r) => rank[s] = r);

  const conflict = (a, b) => { const A = studentsOf[a], B = new Set(studentsOf[b]); return A.some(i => B.has(i)); };
  const conf = {}; for (const a of roomC) { conf[a] = new Set(); for (const b of roomC) if (a !== b && conflict(a, b)) conf[a].add(b); }

  // alt sınır: bir öğrencinin girdiği en çok bölüm dersi; kapasite
  const perStudentRoom = students.map(s => s.courses.filter(c => C(c) && C(c).type === 'room').length);
  const totalSeats = roomC.reduce((a, c) => a + studentsOf[c].length, 0);
  let lb = Math.max(0, ...perStudentRoom, Math.ceil(totalSeats / cap));
  for (const c of roomC) if (studentsOf[c].length > cap) warnings.push(`${c}: ${studentsOf[c].length} öğrenci salon kapasitesini (${cap}) aşıyor.`);

  // yerleştirme kontrolü
  const okFor = (iv, i, date, s, e) => {
    let n = 1;
    for (const v of iv[i]) if (v.date === date) { n++; if (s < v.e + gap && v.s < e + gap) return false; }
    return n <= maxDay;
  };
  const freeProctors = (date, s, e) => proctors.filter(p => proctorFree(p, date, s, e)).length;
  const groupDur = g => Math.max(...g.courses.map(dur));
  const groupSize = g => g.courses.reduce((a, c) => a + studentsOf[c].length, 0);
  const canPlace = (g, si, iv, used) => {
    const sl = slots[si], gd = groupDur(g);
    for (const [osi, og] of used) { if (osi === si) return false; const o = slots[osi]; if (o.date === sl.date && sl.start < o.start + groupDur(og) && o.start < sl.start + gd) return false; }
    if (freeProctors(sl.date, sl.start, sl.start + gd) < need(groupSize(g))) return false;
    for (const c of g.courses) { const e = sl.start + dur(c); if (!instrFree(c, sl.date, sl.start, e)) return false; for (const i of studentsOf[c]) if (!okFor(iv, i, sl.date, sl.start, e)) return false; }
    return true;
  };
  const addIv = (iv, g, si) => { const sl = slots[si]; for (const c of g.courses) for (const i of studentsOf[c]) iv[i].push({ date: sl.date, s: sl.start, e: sl.start + dur(c), code: c }); };
  const delIv = (iv, g) => { const set = new Set(g.courses); for (const c of g.courses) for (const i of studentsOf[c]) iv[i] = iv[i].filter(v => !set.has(v.code)); };

  // her ders tek başına bir yere sığıyor mu? (teşhis)
  for (const c of roomC) {
    const g = { courses: [c] }, iv = baseIv.map(a => a.slice());
    if (pinned[c] != null) { if (!canPlace(g, pinned[c], iv, [])) warnings.push(`${c}: sabitlenen tarih/saatte öğrenci veya gözetmen çakışması var.`); continue; }
    if (!order.some(si => canPlace(g, si, iv, []))) return { ok: false, warnings, error: `${c} için tarih aralığında uygun hiçbir oturum yok (öğrencilerin dış birim sınavları, günlük sınır veya gözetmen uygunluğu engelliyor). Tarih aralığını genişletin ya da kuralları gevşetin.` };
  }

  let nodes = 0, best = null;
  const free = roomC.filter(c => pinned[c] == null).sort((a, b) => conf[b].size - conf[a].size || studentsOf[b].length - studentsOf[a].length);
  const pinGroups = () => { const m = new Map(); for (const c of roomC) if (pinned[c] != null) { if (!m.has(pinned[c])) m.set(pinned[c], { courses: [], pin: pinned[c] }); m.get(pinned[c]).courses.push(c); } return [...m.values()]; };

  function assignSlots(groups) { // gruplara oturum ata (en erken uygun), sonra çevrimiçi dersleri yerleştir
    const iv = baseIv.map(a => a.slice()), used = [];
    for (const g of groups.filter(g => g.pin != null)) { addIv(iv, g, g.pin); used.push([g.pin, g]); }
    const rest = groups.filter(g => g.pin == null).sort((a, b) => groupSize(b) - groupSize(a));
    let local = 0, ord = order.filter(si => !avoid.has(slots[si].date));
    const dfs = k => {
      if (++local > 4000 || Date.now() - t0 > budgetMs) return false;
      if (k === rest.length) return true;
      const g = rest[k];
      for (const si of ord) {
        if (!canPlace(g, si, iv, used)) continue;
        addIv(iv, g, si); used.push([si, g]); g.slot = si;
        if (dfs(k + 1)) return true;
        used.pop(); delIv(iv, g); g.slot = undefined;
      }
      return false;
    };
    if (!dfs(0)) { if (!avoid.size) return null; local = 0; ord = order; if (!dfs(0)) return null; }
    for (const g of groups) if (g.pin != null) g.slot = g.pin;
    // çevrimiçi dersler: önce bölüm oturumlarıyla aynı saate, olmazsa en erken saate
    const online = {};
    const roomSlots = [...new Set(groups.map(g => g.slot))].sort((a, b) => rank[a] - rank[b]);
    for (const c of onlineC) {
      const cand = pinned[c] != null ? [pinned[c]] : [...roomSlots, ...order.filter(s => !roomSlots.includes(s))];
      const si = cand.find(si => { const sl = slots[si]; return instrFree(c, sl.date, sl.start, sl.start + dur(c)) && studentsOf[c].every(i => okFor(iv, i, sl.date, sl.start, sl.start + dur(c))); });
      if (si == null) return null;
      online[c] = si; for (const i of studentsOf[c]) iv[i].push({ date: slots[si].date, s: slots[si].start, e: slots[si].start + dur(c), code: c });
    }
    return { groups: groups.map(g => ({ courses: g.courses.slice(), slot: g.slot })), online };
  }

  const improveMs = opt.improveMs ?? 2500; let foundAt = 0, bestCost = Infinity;
  const cost = r => { let v = 0; const days = new Set();
    for (const g of r.groups) { const sl = slots[g.slot]; days.add(sl.date); if (avoid.has(sl.date)) v += 1000; v += rank[g.slot] / 100;
      const prefs = new Set(g.courses.map(c => (courses[c].prefProctor || '').trim()).filter(Boolean)); v += 20 * Math.max(0, prefs.size - 1);
      const pf = [...prefs][0]; if (prefs.size === 1 && !proctors.some(p => p.name === pf && proctorFree(p, sl.date, sl.start, sl.start + groupDur(g)))) v += 20; }
    for (const si of Object.values(r.online)) if (avoid.has(slots[si].date)) v += 1000;
    return v + days.size * 5; };
  let K = Math.max(lb, pinGroups().length, roomC.length ? 1 : 0), found = null;
  const tries = [];
  for (; K <= Math.max(roomC.length, 1) && !found; K++) {
    const groups = pinGroups(); const kStart = Date.now(); const perK = Math.max(800, (budgetMs - (Date.now() - t0)) / 3);
    const color = i => {
      if (found ? Date.now() - foundAt > improveMs : (Date.now() - kStart > perK || Date.now() - t0 > budgetMs)) return;
      nodes++;
      if (i === free.length) { const r = assignSlots(groups); if (r) { const c = cost(r); if (!found || c < bestCost) { found = r; bestCost = c; if (!foundAt) foundAt = Date.now(); } } return; }
      const c = free[i], n = studentsOf[c].length;
      for (const g of groups) {
        if (groupSize(g) + n > cap || g.courses.some(x => conf[c].has(x))) continue;
        if (g.pin != null) { const sl = slots[g.pin]; if (!instrFree(c, sl.date, sl.start, sl.start + dur(c)) || !studentsOf[c].every(s => okFor(baseIv, s, sl.date, sl.start, sl.start + dur(c)))) continue; }
        g.courses.push(c); color(i + 1); g.courses.pop();
      }
      if (groups.length < K) { groups.push({ courses: [c] }); color(i + 1); groups.pop(); }
    };
    color(0); tries.push(K);
    if (Date.now() - t0 > budgetMs) break;
  }
  if (!found) return { ok: false, warnings, error: 'Süre içinde uygun program bulunamadı. Tarih aralığını genişletmeyi, günlük sınav sınırını artırmayı veya salon kapasitesini yükseltmeyi deneyin.' };

  // gözetmen ataması: dengeli yük
  const sessions = found.groups.map(g => { const sl = slots[g.slot]; const gd = Math.max(...g.courses.map(dur)); const n = g.courses.reduce((a, c) => a + studentsOf[c].length, 0);
    return { date: sl.date, start: sl.start, end: sl.start + gd, courses: g.courses.sort(), size: n, need: need(n), avail: proctors.filter(p => proctorFree(p, sl.date, sl.start, sl.start + gd)).map(p => p.name), proctors: [] }; })
    .sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : a.start - b.start);
  const load = Object.fromEntries(proctors.map(p => [p.name, 0]));
  const prefCount = (s, name) => s.courses.filter(c => (courses[c].prefProctor || '').trim() === name).length;
  [...sessions].sort((a, b) => a.avail.length - b.avail.length).forEach(s => {
    for (let k = 0; k < s.need; k++) { const p = s.avail.filter(x => !s.proctors.includes(x)).sort((a, b) => (load[a] - 1.5 * prefCount(s, a)) - (load[b] - 1.5 * prefCount(s, b)) || load[a] - load[b] || proctors.findIndex(q => q.name === a) - proctors.findIndex(q => q.name === b))[0]; if (p) { s.proctors.push(p); load[p]++; } }
  });
  for (let it = 0, improved = true; improved && it < 200; it++) {
    improved = false;
    for (const s of sessions) for (const a of s.proctors.slice()) for (const b of s.avail) {
      if (s.proctors.includes(b) || load[a] - load[b] < 2 || prefCount(s, a) > prefCount(s, b)) continue;
      s.proctors[s.proctors.indexOf(a)] = b; load[a]--; load[b]++; improved = true; break;
    }
  }
  const placements = []; // {i, code, date, start, end, kind}
  for (const s of sessions) for (const c of s.courses) for (const i of studentsOf[c]) placements.push({ i, code: c, date: s.date, start: s.start, end: s.start + dur(c), kind: 'room', session: s });
  for (const [c, si] of Object.entries(found.online)) for (const i of studentsOf[c]) placements.push({ i, code: c, date: slots[si].date, start: slots[si].start, end: slots[si].start + dur(c), kind: 'online' });
  for (const c of fixedC) { const x = C(c); const s = toMin(x.fixedTime); for (const i of studentsOf[c]) placements.push({ i, code: c, date: x.fixedDate || null, start: s, end: s == null ? null : s + dur(c), kind: 'fixed' }); }
  const usedAvoid = [...new Set([...found.groups.map(g => slots[g.slot].date), ...Object.values(found.online).map(si => slots[si].date)].filter(d => avoid.has(d)))];
  if (usedAvoid.length) warnings.push(`"Mümkünse kullanma" günlerinden ${usedAvoid.map(fmtDate).join(', ')} kullanılmak zorunda kalındı (diğer günlere öğrenci kuralları nedeniyle sığmadı).`);
  const prefMiss = [];
  for (const s of sessions) for (const c of s.courses) { const pp = (courses[c].prefProctor || '').trim(); if (pp && !s.proctors.includes(pp)) prefMiss.push(`${c}: tercih ${pp}, atanan ${s.proctors.join(', ')}`); }
  return { ok: true, sessions, placements, load, prefMiss, lowerBound: lb, optimal: sessions.length <= lb, warnings, ms: Date.now() - t0, nodes };
}

function solve(data, opt = {}) {
  const r = solveOnce(data, opt); if (r.ok || opt.noRelax) return r;
  const r2 = solveOnce(data, { ...opt, relax: true });
  if (r2.ok) { r2.relaxed = true; r2.warnings.unshift('Kurallara tam uyan program bulunamadı; "günde en fazla sınav" ve "hocanın dolu saatleri" kuralları gevşetilerek oluşturuldu.'); return r2; }
  return r;
}
/* ---------- Kontrol: liste ile program karşılaştırması ---------- */
function verify(students, placements, courses, st) {
  const gap = +st.minGap || 0, maxDay = +st.maxPerDay || 99; const issues = [];
  const byStu = students.map(() => []); for (const p of placements) if (p.i != null) byStu[p.i].push(p);
  students.forEach((s, i) => {
    const got = byStu[i];
    for (const c of s.courses) if (!got.some(p => p.code === c)) issues.push({ t: 'eksik', msg: `${s.name} (${s.no}): ${c} programda yok.` });
    const timed = got.filter(p => p.date && p.start != null).sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : a.start - b.start);
    for (let a = 0; a < timed.length; a++) for (let b = a + 1; b < timed.length; b++) {
      const x = timed[a], y = timed[b]; if (x.date !== y.date) continue;
      if (x.start < y.end && y.start < x.end) issues.push({ t: 'çakışma', msg: `${s.name} (${s.no}): ${x.code} ve ${y.code} aynı anda (${fmtDate(x.date)} ${fmtMin(x.start)} / ${fmtMin(y.start)}).` });
      else if (gap && x.start < y.end + gap && y.start < x.end + gap) issues.push({ t: 'uyarı', msg: `${s.name} (${s.no}): ${x.code} ile ${y.code} arasında ${gap} dk'dan az ara var (${fmtDate(x.date)}).` });
    }
    const perDay = {}; for (const p of timed) perDay[p.date] = (perDay[p.date] || 0) + 1;
    for (const [d, n] of Object.entries(perDay)) if (n > maxDay) issues.push({ t: 'uyarı', msg: `${s.name} (${s.no}): ${fmtDate(d)} günü ${n} sınav (sınır ${maxDay}).` });
  });
  return issues;
}

/* ---------- Word çıktısı ---------- */
const x = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const run = (t, o = {}) => `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>${o.b ? '<w:b/>' : ''}<w:sz w:val="${o.sz || 18}"/><w:szCs w:val="${o.sz || 18}"/></w:rPr>${String(t ?? '').split('\n').map(l => `<w:t xml:space="preserve">${x(l)}</w:t>`).join('<w:br/>')}</w:r>`;
const para = (t, o = {}) => `<w:p><w:pPr><w:spacing w:before="0" w:after="${o.after ?? 40}"/>${o.center ? '<w:jc w:val="center"/>' : ''}</w:pPr>${run(t, o)}</w:p>`;
function table(widths, head, rows, shadeFn) {
  const cell = (t, w, o = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vAlign w:val="center"/>${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}</w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${o.center ? '<w:jc w:val="center"/>' : ''}</w:pPr>${run(t, o)}</w:p></w:tc>`;
  const b = '<w:top w:val="single" w:sz="4" w:color="808080"/><w:left w:val="single" w:sz="4" w:color="808080"/><w:bottom w:val="single" w:sz="4" w:color="808080"/><w:right w:val="single" w:sz="4" w:color="808080"/><w:insideH w:val="single" w:sz="4" w:color="808080"/><w:insideV w:val="single" w:sz="4" w:color="808080"/>';
  return `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, c) => a + c, 0)}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${b}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${widths.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    + `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${head.map((h, i) => cell(h, widths[i], { b: true, center: true, fill: 'D9E2F3' })).join('')}</w:tr>`
    + rows.map((r, k) => `<w:tr><w:trPr><w:cantSplit/></w:trPr>${r.map((t, i) => cell(t, widths[i], { center: i !== 1 && i !== 2, fill: shadeFn && shadeFn(k) })).join('')}</w:tr>`).join('') + '</w:tbl>';
}
function programRows(data, res) {
  const { students, courses, settings: st } = data;
  const cnt = {}; for (const p of res.placements) { const k = p.kind === 'room' ? 'S' + p.date + p.start : p.code; cnt[k] = (cnt[k] || 0) + 1; }
  const rows = res.placements.map(p => {
    const c = courses[p.code], s = students[p.i];
    const place = p.kind === 'room' ? `${st.room} (${cnt['S' + p.date + p.start]} öğrenci)` : p.kind === 'online' ? `${c.place || 'Çevrimiçi (uzaktan)'} (${cnt[p.code]} öğrenci)` : (c.place || '');
    return { sort: [p.date || '9999', p.start ?? 9999, p.code, p.i], no: s.no, name: s.name, course: `${p.code} ${c.name || ''}`.trim(), date: p.date ? `${fmtDate(p.date)}\n${DAYS[dow(p.date)]}` : 'Daha sonra duyurulacaktır', time: p.start != null ? fmtMin(p.start) : (p.date ? 'Saati daha sonra duyurulacaktır' : ''), instr: c.instructor || '', place, proc: p.kind === 'room' ? p.session.proctors.join(', ') : p.kind === 'online' ? '—' : '', group: p.kind === 'room' ? 'S' + p.date + p.start : p.code };
  });
  rows.sort((a, b) => { for (let k = 0; k < 4; k++) if (a.sort[k] !== b.sort[k]) return a.sort[k] < b.sort[k] ? -1 : 1; return 0; });
  return rows;
}
function autoNotes(data) {
  const { courses, settings: st } = data, used = Object.values(courses).filter(c => c.count > 0);
  const n = [`* Bölüm derslerinin sınavları ${st.room} dersliğinde yapılacaktır.`];
  const on = used.filter(c => c.type === 'online'); if (on.length) n.push(`* ${on.map(c => `${c.code} ${c.name}`).join(', ')} sınav${on.length > 1 ? 'lar' : ''}ı çevrimiçi (uzaktan) olarak yapılacaktır.`);
  const fx = used.filter(c => c.type === 'fixed' && c.fixedDate && c.fixedTime); if (fx.length) n.push(`* ${fx.map(c => c.code).join(', ')} sınavlarının tarih, saat ve yerleri ilgili birimler tarafından belirlenmiştir.`);
  for (const c of used) if (c.note && c.note.trim()) n.push(`* ${c.code} ${c.name}: ${c.note.trim()}`);
  return n;
}
function buildDocx(data, res) {
  const { settings: st } = data;
  const rows = programRows(data, res);
  let gi = -1, last = null; const shade = rows.map(r => { if (r.group !== last) { gi++; last = r.group; } return gi % 2 ? 'F2F2F2' : null; });
  const notes = String(st.notes || '').split('\n').filter(l => l.trim());
  const body = [para(st.title, { b: true, sz: 24, center: true, after: 120 }), ...notes.map(n => para(n)), para('', { after: 60 }),
    table([1250, 2250, 3100, 1450, 950, 2500, 2200, 1698], ['Öğrenci No', 'Adı Soyadı', 'Hangi Sınava Gireceği', 'Tarih', 'Saat', 'Dersi Sorumlusu', 'Sınav Yeri', 'Gözetmen'],
      rows.map(r => [r.no, r.name, r.course, r.date, r.time, r.instr, r.place, r.proc]), k => shade[k]),
    `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`, para('Oturum ve Gözetmen Özeti', { b: true, sz: 22, after: 80 }),
    table([1600, 900, 6400, 1100, 2400, 2998], ['Tarih', 'Saat', 'Dersler', 'Öğrenci', 'Yer', 'Gözetmen'],
      res.sessions.map(s => [`${fmtDate(s.date)}\n${DAYS[dow(s.date)]}`, fmtMin(s.start), s.courses.map(c => `${c} ${data.courses[c].name || ''} (${data.courses[c].duration || 60} dk)`).join('\n'), String(s.size), st.room, s.proctors.join(', ')])),
    para('', { after: 60 }), para('Gözetmen görev sayıları: ' + Object.entries(res.load).map(([n, k]) => `${n}: ${k}`).join(' · '))];
  const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body.join('')}<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  return zipStore({
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    'word/_rels/document.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
    'word/document.xml': doc
  });
}
/* ---------- Ayar dosyası (Python sürümünün ayarlar.json biçimi de okunur) ---------- */
function fromPyConfig(a) {
  const span = v => v.map(([g, b, c]) => `${g} ${b}-${c}`).join('; ');
  const days = (a.sinav_gunleri || []).slice().sort();
  const settings = { title: a.baslik, startDate: days[0], endDate: days[days.length - 1], slotTimes: (a.oturum_saatleri || []).join(', '), room: a.derslik, capacity: a.derslik_kapasitesi, maxPerDay: a.ogrenci_gunluk_en_fazla_sinav,
    avoidDays: (a.mumkunse_kullanma_gunleri || []).map(fmtDate).join(', '), notes: (a.dipnotlar || []).join('\n') };
  if (days.length) { const hol = []; for (let d = days[0]; d <= days[days.length - 1]; d = addDays(d, 1)) { const w = dow(d); if (w !== 0 && w !== 6 && !days.includes(d)) hol.push(fmtDate(d)); } settings.holidays = hol.join(', '); }
  const proctors = Object.entries(a.gozetmenler || {}).map(([name, v]) => ({ name, unavail: span(v.musait_degil || []) }));
  const instructors = Object.entries(a.hoca_ders_saatleri || {}).map(([name, v]) => ({ name, busy: span(v) }));
  const meta = {}, M = c => (meta[c] = meta[c] || {});
  for (const [c, d] of Object.entries(a.sinav_sureleri_dk || {})) M(c).duration = d;
  for (const [c, n] of Object.entries(a.ders_sorumlulari || {})) M(c).instructor = n;
  for (const [c, n] of Object.entries(a.ders_adlari || {})) M(c).name = n;
  for (const [c, g] of Object.entries(a.gozetmen_tercihleri || {})) M(c).prefProctor = g;
  for (const [c, v] of Object.entries(a.sabit_sinavlar || {})) Object.assign(M(c), { type: 'fixed', fixedDate: v.tarih, fixedTime: v.saat, duration: v.sure_dk || M(c).duration, place: v.yer || '', instructor: v.sorumlu || M(c).instructor });
  for (const [c, v] of Object.entries(a.saati_belirsiz_sinavlar || {})) Object.assign(M(c), { type: 'fixed', fixedDate: v.tarih, fixedTime: '', place: v.yer || '' });
  for (const [c, v] of Object.entries(a.gozetmen_gerektirmeyen_dersler || {})) Object.assign(M(c), { type: 'online', place: v.yer || '' });
  return { settings, proctors, instructors, meta, defaultDuration: a.varsayilan_sure_dk };
}
if (typeof module !== 'undefined') module.exports = { readStudentList, readProgram, solve, verify, buildDocx, autoNotes, programRows, parseUnavail, buildSlots, fromPyConfig, fmtDate, fmtMin, toMin, DAYS, dow };
