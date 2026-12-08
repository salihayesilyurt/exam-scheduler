// Örnek veriyle uçtan uca test / End-to-end test on the sample data:  node tests/test.js
const fs = require('fs'), path = require('path'), assert = require('assert');
const C = require('../src/core.js');
const ex = p => path.join(__dirname, '..', 'examples', p);
(async () => {
  const L = await C.readStudentList(new Uint8Array(fs.readFileSync(ex('ornek_ogrenci_listesi.docx'))));
  const cfg = JSON.parse(fs.readFileSync(ex('ornek_ayarlar.json'), 'utf8'));
  const courses = {};
  for (const s of L.students) for (const c of s.courses) {
    const m = cfg.meta[c] || {};
    courses[c] = courses[c] || { code: c, name: m.name || L.names[c], type: m.type || (c.startsWith('BİL') ? 'room' : 'fixed'), duration: m.duration || 60, instructor: m.instructor || '',
      fixedDate: m.fixedDate || '', fixedTime: m.fixedTime || '', place: m.place || '', prefProctor: '', note: '', count: 0 };
    courses[c].count++;
  }
  const data = { students: L.students, courses, settings: cfg.settings, proctors: cfg.proctors, instructors: cfg.instructors };
  const r = C.solve(data, { budgetMs: 6000 });
  assert(r.ok, r.error);
  // Bağımsız kontrol / independent check
  const iv = {};
  for (const p of r.placements) (iv[p.i] = iv[p.i] || []).push(p);
  L.students.forEach((s, i) => {
    for (const c of s.courses) assert((iv[i] || []).some(p => p.code === c), `${s.no} ${c} eksik`);
    const t = (iv[i] || []).filter(p => p.date && p.start != null);
    for (let a = 0; a < t.length; a++) for (let b = a + 1; b < t.length; b++)
      assert(!(t[a].date === t[b].date && t[a].start < t[b].end && t[b].start < t[a].end), `${s.no}: ${t[a].code}/${t[b].code} çakışıyor`);
  });
  for (const s of r.sessions) {
    assert(s.proctors.length >= 1, 'gözetmensiz oturum');
    for (const n of s.proctors) { const p = cfg.proctors.find(q => q.name === n); assert(!C.parseUnavail(p.unavail).some(b => b.day === C.dow(s.date) && s.start < b.to && b.from < s.end), `${n} müsait değil`); }
  }
  assert(r.sessions.length >= r.lowerBound);
  fs.writeFileSync(path.join(__dirname, 'out.docx'), C.buildDocx(data, r));
  console.log(`OK: ${L.students.length} öğrenci, ${r.sessions.length} oturum (alt sınır ${r.lowerBound}), görevler ${JSON.stringify(r.load)}`);
})().catch(e => { console.error('HATA:', e.message); process.exit(1); });
