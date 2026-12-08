// Kullanım / Usage:
//   node build.js                         -> index.html (boş/örnek varsayılanlar)
//   node build.js ayarlar.json out.html   -> kendi ayarlarınız gömülü özel kopya (repoya koymayın)
const fs = require('fs'), path = require('path');
const C = require('./src/core.js');
const [, , cfgPath, outPath = 'index.html'] = process.argv;
let DEF = {
  settings: { title: 'SINAV PROGRAMI', startDate: '', endDate: '', slotTimes: '10:00, 14:00', holidays: '', avoidDays: '', room: 'Salon-1', capacity: 40,
    maxPerDay: 2, minGap: 0, twoProctorsAbove: 0, defaultDuration: 60, deptPrefixes: 'BİL', weekends: false, notes: '' },
  proctors: [{ name: 'Gözetmen A', unavail: 'Pzt 13-15' }, { name: 'Gözetmen B', unavail: '' }, { name: 'Gözetmen C', unavail: '' }],
  instructors: [], meta: {}
};
let key = 'exam-scheduler-v1';
if (cfgPath) {
  const j = JSON.parse(fs.readFileSync(cfgPath, 'utf8'));
  if (j.settings) DEF = { ...DEF, ...j, settings: { ...DEF.settings, ...j.settings } };
  else { const c = C.fromPyConfig(j); DEF = { settings: { ...DEF.settings, ...Object.fromEntries(Object.entries(c.settings).filter(([, v]) => v != null)), defaultDuration: c.defaultDuration || 60 }, proctors: c.proctors, instructors: c.instructors, meta: c.meta }; }
  key = 'exam-scheduler-private-v1';
}
const core = fs.readFileSync(path.join(__dirname, 'src/core.js'), 'utf8');
const h = fs.readFileSync(path.join(__dirname, 'src/app.html'), 'utf8')
  .split('/*CORE*/').join(core).split('/*KEY*/').join(JSON.stringify(key))
  .split('/*DEFAULTS*/').join(JSON.stringify(DEF).replace(/</g, '\\u003c'));
fs.writeFileSync(outPath, h);
console.log(`${outPath} yazıldı (${h.length} bayt).`);
