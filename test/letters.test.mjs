// Every person, company and number here is made up.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { loadTemplates } from '../build.mjs';

globalThis.LLC_DATA = loadTemplates();
await import('../src/engine.js');
const L = globalThis.LLC;

const N = ['أحمد سالم التجريبي', 'راجيش كومار نموذج', 'محمد إقبال عينة', 'فاطمة علي مثال', 'جون سميث تجربة', 'سارة حسن نموذج'];
const NA = ['إماراتي', 'هندي', 'باكستاني', 'مصرية', 'بريطاني', 'أردنية'];
const EN = ['Ahmed Sample', 'Rajesh Sample', 'Iqbal Sample'], ENA = ['Emirati', 'Indian', 'Pakistani'];
const per = (i, x) => ({ ...L.blankPerson(), name: N[i], nat: NA[i], nameEn: EN[i], natEn: ENA[i], id: '78419801234567' + i, ...x });
const comp = x => ({ ...L.blankPerson(), kind: 'company', name: 'شركة المثال القابضة', place: 'الإمارات', nat: 'إماراتية', rep: 'خالد نموذج', poa: 'DXB-123', poaFrom: 'كاتب العدل بدبي', lic: '998877', ...x });
const ext = { name: 'يوسف المدير العينة', nat: 'سوري', nameEn: 'Yousef Sample', natEn: 'Syrian', id: '784198076543210', idType: 'eid' };
const base = x => ({ ...L.blank(), co: 'النور التجريبية', coEn: 'Al Noor Sample', newName: '', lic: '1012345', moa: 'COA-0001', date: '2026-12-25', cap: '100000', sval: '1000', acts: ['تجارة عامة', 'مقاولات البناء', 'تنظيف المباني'], actsEn: ['General Trading', 'Building Contracting', 'Building Cleaning'], ...x });
const two = [per(0, { mgr: true }), per(1)];
const moving = [per(0, { before: '50', after: '0' }), per(1, { before: '50', after: '30', mgr: true }), per(2, { before: '0', after: '70' })];
const three = [per(0, { after: '50', mgr: true }), per(1, { after: '30' }), per(2, { after: '20' })];
const renamed = { newName: 'الأفق الجديد' };
const withProfit = p => p.map((q, i) => ({ ...q, profit: p.length === 2 ? '50' : ['', '30', '70'][i] }));

// Builds a letter and checks that it is complete. Set SAMPLES=1 to keep the Word files in samples/.
function make(name, S) {
  assert.deepEqual(L.check(S).E, [], name);
  const D = L.build(S), t = L.text(D.blocks.join('')), file = L.docx(D);
  assert.doesNotMatch(t, /\[|undefined|NaN|\{\{/, name);
  assert.ok(L.html(D).length > 0, name);
  assert.equal(String.fromCharCode(file[0], file[1]), 'PK', name);
  if (process.env.SAMPLES) { const dir = new URL('../samples/', import.meta.url); fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(new URL(`${name}.docx`, dir), file); }
  return { D, t };
}

test('all 190 amendment combinations list exactly the articles they change', () => {
  const keys = ['name', 'act', 'shares', 'mgr', 'powers', 'fy', 'profit'];
  let count = 0;
  for (const type of ['LLC', 'SPC']) for (let m = 1; m < 128; m++) {
    if (type === 'SPC' && m >> 6 & 1) continue; // a single owner has no profit split
    const am = {}; keys.forEach((k, i) => { if (m >> i & 1) am[k] = true; });
    const people = type === 'SPC' ? [per(0, { mgr: !am.shares }), per(1, { mgr: true })] : withProfit(am.shares ? moving : two);
    const label = `${type} ${Object.keys(am).join('+')}`, S = base({ type, am, ...renamed, fyStart: '3', people });
    assert.deepEqual(L.check(S).E, [], label);
    const D = L.build(S); L.docx(D); L.html(D);
    const texts = D.blocks.map(b => L.text(b).trim()), intro = texts.find(t => /لما قام/.test(t));
    assert.deepEqual(texts.map(t => /^مادة \((\d+)\)/.exec(t)).filter(Boolean).map(a => a[1]), [...intro.matchAll(/مادة \((\d+)\)/g)].map(a => a[1]), label);
    assert.doesNotMatch(texts.join('\n'), /\[|undefined|NaN|\{\{/, label);
    count++;
  }
  assert.equal(count, 190);
});

const am = (name, type, changes, x) => [name, { type, am: Object.fromEntries(changes.split(' ').map(k => [k, true])), ...x }];
const samples = [
  am('amend name', 'LLC', 'name', { ...renamed, people: two }),
  am('amend activity', 'LLC', 'act', { people: two }),
  am('amend name and activity', 'LLC', 'name act', { ...renamed, people: [...two, per(2)], annex: 'ADD-22', annexDate: '2025-03-01' }),
  am('amend manager', 'LLC', 'mgr', { people: [per(0), per(1)], ext: [ext] }),
  am('amend powers with company partners', 'LLC', 'powers', { people: [comp(), comp({ name: 'شركة العينة', repBy: 'manager' }), per(2)], ext: [ext] }),
  am('amend shares', 'LLC', 'shares', { people: moving }),
  am('amend everything', 'LLC', 'name act shares mgr powers fy profit', { ...renamed, fyStart: '3', people: withProfit(moving), ext: [ext] }),
  am('amend with notary date', 'LLC', 'name mgr fy', { ...renamed, fyStart: '6', people: two, dateMode: 'notary' }),
  am('amend shares six parties', 'LLC', 'shares', { people: [0, 1, 2, 3, 4, 5].map(i => per(i, { before: i < 2 ? '50' : '0', after: i < 2 ? '0' : '25', mgr: i === 2 })) }),
  am('amend profit', 'LLC', 'profit', { people: [per(0, { profit: '60' }), per(1, { profit: '40' })] }),
  am('single owner', 'SPC', 'shares', { people: [per(0), per(1, { mgr: true })] }),
  am('single owner name activity', 'SPC', 'shares name act', { ...renamed, people: [per(0), per(1, { mgr: true })] }),
  am('single manager activity', 'SPC', 'mgr act', { people: [comp()], ext: [ext] }),
  am('single owner powers', 'SPC', 'shares powers', { people: [per(0), per(1)], ext: [ext] }),
  ['new llc 2', { mode: 'new', people: three.slice(0, 2).map(p => ({ ...p, after: '50' })) }],
  ['new llc 3', { mode: 'new', people: three, ext: [ext] }],
  ['new llc 5', { mode: 'new', people: [0, 1, 2, 3, 4].map(i => per(i, { after: '20', mgr: i < 2 })) }],
  ['new llc english', { mode: 'new', lang: 'en', people: three }],
  ['new single', { mode: 'new', type: 'SPC', people: [per(0, { mgr: true })] }],
  ['new single company owner', { mode: 'new', type: 'SPC', people: [comp()], ext: [ext] }],
  ['new single bilingual', { mode: 'new', type: 'SPC', lang: 'en', people: [per(0, { mgr: true, pass: 'P1234567' })] }],
  ['single to llc', { mode: 'toLLC', ...renamed, people: [per(0, { after: '51', mgr: true }), per(1, { after: '49' })] }],
  ['llc to single', { mode: 'toSPC', owner: 2, people: [per(0, { before: '50' }), per(1, { before: '50' }), per(2, { before: '0', mgr: true })] }],
  ['old contract update', { mode: 'old', people: three }],
  ['cancel 2', { mode: 'cancel', people: two }],
  ['cancel 5', { mode: 'cancel', people: [0, 1, 2, 3, 4].map(i => per(i)) }],
  ['cancel single', { mode: 'cancel', type: 'SPC', people: [per(0, { mgr: true })] }],
  ['poa two agents', { mode: 'poa', poa: { name: N[0], nat: NA[0], id: '784198012345670', other: true, oName: N[1], oNat: NA[1], oId: '784198012345671', oPoa: 'FUJ-55', agents: [{ name: N[2], nat: NA[2], id: '784198012345672' }, { name: N[3], nat: NA[3], id: '784198012345673' }] } }],
  ['poa one agent', { mode: 'poa', poa: { name: N[0], nat: NA[0], id: '784198012345670', agents: [{ name: N[2], nat: NA[2], id: '784198012345672' }] } }],
];
for (const [name, x] of samples) test(`letter: ${name}`, () => { make(name, base(x)); });

test('unfinished forms still give a draft and never pass the checks', () => {
  for (const mode of ['amend', 'new', 'toLLC', 'toSPC', 'old', 'cancel', 'poa']) for (const type of ['LLC', 'SPC']) for (const lang of ['ar', 'en']) {
    const S = { ...L.blank(), mode, type, lang, am: { name: true, act: true, shares: true, powers: true, fy: true, profit: true } };
    assert.ok(L.check(S).E.length, `${mode} ${type} ${lang}`);
    L.docx(L.build(S));
  }
});

const shares = { am: { shares: true } };
for (const [what, x, message] of [
  ['shares that add up to 90%', { ...shares, people: [per(0, { before: '100', after: '40', mgr: true }), per(1, { before: '0', after: '50' })] }, /90%/],
  ['a short ID number', { am: { name: true }, ...renamed, people: [per(0, { id: '7841980' }), per(1)] }, /15 digits/],
  ['one owner left in an LLC', { ...shares, people: [per(0, { before: '50', after: '0' }), per(1, { before: '50', after: '100', mgr: true })] }, /SWITCH_SPC/],
  ['a seller as the only manager', { ...shares, people: [per(0, { before: '50', after: '0', mgr: true }), per(1, { before: '50', after: '50' }), per(2, { before: '0', after: '50' })] }, /manager/],
  ['a fraction of a share', { ...shares, people: [per(0, { before: '100', after: '33.5', mgr: true }), per(1, { before: '0', after: '66.5' })] }, /fraction/],
  ['two partners with the same ID', { am: { name: true }, ...renamed, people: [per(0), per(1, { id: per(0).id })] }, /same ID/],
]) test(`rejects ${what}`, () => { assert.match(L.check(base(x)).E.join('; '), message); });

test('amounts in words', () => {
  assert.equal(L.arWords(100000), 'مائة ألف درهم');
  assert.equal(L.enWords(100000), 'One Hundred Thousand Dirhams');
  assert.equal(L.enWords(2500000), 'Two Million Five Hundred Thousand Dirhams');
});

test('company names lose their legal ending', () => {
  for (const s of ['النور', 'النور ذ.م.م', 'النور - ذ م م - الشخص الواحد', 'النور ذ.م.م - ش.ش.و']) assert.equal(L.cleanCo(s), 'النور');
});

test('templates and page hold no ID numbers and make no network calls', () => {
  for (const s of Object.values(globalThis.LLC_DATA.blob)) assert.doesNotMatch(s, /784-?\d{4}-?\d{7}-?\d|<(dc:creator|cp:lastModifiedBy)>[^<]/);
  const page = fs.readFileSync(new URL('../src/page.html', import.meta.url), 'utf8');
  assert.match(page, /connect-src 'none'/);
  assert.doesNotMatch(page, /\bfetch\(|XMLHttpRequest|localStorage|https?:\/\//);
});
