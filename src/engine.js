/* Letter engine: builds a Word file from the office's own templates. No network, no dependencies. */
(function (G) {
'use strict';
const ORD = ['الأول','الثاني','الثالث','الرابع','الخامس','السادس','السابع','الثامن','التاسع','العاشر'];
const ORD_EN = ['First','Second','Third','Fourth','Fifth','Sixth','Seventh','Eighth','Ninth','Tenth'];
const DAYS = ['الأحد','الاثنين','الثلاثاء','الأربعاء','الخميس','الجمعة','السبت'];
const MONTHS = ['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];
const AR = /[\u0600-\u06ff]/;
const esc = s => String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const unesc = s => s.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
const latin = s => String(s == null ? '' : s).replace(/[٠-٩]/g, d => d.charCodeAt(0) - 0x660).replace(/[۰-۹]/g, d => d.charCodeAt(0) - 0x6f0);
const num = s => { const t = latin(s).replace(/[,،٬\s%]/g,'').replace('٫','.'); return /^\d+(\.\d+)?$/.test(t) ? +t : NaN; };
const near = (a, b) => Math.abs(a - b) < 0.0051;
const fmt = n => { const p = String(Math.round(n * 100) / 100).split('.'); p[0] = p[0].replace(/\B(?=(\d{3})+$)/g, ','); return p.join('.'); };
const cleanCo = s => String(s || '').trim()
  .replace(/[\s\-–(]*(ش\s*\.?\s*ش\s*\.?\s*و\.?|شركة الشخص الواحد|الشخص الواحد)[\s)]*$/, '')
  .replace(/[\s\-–(]*ذ\s*\.?\s*م\s*\.?\s*م\.?[\s)]*$/, '').trim();
const cleanEn = s => String(s || '').trim().replace(/[\s\-–,]*\(?single person llc\)?$/i, '').replace(/[\s\-–,]*(l\.?\s?l\.?\s?c\.?)$/i, '').trim();
const fmtId = s => { const d = latin(s).replace(/\D/g, ''); return d.length === 15 ? d.replace(/(\d{3})(\d{4})(\d{7})(\d)/, '$1-$2-$3-$4') : latin(s).trim(); };
const isoDate = s => { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s || ''); return m ? `${m[3]}/${m[2]}/${m[1]}` : ''; };
const dayName = s => { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s || ''); return m ? DAYS[new Date(+m[1], m[2] - 1, +m[3]).getDay()] : ''; };

/* ---------- amounts in words ---------- */
function arWords(n) {
  if (!Number.isInteger(n) || n < 1 || n >= 1e9) return '';
  const O = ['','واحد','اثنان','ثلاثة','أربعة','خمسة','ستة','سبعة','ثمانية','تسعة','عشرة','أحد عشر','اثنا عشر','ثلاثة عشر','أربعة عشر','خمسة عشر','ستة عشر','سبعة عشر','ثمانية عشر','تسعة عشر'];
  const T = ['','','عشرون','ثلاثون','أربعون','خمسون','ستون','سبعون','ثمانون','تسعون'];
  const H = ['','مائة','مائتان','ثلاثمائة','أربعمائة','خمسمائة','ستمائة','سبعمائة','ثمانمائة','تسعمائة'];
  const u = k => { const a = []; if (k >= 100) a.push(H[Math.floor(k / 100)]); const r = k % 100; if (r) { if (r < 20) a.push(O[r]); else { if (r % 10) a.push(O[r % 10]); a.push(T[Math.floor(r / 10)]); } } return a.join(' و'); };
  const con = w => w.replace(/(مائت|ألف|مليون)ان$/, '$1ا');
  const sc = (k, s, d, p, acc) => k === 1 ? s : k === 2 ? d : k <= 10 ? u(k) + ' ' + p : con(u(k)) + ' ' + (k % 100 >= 11 ? acc : s);
  const a = [], m = Math.floor(n / 1e6), t = Math.floor(n / 1e3) % 1e3, r = n % 1e3;
  if (m) a.push(sc(m, 'مليون', 'مليونان', 'ملايين', 'مليوناً'));
  if (t) a.push(sc(t, 'ألف', 'ألفان', 'آلاف', 'ألفاً'));
  if (r) a.push(u(r));
  const e = n % 100;
  return con(a.join(' و')).replace(/(ألف|مليون)اً$/, '$1') + ' ' + (e >= 3 && e <= 10 ? 'دراهم' : e >= 11 ? 'درهماً' : 'درهم');
}
function enWords(n) {
  if (!Number.isInteger(n) || n < 1 || n >= 1e9) return '';
  const O = ['','One','Two','Three','Four','Five','Six','Seven','Eight','Nine','Ten','Eleven','Twelve','Thirteen','Fourteen','Fifteen','Sixteen','Seventeen','Eighteen','Nineteen'], T = ['','','Twenty','Thirty','Forty','Fifty','Sixty','Seventy','Eighty','Ninety'];
  const u = k => [k >= 100 ? O[Math.floor(k / 100)] + ' Hundred' : '', k % 100 < 20 ? O[k % 100] : (T[Math.floor(k % 100 / 10)] + (k % 10 ? '-' + O[k % 10] : ''))].filter(Boolean).join(' ');
  return [[1e6, 'Million'], [1e3, 'Thousand'], [1, '']].map(([s, w]) => { const k = Math.floor(n / s) % 1000; return k ? (u(k) + ' ' + w).trim() : ''; }).filter(Boolean).join(' ') + ' Dirhams';
}

/* ---------- small XML helpers ---------- */
const ORDER = ['rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','color','spacing','w','kern','position','sz','szCs','highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang'];
function rpr(base, o) {
  const kids = (String(base || '').replace(/^<w:rPr>|<\/w:rPr>$/g, '').match(/<w(?:14)?:\w+(?: [^>]*)?\/>/g) || []).filter(k => !/^<w:(rtl|highlight)[ \/]/.test(k));
  const name = k => k.match(/^<w(?:14)?:(\w+)/)[1];
  let L = kids;
  const drop = n => { L = L.filter(k => name(k) !== n); };
  if (o.bold !== undefined) { drop('b'); drop('bCs'); if (o.bold) L.push('<w:b/>', '<w:bCs/>'); }
  if (o.u !== undefined) { drop('u'); if (o.u) L.push('<w:u w:val="single"/>'); }
  if (o.sz) { drop('sz'); drop('szCs'); L.push(`<w:sz w:val="${o.sz}"/>`, `<w:szCs w:val="${o.sz}"/>`); }
  if (o.hl) L.push('<w:highlight w:val="yellow"/>');
  if (o.rtl) L.push('<w:rtl/>');
  const rank = k => /^<w14:/.test(k) ? 99 : (ORDER.indexOf(name(k)) + 1 || 50);
  L = L.map((k, i) => [rank(k), i, k]).sort((a, b) => a[0] - b[0] || a[1] - b[1]).map(a => a[2]);
  return L.length ? `<w:rPr>${L.join('')}</w:rPr>` : '';
}
const run = (pr, t) => t === '' ? '' : `<w:r>${pr}` + t.split(/^[A-Za-z0-9\/]+(?:-[A-Za-z0-9\/]+)+$/.test(t) ? /(-)/ : /(\t|\n)/).map(s => s === '\t' ? '<w:tab/>' : s === '\n' ? '<w:br/>' : s === '-' && t !== '-' ? '<w:noBreakHyphen/>' : s ? `<w:t xml:space="preserve">${esc(s)}</w:t>` : '').join('') + '</w:r>';
/* markers inside generated text: V(value) = typed value, blank -> yellow [label]; U(..) underline; B(..) bold; N(..) not bold */
const V = (v, label) => { v = String(v == null ? '' : v).trim(); return v ? '\u0001' + v + '\u0002' : '\u0003' + (label || '...') + '\u0002'; };
const U = s => '\u0004' + s + '\u0005';
const B = s => '\u0006' + s + '\u0007';
const pPr = p => (p.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0];
const firstR = p => { const b = p.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, ''); for (const m of b.matchAll(/<w:r>[\s\S]*?<\/w:r>/g)) if (/<w:t[ >]/.test(m[0]) && text(m[0]).trim()) return (m[0].match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [''])[0]; return (pPr(p).match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [''])[0]; };
const text = x => [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(tab|br|noBreakHyphen)(?: [^>]*)?\/>/g)].map(m => m[2] === 'noBreakHyphen' ? '-' : m[2] ? ' ' : unesc(m[1])).join('');
const norm = x => text(x).replace(/\u0640/g, '').replace(/\s+/g, ' ').trim();
function P(proto, t, o) {
  o = o || {};
  const base = o.rPr || firstR(proto), rtl = !o.ltr;
  let pp = pPr(proto); if (o.ppr) pp = o.ppr(pp);
  let out = '', cur = '', st = { u: o.u, bold: o.bold }, val = 0;
  const flush = () => {
    if (cur === '') return;
    if (val === 2) out += run(rpr(base, { ...st, sz: o.sz, hl: true, rtl: AR.test(cur) }), '[' + cur + ']');
    else out += run(rpr(base, { ...st, sz: o.sz, rtl: rtl && (val ? AR.test(cur) : true) }), cur);
    cur = '';
  };
  for (const c of t) {
    if (c === '\u0001') { flush(); val = 1; } else if (c === '\u0003') { flush(); val = 2; } else if (c === '\u0002') { flush(); val = 0; }
    else if (c === '\u0004') { flush(); st = { ...st, u: true }; } else if (c === '\u0005') { flush(); st = { ...st, u: o.u }; }
    else if (c === '\u0006') { flush(); st = { ...st, bold: true }; } else if (c === '\u0007') { flush(); st = { ...st, bold: o.bold }; }
    else cur += c;
  }
  flush();
  return `<w:p>${pp}${out}</w:p>`;
}
function fill(x, get) { // {{tag}} runs in untouched template text
  return x.replace(/<w:r>(<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<w:t(?: [^>]*)?>\{\{(\w+)\}\}<\/w:t><\/w:r>/g, (m, pr, tag) => {
    const [v, label] = get(tag);
    const s = String(v == null ? '' : v).trim();
    return s ? run(rpr(pr, { rtl: AR.test(s) }), s) : run(rpr(pr, { hl: true, rtl: AR.test(label) }), '[' + label + ']');
  });
}
function split(x) { // top-level paragraphs and tables
  const out = []; let d = 0, s = 0; const re = /<w:(p|tbl)(?=[ >\/])[^>]*?(\/?)>|<\/w:(?:p|tbl)>/g; let m;
  while ((m = re.exec(x))) {
    if (m[1]) { if (!d) s = m.index; if (m[2]) { if (!d) out.push(m[0]); } else d++; }
    else if (!--d) out.push(x.slice(s, re.lastIndex));
  }
  return out;
}
const rows = t => { const i = t.indexOf('<w:tr>') < 0 ? t.search(/<w:tr /) : Math.min(...['<w:tr>', '<w:tr '].map(k => t.indexOf(k)).filter(k => k >= 0)); return { head: t.slice(0, i), rows: t.slice(i, t.lastIndexOf('</w:tbl>')).match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) }; };
function personTable(t, people, get, sfx) {
  const r = rows(t), is = x => /\{\{p\d+_/.test(x), first = r.rows.findIndex(is), proto = r.rows[first];
  const mk = (p, i) => fill(proto.replace(/<w:t(?: [^>]*)?>\d+<\/w:t>/, `<w:t>${i + 1}</w:t>`).replace(/\{\{p\d+_(\w+?)(?:_en)?\}\}/g, '{{X_$1}}'), k => /^X_/.test(k) ? p[k.slice(2)] : get(k));
  const others = r.rows.filter(x => !is(x));
  others.splice(first, 0, ...people.map(mk));
  return r.head + others.map(x => fill(x, get)).join('') + '</w:tbl>';
}
function sigTable(labels, rtl) {
  const per = labels.length <= 4 ? labels.length : 3, w = Math.floor(9000 / per); let trs = '';
  for (let i = 0; i < labels.length; i += per) {
    const c = labels.slice(i, i + per); while (c.length < per) c.push('');
    trs += `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="${labels.length > 4 ? 1000 : 1300}"/></w:trPr>` + c.map(l => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:pPr>${rtl ? '<w:bidi/>' : ''}<w:jc w:val="center"/></w:pPr>${l ? run(rpr('', { bold: true, sz: 28, rtl }), l) : ''}</w:p></w:tc>`).join('') + '</w:tr>';
  }
  return `<w:tbl><w:tblPr>${rtl ? '<w:bidiVisual/>' : ''}<w:tblW w:w="${w * per}" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${w}"/>`.repeat(per)}</w:tblGrid>${trs}</w:tbl><w:p><w:pPr><w:spacing w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>`;
}

/* ---------- templates ---------- */
function open(n) {
  const T = G.LLC_DATA.tpl[n], parts = {}; for (const k in T) parts[k] = G.LLC_DATA.blob[T[k]];
  const x = parts['word/document.xml'], a = x.indexOf('<w:body>') + 8, z = x.lastIndexOf('<w:sectPr');
  return { parts, pre: x.slice(0, a), post: x.slice(z), blocks: split(x.slice(a, z)) };
}
const keep = x => x.replace(/<w:p(?: [^>]*)?>(?:(?!<w:p[ >])[\s\S])*?<\/w:p>/g, p => /<w:keepNext\/>/.test(p) ? p : /<w:pPr>/.test(p) ? p.replace(/<w:pPr>(<w:pStyle [^>]*\/>)?/, (m, a) => '<w:pPr>' + (a || '') + '<w:keepNext/>') : p.replace(/^<w:p(?: [^>]*)?>/, m => m + '<w:pPr><w:keepNext/></w:pPr>'));
const isT = x => /^<w:tbl>/.test(x || '');
function tidy(D) {
  const b = D.blocks;
  D.blocks = b.map((x, i) => {
    if (isT(x)) { const r = rows(x); return r.rows.length > 14 || x.length > 60000 ? x : r.head + r.rows.map((q, j) => j < r.rows.length - 1 ? keep(q) : q).join('') + '</w:tbl>'; }
    return isT(b[i + 1]) || /^\.? ?(مادة|المادة|Article) ?\(\d+\)/.test(norm(x)) && norm(x).length < 70 || /^(النشاط|والغرض منها) ?:?$/.test(norm(x)) ? keep(x) : x;
  }); return D;
}
const at = (bl, re, from) => { for (let i = from || 0; i < bl.length; i++) if (re.test(norm(bl[i]))) return i; throw new Error('template text not found: ' + re); };
const has = (bl, re) => { const i = bl.findIndex(b => re.test(b)); if (i < 0) throw new Error('template field not found: ' + re); return i; };

/* ---------- people ---------- */
const ordList = ix => 'الطرف ' + ix.map(i => ORD[i]).join(' و');
const sfx = (S, t) => t === 'SPC' ? ' ذ.م.م - ' + (S.suffix || 'ش.ش.و') : ' ذ.م.م';
function people(S) {
  let L = S.people;
  const spc = S.type === 'SPC';
  if (S.mode === 'amend' && spc) L = L.slice(0, S.am.shares ? 2 : 1);
  if (S.mode === 'new' && spc) L = L.slice(0, 1);
  if (S.mode === 'cancel' && spc) L = L.slice(0, 1);
  return L.map((p, i) => {
    let b = num(p.before), a = num(p.after);
    if (S.mode === 'amend' && spc) { b = i ? 0 : 100; a = S.am.shares ? (i ? 100 : 0) : 100; }
    if (S.mode === 'new' || S.mode === 'old') { b = a; if (spc && S.mode === 'new') a = b = 100; }
    if (S.mode === 'toLLC') b = i ? 0 : 100;
    if (S.mode === 'toSPC') a = i === S.owner ? 100 : 0;
    if ((S.mode === 'amend' && !spc && !S.am.shares) || S.mode === 'cancel') a = b = 100;
    const pr = num(p.profit), useP = (S.mode === 'amend' && S.am.profit) || S.profitDiff;
    return { ...p, i, b, a, pr: useP ? pr : a, mgr: !!p.mgr && !(a === 0), id: p.idType === 'passport' ? latin(p.id).trim() : fmtId(p.id) };
  });
}
const who = p => p.kind === 'company'
  ? `${V(p.name, 'اسم الشركة المالكة')}، شركة مسجلة في ${V(p.place, 'بلد التسجيل')} ويمثلها في التوقيع السيد / ${V(p.rep, 'اسم الممثل')}، ` + (p.repBy === 'manager' ? 'بصفته مدير الشركة' : `بموجب الوكالة رقم: ${V(p.poa, 'POA NO.')} الموثقة من ${V(p.poaFrom, 'جهة إصدار الوكالة')}`)
  : `${V(p.name, 'الاسم')} – ${V(p.nat, 'الجنسية')} الجنسية`;
const idTxt = p => p.kind === 'company' ? `رقم الرخصة: (${V(latin(p.lic), 'LICENCE NO.')})` : p.idType === 'passport' ? `رقم الجواز: (${V(p.id, 'PASSPORT NO.')})` : `رقم الهوية: (${V(p.id, '784-XXXX-XXXXXXX-X')})`;
function role(S, p, ps) {
  const spc = S.mode === 'toSPC' ? true : S.type === 'SPC' && S.mode !== 'toLLC', own = spc ? 'مالك' : 'شريك', r = p.mgr ? own + ' ومدير' : own;
  const moving = (S.mode === 'amend' && S.am.shares) || S.mode === 'toSPC' || S.mode === 'toLLC';
  if (!moving) return r;
  if (p.a === 0) return 'متنازل';
  if (p.a > p.b + 0.005) return 'متنازل اليه – ' + r;
  if (p.a < p.b - 0.005) return 'متنازل – ' + r;
  return r;
}
const tbl = (S, p, cap, sval) => {
  const total = cap / sval, sh = total * p.a / 100;
  return { name: [p.name, 'اسم الشريك'], nat: [p.nat || (p.kind === 'company' ? p.place : ''), 'الجنسية'], sh: [isFinite(sh) ? fmt(sh) : '', 'الحصص'], val: [isFinite(cap * p.a) ? fmt(cap * p.a / 100) : '', 'القيمة'], pct: [isFinite(p.a) ? fmt(p.a) : '', 'النسبة'] };
};
const prof = p => ({ name: [p.name, 'اسم الشريك'], nat: [p.nat || (p.kind === 'company' ? p.place : ''), 'الجنسية'], pct: [isFinite(p.pr) ? fmt(p.pr) : '', 'النسبة'] });

/* ---------- wording taken from the office's letters ---------- */
const LAW = 'للتعاقد على تأسيس شركة - طبقاً للقانون الاتحادي رقم (32) لسنة 2021 في شأن الشركات التجارية وذلك طبقا للبنود التالية:';
const SHORT = ['يحق لمدير الشركة جميع الصلاحيات اللازمة للتوقيع على العقود التي تخص الشركة وفي مجال عملها والقيام بجميع الاعمال التي يقتضيها غرضها وعلى الاخص تعيين ووقف وعزل مستخدمي الشركة وتحديد رواتبهم واجورهم ومكافأتهم، وابرام العقود والاشتراكات والصفقات التي تتعلق بالشركة.',
  'يحق لمدير الشركة تمثيل الشركة في ادارة الاقامة وشؤون الاجانب ومكتب العمل (وزارة الموارد البشرية والتوطين) وكل الدوائر الحكومية وغير الحكومية والمؤسسات العامة والخاصة والوزارات والبلديات وضبط ادارة الشركة.',
  'يحق لمدير الشركة مراجعة كافة البنوك بخصوص الشركة وفتح الحسابات والتوقيع على فتح الحسابات باسم الشركة وطلب دفتر الشيكات والتوقيع على الشيكات وله الحق في السحب والايداع وادارة الحسابات ويحق له صرف الشيكات الصادرة باسم الشركة وسحب كشوف الحساب من البنك.',
  'يحق لمدير الشركة تعيين المحامين وعزلهم واستبدالهم عند الضرورة.',
  'يحق لمدير الشركة متابعة الادارة العامة للمرور والتراخيص والتوقيع على جميع الأوراق الخاصة بتسجيل السيارات الجديدة وتجديد ملكيات السيارات باسم الشركة والبيع والتنازل عن السيارات.'];
const BORROW = 'يحق لمدير الشركة، منفرداً، اقتراض الأموال وطلب أو الحصول على تسهيلات ائتمانية من البنوك والمؤسسات المالية داخل أو خارج دولة الإمارات العربية المتحدة، وذلك بما في ذلك على سبيل المثال لا الحصر:';
const BORROW_L = ['فتح واعتماد التسهيلات البنكية بكافة أنواعها (قروض، تسهيلات ائتمانية، حسابات مكشوفة، تمويل تجاري، خطابات ضمان، اعتمادات مستندية وغيرها).', 'التوقيع على كافة العقود والاتفاقيات والنماذج المتعلقة بهذه التسهيلات.', 'تقديم الضمانات والكفالات والتعهدات لصالح البنوك أو الجهات الممولة، سواء كانت نقدية أو عينية أو بضمان أصول الشركة.', 'رهن أصول الشركة المنقولة وغير المنقولة لصالح البنوك أو الجهات الممولة، وفقاً للأنظمة المعمول بها.', 'إصدار وتوقيع الشيكات والسندات والأوراق المالية المتعلقة بالتسهيلات.', 'تعديل أو تجديد أو إلغاء أي من التسهيلات أو الاتفاقيات البنكية.'];
const CLOSING = 'على أن تبقى باقي بنود العقد دون تعديل أو تغيير';
const dateLine = S => S.dateMode === 'notary' ? 'إنه بتاريخ التصديق في امارة الفجيرة تم ابرام هذا العقد بين كل من:' : `إنه في ${U('يوم ' + V(dayName(S.date), 'اليوم'))} بتاريخ ${U(V(isoDate(S.date), 'DD/MM/YYYY'))} حرر هذا العقد من:`;
const contractRef = S => `بموجب عقد تأسيس صادر من بلدية الفجيرة رقم ${V(latin(S.moa), 'CONTRACT NO.')}` + (S.moaDate ? ` بتاريخ ${V(isoDate(S.moaDate))}` : '') + (S.annex ? ` وملحق عقد تأسيس رقم: ${V(latin(S.annex))}` + (S.annexDate ? ` بتاريخ ${V(isoDate(S.annexDate))}` : '') : '');
const ARTS = { LLC: { name: '1', cap: '4', mgr: '7', fy: '10', profit: '11' }, SPC: { name: '1', cap: '4', mgr: '5', fy: '6' } };
const art = (S, k) => latin((S.art && S.art[S.type] && S.art[S.type][k]) || ARTS[S.type][k]);
function moves(ps, owner) { // who gives up shares and to whom
  const out = ps.filter(p => p.a < p.b - 0.005), inn = ps.filter(p => p.a > p.b + 0.005), all = out.filter(p => p.a === 0), some = out.filter(p => p.a > 0), to = ordList(inn.map(p => p.i));
  const c = (l, full) => `يرغب ${ordList(l.map(p => p.i))} بالتنازل عن ${full ? 'كامل' : 'بعض'} ${l.length > 1 ? 'حصصهم' : 'حصصه'}`;
  return [all.length && c(all, true), some.length && c(some, false)].filter(Boolean).join(' و') + ' الى ' + to;
}
function managersOf(S, ps) { return { own: ps.filter(p => p.mgr), ext: S.ext.filter(m => m.name || m.id || m.nat).map(m => ({ ...m, id: m.idType === 'passport' ? latin(m.id).trim() : fmtId(m.id) })) }; }

/* ---------- amendment letters: any mix of ticked changes ---------- */
function amendment(S) {
  const D = open(19), b = D.blocks, spc = S.type === 'SPC', A = S.am, ps = people(S), SX = sfx(S, S.type), co = cleanCo(S.co);
  const pr = { title: b[0], date: b[at(b, /^إنه في/)], pn: b[has(b, /\{\{p1_name/)], pid: b[has(b, /\{\{p1_id/)], tam: b[at(b, /^تمهيد/)], pre: b[at(b, /^لما قام/)], h: b[at(b, /ادارة الشركة:$/)], body: b[at(b, /^اتفق الشركاء على ان يتولى/)], act: b[has(b, /\{\{act1/)], just: b[at(b, /^يكون المدير الشركة/)] };
  const iL = at(b, /^يقوم المدير بتمثيل/), iE = at(b, /توزيع الارباح والخسائر:$/), longL = b.slice(iL, iE), let1 = longL[1], bank = longL.find(x => /^إدارة الحسابات/.test(norm(x)));
  const capT = b[has(b, /_sh\}\}/)], pi = at(b, /^يتم توزيع/), profT = b[pi + 1];
  const H = t => P(pr.h, t, {}), T = t => P(pr.body, t), gap = '<w:p><w:pPr><w:bidi/><w:spacing w:after="0"/></w:pPr></w:p>';
  const cap = num(S.cap), sval = num(S.sval), decide = spc ? (A.shares ? 'الطرف الثاني' : 'الطرف الأول') : 'الشركاء';
  const out = [P(pr.title, 'ملحق تعديل عقد شركة ذات مسؤولية محدودة' + (spc ? ' شركة الشخص الواحد' : ''), { sz: 32 }), P(pr.title, V(co, 'اسم الشركة') + SX, { sz: 28 }), P(pr.date, dateLine(S))];
  for (const p of ps) { out.push(P(pr.pn, `الطرف ${ORD[p.i]}: ` + who(p)), P(pr.pid, `${idTxt(p)} - (${role(S, p, ps)})`)); }
  out.push(P(pr.tam, 'تمهيد'));
  // introduction names exactly the articles being changed
  const actWord = { add: 'بإضافة النشاط', remove: 'بإزالة النشاط', both: 'بإضافة النشاط وإزالة النشاط' }[S.actKind];
  const L = [], mgrArt = A.mgr || A.powers || A.shares;
  if (A.name && A.act) L.push(`مادة (${art(S, 'name')}) الاسم التجاري للشركة والغرض منها بتعديل الاسم التجاري والنشاط`);
  else if (A.name) L.push(`مادة (${art(S, 'name')}) الاسم التجاري للشركة بتعديل الاسم التجاري`);
  else if (A.act) L.push(`مادة (${art(S, 'name')}) الغرض من الشركة ${actWord}`);
  if (A.shares) L.push(`مادة (${art(S, 'cap')}) رأس مال الشركة`);
  if (mgrArt) L.push(`مادة (${art(S, 'mgr')}) ادارة الشركة` + (A.mgr ? { replace: ' بالتنازل عن مدير في العقد واضافة مدير اخر', add: ' باضافة مدير في العقد', remove: ' بالتنازل عن مدير في العقد' }[S.mgrKind] : ''));
  if (A.fy) L.push(`مادة (${art(S, 'fy')}) السنة المالية`);
  if (!spc && (A.shares || A.profit)) L.push(`مادة (${art(S, 'profit')}) توزيع الارباح والخسائر`);
  const founders = A.shares && !spc ? ordList(ps.filter(p => p.b > 0).map(p => p.i)) : spc ? 'الطرف الأول' : 'الاطراف';
  let pre = `لما قام ${founders} بتأسيس شركة ذات مسؤولية محدودة ${spc ? 'شركة الشخص الواحد ' : ''}تحت اسم (${U(V(co, 'اسم الشركة') + SX)}) شركة ذات مسؤولية محدودة الصادرة لهم من بلدية الفجيرة رخصة رقم ${U(V(latin(S.lic), 'LICENCE NO.'))} ${contractRef(S)} حيث يرغب ${founders} بتعديل ` + L.map(U).join('، و');
  if (A.shares) pre += spc ? `، حيث يرغب الطرف الأول بالتنازل عن كامل حصصه الى الطرف الثاني بحيث يصبح الطرف الثاني مالك ${ps[1] && ps[1].mgr ? 'ومدير ' : ''}الشركة` : `، حيث ${moves(ps)}، فيكون نسبة الشركاء كما هو مذكور ادناه`;
  if (A.powers) pre += `، وحيث ${spc ? 'يرغب ' + decide : 'يرغب الشركاء'} في تعديل وتوسيع صلاحيات مدير الشركة لتشمل حق الاقتراض والحصول على التسهيلات الائتمانية من البنوك والمؤسسات المالية بما يحقق مصلحة الشركة ويدعم أنشطتها وأعمالها`;
  pre += (spc && !A.shares ? '، وهو متمتع' : spc ? '، وهما متمتعان' : '، وهم متمتعون') + ' بكامل الاهلية القانونية ' + LAW;
  out.push(P(pr.pre, pre));
  // article 1
  if (A.name || A.act) {
    out.push(H(`مادة (${art(S, 'name')}) ` + (A.name && A.act ? 'الاسم التجاري للشركة والغرض منها:' : A.name ? 'الاسم التجاري للشركة:' : 'الغرض من الشركة:')));
    out.push(T(`اتفق ${decide} على أن تكون الشركة باسم ${B('(' + V(A.name ? cleanCo(S.newName) : co, A.name ? 'الاسم التجاري الجديد' : 'اسم الشركة') + SX + ')')}` + (spc ? ' شركة الشخص الواحد' : '') + ' ذات مسؤولية محدودة.'));
    if (A.act) { out.push(T(B('والغرض منها:'))); acts(S).forEach((a, i) => out.push(P(pr.act, V(a, 'النشاط ' + (i + 1))))); }
  }
  // article 4
  if (A.shares) {
    out.push(H(`مادة (${art(S, 'cap')}) رأس مال الشركة:`));
    out.push(T(capText(S, spc)));
    const get = k => k === 'cap' ? [isFinite(cap) ? fmt(cap) : '', 'رأس المال'] : k === 'shares' ? [isFinite(cap / sval) ? fmt(cap / sval) : '', 'عدد الحصص'] : ['', k];
    out.push(spc ? personTable(open(21).blocks.find(x => /<w:tbl>/.test(x) && /\{\{p\d_name/.test(x)), ps.filter(p => p.a > 0).map(p => tbl(S, p, cap, sval)), get) : personTable(capT, ps.filter(p => p.a > 0).map(p => tbl(S, p, cap, sval)), get), gap);
  }
  // management article
  if (mgrArt) {
    const M = managersOf(S, ps), n = M.own.length + M.ext.length;
    out.push(H(`مادة (${art(S, 'mgr')}) ادارة الشركة:`), T(spc ? `اتفق ${decide} على ان يتولى ادارة الشركة المذكور ادناه:` : 'اتفق الشركاء على ان يتولى ادارة الشركة المذكور ادناه:'));
    for (const p of M.own) out.push(P(pr.pn, `الطرف ${ORD[p.i]}: ` + who(p)), P(pr.pid, `${idTxt(p)} - (${spc ? 'مالك' : 'شريك'} ومدير)`));
    for (const m of M.ext) out.push(P(pr.pn, `السيد / ${V(m.name, 'اسم المدير')} – ${V(m.nat, 'الجنسية')} الجنسية`), P(pr.pid, `${idTxt(m)} - (مدير)`));
    if (!n) out.push(P(pr.pn, `السيد / ${V('', 'اسم المدير')} – ${V('', 'الجنسية')} الجنسية`), P(pr.pid, `${idTxt({ id: '' })} - (مدير)`));
    if (spc && A.shares) {
      out.push(P(pr.just, 'على ان يكون هو مدير الشركة بما يخص الصلاحيات الاتية / هو المدير المسؤول عن الشركة ويكون له كافة الصلاحيات وذلك كالاتي:'));
      SHORT.forEach(t => out.push(P(let1, t)));
      if (A.powers) { out.push(P(let1, BORROW)); BORROW_L.forEach(t => out.push(P(bank, t))); }
    } else {
      out.push(P(pr.just, `يكون لمدير الشركة ادارة الرخصة ${n > 1 ? 'مجتمعين او منفردين' : 'منفردا'} ضمن صلاحياته المتمثلة في الاتي:`));
      for (const x of longL) {
        const t = norm(x); if (!t) continue;
        if (A.powers && /^إدارة الحسابات/.test(t)) out.push(P(x, t.replace('والسحب والإيداع فقط دون غيرهما من المعاملات البنكية', 'والسحب والإيداع وغيرهما من المعاملات البنكية')));
        else if (A.powers && /^تعيين المحامين/.test(t)) { out.push(P(bank, BORROW)); BORROW_L.forEach(q => out.push(P(bank, q))); out.push(x); }
        else out.push(x);
      }
    }
    if (A.powers) out.push(T('وذلك كله بما يخدم أغراض الشركة ويحقق مصلحتها.'));
  }
  if (A.fy) out.push(H(`مادة (${art(S, 'fy')}) السنة المالية:`), T(fyText(S)));
  if (!spc && (A.shares || A.profit)) out.push(H(`مادة (${art(S, 'profit')}) توزيع الارباح والخسائر:`), b[pi], personTable(profT, ps.filter(p => p.a > 0).map(prof), () => ['', '']), gap);
  out.push(P(pr.h, CLOSING, { ppr: x => x.replace('<w:bidi/>', '<w:bidi/><w:spacing w:before="240"/>') }), sigTable(ps.map(p => 'الطرف ' + ORD[p.i]), true));
  D.blocks = out; return D;
}
const acts = S => { const a = S.acts.map(x => String(x || '').trim()).filter(Boolean); return a.length ? a : ['']; };
const actsEn = S => { const a = S.actsEn.map(x => String(x || '').trim()).filter(Boolean); return a.length ? a : ['']; };
function capText(S, words) {
  const cap = num(S.cap), sval = num(S.sval);
  return `حدد رأس مال الشركة بمبلغ (${V(isFinite(cap) ? fmt(cap) : '', 'رأس المال')} درهم)` + (words ? ` (${V(S.capw || arWords(cap), 'رأس المال كتابة')})` : '') + `، مقسمة الى ${V(isFinite(cap / sval) ? fmt(cap / sval) : '', 'عدد الحصص')} حصة، وقيمة كل حصة ${V(isFinite(sval) ? fmt(sval) : '', 'قيمة الحصة')} درهم وجميعها حصص نقدية فقط موزعة بين الشركاء كالتالي:`;
}
function fyText(S) {
  const m = +S.fyStart, e = (m + 11) % 12, last = e === 1 ? 'اليوم الأخير' : [3, 5, 8, 10].includes(e) ? 'اليوم الثلاثين' : 'اليوم الحادي والثلاثين';
  return `تبدأ السنة المالية للشركة في اليوم الأول من شهر ${MONTHS[m]} وتنتهي في ${last} من شهر ${MONTHS[e]} من كل سنة.`;
}

/* ---------- complete Arabic contracts: LLC (new, converted, updated) ---------- */
function contract(S, n) {
  const D = open(n), b = D.blocks, ps = people(S), hold = ps.filter(p => p.a > 0), co = cleanCo(S.co), nm = cleanCo(S.newName) || co, cap = num(S.cap), sval = num(S.sval);
  const iA = at(b, /الاتفاق بين/), iT = at(b, /^تمهيد/), pn = b[has(b, /\{\{p1_name/)], pid = b[has(b, /\{\{p1_id/)];
  const M = managersOf(S, ps), iM = at(b, /^اتفق الشركاء على ان يتولى/), iR = at(b, /ادارة الرخصة/, iM), iS = b.length - 1 - [...b].reverse().findIndex(x => /^الطرف الأول/.test(norm(x)));
  const party = p => [P(pn, `الطرف ${ORD[p.i]} / ` + who(p)), P(pid, `${idTxt(p)} - ${role(S, p, ps)}`)];
  const mg = [...M.own.flatMap(p => [P(pn, `الطرف ${ORD[p.i]} / ` + who(p)), P(pid, `${idTxt(p)} - شريك ومدير`)]), ...(M.ext.length || !M.own.length ? (M.ext.length ? M.ext : [{ id: '' }]) : []).flatMap(m => [P(pn, `السيد / ${V(m.name, 'اسم المدير')} – ${V(m.nat, 'الجنسية')} الجنسية`), P(pid, `${idTxt(m)} - مدير`)])];
  const get = k => ({ co: [co, 'اسم الشركة'], lic: [latin(S.lic), 'LICENCE NO.'], moa: [latin(S.moa), 'CONTRACT NO.'], cap: [isFinite(cap) ? fmt(cap) : '', 'رأس المال'], shares: [isFinite(cap / sval) ? fmt(cap / sval) : '', 'عدد الحصص'], sval: [isFinite(sval) ? fmt(sval) : '', 'قيمة الحصة'] }[k] || ['', k]);
  const out = []; let actDone = false;
  b.forEach((x, i) => {
    if (i > iA && i < iT) { if (i === iA + 1) ps.forEach(p => out.push(...party(p))); return; }
    if (i > iM && i < iR) { if (i === iM + 1) out.push(...mg); return; }
    if (i >= iS) { if (i === iS) out.push(sigTable(ps.map(p => 'الطرف ' + ORD[p.i]), true)); return; }
    if (!/<w:tbl>/.test(x) && /\{\{act\d/.test(x)) { if (!actDone) acts(S).forEach((a, j) => out.push(P(x, (n === 29 ? (j + 1) + '. ' : '') + V(a, 'النشاط ' + (j + 1))))); actDone = true; return; }
    if (/<w:tbl>/.test(x) && /_sh\}\}/.test(x)) { out.push(personTable(x, hold.map(p => tbl(S, p, cap, sval)), get)); return; }
    if (/<w:tbl>/.test(x) && /_pct\}\}/.test(x)) { out.push(personTable(x, hold.map(prof), get)); return; }
    if (i > at(b, /^اتفق الشركاء على أن تكون الشركة/) && /\{\{co\}\}/.test(x)) { out.push(P(x, `(${V(nm, 'اسم الشركة')} ذ.م.م)`)); return; }
    out.push(fill(x, get));
  });
  D.blocks = out; return D;
}
/* ---------- single person contract, and LLC converted to single person ---------- */
function single(S, n) {
  const D = open(n), b = D.blocks, conv = n === 9, ps = people(S), own = conv ? ps[S.owner] || ps[0] : ps[0], co = cleanCo(S.co), nm = cleanCo(S.newName) || co, X = sfx(S, 'SPC'), cap = num(S.cap), sval = num(S.sval);
  const M = managersOf(S, ps), O = 'الطرف ' + ORD[own.i], out = [];
  const iT = at(b, /^تمهيد/), iM = at(b, /ادارة الشركة:$/), iR = at(b, /^على ان يكون هو مدير/), iS = b.length - 1 - [...b].reverse().findIndex(x => /^الطرف (الأول|الاول)/.test(norm(x)));
  const iP = b.findIndex(x => /\{\{p1_name/.test(x)), pn = b[iP], pid = conv ? b[has(b, /\{\{p1_id/)] : pn;
  const flat = x => x.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, '');
  const pair = (p, r) => conv ? [P(pn, `الطرف ${ORD[p.i]} / ` + who(p)), P(pid, `${idTxt(p)} - (${r})`)] : [P(pn, `الطرف ${ORD[p.i]} / ${who(p)}\n${idTxt(p)}        (${r})`)];
  const mgr = [];
  if (own.mgr) mgr.push(...pair(own, 'مالك ومدير'));
  (M.ext.length || own.mgr ? M.ext : [{ id: '' }]).forEach(m => { const t = [`السيد / ${V(m.name, 'اسم المدير')} – ${V(m.nat, 'الجنسية')} الجنسية`, `${idTxt(m)}`]; if (conv) mgr.push(P(pn, t[0]), P(pid, t[1] + ' - (مدير)')); else mgr.push(P(pn, `اتفق ${O} ان يتولى إدارة الشركة:\n${t[0]}\n${t[1]}        (مدير)`)); });
  const get = k => ({ co: [co, 'اسم الشركة'], cap: [isFinite(cap) ? fmt(cap) : '', 'رأس المال'] }[k] || ['', k]);
  let actDone = false;
  b.forEach((x, i) => {
    const t = norm(x);
    if (i >= iP && i < iT) { if (i === iP) ps.forEach(p => out.push(...pair(p, role(S, p, ps)))); return; }
    if (i > iM && i < iR) { if (i === iM + 1) out.push(...mgr); return; }
    if (i >= iS) { if (i === iS) out.push(sigTable(ps.map(p => 'الطرف ' + ORD[p.i]), true)); return; }
    if (!/<w:tbl>/.test(x) && /\{\{act\d/.test(x)) { if (!actDone) acts(S).forEach((a, j) => out.push(P(x, V(a, 'النشاط ' + (j + 1))))); actDone = true; return; }
    if (/<w:tbl>/.test(x) && /\{\{p\d_name/.test(x)) { out.push(personTable(x, [tbl(S, own, cap, sval)], get)); return; }
    if (/^حدد رأس مال/.test(t)) { out.push(P(x, capText(S, true))); return; }
    if (conv && i === 2) { out.push(P(x, V(co, 'اسم الشركة') + ' ذ.م.م')); return; }
    if (conv && /^إنه في/.test(t)) { out.push(P(x, dateLine(S))); return; }
    if (conv && /^لما قام/.test(t)) {
      const f = ordList(ps.filter(p => p.b > 0).map(p => p.i)), g = ps.filter(p => p.b > 0 && p.a === 0);
      out.push(P(x, `لما قام ${f} بتأسيس شركة ذات مسؤولية محدودة تحت اسم (${U(V(co, 'اسم الشركة') + ' ذ.م.م')}) شركة ذات مسؤولية محدودة الصادرة لهم من بلدية الفجيرة رخصة رقم ${U(V(latin(S.lic), 'LICENCE NO.'))} ${contractRef(S)} حيث يرغب ${ordList(g.map(p => p.i))} بالتنازل عن كامل ${g.length > 1 ? 'حصصهم' : 'حصصه'} الى ${O} بحيث يصبح ${O} مالك بنسبة 100%${own.mgr ? ' ومدير' : ''} الشركة وهم متمتعون بكامل الاهلية القانونية ${LAW}`)); return;
    }
    if (/^اتفق الطرف .* على أن تكون الشركة باسم/.test(t)) { out.push(P(x, `اتفق ${O} على أن تكون الشركة باسم ${V(nm, 'اسم الشركة')}${X} شركة الشخص الواحد`)); return; }
    if (/مراجه كافة/.test(t)) { out.push(P(x, t.replace('مراجه كافة', 'مراجعة كافة'))); return; }
    if (!conv && /\{\{co\}\}/.test(x)) { out.push(i === 0 ? P(x, V(co, 'اسم الشركة') + X) : P(x, `${V(co, 'اسم الشركة')}${X} شركة ذات مسؤولية محدودة طبقاً للقانون الاتحادي رقم 32/2021م في شأن الشركات التجارية والقوانين المعدلة له والقرارات الوزارية المنفذة له وذلك وفقاً للبنود التالية:`)); return; }
    out.push(fill(x, get));
  });
  D.blocks = out; return D;
}
/* ---------- English LLC contract ---------- */
function english(S) {
  const D = open(4), b = D.blocks, ps = people(S), hold = ps.filter(p => p.a > 0), M = managersOf(S, ps), cap = num(S.cap), sval = num(S.sval), o = { ltr: true };
  const iP = has(b, /\{\{p1_name/), iT = at(b, /^Preamble$/), iM = at(b, /will be managed by:$/), iR = at(b, /^The managers, jointly/), iS = b.length - 1 - [...b].reverse().findIndex(x => /^First Party/.test(norm(x)));
  const nm = p => V(p.nameEn, 'NAME'), nt = p => V(p.natEn, 'NATIONALITY'), idn = p => (p.idType === 'passport' ? 'Passport No.' : 'ID No.') + ` (${V(p.id, '784-XXXX-XXXXXXX-X')})`;
  const get = k => ({ co_en: [cleanEn(S.coEn), 'COMPANY NAME'], cap_en: [isFinite(cap) ? fmt(cap) : '', 'CAPITAL'], shares_en: [isFinite(cap / sval) ? fmt(cap / sval) : '', 'SHARES'], sval_en: [isFinite(sval) ? fmt(sval) : '', 'SHARE VALUE'] }[k] || ['', k]);
  const en = (q, p) => ({ ...q, name: [p.nameEn, 'PARTNER NAME'], nat: [p.natEn, 'NATIONALITY'] });
  const out = []; let done = false;
  b.forEach((x, i) => {
    if (i >= iP && i < iT) { if (i === iP) ps.forEach(p => out.push(P(b[iP], `${ORD_EN[p.i]} Party: ${U(nm(p))} – ${nt(p)} nationality, ${idn(p)} – Partner${p.mgr ? ' and Manager' : ''}`, o))); return; }
    if (i > iM && i < iR) { if (i === iM + 1) { M.own.forEach(p => out.push(P(x, `${nm(p)} – ${nt(p)} nationality, ${idn(p)} – Partner and Manager`, o))); (M.ext.length || M.own.length ? M.ext : [{ id: '' }]).forEach(m => out.push(P(x, `${nm(m)} – ${nt(m)} nationality, ${idn(m)} – Manager`, o))); } return; }
    if (i >= iS) { if (i === iS) out.push(sigTable(ps.map(p => ORD_EN[p.i] + ' Party'), false)); return; }
    if (!/<w:tbl>/.test(x) && /\{\{act\d/.test(x)) { if (!done) actsEn(S).forEach((a, j) => out.push(P(x, V(a, 'ACTIVITY ' + (j + 1)), o))); done = true; return; }
    if (/<w:tbl>/.test(x) && /_sh_en\}\}/.test(x)) { out.push(personTable(x, hold.map(p => en(tbl(S, p, cap, sval), p)), get)); return; }
    if (/<w:tbl>/.test(x) && /_pct_en\}\}/.test(x)) { out.push(personTable(x, hold.map(p => en(prof(p), p)), get)); return; }
    out.push(fill(x, get));
  });
  D.blocks = out; return D;
}
/* ---------- bilingual single person contract ---------- */
function bilingual(S) {
  const D = open(6), p = people(S)[0], cap = num(S.cap), sval = num(S.sval), c = isFinite(cap) ? fmt(cap) : '', sh = isFinite(cap / sval) ? fmt(cap / sval) : '', sv = isFinite(sval) ? fmt(sval) : '';
  const g = { co: [cleanCo(S.co), 'اسم الشركة'], co_en: [cleanEn(S.coEn), 'COMPANY NAME'], p1_name: [p.name, 'الاسم'], p1_name_en: [p.nameEn, 'NAME'], p1_nat: [p.nat, 'الجنسية'], p1_nat_en: [p.natEn, 'NATIONALITY'], p1_pass: [latin(p.pass), 'PASSPORT NO.'], eid: [p.id, '784-XXXX-XXXXXXX-X'], cap: [c, 'رأس المال'], cap_en: [c, 'CAPITAL'], capw: [S.capw || arWords(cap), 'رأس المال كتابة'], capw_en: [S.capwEn || enWords(cap), 'CAPITAL IN WORDS'], shares: [sh, 'عدد الحصص'], shares_en: [sh, 'SHARES'], sval: [sv, 'قيمة الحصة'], sval_en: [sv, 'SHARE VALUE'] };
  const X = sfx(S, 'SPC').trim();
  D.blocks = D.blocks.map(x => fill(x.replace(/<w:p(?: [^>]*[^\/])?>(?:(?!<w:p[ >])[\s\S])*?<\/w:p>/g, q => {
    if (AR.test(text(q)) && !/<w:bidi\/>/.test(q)) q = /<w:pPr>/.test(q) ? q.replace(/<w:pPr>([\s\S]*?)<\/w:pPr>/, (m, i) => { const h = i.match(/^(?:<w:(?:pStyle|keepNext|keepLines|pageBreakBefore|framePr|widowControl|suppressLineNumbers|shd|tabs|suppressAutoHyphens|kinsoku|wordWrap|overflowPunct|topLinePunct|autoSpaceDE|autoSpaceDN)(?: [^>]*)?\/>|<w:numPr>[\s\S]*?<\/w:numPr>|<w:pBdr>[\s\S]*?<\/w:pBdr>)*/)[0]; return '<w:pPr>' + h + '<w:bidi/>' + i.slice(h.length).replace('<w:jc w:val="right"/>', '<w:jc w:val="left"/>') + '</w:pPr>'; }) : q.replace(/^<w:p(?: [^>]*)?>/, m => m + '<w:pPr><w:bidi/></w:pPr>');
    if (/\{\{act1_en\}\}/.test(q)) return P(q, `The First party agrees that the company shall be named "${V(cleanEn(S.coEn), 'COMPANY NAME')} LLC (Single Person LLC)" and its purpose shall be: (${actsEn(S).map((a, i) => `${i + 1}. ${V(a, 'ACTIVITY')}`).join(', ')})`, { ltr: true });
    if (/\{\{act1\}\}/.test(q)) return P(q, `اتفق الطرف الأول على أن تكون الشركة باسم (${V(cleanCo(S.co), 'اسم الشركة')} ${X}) شركة الشخص الواحد ذ م م والغرض منها (${acts(S).map((a, i) => `${i + 1}. ${V(a, 'النشاط')}`).join('، ')})`);
    return q;
  }), k => g[k] || ['', k]));
  return D;
}
/* ---------- cancellation ---------- */
function cancel(S) {
  const spc = S.type === 'SPC', D = open(spc ? 27 : 25), b = D.blocks, ps = people(S), co = V(cleanCo(S.co), 'اسم الشركة') + sfx(S, S.type), all = ps.length === 1 ? 'الطرف الأول' : 'الاطراف';
  const f = re => b[at(b, re)], pn = b[has(b, /\{\{p1_name/)], pid = b[has(b, /\{\{p1_id/)];
  const out = [P(f(/^الغاء عقد/), 'الغاء عقد شركة ذات مسؤولية محدودة' + (spc ? ' شركة الشخص الواحد' : '') + '\n' + co), P(f(/^انه في تاريخ/), 'انه في تاريخ التوقيع حرر هذا العقد بين كل من:')];
  for (const p of ps) out.push(P(pn, `${U('الطرف ' + ORD[p.i])}: ` + who(p), { u: false }), P(pid, `${idTxt(p)} - (${role(S, p, ps)})`));
  out.push(f(/^تمهيد/), P(f(/^اتفق (الاطراف|الطرف)/), `اتفق ${all} بإلغاء عقد تأسيس شركة ذات مسؤولية محدودة ${spc ? 'شركة الشخص الواحد ' : ''}باسم (${co}) والصادر لها رخصة من بلدية الفجيرة تحت رقم (${V(latin(S.lic), 'LICENCE NO.')}) حيث يرغب ${all} في الغاء عقد الشركة ${ps.length === 1 ? 'وهو متمتع' : 'وهم متمتعون'} بكامل الاهلية القانونية.`), f(/^وبناء عليه/), P(f(/^اتفق المؤسسون/), `اتفق المؤسسون (${co}) شركة ذات مسؤولية محدودة والغرض منها (الغاء).`), sigTable(ps.map(p => 'الطرف ' + ORD[p.i]), true));
  D.blocks = out; return D;
}
/* ---------- truck power of attorney ---------- */
function poa(S) {
  const D = open(28), b = D.blocks, q = S.poa, i1 = at(b, /^ليكن معلوما/), iA = at(b, /^والسيد/), id = (v) => V(fmtId(v), '784-XXXX-XXXXXXX-X');
  const ag = q.agents.length ? q.agents : [{}];
  const out = [...b.slice(0, i1), P(b[i1], `ليكن معلوما للجميع بأنني انا الموقع ادناه / ${V(q.name, 'اسم الموكل')} - ${V(q.nat, 'الجنسية')} الجنسية احمل هوية رقم (${id(q.id)}) بصفتي شريك ومدير للرخصة التجارية (${V(cleanCo(S.co), 'اسم الشركة')} ذ.م.م) الصادرة من حكومة الفجيرة تحت رقم (${V(latin(S.lic), 'LICENCE NO.')})` + (q.other ? ` وبصفتي وكيلا عن السيد / ${V(q.oName, 'اسم الشريك')} - ${V(q.oNat, 'الجنسية')} الجنسية يحمل هوية رقم (${id(q.oId)}) بصفته شريك ومدير بالرخصة المذكورة اعلاه بموجب وكالة مصدقة من كاتب العدل: ${V(latin(q.oPoa), 'POA NO.')}` : '')),
    ...ag.map((a, i) => P(b[iA], `${i ? 'والسيد' : 'بموجب هذا التوكيل وكلت السيد'} / ${V(a.name, 'اسم الوكيل')}، الجنسية ${V(a.nat, 'الجنسية')} يحمل بطاقة الهوية الإماراتية رقم ${id(a.id)}`))];
  const iW = at(b, /^ويشار إليهم/);
  out.push(...b.slice(iW).map(x => ag.length === 1 && /^ويشار إليهم/.test(norm(x)) ? P(x, 'ويشار إليه فيما بعد بـ"الوكيل" ليكون وكيلا عني مع الصلاحيات التالية:') : ag.length === 1 && /^وذلك ليقوموا/.test(norm(x)) ? P(x, norm(x).replace('ليقوموا مقامي وينوبوا عني', 'ليقوم مقامي وينوب عني').replace('ولهم في سبيل', 'وله في سبيل')) : x));
  D.blocks = out; return D;
}

/* ---------- checks ---------- */
function check(S) {
  const E = [], W = [], need = (v, t) => { if (!String(v == null ? '' : v).trim()) E.push(t); }, spc = S.type === 'SPC', en = S.mode === 'new' && S.lang === 'en', A = S.am;
  const idOk = (p, n) => { if (p.kind === 'company') return; if (!String(p.id || '').trim()) return E.push(`${n}: ID number is missing`); if (p.idType !== 'passport' && !/^784-\d{4}-\d{7}-\d$/.test(fmtId(p.id))) E.push(`${n}: Emirates ID must be 15 digits starting with 784`); };
  if (en && !spc) need(cleanEn(S.coEn), 'Company name in English is missing'); else need(cleanCo(S.co), 'Company name is missing');
  if (en && spc) need(cleanEn(S.coEn), 'Company name in English is missing');
  if (S.mode === 'poa') {
    need(S.lic, 'Licence number is missing'); const q = S.poa; need(q.name, 'Signatory: name is missing'); need(q.nat, 'Signatory: nationality is missing'); idOk(q, 'Signatory');
    if (q.other) { need(q.oName, 'Other partner: name is missing'); need(q.oNat, 'Other partner: nationality is missing'); idOk({ id: q.oId }, 'Other partner'); need(q.oPoa, 'Other partner: power of attorney number is missing'); }
    q.agents.forEach((a, i) => { need(a.name, `Agent ${i + 1}: name is missing`); need(a.nat, `Agent ${i + 1}: nationality is missing`); idOk(a, `Agent ${i + 1}`); }); if (!q.agents.length) E.push('Add at least one agent');
    return { E, W };
  }
  const amend = S.mode === 'amend', conv = S.mode === 'toSPC' || S.mode === 'toLLC';
  if (amend && !Object.keys(A).some(k => A[k] && !(spc && k === 'profit'))) { E.push('Tick at least one change'); return { E, W }; }
  if (amend || conv || S.mode === 'cancel') need(S.lic, 'Licence number is missing');
  if (amend || conv || S.mode === 'old') need(S.moa, 'Contract (MOA) number is missing');
  if ((amend || S.mode === 'toSPC') && S.dateMode !== 'notary' && !isoDate(S.date)) E.push('Letter date is missing');
  if (amend && A.name) { need(cleanCo(S.newName), 'New trade name is missing'); if (cleanCo(S.newName) && cleanCo(S.newName) === cleanCo(S.co)) E.push('The new trade name is the same as the current one'); }
  if (((amend && A.act) || !(amend || S.mode === 'cancel')) && (en && !spc ? !actsEn(S)[0] : !acts(S)[0])) E.push('Add at least one activity');
  if (en && spc && (!actsEn(S)[0] || actsEn(S).length !== acts(S).length)) E.push('Activities: give the same number in Arabic and in English');
  const ps = people(S), nEn = en;
  ps.forEach(p => {
    const n = spc && amend ? (p.i ? 'New owner' : 'Current owner') : spc ? 'Owner' : `Partner ${p.i + 1}`;
    if (!(en && !spc)) { need(p.name, `${n}: name is missing`); if (p.kind !== 'company') need(p.nat, `${n}: nationality is missing`); if (p.name && !AR.test(p.name)) W.push(`${n}: the name is not in Arabic letters`); }
    if (nEn) { need(p.nameEn, `${n}: English name is missing`); need(p.natEn, `${n}: English nationality is missing`); if (p.kind === 'company') E.push(`${n}: a company as partner is only covered in the Arabic contract`); if (spc) need(p.pass, `${n}: passport number is missing`); }
    if (p.kind === 'company') { need(p.place, `${n}: country of registration is missing`); need(p.rep, `${n}: representative's name is missing`); need(p.lic, `${n}: licence number is missing`); if (p.repBy !== 'manager') { need(p.poa, `${n}: power of attorney number is missing`); need(p.poaFrom, `${n}: who issued the power of attorney is missing`); } }
    idOk(en && spc ? { ...p, idType: 'eid' } : p, n);
  });
  const ids = ps.map(p => p.kind === 'company' ? '' : p.id).filter(Boolean); if (new Set(ids).size < ids.length) E.push('Two partners have the same ID number');
  if (!spc && !conv && ps.length < 2) E.push('An LLC needs at least two partners');
  if (conv && ps.length < 2) E.push('Add the other partner');
  const caps = (amend && A.shares) || !(amend || S.mode === 'cancel');
  if (caps) {
    const c = num(S.cap), v = num(S.sval);
    if (!(c > 0)) E.push('Capital is missing'); if (!(v > 0)) E.push('Value of one share is missing');
    if (c > 0 && v > 0 && !Number.isInteger(c / v)) E.push('Capital does not divide into whole shares of that value');
    if (!spc || conv) {
      const sum = k => ps.reduce((t, p) => t + p[k], 0);
      if (ps.some(p => !isFinite(p.a))) E.push('Fill in the share % for every partner'); else if (!near(sum('a'), 100)) E.push(`Shares add up to ${fmt(sum('a'))}%, not 100%`);
      if ((amend || S.mode === 'toSPC')) { if (ps.some(p => !isFinite(p.b))) E.push('Fill in the current share % for every partner (0 for a new partner)'); else if (!near(sum('b'), 100)) E.push(`Current shares add up to ${fmt(sum('b'))}%, not 100%`); else if (amend && ps.every(p => near(p.a, p.b))) E.push('No shares change hands: the before and after figures are the same'); }
      if (ps.some(p => p.a === 0 && p.b === 0)) E.push('One partner has 0% before and after: remove them');
      if (c > 0 && v > 0 && ps.every(p => isFinite(p.a)) && ps.some(p => { const s = c / v * p.a / 100; return Math.abs(s - Math.round(s)) > 1e-6; })) E.push('A partner would hold a fraction of a share: adjust the % or the share value');
      const h = ps.filter(p => p.a > 0).length;
      if (h === 1 && S.mode === 'amend') E.push('SWITCH_SPC'); if (h === 1 && ['new', 'old', 'toLLC'].includes(S.mode)) E.push('An LLC needs at least two partners with shares');
      if (S.mode === 'toSPC' && !ps.some(p => p.b > 0 && p.a === 0)) E.push('Choose who becomes the sole owner');
    }
  }
  const needM = amend ? A.mgr || A.powers || A.shares : S.mode !== 'cancel', M = managersOf(S, ps);
  if (needM) {
    if (!M.own.length && !M.ext.length && !(en && spc)) E.push('Choose or add at least one manager');
    M.ext.forEach((m, i) => { const n = `Outside manager ${i + 1}`; if (en) { need(m.nameEn, `${n}: English name is missing`); need(m.natEn, `${n}: English nationality is missing`); } else { need(m.name, `${n}: name is missing`); need(m.nat, `${n}: nationality is missing`); } idOk(m, n); });
    if (amend && !A.powers) W.push('This letter restates the whole management article. If the manager already has borrowing powers, tick “Manager’s powers” too, or they will be left out.');
    if (en && spc && M.ext.length) E.push('The bilingual contract has the owner as manager: remove the outside manager or use Arabic');
  }
  if (!spc && ((amend && (A.profit || A.shares)) || ['new', 'old', 'toLLC'].includes(S.mode))) { const h = ps.filter(p => p.a > 0), t = h.reduce((x, p) => x + p.pr, 0); if ((amend && A.profit) || S.profitDiff) { if (!isFinite(t)) E.push('Fill in the profit % for every partner'); else if (!near(t, 100)) E.push(`Profit shares add up to ${fmt(t)}%, not 100%`); } }
  if (amend) {
    const k = ['name', 'act', 'shares', 'mgr', 'powers', 'fy', 'profit'].filter(q => A[q] && !(spc && q === 'profit')).join('+');
    const known = spc ? ['shares', 'name+shares', 'name+act+shares', 'act+mgr'] : ['name', 'act', 'name+act', 'shares', 'name+act+shares', 'mgr', 'powers', 'shares+powers', 'fy', 'profit'];
    if (!known.includes(k)) W.push('New combination: none of your past letters made these changes together. Read the whole letter before anyone signs.');
  }
  return { E, W };
}

/* ---------- output ---------- */
const TITLES = { name: 'Trade Name', act: 'Activity', shares: 'Shares', mgr: 'Manager', powers: 'Powers', fy: 'Financial Year', profit: 'Profit' };
function fileName(S, draft) {
  const co = S.mode === 'new' && S.lang === 'en' ? cleanEn(S.coEn) || cleanCo(S.co) : cleanCo(S.co);
  const k = { new: S.type === 'SPC' ? 'New Single Person LLC' : 'New LLC', cancel: 'Cancellation', poa: 'Power of Attorney', old: 'Update to New Law', toLLC: 'Convert to LLC', toSPC: 'Convert to Single Person' }[S.mode] || 'Amendment ' + Object.keys(TITLES).filter(q => S.am[q] && !(S.type === 'SPC' && q === 'profit')).map(q => q === 'shares' && S.type === 'SPC' ? 'Owner' : TITLES[q]).join(' + ');
  return `${draft ? 'DRAFT - ' : ''}${k} - ${co || 'company'}`.replace(/[\\\/:*?"<>|\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) + '.docx';
}
const build = S => S.mode === 'new' && S.type === 'SPC' && S.lang === 'en' ? make(S) : tidy(make(S));
function make(S) {
  switch (S.mode) {
    case 'amend': return amendment(S);
    case 'new': return S.type === 'SPC' ? (S.lang === 'en' ? bilingual(S) : single(S, 5)) : (S.lang === 'en' ? english(S) : contract(S, 1));
    case 'toLLC': return contract(S, 8);
    case 'toSPC': return single(S, 9);
    case 'old': return contract(S, 29);
    case 'cancel': return cancel(S);
    case 'poa': return poa(S);
  }
}
const CRC = (() => { const t = new Uint32Array(256); for (let i = 0; i < 256; i++) { let c = i; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[i] = c >>> 0; } return b => { let c = ~0; for (let i = 0; i < b.length; i++) c = t[(c ^ b[i]) & 255] ^ (c >>> 8); return ~c >>> 0; }; })();
function docx(D) {
  const xml = D.pre + D.blocks.join('') + D.post, left = xml.match(/\{\{\w+\}\}/); if (left) throw new Error('unfilled field ' + left[0]);
  const parts = { ...D.parts, 'word/document.xml': xml }, te = new TextEncoder(), L = [], C = []; let off = 0;
  for (const k in parts) {
    const nb = te.encode(k), d = te.encode(parts[k]), c = CRC(d), h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint16(12, 0x5a21, true); h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, nb.length, true);
    const e = new DataView(new ArrayBuffer(46)); e.setUint32(0, 0x02014b50, true); e.setUint16(4, 20, true); e.setUint16(6, 20, true); e.setUint16(8, 0x800, true); e.setUint16(14, 0x5a21, true); e.setUint32(16, c, true); e.setUint32(20, d.length, true); e.setUint32(24, d.length, true); e.setUint16(28, nb.length, true); e.setUint32(42, off, true);
    L.push(new Uint8Array(h.buffer), nb, d); C.push(new Uint8Array(e.buffer), nb); off += 30 + nb.length + d.length;
  }
  const cs = C.reduce((a, x) => a + x.length, 0), n = Object.keys(parts).length, z = new DataView(new ArrayBuffer(22));
  z.setUint32(0, 0x06054b50, true); z.setUint16(8, n, true); z.setUint16(10, n, true); z.setUint32(12, cs, true); z.setUint32(16, off, true);
  const out = new Uint8Array(off + cs + 22); let o = 0; for (const x of [...L, ...C, new Uint8Array(z.buffer)]) { out.set(x, o); o += x.length; } return out;
}
function html(D) { // plain preview of the same content
  const nx = D.parts['word/numbering.xml'] || '', cnt = {}, ab = {}; for (const m of nx.matchAll(/<w:abstractNum [\s\S]*?<\/w:abstractNum>/g)) ab[m[0].match(/abstractNumId="(\d+)"/)[1]] = (m[0].match(/numFmt w:val="(\w+)"/) || [])[1];
  const nf = {}; for (const m of nx.matchAll(/<w:num [^>]*w:numId="(\d+)"[^>]*>[\s\S]*?abstractNumId w:val="(\d+)"/g)) nf[m[1]] = ab[m[2]];
  const AL = 'أبتثجحخدذرزس';
  const para = p => {
    const pp = pPr(p), rt = /<w:bidi\/>/.test(pp), jc = (pp.match(/<w:jc w:val="(\w+)"/) || [])[1], id = (pp.match(/<w:numId w:val="(\d+)"/) || [])[1]; let mk = '';
    if (id && id !== '0') { cnt[id] = (cnt[id] || 0) + 1; const f = nf[id]; mk = f === 'decimal' ? cnt[id] + '. ' : f === 'arabicAlpha' ? (AL[cnt[id] - 1] || '•') + '. ' : '• '; }
    const body = [...p.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, '').matchAll(/<w:r[ >][\s\S]*?<\/w:r>/g)].map(m => { const r = m[0], pr = (r.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [''])[0]; let t = [...r.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(tab|br|noBreakHyphen)[^>]*\/>/g)].map(a => a[2] === 'noBreakHyphen' ? '-' : a[2] === 'br' ? '<br>' : a[2] ? ' &emsp;' : a[1]).join(''); if (!t) return ''; if (rt && !/<w:rtl\/>/.test(pr)) t = `<bdi dir="ltr">${t}</bdi>`; if (/highlight/.test(pr)) t = `<mark>${t}</mark>`; if (/<w:u w:val="single"/.test(pr)) t = `<u>${t}</u>`; if (/<w:b\/>/.test(pr)) t = `<b>${t}</b>`; return t; }).join('');
    return `<p dir="${rt ? 'rtl' : 'ltr'}"${jc === 'center' ? ' class="c"' : id ? ' class="li"' : ''}>${mk}${body || '&nbsp;'}</p>`;
  };
  const block = x => { if (!/^<w:tbl>/.test(x)) return para(x); const sig = !/tblBorders|tblStyle/.test(x); return `<table dir="${/bidiVisual/.test(x) ? 'rtl' : 'ltr'}"${sig ? ' class="sig"' : ''}>` + rows(x).rows.map(r => '<tr>' + (r.match(/<w:tc>[\s\S]*?<\/w:tc>/g) || []).map(c => { const g = (c.match(/gridSpan w:val="(\d+)"/) || [])[1]; return `<td${g ? ` colspan="${g}"` : ''}>${split(c.slice(6, -7)).map(para).join('')}</td>`; }).join('') + '</tr>').join('') + '</table>'; };
  return D.blocks.map(b => split(b).map(block).join('')).join('');
}
const blankPerson = () => ({ kind: 'person', idType: 'eid', repBy: 'poa' });
const blank = () => ({ mode: 'amend', type: 'LLC', lang: 'ar', suffix: 'ش.ش.و', am: {}, actKind: 'add', mgrKind: 'replace', fyStart: '0', dateMode: 'date', date: '', co: '', acts: ['', ''], actsEn: ['', ''], people: [blankPerson(), blankPerson()], ext: [], owner: 1, art: { LLC: {}, SPC: {} }, poa: { agents: [{}] } });
G.LLC = { build, check, docx, html, fileName, blank, blankPerson, arWords, enWords, num, fmt, fmtId, cleanCo, people, ARTS, MONTHS, text };
})(typeof globalThis !== 'undefined' ? globalThis : window);
