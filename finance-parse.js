// finance-parse.js — turns the school's Excel workbook into a clean data model.
// Pure functions (no DOM, no network). Used by dashboard.html in the browser and tested in Node.

const MAX_COLS = 30; // the payment-log sheet is declared A1:XEZ963; never read thousands of empty columns

export const norm = s => String(s ?? '').replace(/[\u200e\u200f\u00a0]/g, ' ').replace(/\s+/g, ' ').trim();
const isDash = v => /^'?-{3,}/.test(norm(v));
const low = s => norm(s).replace(/[()$]/g, '').replace(/\s+/g, '');

export function num(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (typeof v === 'string') {
    const t = v.replace(/[,\s$]/g, '');
    if (/^-?\d+(\.\d+)?$/.test(t)) return parseFloat(t);
  }
  return null;
}

function mkDate(y, m, d) {
  if (m > 12 && d <= 12) [m, d] = [d, m];
  if (y < 2000 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  return new Date(Date.UTC(y, m - 1, d));
}
export function parseDate(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number' && v > 36000 && v < 60000) return new Date(Math.round((v - 25569) * 86400000));
  if (typeof v !== 'string') return null;
  const t = v.replace(/[\u200e\u200f]/g, '');
  let m = t.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return mkDate(+m[1], +m[2], +m[3]);
  m = t.match(/(\d{1,2})\D+(\d{1,2})\D+(\d{4})/);
  if (m) return mkDate(+m[3], +m[2], +m[1]);
  return null;
}
const ym = d => d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0');

// ---------- sheet helpers ----------
function grid(XLSX, ws) {
  const ref = ws['!ref'];
  if (!ref) return [];
  const r = XLSX.utils.decode_range(ref);
  if (r.e.c > MAX_COLS - 1) r.e.c = MAX_COLS - 1;
  ws['!ref'] = XLSX.utils.encode_range(r);
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
}
function findSheet(wb, ...keys) {
  return wb.SheetNames.find(n => {
    const t = norm(n);
    return keys.every(k => t.includes(k)) && !t.includes('ايصال');
  });
}
function headerIndex(rows, test) {
  for (let i = 0; i < Math.min(rows.length, 15); i++) if (rows[i] && rows[i].some(c => c != null && test(low(c)))) return i;
  return -1;
}
function cols(header) {
  const h = header.map(low);
  const find = (...kw) => h.findIndex(x => kw.some(k => x.includes(k)));
  const all = (re) => h.map((x, i) => re.test(x) ? i : -1).filter(i => i >= 0);
  return { h, find, all };
}
const cell = (row, i) => (i >= 0 && row ? row[i] : null);
const text = v => (v == null ? '' : norm(v));
const yes = v => /^(yes|y|نعم|✓|true|1)$/i.test(norm(v));

// ---------- private students ----------
function parsePrivate(XLSX, wb) {
  const name = findSheet(wb, 'بيانات', 'الطلاب');
  if (!name) return { sheet: null, rows: [] };
  const rows = grid(XLSX, wb.Sheets[name]);
  const hi = headerIndex(rows, x => x.includes('اسمالطالب'));
  if (hi < 0) return { sheet: name, rows: [] };
  const c = cols(rows[hi]);
  const I = {
    file: c.find('رقمالملف'), name: c.find('اسمالطالب'), parent: c.find('ولي'), grade: c.find('الصف'),
    fee: c.find('الرسومالكاملة', 'الرسوم'), rem: c.find('المتبقي'), phone: c.find('هاتف'),
    reg: c.find('تاريخالتسجيل'), notes: c.find('ملاحظات'),
  };
  const pays = c.all(/^دفعة\d/);
  const meths = c.all(/^طريقةالدفع\d/);
  const out = [];
  for (let r = hi + 1; r < rows.length; r++) {
    const row = rows[r];
    const nm = text(cell(row, I.name));
    if (!nm || isDash(nm)) continue;
    const fee = num(cell(row, I.fee));
    const payments = pays.map(i => num(cell(row, i)) ?? 0);
    const paid = payments.reduce((a, b) => a + b, 0);
    const remaining = fee != null ? fee - paid : null;
    let status = 'nofee';
    if (fee != null && fee > 0) status = paid >= fee ? 'paid' : paid > 0 ? 'partial' : 'unpaid';
    out.push({
      cat: 'private', row: r + 1, fileNo: text(cell(row, I.file)), name: nm, parent: text(cell(row, I.parent)),
      grade: text(cell(row, I.grade)), group: 'طلاب خاص', fee, payments, paid, remaining, status,
      excelRemaining: num(cell(row, I.rem)), phone: text(cell(row, I.phone)),
      reg: parseDate(cell(row, I.reg)), notes: text(cell(row, I.notes)),
      methods: meths.map(i => text(cell(row, i))).filter(Boolean),
    });
  }
  return { sheet: name, rows: out };
}

// ---------- company + attache ----------
function parseSponsored(XLSX, wb, kind) {
  const name = kind === 'company' ? findSheet(wb, 'طلاب', 'الشركات') : findSheet(wb, 'طلاب', 'الملحقية');
  if (!name) return { sheet: null, rows: [] };
  const rows = grid(XLSX, wb.Sheets[name]);
  const hi = headerIndex(rows, x => x.includes('اسمالطالب'));
  if (hi < 0) return { sheet: name, rows: [] };
  const c = cols(rows[hi]);
  const I = {
    file: c.find('ر.م', 'رقمالملف'), name: c.find('اسمالطالب'), parent: c.find('ولي'), grade: c.find('الصف'),
    group: c.find('اسمالشركة'), phone: c.find('هاتف'), reg: c.find('تاريخالتسجيل'), notes: c.find('ملاحظات'),
    fee: c.find('الرسوم', 'الرسمالسنوي', 'القسط'), delegate: c.find('الموفد'),
  };
  const supports = c.all(/(رسالة|رسائل)الدعم/);
  const pays = c.all(/^دفعسمستر\d/);
  const out = [];
  for (let r = hi + 1; r < rows.length; r++) {
    const row = rows[r];
    const nm = text(cell(row, I.name));
    if (!nm || isDash(nm)) continue;
    const payVals = pays.map(i => cell(row, i));
    const paid = payVals.reduce((a, v) => a + (num(v) ?? 0), 0);
    const fee = num(cell(row, I.fee));
    out.push({
      cat: kind, row: r + 1, fileNo: text(cell(row, I.file)), name: nm, parent: text(cell(row, I.parent)),
      grade: text(cell(row, I.grade)), group: text(cell(row, I.group)) || '—',
      support: supports.length ? supports.some(i => yes(cell(row, i))) : false,
      phone: text(cell(row, I.phone)), reg: parseDate(cell(row, I.reg)), notes: text(cell(row, I.notes)),
      delegate: text(cell(row, I.delegate)),
      fee, paid, remaining: fee != null ? fee - paid : null,
      payMarks: payVals.map(v => (v == null ? '' : text(v))),
      status: fee == null ? 'nofee' : paid >= fee && fee > 0 ? 'paid' : paid > 0 ? 'partial' : 'unpaid',
    });
  }
  return { sheet: name, rows: out, hasFeeColumn: I.fee >= 0 };
}

// ---------- previous debts ----------
function parseDebts(XLSX, wb) {
  const name = findSheet(wb, 'الديون');
  if (!name) return { sheet: null, rows: [], sheetTotal: null };
  const rows = grid(XLSX, wb.Sheets[name]);
  const hi = headerIndex(rows, x => x.includes('اسمالمدين'));
  if (hi < 0) return { sheet: name, rows: [], sheetTotal: null };
  const c = cols(rows[hi]);
  const I = {
    name: c.find('اسمالمدين'), year: c.find('السنةالدراسية'), fees: c.find('رسومدراسية'), old: c.find('سنينقديمة'),
    transport: c.find('مواصلات'), paid: c.find('المدفوع'), date: c.find('التاريخ'), total: c.find('إجماليالدين'),
    type: c.find('نوعالدين'), verify: c.find('حالةالتحقق'), notes: c.find('ملاحظات'), last: c.find('تاريخآخرتواصل'),
  };
  // the "مواصلات" header can also match another column; prefer exact '($)' transport column
  const out = []; let year = '—', sheetTotal = null;
  for (let r = hi + 1; r < rows.length; r++) {
    const row = rows[r];
    const a = text(cell(row, I.name));
    if (!a) continue;
    if (a.startsWith('◀')) { const m = a.match(/(\d{2})\s*-\s*(\d{2})/); year = m ? `${m[1]}-${m[2]}` : a.replace('◀', '').trim(); continue; }
    if (/^(ال)?مجموع/.test(a)) continue; // per-year subtotal row, not a debtor
    if (a.includes('الإجمالي') || a.includes('الاجمالي')) { sheetTotal = num(cell(row, I.total)); continue; }
    const f = num(cell(row, I.fees)), o = num(cell(row, I.old)), t = num(cell(row, I.transport)), p = num(cell(row, I.paid));
    const computed = (f || 0) + (o || 0) + (t || 0) - (p || 0);
    const given = num(cell(row, I.total));
    const big = (t || 0) > 100000 || (f || 0) > 100000 || (o || 0) > 100000;
    if ((given == null || given === 0) && computed === 0 && !p) continue; // empty placeholder row of a year section
    out.push({
      row: r + 1, name: a, year: text(cell(row, I.year)) || year, fees: f, old: o, transport: t, paid: p,
      total: given ?? (big ? 0 : computed), computed, hasComponents: f != null || o != null || t != null,
      type: text(cell(row, I.type)), verify: text(cell(row, I.verify)), notes: text(cell(row, I.notes)),
      lastContact: text(cell(row, I.last)),
      mismatch: given != null && (f != null || o != null || t != null) && Math.abs(given - computed) > 0.5,
      outlier: (t || 0) > 100000 || (f || 0) > 100000 || (given || 0) > 100000,
    });
  }
  return { sheet: name, rows: out, sheetTotal };
}

// ---------- payment log ----------
function parseLog(XLSX, wb) {
  const name = findSheet(wb, 'سجل', 'الدفعات');
  if (!name) return { sheet: null, rows: [] };
  const rows = grid(XLSX, wb.Sheets[name]);
  const hi = headerIndex(rows, x => x.includes('التاريخ'));
  if (hi < 0) return { sheet: name, rows: [] };
  const c = cols(rows[hi]);
  const I = {
    date: c.find('التاريخ'), file: c.find('رقمالملف'), name: c.find('اسمالطالب'), parent: c.find('ولي'),
    grade: c.find('الصف'), amount: c.find('المدفوع'), method: c.find('طريقةالدفع'), receipt: c.find('رقمالإيصال', 'رقمالايصال'),
    tl: c.find('بالليرة'), notes: c.find('ملاحظات'),
  };
  const out = [];
  for (let r = hi + 1; r < rows.length; r++) {
    const row = rows[r];
    const amount = num(cell(row, I.amount));
    const nm = text(cell(row, I.name));
    if (amount == null && !nm) continue;
    const method = text(cell(row, I.method));
    const date = parseDate(cell(row, I.date)) || parseDate(method);
    out.push({
      row: r + 1, date, fileNo: text(cell(row, I.file)), name: nm, parent: text(cell(row, I.parent)),
      grade: text(cell(row, I.grade)), amount: amount ?? 0, method, receipt: text(cell(row, I.receipt)),
      tl: num(cell(row, I.tl)), notes: text(cell(row, I.notes)),
    });
  }
  return { sheet: name, rows: out };
}

// ---------- main ----------
export function parseWorkbook(XLSX, wb) {
  const priv = parsePrivate(XLSX, wb);
  const comp = parseSponsored(XLSX, wb, 'company');
  const att = parseSponsored(XLSX, wb, 'attache');
  const debts = parseDebts(XLSX, wb);
  const log = parseLog(XLSX, wb);

  const sum = (a, f) => a.reduce((s, x) => s + (f(x) || 0), 0);
  const withFee = priv.rows.filter(s => s.fee != null && s.fee > 0);
  const P = {
    count: priv.rows.length,
    fees: sum(withFee, s => s.fee),
    paid: sum(priv.rows, s => s.paid),
    paidOnFeeRows: sum(withFee, s => s.paid),
    remaining: sum(withFee, s => Math.max(s.remaining, 0)),
    overpaid: sum(withFee, s => Math.max(-s.remaining, 0)),
    status: { paid: 0, partial: 0, unpaid: 0, nofee: 0 },
  };
  priv.rows.forEach(s => P.status[s.status]++);
  P.rate = P.fees ? Math.min(P.paidOnFeeRows / P.fees, 1) : 0;

  const groupBy = (rows) => {
    const m = new Map();
    rows.forEach(s => {
      const g = m.get(s.group) || { name: s.group, count: 0, support: 0, fees: 0, feeRows: 0, paid: 0 };
      g.count++; if (s.support) g.support++;
      if (s.fee != null) { g.fees += s.fee; g.feeRows++; }
      g.paid += s.paid || 0;
      m.set(s.group, g);
    });
    return [...m.values()].map(g => ({ ...g, remaining: g.feeRows ? Math.max(g.fees - g.paid, 0) : null })).sort((a, b) => b.count - a.count);
  };
  const C = { count: comp.rows.length, groups: groupBy(comp.rows), hasFeeColumn: comp.hasFeeColumn };
  const A = { count: att.rows.length, groups: groupBy(att.rows), hasFeeColumn: att.hasFeeColumn };

  const D = { count: debts.rows.length, total: sum(debts.rows, d => d.total), sheetTotal: debts.sheetTotal, byYear: [], byType: [] };
  const ym2 = new Map(), tm = new Map();
  debts.rows.forEach(d => {
    const y = ym2.get(d.year) || { year: d.year, count: 0, total: 0 }; y.count++; y.total += d.total; ym2.set(d.year, y);
    const k = d.type || 'غير محدد'; const t = tm.get(k) || { type: k, count: 0, total: 0 }; t.count++; t.total += d.total; tm.set(k, t);
  });
  D.byYear = [...ym2.values()]; D.byType = [...tm.values()].sort((a, b) => b.total - a.total);

  const L = { count: log.rows.length, total: sum(log.rows, l => l.amount), byMonth: [] };
  const mm = new Map();
  log.rows.forEach(l => { if (l.date) { const k = ym(l.date); mm.set(k, (mm.get(k) || 0) + l.amount); } });
  L.byMonth = [...mm.entries()].sort().map(([month, total]) => ({ month, total }));
  L.undated = log.rows.filter(l => !l.date).length;
  L.latest = [...log.rows].filter(l => l.date).sort((a, b) => b.date - a.date).slice(0, 40);

  // ---------- data checks (so you can fix Excel at the exact row) ----------
  const checks = [];
  const add = (level, sheet, title, items, detail) => { if (items.length) checks.push({ level, sheet, title, count: items.length, rows: items.slice(0, 60), detail }); };
  add('warn', priv.sheet, 'طلاب بدون رسوم محددة (لا تدخل في الإجمالي)', priv.rows.filter(s => s.fee == null).map(s => s.row));
  add('warn', priv.sheet, 'المدفوع أكبر من الرسوم', priv.rows.filter(s => s.fee != null && s.remaining < -0.5).map(s => s.row));
  add('info', priv.sheet, 'عمود «المتبقي» في Excel فارغ أو يختلف عن الحساب (اللوحة تحسبه بنفسها)',
    priv.rows.filter(s => s.fee != null && (s.excelRemaining == null || Math.abs(s.excelRemaining - s.remaining) > 0.5)).map(s => s.row));
  const seen = new Map(), dupRows = [];
  [...priv.rows, ...comp.rows, ...att.rows].forEach(s => {
    if (!s.fileNo || !/^\d+$/.test(s.fileNo)) return;
    if (seen.has(s.fileNo)) { dupRows.push(`${s.row}`); } else seen.set(s.fileNo, s.row);
  });
  add('warn', 'كل الأوراق', 'رقم ملف مكرر بين الطلاب', dupRows, 'رقم الملف نفسه ظهر أكثر من مرة');
  add('warn', debts.sheet, 'إجمالي الدين لا يساوي مجموع الرسوم + السنوات القديمة + المواصلات − المدفوع', debts.rows.filter(d => d.mismatch).map(d => d.row));
  add('warn', debts.sheet, 'مبالغ كبيرة جداً (أكثر من 100,000) — تحقق إن كانت بالليرة أو خطأ إدخال', debts.rows.filter(d => d.outlier).map(d => d.row));
  if (debts.sheetTotal != null && Math.abs(D.total - debts.sheetTotal) > 0.5)
    add('info', debts.sheet, `مجموع الديون في اللوحة (${Math.round(D.total).toLocaleString('en')}) يختلف عن الإجمالي في الورقة (${Math.round(debts.sheetTotal).toLocaleString('en')})`, ['—']);
  if (comp.rows.length && !comp.hasFeeColumn)
    add('info', comp.sheet, 'لا يوجد عمود «الرسوم» لطلاب الشركات — أضف عموداً بهذا الاسم لتظهر الإجماليات المالية', ['—']);
  if (att.rows.length && !att.hasFeeColumn)
    add('info', att.sheet, 'لا يوجد عمود «الرسوم» لطلاب الملحقية', ['—']);
  if (L.count && Math.abs(L.total - P.paid) > 1)
    add('info', log.sheet, `مجموع سجل الدفعات (${Math.round(L.total).toLocaleString('en')}) يختلف عن مجموع المدفوع في ورقة الطلاب الخاص (${Math.round(P.paid).toLocaleString('en')})`, ['—'], 'قد يشمل السجل دفعات الشركات أو لا يكون محدّثاً');
  add('info', log.sheet, 'دفعات في السجل بدون تاريخ مفهوم', log.rows.filter(l => !l.date).map(l => l.row));

  return {
    sheets: { private: priv.sheet, company: comp.sheet, attache: att.sheet, debts: debts.sheet, log: log.sheet },
    students: [...priv.rows, ...comp.rows, ...att.rows],
    debts: debts.rows, log: log.rows,
    totals: { private: P, company: C, attache: A, debts: D, log: L, students: priv.rows.length + comp.rows.length + att.rows.length },
    checks,
  };
}
