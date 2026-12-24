// สร้างรายงานสรุปงานสะท้อนแสง (สีตีเส้น RL/Qd) เป็น Excel และ PDF จากจุดที่บันทึกแล้วของโครงการ
(function (root) {
  const LIB = { ExcelJS: 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js', jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@4.2.1/dist/jspdf.umd.min.js' }, wait = {};
  const LOGO = 'icons/logo.png', FONT = 'https://fonts.googleapis.com/css2?family=Sarabun:wght@400;700&display=swap';
  const lib = n => root[n] ? Promise.resolve(root[n]) : wait[n] ??= new Promise((ok, no) => { const s = document.createElement('script'); s.src = LIB[n]; s.onload = () => ok(root[n]); s.onerror = () => { delete wait[n]; s.remove(); no(new Error('โหลดตัวสร้างไฟล์ไม่ได้ ตรวจอินเทอร์เน็ตแล้วลองใหม่')); }; document.head.append(s); });
  let css = null;
  const fonts = async () => {
    css ??= new Promise(ok => { const l = document.createElement('link'); l.rel = 'stylesheet'; l.href = FONT; l.onload = ok; l.onerror = () => { css = null; l.remove(); ok(); }; document.head.append(l); setTimeout(ok, 6000); });
    await css; await Promise.all(['400 20px Sarabun', '700 20px Sarabun'].map(f => document.fonts.load(f, 'กม.RL 12'))).catch(() => {});
  };
  const logo = () => new Promise(ok => { const i = new Image(); i.crossOrigin = 'anonymous'; i.onload = () => { try { const [c, g] = canvas(i.width, i.height, true); g.drawImage(i, 0, 0); c.toDataURL(); ok({ i, url: c.toDataURL('image/png') }); } catch (e) { ok(null); } }; i.onerror = () => ok(null); i.src = LOGO; });
  const canvas = (w, h, clear) => { const c = document.createElement('canvas'); c.width = w; c.height = h; const g = c.getContext('2d'); if (!clear) { g.fillStyle = '#fff'; g.fillRect(0, 0, w, h); } return [c, g]; };

  const MON = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  const day = s => { const m = String(s || '').match(/^(\d{4})-(\d\d)-(\d\d)/); return m ? `${+m[3]} ${MON[m[2] - 1]} ${+m[1] + 543}` : String(s || ''); };
  const num = v => v === '' || v == null || !isFinite(Number(v)) ? null : Number(v), has = v => v !== '' && v != null;
  const dp = v => Math.abs(v * 10 - Math.round(v * 10)) < 1e-7 ? 1 : 2; // ค่าที่วัดแสดงครบทุกตำแหน่ง ไม่ปัดจนดูเหมือนผ่านเกณฑ์
  const val = v => v === null ? '–' : v.toFixed(dp(v)), avg1 = v => v === null ? '–' : (Math.round(v * 10 + 1e-7) / 10).toFixed(1), pct = (a, b) => b ? (Math.round(a / b * 1000 + 1e-7) / 10).toFixed(1) + '%' : '–';
  const side = s => s === 'LT' ? 'ซ้ายทาง' : s === 'RT' ? 'ขวาทาง' : 'ไม่ระบุฝั่ง', color = s => String(s).replace(/\s*\(.*\)$/, ''), short = s => String(s).replace('ระยะประกัน', 'ประกัน');
  const stat = (P, k) => { const v = P.map(p => p[k]).filter(x => x !== null); return { n: v.length, avg: v.length ? v.reduce((a, b) => a + b, 0) / v.length : null, min: v.length ? Math.min(...v) : null, max: v.length ? Math.max(...v) : null }; };
  const row = (name, P, sub, sd) => ({ name, sub, sd, n: P.length, rl: stat(P, 'rl'), qd: stat(P, 'qd'), pass: P.filter(p => p.res === 'ผ่าน').length, fail: P.filter(p => p.res === 'ไม่ผ่าน').length });

  /** รวมข้อมูลรายงาน: o = { proj, meas, crits, evaluate, km, opt, today, drafts } */
  function build(o) {
    const lim = (sub, ind) => { const hit = s => o.crits.find(c => c.topic === 'RL' && c.ind === ind && c.sub === s), c = hit(sub) || hit('ทั้งหมด'); return c && has(c.val) && isFinite(Number(c.val)) && /^(>=|≥)$/.test(c.op) ? { v: Number(c.val), src: c.src || '' } : null; };
    const P = o.meas.filter(m => m.topic === 'RL').sort((a, b) => (Number(a.point) || 0) - (Number(b.point) || 0)).map((m, i) => { const e = o.evaluate(m, o.crits, o.proj);
      return { no: i + 1, app: m.point, date: m.date, time: m.time || '', side: m.side, sub: m.sub, km: o.km(m.kmFrom), lat: num(m.lat), lng: num(m.lng), rl: num(m.v1), qd: num(m.v2), temp: num(m.temp), rh: num(m.rh), reads: m.reads || '', by: m.by || '', photo: m.photo || '', line: m.linePhoto || '', note: m.note || '', res: e.result, old: m.result }; });
    const subs = [...new Set(P.map(p => p.sub))].sort((a, b) => a < b ? -1 : 1).sort((a, b) => a.includes('ขาว') === b.includes('ขาว') ? 0 : a.includes('ขาว') ? -1 : 1);
    const mixed = new Set(subs.map(s => (s.match(/\((.*)\)/) || [])[1])).size > 1, crit = subs.map(s => ({ sub: s, rl: lim(s, 'RL'), qd: lim(s, 'Qd') })), rows = [];
    for (const s of subs) { const Q = P.filter(p => p.sub === s), sd = [...new Set(Q.map(p => p.side || ''))].sort(); sd.push(...sd.splice(0, sd[0] === '' ? 1 : 0)); // ไม่ระบุฝั่งไว้ท้าย
      if (sd.length > 1 || sd[0]) sd.forEach(x => rows.push(row((mixed ? short(s) : color(s)) + ' ' + side(x), Q.filter(p => (p.side || '') === x), s, x))); rows.push({ ...row('รวม' + s, Q, s), total: true }); }
    const dates = [...new Set(P.map(p => p.date).filter(Boolean))].sort(), all = row('รวมทั้งหมด', P), other = all.n - all.pass - all.fail, diff = P.filter(p => p.old && p.old !== p.res).length, src = [...new Set(crit.flatMap(c => [c.rl, c.qd]).filter(Boolean).map(c => c.src.replace(/\s*ข้อ\s*[\d.]+\s*$/, '').trim()).filter(Boolean))];
    const notes = ['จุดหนึ่งผ่านเมื่อค่าเฉลี่ยของจุดนั้น (X̄) ไม่ต่ำกว่าเกณฑ์ทั้ง RL และ Qd', ...src.map(s => 'เกณฑ์อ้างอิง: ' + s)];
    if (P.some(p => Number(p.app) !== p.no)) notes.push('เลขจุดในรายงานเรียงต่อเนื่องใหม่เพราะมีจุดที่ถูกลบ เลขเดิมในแอปอยู่ในไฟล์ Excel แผ่นรายจุด');
    if (other) notes.push(`มี ${other} จุดที่ยังตัดสินไม่ได้ เพราะไม่มีเกณฑ์หรือไม่มีค่า จึงไม่นับเป็นผ่านหรือไม่ผ่าน`);
    const part = P.filter(p => (p.res === 'ผ่าน' || p.res === 'ไม่ผ่าน') && (p.rl === null || p.qd === null)).length; if (part) notes.push(`มี ${part} จุดที่วัดมาค่าเดียว จึงตัดสินจากค่าที่มี`);
    if (diff) notes.push(`มี ${diff} จุดที่ผลในรายงานต่างจากผลที่บันทึกไว้ อาจเพราะเกณฑ์หรือค่าถูกแก้ภายหลัง รายงานนี้ใช้เกณฑ์ปัจจุบัน`);
    if (o.drafts) notes.push(`ยังมี ${o.drafts} จุดในเครื่องที่ยังไม่ได้บันทึก จึงไม่รวมในรายงานนี้`);
    if (o.stale) notes.push('โหลดข้อมูลล่าสุดจากชีตไม่ได้ รายงานนี้ใช้ข้อมูลที่มีอยู่ในเครื่อง');
    const p = o.proj, kf = o.km(p.kmFrom), kt = o.km(p.kmTo), t = o.opt, w = v => has(v) && v !== '-' ? String(v) : '';
    const info = [['โครงการ', (w(p.hwy) ? 'ทล.' + p.hwy + ' ' : '') + p.name, 1], ['ผู้รับจ้าง', w(p.contractor), 1], ['กม. โครงการ', [kf, kt].filter(Boolean).join(' – ')], ['ระยะทาง', num(p.length) !== null ? num(p.length).toLocaleString('en-US', { maximumFractionDigits: 3 }) + ' กม.' : ''],
      ['สำนัก', w(p.bureau)], ['จังหวัด', w(p.province)], ['นายช่าง', w(p.engineer)], ['ประเภทงาน', p.type === 'ระยะประกันผลงาน' || !p.type && p.rlPhase === 'ระยะประกัน' ? 'งานแล้วเสร็จ (ประกัน 2 ปี)' : 'งานระหว่างก่อสร้าง'],
      ['วันที่วัด', dates.length > 1 ? `${day(dates[0])} – ${day(dates[dates.length - 1])}` : day(dates[0])], ['เครื่องมือวัด', t.tool], ['ผู้วัด/บันทึก', [...new Set(P.map(q => q.by).filter(Boolean))].join(', '), 1]];
    return { pics: o.pics || new Map(), usePics: !!o.usePics, P, crit, rows, all, other, notes, info, t, name: p.name, printed: day(o.today), mixed };
  }
  const TITLE = 'รายงานสรุปผลการตรวจวัดค่าการสะท้อนแสงของสีตีเส้นจราจร', ORG = 'กลุ่มประเมินผล สำนักมาตรฐานและประเมินผล กรมทางหลวง', DECIDE = ['ผ่าน', 'ไม่ผ่าน', 'แก้ไขแล้ววัดซ้ำ'];
  const signs = t => [['ผู้ตรวจวัด', t.p1, t.t1], ['ผู้ตรวจสอบ', t.p2, t.t2]], subTxt = (d, s) => d.mixed ? short(s) : color(s), pos = p => p.lat === null || p.lng === null ? '' : `${p.lat.toFixed(6)}, ${p.lng.toFixed(6)}`;
  const why = (d, p) => { const c = d.crit.find(q => q.sub === p.sub); return [['RL', p.rl, c.rl], ['Qd', p.qd, c.qd]].filter(q => q[1] !== null && q[2] && q[1] < q[2].v).map(([a, v, l]) => `${a} ${val(Math.round((l.v - v) * 100) / 100)}`).join(', '); };
  const INK = { 'สีขาว': '#5b6b7a', 'สีเหลือง': '#d99a00', 'สีขาว (ตรวจรับ)': '#2f7fd1', 'สีเหลือง (ตรวจรับ)': '#8a5a00' }; let two = false; // two = โครงการมีทั้งเกณฑ์ตรวจรับและระยะประกัน จึงแยกสีจุด
  const ink = s => two && INK[s] || INK[color(s)] || '#5b6b7a';

  // กราฟค่ารายจุด หนึ่งตัวชี้วัด พร้อมเส้นเกณฑ์ของแต่ละสี
  function plot(g, x, y, w, h, d, k, title, px) {
    const V = d.P.map(p => p[k]), L = d.crit.filter(c => c[k]), max = Math.max(1, ...V.filter(v => v !== null), ...L.map(c => c[k].v)), step = [10, 20, 25, 50, 100, 200, 250, 500, 1000].find(s => max / s <= 5) || 2000, top = Math.ceil(max * 1.05 / step) * step;
    const l = x + px * 2.6, r = x + w - px * 5.6, tp = y + px * 2, bt = y + h - px * 1.7, n = d.P.length, X = i => l + (i + .5) / n * (r - l), Y = v => bt - v / top * (bt - tp), T = (s, a, b, al, c, bold) => { g.font = `${bold ? 700 : 400} ${px}px Sarabun`; g.textAlign = al; g.textBaseline = 'alphabetic'; g.fillStyle = c || '#444'; g.fillText(s, a, b); };
    T(title, x, y + px * 1.1, 'left', '#1b1c1d', 1); g.lineWidth = 1.5; g.strokeStyle = '#d5d5d0';
    for (let v = 0; v <= top; v += step) { g.beginPath(); g.moveTo(l, Y(v)); g.lineTo(r, Y(v)); g.stroke(); T(v, l - px * .4, Y(v) + px * .33, 'right'); }
    const every = [1, 2, 5, 10, 20, 50, 100].find(s => n / s <= 24) || 200; d.P.forEach((p, i) => { if (i % every === 0) T(p.no, X(i), bt + px * 1.2, 'center'); });
    const A = d.rows.filter(q => q.total && q[k].avg !== null).map(q => ({ v: q[k].avg, c: ink(q.sub), y: Y(q[k].avg) })).sort((a, b) => a.y - b.y);
    A.forEach((q, i) => { g.strokeStyle = q.c; g.lineWidth = px * .15; g.beginPath(); g.moveTo(l, q.y); g.lineTo(r, q.y); g.stroke(); q.t = Math.max(q.y, i ? A[i - 1].t + px * 1.15 : 0); });
    for (let i = A.length - 1, m = bt; i >= 0; i--) { A[i].t = Math.min(A[i].t, m); m = A[i].t - px * 1.15; }
    L.forEach(c => { g.strokeStyle = ink(c.sub); g.lineWidth = px * .12; g.setLineDash([px * .6, px * .35]); g.beginPath(); g.moveTo(l, Y(c[k].v)); g.lineTo(r, Y(c[k].v)); g.stroke(); g.setLineDash([]); });
    A.forEach(q => T('เฉลี่ย ' + avg1(q.v), r + px * .35, q.t + px * .33, 'left', q.c, 1));
    const R = Math.max(px * .2, Math.min(px * .36, (r - l) / n * .4)); d.P.forEach((p, i) => { if (p[k] === null) return; const c = d.crit.find(q => q.sub === p.sub)[k], bad = c && p[k] < c.v; g.beginPath(); g.arc(X(i), Y(p[k]), R, 0, 7); g.fillStyle = ink(p.sub); g.fill(); if (bad) { g.strokeStyle = '#b3261e'; g.lineWidth = px * .14; g.beginPath(); g.arc(X(i), Y(p[k]), R + px * .24, 0, 7); g.stroke(); } });
  }
  function legend(g, x, y, w, px, d) {
    const it = [...d.crit.flatMap(c => [{ s: subTxt(d, c.sub), c: ink(c.sub), t: 'dot' }, { s: `ค่าเฉลี่ย${subTxt(d, c.sub)}`, c: ink(c.sub), t: 'line' }, ...(c.rl || c.qd ? [{ s: `เกณฑ์${subTxt(d, c.sub)}`, c: ink(c.sub), t: 'dash' }] : [])]), { s: 'ต่ำกว่าเกณฑ์', c: '#b3261e', t: 'ring' }]; let cx = x, cy = y; g.font = `400 ${px}px Sarabun`; g.textAlign = 'left'; g.textBaseline = 'alphabetic';
    it.forEach(q => { const tw = g.measureText(q.s).width + px * 3; if (cx > x && cx + tw > x + w) { cx = x; cy += px * 1.6; } const m = cy - px * .35; g.strokeStyle = g.fillStyle = q.c; g.lineWidth = px * .14;
      if (q.t === 'dash' || q.t === 'line') { if (q.t === 'dash') g.setLineDash([px * .5, px * .3]); g.beginPath(); g.moveTo(cx, m); g.lineTo(cx + px * 1.5, m); g.stroke(); g.setLineDash([]); } else { g.beginPath(); g.arc(cx + px * .75, m, px * (q.t === 'dot' ? .34 : .48), 0, 7); q.t === 'dot' ? g.fill() : g.stroke(); }
      g.fillStyle = '#333'; g.fillText(q.s, cx + px * 1.9, cy); cx += tw; });
    return cy - y + px * 1.4;
  }

  const PASS = 'นับจุดที่ทุกค่าที่วัดผ่านเกณฑ์ ทั้งกลางคืน (RL) และกลางวัน (Qd)';
  const bigNo = { font: { bold: true, size: 16 } }, resTxt = s => s === 'ผ่าน' || s === 'ไม่ผ่าน' ? s : 'ไม่ตัดสิน', photoPts = d => d.usePics ? d.P.filter(p => p.photo || p.line) : [];
  const coverInfo = d => { const g = k => (d.info.find(q => q[0] === k) || [])[1] || ''; return [['โครงการ', g('โครงการ')], ['ผู้รับจ้าง', g('ผู้รับจ้าง')], ['กม. โครงการ', g('กม. โครงการ') + (g('ระยะทาง') ? ` (${g('ระยะทาง')})` : '')], ['ประเภทงาน', g('ประเภทงาน')], ['วันที่วัด', g('วันที่วัด')], ['จำนวนจุดวัด', d.all.n + ' จุด']]; };

  async function excel(d) {
    two = d.mixed;
    const X = await lib('ExcelJS'); await fonts(); const lg = await logo(), wb = new X.Workbook(), F = { name: 'Tahoma', size: 10 }, thin = { style: 'thin', color: { argb: 'FFBFBFBF' } }, box = { top: thin, bottom: thin, left: thin, right: thin };
    const mid = { horizontal: 'center', vertical: 'middle', wrapText: true }, left = { horizontal: 'left', vertical: 'middle', wrapText: true };
    const put = (w, a, v, o = {}) => { const c = w.getCell(a); c.value = v; c.font = { ...F, ...o.font }; if (o.fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + o.fill } }; if (o.fmt) c.numFmt = o.fmt; if (o.box !== false) c.border = box; c.alignment = o.align || mid; return c; };
    const head = { font: { bold: true, color: { argb: 'FFFFFFFF' } }, fill: '232527' }, wide = (w, r, a, b, v, o) => { for (let i = a; i <= b; i++) if (!o || o.box !== false) w.getCell(r, i).border = box; w.mergeCells(r, a, r, b); return put(w, w.getCell(r, a).address, v, o); };
    const V = wb.addWorksheet('ใบปะหน้า', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true }, views: [{ showGridLines: false }] }), S = wb.addWorksheet('สรุป', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true }, views: [{ showGridLines: false }] }), T = wb.addWorksheet('รายจุด', { pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:1' }, views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
    S.columns = [22, ...Array(12).fill(9)].map(width => ({ width })); const N = 13; let r = 1;
    if (lg) S.addImage(wb.addImage({ base64: lg.url, extension: 'png' }), { tl: { col: 0.1, row: 0.1 }, ext: { width: 62, height: 62 } });
    wide(S, r, 2, N, TITLE, { font: { bold: true, size: 14 }, box: false }); S.getRow(r++).height = 24; wide(S, r, 2, N, ORG, { box: false }); S.getRow(r++).height = 16; wide(S, r, 2, N, 'เลขที่รายงาน ' + (d.t.no || '........................'), { box: false }); S.getRow(r++).height = 16; r++;
    const lab = { font: { bold: true }, align: left, fill: 'F1F1EC' }; let half = false;
    d.info.forEach(([a, v, full], i) => { if (full) { if (half) { wide(S, r, 8, N, '', {}); r++; half = false; } put(S, 'A' + r, a, lab); wide(S, r, 2, N, v || '–', { align: left }); if (String(v).length > 85) S.getRow(r).height = 15 * Math.ceil(String(v).length / 85); r++; }
      else if (!half) { put(S, 'A' + r, a, lab); wide(S, r, 2, 6, v || '–', { align: left }); half = true; } else { wide(S, r, 7, 8, a, lab); wide(S, r, 9, N, v || '–', { align: left }); r++; half = false; } });
    r++; wide(S, r++, 1, N, 'เกณฑ์ที่ใช้ตัดสิน (ช่องสีเหลืองแก้ได้ ตารางคำนวณใหม่เอง แต่กราฟและหมายเหตุไม่เปลี่ยนตาม)', { font: { bold: true }, box: false, align: left });
    put(S, 'A' + r, 'สีเส้น', head); wide(S, r, 2, 3, 'RL ไม่ต่ำกว่า', head); wide(S, r, 4, 5, 'Qd ไม่ต่ำกว่า', head); wide(S, r, 6, 7, 'หน่วย', head); r++;
    const C = {}, inp = { fill: 'FFF2CC', font: { color: { argb: 'FF0000FF' } }, fmt: '0.##' }; d.crit.forEach(c => { put(S, 'A' + r, c.sub, { align: left }); wide(S, r, 2, 3, c.rl ? c.rl.v : null, { ...inp, fmt: 'General' }); wide(S, r, 4, 5, c.qd ? c.qd.v : null, { ...inp, fmt: 'General' }); wide(S, r, 6, 7, 'mcd/m²/lx'); C[c.sub] = { rl: `$B$${r}`, qd: `$D$${r}` }; r++; });
    // แผ่นรายจุด
    const H = ['จุดที่', 'วันที่วัด', 'เวลา', 'ฝั่ง', 'สีเส้น', 'กม.', 'RL', 'Qd', 'ผล', 'อุณหภูมิ (°C)', 'ความชื้น (%)', 'ละติจูด', 'ลองจิจูด', 'ค่ารายครั้ง (RL/Qd)', 'ผู้วัด/บันทึก', 'รูปหน้าจอเครื่อง', 'รูปเส้นสี', 'หมายเหตุ'];
    T.columns = [7, 13, 8, 11, 21, 12, 9, 9, 11, 11, 11, 12, 12, 34, 24, 13, 11, 24].map(width => ({ width })); H.forEach((h, i) => put(T, T.getCell(1, i + 1).address, h, head)); T.getRow(1).height = 30;
    const link = u => /^https?:/i.test(u) ? { text: 'เปิดรูป', hyperlink: u } : '';
    d.P.forEach((p, i) => { const q = i + 2, c = C[p.sub], a = `'สรุป'!${c.rl}`, b = `'สรุป'!${c.qd}`, G = `G${q}`, K = `H${q}`;
      const f = `IF(AND(OR(${G}="",${a}=""),OR(${K}="",${b}="")),"ไม่มีเกณฑ์",IF(AND(OR(${G}="",${a}="",${G}>=${a}),OR(${K}="",${b}="",${K}>=${b})),"ผ่าน","ไม่ผ่าน"))`;
      [p.no, day(p.date), p.time, side(p.side), p.sub, p.km, p.rl, p.qd, { formula: f, result: p.res }, p.temp, p.rh, p.lat, p.lng, p.reads, p.by, link(p.photo), link(p.line), p.note].forEach((v, j) => { const o = {}; if (j === 6 || j === 7) { o.font = { bold: true }; o.fmt = v !== null && dp(v) === 2 ? '0.00' : '0.0'; } if (j === 11 || j === 12) o.fmt = '0.000000'; if ([4, 13, 14, 17].includes(j)) o.align = left; if (v && v.hyperlink) o.font = { color: { argb: 'FF0563C1' }, underline: true }; put(T, T.getCell(q, j + 1).address, v, o); }); });
    T.getColumn(19).width = 11; put(T, 'S1', 'เลขจุดในแอป', head); d.P.forEach((p, i) => put(T, 'S' + (i + 2), p.app));
    const last = Math.max(2, d.P.length + 1), rng = c => `'รายจุด'!$${c}$2:$${c}$${last}`, cf = (ref, w) => w.addConditionalFormatting({ ref, rules: [['ไม่ผ่าน', 'B3261E', 'FBE6E4'], ['ผ่าน', '146B3C', 'E2F3E8']].map(([x, c, bg], i) => ({ type: 'cellIs', operator: 'equal', priority: i + 1, formulae: [`"${x}"`], style: { font: { color: { argb: 'FF' + c } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FF' + bg } } } })) }); cf(`I2:I${last}`, T); T.autoFilter = `A1:S${last}`;
    // ตารางสรุป
    r++; wide(S, r++, 1, N, 'สรุปผลการตรวจวัด (หน่วย mcd/m²/lx)', { font: { bold: true }, box: false, align: left });
    S.mergeCells(r, 1, r + 1, 1); put(S, 'A' + r, 'สีเส้น / ฝั่ง', head); S.mergeCells(r, 2, r + 1, 2); put(S, 'B' + r, 'จำนวนจุด', head); wide(S, r, 3, 6, 'RL (มองเห็นกลางคืน)', head); wide(S, r, 7, 10, 'Qd (มองเห็นกลางวัน)', head); wide(S, r, 11, 13, 'ผลทั้ง RL และ Qd', head); r++;
    ['เฉลี่ย', 'ต่ำสุด', 'สูงสุด', 'เกณฑ์ ≥', 'เฉลี่ย', 'ต่ำสุด', 'สูงสุด', 'เกณฑ์ ≥', 'ผ่าน', 'ไม่ผ่าน', 'ผ่าน %'].forEach((h, i) => put(S, S.getCell(r, i + 3).address, h, head)); r++;
    const r1 = v => v === null ? '' : Math.round(v * 10 + 1e-7) / 10, z = v => v === null ? '' : v, AT = {};
    for (const q of [...d.rows, { ...d.all, grand: true }]) { const o = q.total || q.grand ? { font: { bold: true }, fill: q.grand ? 'E3E3DC' : 'F1F1EC' } : {}, cond = q.grand ? '' : `${rng('E')},"${q.sub}"${q.total ? '' : `,${rng('D')},"${side(q.sd)}"`}`, cnt = x => q.grand ? (x ? `COUNTIF(${rng('I')},"${x}")` : `COUNTA(${rng('E')})`) : `COUNTIFS(${cond}${x ? `,${rng('I')},"${x}"` : ''})`;
      put(S, 'A' + r, (q.total || q.grand ? '' : '   ') + q.name, { ...o, align: left }); put(S, 'B' + r, { formula: cnt(), result: q.n }, { ...o, fmt: '0' });
      [['rl', 'G', 3], ['qd', 'H', 7]].forEach(([k, c, at]) => { const e = i => S.getCell(r, at + i).address, st = q[k]; if (q.grand) { [0, 1, 2, 3].forEach(i => put(S, e(i), '', o)); return; }
        const any = `COUNTIFS(${cond},${rng(c)},">=0")=0`; put(S, e(0), { formula: `IF(${any},"",ROUND(AVERAGEIFS(${rng(c)},${cond}),1))`, result: r1(st.avg) }, { ...o, fmt: '0.0' }); put(S, e(1), { formula: `IF(${any},"",_xlfn.MINIFS(${rng(c)},${cond}))`, result: z(st.min) }, { ...o, fmt: st.min !== null && dp(st.min) === 2 ? '0.00' : '0.0' }); put(S, e(2), { formula: `IF(${any},"",_xlfn.MAXIFS(${rng(c)},${cond}))`, result: z(st.max) }, { ...o, fmt: st.max !== null && dp(st.max) === 2 ? '0.00' : '0.0' });
        const li = d.crit.find(x => x.sub === q.sub)[k]; put(S, e(3), { formula: `IF(${C[q.sub][k]}="","",${C[q.sub][k]})`, result: li ? li.v : '' }, { ...o, fmt: 'General' }); });
      put(S, 'K' + r, { formula: cnt('ผ่าน'), result: q.pass }, { ...o, fmt: '0' }); put(S, 'L' + r, { formula: cnt('ไม่ผ่าน'), result: q.fail }, { ...o, fmt: '0', font: { ...o.font, ...(q.fail ? { color: { argb: 'FFB3261E' } } : {}) } }); put(S, 'M' + r, { formula: `IF(K${r}+L${r}=0,"",K${r}/(K${r}+L${r}))`, result: q.pass + q.fail ? q.pass / (q.pass + q.fail) : '' }, { ...o, fmt: '0.0%' }); if (q.total || q.grand) AT[q.grand ? '*' : q.sub] = r; r++; }
    r++;
    if (d.P.length) { const [cv, g] = canvas(1500, 735); plot(g, 10, 6, 1480, 310, d, 'rl', 'RL รายจุด (แกนนอนคือเลขจุด)', 22); plot(g, 10, 326, 1480, 310, d, 'qd', 'Qd รายจุด', 22); legend(g, 20, 668, 1460, 21, d); S.addImage(wb.addImage({ base64: cv.toDataURL('image/png'), extension: 'png' }), { tl: { col: 0, row: r - 1 }, ext: { width: 900, height: 441 } }); r += 23; }
    wide(S, r++, 1, N, 'หมายเหตุ', { font: { bold: true }, box: false, align: left }); d.notes.forEach(n => { wide(S, r, 1, N, '• ' + n, { box: false, align: left }); S.getRow(r++).height = 15 * Math.ceil(n.length / 110) + 2; });
    S.pageSetup.printArea = `A1:M${r}`; coverSheet(); photoSheet();
    return new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    function coverSheet() {
      V.columns = [24, 13, 13, 13, 13, 11, 11, 11].map(width => ({ width })); const n = 8, box0 = { box: false }; let r = 6, g = AT['*']; const ref = (c, k) => `'สรุป'!${c}${k}`, bold = size => ({ font: { bold: true, size } });
      if (lg) V.addImage(wb.addImage({ base64: lg.url, extension: 'png' }), { tl: { col: 3.35, row: 0.2 }, ext: { width: 92, height: 92 } }); for (let i = 1; i <= 5; i++) V.getRow(i).height = 15;
      [[TITLE, 16, 28], [ORG, 11, 18], ['เลขที่รายงาน ' + (d.t.no || '........................'), 11, 18]].forEach(([v, size, h], i) => { wide(V, r, 1, n, v, { ...box0, font: { size, bold: !i } }); V.getRow(r++).height = h; }); r++;
      coverInfo(d).forEach(([a, v]) => { put(V, 'A' + r, a, lab); wide(V, r, 2, n, v || '–', { align: left }); V.getRow(r++).height = Math.max(20, 16 * Math.ceil(String(v).length / 70)); }); r++;
      const judged = `(${ref('K', g)}+${ref('L', g)})`, j = d.all.pass + d.all.fail; wide(V, r, 1, n, { formula: `"ผ่านเกณฑ์ "&${ref('K', g)}&" จาก "&${judged}&" จุด"&IF(${judged}=0,""," ("&TEXT(${ref('K', g)}/${judged},"0.0%")&")")`, result: `ผ่านเกณฑ์ ${d.all.pass} จาก ${j} จุด` + (j ? ` (${pct(d.all.pass, j)})` : '') }, { ...bold(20), fill: 'E2F3E8' }); V.getRow(r++).height = 42; wide(V, r, 1, n, { formula: `"${PASS}"&IF(${ref('B', g)}>${judged}," · อีก "&(${ref('B', g)}-${judged})&" จุดยังตัดสินไม่ได้","")`, result: PASS + (d.other ? ` · อีก ${d.other} จุดยังตัดสินไม่ได้` : '') }, {}); V.getRow(r++).height = 20; r++;
      V.mergeCells(r, 1, r + 1, 1); put(V, 'A' + r, 'สีเส้น', head); wide(V, r, 2, 3, 'กลางคืน (RL)', head); wide(V, r, 4, 5, 'กลางวัน (Qd)', head); wide(V, r, 6, 8, 'จำนวนจุด', head); r++; ['เฉลี่ย', 'เกณฑ์ ≥', 'เฉลี่ย', 'เกณฑ์ ≥', 'ผ่าน', 'ไม่ผ่าน', 'ผ่าน %'].forEach((h, i) => put(V, V.getCell(r, i + 2).address, h, head)); r++;
      d.rows.filter(q => q.total).forEach(q => { const k = AT[q.sub], c = d.crit.find(x => x.sub === q.sub), b = { font: { bold: true, size: 12 } }; put(V, 'A' + r, q.sub, { align: left, ...b });
        [['C', r1(q.rl.avg), '0.0', b], ['F', c.rl ? c.rl.v : '', 'General'], ['G', r1(q.qd.avg), '0.0', b], ['J', c.qd ? c.qd.v : '', 'General'], ['K', q.pass, '0'], ['L', q.fail, '0'], ['M', q.pass + q.fail ? q.pass / (q.pass + q.fail) : '', '0.0%']].forEach(([col, v, fmt, o], i) => put(V, V.getCell(r, i + 2).address, { formula: ref(col, k), result: v }, { ...o, fmt })); V.getRow(r++).height = 24; }); r++;
      put(V, 'A' + r, 'จุดที่ไม่ผ่าน', lab); for (let i = 2; i <= n; i++) V.getCell(r, i).border = box; const bad = d.P.filter(p => p.res === 'ไม่ผ่าน').map(p => p.no).join(', '); wide(V, r, 2, n, bad || 'ไม่มี', { align: left }); V.getRow(r++).height = Math.max(22, 16 * Math.ceil(bad.length / 70));
      wide(V, r, 1, n, 'รายการจุดที่ไม่ผ่านไม่เปลี่ยนตามเมื่อแก้เกณฑ์ในแผ่นสรุป', { ...box0, font: { size: 8, color: { argb: 'FF666666' } }, align: left }); r += 2;
      put(V, 'A' + r, 'สรุปผลทั้งโครงการ', lab); wide(V, r, 2, n, DECIDE.map(x => '☐ ' + x).join('      '), { align: left, font: { size: 12 } }); V.getRow(r++).height = 28; put(V, 'A' + r, 'ความเห็น', lab); wide(V, r, 2, n, d.t.cm || '', { align: left }); V.getRow(r).height = Math.max(48, 16 * Math.ceil((d.t.cm || '').length / 70)); r += 3;
      signs(d.t).forEach(([a, m, p], j) => [`ลงชื่อ ............................ ${a}`, `(${m || ' '.repeat(40)})`, `ตำแหน่ง ${p || '............................'}`].forEach((v, k) => wide(V, r + k, j ? 5 : 1, j ? n : 4, v, box0))); [0, 1, 2].forEach(k => { V.getRow(r + k).height = 22; }); V.pageSetup.printArea = `A1:H${r + 2}`;
    }
    function photoSheet() {
      const L = photoPts(d); if (!L.length) return;
      const w = wb.addWorksheet('รูปถ่าย', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, printTitlesRow: '1:1' }, views: [{ state: 'frozen', ySplit: 1, showGridLines: false }] }); w.columns = [9, 24, 30, 30].map(width => ({ width })); ['จุดที่', 'รายละเอียด', 'หน้าจอเครื่องวัด', 'เส้นจราจรที่วัด'].forEach((h, i) => put(w, w.getCell(1, i + 1).address, h, head));
      L.forEach((p, i) => { const q = i + 2; w.getRow(q).height = 190; if (i && i % 4 === 0) w.getRow(q - 1).addPageBreak(); put(w, 'A' + q, p.no, bigNo); put(w, 'B' + q, [side(p.side), subTxt(d, p.sub), `RL ${val(p.rl)}`, `Qd ${val(p.qd)}`, resTxt(p.res), `${day(p.date)} ${p.time}`, p.km && 'กม. ' + p.km, pos(p)].filter(Boolean).join('\n'), { align: left });
        [p.photo, p.line].forEach((u, k) => { const im = d.pics.get(u); put(w, 'CD'[k] + q, im ? '' : u ? 'โหลดรูปไม่ได้' : 'ไม่มีรูป'); if (!im) return; const f = Math.min(200 / im.w, 240 / im.h); w.addImage(wb.addImage({ base64: im.url, extension: 'jpeg' }), { tl: { col: 2 + k + (1 - im.w * f / 215) / 2, row: q - 1 + .025 }, ext: { width: im.w * f, height: im.h * f } }); }); });
    }
  }

  async function pdf(d) {
    two = d.mixed;
    const { jsPDF } = await lib('jspdf'); await fonts(); const lg = await logo(), W = 1654, H = 2339, M = 120, IN = W - 2 * M, END = H - 110, pages = []; let g, y;
    const text = (s, x, yy, size = 27, o = {}) => { g.font = `${o.b ? 700 : 400} ${size}px Sarabun`; g.fillStyle = o.c || '#1b1c1d'; g.textAlign = o.a || 'left'; g.textBaseline = 'alphabetic'; g.fillText(s, x, yy); };
    const seg = s => root.Intl?.Segmenter ? [...new Intl.Segmenter('th', { granularity: 'word' }).segment(s)].map(q => q.segment) : s.split(/(?<= )/);
    const wrap = (s, w, size, b) => { g.font = `${b ? 700 : 400} ${size}px Sarabun`; const out = []; let l = ''; for (const q of seg(String(s))) { if (l && g.measureText(l + q).width > w) { out.push(l); l = q.trimStart(); } else l += q; } out.push(l); return out; };
    const add = () => { const [c, gg] = canvas(W, H); g = gg; pages.push([c, gg]); y = M - 20; }, room = h => { if (y + h > END) add(); };
    const tr = (cells, w, o = {}) => { let x = M; const h = o.h || 44, sz = o.size || 25; cells.forEach((c, i) => { const q = c && typeof c === 'object' ? c : { s: c ?? '' }, n = q.span || 1, cw = w.slice(q.at ?? i, (q.at ?? i) + n).reduce((a, b) => a + b, 0), bg = q.bg || o.bg; if (bg) { g.fillStyle = bg; g.fillRect(x, y, cw, h); } g.strokeStyle = '#a9a9a4'; g.lineWidth = 1.5; g.strokeRect(x, y, cw, h);
      const b = q.b ?? o.b, al = q.a || (i || o.first ? 'center' : 'left'); let s = sz; g.font = `${b ? 700 : 400} ${s}px Sarabun`; const tw = g.measureText(q.s).width; if (tw > cw - 14) s = Math.max(12, s * (cw - 14) / tw); text(q.s, al === 'center' ? x + cw / 2 : x + 12, y + h / 2 + s * .36, s, { a: al, b, c: q.c || o.c }); x += cw; }); y += h; };
    const h2 = s => { text(s, M, y + 28, 30, { b: 1 }); y += 44; }, HD = { bg: '#232527', c: '#fff', b: 1, first: 1 }, res = s => s === 'ผ่าน' ? { s, b: 1, c: '#146b3c', bg: '#e2f3e8' } : s === 'ไม่ผ่าน' ? { s, b: 1, c: '#b3261e', bg: '#fbe6e4' } : { s: 'ไม่ตัดสิน' };
    cover();
    add(); text('รายละเอียดผลการตรวจวัด', M, y + 24, 36, { b: 1 }); text('เลขที่รายงาน ' + (d.t.no || '................................'), W - M, y + 22, 25, { a: 'right' }); y += 52;
    // ข้อมูลโครงการ
    const LB = 200, info = (list) => { const cw = IN / list.length, ln = list.map(q => wrap(q[1] || '–', cw - LB - 26, 26)), h = Math.max(...ln.map(l => l.length)) * 36 + 10; list.forEach((q, i) => { const x = M + cw * i; g.fillStyle = '#f1f1ec'; g.fillRect(x, y, LB, h); g.strokeStyle = '#a9a9a4'; g.lineWidth = 1.5; g.strokeRect(x, y, LB, h); g.strokeRect(x + LB, y, cw - LB, h); text(q[0], x + 12, y + 32, 26, { b: 1 }); ln[i].forEach((l, k) => text(l, x + LB + 12, y + 32 + k * 36, 26)); }); y += h; };
    let hold = []; d.info.forEach(q => { if (q[2]) { if (hold.length) info([hold.pop(), ['', ' ']]); info([q]); } else if (hold.push(q) === 2) { info(hold); hold = []; } }); y += 18;
    // สรุปผล
    h2('สรุปผลการตรวจวัด (หน่วย mcd/m²/lx)'); const u = [.196, .06, .067, .067, .067, .067, .067, .067, .067, .067, .062, .07, .076].map(v => v * IN);
    tr([{ s: '', at: 0 }, { s: '', at: 1 }, { s: 'RL (มองเห็นกลางคืน)', at: 2, span: 4 }, { s: 'Qd (มองเห็นกลางวัน)', at: 6, span: 4 }, { s: 'ผลทั้ง RL และ Qd', at: 10, span: 3 }], u, HD); tr(['สีเส้น / ฝั่ง', 'จุด', 'เฉลี่ย', 'ต่ำสุด', 'สูงสุด', 'เกณฑ์ ≥', 'เฉลี่ย', 'ต่ำสุด', 'สูงสุด', 'เกณฑ์ ≥', 'ผ่าน', 'ไม่ผ่าน', 'ผ่าน %'], u, HD);
    const li = (s, k) => { const c = d.crit.find(q => q.sub === s)[k]; return c ? String(c.v) : '–'; }, tail = q => [q.pass, { s: q.fail, c: q.fail ? '#b3261e' : undefined }, pct(q.pass, q.pass + q.fail)];
    d.rows.forEach(q => tr([(q.total ? '' : '    ') + q.name, q.n, avg1(q.rl.avg), val(q.rl.min), val(q.rl.max), li(q.sub, 'rl'), avg1(q.qd.avg), val(q.qd.min), val(q.qd.max), li(q.sub, 'qd'), ...tail(q)], u, q.total ? { b: 1, bg: '#f1f1ec' } : {}));
    tr([{ s: 'รวมทั้งหมด', at: 0 }, { s: d.all.n, at: 1 }, { s: `ผ่านเกณฑ์ ${d.all.pass} จาก ${d.all.pass + d.all.fail} จุดที่ตัดสินได้`, at: 2, span: 8 }, ...tail(d.all).map((c, i) => typeof c === 'object' ? { ...c, at: 10 + i } : { s: c, at: 10 + i })], u, { b: 1, bg: '#e3e3dc' }); y += 20;
    const nl = d.notes.map(n => wrap(n, IN - 30, 25)), nh = 44 + nl.flat().length * 35, gh = Math.max(250, Math.min(385, Math.floor((END - y - nh - 130) / 2)));
    if (d.P.length) { room(gh * 2 + 110); plot(g, M, y, IN, gh, d, 'rl', 'RL รายจุด (แกนนอนคือเลขจุด)', 23); y += gh + 15; plot(g, M, y, IN, gh, d, 'qd', 'Qd รายจุด', 23); y += gh + 30; y += legend(g, M, y, IN, 23, d) + 8; }
    room(nh); h2('หมายเหตุ'); nl.forEach(l => l.forEach((s, i) => { if (!i) text('•', M, y + 20, 25); text(s, M + 26, y + 20, 25); y += 35; }));
    // หน้าแนบ: จุดที่ไม่ผ่าน แล้วต่อด้วยผลรายจุด
    add();
    const bad = d.P.filter(p => p.res === 'ไม่ผ่าน'), v = [.08, .12, .13, .3, .09, .09, .19].map(q => q * IN), bh = c => { h2(`จุดที่ไม่ผ่านเกณฑ์ (${bad.length} จุด)${c ? ' ต่อ' : ''}`); tr(['จุดที่', 'ฝั่ง', 'สีเส้น', 'ตำแหน่ง', 'RL', 'Qd', 'ขาดจากเกณฑ์'], v, HD); };
    if (bad.length) { bh(); bad.forEach(p => { if (y + 40 > END) { add(); bh(1); } const c = d.crit.find(q => q.sub === p.sub), red = (x, l) => ({ s: val(x), b: 1, c: x !== null && l && x < l.v ? '#b3261e' : undefined }); tr([p.no, side(p.side), subTxt(d, p.sub), [p.km && 'กม. ' + p.km, pos(p)].filter(Boolean).join(' · ') || '–', red(p.rl, c.rl), red(p.qd, c.qd), why(d, p)], v, { h: 40, size: 23, first: 1 }); }); y += 20; }
    // เอกสารแนบ: รายจุด
    const w = [.055, .175, .085, .1, .095, .2, .075, .075, .06, .08].map(q => q * IN), hd = c => { h2(`เอกสารแนบ: ผลการตรวจวัดรายจุด (${d.P.length} จุด)${c ? ' ต่อ' : ''}`); tr(['จุดที่', 'วันที่ เวลา', 'ฝั่ง', 'สีเส้น', 'กม.', 'พิกัด', 'RL', 'Qd', '°C', 'ผล'], w, HD); };
    room(180); hd(); d.P.forEach(p => { if (y + 40 > END) { add(); hd(1); } tr([p.no, `${day(p.date)} ${p.time}`, side(p.side), subTxt(d, p.sub), p.km || '–', pos(p) || '–', { s: val(p.rl), b: 1 }, { s: val(p.qd), b: 1 }, p.temp === null ? '–' : p.temp.toFixed(1), res(p.res)], w, { h: 40, size: 23, first: 1 }); });
    const doc = new jsPDF({ unit: 'mm', format: 'a4', compress: true }); doc.setProperties({ title: TITLE + ' ' + d.name });
    const L = photoPts(d), per = 6, total = pages.length + Math.ceil(L.length / per), foot = i => { text('พิมพ์จากแอปตรวจวัดงานถนน ' + d.printed, M, H - 55, 22, { c: '#555' }); text(`หน้า ${i + 1} / ${total}`, W - M, H - 55, 22, { a: 'right', c: '#555' }); };
    pages.forEach(([c, gg], i) => { g = gg; foot(i); if (i) doc.addPage(); doc.addImage(c.toDataURL('image/png'), 'PNG', 0, 0, 210, 297, undefined, 'FAST'); c.width = c.height = 0; });
    // รูปถ่ายรายจุด: วาดทีละหน้าบนผืนเดียว เพื่อไม่ให้หน่วยความจำมือถือเต็ม
    if (L.length) { const [c, gg] = canvas(W, H), gap = 22, cw = (IN - gap) / 2, ch = 655; g = gg;
      for (let a = 0; a < L.length; a += per) { g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); y = M - 20; h2(`รูปถ่ายรายจุด (${L.length} จุด)${a ? ' ต่อ' : ''}`); y += 4;
        for (const [k, p] of L.slice(a, a + per).entries()) { const x = M + (k % 2) * (cw + gap), yy = y + Math.floor(k / 2) * (ch + gap), R = res(p.res), pw = (cw - 36) / 2, ph = ch - 160; g.strokeStyle = '#a9a9a4'; g.lineWidth = 1.5; g.strokeRect(x, yy, cw, ch); g.fillStyle = '#f1f1ec'; g.fillRect(x + 1, yy + 1, cw - 2, 88);
          text(`จุดที่ ${p.no}`, x + 14, yy + 36, 30, { b: 1 }); text(`${side(p.side)} · ${subTxt(d, p.sub)}`, x + 14, yy + 73, 24); text(`RL ${val(p.rl)}   Qd ${val(p.qd)}`, x + cw - 14, yy + 73, 26, { a: 'right', b: 1 }); text(R.s, x + cw - 14, yy + 36, 27, { a: 'right', b: 1, c: R.c || '#555' });
          for (const [m, [u, cap]] of [[p.photo, 'หน้าจอเครื่องวัด'], [p.line, 'เส้นจราจรที่วัด']].entries()) { const px = x + 12 + m * (pw + 12), py = yy + 100, im = d.pics.get(u); g.fillStyle = '#f6f6f3'; g.fillRect(px, py, pw, ph); let el = null; if (im) { el = new Image(); el.src = im.url; await el.decode().catch(() => { el = null; }); }
            if (el) { const f = Math.min(pw / el.width, ph / el.height); g.drawImage(el, px + (pw - el.width * f) / 2, py + (ph - el.height * f) / 2, el.width * f, el.height * f); } else text(u ? 'โหลดรูปไม่ได้' : 'ไม่มีรูป', px + pw / 2, py + ph / 2, 24, { a: 'center', c: '#777' }); text(cap, px + pw / 2, yy + ch - 24, 23, { a: 'center' }); } }
        foot(pages.length + a / per); doc.addPage(); doc.addImage(c.toDataURL('image/jpeg', .86), 'JPEG', 0, 0, 210, 297, undefined, 'FAST'); } c.width = c.height = 0; }
    return doc.output('blob');

    function cover() {
      add(); const cx = W / 2, all = d.all, judged = all.pass + all.fail, bad = d.P.filter(p => p.res === 'ไม่ผ่าน'), T = d.rows.filter(q => q.total);
      if (lg) g.drawImage(lg.i, cx - 85, y - 10, 170, 170 * lg.i.height / lg.i.width); y += 215; text(TITLE, cx, y, 43, { b: 1, a: 'center' }); text(ORG, cx, y + 48, 29, { a: 'center' }); text('เลขที่รายงาน ' + (d.t.no || '................................'), cx, y + 92, 28, { a: 'center' }); y += 128;
      coverInfo(d).forEach(([a, v]) => { const l = wrap(v || '–', IN - 270, 29, a === 'โครงการ').slice(0, 4); text(a, M + 6, y + 34, 28, { c: '#555' }); l.forEach((t, k) => text(t, M + 250, y + 34 + k * 40, 29, { b: a === 'โครงการ' })); y += l.length * 40 + 12; g.strokeStyle = '#d5d5d0'; g.lineWidth = 1.5; g.beginPath(); g.moveTo(M, y); g.lineTo(W - M, y); g.stroke(); }); y += 28;
      // ผลรวม
      g.fillStyle = '#f1f1ec'; g.fillRect(M, y, IN, 232); if (judged) { text(`ผ่านเกณฑ์ ${all.pass} จาก ${judged} จุด`, M + 30, y + 78, 60, { b: 1 }); text(pct(all.pass, judged), W - M - 30, y + 78, 60, { b: 1, a: 'right' }); } else text('ยังไม่มีจุดที่ตัดสินได้', M + 30, y + 78, 52, { b: 1 });
      text(PASS + (d.other ? ` · อีก ${d.other} จุดยังตัดสินไม่ได้` : ''), M + 30, y + 122, 27, { c: '#444' });
      { let x = M + 30; const bw = IN - 60; [[all.pass, '#2e8b57', 'ผ่าน'], [all.fail, '#b3261e', 'ไม่ผ่าน'], [d.other, '#8b8f94', 'ไม่ตัดสิน']].filter(q => q[0]).forEach(([n, c, t]) => { const q = bw * n / all.n; g.fillStyle = c; g.fillRect(x, y + 150, q - 3, 52); g.font = '700 27px Sarabun'; const s = `${t} ${n}`; if (g.measureText(s).width < q - 16) text(s, x + q / 2, y + 185, 27, { b: 1, c: '#fff', a: 'center' }); x += q; }); } y += 232 + 24;
      // การ์ดแยกสี
      const gap = 24, two2 = T.length > 1, cw = two2 ? (IN - gap) / 2 : IN, ch = T.length > 2 ? 270 : 320, step = T.length > 2 ? 92 : 112, top = ['rl', 'qd'].map(k => Math.max(1, ...T.map(q => q[k].avg || 0), ...d.crit.map(c => c[k] ? c[k].v : 0)) * 1.1); // ทุกสีใช้มาตราส่วนเดียวกัน แยก RL กับ Qd
      T.forEach((q, i) => { const x = M + (two2 ? i % 2 : 0) * (cw + gap), yy = y + Math.floor(i / 2) * (ch + gap), c = d.crit.find(z => z.sub === q.sub); g.strokeStyle = '#a9a9a4'; g.lineWidth = 2; g.strokeRect(x, yy, cw, ch); g.fillStyle = ink(q.sub); g.fillRect(x, yy, 12, ch); text('เส้น' + q.sub, x + 34, yy + 46, 32, { b: 1 }); text(q.pass + q.fail ? `ผ่าน ${q.pass} จาก ${q.pass + q.fail} จุด` : 'ไม่มีเกณฑ์', x + cw - 20, yy + 46, 28, { b: 1, a: 'right' });
        [['กลางคืน (RL)', q.rl, c.rl], ['กลางวัน (Qd)', q.qd, c.qd]].forEach(([t, st, l], k) => { const by = yy + 72 + k * step, bx = x + 34, bw = cw - 54, mx = top[k]; text(t, bx, by + 32, 27); text('เฉลี่ย ' + avg1(st.avg), bx + bw * .66, by + 32, 29, { b: 1, a: 'right' }); text(l ? 'เกณฑ์ ≥ ' + l.v : 'ไม่มีเกณฑ์', x + cw - 20, by + 32, 25, { a: 'right', c: '#444' });
          g.fillStyle = '#e6e6e0'; g.fillRect(bx, by + 46, bw, 24); if (st.avg !== null) { g.fillStyle = ink(q.sub); g.fillRect(bx, by + 46, bw * st.avg / mx, 24); } if (l) { g.fillStyle = '#1b1c1d'; g.fillRect(bx + bw * l.v / mx - 2.5, by + 39, 5, 38); } }); });
      y += Math.ceil(T.length / 2) * (ch + gap); text('แถบสีคือค่าเฉลี่ย (ทุกสีใช้มาตราส่วนเดียวกัน) ขีดดำคือเกณฑ์ · หน่วย mcd/m²/lx · ค่าเฉลี่ยสูงกว่าเกณฑ์ไม่ได้แปลว่าทุกจุดผ่าน', M, y + 14, 23, { c: '#555' }); y += 46;
      { const f = bad.length ? `จุดที่ ${bad.slice(0, 40).map(p => p.no).join(', ')}` + (bad.length > 40 ? ` และอีก ${bad.length - 40} จุด` : '') + ' (รายละเอียดในหน้าแนบ)' : judged ? 'ไม่มี' : '–', l = wrap(f, IN - 250, 27); text('จุดที่ไม่ผ่าน', M, y + 28, 28, { b: 1, c: bad.length ? '#b3261e' : '#1b1c1d' }); l.forEach((t, k) => text(t, M + 210, y + 28 + k * 37, 27)); y += l.length * 37 + 24; }
      { const l = d.t.cm ? wrap(d.t.cm, IN - 330, 26).slice(0, 6) : [''], h = 72 + l.length * 38; g.strokeStyle = '#1b1c1d'; g.lineWidth = 2.5; g.strokeRect(M, y, IN, h); text('สรุปผลทั้งโครงการ', M + 16, y + 44, 28, { b: 1 }); let x = M + 310; DECIDE.forEach(s => { g.lineWidth = 2.5; g.strokeRect(x, y + 20, 28, 28); text(s, x + 40, y + 44, 28); g.font = '400 28px Sarabun'; x += 40 + g.measureText(s).width + 60; }); text('ความเห็น', M + 16, y + 90, 27, { b: 1 }); if (d.t.cm) l.forEach((t, k) => text(t, M + 310, y + 90 + k * 38, 26)); else { g.setLineDash([3, 6]); g.lineWidth = 1.5; g.beginPath(); g.moveTo(M + 310, y + 94); g.lineTo(W - M - 20, y + 94); g.stroke(); g.setLineDash([]); } y += h; }
      y = Math.max(y + 100, Math.min(END - 130, y + 140)); signs(d.t).forEach(([a, n, p], j) => [`ลงชื่อ ........................................ ${a}`, `(${n || ' '.repeat(60)})`, `ตำแหน่ง ${p || '........................................'}`].forEach((s, k) => text(s, M + IN * (j ? .75 : .25), y + k * 44, 27, { a: 'center' })));
    }
  }
  const name = (d, ext) => 'สะท้อนแสง ' + (d.name || 'โครงการ').replace(/[^\p{L}\p{M}\p{N} ._-]+/gu, '-').replace(/\s+/g, ' ').trim().slice(0, 80) + '.' + ext;
  root.RLREPORT = { build, excel, pdf, name, photoUrls: d => [...new Set(photoPts(d).flatMap(p => [p.photo, p.line]).filter(Boolean))], preload: () => { lib('ExcelJS').catch(() => {}); lib('jspdf').catch(() => {}); fonts(); } };
})(globalThis);
