// สร้างรายงาน IRI เป็น Excel และ PDF จากผลคำนวณบนหน้า
(function (root) {
  const LIB = { ExcelJS: 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js', jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@4.2.1/dist/jspdf.umd.min.js' }, wait = {};
  const lib = n => root[n] ? Promise.resolve(root[n]) : wait[n] ??= new Promise((ok, no) => { const s = document.createElement('script'); s.src = LIB[n]; s.onload = () => ok(root[n]); s.onerror = () => { delete wait[n]; s.remove(); no(new Error('โหลดตัวสร้างไฟล์ไม่ได้ ตรวจอินเทอร์เน็ตแล้วลองใหม่')); }; document.head.append(s); });
  const km = IRI.km, f2 = v => v === null ? '–' : (Math.round(v * 100 + 1e-7) / 100).toFixed(2), res = p => p === null ? 'ยังไม่ตัดสิน' : p ? 'ผ่าน' : 'ไม่ผ่าน';
  const why = b => [b.bridge && `สะพาน ${b.bridge}`, b.t && `ทางแยก ${b.t}`, b.g && `ทางเบี่ยง ${b.g}`, b.x && `หลุม/เบรก ${b.x}`, b.lowQ && `คุณภาพต่ำ ${b.lowQ}`, b.tail && 'เศษท้ายไฟล์ 1'].filter(Boolean).join(', ');
  const surf = t => t.limit === 2 ? 'แอสฟัลต์ (AC)' : 'คอนกรีต (CC)';
  const SRC = { LANE_IRI: 'LANE_IRI', RWP_IRI: 'ค่าล้อขวา (RWP_IRI)', LWP_IRI: 'ค่าล้อซ้าย (LWP_IRI)' };
  const method = (t, R) => { const u = [...new Set(R.map(x => x.r.src))]; return (u.length === 1 ? SRC[u[0]] : R.map(x => `${x.f.lane} ${SRC[x.r.src]}`).join(', ')) + (t.corr ? ` ปรับ${t.corr < 0 ? 'ลง' : 'ขึ้น'} ${Math.abs(t.corr)}` : ' ไม่ปรับค่า'); };
  const cuts = t => [t.cut.b && 'สะพาน', t.cut.t && 'ทางแยก', t.cut.g && 'ทางเบี่ยง', t.cut.x && `รอบหลุม/เบรก ±${t.xr} ม.`].filter(Boolean);
  function notes(t, R) {
    const n = [];
    for (const right of [true, false]) { const q = R.filter(x => x.r.one && x.r.rightOk === right); if (!q.length) continue; const has = right ? 'ขวา' : 'ซ้าย', half = q[0].r.half;
      n.push(`เลเซอร์${right ? 'ซ้าย' : 'ขวา'}ไม่มีข้อมูล (${q.map(x => x.f.lane).join(', ')}) ${half ? `ค่า LANE_IRI จากเครื่องจึงเป็นครึ่งหนึ่งของค่าล้อ${has}` + (t.corr > 0 ? '' : ' และยังไม่ได้ปรับค่าขึ้น จึงยังไม่ตัดสินผล') : `ผลนี้มาจากล้อ${has}ข้างเดียว`}`); }
    R.filter(x => x.r.none).forEach(x => n.push(`${x.f.lane}: ไม่มีข้อมูลเลเซอร์ทั้งสองล้อ คำนวณ IRI ไม่ได้`));
    if (t.missing.length) n.push(`ยังไม่ได้กรอก กม. รอบล้อที่ 0 ของ ${t.missing.join(' และ ')} ค่านี้คิดจากทั้งไฟล์ ยังไม่ได้ตัดตาม กม. โครงการ และ กม. ที่แสดงเป็นระยะชั่วคราว`);
    if (t.range.length) n.push(`ยังไม่ได้กรอก${t.range.join(' และ ')}โครงการ ค่าเฉลี่ยคิดจากระยะที่วัดทั้งหมด อาจรวมถนนนอกโครงการ`);
    if (t.corr) n.push(`ค่าปรับ ${IRI.signed(t.corr)} เหตุผล: ${t.why || 'ยังไม่ระบุ'}`);
    const L = R.find(x => x.f.lane === 'LT'), Rt = R.find(x => x.f.lane === 'RT'), g = L && Rt && !t.missing.length ? IRI.suggestZero(L.f, Rt.f, t.lt) : null;
    if (g && Math.abs(t.rt - g.zero) > 60) n.push(`กม. ของ LT กับ RT ไม่สอดคล้องกันราว ${Math.abs(t.rt - g.zero).toLocaleString('en-US')} ม. เมื่อเทียบตำแหน่งสะพาน ต้องยืนยัน กม. ก่อนใช้ผล`);
    R.forEach(x => x.r.badEvents.length && n.push(`${x.f.lane}: รหัสเข้า–ออกไม่ครบคู่ (${x.r.badEvents.join(', ')})`));
    const c = cuts(t);
    n.push(`${c.length ? 'ตัดจุดวัด 5 ม. ที่อยู่บน/ใน' + c.join(', ') + ' และ' : 'ตัด'}จุดที่คุณภาพต่ำกว่า ${t.minQ} ช่วงที่เหลือไม่ถึง 5 จุดไม่ตัดสินผล`);
    const o = R.filter(x => x.r.cnt.out).map(x => `${x.f.lane} ${x.r.cnt.out}`); if (o.length) n.push(`ไม่ใช้จุดที่อยู่นอก กม. โครงการ: ${o.join(', ')} จุด`);
    return n;
  }
  const signs = t => [['ผู้ตรวจวัด', t.p1, t.t1], ['ผู้ตรวจสอบ', t.p2, t.t2]], num = v => v === null ? '' : +f2(v), zero = (t, f) => t.missing.includes(f.lane) ? '' : km(f.lane === 'RT' ? t.rt : t.lt), stat = b => !b.n ? 'ตัดทั้งช่วง' : b.n < 5 ? 'จุดน้อย' : res(b.pass);
  // แถวที่จะเขียนลงชีต (แถวแรกคือหัวตาราง)
  const summaryRows = (t, R) => [['โครงการ', 'ฝั่ง', 'รหัสการวัด', 'วันที่วัด', 'รถ', 'ผู้วัด', 'กม. รอบล้อที่ 0', 'กม. เริ่ม', 'กม. สิ้นสุด', 'ชนิดผิว', 'เกณฑ์', 'ค่าที่ใช้', 'ค่าปรับ', 'เหตุผลค่าปรับ', 'สิ่งที่ตัดออก', 'IRI ก่อนปรับ', 'IRI เฉลี่ย', 'ผล', 'ช่วงผ่าน', 'ช่วงที่ตัดสิน', 'จุดที่ใช้', 'จุดทั้งหมด', 'ล้อซ้ายเฉลี่ย', 'ล้อขวาเฉลี่ย', 'เลเซอร์ที่มีข้อมูล', 'เลขที่รายงาน', 'ผู้ตรวจวัด', 'ตำแหน่งผู้ตรวจวัด', 'ผู้ตรวจสอบ', 'ตำแหน่งผู้ตรวจสอบ', 'ไฟล์'],
    ...R.map(({ f, r }) => { const v = r.bins.filter(b => b.pass !== null); return [t.name, f.lane, f.id, f.date, f.vehicle, f.operator, zero(t, f), km(t.start), km(t.end), surf(t), t.limit, r.src, t.corr, t.why, cuts(t).join(', '), num(r.raw), num(r.avg), r.avg === null ? '' : res(r.pass), v.filter(b => b.pass).length, v.length, r.cnt.used, r.cnt.total, num(r.lwp), num(r.rwp), r.lasers, t.no, t.p1, t.t1, t.p2, t.t2, f.file]; })];
  const binRows = (t, R) => [['โครงการ', 'รหัสการวัด', 'ฝั่ง', 'ช่วงที่', 'จาก กม.', 'ถึง กม.', 'จุดที่ใช้', 'IRI ก่อนปรับ', 'IRI', 'ผล', 'จุดที่ตัด'], ...R.flatMap(({ f, r }) => r.bins.map(b => [t.name, f.id, f.lane, b.k + 1, km(b.from), km(b.to), b.n, num(b.raw), num(b.iri), stat(b), why(b)]))];
  function rows(R) { const m = new Map(); R.forEach(({ r }, i) => r.bins.forEach(b => { if (!m.has(b.k)) m.set(b.k, { k: b.k, from: b.from, to: b.to, c: [] }); m.get(b.k).c[i] = b; })); return [...m.values()].sort((a, b) => a.k - b.k); }
  // กราฟหนึ่งฝั่ง วาดลง canvas (ใช้ทั้ง PDF และ Excel)
  function plot(g, x, y, w, h, t, R, i, px) {
    const { f, r } = R[i]; let a = Infinity, z = -Infinity, top = 4; R.forEach(q => q.r.bins.forEach(b => { a = Math.min(a, b.from); z = Math.max(z, b.to); if (b.iri) top = Math.max(top, Math.ceil(b.iri)); }));
    const l = x + px * 2, rr = x + w - px, tp = y + px * 1.9, bt = y + h - px * 1.6, X = v => l + (v - a) / (z - a) * (rr - l), Y = v => bt - v / top * (bt - tp);
    g.textBaseline = 'alphabetic'; g.fillStyle = '#1b1c1d'; g.font = `700 ${px * 1.1}px Sarabun`; g.textAlign = 'left'; g.fillText(`${f.lane}  (${f.id})`, x, y + px * 1.1);
    const C = k => IRI.KINDS.find(q => q.k === k).color, vl = (v, w, dash) => { g.lineWidth = px * w; g.setLineDash(dash ? [px * .3, px * .3] : []); g.beginPath(); g.moveTo(X(v), tp); g.lineTo(X(v), bt); g.stroke(); g.setLineDash([]); };
    r.zones.forEach(q => { const p = Math.max(q.from, a), e = Math.min(q.to, z); if (e <= p) return; g.globalAlpha = .28; g.fillStyle = C(q.k); g.fillRect(X(p), tp, X(e) - X(p), bt - tp); g.globalAlpha = 1; g.strokeStyle = C(q.k); if (p === q.from) vl(p, .08); if (e === q.to) vl(e, .08); });
    r.marks.filter(q => q.pos >= a && q.pos <= z).forEach(q => { if (q.k === 'x' && t.cut.x) { const p = Math.max(a, q.pos - t.xr), e = Math.min(z, q.pos + t.xr); g.globalAlpha = .28; g.fillStyle = C('x'); g.fillRect(X(p), tp, X(e) - X(p), bt - tp); g.globalAlpha = 1; } g.strokeStyle = C(q.k); vl(q.pos, .16, q.odd); });
    g.font = `400 ${px * .9}px Sarabun`; g.lineWidth = px * .06;
    for (let v = 0; v <= top; v++) { g.strokeStyle = '#c9c9c4'; g.beginPath(); g.moveTo(l, Y(v)); g.lineTo(rr, Y(v)); g.stroke(); g.fillStyle = '#444'; g.textAlign = 'right'; g.fillText(v, l - px * .5, Y(v) + px * .3); }
    g.textAlign = 'center'; const st = z - a > 12000 ? 2000 : 1000; for (let v = Math.ceil(a / st) * st; v <= z; v += st) g.fillText(km(v), Math.min(X(v), rr - px), bt + px * 1.2);
    g.strokeStyle = '#b3261e'; g.lineWidth = px * .13; g.setLineDash([px * .6, px * .4]); g.beginPath(); g.moveTo(l, Y(t.limit)); g.lineTo(rr, Y(t.limit)); g.stroke(); g.setLineDash([]);
    g.strokeStyle = '#1b1c1d'; g.beginPath(); let pk = null; r.bins.forEach(b => { if (!b.n) { pk = null; return; } const c = [X((b.from + b.to) / 2), Y(b.iri)]; pk === b.k - 1 ? g.lineTo(...c) : g.moveTo(...c); pk = b.k; }); g.stroke();
    r.bins.forEach(b => { if (b.n) { g.fillStyle = b.pass === false ? '#b3261e' : '#1b1c1d'; g.beginPath(); g.arc(X((b.from + b.to) / 2), Y(b.iri), px * .24, 0, 7); if (b.n < 5) { g.fillStyle = '#fff'; g.fill(); g.stroke(); } else g.fill(); } });
  }
  // แถวคำอธิบายสีใต้กราฟ คืนค่าความสูงที่ใช้
  function drawLegend(g, x, y, w, px, t, R) {
    const it = [...IRI.legend(R, t).filter(q => q.here).map(q => ({ s: q.name + (q.use ? ` (${q.use})` : ''), c: q.color, t: q.band ? 'band' : 'line' })), { s: 'เกณฑ์', c: '#b3261e', t: 'dash' }, { s: 'เกินเกณฑ์', c: '#b3261e', t: 'dot' }, { s: 'จุดน้อย ไม่ตัดสิน', c: '#1b1c1d', t: 'ring' }];
    let cx = x, cy = y; g.font = `400 ${px}px Sarabun`; g.textBaseline = 'alphabetic'; g.textAlign = 'left';
    it.forEach(q => { const tw = g.measureText(q.s).width + px * 2.1; if (cx > x && cx + tw > x + w) { cx = x; cy += px * 1.6; } const m = cy - px * .35, k = cx + px * .75; g.strokeStyle = g.fillStyle = q.c; g.lineWidth = px * .13;
      if (q.t === 'band') { g.globalAlpha = .28; g.fillRect(cx, m - px * .45, px * 1.5, px * .9); g.globalAlpha = 1; for (const e of [cx, cx + px * 1.5]) { g.beginPath(); g.moveTo(e, m - px * .45); g.lineTo(e, m + px * .45); g.stroke(); } }
      else if (q.t === 'line') { g.lineWidth = px * .2; g.beginPath(); g.moveTo(k, m - px * .45); g.lineTo(k, m + px * .45); g.stroke(); }
      else if (q.t === 'dash') { g.setLineDash([px * .4, px * .25]); g.beginPath(); g.moveTo(cx, m); g.lineTo(cx + px * 1.5, m); g.stroke(); g.setLineDash([]); }
      else { g.beginPath(); g.arc(k, m, px * .28, 0, 7); q.t === 'ring' ? g.stroke() : g.fill(); }
      g.fillStyle = '#333'; g.fillText(q.s, cx + px * 1.9, cy); cx += tw + px * 1.2; });
    return cy - y + px * 1.6;
  }
  const fonts = () => Promise.all(['400 20px Sarabun', '700 20px Sarabun'].map(f => document.fonts.load(f, 'กม.IRI 12'))).catch(() => {});
  const canvas = (w, h) => { const c = document.createElement('canvas'); c.width = w; c.height = h; const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, w, h); return [c, g]; };

  async function excel(t, R) {
    const X = await lib('ExcelJS'); await fonts(); const wb = new X.Workbook(), F = { name: 'Tahoma', size: 10 }, line = { style: 'thin', color: { argb: 'FFBFBFBF' } }, box = { top: line, bottom: line, left: line, right: line };
    const fill = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + c } }), mid = { horizontal: 'center', vertical: 'middle', wrapText: true };
    const put = (w, a, v, o = {}) => { const c = w.getCell(a); c.value = v; c.font = { ...F, ...o.font }; if (o.fill) c.fill = fill(o.fill); if (o.fmt) c.numFmt = o.fmt; if (o.box !== false) c.border = box; c.alignment = o.align || mid; return c; };
    const head = (w, r, v) => v.forEach((x, i) => put(w, w.getCell(r, i + 1).address, x, { font: { bold: true, color: { argb: 'FFFFFFFF' } }, fill: '232527' }));
    const page = (l, n) => ({ pageSetup: { paperSize: 9, orientation: l ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: n ? '1:1' : undefined } });
    const pg = page(); pg.pageSetup.fitToHeight = 1; const S = wb.addWorksheet('สรุป', pg), T = wb.addWorksheet('ราย 100 ม.', { ...page(1, 1), views: [{ state: 'frozen', ySplit: 1 }] }), left = { horizontal: 'left', vertical: 'middle', wrapText: true };
    S.columns = [{ width: 36 }, { width: 24 }, { width: 24 }];
    S.mergeCells('A1:C1'); S.mergeCells('A9:C9'); put(S, 'A1', 'รายงานผลตรวจวัดค่าความขรุขระผิวทาง (IRI)', { font: { bold: true, size: 14 }, box: false, align: left });
    S.mergeCells('A2:C2'); put(S, 'A2', 'เลขที่รายงาน ' + (t.no || '........................'), { box: false, align: left });
    const info = [['โครงการ', t.name], ['ชนิดผิว', surf(t)], ['วิธีคิด', method(t, R)], ['กม. โครงการ', `${km(t.start)} – ${km(t.end)}${t.missing.length || t.range.length ? ' (ชั่วคราว กรอก กม. ยังไม่ครบ)' : ''}`], ['เกณฑ์ IRI (ไม่เกิน)', t.limit], ['ค่าปรับ (+ ขึ้น / − ลง)', t.corr]];
    info.forEach(([a, v], i) => { const r = i + 3, inp = i > 3; put(S, 'A' + r, a, { font: { bold: true }, align: left }); S.mergeCells(`B${r}:C${r}`); put(S, 'B' + r, v, { align: left, fill: inp ? 'FFF2CC' : undefined, font: inp ? { color: { argb: 'FF0000FF' } } : {}, fmt: inp ? '0.00' : undefined }); });
    put(S, 'A9', 'ช่องสีเหลืองแก้ได้ ผลทั้งไฟล์คำนวณใหม่เอง', { box: false, align: left, font: { color: { argb: 'FF7F7F7F' } } });
    const L = '$B$7', C = '$B$8', bins = rows(R), last = bins.length + 1;
    head(T, 1, ['ช่วงที่', 'จาก กม.', 'ถึง กม.', ...R.flatMap(x => ['จุดที่ใช้', 'IRI', 'ผล', 'จุดที่ตัด'].map(h => `${x.f.lane}\n${h}`))]); T.getRow(1).height = 32;
    T.columns = [{ width: 8 }, { width: 11 }, { width: 11 }, ...R.flatMap(() => [{ width: 9 }, { width: 9 }, { width: 12 }, { width: 24 }])];
    const D = R.map(({ f, r }) => { const w = wb.addWorksheet('ข้อมูลดิบ ' + f.lane, { ...page(0, 1), views: [{ state: 'frozen', ySplit: 1 }] });
      head(w, 1, ['CHAINAGE', 'กม.จริงปลายจุด (ม.)', 'SPEED', 'LANE_IRI', 'RWP_IRI', 'RWP_QUALITY', 'LWP_IRI', 'LWP_QUALITY', 'สถานะ', 'ช่วงที่']); w.columns = [11, 12, 9, 10, 10, 14, 10, 14, 16, 9].map(width => ({ width }));
      r.pts.forEach((p, i) => { const q = f.rows[i], row = w.addRow([q[0], p.pos, q[4], q[1], q[2], q[3] < 0 ? null : q[3], q[6] < 0 ? null : q[5], q[6] < 0 ? null : q[6], p.st, p.k === null ? null : p.k + 1]); row.font = F; row.getCell(7).numFmt = row.getCell(4).numFmt = row.getCell(5).numFmt = '0.00'; row.getCell(1).numFmt = row.getCell(2).numFmt = '0.0'; });
      const n = r.pts.length + 1, c = x => `'${w.name}'!$${x}$2:$${x}$${n}`; return { v: c({ LANE_IRI: 'D', RWP_IRI: 'E', LWP_IRI: 'G' }[r.src]), k: c('J'), st: c('I'), rw: c('E'), lw: c('G') }; });
    bins.forEach((x, i) => { const r = i + 2; put(T, 'A' + r, x.k + 1); put(T, 'B' + r, km(x.from)); put(T, 'C' + r, km(x.to));
      R.forEach(({ r: rr }, j) => { const b = x.c[j], [n, v, p, w] = [0, 1, 2, 3].map(z => T.getCell(r, 4 + j * 4 + z).address), d = D[j];
        const cnt = `COUNTIFS(${d.k},$A${r},${d.st},"ใช้คิด")`, any = b ? '' : 'ไม่ได้วัด';
        put(T, n, { formula: cnt, result: b ? b.n : 0 }); put(T, v, { formula: `IF(${n}=0,"",ROUND(AVERAGEIFS(${d.v},${d.k},$A${r},${d.st},"ใช้คิด")+'สรุป'!${C},2))`, result: b && b.n ? +f2(b.iri) : '' }, { fmt: '0.00', font: { bold: true } });
        put(T, p, { formula: `IF(COUNTIF(${d.k},$A${r})=0,"ไม่ได้วัด",IF(${n}=0,"ตัดทั้งช่วง",IF(${n}<5,"จุดน้อย",IF(${rr.half ? `'สรุป'!${C}<=0` : 'FALSE'},"ยังไม่ตัดสิน",IF(${v}<='สรุป'!${L},"ผ่าน","ไม่ผ่าน")))))`, result: b ? (!b.n ? 'ตัดทั้งช่วง' : b.n < 5 ? 'จุดน้อย' : res(b.pass)) : any }); put(T, w, b ? why(b) : '', { align: left }); }); });
    R.forEach((_, j) => { const p = T.getColumn(6 + j * 4).letter, ref = `${p}2:${p}${last}`; const cf = (x, c, bg) => ({ type: 'cellIs', operator: 'equal', formulae: [`"${x}"`], style: { font: { color: { argb: 'FF' + c } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FF' + bg } } } }); T.addConditionalFormatting({ ref, rules: [{ ...cf('ไม่ผ่าน', 'B3261E', 'FBE6E4'), priority: 1 }, { ...cf('ผ่าน', '146B3C', 'E2F3E8'), priority: 2 }] }); });
    head(S, 11, ['ผลสรุป', ...R.map(x => `${x.f.lane} (${x.f.id})`)]);
    const lines = [['IRI เฉลี่ยทั้งโครงการ', '0.00'], ['ผล', ''], ['ช่วง 100 ม. ที่ผ่าน', '0'], ['ช่วง 100 ม. ที่ไม่ผ่าน', '0'], ['จุดวัดที่ใช้คิด', '#,##0'], ['จุดวัดทั้งหมด', '#,##0'], ['ล้อซ้ายที่วัดได้ (LWP)', '0.00'], ['ล้อขวาที่วัดได้ (RWP)', '0.00'], ['วันที่วัด', ''], ['รถ / ผู้วัด', ''], ['ไฟล์ต้นทาง', '']];
    lines.forEach(([a], i) => put(S, 'A' + (12 + i), a, { font: { bold: true }, align: left }));
    R.forEach(({ f, r }, j) => { const c = 'BC'[j], d = D[j], p = T.getColumn(6 + j * 4).letter, ref = `'ราย 100 ม.'!$${p}$2:$${p}$${last}`, num = b => r.bins.filter(q => q.pass === b).length;
      [{ formula: `IFERROR(ROUND(AVERAGEIFS(${d.v},${d.st},"ใช้คิด")+${C},2),"")`, result: r.avg === null ? '' : +f2(r.avg) }, { formula: `IF(${c}12="","",IF(${r.half ? `${C}<=0` : 'FALSE'},"ยังไม่ตัดสิน",IF(${c}12<=${L},"ผ่าน","ไม่ผ่าน")))`, result: r.avg === null ? '' : res(r.pass) }, { formula: `COUNTIF(${ref},"ผ่าน")`, result: num(true) }, { formula: `COUNTIF(${ref},"ไม่ผ่าน")`, result: num(false) }, { formula: `COUNTIF(${d.st},"ใช้คิด")`, result: r.cnt.used }, r.cnt.total, ...[['lw', r.lwp], ['rw', r.rwp]].map(([q, v]) => v === null ? 'ไม่มีข้อมูล' : { formula: `IFERROR(ROUND(AVERAGEIFS(${d[q]},${d.st},"ใช้คิด"),2),"")`, result: +f2(v) }), f.date, `${f.vehicle} / ${f.operator}`, f.file]
        .forEach((v, i) => put(S, c + (12 + i), v, { fmt: lines[i][1] || undefined, font: i < 2 ? { bold: true, size: 12 } : {} })); });
    let r = 24; put(S, 'A' + r, 'หมายเหตุ', { font: { bold: true }, box: false, align: left }); notes(t, R).forEach(n => { r++; S.mergeCells(`A${r}:C${r}`); put(S, 'A' + r, '• ' + n, { box: false, align: left }); S.getRow(r).height = 28; });
    r += 2; signs(t).forEach(([a, n, p], j) => { const c = j ? 'B' : 'A'; if (j) [0, 1, 2].forEach(k => S.mergeCells(`B${r + k}:C${r + k}`)); [`ลงชื่อ ........................ ${a}`, `(${n || '                                        '})`, `ตำแหน่ง ${p || '........................'}`].forEach((v, k) => put(S, c + (r + k), v, { box: false })); }); S.getRow(r).height = 30; r += 3;
    const [cv, g] = canvas(1240, 400 * R.length + 110); R.forEach((_, i) => plot(g, 10, 10 + 400 * i, 1220, 380, t, R, i, 22)); drawLegend(g, 20, 400 * R.length + 28, 1200, 21, t, R);
    S.addImage(wb.addImage({ base64: cv.toDataURL('image/png'), extension: 'png' }), { tl: { col: 0, row: r + 1 }, ext: { width: 620, height: 200 * R.length + 55 } });
    return new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  async function pdf(t, R) {
    const { jsPDF } = await lib('jspdf'); await fonts(); const W = 1654, H = 2339, M = 130, IN = W - 2 * M, pages = []; let g, y;
    const text = (s, x, yy, size = 28, o = {}) => { g.font = `${o.b ? 700 : 400} ${size}px Sarabun`; g.fillStyle = o.c || '#1b1c1d'; g.textAlign = o.a || 'left'; g.textBaseline = 'alphabetic'; g.fillText(s, x, yy); };
    const seg = s => root.Intl?.Segmenter ? [...new Intl.Segmenter('th', { granularity: 'word' }).segment(s)].map(q => q.segment) : s.split(/(?<= )/);
    const wrap = (s, w, size, b) => { g.font = `${b ? 700 : 400} ${size}px Sarabun`; const out = []; let l = ''; for (const q of seg(String(s))) { if (l && g.measureText(l + q).width > w) { out.push(l); l = q.trimStart(); } else l += q; } out.push(l); return out; };
    const add = () => { const [c, gg] = canvas(W, H); g = gg; pages.push([c, gg]); y = M; };
    add(); text('รายงานผลตรวจวัดค่าความขรุขระผิวทาง (IRI)', W / 2, y + 30, 46, { b: 1, a: 'center' }); y += 95;
    const kv = (a, v) => { text(a, M, y, 29, { b: 1 }); wrap(v, IN - 250, 29).forEach(l => { text(l, M + 250, y, 29); y += 43; }); };
    if (t.no) kv('เลขที่รายงาน', t.no); kv('โครงการ', t.name || '–'); kv('กม. โครงการ', `${km(t.start)} – ${km(t.end)}${t.missing.length || t.range.length ? ' (ชั่วคราว กรอก กม. ยังไม่ครบ)' : ''}`); kv('ชนิดผิว', `${surf(t)}   เกณฑ์ IRI ไม่เกิน ${t.limit.toFixed(1)} ม./กม.`); kv('วิธีคิด', method(t, R)); y += 14;
    const cols = [IN * .4, ...R.map(() => IN * .6 / R.length)], rowH = 50;
    const tr = (cells, w, o = {}) => { let x = M; if (o.bg) { g.fillStyle = o.bg; g.fillRect(M, y, w.reduce((a, b) => a + b, 0), o.h || rowH); } cells.forEach((c, i) => { const q = typeof c === 'object' ? c : { s: c }, h = o.h || rowH, sz = o.size || 28; if (q.bg) { g.fillStyle = q.bg; g.fillRect(x, y, w[i], h); } g.strokeStyle = '#a9a9a4'; g.lineWidth = 1.5; g.strokeRect(x, y, w[i], h); const al = q.a || (i ? 'center' : o.first || 'left'); text(q.s, al === 'center' ? x + w[i] / 2 : x + 12, y + h / 2 + sz * .4, sz, { a: al, b: q.b || o.b, c: q.c || o.c }); x += w[i]; }); y += o.h || rowH; };
    const col = p => p === null ? {} : p ? { c: '#146b3c', bg: '#e2f3e8' } : { c: '#b3261e', bg: '#fbe6e4' };
    tr(['ผลสรุป', ...R.map(x => x.f.lane)], cols, { bg: '#232527', c: '#fff', b: 1 });
    tr(['IRI เฉลี่ยทั้งโครงการ', ...R.map(x => ({ s: f2(x.r.avg), b: 1 }))], cols); tr(['ผลเทียบเกณฑ์', ...R.map(x => ({ s: x.r.avg === null ? '–' : res(x.r.pass), b: 1, ...col(x.r.pass) }))], cols);
    tr(['ช่วง 100 ม. ที่ผ่าน', ...R.map(x => { const v = x.r.bins.filter(b => b.pass !== null); return x.r.hold ? 'ยังไม่ตัดสิน' : `${v.filter(b => b.pass).length} จาก ${v.length}`; })], cols);
    tr(['ล้อซ้าย / ล้อขวาที่วัดได้', ...R.map(x => [x.r.lwp, x.r.rwp].map(v => v === null ? 'ไม่มี' : f2(v)).join(' / '))], cols); tr(['จุดวัดที่ใช้คิด', ...R.map(x => `${x.r.cnt.used.toLocaleString('en-US')} จาก ${x.r.cnt.total.toLocaleString('en-US')}`)], cols);
    tr(['วันที่วัด', ...R.map(x => x.f.date)], cols); tr(['รถ / ผู้วัด', ...R.map(x => `${x.f.vehicle} / ${x.f.operator}`)], cols); tr(['ไฟล์ต้นทาง', ...R.map(x => x.f.file)], cols); y += 30;
    R.forEach((_, i) => { plot(g, M, y, IN, 335, t, R, i, 25); y += 350; }); y += drawLegend(g, M, y + 12, IN, 24, t, R) + 34;
    text('หมายเหตุ', M, y, 29, { b: 1 }); y += 42; notes(t, R).forEach(n => wrap(n, IN - 30, 27).forEach((l, i) => { if (!i) text('•', M, y, 27); text(l, M + 28, y, 27); y += 39; }));
    let signed = false; const sign = () => { y += 105; signs(t).forEach(([a, n, p], j) => { const x = M + IN * (j ? .75 : .25); [`ลงชื่อ ........................................ ${a}`, `(${n || '                                                            '})`, `ตำแหน่ง ${p || '........................................'}`].forEach((v, k) => text(v, x, y + k * 48, 28, { a: 'center' })); }); signed = true; };
    if (y + 215 < H - 90) sign();
    const u = R.length > 1 ? [.2, .1, .11, .19, .1, .11, .19] : [.3, .18, .2, .32], w = u.map(v => v * IN), hd = () => { text('ค่า IRI ราย 100 เมตร', M, y + 30, 36, { b: 1 }); y += 55; tr(['กม.', ...R.flatMap(x => [`${x.f.lane} IRI`, 'ผล', 'จุดที่ตัด'])], w, { bg: '#232527', c: '#fff', b: 1, first: 'center', size: 26 }); };
    add(); hd();
    for (const x of rows(R)) { if (y + 42 > H - M) { add(); hd(); } tr([`${km(x.from)} – ${km(x.to)}`, ...R.flatMap((_, i) => { const b = x.c[i]; return b ? [{ s: b.n ? f2(b.iri) : '–', b: 1 }, { s: !b.n ? 'ตัดทั้งช่วง' : b.n < 5 ? 'จุดน้อย' : res(b.pass), ...col(b.pass) }, why(b)] : ['–', 'ไม่ได้วัด', '']; })], w, { h: 42, size: 24, first: 'center' }); }
    if (!signed) { if (y + 260 > H - 80) add(); sign(); }
    const doc = new jsPDF({ unit: 'mm', format: 'a4', compress: true }); doc.setProperties({ title: 'IRI ' + t.name });
    pages.forEach(([c, gg], i) => { g = gg; text(`หน้า ${i + 1} / ${pages.length}`, W - M, H - 60, 24, { a: 'right', c: '#555' }); if (i) doc.addPage(); doc.addImage(c.toDataURL('image/png'), 'PNG', 0, 0, 210, 297, undefined, 'FAST'); });
    return doc.output('blob');
  }
  const name = (t, ext) => 'IRI ' + (t.name || 'โครงการ').replace(/[^\p{L}\p{M}\p{N} ._-]+/gu, '-').replace(/\s+/g, ' ').trim().slice(0, 80) + '.' + ext;
  root.REPORT = { excel, pdf, summaryRows, binRows, name, preload: () => { lib('ExcelJS').catch(() => {}); lib('jspdf').catch(() => {}); } };
})(globalThis);
