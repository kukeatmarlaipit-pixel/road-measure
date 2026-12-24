// คำนวณ IRI จากไฟล์ Laser Profiler (.mdb) — ใช้ได้ทั้งหน้าเว็บและตอนทดสอบ
(function (root) {
  const r2 = v => Math.round(v * 100) / 100, r1 = v => Math.round(v * 10) / 10;
  const PAIRS = { b: ['n', 'สะพาน'], t: ['y', 'ทางแยก'], g: ['h', 'ทางเบี่ยง'] };
  // สีตามมาโครในไฟล์ Excel เดิม: band = ช่วง (มีรหัสเข้า–ออก), ที่เหลือเป็นจุดเดียว
  const KINDS = [
    { k: 'b', name: 'สะพาน', color: '#2f6fe4', band: true }, { k: 't', name: 'ทางแยก', color: '#1fa04c', band: true }, { k: 'g', name: 'ทางเบี่ยง', color: '#f28c13', band: true },
    { k: 'x', name: 'หลุม เบรก และอื่น ๆ', color: '#8a2fb0' }, { k: '1', name: 'เข้าโครงการ', color: '#d8b400' }, { k: '2', name: 'สิ้นสุดโครงการ', color: '#e0201b' }, { k: '?', name: 'รหัสที่ไม่รู้จัก', color: '#6b6e72' }];
  // อ่านตารางจากฐานข้อมูลเป็นข้อมูลที่ใช้คำนวณ
  function fromDb(db, fileName) {
    const names = db.getTableNames(), find = p => names.find(n => n.toLowerCase().startsWith(p));
    const ti = find('profiler_iri'), tk = find('keycode_raw'), th = find('survey_header');
    if (!ti) throw new Error('ไม่พบตาราง Profiler_IRI ในไฟล์นี้');
    const rows = db.getTable(ti).getData().map(r => [r1(r.CHAINAGE), r2(r.LANE_IRI), r2(r.RWP_IRI), r.RWP_QUALITY, r.SPEED, r2(r.LWP_IRI), r.LWP_QUALITY]).sort((a, b) => a[0] - b[0]);
    if (!rows.length) throw new Error('ตาราง Profiler_IRI ไม่มีข้อมูล');
    const h = th ? db.getTable(th).getData()[0] || {} : {}, id = String(h.SURVEY_ID || fileName);
    const d = h.SURVEY_DATE, m = (id + ' ' + fileName).match(/(LT|RT)/i);
    return { file: fileName, id, lane: m ? m[1].toUpperCase() : 'LT', date: d instanceof Date ? d.toISOString().slice(0, 16).replace('T', ' ') : String(d || ''),
      vehicle: h.VEHICLE || '', operator: h.OPERATOR || '', length: r1(h.LENGTH || rows[rows.length - 1][0]), rows,
      events: tk ? db.getTable(tk).getData().map(e => [String(e.EVENT).trim(), r1(e.CHAINAGE_END)]).sort((a, b) => a[1] - b[1]) : [] };
  }
  function zones(events) {
    const out = [], bad = [], odd = [];
    for (const k in PAIRS) {
      let open = null;
      for (const [e, c] of events) {
        if (e === k) { if (open !== null) { bad.push(PAIRS[k][1]); odd.push([k, open]); } open = c; }
        else if (e === PAIRS[k][0]) { if (open === null) { bad.push(PAIRS[k][1]); odd.push([k, c]); } else out.push({ k, name: PAIRS[k][1], a: open, b: c }); open = null; }
      }
      if (open !== null) { bad.push(PAIRS[k][1]); odd.push([k, open]); }
    }
    const pair = Object.keys(PAIRS).flatMap(k => [k, PAIRS[k][0]]), marks = events.filter(e => !pair.includes(e[0])).map(([e, c]) => ({ k: ['x', '1', '2'].includes(e) ? e : '?', c })).concat(odd.map(([k, c]) => ({ k, c, odd: true })));
    return { list: out, marks, bad: [...new Set(bad)] };
  }
  const real = (lane, zero, c) => lane === 'RT' ? zero - c : zero + c;
  // set: {start,end,zero,mode:'lane'|'wheel',corr,limit,minQ,step,cut:{b,t,g,x}, xr: ระยะตัดก่อนและหลังหลุม/เบรก (ม.)}
  function calc(f, set) {
    const z = zones(f.events), n = f.rows.length, step = set.step || 100, corr = set.corr || 0;
    const leftOk = f.rows.some(r => r[6] >= 0 && r[5] > 0), rightOk = f.rows.some(r => r[3] >= 0 && r[2] > 0);
    // แหล่งค่า: wheel = เฉพาะล้อที่ติดเลเซอร์ (ติดครบสองล้อใช้ค่าเฉลี่ย LANE_IRI)
    const one = leftOk !== rightOk, none = !leftOk && !rightOk, src = set.mode === 'wheel' && one ? (rightOk ? 'RWP_IRI' : 'LWP_IRI') : 'LANE_IRI', half = one && src === 'LANE_IRI';
    const hold = none || (half && !(corr > 0)); // LANE_IRI ถูกหารครึ่งและยังไม่ปรับ จึงยังไม่ตัดสินผล
    const col = { LANE_IRI: 1, RWP_IRI: 2, LWP_IRI: 5 }[src], qual = r => leftOk && rightOk ? Math.min(r[3], r[6]) : leftOk ? r[6] : r[3];
    const cnt = { total: n, used: 0, lowQ: 0, bridge: 0, t: 0, g: 0, x: 0, out: 0, tail: 0 }, bins = new Map(), pts = []; let sum = 0, sumR = 0, sumL = 0;
    f.rows.forEach((r, i) => {
      const c = r[0], mid = real(f.lane, set.zero, c - 2.5), p = { pos: r1(real(f.lane, set.zero, c)), k: null, st: 'นอกโครงการ' }; pts.push(p);
      if (mid < set.start || mid >= set.end) { cnt.out++; return; }
      const k = Math.floor((mid - set.start) / step); p.k = k;
      if (!bins.has(k)) bins.set(k, { k, from: set.start + k * step, to: Math.min(set.start + (k + 1) * step, set.end), n: 0, sum: 0, bridge: 0, t: 0, g: 0, x: 0, lowQ: 0, tail: 0 });
      const b = bins.get(k), hit = z.list.find(q => set.cut[q.k] && c >= q.a && c <= q.b) || (set.cut.x && z.marks.find(q => q.k === 'x' && c > q.c - set.xr && c - 5 < q.c + set.xr) && { k: 'x', name: 'หลุม/เบรก' });
      if (i === n - 1 && i > 0 && c - f.rows[i - 1][0] < 4.9) { p.st = 'เศษท้ายไฟล์'; cnt.tail++; b.tail++; return; }
      if (!(qual(r) >= set.minQ)) { p.st = 'คุณภาพต่ำ'; cnt.lowQ++; b.lowQ++; return; }
      if (hit) { p.st = hit.name; const w = hit.k === 'b' ? 'bridge' : hit.k; cnt[w]++; b[w]++; return; }
      const v = r[col]; p.st = 'ใช้คิด'; b.n++; b.sum += v; sum += v; sumR += r[2]; sumL += r[5]; cnt.used++;
    });
    const list = [...bins.values()].sort((a, b) => a.k - b.k).map(b => { const raw = b.n ? b.sum / b.n : null, iri = raw === null ? null : raw + corr; return { ...b, raw, iri, pass: hold || b.n < (set.minN || 5) ? null : r2(iri + 1e-9) <= set.limit }; });
    const raw = cnt.used ? sum / cnt.used : null, avg = raw === null ? null : raw + corr;
    return { bins: list, pts, cnt, src, one, none, half, raw, avg, rwp: rightOk && cnt.used ? sumR / cnt.used : null, lwp: leftOk && cnt.used ? sumL / cnt.used : null, lasers: none ? 'ไม่มีข้อมูล' : one ? (rightOk ? 'ขวาข้างเดียว' : 'ซ้ายข้างเดียว') : 'ครบสองล้อ', hold, pass: hold || avg === null ? null : r2(avg + 1e-9) <= set.limit, leftOk, rightOk, zones: z.list.map(q => { const a = real(f.lane, set.zero, q.a), b = real(f.lane, set.zero, q.b); return { ...q, from: Math.min(a, b), to: Math.max(a, b) }; }), marks: z.marks.map(q => ({ ...q, pos: real(f.lane, set.zero, q.c) })), badEvents: z.bad };
  }
  // เทียบตำแหน่งสะพาน LT กับ RT แล้วเสนอ กม. รอบล้อที่ 0 ของ RT
  function suggestZero(lt, rt, zeroLt) {
    const a = zones(lt.events).list.filter(q => q.k === 'b'), b = zones(rt.events).list.filter(q => q.k === 'b').reverse();
    if (!a.length || a.length !== b.length) return null;
    const v = a.flatMap((q, i) => [zeroLt + q.a + b[i].b, zeroLt + q.b + b[i].a]).sort((x, y) => x - y), m = v.length / 2;
    return { zero: Math.round((v[m - 1] + v[m]) / 2), spread: Math.round(v[v.length - 1] - v[0]), bridges: a.length };
  }
  // เติม กม. ชั่วคราวเมื่อยังไม่ได้กรอก (ใช้ระยะในไฟล์) และบอกว่าขาดช่องไหน
  function effective(files, t) {
    const last = f => f.rows[f.rows.length - 1][0], g = l => files.find(f => f.lane === l), L = g('LT'), R = g('RT');
    const lt = t.lt ?? 0, rt = t.rt ?? (R ? Math.round(R.length) : 0), missing = [L && t.lt === null && 'LT', R && t.rt === null && 'RT'].filter(Boolean);
    const lo = Math.min(...files.map(f => f.lane === 'RT' ? rt - last(f) : lt)), hi = Math.max(...files.map(f => f.lane === 'RT' ? rt : lt + last(f)));
    return { ...t, lt, rt, start: (missing.length ? null : t.start) ?? Math.floor(lo / 100) * 100, end: (missing.length ? null : t.end) ?? Math.ceil(hi), missing, range: [t.start === null && 'กม. เริ่ม', t.end === null && 'กม. สิ้นสุด'].filter(Boolean) };
  }
  // คำอธิบายสี: ชนิดที่มีในช่วงที่แสดง และถูกตัดจากค่าเฉลี่ยหรือไม่
  const legend = (R, t) => KINDS.map(q => ({ ...q, here: R.some(({ r }) => r.zones.concat(r.marks).some(z => z.k === q.k)), use: q.band ? (t.cut[q.k] ? 'ตัดออกจากค่าเฉลี่ย' : 'ยังนำมาคิด') : q.k === 'x' ? (t.cut.x ? `ตัดออก ±${t.xr} ม.` : 'ยังนำมาคิด') : '' }));
  const signed = v => (v < 0 ? '−' : '+') + Math.abs(v); // แสดงค่าปรับพร้อมเครื่องหมาย
  const km = m => { const s = Math.round(m), a = Math.abs(s); return (s < 0 ? '-' : '') + Math.floor(a / 1000) + '+' + String(a % 1000).padStart(3, '0'); };
  const parseKm = t => { const s = String(t).trim().replace(/,/g, ''), m = s.match(/^(-?)(\d+)\+(\d{1,3}(?:\.\d+)?)$/); return m ? (m[1] ? -1 : 1) * (+m[2] * 1000 + +m[3]) : s !== '' && isFinite(s) ? +s : NaN; };
  root.IRI = { fromDb, zones, calc, suggestZero, effective, KINDS, legend, signed, km, parseKm };
})(typeof globalThis !== 'undefined' ? globalThis : window);
