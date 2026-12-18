/* ============ 解析勤務表 ============ */
const PAIRED = { '51': '92' };          // 51 車與 92 車共用人員：出 92 救護不算衝突
const AMB = ['91', '92'];
// 名稱含這些字的備註勤務是在分隊裡做的，不算外勤（要調整就改這一行）
const IN_STATION = /抽查|審核|影像|分隊常訓|分隊備勤/;

function cellAt(ws, r, c) { return ws[XLSX.utils.encode_cell({ r, c })]; }
function text(ws, r, c) { const x = cellAt(ws, r, c); return x == null || x.v == null ? '' : String(x.v); }
function norm(s) { return String(s).replace(/\s+/g, ''); }

function findRow(ws, range, test) {
  for (let r = range.s.r; r <= range.e.r; r++) if (test(norm(text(ws, r, 0)))) return r;
  return -1;
}
function findCell(ws, range, test, r0 = range.s.r, r1 = range.e.r) {
  for (let r = r0; r <= r1; r++) for (let c = 0; c <= Math.min(range.e.c, 40); c++)
    if (test(norm(text(ws, r, c)))) return { r, c };
  return null;
}

/* 把「12.47」「1.3.14.16」「41.4」這類儲存格拆成編號；數字儲存格最後一碼只有一位數時可能被 Excel 吃掉結尾的 0 */
function parseIds(cell, ctx, where) {
  if (!cell || cell.v == null || cell.v === '') return [];
  const isNum = cell.t === 'n';
  const raw = String(cell.v).trim();
  const toks = raw.split(/[.\s、,，/]+/).filter(t => /^\d+$/.test(t));
  if (!isNum || toks.length < 2) return toks;
  const last = toks[toks.length - 1];
  if (last.length === 1) {
    const a = last, b = last + '0';
    const okA = ctx.people[a] && ctx.onDuty.has(a), okB = ctx.people[b] && ctx.onDuty.has(b);
    if (okB && !okA) toks[toks.length - 1] = b;
    else if (okA && okB) ctx.warnings.push(`${where}「${raw}」最後一碼可能是 ${a} 號或 ${b} 號（Excel 會吃掉結尾的 0），暫定 ${a} 號，請確認。`);
  }
  return toks;
}

function parseRoster(wb) {
  const ws = wb.Sheets['119'] || wb.Sheets[wb.SheetNames[0]];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const ctx = { people: {}, onDuty: new Set(), warnings: [] };

  const title = text(ws, 0, 0);
  const dateM = title.match(/日期[:：]\s*([^\s]+)/);
  const date = dateM ? dateM[1] : '';

  // 時段表頭（第 2 列 C..Z）
  const hdrRow = findRow(ws, range, s => s.startsWith('勤務項目'));
  const slots = [];
  for (let c = 2; c <= 25; c++) slots.push(text(ws, hdrRow, c).trim() || `${c}`);

  // 人員對照表
  const pr0 = findRow(ws, range, s => s.includes('服勤人員對照表'));
  const pr1 = findRow(ws, range, s => s.includes('救災任務編組表'));
  for (let r = pr0 + 1; r < pr1; r++) {
    const team = norm(text(ws, r, 0));
    for (let c = 1; c < 30; c++) {
      const id = norm(text(ws, r, c)), name = text(ws, r, c + 1).trim();
      if (/^\d+$/.test(id) && name && !/^\d+$/.test(name)) ctx.people[id] = { id, name, team };
    }
  }

  // 備勤 / 休假
  const rB = findRow(ws, range, s => s.startsWith('備勤人員'));
  const backupTxt = text(ws, rB, 1).split('合計')[0];
  backupTxt.split(/[.\s、,，]+/).filter(t => /^\d+$/.test(t)).forEach(t => ctx.onDuty.add(t));

  const leave = {}; // id -> 事由
  const rL = findRow(ws, range, s => s.startsWith('輪休人員'));
  text(ws, rL, 1).split(/[.\s、,，]+/).filter(t => /^\d+$/.test(t)).forEach(t => leave[t] = '輪休');
  const LEAVE_WORDS = ['陪產假', '公假', '補休', '外宿', '超勤補休', '休假', '婚(喪)假', '病假', '事假'];
  for (let r = rB; r <= rL + 2; r++) for (let c = 2; c < 30; c++) {
    const lab = norm(text(ws, r, c));
    if (LEAVE_WORDS.includes(lab)) {
      const nxt = cellAt(ws, r, c + 1);
      if (nxt && /\d/.test(String(nxt.v)) && !String(nxt.v).includes('編號'))
        String(nxt.v).split(/[.\s、,，]+/).filter(t => /^\d+$/.test(t)).forEach(t => leave[t] = lab);
    }
  }

  // 每時段：值班、91、92、休息
  const rows = {
    duty: findRow(ws, range, s => s === '值班'),
    a91: findRow(ws, range, s => s.includes('救護91')),
    a92: findRow(ws, range, s => s.includes('救護92')),
    rest: findRow(ws, range, s => s.startsWith('休息時間')),
  };
  const perSlot = slots.map((label, i) => {
    const c = 2 + i;
    return {
      label,
      duty: parseIds(cellAt(ws, rows.duty, c), ctx, `${label} 值班`),
      a91: parseIds(cellAt(ws, rows.a91, c), ctx, `${label} 救護91`),
      a92: parseIds(cellAt(ws, rows.a92, c), ctx, `${label} 救護92`),
      rest: parseIds(cellAt(ws, rows.rest, c), ctx, `${label} 休息`),
    };
  });

  // 勤務表本身的矛盾：同時段又救護又休息、排了不在當日備勤名單的人
  const issues = new Map();   // 訊息 -> 時段清單
  const note = (msg, label) => { if (!issues.has(msg)) issues.set(msg, []); issues.get(msg).push(label); };
  perSlot.forEach(p => {
    const amb = [...p.a91, ...p.a92];
    amb.filter(id => p.rest.includes(id)).forEach(id => note(`${id} 號同時排在救護和休息`, p.label));
    p.duty.filter(id => p.rest.includes(id)).forEach(id => note(`${id} 號同時排在值班和休息`, p.label));
    for (const [k, nmK] of [['duty', '值班'], ['a91', '救護91'], ['a92', '救護92'], ['rest', '休息']])
      p[k].filter(id => !ctx.onDuty.has(id)).forEach(id =>
        note(`${id} 號${ctx.people[id] ? '不在當日備勤名單' : '不在人員對照表'}，卻排在${nmK}`, p.label));
  });
  for (const [msg, ls] of issues)
    ctx.warnings.push(`勤務表矛盾：${msg}（${ls.length > 3 ? ls.slice(0, 3).join('、') + ` 等 ${ls.length} 個時段` : ls.join('、')}），請確認。`);

  // 救災任務編組表（基本盤）
  const vehicles = [];
  const rEnd = findRow(ws, range, s => s.startsWith('勤務變更紀錄表'));
  const cleanRole = s => s.trim().replace(/[\d/]+$/, '').replace(/\/\d+$/, '') || s.trim();
  for (let r = pr1 + 2; r < (rEnd > 0 ? rEnd : pr1 + 8); r++) {
    const addVeh = (nameCol, pairs) => {
      const vn = text(ws, r, nameCol).trim();
      if (!vn) return;
      const num = (vn.match(/烏日\s*(\d+)/) || [])[1] || vn;
      const pos = [];
      for (const [ci, cr] of pairs) {
        const role = text(ws, r, cr).trim();
        if (!role) continue;
        const ids = parseIds(cellAt(ws, r, ci), ctx, `編組 ${vn} ${role}`);
        pos.push({ role: cleanRole(role), base: ids[0] || null });
      }
      vehicles.push({ name: vn.replace(/\s+/g, ' '), num, pos });
    };
    addVeh(0, [[2, 3], [5, 6], [8, 9], [11, 12], [14, 15]]);
    addVeh(17, [[20, 21], [23, 24]]);
  }

  // 火警值班、公差
  const grab = label => {
    const at = findCell(ws, range, s => s.startsWith(label), pr1, range.e.r);
    if (!at) return [];
    for (let c = at.c + 1; c <= at.c + 4; c++) {
      const x = cellAt(ws, at.r, c);
      if (x && /\d/.test(String(x.v))) return parseIds(x, ctx, label);
    }
    return [];
  };
  const fireWatch = grab('火警值班');
  const errand = grab('公差');

  const outside = parseOutside(ws, range, slots, ctx);

  return { date, slots, perSlot, vehicles, fireWatch, errand, leave, outside, ...ctx };
}

/* 外勤：依「勤務分析」專案規則
   - 來源：「備註」與「搶救演練及訓練」兩格（C 欄），每筆格式「起-迄時勤務名稱:人員編號」，以兩個以上空白或換行分隔
   - 只有寫明人員編號的才算外出；未寫人員（如全員在隊訓練）不算外勤
   - 半點向外擴成整點（11:30-14 → 11-12、12-13、13-14）
   - 同一人同時段重疊時，時段較短的勤務優先 */
function parseOutside(ws, range, slots, ctx) {
  // 「時」可省略：同仁常寫成「19-20抽查…:4」「0930-1500支援…:2.21」
  const DUTY = /^(\d{1,4})-(\d{1,4})(?:時\s*([^:：]+?)|\s*([^:：\d時][^:：]*?))(?:[:：](.+))?$/;   // 有「時」：之後全是名稱（可數字開頭，如 51車驗收）
  const clock = (v, isEnd) => {
    v = v.trim();
    let h, m;
    if (v.length <= 2) { h = +v; m = 0; } else { h = +v.slice(0, -2); m = +v.slice(-2); }
    if (h === 24) return isEnd && !m ? 0 : null;
    if (h < 0 || h > 23 || m < 0 || m > 59) return null;
    if (isEnd && m) h = (h + 1) % 24;
    return h;
  };
  const byStart = {};
  slots.forEach((l, i) => { const h = parseInt(l, 10); if (!isNaN(h)) byStart[h] = i; });
  const slotIdx = (s, e) => {
    const out = []; let h = s;
    for (let k = 0; k < 24; k++) { if (h === e) return out; if (!(h in byStart)) return []; out.push(byStart[h]); h = (h + 1) % 24; }
    return [];
  };
  const duties = [];
  for (const label of ['備註', '搶救演練及訓練']) {
    const r = findRow(ws, range, s => s.startsWith(label));
    if (r < 0) continue;
    for (const raw of text(ws, r, 2).split(/\s{2,}|\n+/)) {
      const t = raw.trim(); if (!t) continue;
      const m = t.match(DUTY);
      if (!m) {
        // 只有寫了人員編號、卻讀不懂的才提醒（例如跨日寫法）；沒寫人員的本來就不算外勤
        const who = (t.match(/[:：](.+)$/) || [])[1] || '';
        const onDutyIds = (who.match(/(?<!\d)\d{1,2}(?!\d)/g) || []).map(x => String(+x)).filter(id => ctx.onDuty.has(id));
        if (onDutyIds.length) ctx.warnings.push(`${label}「${t}」時間格式讀不懂，${onDutyIds.join('、')} 號未列入外勤，請手動拖到外勤欄。`);
        continue;
      }
      const ids = [...new Set(((m[5] || '').match(/(?<!\d)\d{1,2}(?!\d)/g) || []).map(x => String(+x)))];
      if (!ids.length) continue;                       // 沒寫人員＝在隊，不算外勤
      const dutyName = (m[3] || m[4]).trim();
      if (IN_STATION.test(dutyName)) continue;             // 在隊勤務（抽查影像、分隊常訓…）不算外勤
      const s = clock(m[1], false), e = clock(m[2], true);
      const idx = s == null || e == null ? [] : slotIdx(s, e);
      if (!idx.length) { ctx.warnings.push(`${label}「${t}」時間無法對應時段，未列入外勤。`); continue; }
      duties.push({ name: dutyName, ids: ids.filter(id => ctx.onDuty.has(id)), idx });
    }
  }
  const outside = slots.map(() => []);
  const taken = slots.map(() => ({}));
  duties.sort((a, b) => a.idx.length - b.idx.length);  // 較短者優先
  for (const d of duties) for (const i of d.idx) for (const id of d.ids) {
    if (taken[i][id]) continue;
    taken[i][id] = d.name; outside[i].push({ id, duty: d.name });
  }
  outside.forEach(list => list.sort((a, b) => a.duty.localeCompare(b.duty) || a.id - b.id));
  return outside;
}
