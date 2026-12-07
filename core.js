/* 檢驗報告 手機版 — 核心邏輯（讀範本、勾選連動、計算、匯出 xlsm）
   勾選連動規則移植自 PhotoTools2 巨集（CheckClick / ApplyRules / ApplyReverse）。 */
(function (G) {
  'use strict';
  const B0 = '□', B1 = '■';
  const CL = 'CNS12642條文', SM = '檢驗總表', CV = '封面', IM = '衝擊衰減試驗', SW = '鞦韆座椅衝擊吸收';
  const L = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - 1 - m) / 26 | 0; } return s; };
  const colNum = s => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const splitRef = ref => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [colNum(m[1]), +m[2]]; };
  const unesc = s => s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, (_, e) =>
    e === 'lt' ? '<' : e === 'gt' ? '>' : e === 'amp' ? '&' : e === 'quot' ? '"' : e === 'apos' ? "'" :
      String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)));
  const xesc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const b64bytes = b64 => { const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; };
  const isOn = v => String(v == null ? '' : v)[0] === B1;
  const isBox = v => { const c = String(v == null ? '' : v)[0]; return c === B0 || c === B1; };
  const num = v => { if (v === '' || v == null) return null; const n = Number(String(v).trim()); return isFinite(n) && String(v).trim() !== '' ? n : null; };
  const r1 = x => Math.round((x + Number.EPSILON) * 10) / 10;
  const norm = x => String(x == null ? '' : x).trim().replace(/▲/g, '').replace(/～/g, '~').replace(/[，、]/g, ',').trim();

  /* ---------- 範本 ---------- */
  const TPL = {};
  async function loadTemplate(ver, data, JSZip) {
    if (TPL[ver]) return TPL[ver];
    const bin = b64bytes(data.xlsm);
    const zip = await JSZip.loadAsync(bin);
    const wb = await zip.file('xl/workbook.xml').async('string');
    const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const rid = {}; rels.replace(/<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"/g, (_, i, t) => { rid[i] = t; });
    rels.replace(/<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"/g, (_, t, i) => { rid[i] = rid[i] || t; });
    const sheets = {};
    wb.replace(/<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"/g, (_, n, i) => { sheets[unesc(n)] = 'xl/' + rid[i].replace(/^\/?xl\//, ''); });
    const sst = [];
    const sx = zip.file('xl/sharedStrings.xml') ? await zip.file('xl/sharedStrings.xml').async('string') : '';
    sx.replace(/<si>([\s\S]*?)<\/si>/g, (_, si) => {
      si = si.replace(/<rPh[\s\S]*?<\/rPh>/g, '');
      let t = ''; si.replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, (__, x) => { t += x; }); sst.push(unesc(t));
    });
    const cells = {}, formulas = new Set();
    for (const [name, path] of Object.entries(sheets)) {
      const x = await zip.file(path).async('string');
      x.replace(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (_, ref, attrs, inner) => {
        if (!inner) return;
        const key = name + '!' + ref;
        if (/<f[\s>\/]/.test(inner)) { formulas.add(key); return; }
        const t = (/\st="([^"]+)"/.exec(attrs) || [])[1];
        const v = (/<v>([\s\S]*?)<\/v>/.exec(inner) || [])[1];
        if (t === 's') cells[key] = sst[+v];
        else if (t === 'inlineStr') { let s = ''; inner.replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, (__, y) => { s += y; }); cells[key] = unesc(s); }
        else if (t === 'str') cells[key] = unesc(v || '');
        else if (t === 'b') cells[key] = v === '1';
        else if (v != null) cells[key] = Number(v);
      });
    }
    const codeRow = {};
    for (let r = 4; r <= data.clauseLast; r++) { const c = norm(cells[CL + '!A' + r]); if (c && !(c in codeRow)) codeRow[c] = r; }
    return (TPL[ver] = { bin, sheets, cells, formulas, codeRow, data });
  }

  /* ---------- 案件（只存與範本不同的格子） ---------- */
  function Case(obj, tpl) {
    const c = obj;
    c.cells = c.cells || {}; c.ovr = c.ovr || {};
    const T = tpl;
    const D = T.data;
    const get = (sh, ref) => { const k = sh + '!' + ref; const v = k in c.cells ? c.cells[k] : T.cells[k]; return v == null ? '' : v; };
    const set = (sh, ref, v) => { const k = sh + '!' + ref; if (T.cells[k] === v || (T.cells[k] == null && v === '')) delete c.cells[k]; else c.cells[k] = v; };
    const gs = (sh, ref) => String(get(sh, ref));

    function setBox(sh, r, col, on) { const ref = L(col) + r; const v = gs(sh, ref); if (v.length < 2) return; set(sh, ref, (on ? B1 : B0) + v.slice(1)); }
    const findRow = code => T.codeRow[code] || 0;
    function inTargets(spec, r) {
      const code = norm(get(CL, 'A' + r));
      for (let it of norm(spec).split(',')) {
        it = it.trim(); if (!it) continue;
        if (it.endsWith('.*')) { const pre = it.slice(0, -1); if (code.startsWith(pre)) return true; }
        else if (it.includes('~')) { const p = it.indexOf('~'); const a = findRow(it.slice(0, p).trim()), b = findRow(it.slice(p + 1).trim()); if (a > 0 && b >= a && r >= a && r <= b) return true; }
        else if (code === it) return true;
      }
      return false;
    }
    function setResult(sh, r, result, on, c1, c2) {
      let hit = 0;
      for (let col = c1; col <= c2; col++) { const v = gs(sh, L(col) + r); if (v.length >= 2 && v.slice(1) === result) hit = col; }
      if (!hit && (result === '不適用' || result === '無此設備')) {
        const alt = result === '不適用' ? '無此設備' : '不適用';
        for (let col = c1; col <= c2; col++) { const v = gs(sh, L(col) + r); if (v.length >= 2 && v.slice(1) === alt) hit = col; }
      }
      if (!hit) return;
      if (on) { for (let col = c1; col <= c2; col++) if (col !== hit && isOn(get(sh, L(col) + r))) setBox(sh, r, col, false); setBox(sh, r, hit, true); }
      else if (isOn(get(sh, L(hit) + r))) setBox(sh, r, hit, false);
    }
    function summaryMatch(a, spec) {
      a = norm(a);
      for (let it of norm(spec).split(',')) {
        it = it.trim(); if (!it) continue;
        if (a.startsWith(it)) { const nx = a.charAt(it.length); if (!nx || !/[0-9.]/.test(nx)) return true; }
      }
      return false;
    }
    function leadCode(a) { a = norm(a); let i = 0; while (i < a.length && /[0-9.]/.test(a[i])) i++; a = a.slice(0, i); while (a.endsWith('.')) a = a.slice(0, -1); return a; }
    const excluded = (rule, code) => norm(rule[5]).split(',').some(x => x.trim() && x.trim() === code);
    const SUMROWS = D.summary.map(s => s.r);
    function fixedFromClause(r, on) {
      const code = norm(get(CL, 'A' + r)); if (!code) return;
      for (const i of SUMROWS) if (summaryMatch(get(SM, 'A' + i), code)) setResult(SM, i, '無此設備', on, 2, 5);
    }
    function fixedFromSummary(r, on) {
      const code = leadCode(get(SM, 'A' + r)); if (!code) return;
      const cr = findRow(code); if (cr > 0) { setResult(CL, cr, '無此設備', on, 3, 5); applyRules(cr, '無此設備', on); }
    }
    function applyReverse(r, label, on) {
      if (label === '無此設備') fixedFromSummary(r, on);
      const code = leadCode(get(SM, 'A' + r)); if (!code) return;
      for (const k of D.rules) {
        const trig = norm(k[0]), spec = k[2].trim(), res = k[3].trim(), tgt = k[4].trim();
        if (tgt === '檢驗總表' && res === label && trig && spec && !excluded(k, code)) {
          const tcode = trig === '*' ? code : trig;
          const ok = spec === '=' ? code === tcode : summaryMatch(get(SM, 'A' + r), spec);
          if (ok) { const cr = findRow(tcode); if (cr > 0) { setResult(CL, cr, k[1].trim(), on, 3, 5); applyRules(cr, k[1].trim(), on); } }
        }
      }
    }
    function applyRules(trigRow, label, on) {
      if (label === '無此設備') fixedFromClause(trigRow, on);
      const code = norm(get(CL, 'A' + trigRow));
      for (const k of D.rules) {
        const trig = norm(k[0]);
        if ((trig === code || trig === '*') && k[1].trim() === label && !excluded(k, code)) {
          let spec = k[2].trim(); const res = k[3].trim(), tgt = k[4].trim();
          if (spec && res) {
            if (spec === '=') spec = code;
            if (tgt === '檢驗總表') { for (const r of SUMROWS) if (summaryMatch(get(SM, 'A' + r), spec)) setResult(SM, r, res, on, 2, 5); }
            else for (let r = 4; r <= D.clauseLast; r++) if (r !== trigRow && inTargets(spec, r)) setResult(CL, r, res, on, 3, 5);
          }
        }
      }
    }
    /* 點一下方框 */
    function click(sh, ref) {
      const [col, row] = splitRef(ref);
      const v = gs(sh, ref); if (!isBox(v)) return;
      const label = v.slice(1), on = !isOn(v);
      // 封面「檢驗結果」三選一
      if (sh === CV && ['A19', 'A22', 'A23'].includes(ref)) { if (on) for (const o of ['A19', 'A22', 'A23']) if (o !== ref) { const [oc, orow] = splitRef(o); setBox(sh, orow, oc, false); } setBox(sh, row, col, on); return; }
      set(sh, ref, (on ? B1 : B0) + label);
      const inCl = sh === CL && col >= 3 && col <= 5, inSm = sh === SM && col >= 2 && col <= 5;
      if (!on) { if (inCl) applyRules(row, label, false); if (inSm) applyReverse(row, label, false); return; }
      const sib = sh === SM ? [2, 3, 4, 5] : sh === CL ? [3, 4, 5] : (sh === CV && row === 17) ? [1, 3, 5] : null;
      if (sib) for (const c2 of sib) if (c2 !== col && isOn(get(sh, L(c2) + row))) {
        const sl = gs(sh, L(c2) + row).slice(1); setBox(sh, row, c2, false);
        if (sh === CL) applyRules(row, sl, false); if (sh === SM) applyReverse(row, sl, false);
      }
      if (inCl) applyRules(row, label, true); if (inSm) applyReverse(row, label, true);
    }
    function rowMissing(sh, r, c1, c2) { let has = false; for (let c = c1; c <= c2; c++) { const v = String(get(sh, L(c) + r))[0]; if (v === B1) return false; if (v === B0 || v === '☐') has = true; } return has; }

    /* ---------- 版面位置 ---------- */
    const impactPos = []; for (let k = 0; k < 10; k++) for (let j = 0; j < 3; j++) impactPos.push({ k, j, p: 5 + 29 * k + 9 * j });
    const swingGrp = [0, 1, 2, 3].map(g => ({ g, h: 4 + 18 * g }));
    function slots() {
      const s = [{ key: CV + '!A11', name: '封面', sec: 'cover', cap: '封面照片' }];
      ['A5', 'E5', 'A7', 'E7'].forEach((a, i) => s.push({ key: '現場實景與儀器!' + a, name: '現場實景' + (i + 1), sec: 'scene', cap: D.scene[i] }));
      D.equip.forEach((r, i) => ['A', 'B'].forEach((c, j) => s.push({ key: '設備!' + c + (r + 1), name: `設備${i + 1}-${j + 1}`, sec: 'equip', grp: i })));
      for (let k = 0; k < 10; k++) ['A', 'C', 'G'].forEach((c, j) => s.push({ key: '鋪面材料!' + c + (5 + 7 * k), name: `鋪面${k + 1}-${j + 1}`, sec: 'surface', grp: k }));
      impactPos.forEach(o => s.push({ key: IM + '!A' + o.p, name: `衝擊${o.k + 1}-${o.j + 1}`, sec: 'impact', grp: o.k * 3 + o.j }));
      swingGrp.forEach(o => ['A', 'F'].forEach((c, j) => s.push({ key: SW + '!' + c + (o.h + 1), name: `鞦韆${o.g + 1}-${j + 1}`, sec: 'swing', grp: o.g })));
      for (let k = 0; k < 15; k++) s.push({ key: '檢驗照片!' + 'ABC'[k % 3] + (5 + (k / 3 | 0)), name: '檢驗照片' + String(k + 1).padStart(2, '0'), sec: 'photos' });
      for (let k = 0; k < 9; k++) s.push({ key: '檢驗缺失說明!' + 'ABC'[k % 3] + (5 + 2 * (k / 3 | 0)), name: `缺失${(k / 3 | 0) + 1}-${k % 3 + 1}`, sec: 'defects', grp: k / 3 | 0 });
      return s;
    }

    /* ---------- 公式（與 Excel 相同） ---------- */
    const items = D.clauses.filter(x => x.t === 'i');
    function clauseRes(r) { if (isOn(get(CL, 'D' + r))) return '不符合'; if (isOn(get(CL, 'C' + r))) return '符合'; if (isOn(get(CL, 'E' + r))) return gs(CL, 'E' + r).slice(1, 11); return ''; }
    function sumHint(r) {
      const code = leadCode(get(SM, 'A' + r)); const found = new Set();
      for (const it of items) { const h = norm(get(CL, 'H' + it.r)) || norm(it.c); if (h === code || h.startsWith(code + '.')) found.add(clauseRes(it.r)); }
      for (const x of ['不符合', '符合', '無此設備', '不適用']) if (found.has(x)) return x;
      return '（條文尚未填寫）';
    }
    function missCounts() {
      let a = 0, b = 0;
      for (const it of items) { const C = gs(CL, 'C' + it.r); if (C[0] === B0 && !isOn(get(CL, 'D' + it.r)) && !isOn(get(CL, 'E' + it.r))) a++; }
      for (const r of SUMROWS) { const Bv = gs(SM, 'B' + r); if (Bv[0] === B0 && !isOn(get(SM, 'C' + r)) && !isOn(get(SM, 'D' + r)) && !isOn(get(SM, 'E' + r))) b++; }
      return [a, b];
    }
    function missText() { const [a, b] = missCounts(); return a + b === 0 ? '✔ 條文與檢驗總表都已勾選' : `⚠ 尚未勾選：條文 ${a} 條、檢驗總表 ${b} 項（紅底列）`; }
    function avg(sh, col, rA, rB, n) { const v = []; for (let r = rA; r <= rB; r++) { const x = num(get(sh, col + r)); if (x != null) v.push(x); } return v.length === n ? r1(v.reduce((s, x) => s + x, 0) / n) : ''; }
    function impAuto(p) { const g = avg(IM, 'C', p + 4, p + 5, 2), h = avg(IM, 'D', p + 4, p + 5, 2); if (g === '' || h === '') return '選擇一個項目。'; return g < 200 && h < 1000 ? '合格' : '不合格'; }
    const impJudge = p => c.ovr[IM + '!C' + p] || impAuto(p);
    function swingRes(h) { const g = avg(SW, 'B', h + 4, h + 13, 10), x = avg(SW, 'C', h + 4, h + 13, 10); return (g === '' || x === '' || (g <= 100 && x <= 500)) ? '合格（g-max≦100g 且 HIC≦500）' : '不合格（g-max＞100g 或 HIC＞500）'; }
    function n19() {
      const anyC = SUMROWS.some(r => isOn(get(SM, 'C' + r)));
      const anyFail = impactPos.some(o => impJudge(o.p) === '不合格');
      if (anyC || anyFail) return '依檢驗總表／衝擊試驗判定：不符合（請勾選「不符合」）';
      return SUMROWS.some(r => isOn(get(SM, 'B' + r))) ? '依檢驗總表判定：符合（請勾選「符合」）' : '尚未填寫檢驗總表';
    }
    function ageTxt() { const a = isOn(get(CV, 'A17')), b = isOn(get(CV, 'C17')), e = isOn(get(CV, 'E17')); return a ? [2, 6] : b ? [5, 12] : e ? [2, 12] : ['', '']; }

    /* 匯出時寫入公式快取值的格子 */
    function computed() {
      const out = [];
      const no = gs(CV, 'C3');
      for (const k of T.formulas) { const [sh, ref] = k.split('!'); if (ref === 'A3') out.push([sh, ref, '報告編號：' + no]); }
      const [lo, hi] = ageTxt(); out.push([CV, 'I17', lo], [CV, 'K17', hi], [CV, 'N19', n19()], [CV, 'N22', missText()]);
      out.push([SM, 'H4', missText()]); for (const r of SUMROWS) if (T.formulas.has(SM + '!H' + r)) out.push([SM, 'H' + r, sumHint(r)]);
      out.push([CL, 'J6', missText()]); for (const it of items) if (T.formulas.has(CL + '!I' + it.r)) out.push([CL, 'I' + it.r, clauseRes(it.r)]);
      for (const o of impactPos) { const p = o.p; for (const c of 'CDE') out.push([IM, c + (p + 6), avg(IM, c, p + 4, p + 5, 2)]); out.push([IM, 'C' + p, impJudge(p), !!c.ovr[IM + '!C' + p]]); }
      for (const o of swingGrp) { const h = o.h; out.push([SW, 'B' + (h + 14), avg(SW, 'B', h + 4, h + 13, 10)], [SW, 'C' + (h + 14), avg(SW, 'C', h + 4, h + 13, 10)], [SW, 'A' + (h + 16), swingRes(h)]); }
      return out.filter(x => T.formulas.has(x[0] + '!' + x[1]));
    }

    /* ---------- 匯出 xlsm ---------- */
    /* 照片插進 Excel 照片格：等比例縮到格子（四周各留 2pt）並置中，同巨集 FitPicture */
    async function placePhotos(zip, photos) {
      const EMU_PX = 9525, EMU_PT = 12700;
      const bySheet = {};
      for (const p of photos) { const i = p.key.indexOf('!'); (bySheet[p.key.slice(0, i)] = bySheet[p.key.slice(0, i)] || []).push(Object.assign({ ref: p.key.slice(i + 1) }, p)); }
      let ct = await zip.file('[Content_Types].xml').async('string');
      if (!/Extension="jpeg"/i.test(ct)) { ct = ct.replace('<Default ', '<Default Extension="jpeg" ContentType="image/jpeg"/><Default '); zip.file('[Content_Types].xml', ct); }
      let mediaN = 1;
      for (const [sh, list] of Object.entries(bySheet)) {
        const path = T.sheets[sh]; if (!path) continue;
        const sx = await zip.file(path).async('string');
        // 欄寬（px）與列高（EMU）
        const colPx = {};
        sx.replace(/<col [^>]*?min="(\d+)"[^>]*?max="(\d+)"[^>]*?width="([\d.]+)"[^>]*?\/>/g, (_, a, b, w) => { for (let i = +a; i <= +b; i++) colPx[i] = Math.round(+w * 7); });
        const defH = +((/defaultRowHeight="([\d.]+)"/.exec(sx) || [])[1] || 15.75);
        const rowPt = {}; sx.replace(/<row r="(\d+)"([^>]*)>/g, (_, r, a) => { const h = /\sht="([\d.]+)"/.exec(a); if (h) rowPt[+r] = +h[1]; });
        const cw = c => (colPx[c] != null ? colPx[c] : 64) * EMU_PX;
        const rh = r => (rowPt[r] != null ? rowPt[r] : defH) * EMU_PT;
        const merges = []; sx.replace(/<mergeCell ref="([A-Z]+\d+):([A-Z]+\d+)"/g, (_, a, b) => merges.push([splitRef(a), splitRef(b)]));
        // 工作表的繪圖
        const relp = path.replace(/worksheets\/(sheet\d+\.xml)$/, 'worksheets/_rels/$1.rels');
        let rels = zip.file(relp) ? await zip.file(relp).async('string') : null;
        let dTarget = null; if (rels) rels.replace(/<Relationship [^>]*?Target="([^"]+)"[^>]*?Type="[^"]*\/drawing"|<Relationship [^>]*?Type="[^"]*\/drawing"[^>]*?Target="([^"]+)"/g, (_, a, b) => { dTarget = a || b; });
        if (!dTarget) continue; // 範本每張工作表都已有 drawing
        const dPath = 'xl/' + dTarget.replace(/^\.\.\//, '');
        const dRelPath = dPath.replace(/drawings\/(drawing\d+\.xml)$/, 'drawings/_rels/$1.rels');
        let dx = await zip.file(dPath).async('string');
        let dr = zip.file(dRelPath) ? await zip.file(dRelPath).async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
        let maxId = 1; dx.replace(/<xdr:cNvPr id="(\d+)"/g, (_, i) => { maxId = Math.max(maxId, +i); });
        let maxRid = 0; dr.replace(/Id="rId(\d+)"/g, (_, i) => { maxRid = Math.max(maxRid, +i); });
        let add = '';
        for (const p of list) {
          const [c1, r1] = splitRef(p.ref); let c2 = c1, r2 = r1;
          for (const [[ac, ar], [bc, br]] of merges) if (ac === c1 && ar === r1) { c2 = bc; r2 = br; }
          let W = 0, H = 0; for (let c = c1; c <= c2; c++) W += cw(c); for (let r = r1; r <= r2; r++) H += rh(r);
          const pad = 2 * EMU_PT, aw = W - 2 * pad, ah = H - 2 * pad;
          const s = Math.min(aw / p.w, ah / p.h);
          const cx = Math.max(1, Math.round(p.w * s)), cy = Math.max(1, Math.round(p.h * s));
          let ox = Math.round((W - cx) / 2), oy = Math.round((H - cy) / 2);
          let col = c1; while (col < c2 && ox >= cw(col)) { ox -= cw(col); col++; }
          let row = r1; while (row < r2 && oy >= rh(row)) { oy -= rh(row); row++; }
          const media = `photo_${Date.now().toString(36)}_${mediaN++}.jpeg`;
          zip.file('xl/media/' + media, p.data);
          const rid = 'rId' + (++maxRid), id = ++maxId;
          dr = dr.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${media}"/></Relationships>`);
          add += `<xdr:oneCellAnchor><xdr:from><xdr:col>${col - 1}</xdr:col><xdr:colOff>${ox}</xdr:colOff><xdr:row>${row - 1}</xdr:row><xdr:rowOff>${oy}</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/>` +
            `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${xesc(p.name || ('Photo ' + id))}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
            `<xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
            `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
        }
        dx = dx.replace('</xdr:wsDr>', add + '</xdr:wsDr>');
        zip.file(dPath, dx); zip.file(dRelPath, dr);
      }
    }

    async function buildXlsm(JSZip, photos) {
      const zip = await JSZip.loadAsync(T.bin);
      const edits = {};
      const add = (sh, ref, e) => { (edits[sh] = edits[sh] || {})[ref] = e; };
      for (const [k, v] of Object.entries(c.cells)) { const i = k.indexOf('!'); add(k.slice(0, i), k.slice(i + 1), { v }); }
      for (const [sh, ref, v, replace] of computed()) add(sh, ref, replace ? { v } : { f: true, v });
      for (const [sh, map] of Object.entries(edits)) {
        const path = T.sheets[sh]; if (!path) continue;
        let x = await zip.file(path).async('string');
        const left = Object.assign({}, map);
        x = x.replace(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (whole, ref, attrs, inner) => {
          const e = map[ref]; if (!e) return whole; delete left[ref];
          return cellXml(ref, attrs.replace(/\s+t="[^"]*"/, ''), e, inner || '');
        });
        for (const [ref, e] of Object.entries(left)) x = insertCell(x, ref, cellXml(ref, '', e, ''));
        zip.file(path, x);
      }
      // 同步核取方塊控制項
      for (const sh of [CV, SM, '鋪面材料', CL]) {
        const path = T.sheets[sh]; const relp = path.replace(/worksheets\/(sheet\d+\.xml)$/, 'worksheets/_rels/$1.rels');
        if (!zip.file(relp)) continue;
        const sx = await zip.file(path).async('string'), rels = await zip.file(relp).async('string');
        const rid = {}; rels.replace(/<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"/g, (_, i, t) => { rid[i] = t; });
        let vmlPath = null; rels.replace(/<Relationship [^>]*?Type="[^"]*vmlDrawing"[^>]*?Target="([^"]+)"/g, (_, t) => { vmlPath = t; });
        rels.replace(/<Relationship [^>]*?Target="([^"]+)"[^>]*?Type="[^"]*vmlDrawing"/g, (_, t) => { vmlPath = t; });
        const st = {};
        const jobs = [];
        sx.replace(/<control shapeId="(\d+)" r:id="([^"]+)" name="cb_([A-Z]+\d+)"/g, (_, sid, r, ref) => { st[sid] = isOn(get(sh, ref)); jobs.push([rid[r], st[sid]]); });
        for (const [t, on] of jobs) {
          const p = 'xl/' + t.replace(/^\.\.\//, ''); const f = zip.file(p); if (!f) continue;
          let cx = await f.async('string');
          cx = cx.replace(/\s+checked="[^"]*"/, ''); if (on) cx = cx.replace('<formControlPr ', '<formControlPr checked="Checked" ');
          zip.file(p, cx);
        }
        if (vmlPath) {
          const vp = 'xl/' + vmlPath.replace(/^\.\.\//, ''); const f = zip.file(vp);
          if (f) {
            let vx = await f.async('string');
            vx = vx.replace(/<v:shape\b[^>]*?\bid="_x0000_s(\d+)"[\s\S]*?<\/v:shape>/g, (sp, sid) => {
              if (!(sid in st)) return sp;
              sp = sp.replace(/\s*<x:Checked>[^<]*<\/x:Checked>/g, '');
              return st[sid] ? sp.replace('</x:ClientData>', '<x:Checked>1</x:Checked></x:ClientData>') : sp;
            });
            zip.file(vp, vx);
          }
        }
      }
      if (photos && photos.length) await placePhotos(zip, photos);
      let wbx = await zip.file('xl/workbook.xml').async('string');
      wbx = wbx.replace(/<calcPr([^>]*?)\/>/, (m, a) => '<calcPr' + a.replace(/\s+fullCalcOnLoad="[^"]*"/, '') + ' fullCalcOnLoad="1"/>');
      zip.file('xl/workbook.xml', wbx);
      return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    }
    function cellXml(ref, attrs, e, inner) {
      const v = e.v;
      if (e.f) {
        const fm = (/<f\b[^>]*\/>|<f\b[^>]*>[\s\S]*?<\/f>/.exec(inner) || [''])[0];
        if (typeof v === 'number') return `<c r="${ref}"${attrs}>${fm}<v>${v}</v></c>`;
        return `<c r="${ref}"${attrs} t="str">${fm}<v>${xesc(v)}</v></c>`;
      }
      if (v === '' || v == null) return `<c r="${ref}"${attrs}/>`;
      if (typeof v === 'number') return `<c r="${ref}"${attrs}><v>${v}</v></c>`;
      if (typeof v === 'boolean') return `<c r="${ref}"${attrs} t="b"><v>${v ? 1 : 0}</v></c>`;
      return `<c r="${ref}"${attrs} t="inlineStr"><is><t xml:space="preserve">${xesc(v)}</t></is></c>`;
    }
    function insertCell(x, ref, cx) {
      const [col, row] = splitRef(ref);
      const rowRe = new RegExp(`<row r="${row}"([^>]*?)(\\/>|>([\\s\\S]*?)<\\/row>)`);
      const m = rowRe.exec(x);
      if (m) {
        let inner = m[3] || ''; let pos = inner.length;
        const cre = /<c r="([A-Z]+)\d+"/g; let mm;
        while ((mm = cre.exec(inner))) if (colNum(mm[1]) > col) { pos = mm.index; break; }
        inner = inner.slice(0, pos) + cx + inner.slice(pos);
        const nr = `<row r="${row}"${m[1]}>${inner}</row>`;
        return x.slice(0, m.index) + nr + x.slice(m.index + m[0].length);
      }
      const rre = /<row r="(\d+)"/g; let mm, at = -1;
      while ((mm = rre.exec(x))) if (+mm[1] > row) { at = mm.index; break; }
      const nr = `<row r="${row}">${cx}</row>`;
      if (at < 0) { if (x.includes('<sheetData/>')) return x.replace('<sheetData/>', `<sheetData>${nr}</sheetData>`); at = x.indexOf('</sheetData>'); }
      return x.slice(0, at) + nr + x.slice(at);
    }

    return { c, T, D, get, set, gs, click, rowMissing, isOn, isBox, num, avg, impAuto, impJudge, swingRes, n19, missText, missCounts, sumHint, clauseRes, ageTxt, slots, impactPos, swingGrp, items, buildXlsm, leadCode, norm };
  }

  G.PGCore = { loadTemplate, Case, B0, B1, CL, SM, CV, IM, SW, L };
})(typeof window !== 'undefined' ? window : globalThis);
