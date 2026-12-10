/* 自動テスト: 実アプリ(excel-seiri-tool.html)を Playwright で操作し、testdata のダミーデータで機能の異常を検査する。
   使い方:  node tests/run.js [--only <部分一致>] [--verbose] [--json]
   出力は最小限(要約1行 + 失敗のみ1行ずつ)。全件は tests/.result.json(gitignore)に保存。 終了コード: 失敗があれば1。
   テストの追加: 下の T('機能.名前', async t => {...}) を足す。t.p=page, t.ev=page.evaluate, t.eq/ok=検証。 */
const { chromium } = require('playwright');
const fs = require('fs'), os = require('os'), path = require('path'), cp = require('child_process');
const ROOT = path.resolve(__dirname, '..'), APP = 'file://' + path.join(ROOT, 'excel-seiri-tool.html');
const argv = process.argv.slice(2), opt = n => { const i = argv.indexOf('--' + n); return i < 0 ? null : (argv[i + 1] && !argv[i + 1].startsWith('--') ? argv[i + 1] : true) };
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'dbu-test-'));
const SRC = path.join(ROOT, 'testdata', fs.readdirSync(path.join(ROOT, 'testdata')).find(f => f.endsWith('.xlsx')));
const XLSX = path.join(TMP, 'data.xlsx'); fs.copyFileSync(SRC, XLSX); /* 日本語名だと setInputFiles が読めない環境があるため ASCII 名にコピー */
const hasPy = (() => { try { return cp.spawnSync('python3', ['-c', 'import openpyxl']).status === 0 } catch (e) { return false } })();

const tests = []; const T = (id, fn, o = {}) => tests.push({ id, fn, ...o });
class Fail extends Error {}
const j = v => JSON.stringify(v);
const mk = p => ({
  p, errs: [], ev: (f, a) => p.evaluate(f, a),
  eq(a, b, m = '') { if (j(a) !== j(b)) throw new Fail(`${m} 期待=${j(b).slice(0, 120)} 実際=${j(a).slice(0, 120)}`) },
  eqGrid(a, b, m = '') { let n = 0, f = ''; const R = Math.max(a.length, b.length); for (let i = 0; i < R; i++) for (let c = 0; c < Math.max((a[i] || []).length, (b[i] || []).length); c++) if (((a[i] || [])[c]) !== ((b[i] || [])[c])) { n++; if (!f) f = `${i + 1}行${c + 1}列 実際=${j((a[i] || [])[c])} 期待=${j((b[i] || [])[c])}` } if (n) throw new Fail(`${m} 差分${n}セル 先頭: ${f}`) },
  ok(c, m = '') { if (!c) throw new Fail(m || '条件が偽') },
  settle: ms => p.waitForTimeout(ms || 400),
  grid: () => p.evaluate(() => S.sh.grid.map(r => r.slice())),
  chg: () => p.evaluate(() => changeCount()),
  /* 画面座標: ヘッダー列j / セル(行i,列j) / 行番号チェック(行i) */
  async xy(kind, i, jj) { return p.evaluate(([k, i, jj]) => { if (k === 'cell') ensureVisible(i, jj); const b = sc.getBoundingClientRect(), cwid = j => (j + 1 < G.vis.length ? G.cx[j + 1] : G.W) - G.cx[j];
    if (k === 'head') return { x: b.left + G.cx[i] - sc.scrollLeft + cwid(i) / 2, y: b.top + G.hh / 2 };
    if (k === 'cell') return { x: b.left + G.cx[jj] - sc.scrollLeft + cwid(jj) / 2, y: b.top + G.hh + i * G.rh - sc.scrollTop + G.rh / 2 };
    if (k === 'cb') return { x: b.left + G.k * BASE.cb / 2, y: b.top + G.hh + i * G.rh - sc.scrollTop + G.rh / 2 };
    return { x: b.left + G.gw - 14 * G.k, y: b.top + G.hh + i * G.rh - sc.scrollTop + G.rh / 2 } /* rn: 行番号 */ }, [kind, i, jj]) },
  async click(kind, i, jj, o) { const { x, y } = await this.xy(kind, i, jj); const m = (o && o.modifiers) || []; for (const k of m) await p.keyboard.down(k); await p.mouse.click(x, y); for (const k of m.reverse()) await p.keyboard.up(k) },
  async dbl(kind, i, jj) { const { x, y } = await this.xy(kind, i, jj); await p.mouse.dblclick(x, y) },
  async edit(i, jj, text) { await this.dbl('cell', i, jj); if (text === '') await p.keyboard.press('Backspace'); else await p.keyboard.type(text); await p.keyboard.press('Enter'); await p.waitForTimeout(50) },
  async dl(sel) { const [d] = await Promise.all([p.waitForEvent('download', { timeout: 8000 }), p.click(sel)]); const f = path.join(TMP, 'dl-' + Math.random().toString(36).slice(2) + '.xlsx'); await d.saveAs(f); return { file: f, name: await p.evaluate(() => window.__dlname) } },
  async sec(s) { const st = await p.evaluate(s => ({ hid: $('#sb').classList.contains('hid'), on: sbSec === s }), s); if (st.hid || !st.on) { if (!st.hid && !st.on) await p.click(`#rail [data-sec=${s}]`); else if (st.hid) { await p.click(`#rail [data-sec=${s}]`); if (!(await p.evaluate(s => sbSec === s, s))) await p.click(`#rail [data-sec=${s}]`) } } },
  async setRepl(col, q, rep) { await this.sec('r'); if (col != null) await p.selectOption('#rCol', String(col)); if (q != null) await p.fill('#rQ', q); if (rep != null) await p.fill('#rRep', rep); await p.waitForTimeout(450) },
  async setFilter(col, text, mode) { await p.selectOption('#cards .qc:last-child select[data-k=col]', String(col)); if (mode) await p.check(`#cards .qc:last-child input[value=${mode}]`); if (text != null) await p.fill('#cards .qc:last-child input[data-k=text]', text); await p.waitForTimeout(350) },
});
async function open(browser, o = {}) {
  const ctx = await browser.newContext({ viewport: { width: o.w || 1400, height: o.h || 800 }, acceptDownloads: true });
  const p = await ctx.newPage(), t = mk(p); t.ctx = ctx; t.dialogs = [];
  p.on('pageerror', e => t.errs.push(e.message)); p.on('console', m => { if (m.type() === 'error') t.errs.push(m.text()) });
  p.on('dialog', d => { t.dialogs.push(d.message()); d.dismiss() });
  await p.addInitScript(() => { const oc = HTMLAnchorElement.prototype.click; HTMLAnchorElement.prototype.click = function () { if (this.download) window.__dlname = this.download; return oc.call(this) }; Object.defineProperty(navigator, 'clipboard', { value: { writeText: async s => { window.__clip = s } }, configurable: true }) });
  await p.goto(APP);
  if (o.file !== false) { await p.setInputFiles('#file', o.file || XLSX); await p.waitForFunction(() => S.sh, null, { timeout: 15000 }); if (!o.keepSec) { await p.click('#rail [data-sec=q]'); await p.mouse.move(700, 400) } }
  return t;
}
const ref = async t => { const g = await t.grid(); return { g, rows: g.slice(1) } };
const dataRows = g => g.map((r, i) => i).slice(1);
const fmtN = v => String(parseFloat(v.toPrecision(12)));

/* ───────── 読込 ───────── */
T('load.shape', async t => {
  const r = await t.ev(() => ({ rows: S.sh.grid.length, all: S.sh.all.length, nc: S.sh.ncols, sheets: S.wb.sheets.length, h: S.sh.grid[0].slice(0, 3), drop: $('#drop').classList.contains('hide'), fname: $('#fname').textContent, rail: [...document.querySelectorAll('#rail button[data-sec]')].every(b => !b.disabled) }));
  t.eq([r.rows, r.all, r.nc, r.sheets], [324, 323, 17, 1], '行/列/シート'); t.eq(r.h, ['Reg.No.(B.Code)*', 'Reg.No.(No.)*', '分類']); t.ok(r.drop && r.rail && r.fname === 'data.xlsx', '読込後のUI状態');
});
T('load.number-display', async t => {
  const r = await t.ev(() => S.sh.grid.flat().filter(v => /^-?\d+\.\d{12,}$/.test(v)).length); t.eq(r, 0, '数値セルが17桁表記のまま表示されている');
});
T('load.dummy-traits', async t => {
  const r = await t.ev(() => { const g = S.sh.grid; return { err: g.flat().filter(v => v === '#VALUE!').length, blank: g.filter(r => r.every(v => v === '')).length, trail: g.flat().filter(v => /\s$/.test(v)).length, half: g.flat().filter(v => /[ｱ-ﾝ]/.test(v)).length } });
  t.eq(r.err, 42, '#VALUE!'); t.eq(r.blank, 3, '空行'); t.ok(r.trail > 0 && r.half > 0, '表記ゆれ(末尾空白/半角カナ)がデータにある');
});
T('load.vs-openpyxl', async t => {
  const py = `import openpyxl,json,sys\nws=openpyxl.load_workbook(sys.argv[1]).active\nprint(json.dumps([[('' if c is None else str(c)) for c in r] for r in ws.iter_rows(values_only=True)]))`;
  const out = cp.spawnSync('python3', ['-c', py, XLSX], { encoding: 'utf8', maxBuffer: 1 << 26 }); const exp = JSON.parse(out.stdout), g = await t.grid();
  let d = 0, first = ''; exp.forEach((r, i) => r.forEach((v, c) => { if ((g[i] || [])[c] !== v) { d++; if (!first) first = `${i + 1}行${c + 1}列 期待=${v} 実際=${(g[i] || [])[c]}` } })); t.eq(d, 0, '読込値がopenpyxlと不一致 ' + first);
}, { need: 'py' });
T('load.badfile', async t => {
  const t2 = await open(t.browser, { file: false }); await t2.p.setInputFiles('#file', { name: 'x.txt', mimeType: 'text/plain', buffer: Buffer.from('hello') }); await t2.settle(500);
  t.ok(t2.dialogs.some(m => /xlsx/.test(m)), 'エラーダイアログ'); t.eq(await t2.ev(() => S.wb), null, '不正ファイルでワークブックが入った'); await t2.ctx.close();
});
T('load.dropzone', async t => {
  const t2 = await open(t.browser, { file: false }); const b64 = fs.readFileSync(XLSX).toString('base64');
  await t2.ev(async b64 => { const u = Uint8Array.from(atob(b64), c => c.charCodeAt(0)); const dt = new DataTransfer(); dt.items.add(new File([u], 'drop.xlsx')); document.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })) }, b64);
  await t2.p.waitForFunction(() => S.sh, null, { timeout: 8000 }); t.eq(await t2.ev(() => $('#fname').textContent), 'drop.xlsx'); await t2.ctx.close();
});

/* ───────── ファイル設定 ───────── */
const openFileSec = async (t, k) => { if (!(await t.ev(() => sbSec === 'f' && !$('#sb').classList.contains('hid')))) await t.p.click('#rOpen'); if (k && !(await t.ev(k => FP.open[k], k))) await t.p.click(`#sf .fsh[data-k=${k}]`) };
const colBtn = async (t, k, c) => { await openFileSec(t, 'c'); await t.p.click(`#sf [data-${k}="${c}"]`) };
T('file.panel', async t => {
  await openFileSec(t); t.eq(await t.ev(() => [$('#sf').classList.contains('on'), document.querySelectorAll('#sf .fs').length, !!$('#fOpen'), $('#rOpen').classList.contains('on')]), [true, 3, true, true]);
  const [fc] = await Promise.all([t.p.waitForEvent('filechooser', { timeout: 3000 }), t.p.click('#fOpen')]); t.ok(!!fc, 'パネルから選択ダイアログ');
  await t.p.click('#rOpen'); t.ok(await t.ev(() => $('#sb').classList.contains('hid')), '再クリックで閉じる');
  const t2 = await open(t.browser, { file: false }); const [fc2] = await Promise.all([t2.p.waitForEvent('filechooser', { timeout: 3000 }), t2.p.click('#rOpen')]); t2.ok(!!fc2, '読込前はダイアログ'); await t2.ctx.close();
});
T('file.open-on-load', async t => {
  const t2 = await open(t.browser, { keepSec: true }); t2.eq(await t2.ev(() => [sbSec, $('#sf').classList.contains('on'), $('#sb').classList.contains('hid'), $('#rOpen').classList.contains('on')]), ['f', true, false, true]); await t2.ctx.close();
});
T('table.target-cols', async t => {
  const state = () => t.ev(() => { const l = $('#cvList input[data-c="3"]'); return [G.vis.includes(3), l.checked, l.disabled, l.parentNode.classList.contains('tmp'), S.hidden.has(3)] });
  const menu = () => t.p.click('[data-act=cols]');
  await menu(); await t.p.uncheck('#cvList input[data-c="3"]'); await menu();
  await t.setFilter(3, ''); await menu(); t.eq(await state(), [true, true, false, true, true], '対象の間は半透明チェックで表示');
  await t.p.click('#cvList input[data-c="3"]'); t.eq(await state(), [true, true, false, false, false], 'クリックで表示列');
  await t.p.click('#cvList input[data-c="3"]'); t.eq(await state(), [true, true, false, true, true], '外すと一時表示に戻る'); await menu();
  await t.setFilter(-1, ''); t.eq(await t.ev(() => G.vis.includes(3)), false, '対象でなくなれば消える');
  await t.sec('r'); await t.p.selectOption('#rCol', '3'); t.eq(await t.ev(() => G.vis.includes(3)), true, '検索置換の対象列'); await t.sec('i'); t.eq(await t.ev(() => G.vis.includes(3)), false, '別の機能では消える');
});
T('file.show-buttons', async t => {
  await openFileSec(t, 'c'); await t.p.click('#sf [data-a=cvone]'); t.eq(await t.ev(() => G.vis.length), 17, '固定列がなければ何もしない');
  await colBtn(t, 'pin', 5); await t.p.click('#sf [data-a=cvone]'); t.eq(await t.ev(() => G.vis), [5], '固定列だけ'); t.ok(/表示 1\/17/.test(await t.p.textContent('#sf .fs[data-s=c] .fsh')), '要約');
  await t.p.click('#sf [data-a=cvall]'); t.eq(await t.ev(() => G.vis.length), 17, 'すべて表示');
});
T('table.target-cols-all', async t => {
  const hideAll = () => t.ev(() => { S.hidden = new Set(Array.from({ length: S.sh.ncols }, (_, c) => c).filter(c => c !== 0)); cvApply() });
  const vis = () => t.ev(() => G.vis.slice().sort((a, b) => a - b));
  await hideAll(); t.eq(await vis(), [0], '条件なし');
  await t.setFilter(-1, '油彩'); const f = await t.ev(() => Array.from({ length: S.sh.ncols }, (_, c) => c).filter(c => S.frows.some(r => S.sh.grid[r][c].includes('油彩'))));
  t.ok(f.length && f.length < 17, '該当列がある'); t.eq(await vis(), [...new Set([0, ...f])], 'フィルター: 該当列だけ');
  await t.setFilter(-1, ''); await t.sec('r'); await t.p.selectOption('#rCol', '-1'); await t.p.fill('#rQ', 'キャンバス'); await t.settle(450);
  const r = await t.ev(() => { const v = new Set(S.rp.rows.map(x => x.v)); return Array.from({ length: S.sh.ncols }, (_, c) => c).filter(c => S.frows.some(r => v.has(S.sh.grid[r][c]))) });
  t.ok(r.length && r.length < 17, '候補列がある'); t.eq(await vis(), [...new Set([0, ...r])], '検索置換: 該当列だけ');
  await t.sec('i'); const i = await t.ev(() => inspStat().col.map((a, c) => a.some(n => n) ? c : -1).filter(c => c >= 0));
  t.ok(i.length && i.length < 17, '不備の列がある'); t.eq(await vis(), [...new Set([0, ...i])].sort((a, b) => a - b), '点検: 該当列だけ');
});
T('file.header-row', async t => {
  const head = await t.ev(() => S.sh.grid[0].slice(0, 3));
  await t.ev(() => { const blank = () => Array(S.sh.ncols).fill(''), title = blank(); title[0] = '収蔵品一覧'; S.sh.grid.unshift(title, blank()); selectSheet(0) });
  await openFileSec(t, 'h'); t.ok(/3行目が候補/.test(await t.p.textContent('#sf')), '例外の検出');
  t.eq(await t.ev(() => [S.sh.hr, !!$('#sf .fpv')]), [0, false], '初期はトグル無効・1行目');
  await t.p.check('#sf [data-a=hrOn]'); await t.p.click('#sf [data-r="2"]');
  t.eq(await t.ev(() => [S.sh.hr, hdr().slice(0, 3), S.sh.all.length, S.sh.all[0]]), [2, head, 323, 3], '3行目を見出しに');
  await t.p.uncheck('#sf [data-a=hrOn]'); t.eq(await t.ev(() => [S.sh.hr, S.sh.all.length]), [0, 325], 'オフで1行目に戻る');
});
T('file.fixed-cols', async t => {
  await colBtn(t, 'pin', 3); t.eq(await t.ev(() => [S.sh.cfg.fix, G.vis[0], G.nf]), [[3], 3, 1], '左端に固定');
  await t.ev(() => { sc.scrollLeft = 600; draw() }); await t.settle(100); const pt = await t.xy('head', 0);
  const x = await t.ev(() => sc.getBoundingClientRect().left + G.gw + 20); await t.p.mouse.click(x, pt.y); t.eq(await t.ev(() => [...S.csel]), [3], '横スクロール後も固定列が当たる');
  await t.p.click('[data-act=cols]'); t.ok(await t.p.isDisabled('#cvList input[data-c="3"]'), '固定中は非表示にできない');
  t.eq(await t.ev(() => [!!$('#cvList [data-pin="3"].on'), !!$('#cvList [data-pin="4"].on'), document.querySelectorAll('#cvList [data-lock].on').length]), [true, false, 0], 'ピン表示');
  await t.p.click('#cvList [data-pin="3"]'); t.eq(await t.ev(() => [S.sh.cfg.fix, G.nf, $('#cvm').classList.contains('on')]), [[], 0, true], 'ピンで解除・メニューは開いたまま');
  await t.p.click('#cvList [data-pin="3"]'); t.eq(await t.ev(() => [S.sh.cfg.fix, G.vis[0]]), [[3], 3], 'ピンで固定'); await t.p.click('[data-act=cols]');
  await colBtn(t, 'pin', 3); t.eq(await t.ev(() => [S.sh.cfg.fix, G.vis[0], G.nf]), [[], 0, 0], '解除');
});
T('file.protected', async t => {
  await colBtn(t, 'lock', 2);
  t.eq(await t.ev(() => [S.sh.cfg.prot, !!$('#sf [data-lock="2"].on')]), [[2], true], 'ファイル設定で保護');
  await t.p.click('[data-act=cols]'); t.eq(await t.ev(() => [...document.querySelectorAll('#cvList [data-lock].on')].map(b => +b.dataset.lock)), [2], '列メニューの保護表示');
  await t.p.click('#cvList [data-lock="2"]'); t.eq(await t.ev(() => [S.sh.cfg.prot, $('#cvm').classList.contains('on')]), [[], true], '列メニューで解除'); await t.p.click('#cvList [data-lock="2"]');
  t.eq(await t.ev(() => { const a = $('#cvList [data-lock="2"]').getBoundingClientRect(), b = $('#cvList [data-pin="2"]').getBoundingClientRect(); return [a.top === b.top, a.height === b.height] }), [true, true], 'アイコンの高さが揃う');
  await t.p.click('[data-act=cols]');
  await t.dbl('cell', 0, 2); t.eq(await t.ev(() => [$('#ed').hidden, !!G.ed]), [true, false], '手入力できない');
  await t.sec('r'); t.ok(await t.ev(() => $('#rCol option[value="2"]').disabled), '対象列に選べない');
  await t.p.fill('#rQ', await t.ev(() => S.sh.grid[1][2])); await t.settle(400);
  t.eq(await t.ev(() => searchCols().includes(2)), false, '全列検索でも対象外');
  t.eq(await t.ev(() => { S.sh.grid[1][2] = ' x '; S.sh.istat = null; return inspPlan().some(i => i.c === 2) }), false, '点検の修正対象外');
  await t.sec('x'); t.ok(await t.ev(() => S.rp.col !== 2 && $('#rCol option[value="2"]').disabled), '条件式の対象外');
});
T('file.id-column', async t => {
  await openFileSec(t, 'i'); await t.p.selectOption('#sf select[data-a=id]', '1');
  t.eq(await t.ev(() => [S.sh.cfg.id, S.sh.cfg.fix, S.sh.cfg.prot]), [1, [1], [1]], '固定列と保護列に入る');
  await openFileSec(t, 'c'); t.ok(await t.p.isDisabled('#sf [data-pin="1"]') && await t.p.isDisabled('#sf [data-lock="1"]'), 'ID列は固定・保護を変えられない');
  await t.p.click('[data-act=cols]'); t.ok(await t.p.isDisabled('#cvList [data-pin="1"]') && await t.p.isDisabled('#cvList [data-lock="1"]'), '列メニューでも変えられない'); await t.p.click('[data-act=cols]');
  await t.p.uncheck('#sf input[data-c="6"]'); t.eq(await t.ev(() => S.hidden.has(6)), true, 'ファイル設定で非表示'); await t.p.check('#sf input[data-c="6"]');
  const id = await t.ev(() => S.sh.grid[1][1]); await t.edit(0, 3, 'テスト');
  await t.p.click('#mtabs [data-t=chg]'); t.ok(await t.ev(id => [...document.querySelectorAll('#chgList th')].some(x => x.textContent === 'ID') && $('#chB').textContent.includes(id), id), '変更一覧にID');
  await t.sec('o'); const d = await t.dl('#logOut'); const csv = fs.readFileSync(d.file, 'utf8'); t.ok(csv.includes('シート,セル,ID,変更列') && csv.includes(',' + id + ','), 'CSVにID');
});
T('file.persist', async t => {
  await colBtn(t, 'pin', 4); await colBtn(t, 'lock', 5);
  await t.p.reload(); await t.p.setInputFiles('#file', XLSX); await t.p.waitForFunction(() => S.sh, null, { timeout: 15000 });
  t.eq(await t.ev(() => [S.sh.cfg.fix, S.sh.cfg.prot, G.vis[0]]), [[4], [5], 4], '開き直すと復元');
  await openFileSec(t); await t.p.click('#sf [data-a=reset]'); t.eq(await t.ev(() => [S.sh.cfg.fix, S.sh.cfg.prot, localStorage.getItem(cfgKey(S.sh))]), [[], [], null], '初期設定に戻す');
});

/* ───────── テーブル表示 ───────── */
T('table.info-scroll', async t => {
  t.ok(/^1–\d+ \/ 323行$/.test(await t.ev(() => $('#pInfo').textContent)), '行数表示');
  await t.ev(() => { sc.scrollTop = 1e7; sc.dispatchEvent(new Event('scroll')) }); await t.settle(100); t.ok(/ \/ 323行$/.test(await t.ev(() => $('#pInfo').textContent)) && /^3\d\d–323/.test(await t.ev(() => $('#pInfo').textContent)), '末尾までスクロール');
});
T('table.sort', async t => {
  const g = await t.grid(); const col = 9; const nums = g.slice(1).map(r => r[col]);
  await t.click('head', col); t.eq(await t.ev(() => S.sort), null, '1回目は選択のみ'); await t.click('head', col);
  let v = await t.ev(() => ({ s: S.sort, view: S.view.slice() })); t.eq(v.s, { c: col, dir: 1 }, '2回目で昇順');
  const vals = v.view.map(r => g[r][col]), nonEmpty = vals.filter(x => x !== ''); t.ok(nonEmpty.every((x, i) => i === 0 || Number(nonEmpty[i - 1]) <= Number(x)), '数値昇順'); t.ok(vals.slice(nonEmpty.length).every(x => x === ''), '空欄は末尾');
  await t.click('head', col); v = await t.ev(() => ({ s: S.sort, view: S.view.slice() })); t.eq(v.s.dir, -1); const ne = v.view.map(r => g[r][col]).filter(x => x !== ''); t.ok(ne.every((x, i) => i === 0 || Number(ne[i - 1]) >= Number(x)), '数値降順');
  await t.click('head', col); t.eq(await t.ev(() => S.sort), null, '4回目で解除');
});
T('table.sort-text', async t => {
  const g = await t.grid(); await t.click('head', 2); await t.click('head', 2); const view = await t.ev(() => S.view.slice()); const v = view.map(r => g[r][2]);
  t.ok(v.every((x, i) => i === 0 || v[i - 1].localeCompare(x, 'ja') <= 0), '文字列昇順'); t.eq(view.length, 323);
});
T('table.colselect', async t => {
  await t.click('head', 2); t.eq(await t.ev(() => [...S.csel]), [2]); await t.click('head', 4, null, { modifiers: ['Control'] }); t.eq(await t.ev(() => [...S.csel].sort()), [2, 4], 'Ctrl追加');
  await t.click('head', 7, null, { modifiers: ['Shift'] }); t.eq(await t.ev(() => [...S.csel].sort((a, b) => a - b)), [4, 5, 6, 7], 'Shift範囲(Ctrlで追加した列を起点)');
});
T('table.corner', async t => {
  const { x, y } = await t.ev(() => { const b = sc.getBoundingClientRect(); return { x: b.left + 10, y: b.top + 10 } }); await t.p.mouse.click(x, y); t.eq(await t.ev(() => S.csel.size), 17, '全列選択'); await t.p.mouse.click(x, y); t.eq(await t.ev(() => S.csel.size), 0, '再クリックで解除');
});
T('table.hide-cols', async t => {
  await t.p.click('[data-act=cols]'); await t.p.uncheck('#cvList input[data-c="3"]'); await t.settle(100); t.eq(await t.ev(() => [S.hidden.has(3), G.vis.length]), [true, 16], '列を非表示');
  t.ok(/表示 16\/17/.test(await t.p.textContent('[data-act=cols]')), 'ボタン表記');
  await t.p.click('#cvOne'); t.eq(await t.ev(() => G.vis.length), 16, '固定列がなければ最小表示は何もしない'); await t.p.click('#cvList [data-pin="5"]'); await t.p.click('#cvOne'); t.eq(await t.ev(() => G.vis), [5], '最小表示は固定列だけ'); await t.p.click('#cvList [data-pin="5"]'); await t.p.click('#cvAll'); t.eq(await t.ev(() => G.vis.length), 17, 'すべて表示'); await t.p.click('[data-act=cols]');
  await t.click('head', 2); await t.click('head', 2); t.ok(await t.ev(() => !!S.sort)); await t.p.click('[data-act=cols]'); await t.p.click('#cvReset'); t.eq(await t.ev(() => [S.sort, S.hidden.size, S.colw.every((w, i) => w === S.colw0[i])]), [null, 0, true], '表示を初期化');
});
T('table.zoom', async t => {
  const h0 = await t.ev(() => G.rh); await t.p.click('#tz button[data-z="2"]'); const h1 = await t.ev(() => G.rh); await t.p.click('#tz button[data-z="0"]'); const h2 = await t.ev(() => G.rh);
  t.ok(h1 > h0 && h2 < h0, `行高が拡縮 ${h2}<${h0}<${h1}`);
});
T('table.colwidth', async t => {
  const w0 = await t.ev(() => S.colw[5]); const { x, y } = await t.ev(() => { const b = sc.getBoundingClientRect(), j = 5; return { x: b.left + G.cx[j] + ((j + 1 < G.vis.length ? G.cx[j + 1] : G.W) - G.cx[j]) - 1 - sc.scrollLeft, y: b.top + G.hh / 2 } });
  await t.p.mouse.move(x, y); await t.p.mouse.down(); await t.p.mouse.move(x + 80, y, { steps: 4 }); await t.p.mouse.up(); const w1 = await t.ev(() => S.colw[5]); t.ok(w1 > w0 + 40, `ドラッグで列幅拡大 ${w0}→${w1}`);
  await t.p.mouse.dblclick(x + 80, y); const w2 = await t.ev(() => S.colw[5]); t.ok(w2 !== w1, `ダブルクリックで自動調整 ${w1}→${w2}`);
});

/* ───────── 行選択・コピー・キー操作 ───────── */
T('select.rownum', async t => {
  await t.click('rn', 2); t.eq(await t.ev(() => [...S.rsel]), [3], '行番号クリックで選択'); await t.click('rn', 4, null, { modifiers: ['Shift'] }); t.eq(await t.ev(() => [...S.rsel].sort((a, b) => a - b)), [3, 4, 5], 'Shift範囲');
  await t.click('rn', 7, null, { modifiers: ['Control'] }); t.eq(await t.ev(() => S.rsel.size), 4, 'Ctrl追加'); await t.p.keyboard.press('Escape'); t.eq(await t.ev(() => S.rsel.size), 0, 'Escで解除');
});
T('select.no-checkbox', async t => {
  t.eq(await t.ev(() => hasCb()), false, 'フィルター画面ではチェックボックスなし'); t.eq(await t.ev(() => ['selall', 'selnone'].map(a => !!document.querySelector(`#tbar1 [data-act=${a}]`))), [false, false], '上部バーに全選択・全解除なし');
  await t.click('rn', 2); t.eq(await t.ev(() => [...S.rsel]), [3], '行番号クリックで選択'); await t.click('cb', 1); t.eq(await t.ev(() => [...S.rsel]), [2], '左端クリックも行選択(チェックなし)');
});
T('select.pin', async t => {
  const pin = () => t.ev(() => document.querySelector('#tbar1 [data-act=pin]').disabled); t.ok(await pin(), 'フィルターなしでは先頭表示不可');
  await t.setFilter(2, '洋'); t.ok(await pin(), 'フィルター有効(結果のみ表示)では先頭表示不可'); await t.p.click('#tbar1 [data-act=filter]'); await t.settle(200); t.ok(!(await pin()), '解除して全体表示なら先頭表示できる');
  await t.p.click('#tbar1 [data-act=pin]'); const n = await t.ev(() => S.fset.size); t.ok(n > 0 && await t.ev(n => S.view.slice(0, n).every(r => S.fset.has(r)), n), 'フィルター結果が先頭');
  await t.click('rn', n + 2); t.eq(await t.ev(n => S.view.slice(0, n).every(r => S.fset.has(r)), n), true, '行選択しても並びは変わらない');
  await t.p.click('#tbar1 [data-act=pin]'); t.eq(await t.ev(() => S.view.slice(0, 3)), [1, 2, 3], '解除で元の並び');
});
T('select.copy', async t => {
  const g = await t.grid(); await t.click('cell', 0, 2); await t.p.keyboard.press('Control+c'); t.eq(await t.ev(() => window.__clip), g[1][2], 'セルコピー');
  await t.click('rn', 0); await t.click('rn', 1, null, { modifiers: ['Shift'] }); await t.p.focus('#sc'); await t.p.keyboard.press('Control+c'); const clip = await t.ev(() => window.__clip);
  t.eq(clip.split('\n').length, 2, '2行コピー'); t.eq(clip.split('\n')[0].split('\t').length, 17, 'タブ区切り17列'); t.eq(clip.split('\n')[0].split('\t')[1], g[1][1]);
});
T('keys.nav-edit', async t => {
  await t.click('cell', 0, 2); await t.p.keyboard.press('ArrowDown'); await t.p.keyboard.press('ArrowRight'); t.eq(await t.ev(() => [G.act.r, G.act.c]), [2, 3], '矢印移動');
  await t.p.keyboard.press('Enter'); t.ok(await t.ev(() => !$('#ed').hidden), 'Enterで編集開始'); await t.p.keyboard.press('Escape'); t.ok(await t.ev(() => $('#ed').hidden), 'Escで編集終了'); t.eq(await t.chg(), 0);
});
T('edit.cell', async t => {
  const g = await t.grid(); await t.edit(0, 5, 'テスト値'); const r = await t.ev(() => ({ v: S.sh.grid[1][5], old: S.sh.changed.get(KEY(1, 5)), h: S.history.length, c: changeCount(), saved: S.saved }));
  t.eq([r.v, r.old, r.h, r.c, r.saved], ['テスト値', g[1][5], 1, 1, false], '編集の反映'); await t.edit(0, 5, g[1][5]); t.eq(await t.chg(), 0, '元の値に戻すと変更が消える');
});
T('edit.cancel-nochange', async t => {
  await t.dbl('cell', 0, 5); await t.p.keyboard.type('abc'); await t.p.keyboard.press('Escape'); t.eq(await t.ev(() => S.history.length), 0, 'Escは破棄'); await t.dbl('cell', 0, 5); await t.p.keyboard.press('Enter'); t.eq(await t.ev(() => S.history.length), 0, '値が同じなら履歴なし');
});
T('edit.blur-commits', async t => {
  await t.dbl('cell', 1, 5); await t.p.keyboard.type('ブラー確定'); await t.click('cell', 3, 5); t.eq(await t.ev(() => S.sh.grid[2][5]), 'ブラー確定', 'フォーカス外れで確定');
});

/* ───────── 情報パネル ───────── */
T('info.panel', async t => {
  await t.p.click('#ipt'); t.ok(await t.ev(() => !$('#ipw').hidden), 'パネル表示'); await t.click('rn', 2); t.ok(/行 4/.test(await t.p.textContent('#isub')), '選択行の表示'); t.eq(await t.p.locator('#ipbody .ikv').count(), 17, '17項目');
  await t.p.click('#imb'); await t.p.click('#inone'); t.eq(await t.p.locator('#ipbody .ikv').count(), 0, '項目なし'); await t.p.click('#iall'); await t.p.check('#ihe'); const n = await t.p.locator('#ipbody .ikv').count(); const g = await t.grid(); t.eq(n, g[3].filter(v => v !== '').length, '空欄を隠す');
  await t.click('rn', 3, null, { modifiers: ['Shift'] }); t.ok(await t.ev(() => $('#inav').style.display !== 'none'), '複数選択でナビ'); await t.p.click('#inx'); t.ok(/2 \/ 2/.test(await t.p.textContent('#ipos')), '次へ');
});
T('info.changed-highlight', async t => {
  await t.p.click('#ipt'); await t.edit(0, 5, 'ハイライト'); await t.click('rn', 0); t.eq(await t.p.locator('#ipbody .ikv.chg').count(), 1, '変更済み強調'); await t.p.click('#imb'); await t.p.uncheck('#ihl'); t.eq(await t.p.locator('#ipbody .ikv.chg').count(), 0, '強調オフ');
});

/* ───────── フィルター ───────── */
T('filter.card-target-col', async t => {
  await t.p.click('#addCard'); await t.p.selectOption('#cards .qc:nth-child(2) select', { index: 3 }); await t.settle(300);
  const a = await t.ev(() => ({ act: S.actCard === S.cards[1].id, tg: $$('#cards .tg')[1].textContent, lab: [...$$('#cards .seg label')].map(l => l.textContent)[0] }));
  t.ok(a.act, '追加・操作した条件カードが選択状態になる'); t.ok(a.tg.startsWith('対象: C'), '対象列がカードに表示される: ' + a.tg); t.eq(a.lab, '部分一致', '検索方法の表記は部分一致');
  await t.p.click('#cards .qc:nth-child(1) select'); await t.settle(200);
  t.ok(await t.ev(() => S.actCard === S.cards[0].id && $$('#cards .qc.act').length === 1), 'カードを選ぶと選択が切り替わる');
});
T('filter.exact-candidates', async t => {
  await t.p.selectOption('#cards .qc select', '8'); await t.p.check('#cards input[value=exact]');
  t.eq(await t.ev(() => $$('#cards .ci').length), 8, '完全一致は候補を最大8件出す');
  await t.p.fill('#cards input[data-k=text]', 'キャンバス'); await t.settle(300);
  const l = await t.ev(() => [...$$('#cards .ci')].map(e => e.dataset.v));
  t.ok(l.length >= 2 && l.every(v => v.includes('キャンバス')), '入力に応じて候補が絞られる');
  t.ok(l.some(v => v.endsWith(' ')), '末尾が空白の値も別候補として出る');
  await t.p.click('#cards .ci:nth-child(1)'); await t.settle(300);
  t.eq(await t.ev(() => S.cards[0].text), l[0], '候補のクリックで入力欄にセットされる');
  t.ok(await t.ev(() => S.frows.length > 0 && S.frows.every(r => S.sh.grid[r][8] === S.cards[0].text)), 'セットした値と完全一致の行に絞り込まれる');
});
/* ───────── 点検(空白のみ / 入力不備 / 数式エラー) ───────── */
T('inspect.classify', async t => {
  const r = await t.ev(() => { const o = S.insp, c = (v, f = false) => { const k = inspCls(v, f, o); return k.t + ':' + k.g };
    const a = { blank: c(''), sp: c(' '), zw: c('​'), nl: c('\n'), sym: c('-'), ok: c('洋'), name: c('山田　太郎'), lead: c(' 洋'), trail: c('洋 '), tab: c('洋\t'), run: c('山田　　太郎'), nl2: c('A\nB'), ct: c('x​y'), err: c('#N/A'), fOk: c('3', true), fErr: c('#VALUE!', true) };
    o.fm = 'all'; a.fAll = c('3', true); o.fm = 'err'; return a });
  t.eq(r.blank, '0:0', '本当の空欄は対象外'); t.eq(r.sp, '1:0', '空白だけは空白のみ'); t.eq(r.zw, '1:0', 'ゼロ幅だけも空白のみ'); t.eq(r.nl, '1:0', '改行だけも空白のみ');
  t.eq(r.sym, '0:0', '記号だけのセルは無視(正常扱い)'); t.eq(r.ok, '0:0');
  t.eq(r.name, '0:0', '氏名の全角スペース1つは正常'); t.eq(r.run, '2:1', '連続する空白は入力不備(空白)');
  t.eq(r.lead, '2:1', '先頭の空白'); t.eq(r.trail, '2:1', '末尾のNBSP'); t.eq(r.tab, '2:1', '末尾のタブ');
  t.eq(r.nl2, '2:2', 'セル内改行'); t.eq(r.ct, '2:4', '途中の見えない文字(制御文字)');
  t.eq(r.err, '3:0', '#N/A は数式エラー'); t.eq(r.fOk, '0:0', '正常な数式はエラーのみのとき対象外'); t.eq(r.fAll, '3:0', 'すべてのとき数式も対象'); t.eq(r.fErr, '3:0', '数式のエラー値');
});
T('inspect.fix', async t => {
  const r = await t.ev(() => { const o = S.insp, f = v => inspFix(v, o); return { a: f(' 洋 '), b: f('山田　　太郎'), c: f('A\nB'), d: f('A\n'), e: f('x​y'), g: f('洋 ​'), h: f(' '), i: f('​'), j: f('山田　太郎') } });
  t.eq(r.a, '洋', '前後の空白を除去'); t.eq(r.b, '山田　太郎', '連続スペースは1つに'); t.eq(r.c, 'A B', '改行は空白1つ'); t.eq(r.d, 'A', '末尾の改行は削除');
  t.eq(r.e, 'xy', '制御文字を除去'); t.eq(r.g, '洋', '除去で現れた末尾空白も取る'); t.eq(r.h, '', '空白のみは空欄に'); t.eq(r.i, '', 'ゼロ幅だけも空欄に'); t.eq(r.j, '山田　太郎', '正常な値は変えない');
});
T('inspect.items-not-squashed', async t => {
  await t.p.setViewportSize({ width: 1280, height: 480 }); await t.sec('i'); await t.settle(300);
  const r = await t.ev(() => ({ items: $('#si .iitems').getBoundingClientRect().height, one: $('#si .it').getBoundingClientRect().height, sc: $('#si').scrollHeight > $('#si').clientHeight }));
  t.ok(r.items >= r.one * 3 - 2, '縦が低い画面でも点検の3項目が潰れない(' + r.items + 'px)'); t.ok(r.sc, 'はみ出す分はパネルのスクロールで見られる');
  await t.p.setViewportSize({ width: 1400, height: 800 });
});
T('inspect.panel', async t => {
  await t.sec('i'); await t.settle(300);
  t.ok(await t.ev(() => $$('#si .iit').length === 3 && !/[①②③]/.test($('#si .iitems').textContent)), '点検項目が縦に3つ(番号なし)');
  t.ok(await t.ev(() => $$('#si .iosum').length === 2 && $$('#si .iop').length === 0 && !$('#si .iosum[data-o="0"]')), '空白のみにオプションはなく、他の2項目のオプションは初期は折りたたみ(現在の設定を要約表示)');
  await t.p.click('#si .iosum[data-o="1"]'); await t.settle(200);
  t.ok(await t.ev(() => $$('#si .iop').length === 1 && $('#si .iosum[data-o="1"]').textContent.includes('空白・改行・制御文字')), '開くとオプションが出る');
  await t.p.click('#si .it:nth-child(2) .isw'); await t.settle(200);
  t.ok(await t.ev(() => !S.insp.on[1] && $$('#si .iosum').length === 1), '項目をオフにするとオプションごと畳まれる');
  t.ok(await t.ev(() => { const b = $('#si .it.off .ib'); return b && b.textContent.trim() !== '' && getComputedStyle(b).color === 'rgb(138, 148, 161)' }), 'オフの項目は件数バッジを残したまま灰色にする'); await t.p.click('#si .it.off .isw'); await t.settle(200);
  const before = await t.ev(() => { const g = S.sh.grid; let c = 0; for (const r of S.sh.all) if (/^\s|\s$/.test(g[r][8])) c++; return c });
  t.ok(before > 0, 'ダミーに末尾空白の値がある');
  await t.p.click('#iSb'); await t.p.click('#iDd .iopt[data-c="8"]'); await t.settle(300);
  t.ok(await t.ev(() => $$('#si .icr').every(e => /空白|改行|制御文字|不要|エラー|数式/.test(e.textContent))), '列選択後、候補一覧は不備のある値だけ(バッジは中身を表示)');
  t.ok(await t.ev(() => !!tgtInfo() && tgtInfo().col === 8), '点検で選んだ列がテーブルの対象列になる');
  await t.p.click('#iSb'); await t.p.click('#iDd .iopt[data-c="-1"]'); await t.settle(300);
  t.ok(await t.ev(() => { const i = tgtInfo(); return i.col === -1 && i.cols.has(8) && !i.cols.has(0) }), '全列のときは不備のある列だけが対象列になる');
  await t.p.click('#iSb'); await t.p.click('#iDd .iopt[data-c="8"]'); await t.settle(300);
  t.eq(await t.ev(() => [...$$('#si .ifb')].map(b => b.textContent).join(',')), 'すべて,空白のみ,不備,数式', '絞り込みは すべて/不要/不備/数式 の4つ');
  t.ok(await t.ev(() => !$('#iRe') && !$('#si .muted') && $('#iFix').classList.contains('igo')), '再点検ボタン・確認のみの説明文はなく、修正実行ボタンは黄色の実行ボタン');
  t.ok(await t.ev(() => !document.querySelector('[data-act=inspon]') && !!document.querySelector('[data-act=pin]')), '不備のみ表示は無く、先頭表示だけ');
  t.ok(await t.ev(() => document.querySelector('[data-act=pin]').disabled), '候補を選ぶまで先頭表示は押せない');
  await t.p.click('#si .icr'); await t.settle(300);
  t.ok(await t.ev(() => S.insp.sel.size === 1 && S.npred === 0 && S.frows.length === S.sh.all.length && S.view.length === S.sh.all.length), '候補クリックは選択のみ(絞り込まない・フィルター結果に影響しない)');
  await t.p.click('#si .icr >> nth=1'); await t.settle(200);
  t.eq(await t.ev(() => S.insp.sel.size), 2, '続けてクリックすると選択が追加される');
  t.ok(await t.ev(() => S.insp.rows.size > 0 && [...S.insp.rows].every(r => S.insp.sel.has('v' + S.sh.grid[r][8]))), '選択した値の行が青表示の対象');
  await t.p.click('[data-act=pin]'); await t.settle(300);
  t.ok(await t.ev(() => { const n = S.insp.rows.size; return S.pin && S.view.slice(0, n).every(r => S.insp.rows.has(r)) && S.view.length === S.sh.all.length }), '先頭表示は選択した候補の行を先頭へ');
  await t.p.click('[data-act=pin]'); await t.settle(200);
  await t.p.click('#iNone'); await t.settle(200); t.eq(await t.ev(() => S.insp.sel.size), 0, '全て解除');
  await t.p.click('#iAll'); await t.settle(200); t.eq(await t.ev(() => S.insp.sel.size === document.querySelectorAll('#si .icr').length), true, '全て選択');
  t.ok(await t.ev(() => !!document.querySelector('#si .ich #iAll') && !document.querySelector('#iClr') && !document.querySelector('#si .iflt')), '全選択・解除は絞り込みボタンの行にあり、絞り込み解除バナーは無い');
  await t.p.click('#iNone'); await t.settle(200);
  t.ok(await t.ev(() => { const b = S.insp.on.slice(), n0 = S.sh.istat = null, st = inspStat().tot.slice(); S.insp.on = [false, false, false]; S.sh.istat = null; const st2 = inspStat().tot; S.insp.on = b; S.sh.istat = null; return st.join() === st2.join() && st.some(x => x > 0) }), '項目をオフにしても件数は変わらない');
  const h0 = await t.ev(() => S.history.length); await t.p.click('#iFix'); await t.settle(400);
  t.eq(await t.ev(() => S.history.length), h0 + 1, '修正は履歴に1件積まれる');
  t.eq(await t.ev(() => { let c = 0; for (const r of S.sh.all) if (/^\s|\s$/.test(S.sh.grid[r][8])) c++; return c }), 0, '修正後は前後の空白が残らない');
  await t.p.keyboard.press('Control+z'); await t.settle(300);
  t.eq(await t.ev(() => { let c = 0; for (const r of S.sh.all) if (/^\s|\s$/.test(S.sh.grid[r][8])) c++; return c }), before, '取り消しで元に戻る');
});
T('filter.fuzzy', async t => {
  const { g } = await ref(t); await t.p.click('#addCard'); await t.setFilter(2, '洋'); const exp = g.slice(1).filter(r => r[2] === '洋').length; t.eq(await t.ev(() => S.frows.length), exp, '該当件数'); t.ok((await t.p.textContent('#hit')).includes(String(exp)), '件数表示'); t.eq(await t.p.textContent('#qCnt'), '1');
});
T('filter.exact', async t => {
  const { g } = await ref(t); await t.setFilter(8, 'キャンバス・油彩', 'exact'); t.eq(await t.ev(() => S.frows.length), g.slice(1).filter(r => r[8] === 'キャンバス・油彩').length);
});
T('filter.blank', async t => {
  const { g } = await ref(t); await t.setFilter(3, null, 'blank'); t.eq(await t.ev(() => S.frows.length), g.slice(1).filter(r => r[3] === '').length, '空欄の件数(空行含む)');
});
T('filter.and', async t => {
  const { g } = await ref(t); await t.setFilter(2, '洋'); await t.p.click('#addCard'); await t.setFilter(8, '油彩'); t.eq(await t.ev(() => S.frows.length), g.slice(1).filter(r => r[2] === '洋' && r[8].includes('油彩')).length, 'AND条件');
});
T('filter.allcols-width', async t => {
  const { g } = await ref(t); await t.setFilter(-1, 'キャンバス'); const exp = g.slice(1).filter(r => r.join('\n').normalize('NFKC').includes('キャンバス')).length; const n = await t.ev(() => S.frows.length); t.ok(n >= exp && n > 0, `全列・全角半角同一視 (${n}>=${exp})`);
  await t.p.fill('#cards input[data-k=text]', 'ｷｬﾝﾊﾞｽ'); await t.settle(); t.eq(await t.ev(() => S.frows.length), n, '半角カナでも同件数');
});
T('filter.toggle-delete', async t => {
  await t.setFilter(2, '洋'); const n = await t.ev(() => S.frows.length); await t.p.uncheck('#cards input[data-k=on]'); await t.settle(100); t.eq(await t.ev(() => S.view.length), 323, '条件オフで全件');
  await t.p.check('#cards input[data-k=on]'); await t.settle(100); t.eq(await t.ev(() => S.view.length), n); await t.p.click('#tbar1 [data-act=filter]'); t.eq(await t.ev(() => S.view.length), 323, 'フィルター解除ボタン'); t.ok(/解除/.test(await t.p.textContent('#tbar1 [data-act=filter]')));
  await t.p.click('#tbar1 [data-act=filter]'); t.eq(await t.ev(() => S.view.length), n); await t.p.click('#cards [data-act=del]'); await t.settle(100); t.eq(await t.ev(() => [S.cards.length, S.view.length]), [0, 323], '条件削除');
});
T('filter.clear-button', async t => {
  await t.setFilter(2, '洋'); await t.p.click('#cards .iw .clr'); await t.settle(); t.eq(await t.ev(() => [S.cards[0].text, S.view.length]), ['', 323]);
});

/* ───────── 検索置換 ───────── */
const origGridOf = t => t.grid();
const applyAll = async t => { await t.p.click('#subAll'); await t.settle(150); await t.p.click('#subGo'); await t.settle(200) };
T('replace.text', async t => {
  const g0 = await t.grid(); await t.setRepl(8, '紙・', '和紙・'); const nrow = await t.p.locator('#subBody .sr').count(); t.ok(nrow > 0, '候補が出る'); await applyAll(t);
  const g1 = await t.grid(); let exp = 0; g0.forEach((r, i) => { if (i && r[8].includes('紙・')) exp++; }); const bad = g0.flatMap((r, i) => r.map((v, c) => [i, c, v])).filter(([i, c, v]) => i && g1[i][c] !== (c === 8 ? v.split('紙・').join('和紙・') : v));
  t.eq(bad.length, 0, '置換結果(材質のみ変更・他は不変)'); t.eq(await t.chg(), exp, '変更件数'); t.ok((await t.p.textContent('#rBanner')).includes('置換'), '完了バナー');
  t.eq(await t.ev(() => S.history.length), 1); await t.p.click('#tbar1 [data-act=undo]'); t.eqGrid(await t.grid(), g0, '取り消しで完全復元'); await t.p.click('#tbar1 [data-act=redo]'); t.eqGrid(await t.grid(), g1, 'やり直し');
});
T('replace.scope-filter', async t => {
  const g0 = await t.grid(); await t.setFilter(2, '洋'); await t.setRepl(8, '紙・', '和紙・'); await applyAll(t); const g1 = await t.grid();
  const diff = g1.map((r, i) => i && r[8] !== g0[i][8] ? i : 0).filter(Boolean); t.ok(diff.length > 0 && diff.every(i => g0[i][2] === '洋'), 'フィルター結果の行のみ変更');
  const all = g0.slice(1).filter(r => r[8].includes('紙・')).length; t.ok(all > diff.length, '前提: フィルター外にも候補がある');
});
T('replace.no-toggle-buttons', async t => {
  await t.sec('r'); t.eq(await t.ev(() => [!!$('#scopeB'), !!$('#unitB')]), [false, false], '対象切替・モード切替ボタンは無い');
  t.eq(await t.ev(() => [...document.querySelectorAll('#rail button[data-sec]')].map(b => b.dataset.sec).join('')), 'qirxo', '左メニュー: フィルター/点検/検索置換/条件式/出力');
});
T('replace.string-vs-item', async t => {
  const g0 = await t.grid(); await t.sec('r'); await t.p.selectOption('#rCol', '8'); await t.p.fill('#rQ', '紙・'); await t.p.fill('#rRep', '和紙・'); await t.settle(400);
  t.eq(await t.ev(() => S.rp.mode), 'part', '既定は部分一致(文字列置換)'); t.eq(await t.ev(() => rpNew('紙・墨')), '和紙・墨', '部分一致は一致部分だけ置換');
  await t.p.click('#meth [data-m=exact]'); await t.p.fill('#rRep', '和紙・'); await t.settle(200); t.eq(await t.ev(() => rpNew('紙・墨')), '和紙・墨', '完全一致も文字列置換');
  await t.p.click('#meth [data-m=fuzzy]'); await t.settle(300); t.eq(await t.ev(() => rpNew('紙・墨')), await t.ev(() => S.rp.rep), 'あいまい検索はセル全体を置換');
});
T('replace.item-fuzzy', async t => {
  const g0 = await t.grid(); await t.sec('r'); await t.p.selectOption('#rCol', '8'); await t.p.click('#meth [data-m=fuzzy]'); await t.p.fill('#rQ', 'キャンバス・油彩'); await t.settle(600);
  const vals = await t.ev(() => S.rp.rows.map(x => x.v)); const want = [...new Set(g0.slice(1).map(r => r[8]).filter(v => v.normalize('NFKC').replace(/\s/g, '') === 'キャンバス・油彩'))]; t.ok(want.length >= 2 && want.every(v => vals.includes(v)), `表記ゆれ候補が全て出る(期待${want.length}種)`);
  await t.p.click('#subAll'); await t.settle(200); t.eq(await t.ev(() => S.rp.rep), 'キャンバス・油彩', '置換文字列は最多件数の値を自動入力'); await t.p.click('#subGo'); await t.settle(200);
  const g1 = await t.grid(); const sel = new Set(vals); const bad = g0.flatMap((r, i) => i ? [[i, r[8]]] : []).filter(([i, v]) => g1[i][8] !== (sel.has(v) ? 'キャンバス・油彩' : v)); t.eq(bad.length, 0, '選択した表記が全て統一される');
});
T('replace.item-fuzzy-top-selectable', async t => {
  await t.sec('r'); await t.p.selectOption('#rCol', '8'); await t.p.click('#meth [data-m=fuzzy]'); await t.p.fill('#rQ', 'キャンバス・油彩'); await t.settle(600);
  await t.p.click('#subBody .sr:nth-child(1)'); await t.settle(300);
  t.ok(await t.ev(() => S.rp.selRows.size > 0), '置換後と同じ値の最上位候補でも対象行になる');
  t.ok(await t.ev(() => $('#subGo').disabled), '変更されるセルがなければ実行できない');
  await t.p.click('#subBody .sr:nth-child(2)'); await t.settle(300);
  t.ok(await t.ev(() => !$('#subGo').disabled && S.rp.ncell === 2), '他の候補を足すと変更セルだけ数える');
});
T('replace.item-fuzzy-symbol-variants', async t => {
  const g0 = await t.grid(); await t.sec('r'); await t.p.selectOption('#rCol', '8'); await t.p.click('#meth [data-m=fuzzy]'); await t.p.fill('#rQ', '紙・墨'); await t.settle(600);
  const vals = await t.ev(() => S.rp.rows.map(x => x.v)); const want = [...new Set(g0.slice(1).map(r => r[8]).filter(v => v.normalize('NFKC').replace(/[\s・]/g, '') === '紙墨'))]; t.ok(want.length >= 2 && want.every(v => vals.includes(v)), `記号・空白違いが全て候補に出る(語順無視ON既定) 欠落=${want.filter(v => !vals.includes(v)).join('|')}`);
  t.ok(vals.includes('紙・墨書'), '部分一致(紙・墨書)も出る');
});
T('replace.item-modes', async t => {
  const g0 = await t.grid(); await t.sec('r'); await t.p.selectOption('#rCol', '2');
  for (const [m, f] of [['exact', v => v === '洋'], ['part', v => v.includes('洋')]]) { await t.p.click(`#meth [data-m=${m}]`); await t.p.fill('#rQ', '洋'); await t.settle(500); const n = await t.ev(() => S.rp.rows.reduce((a, x) => a + x.n, 0)); t.eq(n, g0.slice(1).filter(r => f(r[2])).length, m + 'の件数'); }
});
T('replace.empty-rep-confirm', async t => {
  const g0 = await t.grid(); await t.setRepl(8, '紙・', ''); await t.p.click('#subAll'); await t.settle(150); await t.p.click('#subGo'); await t.settle(200); t.ok(t.dialogs.some(m => /空欄/.test(m)), '確認ダイアログ'); t.eq(await t.grid(), g0, 'キャンセルで未変更');
  t.p.removeAllListeners('dialog'); t.p.on('dialog', d => { t.dialogs.push(d.message()); d.accept() }); await t.p.click('#subGo'); await t.settle(200); const g1 = await t.grid(); t.ok(g0.slice(1).every((r, i) => g1[i + 1][8] === r[8].split('紙・').join('')), '承諾で削除置換');
});
T('replace.row-uncheck', async t => {
  const g0 = await t.grid(); await t.setRepl(8, '紙・', '和紙・'); await t.p.click('#subAll'); await t.settle(200); await t.p.click('#tbar1 [data-act=pin]'); const r0 = await t.ev(() => S.view[0]);
  await t.click('cb', 0); t.ok(await t.ev(r => S.rp.off.has(r), r0), '候補行のチェックを外す'); await t.p.click('#subGo'); await t.settle(200); t.eq((await t.grid())[r0][8], g0[r0][8], '外した行は未変更'); t.ok((await t.chg()) > 0);
});
T('replace.all-none', async t => {
  await t.setRepl(8, '紙・', '和紙・'); await t.p.click('#subAll'); await t.settle(200); const n = await t.ev(() => S.rp.selRows.size); t.ok(n > 0);
  await t.p.click('#subNone'); await t.settle(150); t.eq(await t.ev(() => [S.rp.sel.size, S.rp.selRows.size]), [0, 0], '全て解除'); await t.p.click('#subAll'); await t.settle(150); t.eq(await t.ev(() => S.rp.selRows.size), n, '全て有効');
  t.eq(await t.ev(() => [!!document.querySelector('#subBody .sr input'), $$('#subBody .sr.sel').length === S.rp.rows.length]), [false, true], '候補一覧にチェックボックスなし・クリックで有効(青)');
});
T('replace.activate-auto-check', async t => {
  await t.setRepl(8, '紙・', '和紙・'); t.eq(await t.ev(() => S.rp.selRows.size), 0, '有効にするまで対象なし'); await t.p.locator('#subBody .sr').first().click(); await t.settle(150);
  const v = await t.ev(() => S.rp.rows[0].v), n = await t.ev(v => S.view.filter(r => S.sh.grid[r][8] === v).length, v); t.eq(await t.ev(() => S.rp.selRows.size), n, '有効にした値の表示中の行が自動でチェックされる');
  await t.p.locator('#subBody .sr').first().click(); await t.settle(150); t.eq(await t.ev(() => S.rp.selRows.size), 0, '無効に戻すとチェックも外れる');
});
T('replace.manual-row', async t => {
  const g0 = await t.grid(); await t.sec('r'); await t.p.click('#meth [data-m=fuzzy]'); await t.p.selectOption('#rCol', '8'); await t.p.fill('#rQ', '紙・'); await t.p.fill('#rRep', '和紙'); await t.settle(500);
  const r = await t.ev(() => S.view.find(r => !S.rp.cand.has(r) && S.sh.grid[r][8] !== '')); const i = await t.ev(r => S.view.indexOf(r), r);
  await t.click('cb', i); t.ok(await t.ev(r => S.rp.on.has(r) && S.rp.selRows.has(r), r), '候補一覧にない値の行も個別にチェックできる'); t.ok(await t.ev(r => !S.rp.cand.has(r), r), '有効な値の行(青)にはならない');
  await t.p.click('#subGo'); await t.settle(200); t.eq((await t.grid())[r][8], '和紙', 'チェックした行だけ置換'); t.eq(await t.chg(), 1, '変更は1セルのみ'); t.ok(g0[r][8] !== '和紙');
  await t.p.click('#subNone'); await t.settle(150); t.eq(await t.ev(() => S.rp.on.size), 0, '全て解除で個別チェックも外れる');
});
T('replace.manual-row-limits', async t => {
  await t.sec('r'); await t.p.selectOption('#rCol', '8'); await t.p.fill('#rQ', '紙・'); await t.p.fill('#rRep', '和紙・'); await t.settle(500);
  const r = await t.ev(() => S.view.find(r => !S.sh.grid[r][8].includes('紙・') && S.sh.grid[r][8] !== '')); t.eq(await t.ev(r => rowChk(r), r), false, '文字列モードでは一致文字のない行は選べない');
  await t.p.click('#meth [data-m=fuzzy]'); await t.p.selectOption('#rCol', '-1'); await t.p.fill('#rQ', '紙・'); await t.settle(500); t.eq(await t.ev(r => rowChk(r), r), false, '全列検索では候補一覧にない値の行は選べない');
});
T('replace.disabled-states', async t => {
  await t.sec('r'); t.ok(await t.ev(() => $('#subGo').disabled), '未入力では実行不可'); await t.setRepl(8, '紙・', '紙・'); await t.p.click('#subAll'); await t.settle(150); t.ok(await t.ev(() => $('#subGo').disabled), '検索=置換なら実行不可');
});
T('replace.badge', async t => {
  await t.setRepl(8, '紙・', '和紙・'); await t.p.click('#subAll'); await t.settle(150); const cnt = () => t.p.textContent('#rCnt');
  await t.p.click('#subNone'); await t.settle(150); t.eq(await cnt(), '', 'チェックが無ければバッジなし');
  await t.p.click('#subAll'); await t.settle(150); const n = await t.ev(() => S.rp.effv.size); t.ok(n > 0, '選択あり'); t.eq(await cnt(), String(n), '実行できる項目数をバッジに表示');
  await t.setRepl(8, '紙・', '紙・'); await t.p.click('#subAll'); await t.settle(150); t.ok(await t.ev(() => $('#subGo').disabled), '実行不可'); t.eq(await cnt(), '', '実行不可ならバッジなし(検索=置換)');
});
T('replace.col-pinned', async t => {
  await t.sec('r'); await t.p.click('[data-act=cols]'); await t.p.uncheck('#cvList input[data-c="8"]'); await t.sec('r'); await t.sec('q'); await t.sec('r'); await t.p.selectOption('#rCol', '8'); await t.settle(200); t.ok(await t.ev(() => G.vis.includes(8)), '対象列は非表示指定でも表示');
});

T('replace.colors', async t => {
  await t.setRepl(8, 'キャンバス・油彩', ''); await t.p.click('#meth [data-m=part]'); await t.p.fill('#rRep', '油絵'); await t.settle(400); await t.p.click('#subAll'); await t.settle(300);
  const px = (c, sel) => t.ev(([c, sel]) => { if (sel) S.csel = new Set([c]); draw(); const i = S.view.findIndex(r => S.rp.selRows.has(r)), j = G.vis.indexOf(c); ensureVisible(i, j); draw();
    const x = colX(j, sc.scrollLeft), y = G.hh + i * G.rh - sc.scrollTop, at = (ax, ay) => '#' + [...g2.getImageData(Math.round(ax * G.dpr), Math.round(ay * G.dpr), 1, 1).data].slice(0, 3).map(v => v.toString(16).padStart(2, '0')).join('');
    return [at(x + 5, y + 3), at(x + .5, y + 8)] }, [c, sel]);
  t.eq(await px(8), ['#a8dfb6', '#7fb0f5'], '置換セルは緑、該当列は青線');
  t.eq((await px(2))[0], '#e6f6ea', '対象行は薄緑'); t.eq((await px(2, true))[0], await t.ev(() => mulC(RC.sel, RC.sl)), '選んだ列は乗算');
  await t.ev(() => { S.csel = new Set(); rowToggle([...S.rp.selRows][0]); draw() }); t.eq(await t.ev(() => { const r = [...S.rp.off][0]; return [repBg(false, false, S.rp.cand.has(r), false, false, false), S.rp.selRows.has(r)] }), ['#e6f6ea', false], '対象外の行も薄緑'); await t.ev(() => { rowToggle([...S.rp.off][0]) });
  await t.ev(() => { S.csel = new Set(); draw() }); await t.p.click('#subGo'); await t.settle(300);
  t.ok(await t.ev(() => { draw(); return $('.pager').classList.contains('rp') && S.wb.sheets[0].changed.size > 0 && repBg(false, false, false, false, false, false) === '#ffffff' }), '変更済みの色は付けない');
});

/* 条件式 */
const exprSetup = async (t, xt, col) => { await t.sec('x'); await t.p.selectOption('#rCol', String(col)); await t.ev(xt => { S.rp.xt = xt; xChanged() }, xt); await t.settle(300) };
T('expr.divide', async t => {
  const g0 = await t.grid(); await exprSetup(t, [{ t: 'col', c: 9 }, { t: 'op', v: '/' }, { t: 'num', v: '10' }], 10);
  const exp = new Map(); let skipE = 0, skipN = 0; g0.forEach((r, i) => { if (!i) return; const s = r[9]; if (s.trim() === '') { skipE++; return } const v = Number(s.replace(/,/g, '')); if (!Number.isFinite(v)) { skipN++; return } const x = fmtN(v / 10); if (x !== r[10]) exp.set(i, x) });
  t.eq(await t.ev(() => S.rp.xres.size), exp.size, '変更対象の行数'); t.eq(await t.ev(() => S.rp.xskip), skipE + skipN, 'スキップ行数'); await t.p.click('#subGo'); await t.settle(200); t.ok(t.dialogs.some(m => /書き換えます/.test(m) && /全データ/.test(m)), '実行前の確認(全データ)'); t.eq(await t.chg(), 0, 'キャンセルで未変更'); t.p.removeAllListeners('dialog'); t.p.on('dialog', d => { t.dialogs.push(d.message()); d.accept() }); await t.p.click('#subGo'); await t.settle(200); const g1 = await t.grid();
  t.eq([...exp].filter(([i, x]) => g1[i][10] !== x).length, 0, '計算結果'); t.eq(await t.chg(), exp.size, '変更件数'); t.eq(await t.ev(() => S.history.length), 1); await t.p.click('#tbar1 [data-act=undo]'); t.eq(await t.grid(), g0, '取り消し');
});
T('expr.precedence', async t => {
  await exprSetup(t, [{ t: 'num', v: '1' }, { t: 'op', v: '+' }, { t: 'num', v: '2' }, { t: 'op', v: '*' }, { t: 'num', v: '3' }], 10); t.eq(await t.ev(() => [...S.rp.xres.values()][0]), '7', '1+2*3');
  await t.ev(() => { S.rp.xt = [{ t: 'par', v: '(' }, { t: 'num', v: '1' }, { t: 'op', v: '+' }, { t: 'num', v: '2' }, { t: 'par', v: ')' }, { t: 'op', v: '*' }, { t: 'num', v: '3' }]; xChanged() }); await t.settle(200); t.eq(await t.ev(() => [...S.rp.xres.values()][0]), '9', '(1+2)*3');
  await t.ev(() => { S.rp.xt = [{ t: 'num', v: '0.1' }, { t: 'op', v: '+' }, { t: 'num', v: '0.2' }]; xChanged() }); await t.settle(200); t.eq(await t.ev(() => [...S.rp.xres.values()][0]), '0.3', '浮動小数の丸め');
});
T('expr.concat', async t => {
  const g0 = await t.grid(); await exprSetup(t, [{ t: 'col', c: 2 }, { t: 'op', v: '&' }, { t: 'txt', v: '/' }, { t: 'op', v: '&' }, { t: 'col', c: 3 }], 3); const r = await t.ev(() => [...S.rp.xres][0]); t.eq(r[1], g0[r[0]][2] + '/' + g0[r[0]][3], '列&文字&列');
});
T('expr.errors', async t => {
  await exprSetup(t, [{ t: 'num', v: '1' }, { t: 'op', v: '/' }, { t: 'num', v: '0' }], 10); t.ok(await t.ev(() => S.rp.xs.bad.size > 0), '0除算は不正'); t.ok(await t.ev(() => $('#subGo').disabled));
  await t.ev(() => { S.rp.xt = [{ t: 'txt', v: 'a' }, { t: 'op', v: '+' }, { t: 'num', v: '1' }]; xChanged() }); await t.settle(200); t.ok(await t.ev(() => S.rp.xs.bad.size > 0), '文字を計算に使うと不正');
  await t.ev(() => { S.rp.xt = [{ t: 'num', v: '1' }, { t: 'op', v: '+' }]; xChanged() }); await t.settle(200); t.ok(await t.ev(() => S.rp.xs.inc && S.rp.xres.size === 0), '未完成の式は適用対象なし');
});
T('expr.ops-buttons', async t => {
  await t.sec('x'); const st = () => t.ev(() => [...document.querySelectorAll('#xops button')].map(b => b.disabled).join('')); const s0 = await st();
  await t.ev(() => { S.rp.xt = [{ t: 'num', v: '1' }]; xChanged() }); await t.settle(100); const s1 = await st(); t.ok(s0 !== s1, '値の後は演算子が有効になる'); await t.p.click('#xclr'); t.eq(await t.ev(() => S.rp.xt.length), 0, '式の消去');
});

/* ───────── 変更一覧 ───────── */
T('changes.list', async t => {
  const g0 = await t.grid(); await t.edit(0, 5, 'A1'); await t.edit(2, 8, 'B2'); await t.p.click('button.t[data-t=chg]'); await t.settle(200);
  t.eq(await t.p.textContent('#chgCnt'), '2', 'バッジ'); t.eq(await t.p.locator('#chB td.rn').count(), 2); const row = await t.p.locator('#chB tr').first().innerText(); t.ok(row.includes(g0[1][5]) && row.includes('A1'), '変更前/後の表示');
});
T('changes.delete-undo', async t => {
  const g0 = await t.grid(); await t.edit(0, 5, 'A1'); await t.edit(1, 5, 'A2'); await t.edit(2, 5, 'A3'); await t.p.click('button.t[data-t=chg]'); await t.settle(200);
  t.ok(await t.ev(() => document.querySelector('#tbar2 [data-act=chgdel]').disabled), '未選択では削除不可'); await t.p.locator('#chB td.rn').nth(0).click(); await t.p.locator('#chB td.rn').nth(1).click(); t.ok(/\(2\)/.test(await t.p.textContent('#tbar2 [data-act=chgdel]')), '選択数表示');
  await t.p.click('#tbar2 [data-act=chgdel]'); await t.settle(200); t.eq(await t.chg(), 1, '2件削除'); const g1 = await t.grid(); t.eq([g1[1][5], g1[2][5], g1[3][5]], [g0[1][5], g0[2][5], 'A3'], '元の値へ戻る');
  await t.p.click('#tbar2 [data-act=undo]'); t.eq(await t.chg(), 3, '取り消しで復活'); await t.p.click('#tbar2 [data-act=redo]'); t.eq(await t.chg(), 1, 'やり直しで再削除');
});
T('changes.select-all-shift', async t => {
  for (let i = 0; i < 6; i++) await t.edit(i, 5, 'X' + i); await t.p.click('button.t[data-t=chg]'); await t.settle(200); await t.p.locator('#chB td.rn').nth(1).click(); await t.p.locator('#chB td.rn').nth(4).click({ modifiers: ['Shift'] }); t.eq(await t.ev(() => CH.sel.size), 4, 'Shift範囲');
  await t.p.click('#chAll'); t.eq(await t.ev(() => CH.sel.size), 6, '見出しで全選択'); t.ok(await t.ev(() => $('#chAll').checked), 'ヘッダーがチェック'); await t.p.click('#chAll'); t.eq(await t.ev(() => CH.sel.size), 0, '全解除');
  await t.p.locator('#chB td.rn').nth(0).click(); t.ok(await t.ev(() => $('#chAll').indeterminate), '一部選択は中間状態');
});
T('changes.same-cell-twice', async t => {
  const g0 = await t.grid(); await t.edit(0, 5, 'one'); await t.edit(0, 5, 'two'); t.eq(await t.chg(), 1, '同じセルは1件'); await t.p.click('button.t[data-t=chg]'); await t.settle(200); t.ok((await t.p.locator('#chB tr').first().innerText()).includes(g0[1][5]), '変更前は最初の値');
  await t.p.locator('#chB td.rn').first().click(); await t.p.click('#tbar2 [data-act=chgdel]'); t.eq((await t.grid())[1][5], g0[1][5], '最初の値まで戻る'); await t.p.click('#tbar2 [data-act=undo]'); t.eq((await t.grid())[1][5], 'two', '取り消しで直前の値');
});
T('changes.no-limit-virtual', async t => {
  const n = await t.ev(() => { const items = []; for (let r = 1; r < S.sh.grid.length; r++) for (let c = 0; c < 17; c++) items.push({ r, c, nw: 'v' + r + '_' + c }); return commit('大量', items) }); t.eq(n, 323 * 17, '大量変更');
  await t.p.click('button.t[data-t=chg]'); await t.settle(300); t.eq(await t.p.textContent('#chgCnt'), String(323 * 17)); const dom = await t.p.locator('#chB td.rn').count(); t.ok(dom < 200, `DOMは可視範囲のみ(${dom})`);
  await t.ev(() => { const b = $('#chgList'); b.scrollTop = 1e9; b.dispatchEvent(new Event('scroll')) }); await t.settle(300); const last = await t.p.locator('#chB td.rn span').last().textContent(); t.eq(last, '324', '最終行まで到達(上限なし)');
  await t.p.click('#chAll'); await t.p.click('#tbar2 [data-act=chgdel]'); await t.settle(300); t.eq(await t.chg(), 0, '全件削除');
});
T('changes.csv', async t => {
  const g0 = await t.grid(); await t.edit(0, 5, 'カンマ,"引用"'); await t.edit(1, 8, '改行ok'); await t.sec('o'); const { file, name } = await t.dl('#logOut'); t.ok(/_変更一覧\.csv$/.test(name), 'ファイル名 ' + name);
  const txt = fs.readFileSync(file, 'utf8'); t.ok(txt.charCodeAt(0) === 0xFEFF, 'BOM付き'); const lines = txt.slice(1).split('\r\n'); t.eq(lines[0], 'シート,セル,変更列,変更前,変更後'); t.eq(lines.length, 3, '行数'); t.ok(lines[1].includes('"カンマ,""引用"""'), 'CSVエスケープ'); t.ok(lines[1].startsWith('Sheet0,F2,'), 'セル参照');
});
T('changes.output-disabled', async t => {
  await t.sec('o'); t.ok(await t.ev(() => $('#logOut').disabled), '変更なしは変更一覧出力不可'); await t.edit(0, 5, 'x'); await t.sec('o'); await t.sec('o'); t.ok(await t.ev(() => !$('#logOut').disabled), '変更後は有効');
});

/* ───────── 複数シート・数式(実行時にopenpyxlでフィクスチャを生成。コミットしない) ───────── */
let MULTI = null;
const multiFile = () => { if (MULTI) return MULTI; MULTI = path.join(TMP, 'multi.xlsx');
  cp.spawnSync('python3', ['-c', `import openpyxl,sys\nwb=openpyxl.Workbook();a=wb.active;a.title='一覧'\na.append(['名','数','倍'])\nfor i in range(1,6):a.append(['品%d'%i,i,'=B%d*2'%(i+1)])\nb=wb.create_sheet('別表');b.append(['名','数'])\nfor i in range(1,4):b.append(['別%d'%i,i*10])\nwb.save(sys.argv[1])`, MULTI]); return MULTI };
T('multi.switch-sheets', async t => {
  const t2 = await open(t.browser, { file: multiFile() }); t.eq(await t2.ev(() => [$('#sheetSel').style.display !== 'none', [...$('#sheetSel').options].map(o => o.text)]), [true, ['一覧', '別表']], 'シート選択欄');
  t.eq(await t2.ev(() => S.sh.grid.length), 6); await t2.p.selectOption('#sheetSel', '1'); await t2.settle(200); t.eq(await t2.ev(() => [S.sh.name, S.sh.grid.length, S.view.length]), ['別表', 4, 3], 'シート切替');
  await t2.p.selectOption('#sheetSel', '0'); await t2.settle(200); t.eq(await t2.ev(() => S.sh.name), '一覧'); await t2.ctx.close();
}, { need: 'py' });
T('multi.changes-across-sheets', async t => {
  const t2 = await open(t.browser, { file: multiFile() }); await t2.edit(0, 0, 'A変更'); await t2.p.selectOption('#sheetSel', '1'); await t2.settle(200); await t2.edit(1, 0, 'B変更'); t.eq(await t2.chg(), 2, '両シートの変更合計');
  await t2.p.click('button.t[data-t=chg]'); await t2.settle(200); t.eq(await t2.p.locator('#chB tr').count(), 2); t.ok((await t2.p.locator('#chgList thead').innerText()).includes('シート'), 'シート列が出る'); const rows = await t2.p.locator('#chB tr').allInnerTexts(); t.ok(rows.some(r => r.includes('一覧')) && rows.some(r => r.includes('別表')), '各行にシート名');
  await t2.p.click('#chAll'); await t2.p.click('#tbar2 [data-act=chgdel]'); await t2.settle(200); t.eq(await t2.chg(), 0, '複数シートの変更を一括削除'); t.eq(await t2.ev(() => S.wb.sheets.map(s => s.grid[1][0])), ['品1', '別1'], '両シートとも復元');
  await t2.p.click('#tbar2 [data-act=undo]'); t.eq(await t2.chg(), 2, '取り消しで両シート復活'); await t2.ctx.close();
}, { need: 'py' });
T('multi.save-both-sheets', async t => {
  const t2 = await open(t.browser, { file: multiFile() }); await t2.edit(0, 0, 'A変更'); await t2.p.selectOption('#sheetSel', '1'); await t2.settle(200); await t2.edit(1, 0, 'B変更'); await t2.sec('o'); const { file } = await t2.dl('#saveX');
  const out = cp.spawnSync('python3', ['-c', `import openpyxl,sys,json\nwb=openpyxl.load_workbook(sys.argv[1])\nprint(json.dumps([wb.sheetnames,wb['一覧']['A2'].value,wb['別表']['A3'].value,wb['一覧']['C2'].value,wb['別表']['B3'].value]))`, file], { encoding: 'utf8' });
  t.eq(JSON.parse(out.stdout), [['一覧', '別表'], 'A変更', 'B変更', '=B2*2', 20], '両シートの編集が保存され、数式と未編集セルは保持'); await t2.ctx.close();
}, { need: 'py' });
T('formula.readonly', async t => {
  const t2 = await open(t.browser, { file: multiFile() }); t.eq(await t2.ev(() => [S.sh.fcells.size, S.sh.grid[1][2]]), [5, ''], '数式セルを検出(値は未計算)'); await t2.dbl('cell', 0, 2); t.ok(await t2.ev(() => $('#ed').hidden), '数式セルは編集不可');
  await t2.click('cell', 0, 2); await t2.p.keyboard.press('Enter'); t.ok(await t2.ev(() => $('#ed').hidden), 'Enterでも編集不可'); t.eq(await t2.chg(), 0); await t2.ctx.close();
}, { need: 'py' });

/* ───────── 取り消し・やり直し ───────── */
T('undo.stack-keys', async t => {
  const g0 = await t.grid(); await t.edit(0, 5, 'a'); await t.edit(1, 5, 'b'); await t.edit(2, 5, 'c'); const dis = () => t.ev(() => ['undo', 'redo'].map(a => document.querySelector(`#tbar1 [data-act=${a}]`).disabled)); t.eq(await dis(), [false, true], '初期');
  await t.p.keyboard.press('Control+z'); await t.p.keyboard.press('Control+z'); t.eq(await t.chg(), 1, 'Ctrl+Z x2'); t.eq(await dis(), [false, false]);
  await t.p.keyboard.press('Control+Shift+z'); t.eq(await t.chg(), 2, 'Ctrl+Shift+Z'); await t.p.keyboard.press('Control+y'); t.eq(await t.chg(), 3, 'Ctrl+Y');
  await t.p.keyboard.press('Control+z'); await t.edit(5, 5, 'new'); t.eq(await t.ev(() => S.redo.length), 0, '新規操作でredoが消える'); for (let i = 0; i < 3; i++) await t.p.keyboard.press('Control+z'); t.eq(await t.grid(), g0, '全て取り消すと初期状態');
});
T('undo.title-label', async t => {
  await t.edit(0, 5, 'a'); t.ok((await t.p.getAttribute('#tbar1 [data-act=undo]', 'title')).includes('セル編集'), '直前の操作名をツールチップに表示');
});
T('undo.input-focus-ignored', async t => {
  await t.edit(0, 5, 'a'); await t.p.click('#addCard'); await t.p.focus('#cards input[data-k=text]'); await t.p.keyboard.press('Control+z'); t.eq(await t.chg(), 1, '入力欄でのCtrl+Zはアプリの取り消しにしない');
});
T('undo.dirty-flag', async t => {
  t.eq(await t.ev(() => dirty()), false); await t.edit(0, 5, 'x'); t.eq(await t.ev(() => dirty() && !S.saved), true); await t.p.keyboard.press('Control+z'); t.eq(await t.ev(() => dirty()), false, '取り消すと未変更');
});

/* ───────── 保存(xlsx) ───────── */
T('save.nochange', async t => { await t.sec('o'); await t.p.click('#saveX'); await t.settle(200); t.ok((await t.p.textContent('#toast')).includes('変更がありません'), 'トースト'); });
T('save.roundtrip', async t => {
  const g0 = await t.grid(); await t.edit(0, 5, '保存テスト'); await t.edit(1, 10, '99.5'); await t.edit(2, 2, ''); await t.sec('o'); const { file, name } = await t.dl('#saveX'); t.eq(name, 'data_整理済.xlsx'); t.eq(await t.ev(() => S.saved), true, '保存済みフラグ');
  const t2 = await open(t.browser, { file }); const g1 = await t2.grid(); const exp = g0.map(r => r.slice()); exp[1][5] = '保存テスト'; exp[2][10] = '99.5'; exp[3][2] = ''; t.eqGrid(g1, exp, '再読込した値');
  t.ok(await t2.ev(() => S.sh.ncells.has(KEY(2, 10))), '数値セルは数値のまま保存'); await t2.ctx.close();
});
T('save.openpyxl-integrity', async t => {
  await t.edit(0, 5, '検証'); await t.edit(1, 10, '12.5'); await t.sec('o'); const { file } = await t.dl('#saveX');
  const py = `import openpyxl,sys,json\na=openpyxl.load_workbook(sys.argv[1]).active;b=openpyxl.load_workbook(sys.argv[2]).active\nd=[]\nfor r in range(1,a.max_row+1):\n  for c in range(1,a.max_column+1):\n    x,y=a.cell(r,c).value,b.cell(r,c).value\n    if x!=y:d.append([a.cell(r,c).coordinate,x,y])\nprint(json.dumps(d,ensure_ascii=False))`;
  const out = cp.spawnSync('python3', ['-c', py, XLSX, file], { encoding: 'utf8' }); t.ok(out.status === 0, 'openpyxlで開けない: ' + out.stderr.slice(0, 100)); const d = JSON.parse(out.stdout); t.eq(d.map(x => x[0]).sort(), ['F2', 'K3'], '差分セル'); t.eq(d.find(x => x[0] === 'K3')[2], 12.5, '数値型');
}, { need: 'py' });
T('save.preserves-other-parts', async t => {
  await t.edit(0, 5, 'x'); await t.sec('o'); const { file } = await t.dl('#saveX'); const py = `import zipfile,sys\na=zipfile.ZipFile(sys.argv[1]);b=zipfile.ZipFile(sys.argv[2])\nprint(b.testzip() is None, sorted(a.namelist())==sorted(b.namelist()), sum(1 for n in a.namelist() if n not in('xl/worksheets/sheet1.xml','xl/workbook.xml') and a.read(n)!=b.read(n)))`;
  const out = cp.spawnSync('python3', ['-c', py, XLSX, file], { encoding: 'utf8' }); t.eq(out.stdout.trim(), 'True True 0', 'zip整合/構成/他パート不変');
}, { need: 'py' });

/* ───────── UI ───────── */
T('ui.sections-tabs', async t => {
  for (const [s, id] of [['q', 'sq'], ['r', 'sr'], ['o', 'so']]) { await t.p.click(`#rail [data-sec=${s}]`); if (await t.ev(() => $('#sb').classList.contains('hid'))) await t.p.click(`#rail [data-sec=${s}]`); t.ok(await t.ev(id => $('#' + id).classList.contains('on'), id), 'セクション ' + s) }
  await t.p.click('button.t[data-t=chg]'); t.ok(await t.ev(() => $('#p-chg').classList.contains('on') && !$('#p-table').classList.contains('on')), '変更一覧タブ'); await t.p.click('button.t[data-t=table]'); t.ok(await t.ev(() => $('#p-table').classList.contains('on')), 'テーブルタブ');
});
T('ui.sidebar-collapse', async t => {
  await t.p.click('#rail [data-sec=q]'); t.ok(await t.ev(() => $('#sb').classList.contains('hid')), '同じボタンで折りたたみ'); await t.p.click('#rail [data-sec=q]'); t.ok(await t.ev(() => !$('#sb').classList.contains('hid')), '再度で展開');
});
T('ui.splitter', async t => {
  const w0 = await t.ev(() => $('#sb').getBoundingClientRect().width); const b = await t.p.locator('#rz').boundingBox(); await t.p.mouse.move(b.x + 1, b.y + 200); await t.p.mouse.down(); await t.p.mouse.move(b.x + 101, b.y + 200, { steps: 4 }); await t.p.mouse.up(); const w1 = await t.ev(() => $('#sb').getBoundingClientRect().width); t.ok(w1 > w0 + 50, `幅変更 ${w0}→${w1}`);
  await t.p.mouse.dblclick(b.x + 101, b.y + 200); t.ok(Math.abs((await t.ev(() => $('#sb').getBoundingClientRect().width)) - w0) < 2, 'ダブルクリックで初期幅');
});
T('ui.size', async t => {
  const f = () => t.ev(() => getComputedStyle(document.documentElement).getPropertyValue('--uf')); const f1 = await f(); await t.p.click('#wb button[data-u="2"]'); const f2 = await f(); await t.p.click('#wb button[data-u="0"]'); const f0 = await f(); t.ok(+f0 < +f1 && +f1 < +f2, `UIサイズ ${f0}<${f1}<${f2}`);
  t.ok(await t.ev(() => document.querySelector('#tz button[data-z="0"]').disabled), 'UI小ではテーブル小を選べない');
});
T('ui.responsive', async t => {
  const a = await open(t.browser, { w: 1000, h: 700 }), b = await open(t.browser, { w: 2300, h: 900 }); t.eq(await a.ev(() => G.lv), 0, '狭い画面は小'); t.eq(await b.ev(() => G.lv), 2, '広い画面は大'); await a.ctx.close(); await b.ctx.close();
});
T('ui.hint-tooltips', async t => {
  const n = await t.ev(() => [...document.querySelectorAll('#tbar1 button')].filter(b => !b.textContent.trim() && !b.title && !b.getAttribute('aria-label')).length); t.eq(n, 0, 'アイコンのみのボタンに説明がある');
});
T('ui.rail-hover-labels', async t => {
  const btns = await t.ev(() => [...document.querySelectorAll('#rail button')].map(b => ({ txt: b.querySelector('.rl').textContent, al: b.getAttribute('aria-label'), svg: !!b.querySelector('svg'), title: b.title })));
  t.eq(btns.map(x => x.txt), ['ファイル', 'フィルター', '点検', '検索置換', '条件式', '出力'], 'ラベル文言'); t.ok(btns.every(x => x.svg && x.al && !x.title), 'アイコン+aria-label(二重ツールチップなし)');
  const vis = i => t.ev(i => { const l = document.querySelectorAll('#rail .rl')[i], r = l.getBoundingClientRect(), s = getComputedStyle(l); return { v: s.visibility === 'visible' && +s.opacity > .5, inside: r.left >= 0 && r.right <= innerWidth && r.top >= 0 && r.bottom <= innerHeight, right: r.left >= document.querySelector('#rail').getBoundingClientRect().right } }, i);
  await t.settle(200); for (let i = 0; i < 4; i++) t.ok(!(await vis(i)).v, `通常時はラベル非表示(${i})`);
  t.ok(await t.ev(() => getComputedStyle(document.querySelector('#rail')).overflow === 'visible'), 'レールがラベルを切らない');
  for (let i = 0; i < 4; i++) { const bb = await t.p.locator('#rail button').nth(i).boundingBox(); await t.p.mouse.move(bb.x + bb.width / 2, bb.y + bb.height / 2); await t.settle(250); const v = await vis(i); t.ok(v.v && v.inside && v.right, `ホバーでラベル表示(${i}) ${j(v)}`); for (let k = 0; k < 4; k++) if (k !== i) t.ok(!(await vis(k)).v, '他のラベルは出ない') }
  await t.p.mouse.move(700, 400); await t.p.locator('#rail button').nth(1).focus(); await t.p.keyboard.press('Tab'); await t.p.keyboard.press('Shift+Tab'); await t.settle(250); t.ok((await vis(1)).v, 'キーボードフォーカスでもラベル表示');
  const w = await t.ev(() => document.querySelector('#rail').getBoundingClientRect().width); t.ok(w <= 46, `レールが細い(${w}px)`);
  t.ok(await t.ev(() => ![...document.querySelectorAll('#rail .ri svg path')].some(p => p.getAttribute('d') === P.repl)), '検索置換のアイコンは切り替えマーク(⇄)と別');
});
T('ui.rail-over-dropzone', async t => {
  const t2 = await open(t.browser, { file: false }); const r = await t2.ev(() => { const rail = document.querySelector('#rail').getBoundingClientRect(), dz = document.querySelector('#drop').getBoundingClientRect(); return { gap: Math.round(dz.left - rail.right), zr: +getComputedStyle(document.querySelector('#rail')).zIndex, zd: +getComputedStyle(document.querySelector('#drop')).zIndex } });
  t2.ok(r.zr > r.zd, `冒頭のファイル入力画面よりレールを前面に(${r.zr}>${r.zd})`); t2.eq(r.gap, 0, '入力画面とレールの隙間');
  await t2.p.hover('#rOpen'); await t2.settle(250); const top = await t2.ev(() => { const l = document.querySelector('#rOpen .rl'); l.style.pointerEvents = 'auto'; const b = l.getBoundingClientRect(), e = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2); return e === l && getComputedStyle(l).visibility === 'visible' }); t2.ok(top, '冒頭画面でもホバーラベルが入力画面の前面に表示される'); await t2.ctx.close();
});
T('ui.sheet-select', async t => {
  t.eq(await t.ev(() => $('#sheetSel').style.display), 'none', '1シートでは選択欄を隠す');
});
T('ui.no-overflow', async t => {
  const r = await t.ev(() => ({ x: document.documentElement.scrollWidth > innerWidth + 1, y: document.documentElement.scrollHeight > innerHeight + 1 })); t.eq(r, { x: false, y: false }, 'ページ全体がはみ出さない');
});

/* ───────── 単体(関数) ───────── */
T('unit.col-names', async t => { t.eq(await t.ev(() => [colName(0), colName(25), colName(26), colName(701), colIdx('A'), colIdx('AA'), colIdx('ZZ')]), ['A', 'Z', 'AA', 'ZZ', 0, 26, 701]) });
T('unit.num-fmt', async t => { t.eq(await t.ev(() => [numOf('1,234'), numOf(' '), numOf('abc'), numOf('-5.5'), fmtN(0.1 + 0.2), fmtN(24.1)]), [1234, null, null, -5.5, '0.3', '24.1']) });
T('unit.makeKey', async t => {
  t.eq(await t.ev(() => { const m = makeKey({ width: 1, case: 1, kana: 1, sym: 1, glyph: 1, order: 0 }); const k = s => m.key(s); return [k('髙橋') === k('高橋'), k('ｷｬﾝﾊﾞｽ') === k('キャンバス'), k('ひらがな') === k('ヒラガナ'), k('ABC') === k('abc'), k('紙・墨') === k('紙墨'), k('甲 乙') === k('甲乙'), k('ア') === k('イ')] }), [true, true, true, true, true, true, false], '同一視(語順なし)');
  t.eq(await t.ev(() => { const m = makeKey({ width: 1, case: 1, kana: 1, sym: 1, glyph: 1, order: 1 }); return [m.key('A・B') === m.key('B・A'), m.run('紙・墨').plain === m.run('紙墨').plain] }), [true, true], '語順無視ONでも記号の有無は同一視');
  t.eq(await t.ev(() => { const m = makeKey({ width: 0, case: 0, kana: 0, sym: 0, glyph: 0, order: 0 }); return [m.key('ABC') === m.key('abc'), m.key('ｱ') === m.key('ア')] }), [false, false], 'オプションを切ると区別する');
});
T('unit.lev', async t => { t.eq(await t.ev(() => [lev('abcd', 'abcd', 2), lev('abcd', 'abce', 2), lev('abcd', 'abxy', 2), lev('abcd', 'wxyz', 2) > 2, digitOnlyDiff('a1b', 'a2b')]), [0, 1, 2, true, true]) });
T('unit.rpNew', async t => { t.eq(await t.ev(() => { S.rp.mode = 'part'; S.rp.q = '紙'; S.rp.rep = '和紙'; const a = rpNew('紙・墨紙'); S.rp.mode = 'fuzzy'; S.rp.rep = 'X'; return [a, rpNew('なんでも')] }), ['和紙・墨和紙', 'X']) });
T('unit.xlsx-writer', async t => {
  t.eq(await t.ev(() => { const z = writeZip([{ name: 'a.txt', method: 0, raw: new TextEncoder().encode('hello'), crc: crc32(new TextEncoder().encode('hello')), csize: 5, usize: 5, time: 0, date: 0x21 }]); return z.size > 20 }), true);
  t.eq(await t.ev(() => crc32(new TextEncoder().encode('123456789'))), 0xCBF43926, 'CRC32 標準値');
});

/* ───────── 実行 ───────── */
(async () => {
  const only = opt('only'), verbose = opt('verbose'); const list = tests.filter(x => !only || x.id.includes(only));
  const browser = await chromium.launch(); const res = []; const t0 = Date.now(); let idx = 0;
  const worker = async () => { while (idx < list.length) { const tc = list[idx++], s = Date.now();
    if (tc.need === 'py' && !hasPy) { res.push({ id: tc.id, st: 'skip', msg: 'python3+openpyxl なし' }); continue }
    let t, st = 'pass', msg = '';
    try { t = await open(browser); t.browser = browser; await tc.fn(t); if (t.errs.length) throw new Fail('ページエラー: ' + t.errs[0].slice(0, 160)) }
    catch (e) { st = 'fail'; msg = (e instanceof Fail ? '' : e.name + ': ') + String(e.message).split('\n')[0].slice(0, 220) }
    finally { try { t && await t.ctx.close() } catch (e) {} }
    res.push({ id: tc.id, st, msg, ms: Date.now() - s }) } };
  await Promise.all(Array.from({ length: +(opt('jobs') || 4) }, worker)); await browser.close();
  res.sort((a, b) => a.id.localeCompare(b.id)); const fail = res.filter(r => r.st === 'fail'), skip = res.filter(r => r.st === 'skip');
  fs.writeFileSync(path.join(__dirname, '.result.json'), JSON.stringify({ at: new Date().toISOString(), res }, null, 1));
  console.log(`TEST ${fail.length ? 'NG' : 'OK'}  pass ${res.length - fail.length - skip.length} / fail ${fail.length} / skip ${skip.length}  (${((Date.now() - t0) / 1000).toFixed(0)}s)`);
  for (const r of fail) console.log(`✗ ${r.id}: ${r.msg}`); if (skip.length) console.log('skip: ' + skip.map(r => r.id).join(', '));
  if (verbose) for (const r of res.filter(r => r.st === 'pass')) console.log(`✓ ${r.id}`);
  process.exit(fail.length ? 1 : 0);
})();
