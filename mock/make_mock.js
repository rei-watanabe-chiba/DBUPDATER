/* デザインモック生成: 実アプリ(excel-seiri-tool.html)を testdata で操作し、各画面・各操作のスクリーンショットと
   一覧ページ mock/index.html を作る。
   使い方: node mock/make_mock.js   (playwright が必要)
   画面や操作を改修したら、下の STEPS を更新(追加・修正)して再実行し、mock/ を一緒にコミットする。
   ルールは CLAUDE.md を参照。 */
const { chromium } = require('playwright');
const fs = require('fs'), os = require('os'), path = require('path');
const ROOT = path.resolve(__dirname, '..');
const OUT = path.join(__dirname, 'shots');

/* 画面(SCREENS)と操作(STEPS)。tag は改修ログ(CHANGELOG.md)の見出しIDに対応 */
const SCREENS = [
  { id: 'open',   title: '冒頭(ファイルを開く)' },
  { id: 'file',   title: '画面: ファイル設定' },
  { id: 'filter', title: '画面1: フィルター' },
  { id: 'inspect', title: '画面: 点検' },
  { id: 'replace', title: '画面2: 検索置換' },
  { id: 'expr', title: '画面3: 条件式' },
  { id: 'output', title: '画面4: 出力' },
];
const sel = (p, s) => p.evaluate(s);
const STEPS = [
  { screen: 'open', id: 'open-1', title: 'ファイル未選択の状態', note: 'ドラッグ&ドロップまたはクリックでExcelを選ぶ。左メニューは無効。',
    run: async () => {} },
  { screen: 'open', id: 'open-2', title: '冒頭画面でも左メニューのラベルが前面に出る', note: '「ファイル」にマウスを乗せると、ファイル入力画面の上にラベルが表示される。',
    tag: '左メニューをアイコンレール+ホバーラベルに変更',
    run: async p => { await p.hover('#rOpen'); await p.waitForTimeout(300); } },
  { screen: 'filter', id: 'filter-1', title: 'ファイル読込後: テーブル', note: '上部バー: 取り消し/やり直し(アイコン)→フィルター→表示列→先頭表示。フィルター画面の行番号列にチェックボックスはなく、行番号のクリックで行を選ぶ(情報パネル・コピー用)。',
    tag: '一括変更の対象選択を行チェック方式に整理',
    run: async p => { await p.setInputFiles('#file', globalThis.XLSX); await p.waitForFunction(() => S.sh); await p.click('#rail [data-sec=q]'); } },
  { screen: 'filter', id: 'filter-1h', title: '左メニュー: ホバーでラベル表示', note: '左メニューはアイコンのみ。マウスを乗せる(またはキーボードで選ぶ)と、右にラベルが出る。',
    tag: '左メニューをアイコンレール+ホバーラベルに変更',
    run: async p => { await p.hover('#rail [data-sec=r]'); await p.waitForTimeout(300); } },
  { screen: 'filter', id: 'filter-2', title: '条件を追加して絞り込み', note: '「＋ 条件を追加」→列「分類」・検索文字列「洋」。ボタンは「有効」表示。選択中のカードは橙の枠で「対象: 列名」を表示し、テーブルの該当列の見出しも橙で強調する。検索方法は部分一致/完全一致/空欄。',
    tag: 'フィルター: 選択中の条件カードの対象列を表示、「あいまい」を「部分一致」に改称',
    run: async p => { await p.click('#addCard'); await p.selectOption('#cards select[data-k=col]', '2'); await p.fill('#cards input[data-k=text]', '洋'); await p.waitForTimeout(500); } },
  { screen: 'filter', id: 'filter-2b', title: '完全一致: 入力に応じた候補', note: '検索方法を「完全一致」にすると、対象列の値が件数つきで候補に出る。入力で絞り込み、クリックで入力欄にセット。末尾の空白は ␣ で表示。',
    tag: 'フィルター: 完全一致で入力候補を表示(クリックでセット)',
    run: async p => { await p.selectOption('#cards select[data-k=col]', '8'); await p.fill('#cards input[data-k=text]', 'キャンバス'); await p.check('#cards input[value=exact]'); await p.waitForTimeout(500); } },
  { screen: 'filter', id: 'filter-3', title: 'フィルターを解除して全体を見る / 先頭表示', note: '「フィルター」を解除すると全体を表示し、フィルター結果の行が灰色になる。「先頭表示」で灰色の行を先頭にまとめる。',
    tag: '一括変更の対象選択を行チェック方式に整理',
    run: async p => { await p.check('#cards input[value=fuzzy]'); await p.selectOption('#cards select[data-k=col]', '2'); await p.fill('#cards input[data-k=text]', '洋'); await p.waitForTimeout(400); await p.click('#tbar1 [data-act=filter]'); await p.waitForTimeout(200); await p.click('#tbar1 [data-act=pin]'); await p.waitForTimeout(200); } },
  { screen: 'replace', id: 'replace-1', title: '検索置換: 対象列と置換内容を入力', note: '切替ボタンはなく、対象は常にフィルター結果。対象列「材質・技法」、検索「紙・」、置換「和紙・」(完全一致・部分一致は一致した部分だけを文字列置換)。置換文字列は検索オプションの下・候補一覧の上。',
    tag: '一括変更UIの整理(文字列モード・対象切替の廃止/条件式の分離)',
    run: async p => { await p.click('#tbar1 [data-act=pin]'); await p.click('#tbar1 [data-act=filter]'); await p.click('#rail [data-sec=r]'); await p.selectOption('#rCol', '8'); await p.fill('#rQ', '紙・'); await p.fill('#rRep', '和紙・'); await p.waitForTimeout(600); } },
  { screen: 'replace', id: 'replace-2', title: '候補をクリックして有効にする', note: '候補一覧をクリックして値を有効にする(青)。置換されるセルは緑、対象の行は薄緑、該当列は青線で囲む。「全て有効」で一括。有効な値の行は青く表示され、表示中のその行が自動でチェック(緑)されて置換前→後のプレビューが出る。候補にない行も行頭のチェックで個別に追加できる(項目モードで対象列を選んだとき)。',
    tag: '一括変更の対象選択を行チェック方式に整理',
    run: async p => { await p.click('#subAll'); await p.waitForTimeout(400); } },
  { screen: 'replace', id: 'replace-3', title: '置換を実行', note: '「置換を実行」で反映。バナーに件数が出る。この画面では変更済みの色は付けない(変更一覧で確認)。',
    run: async p => { await p.click('#subGo'); await p.waitForTimeout(500); } },
  { screen: 'replace', id: 'replace-4', title: '変更一覧: チェックして選択', note: '左端チェック(Shiftで範囲)、見出しのチェックで全選択。上部に「選択した変更を削除 (N)」。件数上限なし。',
    tag: '変更一覧のチェック削除',
    run: async p => { await p.click('button.t[data-t=chg]'); await p.waitForTimeout(300);
      await p.locator('#chB td.rn').nth(0).click(); await p.locator('#chB td.rn').nth(4).click({ modifiers: ['Shift'] }); } },
  { screen: 'replace', id: 'replace-5', title: '変更一覧: 選択した変更を削除', note: '削除すると元の値に戻り一覧から消える。「取り消し」で復活、「やり直し」で再削除。',
    tag: '変更一覧のチェック削除',
    run: async p => { await p.click('#tbar2 [data-act=chgdel]'); await p.waitForTimeout(400); } },
  { screen: 'replace', id: 'replace-6', title: 'あいまい検索(項目置換)', note: 'あいまい検索は表記ゆれの候補をセル全体(項目)ごと置換する。検索オプションが現れ、置換文字列は候補から自動入力。',
    tag: '一括変更UIの整理(文字列モード・対象切替の廃止/条件式の分離)',
    run: async p => { await p.click('button.t[data-t=table]'); await p.click('#rail [data-sec=q]'); await p.click('#rail [data-sec=r]'); await p.click('#meth [data-m=fuzzy]'); await p.fill('#rQ', 'キャンバス・油彩'); await p.waitForTimeout(700); await p.click('#subAll'); await p.waitForTimeout(400); } },
  { screen: 'expr', id: 'expr-1', title: '条件式で列の値を変更', note: '左メニュー「条件式」(f(x))。式エディタ(ダブルクリックで列・文字・数値を追加)、四則演算ボタン、置換前→後のプレビュー。例: 寸法縦 × 0.1。対象はフィルター結果。',
    tag: '一括変更UIの整理(文字列モード・対象切替の廃止/条件式の分離)',
    run: async p => { await p.click('#rail [data-sec=x]'); await p.waitForTimeout(300); await p.selectOption('#rCol', '9');
      await p.evaluate(() => { S.rp.xt = [{ t: 'col', c: 9 }, { t: 'op', v: '*' }, { t: 'num', v: '0.1' }]; xChanged(); }); await p.waitForTimeout(600); } },
  { screen: 'output', id: 'output-1', title: '出力', note: 'テーブル出力(.xlsx)と変更一覧出力(CSV)。',
    run: async p => { await p.click('#rail [data-sec=o]'); await p.waitForTimeout(300); } },
  { screen: 'inspect', id: 'inspect-1', title: '点検: 項目 → 列 → 候補一覧', note: '左メニュー「点検」。点検項目(空白のみ/入力不備/数式エラー)は縦に並び、項目名の横に該当数バッジとトグル。オプションは項目ごとに折りたたみ(現在の設定を要約表示)。対象の列はオンの項目の該当数をバッジ表示。候補一覧は値の内容と不備の中身(空白・改行など)をバッジで表示。対象の列はテーブルでも列全体が色付けされる。',
    tag: '点検パネルを実装案Cに更新(対象=橙・不備=赤、黄色の実行ボタン)',
    run: async p => { await p.reload(); await p.setInputFiles('#file', globalThis.XLSX); await p.waitForFunction(() => S.sh); await p.click('#rail [data-sec=i]'); await p.waitForTimeout(500); } },
  { screen: 'inspect', id: 'inspect-2', title: '点検: 列を選んで候補をクリックで選択', note: '列「材質・技法」を選ぶと候補は不備のある値だけになる(空白は ␣ で表示)。候補をクリックすると選択が追加され、その値を含む行が青で表示される(絞り込みはしない)。絞り込みボタンの行の右端に「全て選択/全て解除」。',
    tag: '点検の候補一覧を複数選択に変更(絞り込み廃止・先頭表示は選択行・選択行は青表示)',
    run: async p => { await p.click('#iSb'); await p.waitForTimeout(300); await p.click('#iDd .iopt[data-c="8"]'); await p.waitForTimeout(300); await p.click('#si .icr'); await p.waitForTimeout(500); } },
  { screen: 'inspect', id: 'inspect-2b', title: '点検: 選択した候補の行を先頭表示', note: 'ツールバーの「先頭表示」は、候補一覧で選択した値の行を先頭へ移動する(未選択のときは押せない)。フィルターや検索置換の対象行には影響しない。',
    tag: '点検の候補一覧を複数選択に変更(絞り込み廃止・先頭表示は選択行・選択行は青表示)',
    run: async p => { await p.click('#si .icr >> nth=1'); await p.click('#tbar1 [data-act=pin]'); await p.waitForTimeout(500); } },
  { screen: 'inspect', id: 'inspect-3', title: '点検: 不備を修正', note: '検索置換と同じ作りの黄色い「修正を実行」ボタンで整える(取り消し可能)。数式エラーは確認のみ。',
    tag: '点検パネルを実装案Cに更新(対象=橙・不備=赤、黄色の実行ボタン)',
    run: async p => { await p.click('#tbar1 [data-act=pin]'); await p.click('#iNone'); await p.click('#iFix'); await p.waitForTimeout(500); } },
  { screen: 'file', id: 'file-1', title: 'ファイルパネル: 列の設定', note: 'ファイルを読み込むと、このパネルが開く(左メニュー「ファイル」でも開く)。先頭に「ファイルを開く」、下に見出し行・ID列・列の設定。列の設定は先頭に「すべて表示/最小表示」、その下は1行に「チェック(表示)・列名・鍵(保護)・ピン(固定)」で、テーブル上部の列メニューと同じ。',
    tag: 'ファイルパネルを追加(見出し行・ID列・固定列・保護列)',
    run: async p => { await p.reload(); await p.setInputFiles('#file', globalThis.XLSX); await p.waitForFunction(() => S.sh); await p.click('#sf [data-pin="5"]'); await p.click('#sf [data-lock="2"]'); await p.waitForTimeout(300); } },
  { screen: 'file', id: 'file-2', title: 'ID列と保護列: 左端に固定して横スクロール', note: 'ID列を選ぶと常に固定・保護になり、一覧の鍵とピンは変更できない。固定列は左端に寄せ、横スクロールしても残る。保護列の見出しには鍵の印。',
    tag: 'ファイルパネルを追加(見出し行・ID列・固定列・保護列)',
    run: async p => { await p.click('#sf [data-a=reset]'); await p.click('#sf .fsh[data-k=i]'); await p.selectOption('#sf select[data-a=id]', '1'); await p.evaluate(() => { sc.scrollLeft = 700; draw(); }); await p.waitForTimeout(400); } },
  { screen: 'file', id: 'file-3', title: '見出し行の変更(例外のとき)', note: '見出し行は通常1行目で、変更はオフ。1行目が見出しらしくないときは「要確認」と候補の行を示す。「見出し行を変更する」をオンにして、行をクリックする(図は表題と空行を足した例)。',
    tag: 'ファイルパネルを追加(見出し行・ID列・固定列・保護列)',
    run: async p => { await p.click('#sf [data-a=reset]'); await p.evaluate(() => { const blank = () => Array(S.sh.ncols).fill(''), t = blank(); t[0] = '収蔵品一覧(架空)'; S.sh.grid.unshift(t, blank()); selectSheet(0); FP.open = { h: true, i: false, c: false }; sc.scrollLeft = 0; renderFile(); draw(); }); await p.check('#sf [data-a=hrOn]'); await p.waitForTimeout(300); } },
  { screen: 'file', id: 'file-4', title: 'テーブル上部の列メニュー: 保護と固定ピン', note: '1行に「チェック・列名・保護・固定ピン」。鍵で保護、ピンで固定を切り替える。オフは灰色。ID列は変更できない。',
    tag: '列メニュー: 保護アイコンと固定ピンを追加',
    run: async p => { await p.reload(); await p.setInputFiles('#file', globalThis.XLSX); await p.waitForFunction(() => S.sh); await p.click('#sf [data-a=reset]'); await p.click('#sf .fsh[data-k=i]'); await p.selectOption('#sf select[data-a=id]', '1'); await p.click('#tbar1 [data-act=cols]'); await p.click('#cvList [data-pin="5"]'); await p.waitForTimeout(300); } },
];

(async () => {
  fs.rmSync(OUT, { recursive: true, force: true }); fs.mkdirSync(OUT, { recursive: true });
  /* 日本語ファイル名だと setInputFiles が読めない環境があるため、ASCII名にコピーして使う */
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'mock-'));
  const src = fs.readdirSync(path.join(ROOT, 'testdata')).find(f => f.endsWith('.xlsx'));
  globalThis.XLSX = path.join(tmp, 'data.xlsx'); fs.copyFileSync(path.join(ROOT, 'testdata', src), globalThis.XLSX);
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1400, height: 800 }, deviceScaleFactor: 1.5 });
  const errs = []; p.on('pageerror', e => errs.push(e.message));
  await p.goto('file://' + path.join(ROOT, 'excel-seiri-tool.html'));
  for (const s of STEPS) { await s.run(p); await p.waitForTimeout(150); await p.screenshot({ path: path.join(OUT, s.id + '.png') }); console.log('shot', s.id); }
  await b.close();
  if (errs.length) { console.error('ページエラー:', errs); process.exit(1); }
  const esc = t => String(t).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const body = SCREENS.map(sc => `<section><h2>${esc(sc.title)}</h2>${STEPS.filter(s => s.screen === sc.id).map((s, i) =>
    `<figure><figcaption><b>${i + 1}. ${esc(s.title)}</b>${s.tag ? `<span class="tag">${esc(s.tag)}</span>` : ''}<br><span>${esc(s.note)}</span></figcaption><a href="shots/${s.id}.png"><img src="shots/${s.id}.png" alt="${esc(s.title)}"></a></figure>`).join('')}</section>`).join('');
  fs.writeFileSync(path.join(__dirname, 'index.html'), `<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><title>デザインモック</title><meta name="claude:search" content="Excelの表記ゆれを検索・一括置換するツールのデザインモック。冒頭、フィルター、検索置換、出力の各画面と代表的な操作のスクリーンショットを縦に並べた画面遷移の一覧です。"><style>
body{font-family:"Yu Gothic UI","Meiryo UI",sans-serif;margin:0;background:#f3f5f8;color:#1f2933}header{background:#12203d;color:#fff;padding:14px 24px}h1{margin:0;font-size:18px}
nav{padding:8px 24px;background:#fff;border-bottom:1px solid #dde3ea;position:sticky;top:0}nav a{margin-right:16px;color:#1f6feb;text-decoration:none;font-size:14px}
section{max-width:1200px;margin:0 auto;padding:8px 24px}h2{margin:28px 0 8px;font-size:16px;border-left:4px solid #1f6feb;padding-left:8px}
figure{margin:0 0 20px;background:#fff;border:1px solid #dde3ea;border-radius:8px;overflow:hidden}figcaption{padding:10px 14px;font-size:13px;line-height:1.6}figcaption span{color:#5b6675}
.tag{margin-left:8px;font-size:11px;background:#e4eefb;color:#1f6feb;border-radius:10px;padding:1px 8px}img{display:block;width:100%;border-top:1px solid #dde3ea}
</style></head><body><header><h1>データベース更新ツール デザインモック</h1><div style="font-size:12px;color:#aab4c3">node mock/make_mock.js で自動生成(手で編集しない)</div></header>
<nav>${SCREENS.map(s => `<a href="#${s.id}" onclick="document.querySelectorAll('h2')[${SCREENS.indexOf(s)}].scrollIntoView()">${esc(s.title)}</a>`).join('')}</nav>${body}</body></html>`);
  console.log('mock/index.html を更新しました');
})();
