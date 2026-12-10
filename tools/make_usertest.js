/* ユーザーテスト用HTML生成: 実アプリ(excel-seiri-tool.html)にダミーデータを埋め込み、起動時に自動で読み込む。
   使い方: node tools/make_usertest.js  → usertest/index.html (生成物。手で編集しない)
   artifact の表示枠では alert/confirm とダウンロードが使えないため、生成物の末尾でこの3つだけ差し替える(アプリ本体は変更しない)。 */
const fs = require('fs'), path = require('path');
const ROOT = path.resolve(__dirname, '..');
let html = fs.readFileSync(path.join(ROOT, 'excel-seiri-tool.html'), 'utf8');
const xl = fs.readdirSync(path.join(ROOT, 'testdata')).find(f => f.endsWith('.xlsx'));
const b64 = fs.readFileSync(path.join(ROOT, 'testdata', xl)).toString('base64');
const patch = `<script>
/* ===== ユーザーテスト用の差し替え(make_usertest.js が追加) ===== */
window.confirm=m=>{toast(String(m).split('\\n')[0]+'(テスト版は自動で実行します)');return true};
window.alert=m=>toast(String(m));
download=async function(blob,name){try{const d=await claude.use('downloads');if(!d){toast('この表示ではファイルを保存できません');return}
  await d.save({filename:name,data:blob});toast('保存しました: '+name)}catch(e){toast('保存できませんでした: '+(e&&e.message||e))}};
(function(){const b=atob('${b64}'),u=new Uint8Array(b.length);for(let i=0;i<b.length;i++)u[i]=b.charCodeAt(i);
  const f=new File([u],${JSON.stringify(xl)},{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const bn=document.createElement('div');bn.style.cssText='position:fixed;right:8px;bottom:8px;z-index:99;background:#12203d;color:#fff;font-size:12px;padding:4px 10px;border-radius:12px;opacity:.85;pointer-events:none';
  bn.textContent='ユーザーテスト版(架空のダミーデータ)';document.body.appendChild(bn);
  openFile(f)})();
</script>`;
html = html.replace(/<title>[^<]*<\/title>/, '<title>データベース更新ツール(ユーザーテスト版)</title>\n<meta name="claude:search" content="Excelの表記ゆれを検索して一括置換するツールの試用版。架空のダミーデータが最初から読み込まれており、フィルター、あいまい検索による一括置換、条件式、変更一覧、出力を試せます。">');
html = html.replace(/<\/body>/, patch + '\n</body>');
fs.mkdirSync(path.join(ROOT, 'usertest'), { recursive: true });
fs.writeFileSync(path.join(ROOT, 'usertest', 'index.html'), html);
console.log('usertest/index.html を更新しました', (html.length / 1024 | 0) + 'KB');
