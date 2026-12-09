// セッション開始時に fetch し、main との差と未マージのリモートブランチを表示する(表示のみで何も変更しない)。
const { execFileSync } = require('child_process');
const git = (...a) => execFileSync('git', a, { encoding: 'utf8', timeout: 20000, stdio: ['ignore', 'pipe', 'ignore'] }).trim();

try {
  try { git('fetch', '--prune', '--quiet'); } catch { console.log('git fetch に失敗しました。以下は前回取得時点の情報です。'); }
  const branch = git('branch', '--show-current') || '(detached)';
  const [behind, ahead] = git('rev-list', '--left-right', '--count', 'origin/main...HEAD').split(/\s+/).map(Number);
  console.log(`現在のブランチ: ${branch} / origin/main より ${ahead} コミット先行、${behind} コミット遅れ`);
  if (behind) console.log('作業前に origin/main を取り込んでください。');
  const open = git('branch', '-r', '--no-merged', 'origin/main', '--format=%(refname:short)');
  if (open) console.log('main に未マージのリモートブランチ(ユーザーに報告すること):\n' + open);
} catch (e) {
  console.log('ブランチ状態を確認できませんでした: ' + e.message.split('\n')[0]);
}
