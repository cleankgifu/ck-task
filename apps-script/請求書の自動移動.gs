/**
 * 請求書の自動移動（支払先リスト・毎月送金記録★（Google版）用）
 *
 * 「明細」シートで状態が「完了」になった行のメモに書いてある請求書ファイルを、
 *   支払 → 02_もらった請求書／支払待ち  から  支払済み（完了月のフォルダ）へ
 *   入金 → 01_発行した請求書／入金待ち  から  入金済み（完了月のフォルダ）へ
 * 自動で移動します。吉田さんのアカウントで動くので、どのファイルでも動かせます。
 *
 * ・ファイル名はメモの「YYYY-MM-DD_請求書_相手先_金額円.pdf」の部分から探します。
 * ・同じ日付・同じ相手先のファイル（「請求書内訳」「訂正版」など）も一緒に移します。
 * ・移す先は、支払済み（入金済み）の中にある「YYYY-MM」（完了日の月）フォルダ。
 *   見つからなければ支払済み（入金済み）フォルダの直下に入れます。
 * ・移したら、メモの「（ドライブ支払待ち）」を「（ドライブ支払済み）」に書き換えます。
 * ・ファイルの削除はしません。表の行の削除もしません。
 */

const CK_MOVE = {
  SHEET_NAME: '明細',
  PAY_WAIT:  ['1536Y0hu4XFdkTwoeZZiH20vt5BGvAlCN'],           // 支払待ち
  PAY_DONE:  '1FL6r7SVLeHJu26bLyQ4g6yfv3cGsnU1D',              // 支払済み
  RECV_WAIT: ['1l-KhS-EHw25hUqPOXMTeLvOvi-KCMkY-',             // 入金待ち
              '1hmmltmmUoyJzBdYY_ekUD8b4H8TsyXol',             // 入金待ち（2つ目）
              '1d-8v0k1GjuG3mEn9xN5fxEgp6kIJ0NKk'],            // 入金待ち／現金受け取り前
  RECV_DONE: '19BWxp9LQDn6l_D7y2OMCdLPVfQv9E1KQ',              // 入金済み
  FILE_RE: /\d{4}-\d{2}-\d{2}_[^\n／()（）]*?\.(?:pdf|jpe?g|png|heic)/gi,
};

/** スプレッドシートを開いたときにメニューを出す */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('経理')
    .addItem('完了した請求書を今すぐ移動', 'moveCompletedInvoices')
    .addItem('自動移動を開始（10分ごと）', 'setupInvoiceMoveTrigger')
    .addToUi();
}

/** 10分ごとの自動実行を登録（最初に1回だけ実行） */
function setupInvoiceMoveTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'moveCompletedInvoices')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('moveCompletedInvoices').timeBased().everyMinutes(10).create();
  moveCompletedInvoices();
}

/** 本体 */
function moveCompletedInvoices() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const sheet = SpreadsheetApp.getActive().getSheetByName(CK_MOVE.SHEET_NAME);
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 12).getValues(); // A〜L
    const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
    const moved = [];

    values.forEach((row, i) => {
      const kubun = String(row[1]).trim();   // B 区分
      const state = String(row[8]).trim();   // I 状態
      const memo  = String(row[11]);         // L メモ
      if (state !== '完了' || !memo) return;

      const isPay = kubun === '支払';
      const isRecv = kubun === '入金';
      if (!isPay && !isRecv) return;

      const names = memo.match(CK_MOVE.FILE_RE);
      if (!names) return;

      const month = monthOf_(row[9], tz);    // J 完了日 → YYYY-MM
      const srcIds = isPay ? CK_MOVE.PAY_WAIT : CK_MOVE.RECV_WAIT;
      const dest = destFolder_(isPay ? CK_MOVE.PAY_DONE : CK_MOVE.RECV_DONE, month);

      let rowMoved = false;
      unique_(names).forEach(name => {
        relatedFiles_(srcIds, name).forEach(file => {
          file.moveTo(dest);
          moved.push(file.getName() + ' → ' + dest.getName());
          rowMoved = true;
        });
      });

      if (rowMoved && isPay && memo.indexOf('ドライブ支払待ち') >= 0) {
        sheet.getRange(i + 2, 12).setValue(memo.split('ドライブ支払待ち').join('ドライブ支払済み'));
      }
    });

    if (moved.length) console.log('移動しました：\n' + moved.join('\n'));
  } finally {
    lock.releaseLock();
  }
}

/** メモに書かれたファイルと、同じ日付・同じ相手先の関連ファイルを探す */
function relatedFiles_(folderIds, name) {
  const parts = name.split('_');
  const date = parts[0];
  const payee = parts.length >= 3 ? parts[2] : '';
  const found = {};
  folderIds.forEach(id => {
    const it = DriveApp.getFolderById(id).getFiles();
    while (it.hasNext()) {
      const f = it.next();
      const n = f.getName();
      const same = n === name;
      const related = payee && n.indexOf(date + '_') === 0 && n.indexOf(payee) >= 0;
      if (same || related) found[f.getId()] = f;
    }
  });
  return Object.keys(found).map(k => found[k]);
}

/** 支払済み（入金済み）の中から「YYYY-MM」フォルダを探す（2階層まで）。無ければ直下 */
function destFolder_(rootId, month) {
  const root = DriveApp.getFolderById(rootId);
  const lv1 = root.getFolders();
  while (lv1.hasNext()) {
    const f1 = lv1.next();
    if (f1.getName() === month) return f1;
    const lv2 = f1.getFolders();
    while (lv2.hasNext()) {
      const f2 = lv2.next();
      if (f2.getName() === month) return f2;
    }
  }
  return root;
}

function monthOf_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM');
  const m = String(v).match(/(\d{4})[\/\-](\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2);
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM');
}

function unique_(arr) {
  return arr.filter((x, i) => arr.indexOf(x) === i);
}
