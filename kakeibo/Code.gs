/**
 * AI家計簿（Google スプレッドシート + Apps Script + Gemini 無料枠）
 *
 *  ・iPhone のショートカットからレシート写真を送る → Gemini が品目を読み取って 1 品 1 行で記録
 *  ・カード会社の「ご利用のお知らせ」メール（Gmail）を 15 分ごとに読んで自動記録
 *  ・Apple Pay で払った瞬間にショートカットの自動化から記録
 *  ・同じ買い物を「レシート」と「カード通知」で二重に数えないよう，自動でひも付ける
 *
 * 設定方法は README.md を見てください．
 * API キーと合言葉（トークン）はコードに書かず，「スクリプト プロパティ」に保存します．
 */

// ===================== 設定 =====================
const SETTINGS = {
  // 使う Gemini のモデル（上から順に試し，上限・エラーなら次へ）
  // "-latest" は Google が常に最新版を指す別名なので，モデルの世代交代でも動き続けます
  receiptModels: ['gemini-flash-latest', 'gemini-flash-lite-latest'],
  mailModels: ['gemini-flash-lite-latest', 'gemini-flash-latest'],

  // カード利用通知メールを探す Gmail の検索条件
  // お使いのカード会社の差出人を from: で足すと，無駄な読み取りが減って確実になります
  // 例: 'newer_than:3d (from:mail.rakuten-card.co.jp OR from:vpass.ne.jp)'
  cardMailQuery:
    'newer_than:3d -in:chats subject:(ご利用 OR 利用通知 OR 利用のお知らせ OR 利用確認 OR カード利用 OR 決済)',
  maxMailsPerRun: 15,

  categories: ['食費', '外食', '日用品', '交通', '衣服', '美容・医療', '趣味・娯楽', '住まい・光熱', '通信', '交際費', 'その他'],

  // レシートとカード通知をひも付けるときに許す日付のずれ（日）
  matchDays: 2,
};

const SHEET = { log: '明細', summary: '集計', done: '_処理済メール' };
const HEAD = ['日付', '時刻', '店名', '品名', '数量', '金額', 'カテゴリ', '支払方法', '記録元', '集計', 'メモ', 'ID', '登録日時'];
const COL = Object.fromEntries(HEAD.map((h, i) => [h, i])); // 0 始まり
const SRC = { receipt: 'レシート', mail: 'カード通知', applepay: 'Apple Pay', manual: '手入力' };
const TZ = 'Asia/Tokyo';

// ===================== 初回セットアップ（1 回だけ実行） =====================
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 明細シート
  let log = ss.getSheetByName(SHEET.log) || ss.insertSheet(SHEET.log, 0);
  if (log.getLastRow() === 0) {
    log.appendRow(HEAD);
    log.setFrozenRows(1);
    log.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#E8E9F8');
    log.getRange('A:A').setNumberFormat('yyyy/mm/dd');
    log.getRange('F:F').setNumberFormat('¥#,##0;-¥#,##0');
    log.getRange('G2:G').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(SETTINGS.categories, true).setAllowInvalid(true).build()
    );
    log.setColumnWidths(1, HEAD.length, 90);
    log.setColumnWidth(COL['品名'] + 1, 180);
    log.setColumnWidth(COL['メモ'] + 1, 220);
  }

  // 集計シート
  let sum = ss.getSheetByName(SHEET.summary) || ss.insertSheet(SHEET.summary, 1);
  sum.clear();
  sum.getRange('A1').setValue('集計する月');
  sum.getRange('B1').setFormula('=DATE(YEAR(TODAY()),MONTH(TODAY()),1)').setNumberFormat('yyyy年m月');
  sum.getRange('A2').setValue('（B1 を書き換えると別の月を表示）').setFontColor('#888888');
  sum.getRange('A4').setValue('この月の合計').setFontWeight('bold');
  sum.getRange('B4')
    .setFormula(`=SUMIFS('${SHEET.log}'!F:F,'${SHEET.log}'!J:J,TRUE,'${SHEET.log}'!A:A,">="&B1,'${SHEET.log}'!A:A,"<"&EDATE(B1,1))`)
    .setNumberFormat('¥#,##0').setFontWeight('bold');
  sum.getRange('A6').setFormula(
    `=IFERROR(QUERY('${SHEET.log}'!A:J,"select G, sum(F) where J = true and A >= date '"&TEXT(B1,"yyyy-mm-dd")&"' and A < date '"&TEXT(EDATE(B1,1),"yyyy-mm-dd")&"' group by G order by sum(F) desc label G 'カテゴリ', sum(F) '金額'",1),"この月の記録はまだありません")`
  );
  sum.getRange('D6').setFormula(
    `=IFERROR(QUERY('${SHEET.log}'!A:J,"select year(A), month(A)+1, sum(F) where J = true and A is not null group by year(A), month(A)+1 order by year(A) desc, month(A)+1 desc label year(A) '年', month(A)+1 '月', sum(F) '合計'",1),"")`
  );
  sum.getRange('B:B').setNumberFormat('¥#,##0');
  sum.getRange('F:F').setNumberFormat('¥#,##0');
  sum.getRange('B1').setNumberFormat('yyyy年m月');

  // 処理済みメールの記録（見なくてよいシート）
  let done = ss.getSheetByName(SHEET.done) || ss.insertSheet(SHEET.done);
  if (done.getLastRow() === 0) done.appendRow(['message_id', '処理日時']);
  done.hideSheet();

  // ショートカット用の合言葉（トークン）を作る
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TOKEN')) props.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, ''));

  // 15 分ごとのメール確認を登録（二重登録しない）
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'scanCardMails')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('scanCardMails').timeBased().everyMinutes(15).create();

  const hasKey = !!props.getProperty('GEMINI_API_KEY');
  Logger.log('✅ セットアップ完了');
  Logger.log('ショートカットに入れる合言葉（TOKEN）: ' + props.getProperty('TOKEN'));
  Logger.log(hasKey ? 'Gemini の API キー: 設定済み' : '⚠️ スクリプト プロパティに GEMINI_API_KEY を追加してください');
}

// ===================== iPhone から届く窓口 =====================
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (!body.token || body.token !== PropertiesService.getScriptProperties().getProperty('TOKEN')) {
      return reply({ ok: false, message: '合言葉（token）が違います' });
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      if (body.type === 'receipt') return reply(addReceipt(body.image, body.mime || 'image/jpeg'));
      if (body.type === 'applepay') return reply(addApplePay(body));
      if (body.type === 'manual') return reply(addManual(body));
      return reply({ ok: false, message: '不明な種類: ' + body.type });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error(err);
    return reply({ ok: false, message: 'エラー: ' + err.message });
  }
}

// ブラウザで Web アプリの URL を開いたとき：動作確認用
function doGet() {
  return ContentService.createTextOutput('AI家計簿は動いています');
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ===================== レシート =====================
function addReceipt(base64, mime) {
  if (!base64) return { ok: false, message: '画像が空です' };
  const prompt = [
    'これは日本のレシートの写真です。購入内容を読み取ってください。',
    '- items には商品を 1 つずつ入れる。price はその行の金額（数量分の合計）をレシートの表記どおり（税込/税抜は問わない）。',
    '- 値引き・クーポン・割引はマイナスの price で items に入れる（name に「値引」など）。',
    '- 小計・合計・消費税・お預り・お釣りの行は items に入れない。',
    '- total は実際に支払った合計金額（税込）。',
    `- category は次から 1 つ: ${SETTINGS.categories.join('、')}。スーパーの食品は「食費」、飲食店での飲食は「外食」。`,
    '- payment はレシートから分かる支払方法: 現金 / クレジット / 電子マネー / QR決済 / 不明。',
    '- date は YYYY-MM-DD、time は HH:MM（分からなければ空文字）。',
    '- レシートでない画像や読めない場合は is_receipt を false にする。',
  ].join('\n');

  const schema = {
    type: 'OBJECT',
    properties: {
      is_receipt: { type: 'BOOLEAN' },
      store: { type: 'STRING' },
      date: { type: 'STRING' },
      time: { type: 'STRING' },
      payment: { type: 'STRING' },
      total: { type: 'NUMBER' },
      items: {
        type: 'ARRAY',
        items: {
          type: 'OBJECT',
          properties: {
            name: { type: 'STRING' },
            quantity: { type: 'NUMBER' },
            price: { type: 'NUMBER' },
            category: { type: 'STRING' },
          },
          required: ['name', 'price', 'category'],
        },
      },
    },
    required: ['is_receipt', 'store', 'date', 'total', 'items'],
  };

  const r = askGemini(SETTINGS.receiptModels, prompt, schema, { mime, data: base64 });
  if (!r.is_receipt || !r.items || r.items.length === 0) {
    return { ok: false, message: 'レシートを読み取れませんでした。明るい場所で全体が写るように撮り直してください。' };
  }

  const date = parseDate(r.date) || today();
  const time = r.time || '';
  const payment = r.payment || '不明';
  const id = newId('R');
  const total = Math.round(Number(r.total) || 0);

  const rows = r.items.map((it) => [
    date, time, r.store || '', it.name, it.quantity || 1, Math.round(Number(it.price) || 0),
    fixCategory(it.category), payment, SRC.receipt, true, '', id, new Date(),
  ]);

  // 税抜表記・端数などで品目の合計が支払額と合わないときは「調整」行で合わせる
  const itemSum = rows.reduce((s, row) => s + row[COL['金額']], 0);
  if (total && total !== itemSum) {
    rows.push([date, time, r.store || '', '調整（消費税・端数など）', 1, total - itemSum,
      mostCommon(rows.map((row) => row[COL['カテゴリ']])), payment, SRC.receipt, true, '品目の合計と支払額の差', id, new Date()]);
  }
  const paid = total || itemSum;

  // 同じ買い物がカード通知 / Apple Pay で記録済みなら，そちらを集計から外す（内訳はレシートを使う）
  let linkMsg = '';
  if (payment !== '現金') {
    const hit = findCardRow(paid, date);
    if (hit) {
      const sh = logSheet();
      sh.getRange(hit.row, COL['集計'] + 1).setValue(false);
      sh.getRange(hit.row, COL['メモ'] + 1).setValue(`内訳はレシート ${id} で記録`);
      rows[0][COL['メモ']] = `${hit.src}（${hit.row}行目）とひも付け`;
      linkMsg = `\n${hit.src}の記録とひも付けました`;
    }
  }

  appendRows(rows);
  const names = r.items.slice(0, 3).map((it) => it.name).join('、');
  return {
    ok: true,
    message: `${r.store || '店名不明'} ¥${paid.toLocaleString()}（${r.items.length}点）\n${names}${r.items.length > 3 ? ' ほか' : ''}${linkMsg}`,
  };
}

// ===================== Apple Pay（ショートカットの「ウォレット」自動化） =====================
function addApplePay(b) {
  const amount = parseAmount(b.amount);
  if (!amount) return { ok: false, message: '金額を読み取れませんでした: ' + b.amount };
  const now = new Date();
  const merchant = (b.merchant || '').trim();
  const res = addCardLike({
    date: today(), time: Utilities.formatDate(now, TZ, 'HH:mm'), merchant, amount,
    card: b.card || 'Apple Pay', src: SRC.applepay, id: newId('A'),
    category: b.category ? fixCategory(b.category) : guessCategory(merchant),
  });
  return { ok: true, message: `${merchant || '支払い'} ¥${amount.toLocaleString()} を記録${res.note ? '\n' + res.note : ''}` };
}

// ショートカットから手で入れる（現金払いでレシートがないとき用）
function addManual(b) {
  const amount = parseAmount(b.amount);
  if (!amount) return { ok: false, message: '金額を入れてください' };
  const now = new Date();
  appendRows([[today(), Utilities.formatDate(now, TZ, 'HH:mm'), b.store || '', b.item || '', 1, amount,
    fixCategory(b.category || 'その他'), b.payment || '現金', SRC.manual, true, '', newId('M'), now]]);
  return { ok: true, message: `¥${amount.toLocaleString()} を記録しました` };
}

// ===================== カード利用通知メール（15 分ごとに自動実行） =====================
function scanCardMails() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('GEMINI_API_KEY')) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const doneSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.done);
    const doneIds = new Set(doneSheet.getRange('A:A').getValues().flat().filter(String));
    let count = 0;

    for (const thread of GmailApp.search(SETTINGS.cardMailQuery, 0, 30)) {
      for (const msg of thread.getMessages()) {
        if (count >= SETTINGS.maxMailsPerRun) return;
        const mid = msg.getId();
        if (doneIds.has(mid)) continue;
        count++;
        try {
          for (const u of readCardMail(msg)) {
            addCardLike({
              date: parseDate(u.date) || toDateOnly(msg.getDate()),
              time: u.time || '',
              merchant: u.merchant || '',
              amount: Math.round(Number(u.amount)),
              card: u.card || 'クレジット',
              src: SRC.mail,
              id: 'C' + mid.slice(-8),
              category: fixCategory(u.category),
            });
          }
          doneSheet.appendRow([mid, new Date()]);
        } catch (err) {
          // 上限などで失敗したら記録せず，次の回にもう一度試す
          console.error('メールの読み取りに失敗: ' + err.message);
          if (/上限|429|quota/i.test(err.message)) return;
        }
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function readCardMail(msg) {
  const text = (msg.getSubject() + '\n' + msg.getPlainBody()).slice(0, 6000);
  const prompt = [
    '次のメールがクレジットカード（またはデビット・電子マネー）の「利用（決済）のお知らせ」かを判定し、',
    '利用であれば各利用の内容を抜き出してください。',
    '- 請求額のお知らせ・ポイント・キャンペーン・広告・ログイン通知・取消（キャンセル）は利用ではない（usages は空）。',
    '- amount は円の数値、date は YYYY-MM-DD、time は HH:MM（不明なら空文字）。',
    '- merchant は利用先（不明なら空文字）、card はカード名（分かれば）。',
    `- category は利用先から推測して次から 1 つ: ${SETTINGS.categories.join('、')}。`,
    '',
    '----- メール -----',
    text,
  ].join('\n');
  const schema = {
    type: 'OBJECT',
    properties: {
      usages: {
        type: 'ARRAY',
        items: {
          type: 'OBJECT',
          properties: {
            date: { type: 'STRING' }, time: { type: 'STRING' }, merchant: { type: 'STRING' },
            amount: { type: 'NUMBER' }, card: { type: 'STRING' }, category: { type: 'STRING' },
          },
          required: ['amount', 'date'],
        },
      },
    },
    required: ['usages'],
  };
  const r = askGemini(SETTINGS.mailModels, prompt, schema);
  return (r.usages || []).filter((u) => Number(u.amount) > 0);
}

// カード通知 / Apple Pay を記録する．レシートや，もう一方の通知と重なっていれば集計から外す
function addCardLike(x) {
  let include = true;
  let note = '';

  // 1. 同じ金額のレシートが記録済み → 内訳はレシートにあるので，こちらは集計しない
  const receipt = findReceipt(x.amount, x.date);
  if (receipt) {
    include = false;
    note = `内訳はレシート ${receipt} で記録`;
  } else {
    // 2. カード通知と Apple Pay の両方で同じ支払いが届いた → 後から来た方を集計しない
    const other = findCardRow(x.amount, x.date, 1, x.src);
    if (other) {
      include = false;
      note = `重複の可能性（${other.src} ${other.row}行目と同額）`;
    }
  }

  appendRows([[x.date, x.time, x.merchant, x.merchant ? `${x.merchant}での支払い` : 'カード利用', 1, x.amount,
    x.category || 'その他', x.card, x.src, include, note, x.id, new Date()]]);
  return { include, note };
}

// ===================== 照合 =====================
function readLog() {
  const sh = logSheet();
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, HEAD.length).getValues().map((v, i) => ({ v, row: i + 2 }));
}

// 同額・近い日付で，まだ集計中のカード通知 / Apple Pay 行を探す（exceptSrc の記録元は除く）
function findCardRow(amount, date, days = SETTINGS.matchDays, exceptSrc = null) {
  let best = null;
  for (const { v, row } of readLog()) {
    const src = v[COL['記録元']];
    if (src !== SRC.mail && src !== SRC.applepay) continue;
    if (exceptSrc && src === exceptSrc) continue;
    if (v[COL['集計']] !== true || Number(v[COL['金額']]) !== amount) continue;
    const diff = dayDiff(v[COL['日付']], date);
    if (diff > days) continue;
    if (!best || diff < best.diff) best = { row, src, diff };
  }
  return best;
}

// 同額・近い日付のレシート（品目の合計）で，まだカードとひも付いていないものを探す
function findReceipt(amount, date) {
  const groups = {};
  const linked = new Set();
  for (const { v } of readLog()) {
    const id = String(v[COL['ID']]);
    const m = String(v[COL['メモ']]).match(/内訳はレシート (R\d+)/);
    if (m) linked.add(m[1]);
    if (v[COL['記録元']] !== SRC.receipt || v[COL['支払方法']] === '現金') continue;
    groups[id] = groups[id] || { sum: 0, date: v[COL['日付']] };
    groups[id].sum += Number(v[COL['金額']]) || 0;
  }
  let best = null;
  for (const [id, g] of Object.entries(groups)) {
    if (linked.has(id) || g.sum !== amount) continue;
    const diff = dayDiff(g.date, date);
    if (diff > SETTINGS.matchDays) continue;
    if (!best || diff < best.diff) best = { id, diff };
  }
  return best ? best.id : null;
}

// ===================== Gemini =====================
function askGemini(models, prompt, schema, image) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('GEMINI_API_KEY が未設定です（README の手順 2）');

  const parts = [{ text: prompt }];
  if (image) parts.push({ inline_data: { mime_type: image.mime, data: image.data } });
  const payload = {
    contents: [{ role: 'user', parts }],
    generationConfig: { responseMimeType: 'application/json', responseSchema: schema, temperature: 0 },
  };

  let lastErr = '';
  for (const model of models) {
    const res = UrlFetchApp.fetch(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': key },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true,
    });
    const code = res.getResponseCode();
    if (code === 200) {
      const json = JSON.parse(res.getContentText());
      const text = json.candidates?.[0]?.content?.parts?.map((p) => p.text || '').join('') || '';
      if (text) return JSON.parse(text);
      lastErr = `${model}: 空の応答`;
      continue;
    }
    lastErr = `${model}: ${code} ${res.getContentText().slice(0, 200)}`;
    console.warn(lastErr);
    // 上限（429）・モデルなし（404）・一時的な不調（5xx）は次のモデルで再挑戦．それ以外（キー間違いなど）は止める
    if (code !== 429 && code !== 404 && code < 500) break;
  }
  if (/429/.test(lastErr)) throw new Error('Gemini の無料枠の上限に達しました。しばらくしてから試してください');
  throw new Error('AI の呼び出しに失敗しました（' + lastErr + '）');
}

// ===================== 小道具 =====================
// 記録の ID（同じ秒に 2 件来ても重ならないよう末尾に乱数）
function newId(prefix) {
  return prefix + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100);
}

function logSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.log);
}

function appendRows(rows) {
  const sh = logSheet();
  const start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, HEAD.length).setValues(rows);
  sh.getRange(start, COL['集計'] + 1, rows.length, 1).insertCheckboxes();
}

function parseAmount(v) {
  if (typeof v === 'number') return Math.round(v);
  const s = String(v || '').replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0));
  const m = s.replace(/[,，\s]/g, '').match(/-?\d+(\.\d+)?/);
  return m ? Math.round(Number(m[0])) : 0;
}

function parseDate(s) {
  const m = String(s || '').match(/(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  // 未来すぎる・古すぎる日付は読み間違いとみなす
  const diff = (d - today()) / 86400000;
  return diff > 1 || diff < -400 ? null : d;
}

function today() {
  return toDateOnly(new Date());
}

function toDateOnly(d) {
  const s = Utilities.formatDate(d, TZ, 'yyyy-MM-dd').split('-').map(Number);
  return new Date(s[0], s[1] - 1, s[2]);
}

function dayDiff(a, b) {
  if (!(a instanceof Date) || !(b instanceof Date)) return Infinity;
  return Math.abs(toDateOnly(a) - toDateOnly(b)) / 86400000;
}

function fixCategory(c) {
  return SETTINGS.categories.includes(c) ? c : 'その他';
}

function mostCommon(list) {
  const n = {};
  list.forEach((x) => (n[x] = (n[x] || 0) + 1));
  return Object.keys(n).sort((a, b) => n[b] - n[a])[0] || 'その他';
}

// Apple Pay は AI を使わず店名から簡単に推測（無料枠の節約）．違っていたら表で直してください
function guessCategory(name) {
  const rules = [
    ['外食', /マクドナルド|スターバックス|スタバ|ドトール|タリーズ|すき家|吉野家|松屋|ガスト|サイゼリヤ|カフェ|コーヒー|ラーメン|食堂|レストラン|居酒屋|寿司|McDonald|Starbucks|Cafe/i],
    ['食費', /セブン|ファミリーマート|ファミマ|ローソン|ミニストップ|イオン|西友|ライフ|まいばすけっと|オーケー|成城石井|スーパー|マルエツ|ヨーク|コンビニ|7-Eleven|FamilyMart|LAWSON/i],
    ['交通', /JR|鉄道|メトロ|バス|タクシー|Suica|PASMO|ENEOS|出光|コスモ|駐車|Uber/i],
    ['日用品', /マツモトキヨシ|マツキヨ|ウエルシア|ツルハ|スギ薬局|ココカラ|ダイソー|セリア|無印|ニトリ|ドラッグ|薬局/i],
    ['衣服', /ユニクロ|UNIQLO|\bGU\b|ZARA|しまむら|H&M/i],
    ['趣味・娯楽', /Apple|App Store|Amazon|映画|TOHO|書店|紀伊國屋|ゲーム|Netflix|Spotify/i],
  ];
  for (const [cat, re] of rules) if (re.test(name)) return cat;
  return 'その他';
}
