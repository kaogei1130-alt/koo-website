// ============================================================
//  もみほぐし KOO — Google Apps Script バックエンド
// ============================================================
//  【初回セットアップ】
//  1. Googleスプレッドシートを新規作成
//  2. 「拡張機能」→「Apps Script」を開く
//  3. このコードを全文貼り付けて保存（Ctrl+S）
//  4. 下の NOTIFY_EMAIL にお店のメールアドレスを入力して保存
//  5. 「デプロイ」→「新しいデプロイ」
//     種類: ウェブアプリ、実行者: 自分、アクセス: 全員
//  6. URLをコピー → admin.html 設定画面に貼り付け
//
//  【前日リマインダーの設定】（デプロイ後に1回だけやる）
//  1. Apps Script の左メニュー「時計マーク（トリガー）」をクリック
//  2. 右下の「＋ トリガーを追加」をクリック
//  3. 以下のように設定：
//     実行する関数：sendReminderEmails
//     イベントのソース：時間主導型
//     時間ベースのトリガーのタイプ：日タイマー
//     時刻：午前9時〜10時（毎朝9時ごろに自動実行）
//  4. 「保存」ボタンをクリック
//  これだけで毎朝自動的に翌日予約のお客様へリマインダーが届きます
// ============================================================

const SHEET_NAME   = '予約';
const CALENDAR_ID  = ''; // GoogleカレンダーID（admin設定画面でも設定可）
const NOTIFY_EMAIL = ''; // お店の通知先メール（例: info@koo.com）
const SHOP_NAME    = 'もみほぐし KOO';
const SHOP_ADDRESS = '富山県高岡市佐野1156 五葉ハイツ402号';
const SHOP_TEL     = '090-2836-7904';

// ── POST: 予約受け取り or 顧客一覧保存 ─────────
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // 顧客一覧の保存リクエスト
    if (data.type === 'customers') {
      saveCustomersToSheet(data.customers);
      return ContentService.createTextOutput(JSON.stringify({ok:true,count:data.customers.length}))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 通常の予約
    saveToSheet(data);
    addToCalendar(data);
    sendConfirmEmail(data);
    sendCustomerConfirmEmail(data);
    return ContentService.createTextOutput(JSON.stringify({ok:true,id:data.id}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,error:err.message}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── GET: 予約一覧取得（日付指定） ───────────────
function doGet(e) {
  const date = e.parameter.date;
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) return ContentService
    .createTextOutput('[]').setMimeType(ContentService.MimeType.JSON);
  const header = rows[0];
  const bookings = rows.slice(1)
    .filter(r => !date || r[1] === date)
    .map(r => {
      const obj = {};
      header.forEach((h,i) => obj[h] = r[i]);
      return obj;
    });
  return ContentService.createTextOutput(JSON.stringify(bookings))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── スプレッドシートに保存 ──────────────────────
function saveToSheet(data) {
  const sheet = getSheet();
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      '予約ID','日付','開始','終了','コース','金額',
      'お名前','電話','メール','メモ','ステータス','作成日時'
    ]);
    // ヘッダー行を太字・背景色に
    const hRange = sheet.getRange(1, 1, 1, 12);
    hRange.setFontWeight('bold');
    hRange.setBackground('#fff3e0');
  }
  sheet.appendRow([
    data.id, data.date, data.startTime, data.endTime || '',
    data.course, data.price, data.name, data.phone,
    data.email || '', data.note || '',
    data.status || 'booked',
    data.createdAt || new Date().toISOString()
  ]);
}

// ── Googleカレンダーにイベント追加 ─────────────
function addToCalendar(data) {
  const calId = CALENDAR_ID || PropertiesService.getScriptProperties().getProperty('CALENDAR_ID');
  if (!calId) return;
  try {
    const cal = CalendarApp.getCalendarById(calId);
    const [y,m,d] = data.date.split('-').map(Number);
    const [sh,sm] = data.startTime.split(':').map(Number);
    const [eh,em] = data.endTime.split(':').map(Number);
    const start = new Date(y, m-1, d, sh, sm);
    const end   = new Date(y, m-1, d, eh, em);
    cal.createEvent(`【KOO予約】${data.name} 様 ${data.course}`, start, end, {
      description:
        `コース: ${data.course}\n金額: ${data.price}円\n` +
        `電話: ${data.phone}\n` +
        (data.email ? `メール: ${data.email}\n` : '') +
        (data.note  ? `ご要望: ${data.note}\n`  : '') +
        `予約ID: ${data.id}`,
      location: SHOP_ADDRESS
    });
  } catch(err) {
    console.warn('Calendar error:', err);
  }
}

// ── お店への新規予約通知メール ──────────────────
function sendConfirmEmail(data) {
  const to = NOTIFY_EMAIL || PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  if (!to) return;
  try {
    MailApp.sendEmail({
      to: to,
      subject: `【KOO新規予約】${data.date} ${data.startTime} ${data.name}様`,
      body:
        `新しい予約が入りました。\n\n` +
        `予約ID: ${data.id}\n` +
        `日時: ${data.date} ${data.startTime}〜${data.endTime}\n` +
        `コース: ${data.course}（${data.price}円）\n` +
        `お名前: ${data.name} 様\n` +
        `電話番号: ${data.phone}\n` +
        (data.email ? `メール: ${data.email}\n` : '') +
        `ご要望: ${data.note || 'なし'}`
    });
  } catch(err) {
    console.warn('Shop mail error:', err);
  }
}

// ── 顧客への予約確認メール ──────────────────────
function sendCustomerConfirmEmail(data) {
  if (!data.email) return;
  try {
    MailApp.sendEmail({
      to: data.email,
      subject: `【${SHOP_NAME}】ご予約を承りました`,
      body:
        `${data.name} 様\n\n` +
        `ご予約ありがとうございます。\n以下の内容で承りました。\n\n` +
        `━━━━━━━━━━━━━━━━━━\n` +
        `日時：${formatDateJa(data.date)}　${data.startTime}〜${data.endTime}\n` +
        `コース：${data.course}（${data.price}円）\n` +
        `━━━━━━━━━━━━━━━━━━\n\n` +
        `場所：${SHOP_ADDRESS}\n` +
        `　1階「タージ・マハール」の裏手のエレベーターで4階へ\n\n` +
        `お電話：${SHOP_TEL}\n` +
        `担当：高坂 英吏子\n\n` +
        `キャンセル・変更はお電話にてご連絡ください。\n` +
        `前日にリマインダーをお送りします。\n\n` +
        `${SHOP_NAME}`
    });
  } catch(err) {
    console.warn('Customer confirm mail error:', err);
  }
}

// ── 前日リマインダー（毎朝9時に自動実行） ────────
// ※ Apps Scriptのトリガー設定が必要（上部コメント参照）
function sendReminderEmails() {
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowStr = Utilities.formatDate(tomorrow, 'Asia/Tokyo', 'yyyy-MM-dd');

  const sheet = getSheet();
  const rows  = sheet.getDataRange().getValues();
  if (rows.length < 2) return;

  const header = rows[0];
  const colIdx = (name) => header.indexOf(name);

  const targets = rows.slice(1).filter(r =>
    r[colIdx('日付')]    === tomorrowStr &&
    r[colIdx('ステータス')] === 'booked'  &&
    r[colIdx('メール')]  !== ''
  );

  targets.forEach(r => {
    const name      = r[colIdx('お名前')];
    const email     = r[colIdx('メール')];
    const startTime = r[colIdx('開始')];
    const endTime   = r[colIdx('終了')];
    const course    = r[colIdx('コース')];
    const price     = r[colIdx('金額')];

    try {
      MailApp.sendEmail({
        to: email,
        subject: `【${SHOP_NAME}】明日のご予約リマインダー`,
        body:
          `${name} 様\n\n` +
          `明日のご予約のお知らせです。\n\n` +
          `━━━━━━━━━━━━━━━━━━\n` +
          `日時：${formatDateJa(tomorrowStr)}　${startTime}〜${endTime}\n` +
          `コース：${course}（${price}円）\n` +
          `━━━━━━━━━━━━━━━━━━\n\n` +
          `場所：${SHOP_ADDRESS}\n` +
          `　1階「タージ・マハール」の裏手のエレベーターで4階へ\n` +
          `　駐車場は3番・4番をご利用ください\n\n` +
          `お電話：${SHOP_TEL}\n` +
          `担当：高坂 英吏子\n\n` +
          `キャンセル・変更のご連絡はお早めにお電話ください。\n\n` +
          `お気をつけてお越しください。\n` +
          `${SHOP_NAME}`
      });
      Logger.log(`リマインダー送信: ${name} 様 <${email}>`);
    } catch(err) {
      Logger.log(`リマインダー送信エラー: ${email} - ${err}`);
    }
  });

  Logger.log(`リマインダー処理完了: ${targets.length}件 対象日=${tomorrowStr}`);
}

// ── 日付を日本語表記に変換 ─────────────────────
function formatDateJa(dateStr) {
  const days = ['日','月','火','水','木','金','土'];
  const d = new Date(dateStr + 'T00:00:00');
  return `${d.getFullYear()}年${d.getMonth()+1}月${d.getDate()}日（${days[d.getDay()]}）`;
}

// ── 顧客一覧をシートに保存（上書き） ────────────
function saveCustomersToSheet(customers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const CSHEET = '顧客';
  let sheet = ss.getSheetByName(CSHEET);
  if (!sheet) sheet = ss.insertSheet(CSHEET);

  // シートを全クリアしてヘッダーから書き直す（重複防止のため毎回上書き）
  sheet.clearContents();

  const header = ['お名前','電話番号','メールアドレス','来店回数','最終来店日','初回来店日'];
  sheet.appendRow(header);
  const hRange = sheet.getRange(1, 1, 1, header.length);
  hRange.setFontWeight('bold');
  hRange.setBackground('#fff3e0');

  customers.forEach(c => {
    sheet.appendRow([
      c.name, c.phone, c.email || '',
      c.visits, c.lastVisit || '', c.firstVisit || ''
    ]);
  });
}

// ── シート取得（なければ作成） ─────────────────
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}
