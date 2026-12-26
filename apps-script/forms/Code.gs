// 自分専用の心身記録：フォーム・保存先・定時メールを一度だけ設定
// 日付・通知時刻を日本時間で統一する。
const TZ = 'Asia/Tokyo';
const EMAIL = PropertiesService.getScriptProperties().getProperty('EMAIL');
const P = PropertiesService.getScriptProperties();

// 初回設定の入口：保存先と2種類のフォームを用意し、メール通知を登録する。
function setup() {
  if (!EMAIL) throw new Error('スクリプトプロパティ EMAIL を設定してください。');
  let sid = P.getProperty('SHEET_ID');
  // 保存先IDが未登録の場合に限り、スプレッドシートを新規作成する。
  if (!sid) {
    const ss = SpreadsheetApp.create('心身セルフログ');
    ss.setSpreadsheetTimeZone(TZ);
    sid = ss.getId();
    P.setProperty('SHEET_ID', sid);
    ss.getSheets()[0].setName('設定');
  }
  const ss = SpreadsheetApp.openById(sid);
  // フォームIDが既に保存されていれば、フォームを再作成せずに再利用する。
  const morning = getOrCreateForm('MORNING_ID', '心身セルフログ｜朝', true, sid);
  const evening = getOrCreateForm('EVENING_ID', '心身セルフログ｜夜', false, sid);
  // 既存フォームにも総歩数の入力欄を追加する。
  addEveningSteps();
  // このプロジェクトの通知トリガーのみ再設定し、重複送信を防ぐ
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['sendMorning','sendEvening'].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendMorning').timeBased().atHour(7).nearMinute(0).everyDays(1).inTimezone(TZ).create();
  ScriptApp.newTrigger('sendEvening').timeBased().atHour(21).nearMinute(0).everyDays(1).inTimezone(TZ).create();
  // 設定タブに回答用URLと通知時刻を書いて、後から確認できるようにする。
  const config = ss.getSheetByName('設定');
  config.getRange(1,1,4,2).setValues([['項目','値'],['朝の回答フォーム',morning.getPublishedUrl()],['夜の回答フォーム',evening.getPublishedUrl()],['通知時刻','日本時間 7:00頃／21:00頃']]);
  config.setColumnWidth(1,180); config.setColumnWidth(2,650); config.getRange('A1:B1').setFontWeight('bold');
  console.log('保存先: '+ss.getUrl());
  console.log('朝: '+morning.getPublishedUrl());
  console.log('夜: '+evening.getPublishedUrl());
}

// key はフォームIDを保存するキー、isMorning は朝・夜の質問の分岐を表す。
function getOrCreateForm(key, title, isMorning, sid) {
  const saved = P.getProperty(key);
  if (saved) return FormApp.openById(saved);
  const form = FormApp.create(title);
  form.setDescription(isMorning ? '起床後の心身の状態を記録します。睡眠は昨夜から今朝までの概算でOK。' : '今の心身の状態と今日の行動を記録します。');
  form.setConfirmationMessage('記録しました。');
  form.setCollectEmail(false);
  form.setLimitOneResponsePerUser(false);
  form.setPublishingSummary(false);
  // 朝のみ睡眠の項目を追加。疲労度・気分・体調は朝夜共通。
  if (isMorning) {
    addNumber(form,'睡眠時間（時間）',0,24,'例：7.5（7時間30分）');
    addScale(form,'睡眠の質','非常に悪い','非常に良い');
  }
  addScale(form,'疲労度','疲れていない','非常に疲れている');
  addScale(form,'気分','非常に悪い','非常に良い');
  addScale(form,'体調','非常に悪い','非常に良い');
  // 夜のみ一日のストレス・集中力・スマホ利用時間を記録する。
  if (!isMorning) {
    addScale(form,'ストレス','全くない','非常に強い');
    addScale(form,'集中力（今日全体）','非常に低い','非常に高い');
    addNumber(form,'スマホ使用時間（分）',0,1440,'Digital Wellbeingで今日の使用時間を確認。例：2時間30分なら150。');
  }
  // 回答を同じスプレッドシートに連携し、IDを保存する。
  form.setDestination(FormApp.DestinationType.SPREADSHEET,sid);
  if (typeof form.supportsAdvancedResponderPermissions === 'function' && form.supportsAdvancedResponderPermissions()) form.setPublished(true);
  form.setAcceptingResponses(true);
  P.setProperty(key,form.getId());
  return form;
}

// 1〜5の選択式質問を作る共通関数。low/high は尺度の両端の意味。
function addScale(form,title,low,high) {
  form.addScaleItem().setTitle(title).setBounds(1,5).setLabels(low,high).setRequired(true);
}
// 許容範囲を検証する数値入力欄を生成する。
function addNumber(form,title,min,max,help) {
  const validation = FormApp.createTextValidation().requireNumberBetween(min,max).setHelpText(min+'〜'+max+'の数値で入力してください。').build();
  form.addTextItem().setTitle(title).setHelpText(help).setValidation(validation).setRequired(true);
}
// トリガーから実行される朝・夜の入口。共通のsendFormに処理を委譲する。
function sendMorning() { sendForm('朝','MORNING_ID'); }
function sendEvening() { sendForm('夜','EVENING_ID'); }
// 保存済みフォームの回答URLを取得して、指定先へリマインドメールを送る。
function sendForm(label,key) {
  const form = FormApp.openById(P.getProperty(key));
  const day = Utilities.formatDate(new Date(),TZ,'yyyy/MM/dd');
  const url = form.getPublishedUrl();
  MailApp.sendEmail(EMAIL,'【心身セルフログ】'+day+' '+label+'の記録','今日の'+label+'の記録はこちらから入力してください。\n\n'+url);
}
