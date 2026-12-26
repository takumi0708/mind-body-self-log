// 心身セルフログ：設定地点の気象データを毎日保存
// 保存先スプレッドシート・タイムゾーン・観測地点を設定する。
const WP = PropertiesService.getScriptProperties();
const SHEET_ID = WP.getProperty('SHEET_ID');
const ZONE = 'Asia/Tokyo';
// 尼崎市のおおよその中心点（自宅の座標ではない）
const LAT = Number(WP.getProperty('LATITUDE'));
const LON = Number(WP.getProperty('LONGITUDE'));
const HEAD = ['日付','平均気温(℃)','最高気温(℃)','最低気温(℃)','平均湿度(%)','平均海面気圧(hPa)','気圧日内変動幅(hPa)','前日平均気圧との差(hPa)','日照時間(h)','降水量(mm)','地点','取得日時','データ出典'];

// 初回設定：気象取得用の日次トリガーを作成する。
function setupWeather() {
  collectWeather();
  // 既存のメール通知プロジェクトには触れない
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'collectWeather').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('collectWeather').timeBased().atHour(6).nearMinute(0).everyDays(1).inTimezone(ZONE).create();
  console.log('毎朝6時頃の気象取得トリガーを登録しました');
}

// Visual Crossingから過去7日分の実績を取得し、欠けている日だけ保存する。
function collectWeather() {
  if (!SHEET_ID || !WP.getProperty('LATITUDE') || !WP.getProperty('LONGITUDE') || !Number.isFinite(LAT) || !Number.isFinite(LON) || Math.abs(LAT)>90 || Math.abs(LON)>180) throw new Error('SHEET_ID, LATITUDE, LONGITUDE を設定してください。');
  // APIキーはコードに書かず、スクリプトプロパティから取得する。
  const key = (PropertiesService.getScriptProperties().getProperty('VISUAL_CROSSING_API_KEY') || '').trim();
  if (!key) throw new Error('VISUAL_CROSSING_API_KEY が未設定です');
  // 前日の気圧差を計算するため、対象期間より1日多く取得する。
  const dateAt = n => Utilities.formatDate(new Date(Date.now() - n * 86400000), ZONE, 'yyyy-MM-dd');
  const start = dateAt(8), first = dateAt(7), end = dateAt(1);
  const url = 'https://weather.visualcrossing.com/VisualCrossingWebServices/rest/services/timeline/'
    + LAT + ',' + LON + '/' + start + '/' + end
    + '?unitGroup=metric&include=days,hours&elements=datetime,temp,humidity,pressure,precip&contentType=json&key=' + encodeURIComponent(key);
  let resp;
  try { resp = UrlFetchApp.fetch(url, {muteHttpExceptions:true}); }
  catch (e) { throw new Error('Visual Crossing 通信エラー（APIキー保護のため詳細省略）'); }
  if (resp.getResponseCode() !== 200) throw new Error('Visual Crossing HTTP ' + resp.getResponseCode());
  const data = JSON.parse(resp.getContentText());
  if (!Array.isArray(data.days) || !data.days.length) throw new Error('気象データが取得できませんでした');

  // 既存シートの列構成を維持する。
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('気象データ');
  if (!sheet) {
    sheet = ss.insertSheet('気象データ');
    sheet.getRange(1,1,1,HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#e0f2fe');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1,115); sheet.setColumnWidths(2,9,135); sheet.setColumnWidths(11,3,200);
    sheet.getRange('A:A').setNumberFormat('@');
    sheet.getRange('B:J').setNumberFormat('0.00');
    sheet.getRange('L:L').setNumberFormat('yyyy/mm/dd hh:mm');
  }
  // 既存の日付を集合にして、二重登録を防ぐ。
  const existing = new Set();
  if (sheet.getLastRow()>1) sheet.getRange(2,1,sheet.getLastRow()-1,1).getValues().forEach(([v]) => {
    existing.add(v instanceof Date ? Utilities.formatDate(v,ZONE,'yyyy-MM-dd') : String(v));
  });
  // 24時間すべて数値である場合のみ日平均などを計算する。
  const finite = v => typeof v === 'number' && Number.isFinite(v);
  const complete = a => a.length === 24 && a.every(finite);
  const mean = a => a.reduce((s,v)=>s+v,0)/a.length;
  // 日平均気圧を先に計算し、翌日の差の計算にも使う。
  const pressureByDate = {};
  // 1日を1行にまとめて、最後にまとめてシートへ書き込む。
  const rows = [];
  let valid = 0;
  data.days.sort((a,b)=>a.datetime.localeCompare(b.datetime)).forEach(day => {
    const d = day.datetime;
    const hours = day.hours || [];
    const temp = hours.map(h=>h.temp), humidity = hours.map(h=>h.humidity), pressures = hours.map(h=>h.pressure);
    if (complete(pressures)) pressureByDate[d] = mean(pressures);
    if (d < first || d > end || !complete(temp) || !complete(humidity) || !complete(pressures) || !finite(day.precip)) return;
    valid++;
    if (existing.has(d)) return;
    const pressure = pressureByDate[d];
    const previousDay = new Date(d+'T00:00:00Z');
    previousDay.setUTCDate(previousDay.getUTCDate()-1);
    const previous = pressureByDate[previousDay.toISOString().slice(0,10)];
    // 日照時間は一旦空欄で追加し、Open-Meteoで後からモデル推定値を補完する。
    rows.push([d,mean(temp),Math.max(...temp),Math.min(...temp),mean(humidity),pressure,Math.max(...pressures)-Math.min(...pressures),finite(previous)?pressure-previous:'','',day.precip,WP.getProperty('LOCATION_LABEL') || '設定地点',new Date(),'Visual Crossing Timeline API']);
    existing.add(d);
  });
  if (!valid) throw new Error('24時間分の完全な気象データがありませんでした');
  if (rows.length) {
    sheet.getRange(sheet.getLastRow()+1,1,rows.length,HEAD.length).setValues(rows);
    sheet.getRange(2,1,sheet.getLastRow()-1,HEAD.length).sort(1);
  }
  console.log('Visual Crossing: 有効 '+valid+' 日分、追加 '+rows.length+' 日分');
  // 日照時間の未取得分のみ追加取得する。
  syncSunshineMissing();
}
