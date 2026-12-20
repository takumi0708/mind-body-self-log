// 別のApps Scriptプロジェクトに配置する。
// スクリプトプロパティ: SHEET_ID, LATITUDE, LONGITUDE を設定し、setupWeather() を実行。
// 心身セルフログ：設定地点の気象モデルデータを毎日保存
const SHEET_ID = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
const ZONE = 'Asia/Tokyo';
// 地点はスクリプトプロパティで設定する。
const WP = PropertiesService.getScriptProperties();
const LAT = Number(WP.getProperty('LATITUDE'));
const LON = Number(WP.getProperty('LONGITUDE'));
const HEAD = ['日付','平均気温(℃)','最高気温(℃)','最低気温(℃)','平均湿度(%)','平均海面気圧(hPa)','気圧日内変動幅(hPa)','前日平均気圧との差(hPa)','日照時間(h)','降水量(mm)','地点','取得日時','データ出典'];

function setupWeather() {
  collectWeather();
  // 既存のメール通知プロジェクトには触れない
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'collectWeather').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('collectWeather').timeBased().atHour(6).nearMinute(0).everyDays(1).inTimezone(ZONE).create();
  console.log('毎朝6時頃の気象取得トリガーを登録しました');
}

function collectWeather() {
  if (!SHEET_ID || !WP.getProperty('LATITUDE') || !WP.getProperty('LONGITUDE') || !Number.isFinite(LAT) || !Number.isFinite(LON) || Math.abs(LAT)>90 || Math.abs(LON)>180) throw new Error('SHEET_ID, LATITUDE, LONGITUDE を設定してください。');
  const url = 'https://api.open-meteo.com/v1/forecast?latitude='+LAT+'&longitude='+LON+'&timezone=Asia%2FTokyo&past_days=7&forecast_days=1&hourly=temperature_2m,relative_humidity_2m,pressure_msl&daily=sunshine_duration,precipitation_sum';
  const resp = UrlFetchApp.fetch(url,{muteHttpExceptions:true});
  if (resp.getResponseCode() !== 200) throw new Error('Open-Meteo HTTP '+resp.getResponseCode()+': '+resp.getContentText());
  const data = JSON.parse(resp.getContentText());
  const today = Utilities.formatDate(new Date(),ZONE,'yyyy-MM-dd');
  const grouped = {};
  data.hourly.time.forEach((t,i)=>{
    const d=t.slice(0,10);
    if (!grouped[d]) grouped[d]={temp:[],humidity:[],pressure:[]};
    grouped[d].temp.push(data.hourly.temperature_2m[i]);
    grouped[d].humidity.push(data.hourly.relative_humidity_2m[i]);
    grouped[d].pressure.push(data.hourly.pressure_msl[i]);
  });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  let sheet=ss.getSheetByName('気象データ');
  if (!sheet) {
    sheet=ss.insertSheet('気象データ');
    sheet.getRange(1,1,1,HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#e0f2fe');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1,115); sheet.setColumnWidths(2,9,135); sheet.setColumnWidths(11,3,200);
    sheet.getRange('A:A').setNumberFormat('@');
    sheet.getRange('B:J').setNumberFormat('0.00');
    sheet.getRange('L:L').setNumberFormat('yyyy/mm/dd hh:mm');
  }
  const rowByDate={};
  if (sheet.getLastRow()>1) sheet.getRange(2,1,sheet.getLastRow()-1,1).getDisplayValues().forEach((v,i)=>rowByDate[v[0]]=i+2);
  let previous=null, count=0;
  const complete=a=>a.length===24 && a.every(v=>typeof v==='number' && Number.isFinite(v));
  const mean=a=>a.reduce((s,v)=>s+v,0)/a.length;
  data.daily.time.forEach((d,i)=>{
    if (d>=today) return;
    const g=grouped[d];
    if (!g || !complete(g.temp) || !complete(g.humidity) || !complete(g.pressure) || !Number.isFinite(data.daily.sunshine_duration[i]) || !Number.isFinite(data.daily.precipitation_sum[i])) { previous=null; return; }
    const pressure=mean(g.pressure);
    const row=[d,mean(g.temp),Math.max(...g.temp),Math.min(...g.temp),mean(g.humidity),pressure,Math.max(...g.pressure)-Math.min(...g.pressure),previous===null?'':pressure-previous,data.daily.sunshine_duration[i]/3600,data.daily.precipitation_sum[i],WP.getProperty('LOCATION_LABEL') || '設定地点',new Date(),'Open-Meteo Forecast API (past_days)'];
    previous=pressure;
    // 日付単位で重複を防ぐ。既存の完全な行はそのまま残す。
    if (rowByDate[d]) return;
    sheet.getRange(sheet.getLastRow()+1,1,1,HEAD.length).setValues([row]);
    count++;
  });
  if (sheet.getLastRow()>1) sheet.getRange(2,1,sheet.getLastRow()-1,HEAD.length).sort(1);
  console.log('気象データ '+count+' 日分を追加しました');
}
