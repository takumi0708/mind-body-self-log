// 気象データの日照時間だけを Open-Meteo から補完する。
// 既存の気温、湿度、気圧、降水量などは一切変更しない。
function syncSunshineMissing() {
  // 同期処理が重ならないようロックを取得する。
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('日照時間同期: 他のスクリプトが実行中です');
  try {
    if (!SHEET_ID || !WP.getProperty('LATITUDE') || !WP.getProperty('LONGITUDE') || !Number.isFinite(LAT) || !Number.isFinite(LON) || Math.abs(LAT)>90 || Math.abs(LON)>180) throw new Error('SHEET_ID, LATITUDE, LONGITUDE を設定してください。');
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('気象データ');
    if (!sheet || sheet.getLastRow() < 2) return;
    // 日照時間・出典の列が想定通りか検査し、誤更新を防止する。
    const headers = sheet.getRange(1,1,1,13).getValues()[0];
    if (headers[0] !== '日付' || headers[8] !== '日照時間(h)' || headers[12] !== 'データ出典') throw new Error('気象データの列構造が変更されています');
    const rows = sheet.getRange(2,1,sheet.getLastRow()-1,13).getValues();
    // 予報値は記録せず、昨日までの欠損行だけを補完する。
    const yesterday = Utilities.formatDate(new Date(Date.now()-86400000), ZONE, 'yyyy-MM-dd');
    const recentStart = Utilities.formatDate(new Date(Date.now()-90*86400000), ZONE, 'yyyy-MM-dd');
    const seen = new Set();
    const missing = [];
    rows.forEach((row,i)=>{
      if (row[0] === '') return;
      const d = row[0] instanceof Date ? Utilities.formatDate(row[0], ZONE, 'yyyy-MM-dd') : String(row[0]);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || seen.has(d)) throw new Error('日付の形式または重複を確認してください: '+d);
      seen.add(d);
      if (d <= yesterday && row[8] === '') missing.push({date:d,row:i+2,old:d<recentStart});
    });
    missing.sort((a,b)=>a.date.localeCompare(b.date));
    if (!missing.length) { console.log('日照時間: 未取得なし'); return; }
    // 期間を30日以内に分割し、過去90日を境にAPIを切り替える。
    const groups=[];
    for (const x of missing) {
      const g=groups[groups.length-1];
      if (!g || g[0].old!==x.old || (Date.parse(x.date)-Date.parse(g[0].date))/86400000>=30) groups.push([x]);
      else g.push(x);
    }
    let updated=0;
    const failed=[];
    for (const g of groups) {
      const source=g[0].old ? 'Open-Meteo Historical Forecast API' : 'Open-Meteo Forecast API';
      const endpoint=g[0].old ? 'https://historical-forecast-api.open-meteo.com/v1/forecast' : 'https://api.open-meteo.com/v1/forecast';
      const url=endpoint+'?latitude='+LAT+'&longitude='+LON+'&daily=sunshine_duration&timezone=Asia%2FTokyo&start_date='+g[0].date+'&end_date='+g[g.length-1].date;
      // 一時的な障害やアクセス制限には最大3回まで再試行。
      let resp;
      for (let attempt=0;attempt<3;attempt++) {
        resp=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
        const status=resp.getResponseCode();
        if (status===200 || (status!==429 && status<500)) break;
        if(attempt<2) Utilities.sleep(1500*Math.pow(2,attempt));
      }
      if(resp.getResponseCode()!==200) throw new Error('日照時間 '+source+' HTTP '+resp.getResponseCode());
      const data=JSON.parse(resp.getContentText());
      // 秒単位の応答であることと日付・値の配列を照合する。
      const units=data.daily_units && data.daily_units.sunshine_duration;
      const daily=data.daily;
      if(!daily || !Array.isArray(daily.time) || !Array.isArray(daily.sunshine_duration) || daily.time.length!==daily.sunshine_duration.length || !['s','seconds'].includes(units)) throw new Error('日照時間のAPI応答・単位を確認できません');
      const values=new Map(daily.time.map((date,i)=>[date,daily.sunshine_duration[i]]));
      for (const x of g) {
        const sec=values.get(x.date);
        if(typeof sec!=='number' || !Number.isFinite(sec) || sec<0 || sec>86400) { failed.push(x.date); continue; }
        const cell=sheet.getRange(x.row,9);
        const rowDate=sheet.getRange(x.row,1).getValue();
        const normalized=rowDate instanceof Date ? Utilities.formatDate(rowDate,ZONE,'yyyy-MM-dd') : String(rowDate);
        if(normalized!==x.date) throw new Error('気象データの行が移動したため停止: '+x.date);
        // 処理中に値や数式が入った場合も上書きしない。
        if(cell.getValue()!=='' || cell.getFormula()) continue;
        // APIの秒数を時間へ換算し、取得元と同期日時を記録する。
        cell.setValue(sec/3600).setNumberFormat('0.00').setNote(source+' / sunshine_duration（秒÷3600） / '+Utilities.formatDate(new Date(),ZONE,'yyyy-MM-dd HH:mm:ss')+' JST');
        const provenance=sheet.getRange(x.row,13);
        const original=String(provenance.getValue()||'');
        const label=source+' (日照時間)';
        if(!original.includes(label)) provenance.setValue(original ? original+' + '+label : label);
        if(Math.abs(Number(cell.getValue())-sec/3600)>1e-9) throw new Error('書き込み検証に失敗: '+x.date);
        updated++;
      }
    }
    SpreadsheetApp.flush();
    console.log('日照時間: '+updated+' 日分を補完'+(failed.length?'、未取得 '+failed.join(', '):''));
    if(failed.length) throw new Error('日照時間が取得できない日があります: '+failed.join(', '));
  } finally { lock.releaseLock(); }
}
