// Notion → 心身セルフログ（日次・読み取り専用）
// NOTION_SYNC_TOKEN はプロジェクトのスクリプト プロパティに保存する。コードには書かない。
// 同期対象・APIバージョン・保存先の列順を一か所にまとめる。
const NS = {
  spreadsheet: PropertiesService.getScriptProperties().getProperty('SHEET_ID'),
  sheet: 'Notion日次データ', sheetId: Number(PropertiesService.getScriptProperties().getProperty('NOTION_TARGET_SHEET_ID')), tz: 'Asia/Tokyo',
  meditation: PropertiesService.getScriptProperties().getProperty('NOTION_MEDITATION_DATA_SOURCE_ID'),
  exercise: PropertiesService.getScriptProperties().getProperty('NOTION_EXERCISE_DATA_SOURCE_ID'),
  version: '2025-09-03', dayMs: 86400000,
  head: ['日付','瞑想記録数（時間あり）','瞑想時間（分）','瞑想主体性平均（10段階）','運動記録数','運動総時間（分）','ランニング距離（km）','ランニング時間（分）','ウォーキング距離（km）','ウォーキング時間（分）','筋トレ時間（分）','ストレッチ時間（分）','運動の苦平均（10段階）','運動種類','瞑想未入力件数','運動時間未入力件数']
};

// 初回だけ実行。同期・照合が成功した場合だけ日次トリガーを設定する。
function setupNotionDailySync() {
  if (!syncNotionDaily()) throw new Error('未同期の期間が残っています。再実行してください。');
  const old = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'syncNotionDaily');
  if (old.length === 0) ScriptApp.newTrigger('syncNotionDaily').timeBased().everyDays(1).atHour(6).nearMinute(20).inTimezone(NS.tz).create();
  old.slice(1).forEach(t => ScriptApp.deleteTrigger(t));
  console.log('Notion同期の日次トリガー設定済み（日本時間6:20前後）');
}

// 昨日までの7日を再取得。長期未同期分も7日ずつ前から埋める。
function syncNotionDaily() {
  // 同時実行による行の重複・更新競合を防ぐ。
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('別の同期処理が実行中です');
  const started = Date.now();
  const props = PropertiesService.getScriptProperties();
  try {
    if (!NS.spreadsheet || !NS.meditation || !NS.exercise || !props.getProperty('NOTION_TARGET_SHEET_ID') || !Number.isInteger(NS.sheetId) || NS.sheetId < 0) throw new Error('Notion同期対象のスクリプトプロパティを設定してください。');
    const token = props.getProperty('NOTION_SYNC_TOKEN');
    if (!token) throw new Error('NOTION_SYNC_TOKEN が未設定です。Notion連携の読み取り用トークンを設定してください。');
    const ss = SpreadsheetApp.openById(NS.spreadsheet);
    const sheet = ss.getSheetByName(NS.sheet);
    if (!sheet || sheet.getSheetId() !== NS.sheetId) throw new Error('対象シートが一致しません');
    nsSchema(token, NS.meditation, {'実施日':'created_time','時間（分）':'number','主体性':'number'});
    nsSchema(token, NS.exercise, {'日付':'created_time','総時間':'number','距離':'number','苦10段階':'number','セレクト':'multi_select'});
    // 日本時間の昨日までを対象にし、過去7日を再取得して編集にも追従する。
    const today = nsKey(new Date());
    const recentStart = nsShift(today, -7);
    const existing = nsExisting(sheet);
    const last = existing.keys.length ? existing.keys[existing.keys.length-1] : '';
    if (last >= today) throw new Error('昨日より後の日付があります。対象シートを確認してください');
    // 前回完了日を記録し、途中停止した場合は未処理期間を再開する。
    const checkpoint = props.getProperty('NOTION_SYNC_LAST_DAY');
    let from = recentStart;
    if (last && nsShift(last, 1) < from) from = nsShift(last, 1);
    if (checkpoint && /^\d{4}-\d{2}-\d{2}$/.test(checkpoint) && nsShift(checkpoint, 1) < from) from = nsShift(checkpoint, 1);
    let meditationCount=0, exerciseCount=0, days=0;
    while (from < today) {
      if (Date.now() - started > 230000) { console.log('実行時間上限のため次回継続: '+from); return false; }
      const until = nsShift(from, 7) < today ? nsShift(from, 7) : today;
      // 両方の全ページを取得・検証してから、この期間だけ書き込む。
      const med = nsQuery(token, NS.meditation, from, until);
      const ex = nsQuery(token, NS.exercise, from, until);
      const rows = nsAggregate(from,until,med,ex);
      nsUpsert(sheet, rows);
      props.setProperty('NOTION_SYNC_LAST_DAY', nsShift(until,-1));
      meditationCount += med.length; exerciseCount += ex.length; days += rows.length;
      from = until;
    }
    console.log('同期検証完了: '+days+'日／瞑想'+meditationCount+'件／運動'+exerciseCount+'件／昨日 '+nsShift(today,-1));
    return true;
  } catch(e) {
    console.error('Notion同期停止: '+e.message);
    throw e;
  } finally { lock.releaseLock(); }
}

// 日付キーを日本時間に統一する（Notionの時刻はUTC）。
function nsKey(date) { return Utilities.formatDate(date, NS.tz, 'yyyy-MM-dd'); }
function nsMidnight(key) { return new Date(key+'T00:00:00+09:00'); }
function nsShift(key,n) { return nsKey(new Date(nsMidnight(key).getTime()+n*NS.dayMs)); }

// 認証情報をログに出さない。429/一時的なサーバー障害は再試行する。
function nsRequest(token,path,body) {
  for (let i=0;i<4;i++) {
    const opts={method:body?'post':'get',headers:{Authorization:'Bearer '+token,'Notion-Version':NS.version},muteHttpExceptions:true};
    if (body) { opts.contentType='application/json'; opts.payload=JSON.stringify(body); }
    const res=UrlFetchApp.fetch('https://api.notion.com/v1/'+path,opts);
    const status=res.getResponseCode();
    if (status>=200 && status<300) return JSON.parse(res.getContentText());
    if ((status===429 || status>=500) && i<3) {
      const h=res.getAllHeaders(); const delay=Number(h['Retry-After']||h['retry-after']||0);
      if (delay>30) throw new Error('Notion API が長時間の待機を要求しています (HTTP '+status+')');
      Utilities.sleep(Math.max(1000*Math.pow(2,i),1000*delay)); continue;
    }
    let code=''; try { code=JSON.parse(res.getContentText()).code||''; } catch(_) {}
    throw new Error('Notion API HTTP '+status+' '+code+' ('+path+')');
  }
  throw new Error('Notion API 再試行上限');
}
// Notionの列名とデータ型が想定通りか照合する。
function nsSchema(token,id,expected) {
  const ds=nsRequest(token,'data_sources/'+id);
  if (ds.object!=='data_source' || !ds.properties) throw new Error('Notionデータソースのスキーマ取得に失敗');
  Object.keys(expected).forEach(k=>{if(!ds.properties[k] || ds.properties[k].type!==expected[k]) throw new Error('Notionプロパティ不一致: '+k);});
}
// ページネーション：100件ずつ全件取得し、重複や取りこぼしを検査する。
function nsQuery(token,id,from,until) {
  const start=nsMidnight(from).toISOString(), end=nsMidnight(until).toISOString();
  const rows=[],seen=new Set(),cursors=new Set(); let cursor=null;
  do {
    const body={page_size:100,filter:{and:[{timestamp:'created_time',created_time:{on_or_after:start}},{timestamp:'created_time',created_time:{before:end}}]},sorts:[{timestamp:'created_time',direction:'ascending'}]};
    if(cursor) body.start_cursor=cursor;
    const r=nsRequest(token,'data_sources/'+id+'/query',body);
    if(!Array.isArray(r.results) || typeof r.has_more!=='boolean' || r.request_status?.type==='incomplete') throw new Error('Notion取得結果の完全性を確認できません: '+id);
    for(const page of r.results) {
      const t=new Date(page.created_time).getTime();
      if(page.object!=='page' || !page.id || !page.properties || !Number.isFinite(t) || t<Date.parse(start) || t>=Date.parse(end) || seen.has(page.id)) throw new Error('Notion取得ページが不正または重複: '+id);
      seen.add(page.id); rows.push(page);
    }
    if(r.has_more && (!r.next_cursor || cursors.has(r.next_cursor))) throw new Error('Notionページネーション異常');
    cursor=r.has_more?r.next_cursor:null; if(cursor)cursors.add(cursor);
  } while(cursor);
  return rows;
}
// 数値の0と未入力(null)を区別し、型が不正なら停止する。
function nsNum(page,key) {
  const v=page.properties[key];
  if(!v || v.type!=='number' || (v.number!==null && !Number.isFinite(v.number))) throw new Error('Notion数値項目不一致: '+key);
  return v.number;
}
function nsTags(page) {
  const v=page.properties['セレクト'];
  if(!v || v.type!=='multi_select' || !Array.isArray(v.multi_select) || v.multi_select.some(x=>typeof x.name!=='string')) throw new Error('運動種類項目不一致');
  return [...new Set(v.multi_select.map(x=>x.name))];
}
// 有効値だけを合計・平均する。全件未入力なら空欄を返す。
function nsSum(values) { const n=values.filter(v=>v!==null); return n.length?n.reduce((a,b)=>a+b,0):''; }
function nsAvg(values) { const n=values.filter(v=>v!==null); return n.length?nsSum(n)/n.length:''; }
// 日付ごとに瞑想・運動を集約する。記録なしの日も1行作る。
function nsAggregate(from,until,med,ex) {
  const map=new Map();
  for(let d=from;d<until;d=nsShift(d,1)) map.set(d,{med:[],ex:[]});
  med.forEach(p=>map.get(nsKey(new Date(p.created_time))).med.push({time:nsNum(p,'時間（分）'),score:nsNum(p,'主体性')}));
  ex.forEach(p=>map.get(nsKey(new Date(p.created_time))).ex.push({time:nsNum(p,'総時間'),distance:nsNum(p,'距離'),score:nsNum(p,'苦10段階'),tags:nsTags(p)}));
  return [...map.entries()].map(([d,o])=>{
    const m=o.med.filter(p=>p.time!==null), x=o.ex;
    // 複数タグの時間を種目別に重複計上しない。総時間には1回だけ含める。
    const single=tag=>x.filter(p=>p.tags.length===1 && p.tags[0]===tag);
    const sumType=(tag,key)=>nsSum(single(tag).map(p=>p[key]));
    return [d,m.length,nsSum(m.map(p=>p.time)),nsAvg(m.map(p=>p.score)),x.length,nsSum(x.map(p=>p.time)),sumType('ランニング','distance'),sumType('ランニング','time'),sumType('ウォーキング','distance'),sumType('ウォーキング','time'),sumType('筋トレ','time'),sumType('ストレッチ','time'),nsAvg(x.map(p=>p.score)),[...new Set(x.flatMap(p=>p.tags))].join('、'),o.med.length-m.length,x.filter(p=>p.time===null).length];
  });
}

// 日付以外の行の値・書式は触らない。日付の重複や既存行の不整合は停止。
function nsExisting(sheet) {
  if(JSON.stringify(sheet.getRange(1,1,1,16).getValues()[0])!==JSON.stringify(NS.head)) throw new Error('Notion日次データのヘッダーが違います');
  const n=sheet.getLastRow()-1;
  const values=n>0?sheet.getRange(2,1,n,1).getValues().map(r=>r[0]):[];
  const rows=new Map();
  values.forEach((d,i)=>{
    if(typeof d!=='string' || !/^\d{4}-\d{2}-\d{2}$/.test(d) || rows.has(d) || (i>0 && d!==nsShift(values[i-1],1))) throw new Error('日付の重複・不連続・文字列形式異常: '+(i+2)+'行目');
    rows.set(d,i+2);
  });
  return {keys:values,rows:rows};
}
// 同じ日付の行を更新し、まだない日付は末尾に追加する。
function nsUpsert(sheet, rows) {
  const current=nsExisting(sheet); let next=sheet.getLastRow()+1;
  const last=current.keys[current.keys.length-1];
  const positions=rows.map(r=>{
    if(current.rows.has(r[0])) return current.rows.get(r[0]);
    if(last && r[0]<=last) throw new Error('過去行が欠けているため安全のため停止: '+r[0]);
    return next++;
  });
  if(positions.some((p,i)=>i>0 && p!==positions[i-1]+1)) throw new Error('書き込み範囲が不連続です');
  const first=positions[0], end=positions[positions.length-1];
  if(end>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),end-sheet.getMaxRows());
  // 日付列は文字列として保つ。空欄は setValues の空文字でクリアする。
  sheet.getRange(first,1,rows.length,1).setNumberFormat('@');
  sheet.getRange(first,1,rows.length,16).setValues(rows);
  SpreadsheetApp.flush();
  const read=sheet.getRange(first,1,rows.length,16).getValues();
  read.forEach((r,i)=>r.forEach((v,j)=>{const expected=rows[i][j]; if(typeof expected==='number'?typeof v!=='number'||Math.abs(v-expected)>1e-8:v!==expected) throw new Error('同期後の値照合失敗: '+(first+i)+'行 '+(j+1)+'列');}));
  nsExisting(sheet);
}

// 外部サービス・本番データに触れない単体テスト。
function testNotionSyncLogic() {
  const n=number=>({type:'number',number});
  const time='2026-12-25T15:00:00Z'; // 日本時間12/26 00:00
  const p=(props)=>({created_time:time,properties:props});
  const med=[p({'時間（分）':n(0),'主体性':n(8)}),p({'時間（分）':n(null),'主体性':n(9)})];
  const ex=[p({'総時間':n(30),'距離':n(5),'苦10段階':n(6),'セレクト':{type:'multi_select',multi_select:[{name:'ランニング'}]}}),p({'総時間':n(10),'距離':n(2),'苦10段階':n(8),'セレクト':{type:'multi_select',multi_select:[{name:'ウォーキング'},{name:'筋トレ'}]}})];
  const rows=nsAggregate('2026-12-26','2026-12-28',med,ex);
  const expected=[['2026-12-26',1,0,8,2,40,5,30,'','','','',7,'ランニング、ウォーキング、筋トレ',1,0],['2026-12-27',0,'','',0,'','','','','','','','','',0,0]];
  if(JSON.stringify(rows)!==JSON.stringify(expected)) throw new Error('単体テスト不一致');
  console.log('テスト成功: JST日付境界、0、欠損、複数タグ、記録なしを検証');
}
