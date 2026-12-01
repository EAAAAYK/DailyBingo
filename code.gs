function doGet(){setup_();var out;try{out=HtmlService.createHtmlOutputFromFile('Index')}catch(e){out=HtmlService.createHtmlOutputFromFile('index')}return out.setTitle('日課ビンゴ ＆ 青空文庫').addMetaTag('viewport','width=device-width, initial-scale=1');}
function setup_(){var props=PropertiesService.getScriptProperties(),id=props.getProperty('BINGO_SHEET_ID'),ss;if(id){ss=SpreadsheetApp.openById(id);ensureAuxSheets_(ss);return ss}ss=SpreadsheetApp.create('日課ビンゴの記録');var h=ss.getSheets()[0];h.setName('日々の記録');h.appendRow(['日付','状態データ']);var c=ss.insertSheet('設定');c.appendRow(['キー','値']);props.setProperty('BINGO_SHEET_ID',ss.getId());ensureAuxSheets_(ss);return ss;}
function getAppData(){
  var ss=setup_(),settingsSheet=ss.getSheetByName('設定'),settings={};
  if(settingsSheet.getLastRow()>1){
    var v=settingsSheet.getRange(2,2).getValue();
    if(v)try{settings=JSON.parse(v)}catch(e){}
    // フォールバック1: B2のJSONに日課が無い場合、設定シートのセルに縦に並んでいるタスクを読み取る
    if(!settings.tasks||!Array.isArray(settings.tasks)||settings.tasks.length<10){
      var rows=settingsSheet.getRange(2,1,settingsSheet.getLastRow()-1,2).getValues();
      var direct=[];
      for(var r=0;r<rows.length;r++){
        var val=String(rows[r][1]||rows[r][0]||'').trim();
        if(val&&val!=='state'&&val.indexOf('{')!==0){
          direct.push(val);
        }
      }
      if(direct.length>=10)settings.tasks=direct;
    }
  }
  var sh=ss.getSheetByName('日々の記録'),history={};
  if(sh.getLastRow()>1){
    sh.getRange(2,1,sh.getLastRow()-1,2).getValues().forEach(function(r){
      if(r[0]&&r[1]){try{var d=JSON.parse(r[1]);history[d.date]=d}catch(e){}}
    })
  }
  // フォールバック2: 設定に日課が無い場合、日々の記録の最新レコードのorderから自動補完
  if(!settings.tasks||!Array.isArray(settings.tasks)||settings.tasks.length<10){
    var histDates=Object.keys(history).sort();
    for(var i=histDates.length-1;i>=0;i--){
      var hItem=history[histDates[i]];
      if(hItem&&Array.isArray(hItem.order)&&hItem.order.length>=16){
        settings.tasks=hItem.order.slice();
        break;
      }
    }
  }
  var quotes=[],quoteError='' ;try{quotes=getDailyQuotes_(false)}catch(e){quoteError=String(e)}
  return {settings:settings,history:history,spreadsheetUrl:ss.getUrl(),quotes:quotes,quoteError:quoteError};
}
function saveAppData(payload){
  if(!payload||!payload.settings||!payload.today)throw new Error('保存データが不正です');
  if(!Array.isArray(payload.settings.tasks)||payload.settings.tasks.length<16)throw new Error('日課の項目数が不正です');
  var ss=setup_(),settings=ss.getSheetByName('設定');
  settings.getRange(2,1,1,2).setValues([['state',JSON.stringify(payload.settings)]]);
  var d=payload.today;
  if(!/^\d{4}-\d{2}-\d{2}$/.test(d.date)||!Array.isArray(d.order)||d.order.length<16||!Array.isArray(d.done))throw new Error('日別データが不正です');
  var sh=ss.getSheetByName('日々の記録'),last=sh.getLastRow(),byDate={};
  if(last>1)sh.getRange(2,1,last-1,2).getValues().forEach(function(r){if(!r[1])return;try{var old=JSON.parse(r[1]);if(old&&old.date)byDate[old.date]=old}catch(e){}});
  byDate[d.date]=d;
  var dates=Object.keys(byDate).sort();
  sh.clearContents();
  sh.getRange(1,1,1,2).setValues([['日付','状態データ']]);
  if(dates.length)sh.getRange(2,1,dates.length,2).setValues(dates.map(function(k){return [k,JSON.stringify(byDate[k])]}));
  rebuildReports_(ss);
  return {ok:true};
}
var AOZORA_CSV_URL='https://www.aozora.gr.jp/index_pages/list_person_all_extended_utf8.zip';
function getAozoraCatalog_(){var cache=CacheService.getScriptCache(),cached=cache.get('aozora_catalog_v1');if(cached){try{return JSON.parse(cached)}catch(e){}}var blob=UrlFetchApp.fetch(AOZORA_CSV_URL,{muteHttpExceptions:true}).getBlob();if(blob.getDataAsString().indexOf('<html')===0)throw new Error('青空文庫の作品一覧を読み込めません');var files=Utilities.unzip(blob),csvFile=files.filter(function(f){return /\.csv$/i.test(f.getName())})[0];if(!csvFile)throw new Error('青空文庫のCSV一覧が見つかりません');var rows=Utilities.parseCsv(csvFile.getDataAsString('UTF-8'));if(rows.length<2)throw new Error('青空文庫のCSV一覧が空です');var head=rows[0].map(function(x){return String(x).replace(/^\uFEFF/,'').trim()}),idx=function(n){return head.indexOf(n)},ix={authorId:idx('人物ID'),family:idx('姓'),given:idx('名'),title:idx('作品名'),workId:idx('作品ID'),role:idx('役割フラグ'),workCopyright:idx('作品著作権フラグ'),personCopyright:idx('人物著作権フラグ'),html:idx('XHTML/HTMLファイルURL'),htmlEncoding:idx('XHTML/HTMLファイル符号化方式'),card:idx('図書カードURL')};if(Object.keys(ix).some(function(k){return ix[k]<0}))throw new Error('青空文庫CSVの列名が想定と異なります');var byAuthor={};rows.slice(1).forEach(function(r){if(String(r[ix.role]).trim()!=='著者'||String(r[ix.workCopyright]).trim()!=='なし'||String(r[ix.personCopyright]).trim()!=='なし')return;var id=String(r[ix.authorId]).trim(),author=[String(r[ix.family]).trim(),String(r[ix.given]).trim()].filter(function(x){return x}).join(' '),title=String(r[ix.title]).trim(),url=String(r[ix.html]).trim(),charset=String(r[ix.htmlEncoding]).trim(),card=String(r[ix.card]).trim();if(!id||!author||!title||!url||!/^https?:/.test(url))return;var a=byAuthor[id]||(byAuthor[id]={id:id,author:author,works:[]});a.works.push({title:title,url:url,card:card,workId:String(r[ix.workId]).trim(),charset:charset})});var authors=Object.keys(byAuthor).map(function(id){var a=byAuthor[id],w=a.works[Math.floor(Math.random()*a.works.length)];return {author:a.author,title:w.title,url:w.url,charset:w.charset,card:w.card||'https://www.aozora.gr.jp/cards/'+('000000'+id).slice(-6)+'/card'+w.workId+'.html'}});authors=shuffle_(authors).slice(0,500);try{cache.put('aozora_catalog_v1',JSON.stringify(authors),21600)}catch(e){}return authors;}
function getDailyQuotes(force){return getDailyQuotes_(!!force)}
function getDailyQuotes_(force){var props=PropertiesService.getScriptProperties(),date=getAdjustedTodayString_(),cacheDate=props.getProperty('QUOTE_CACHE_DATE_V2'),cache=props.getProperty('QUOTE_CACHE_DATA_V2');if(!force&&cacheDate===date&&cache){try{return JSON.parse(cache)}catch(e){}}var catalog=shuffle_(getAozoraCatalog_()),quotes=[],authors={};for(var i=0;i<catalog.length&&quotes.length<3&&i<90;i++){var w=catalog[i];if(authors[w.author])continue;try{var res=UrlFetchApp.fetch(w.url,{muteHttpExceptions:true,followRedirects:true});if(res.getResponseCode()!==200)continue;var html=res.getContentText(/utf-?8/i.test(w.charset)?'UTF-8':(/euc/i.test(w.charset)?'EUC-JP':'Shift_JIS')),main=html.match(/<div[^>]*class=['\"]main_text['\"][^>]*>([\s\S]*?)<div[^>]*class=['\"]bibliographical_information['\"]/i),source=main?main[1]:html;source=source.replace(/<script[\s\S]*?<\/script>/gi,' ').replace(/<style[\s\S]*?<\/style>/gi,' ').replace(/<rt[^>]*>[\s\S]*?<\/rt>/gi,'').replace(/<rp[^>]*>[\s\S]*?<\/rp>/gi,'').replace(/<img[^>]*>/gi,' ').replace(/<br\s*\/?\s*>/gi,'\n').replace(/<\/(p|div|h[1-6])>/gi,'\n').replace(/<[^>]+>/g,' ').replace(/&nbsp;|&#160;/gi,' ').replace(/&quot;/gi,'\"').replace(/&amp;/gi,'&').replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,function(_,n){return String.fromCharCode(Number(n))}).replace(/&#x([0-9a-f]+);/gi,function(_,n){return String.fromCharCode(parseInt(n,16))}).replace(/［＃[^］]*］/g,'').replace(/[ \t　]+/g,' ').replace(/\n+/g,'\n');var candidates=source.split(/(?<=[。！？!?])/).map(function(s){return s.trim()}).filter(function(s){return s.length>=30&&s.length<=160&&s.indexOf(w.title)<0&&s.indexOf(w.author)<0});if(!candidates.length)continue;var text=candidates[Math.floor(Math.random()*candidates.length)];quotes.push({text:text,title:w.title,author:w.author,url:w.card,source:'青空文庫'});authors[w.author]=true}catch(e){console.error('Aozora fetch failed for '+w.title+': '+e)}}if(quotes.length<3)throw new Error('青空文庫から引用を3文取得できませんでした。時間をおいて再試行してください。');props.setProperty('QUOTE_CACHE_DATE_V2',date);props.setProperty('QUOTE_CACHE_DATA_V2',JSON.stringify(quotes));return quotes;}
function ensureAuxSheets_(ss){[['ポイント履歴',['日付','獲得合計','使用合計','累計獲得','累計使用','使用可能ポイント','交換内容']],['日別分析',['日付','達成率','達成数','登録項目数','ビンゴ列','獲得ポイント','使用ポイント','使用可能ポイント']],['項目別分析',['日課項目','達成日数','記録日数','達成率']]].forEach(function(x){var s=ss.getSheetByName(x[0]);if(!s){s=ss.insertSheet(x[0]);s.appendRow(x[1])}})}
function rebuildReports_(ss){ensureAuxSheets_(ss);var settingsSheet=ss.getSheetByName('設定'),settings={};if(settingsSheet.getLastRow()>1){var raw=settingsSheet.getRange(2,2).getValue();if(raw)try{settings=JSON.parse(raw)}catch(e){}}var sh=ss.getSheetByName('日々の記録'),days=[];if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,2).getValues().forEach(function(r){if(r[0]&&r[1])try{days.push(JSON.parse(r[1]))}catch(e){}});days.sort(function(a,b){return a.date.localeCompare(b.date)});var carry=Number(settings.carryPoints)||0,earnedTotal=carry,spentTotal=0,pointRows=[],dailyRows=[],items={};days.forEach(function(d){var order=Array.isArray(d.order)?d.order:[],done=Array.isArray(d.done)?d.done:[],earned=Number(d.points)||0,spent=Number(d.spent)||0,lines=Array.isArray(d.earned)?d.earned.length:0,red=(Array.isArray(d.redemptions)?d.redemptions:[]).map(function(x){return x.name+' ('+x.points+'pt)'}).join('、');earnedTotal+=earned;spentTotal+=spent;var balance=earnedTotal-spentTotal,rate=order.length?done.length/order.length:0;pointRows.push([d.date,earned,spent,earnedTotal,spentTotal,balance,red]);dailyRows.push([d.date,rate,done.length,order.length,lines,earned,spent,balance]);order.forEach(function(name,i){name=String(name);var x=items[name]||(items[name]={done:0,tracked:0});x.tracked++;if(done.indexOf(i)>=0)x.done++})});var ps=ss.getSheetByName('ポイント履歴'),ds=ss.getSheetByName('日別分析'),is=ss.getSheetByName('項目別分析');[[ps,['日付','獲得合計','使用合計','累計獲得','累計使用','使用可能ポイント','交換内容'],pointRows],[ds,['日付','達成率','達成数','登録項目数','ビンゴ列','獲得ポイント','使用ポイント','使用可能ポイント'],dailyRows],[is,['日課項目','達成日数','記録日数','達成率'],Object.keys(items).sort().map(function(k){var x=items[k];return [k,x.done,x.tracked,x.tracked?x.done/x.tracked:0]})]].forEach(function(x){var s=x[0];s.clearContents();s.getRange(1,1,1,x[1].length).setValues([x[1]]);if(x[2].length)s.getRange(2,1,x[2].length,x[1].length).setValues(x[2]);s.setFrozenRows(1);s.getRange(1,1,1,x[1].length).setFontWeight('bold');if(s.getLastRow()>1&&s.getName()==='日別分析')s.getRange(2,2,s.getLastRow()-1,1).setNumberFormat('0%');if(s.getLastRow()>1&&s.getName()==='項目別分析')s.getRange(2,4,s.getLastRow()-1,1).setNumberFormat('0%')});refreshChart_(ds,ds.getRange(1,1,Math.max(2,ds.getLastRow()),2),Charts.ChartType.LINE,'日別達成率',2,10);refreshChart_(ps,ps.getRange(1,1,Math.max(2,ps.getLastRow()),6),Charts.ChartType.LINE,'累計獲得・使用・使用可能ポイント',2,10);refreshChart_(is,is.getRange(1,1,Math.max(2,is.getLastRow()),4),Charts.ChartType.BAR,'日課項目別達成率',2,7)}
function refreshChart_(sheet,range,type,title,row,col){sheet.getCharts().forEach(function(c){sheet.removeChart(c)});if(sheet.getLastRow()<2)return;var builder=sheet.newChart().setChartType(type).addRange(range).setPosition(row,col,0,0).setOption('title',title).setOption('legend',{position:'none'});sheet.insertChart(builder.build())}function shuffle_(a){var x=a.slice();for(var i=x.length-1;i>0;i--){var j=Math.floor(Math.random()*(i+1));var t=x[i];x[i]=x[j];x[j]=t}return x;}
/**
 * 現在の日付（文字列: yyyy-MM-dd）を取得する
 * ※ 朝4時前（00:00〜03:59）は「前日」として扱います
 */
function getAdjustedTodayString_() {
  var now = new Date();
  // 現在時刻から4時間引いた日時で計算
  var offsetDate = new Date(now.getTime() - (4 * 60 * 60 * 1000));
  return Utilities.formatDate(offsetDate, 'Asia/Tokyo', 'yyyy-MM-dd');
}

