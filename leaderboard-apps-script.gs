// Well Done! shared leaderboard. Standalone Apps Script; it creates its own Sheet, deploy as Web app
// (Execute as: Me, Who has access: Anyone). Stores name, lab, score only. No emails.
var MAX_SCORE = 5000000;
function ss_(){var p=PropertiesService.getScriptProperties();var id=p.getProperty('SSID');if(id)return SpreadsheetApp.openById(id);var s=SpreadsheetApp.create('Well Done leaderboard');p.setProperty('SSID',s.getId());return s}
function sheet_(n, head){var ss=ss_();var s=ss.getSheetByName(n);if(!s){s=ss.insertSheet(n);s.appendRow(head)}return s}
function doPost(e){
  var lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    var b=JSON.parse(e.postData.contents);
    var kind=b.kind==='daily'?'daily':'all';
    var uid=String(b.uid||'').slice(0,40), name=String(b.name||'').slice(0,16), org=String(b.org||'').slice(0,24);
    var score=Number(b.score), date='d'+String(b.date||'').slice(0,10);
    if(!uid||name.length<2||!(score>0)||score>MAX_SCORE||score!==Math.floor(score))return out_({ok:false});
    var s=kind==='all'?sheet_('scores',['uid','name','org','score','ts']):sheet_('daily',['uid','name','org','score','date','ts']);
    var rows=s.getDataRange().getValues();
    for(var i=1;i<rows.length;i++){
      if(rows[i][0]===uid&&(kind==='all'||String(rows[i][4])===date)){
        if(score>rows[i][3]){s.getRange(i+1,1,1,kind==='all'?5:6).setValues([kind==='all'?[uid,name,org,score,new Date()]:[uid,name,org,score,date,new Date()]])}
        else if(rows[i][1]!==name){s.getRange(i+1,2,1,2).setValues([[name,org]])}
        return out_({ok:true});
      }
    }
    s.appendRow(kind==='all'?[uid,name,org,score,new Date()]:[uid,name,org,score,date,new Date()]);
    return out_({ok:true});
  }catch(err){return out_({ok:false})}finally{lock.releaseLock()}
}
function doGet(e){
  var date='d'+String((e.parameter&&e.parameter.date)||'');
  function top(s,filter){var r=s.getDataRange().getValues().slice(1).filter(filter).map(function(x){return{uid:x[0],name:x[1],org:x[2],score:x[3],date:String(x[4]).slice(1)}});r.sort(function(a,b){return b.score-a.score});return r.slice(0,10)}
  var all=top(sheet_('scores',['uid','name','org','score','ts']),function(){return true});
  var daily=top(sheet_('daily',['uid','name','org','score','date','ts']),function(x){return String(x[4])===date});
  return out_({all:all,daily:daily});
}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
