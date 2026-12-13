var CH=40000;
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function total_(s){var n=0;(s.courses||[]).forEach(function(c){n+=(c.records||[]).length+(c.exams||[]).length});return n}
function load_(ss){var sh=ss.getSheetByName('State');if(!sh||sh.getLastRow()<1)return null;return JSON.parse(sh.getRange(1,1,sh.getLastRow(),1).getValues().map(function(r){return r[0]}).join(''))}
function table_(ss,name,head,rows){var sh=ss.getSheetByName(name)||ss.insertSheet(name);sh.clear();sh.getRange(1,1,1,head.length).setValues([head]).setFontWeight('bold');if(rows.length)sh.getRange(2,1,rows.length,head.length).setValues(rows);sh.setFrozenRows(1)}
function doGet(){return out_(load_(SpreadsheetApp.getActiveSpreadsheet())||{})}
function doPost(e){
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var ss=SpreadsheetApp.getActiveSpreadsheet(),inc=JSON.parse(e.postData.contents),cur=load_(ss);
    var n_=function(z){return ((z&&z.courses)||[]).length+((z&&z.archive)||[]).length};
    if(cur&&n_(cur)>0&&n_(inc)===0)return out_({ok:false,reason:'refused to overwrite with empty data'});
    var st=ss.getSheetByName('State')||ss.insertSheet('State');st.clear();
    var s=JSON.stringify(inc),rows=[];for(var i=0;i<s.length;i+=CH)rows.push([s.substr(i,CH)]);
    st.getRange(1,1,rows.length,1).setValues(rows);
    var a=[],x=[],sum=[],ar=[];
    (inc.courses||[]).forEach(function(c){
      var p=0,k=0,cn=0,pts=0;
      (c.records||[]).forEach(function(r){a.push([c.name,c.code,r.date,r.day,r.time,r.status]);if(r.status==='present')p++;else if(r.status==='skipped')k++;else cn++});
      (c.exams||[]).forEach(function(q){var w=parseFloat(q.weight)||0,sc=parseFloat(q.score),mx=parseFloat(q.max);if(w>0&&!isNaN(sc)&&mx>0)pts+=w*sc/mx;x.push([c.name,c.code,q.title,q.date,q.time||'',q.room||'',q.weight||'',q.score===undefined?'':q.score,q.max||''])});
      var h=p+k;sum.push([c.name,c.code,p,k,cn,h?Math.round(p/h*1000)/10:'',c.target||75,Math.round(pts*10)/10]);
    });
    (inc.archive||[]).forEach(function(z){(z.courses||[]).forEach(function(c){var p=0,k=0,cn=0;(c.records||[]).forEach(function(r){if(r.status==='present')p++;else if(r.status==='skipped')k++;else cn++});var h=p+k;ar.push([z.name,z.ended||'',c.name,c.code,p,k,cn,h?Math.round(p/h*1000)/10:'',(c.exams||[]).length])})});
    table_(ss,'Attendance',['Course','Course No','Date','Day','Time','Status'],a);
    table_(ss,'Exams',['Course','Course No','Exam','Date','Time','Venue','Weight %','Score','Out of'],x);
    table_(ss,'Archive',['Semester','Ended','Course','Course No','Present','Skipped','Cancelled','Attendance %','Exams'],ar);
    table_(ss,'Summary',['Course','Course No','Present','Skipped','Cancelled','Attendance %','Target %','Score so far (of 100)'],sum);
    var bk=ss.getSheetByName('Backups')||ss.insertSheet('Backups'),label='Backup '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');
    if(bk.getLastRow()<1||bk.getRange(bk.getLastRow(),1).getValue()!==label){var row=[label];for(var j=0;j<s.length;j+=CH)row.push(s.substr(j,CH));bk.appendRow(row)}
    return out_({ok:true});
  }finally{lock.releaseLock()}
}
