var CH=40000;
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function res_(o){o.v=3;return out_(o)}
function load_(ss){var sh=ss.getSheetByName('State');if(!sh||sh.getLastRow()<1)return null;return JSON.parse(sh.getRange(1,1,sh.getLastRow(),1).getValues().map(function(r){return r[0]}).join(''))}
function table_(ss,name,head,rows){var sh=ss.getSheetByName(name)||ss.insertSheet(name);sh.clear();sh.getRange(1,1,1,head.length).setValues([head]).setFontWeight('bold');if(rows.length)sh.getRange(2,1,rows.length,head.length).setValues(rows);sh.setFrozenRows(1)}
function doGet(){return out_(load_(SpreadsheetApp.getActiveSpreadsheet())||{})}
function doPost(e){
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var ss=SpreadsheetApp.getActiveSpreadsheet(),inc=JSON.parse(e.postData.contents),cur=load_(ss);
    var n_=function(z){return ((z&&z.courses)||[]).length+((z&&z.archive)||[]).length};
    if(cur&&n_(cur)>0&&n_(inc)===0)return res_({ok:false,reason:'refused to overwrite with empty data'});
    var st=ss.getSheetByName('State')||ss.insertSheet('State');st.clear();
    var s=JSON.stringify(inc),rows=[];for(var i=0;i<s.length;i+=CH)rows.push([s.substr(i,CH)]);
    st.getRange(1,1,rows.length,1).setValues(rows);
    var a=[],x=[],sum=[],
      sems=[{name:(inc.sem&&inc.sem.name)||'Semester 1',courses:inc.courses||[]}].concat((inc.archive||[]).map(function(z){return {name:z.name||'',courses:z.courses||[]}}));
    sems.forEach(function(S){(S.courses||[]).forEach(function(c){
      var p=0,k=0,cn=0,pts=0;
      (c.records||[]).forEach(function(r){a.push([S.name,c.name,c.code,r.date,r.day,r.time,r.status]);if(r.status==='present')p++;else if(r.status==='skipped')k++;else cn++});
      (c.exams||[]).forEach(function(q){var w=parseFloat(q.weight)||0,sc=parseFloat(q.score),mx=parseFloat(q.max);if(w>0&&!isNaN(sc)&&mx>0)pts+=w*sc/mx;x.push([S.name,c.name,c.code,q.title,q.date,q.time||'',q.room||'',q.weight||'',q.score===undefined?'':q.score,q.max||''])});
      var h=p+k;sum.push([S.name,c.name,c.code,p,k,cn,h?Math.round(p/h*1000)/10:'',c.target||75,Math.round(pts*10)/10]);
    })});
    table_(ss,'Attendance',['Semester','Course','Course No','Date','Day','Time','Status'],a);
    table_(ss,'Exams',['Semester','Course','Course No','Exam','Date','Time','Venue','Weight %','Score','Out of'],x);
    table_(ss,'Summary',['Semester','Course','Course No','Present','Skipped','Cancelled','Attendance %','Target %','Score so far (of 100)'],sum);
    var bk=ss.getSheetByName('Backups')||ss.insertSheet('Backups'),label='Backup '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd'),row=[label];
    for(var j=0;j<s.length;j+=CH)row.push(s.substr(j,CH));
    var lr=bk.getLastRow();
    if(lr>0&&bk.getRange(lr,1).getValue()===label){bk.getRange(lr,1,1,bk.getMaxColumns()).clearContent();bk.getRange(lr,1,1,row.length).setValues([row])}else bk.appendRow(row);
    if(bk.getLastRow()>30)bk.deleteRows(1,bk.getLastRow()-30);
    return res_({ok:true});
  }finally{lock.releaseLock()}
}
