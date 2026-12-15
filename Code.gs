// Set Script Properties: SHEET_ID and ACCESS_KEY (a long random secret).
function doPost(e) {
  const out = x => ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
  let lock;
  try {
    const p=JSON.parse(e.postData.contents), props=PropertiesService.getScriptProperties();
    if(!props.getProperty('ACCESS_KEY') || p.key!==props.getProperty('ACCESS_KEY')) return out({ok:false,error:'Unauthorized'});
    lock=LockService.getScriptLock(); lock.waitLock(15000);
    const ss=SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
    const sh=ss.getSheetByName('Expenses')||ss.insertSheet('Expenses');
    const headers=['id','date','vendor','category','amount','currency','rate','lkr','notes'];
    if(!sh.getLastRow()) {sh.appendRow(headers);sh.setFrozenRows(1);sh.getRange('B:B').setNumberFormat('@');}
    if(p.action==='list') {const rows=sh.getDataRange().getValues().slice(1).filter(r=>r[0]);return out({ok:true,records:rows.map(r=>Object.fromEntries(headers.map((h,i)=>[h,r[i] instanceof Date?Utilities.formatDate(r[i],ss.getSpreadsheetTimeZone(),'yyyy-MM-dd'):r[i]])))});}
    if(p.action!=='add')throw Error('Unknown action');
    const r=p.record, cats=['Domain & Hosting','AI & Software','Marketing','Development','Operations','Other'];
    if(!r||!/^[-\w]{36}$/.test(r.id)||!/^\d{4}-\d{2}-\d{2}$/.test(r.date)||!r.vendor||!cats.includes(r.category)||!['LKR','USD','JPY','EUR','GBP'].includes(r.currency)||!Number.isFinite(r.amount)||r.amount<=0||!Number.isFinite(r.rate)||r.rate<=0||(r.currency==='LKR'&&r.rate!==1))throw Error('Invalid expense');
    if(sh.getLastRow()>1&&sh.getRange(2,1,sh.getLastRow()-1,1).createTextFinder(r.id).matchEntireCell(true).findNext())return out({ok:true});
    const safe=v=>{let s=String(v||'').slice(0,500);return /^[\s]*[=+\-@]/.test(s)?"'"+s:s};
    sh.appendRow([r.id,r.date,safe(r.vendor),r.category,r.amount,r.currency,r.rate,Math.round(r.amount*r.rate*100)/100,safe(r.notes)]);SpreadsheetApp.flush();return out({ok:true});
  }catch(err){return out({ok:false,error:'Request failed. Check configuration and expense fields.'});}finally{if(lock&&lock.hasLock())lock.releaseLock();}
}
