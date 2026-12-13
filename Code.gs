/* قرار ۷۲ ساعته — Code.gs (Google Apps Script، متصل به همین شیت) */
var SH={S:"تنظیمات",R:"ثبت‌نام‌ها",V:"رزروها",N:"اعلان‌ها",D:"خلاصه"};
var HEAD={R:["کد پیگیری","زمان ثبت","کد ملی","نام","نام خانوادگی","پایه","مدرسه","معدل سال قبل","موبایل ولی","موبایل دانش‌آموز","ایمیل","آدرس","نکتهٔ پزشکی","مبلغ مورد انتظار (ریال)","کد تخفیف","شمارهٔ مرجع فیش","رضایت‌نامه","فیش","وضعیت","اعلان بانک","یادداشت","زمان رزرو"],V:["شناسه","کد ملی","تا","زمان رزرو","ثبت‌شده"],N:["پیگیری بانک","مبلغ (ریال)","زمان","متن","مصرف‌شده برای کد"]};
var OKST={"پرداخت‌شده":1,"تأیید دستی":1};
/* ---------- توابع خالص (قابل تست) ---------- */
function fixFa_(s){return String(s==null?"":s).replace(/[۰-۹]/g,function(d){return"۰۱۲۳۴۵۶۷۸۹".indexOf(d)}).replace(/[٠-٩]/g,function(d){return"٠١٢٣٤٥٦٧٨٩".indexOf(d)})}
function normName_(s){return String(s||"").replace(/ي/g,"ی").replace(/ك/g,"ک").replace(/\u200c/g," ").replace(/\s+/g," ").trim()}
function nidOk_(c){return /^\d{10}$/.test(fixFa_(c).trim())}
function pctLeft_(cap,used){return Math.max(0,Math.min(100,Math.ceil((cap-used)/cap*100)))}
/* هر اعلان واریز به قدیمی‌ترین ثبت در انتظارِ هم‌مبلغ می‌خورد (FIFO)؛ هر اعلان فقط یک‌بار */
function matchPure_(pending,notifs){var used={},out=[],P=pending.slice().sort(function(a,b){return a.sub-b.sub}),N=notifs.slice().sort(function(a,b){return a.t-b.t});
N.forEach(function(n){for(var k=0;k<P.length;k++){var p=P[k];if(!used[p.i]&&p.expected==n.amount&&n.t>=p.rt-180000&&n.t<=p.sub+300000){used[p.i]=1;out.push({p:p.i,n:n.i});break}}});return out}
/* ---------- ابزارها ---------- */
function ss_(){return SpreadsheetApp.getActiveSpreadsheet()}
function sh_(n){return ss_().getSheetByName(n)}
function J_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function set_(){var v=sh_(SH.S).getDataRange().getValues(),o={};v.forEach(function(r){if(r[0])o[r[0]]=r[1]});return o}
function usedCount_(){var n=0,now=Date.now(),R=sh_(SH.R).getDataRange().getValues(),V=sh_(SH.V).getDataRange().getValues(),i;
for(i=1;i<R.length;i++)if(R[i][18]!=="لغو"&&R[i][18]!=="رد")n++;return n}
function cfg_(){var s=set_(),cap=+s.CAPACITY,used=usedCount_(),pct=pctLeft_(cap,used),now=Date.now(),close=new Date(s.CLOSE).getTime(),ext=(+s.EXTEND_DAYS||0)*864e5,text=s.CLOSE_TEXT;
if(!(+s.PRICE_TOMAN>0)||!s.CARD)return{ok:0,error:"setup"};if(now>close&&pct>0&&now<close+ext){close+=ext;text=s.CLOSE_TEXT_EXT||text}
return{ok:1,price:+s.PRICE_TOMAN,pct:pct,closed:s.CLOSED==="بله",open:new Date(s.OPEN).getTime(),close:close,closeText:text,card:s.CARD,cardName:s.CARD_NAME,support:s.SUPPORT,mosque:s.MOSQUE,mapUrl:s.MAP_URL||"",channels:JSON.parse(s.CHANNELS||"[]")}}
function isOpen_(c){var n=Date.now();return c.ok&&n>=c.open&&n<c.close&&c.pct>0&&!c.closed}
function codeOff_(s,code){var m={};try{m=JSON.parse(s.CODES||"{}")}catch(e){}var k=String(code||"").trim().toUpperCase();return m[k]?+m[k]:0}
function mail_(key,subj,body,gap){var p=PropertiesService.getScriptProperties(),l=+p.getProperty("al_"+key)||0;if(Date.now()-l<gap)return;p.setProperty("al_"+key,String(Date.now()));try{MailApp.sendEmail(set_().ADMIN_EMAIL,subj,body)}catch(e){}}
function folder_(){var fid=set_().FOLDER_ID;if(fid)try{return DriveApp.getFolderById(String(fid).trim())}catch(e){}var p=PropertiesService.getScriptProperties(),id=p.getProperty("folder");if(id)try{return DriveApp.getFolderById(id)}catch(e){}var f=DriveApp.createFolder("اعتکاف قرار ۷۲ ساعته — فایل‌ها");p.setProperty("folder",f.getId());return f}
function stFolder_(n){return folder_().createFolder(n)}
function img_(d,name,fo){var m=/^data:(image\/[a-z+]+);base64,(.+)$/.exec(d||"");if(!m||m[2].length>3e6)throw new Error("bad image");return fo.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]),m[1],name+".jpg")).getUrl()}
/* ---------- نقطهٔ ورود ---------- */
function doGet(e){try{var ca=CacheService.getScriptCache(),h=ca.get("cfg");if(!h){h=JSON.stringify(cfg_());ca.put("cfg",h,15)}return ContentService.createTextOutput(h).setMimeType(ContentService.MimeType.JSON)}catch(x){mail_("err","خطا در سامانهٔ اعتکاف",String(x.stack||x),3e5);return J_({ok:0})}}
function doPost(e){var lock=LockService.getScriptLock();try{var d=JSON.parse(e.postData.contents);lock.waitLock(25000);var r;
switch(d.action){case"reserve":r=reserve_(d);break;case"code":r={ok:1,off:codeOff_(set_(),d.code)};r.ok=r.off>0?1:0;break;case"submit":r=submit_(d);break;case"status":r=status_(d);break;case"notify":r=notify_(d);break;case"hb":if(d.secret!==set_().BOT_SECRET)r={ok:0};else{PropertiesService.getScriptProperties().setProperty("hb",String(Date.now()));r={ok:1}}break;default:r={ok:0}}
return J_(r)}catch(x){mail_("err","خطا در سامانهٔ اعتکاف",String(x.stack||x),3e5);return J_({ok:0,error:"server"})}finally{try{lock.releaseLock()}catch(y){}}}
/* ---------- عملیات ---------- */
function reserve_(d){var s=set_(),c=cfg_(),nid=fixFa_(d.nid).trim();if(!isOpen_(c))return{ok:0,error:c.pct<=0?"full":"closed"};if(!nidOk_(nid))return{ok:0,error:"nid"};
var R=sh_(SH.R).getDataRange().getValues(),V=sh_(SH.V),vv=V.getDataRange().getValues(),now=Date.now(),i;
for(i=1;i<R.length;i++)if(String(R[i][2])===nid&&R[i][18]!=="لغو"&&R[i][18]!=="رد")return{ok:0,error:"dup"};
for(i=1;i<vv.length;i++)if(String(vv[i][1])===nid&&!vv[i][4]&&+vv[i][2]>now)return{ok:1,rid:vv[i][0],until:+vv[i][2]};
var until=now+7*864e5,rid=Utilities.getUuid().slice(0,8);V.appendRow([rid,"'"+nid,until,now,""]);CacheService.getScriptCache().remove("cfg");return{ok:1,rid:rid,until:until}}
function submit_(d){var s=set_(),V=sh_(SH.V),vv=V.getDataRange().getValues(),R=sh_(SH.R),rr=R.getDataRange().getValues(),now=Date.now(),nid=fixFa_(d.nid).trim(),ref=fixFa_(d.ref).trim(),i,vi=-1;
for(i=1;i<vv.length;i++)if(vv[i][0]===d.rid&&String(vv[i][1])===nid&&!vv[i][4])vi=i;if(vi<0||+vv[vi][2]<now)return{ok:0,error:"expired"};
if(!nidOk_(nid)||!normName_(d.fn)||!normName_(d.ln)||!/^09\d{9}$/.test(fixFa_(d.p1))||!d.consent||!d.receipt)return{ok:0,error:"invalid"};
for(i=1;i<rr.length;i++){if(String(rr[i][2])===nid&&rr[i][18]!=="لغو"&&rr[i][18]!=="رد")return{ok:0,error:"dup"}}
var off=codeOff_(s,d.code),exp=Math.max(0,(+s.PRICE_TOMAN-off))*10,code,ex={};rr.forEach(function(r){ex[r[0]]=1});do{code=String(100000+Math.floor(Math.random()*9e5))}while(ex[code]);
var fo=stFolder_(normName_(d.fn)+" "+normName_(d.ln)+" - "+code),cu=img_(d.consent,"رضایت‌نامه",fo),ru=img_(d.receipt,"فیش واریزی",fo);CacheService.getScriptCache().remove("cfg");
R.appendRow([code,new Date(),"'"+nid,normName_(d.fn),normName_(d.ln),d.gr,normName_(d.sc),normName_(d.gpa),"'"+fixFa_(d.p1),"'"+fixFa_(d.p2||""),d.em||"",normName_(d.ad),normName_(d.md||""),exp,off?String(d.code).toUpperCase():"","",cu,ru,"در انتظار تأیید","",fo.getUrl(),+vv[vi][3]]);
V.getRange(vi+1,5).setValue(1);reconcile_();return{ok:1,code:code}}
function status_(d){var R=sh_(SH.R).getDataRange().getValues(),i;for(i=1;i<R.length;i++)if(String(R[i][0])===String(d.code))return{ok:1,status:OKST[R[i][18]]?"paid":R[i][18]==="رد"?"rejected":"pending"};return{ok:0}}
function notify_(d){var s=set_();if(d.secret!==s.BOT_SECRET)return{ok:0,error:"auth"};var N=sh_(SH.N),nn=N.getDataRange().getValues(),key=d.tracking+"|"+d.time,i;
for(i=1;i<nn.length;i++)if(nn[i][0]+"|"+nn[i][2]===key)return{ok:1,dup:1};N.appendRow([String(d.tracking),+d.amount,d.time,String(d.raw||"").slice(0,300),""]);reconcile_();return{ok:1}}
function reconcile_(){var R=sh_(SH.R),N=sh_(SH.N),rr=R.getDataRange().getValues(),nn=N.getDataRange().getValues(),P=[],M=[],i;
for(i=1;i<rr.length;i++)if(rr[i][18]==="در انتظار تأیید")P.push({i:i,expected:+rr[i][13],rt:+rr[i][21],sub:new Date(rr[i][1]).getTime()});
for(i=1;i<nn.length;i++)if(!nn[i][4])M.push({i:i,amount:+nn[i][1],t:new Date(nn[i][2]).getTime()});
matchPure_(P,M).forEach(function(m){R.getRange(m.p+1,19).setValue("پرداخت‌شده");R.getRange(m.p+1,20).setValue(nn[m.n][0]);N.getRange(m.n+1,5).setValue(rr[m.p][0])})}
/* ---------- زمان‌بندها و هشدار ---------- */
function tick1_(){var l=LockService.getScriptLock();l.waitLock(25000);try{reconcile_()}catch(x){mail_("err","خطا در سامانهٔ اعتکاف",String(x.stack||x),3e5)}finally{l.releaseLock()}}
function tick5_(){try{var p=PropertiesService.getScriptProperties(),R=sh_(SH.R).getDataRange().getValues(),now=Date.now(),stuck=0,fresh=0,last=+p.getProperty("digest")||now,i,hb=+p.getProperty("hb")||0;
for(i=1;i<R.length;i++){if(R[i][18]==="در انتظار تأیید"&&now-new Date(R[i][1]).getTime()>9e5)stuck++;if(new Date(R[i][1]).getTime()>last)fresh++}
if(stuck)mail_("stuck","ثبت‌نام در انتظار بیش از ۱۵ دقیقه","تعداد: "+stuck+" — شیت «ثبت‌نام‌ها» را ببینید و دستی تأیید کنید.",18e5);
if(hb&&now-hb>3e5)mail_("hb","ربات بررسی پرداخت پاسخ نمی‌دهد","آخرین علامت حیات: "+new Date(hb),18e5);
if(now-last>=72e5){if(fresh)MailApp.sendEmail(set_().ADMIN_EMAIL,"گزارش اعتکاف","ثبت‌نام جدید در ۲ ساعت گذشته: "+fresh);p.setProperty("digest",String(now))}else if(!p.getProperty("digest"))p.setProperty("digest",String(now))}catch(x){mail_("err","خطا در سامانهٔ اعتکاف",String(x.stack||x),3e5)}}
function setupTriggers(){ScriptApp.getProjectTriggers().forEach(function(t){ScriptApp.deleteTrigger(t)});ScriptApp.newTrigger("tick1_").timeBased().everyMinutes(1).create();ScriptApp.newTrigger("tick5_").timeBased().everyMinutes(5).create()}
/* ---------- نصب اولیه: یک‌بار اجرا کنید ---------- */
function setup(){var b=ss_(),mk=function(n,h){var s=b.getSheetByName(n)||b.insertSheet(n);if(h&&s.getLastRow()==0){s.appendRow(h);s.setFrozenRows(1)}return s};
var S=mk(SH.S);if(S.getLastRow()==0)S.getRange(1,1,19,2).setValues([["PRICE_TOMAN",""],["CAPACITY",110],["OPEN","2026-12-08T00:00:00+03:30"],["CLOSE","2026-12-15T23:59:59+03:30"],["EXTEND_DAYS",2],["CLOSE_TEXT","۲۴ آذر، ساعت ۲۴"],["CLOSE_TEXT_EXT","۲۶ آذر، ساعت ۲۴"],["RESERVE_MIN",20],["CARD",""],["CARD_NAME",""],["SUPPORT",""],["MOSQUE","مسجد ائمهٔ اطهار"],["MAP_URL","https://nshn.ir/e7_bv_II0xzUrQ"],["CHANNELS",'[{"n":"تلگرام","u":"https://t.me/etekaf_aemeathar"},{"n":"بله","u":"https://ble.ir/join/HiboA3XUos"},{"n":"ایتا","u":"https://eitaa.com/etekaf_aemeathar"}]'],["CODES",'{"CODE1":0}'],["ADMIN_EMAIL",""],["CLOSED","خیر"],["FOLDER_ID",""],["BOT_SECRET",Utilities.getUuid()]]);
mk(SH.R,HEAD.R);mk(SH.V,HEAD.V);mk(SH.N,HEAD.N);var D=mk(SH.D);D.clear();
D.getRange(1,1,5,2).setFormulas([["پرداخت‌شده","=COUNTIF('ثبت‌نام‌ها'!S:S,\"پرداخت‌شده\")+COUNTIF('ثبت‌نام‌ها'!S:S,\"تأیید دستی\")"],["در انتظار تأیید","=COUNTIF('ثبت‌نام‌ها'!S:S,\"در انتظار تأیید\")"],["کل ثبت‌شده","=COUNTA('ثبت‌نام‌ها'!A:A)-1"],["اعلان‌های بدون مصرف","=COUNTIF('اعلان‌ها'!E:E,\"\")-1"],["ظرفیت","=INDEX('تنظیمات'!B:B,MATCH(\"CAPACITY\",'تنظیمات'!A:A,0))"]]);
var R=b.getSheetByName(SH.R);R.getRange("S2:S").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["در انتظار تأیید","پرداخت‌شده","تأیید دستی","رد","لغو"],true).build())}
