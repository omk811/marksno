// Install in a SEPARATE standalone Apps Script project. Deploy: execute as me, access ONLY MYSELF.
const TERMS_=['الورقة1','الفصل الدراسي الثاني'];
const TOOLS_=[{col:3,label:'العرض الشفوي',max:10},{col:4,label:'الواجب المنزلي',max:5},{col:5,label:'التسميع',max:5},{col:6,label:'الاختبار القصير الأول',max:15},{col:7,label:'الاختبار القصير الثاني',max:15},{col:8,label:'التعبير الكتابي',max:10},{col:10,label:'الامتحان النهائي',max:40}];
function owner_(){
 const p=PropertiesService.getScriptProperties(),email=String(Session.getActiveUser().getEmail()||'').toLowerCase(),owner=String(p.getProperty('OWNER_EMAIL')||'').toLowerCase();
 if(!email||!owner||email!==owner)throw Error('غير مصرح بالدخول');
 return {email,ss:SpreadsheetApp.openById(p.getProperty('SHEET_ID'))};
}
function doGet(){owner_();return HtmlService.createHtmlOutputFromFile('Teacher').setTitle('لوحة المعلم | بوابة النتائج').addMetaTag('viewport','width=device-width, initial-scale=1, viewport-fit=cover');}

function teacherLogin(password){
 owner_();
 const p=PropertiesService.getScriptProperties(),secret=p.getProperty('TEACHER_PASSWORD');
 if(!secret||secret.length<12)throw Error('لم يتم ضبط رمز المعلم في خصائص السكريبت');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
 const now=Date.now();let a=JSON.parse(p.getProperty('TEACHER_ATTEMPTS')||'{}');
 if(a.until>now)throw Error('تم حظر المحاولات مؤقتا');
 if(!a.start||now-a.start>=900000)a={start:now,n:0};
 const hash=v=>Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v,Utilities.Charset.UTF_8);
 const x=hash(String(password||'')),y=hash(secret);let diff=0;for(let i=0;i<x.length;i++)diff|=x[i]^y[i];
 if(diff){a.n++;if(a.n>=5)a.until=now+900000;p.setProperty('TEACHER_ATTEMPTS',JSON.stringify(a));throw Error('رمز غير صحيح');}
 p.deleteProperty('TEACHER_ATTEMPTS');
 const token=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
 CacheService.getUserCache().put('teacher:'+token,'1',1800);
 return token;
 }finally{lock.releaseLock();}
}
function requireSession_(token){
 const o=owner_();
 if(typeof token!=='string'||! /^[a-f0-9]{64}$/.test(token))throw Error('SESSION_EXPIRED');
 const c=CacheService.getUserCache(),key='teacher:'+token;
 if(c.get(key)!=='1')throw Error('SESSION_EXPIRED');
 c.put(key,'1',1800);return o;
}
function teacherLogout(token){owner_();if(typeof token==='string'&&/^[a-f0-9]{64}$/.test(token))CacheService.getUserCache().remove('teacher:'+token);return true;}

function grade_(raw,display,max){
 if(typeof raw==='number'&&Number.isFinite(raw)&&raw>=0&&raw<=max)return raw;
 const t=String(display||'').trim().replace(/[٠-٩۰-۹]/g,c=>String(c.charCodeAt(0)-(c.charCodeAt(0)<1776?1632:1776))).replace(/[٫,،]/g,'.');
 if(!/^\d+(?:\.\d+)?$/.test(t))return null;
 const n=Number(t);return Number.isFinite(n)&&n>=0&&n<=max?n:null;
}
function readTerm_(s){
 if(!s)throw Error('ورقة الدرجات غير موجودة');
 const n=s.getLastRow()-1;if(n<1)return [];
 const range=s.getRange(2,1,n,11),raw=range.getValues(),d=range.getDisplayValues(),seen=new Set();
 return d.map((r,i)=>{
 const code=r[0].trim(),name=r[1].trim();if(!code||!name)return null;
 if(!/^[123]\d{2}$/.test(code)||seen.has(code))throw Error('كود غير صالح أو مكرر في '+s.getName());
 seen.add(code);
 const grades=TOOLS_.map(t=>grade_(raw[i][t.col-1],r[t.col-1],t.max));
 const total=grades.every(v=>v!==null)?grades.reduce((a,b)=>a+b,0):null;
 return {code,name,grades,display:TOOLS_.map(t=>r[t.col-1]),total,invalid:TOOLS_.map((t,j)=>grades[j]===null&&!!r[t.col-1]&&!/^[-—]$/.test(r[t.col-1]))};
 }).filter(Boolean);
}
function listStudents(token){
 const {ss}=requireSession_(token),a=readTerm_(ss.getSheetByName(TERMS_[0])),b=readTerm_(ss.getSheetByName(TERMS_[1])),map=new Map(b.map(x=>[x.code,x]));
 return {tools:TOOLS_,students:a.map(x=>{const y=map.get(x.code)||null;const annual=x.total!==null&&y&&y.total!==null?(x.total+y.total)/2:null;return {code:x.code,name:x.name,first:x,second:y,annual,critical1:x.total!==null&&x.total>=47&&x.total<50,criticalAnnual:annual!==null&&annual>=48&&annual<50};})};
}
function saveGrade(token,change){
 const {ss,email}=requireSession_(token),lock=LockService.getScriptLock();
 if(!lock.tryLock(10000))throw Error('الخدمة مشغولة، أعد المحاولة');
 try{
 const term=Number(change.term),idx=Number(change.tool),code=String(change.code),reason=String(change.reason||'').trim(),approval=String(change.approval||'').trim();
 if(![0,1].includes(term)||!Number.isInteger(idx)||!TOOLS_[idx]||!/^[123]\d{2}$/.test(code)||!reason||reason.length>500||approval.length>250)throw Error('البيانات غير مكتملة');
 const t=TOOLS_[idx],s=ss.getSheetByName(TERMS_[term]),n=s.getLastRow()-1;
 const ids=s.getRange(2,1,n,2).getDisplayValues(),rows=ids.map((r,i)=>r[0].trim()===code&&r[1].trim()?i+2:0).filter(Boolean);
 if(rows.length!==1)throw Error('تعذر تحديد الطالب');
 const cell=s.getRange(rows[0],t.col),before=cell.getDisplayValue(),oldRaw=cell.getValue(),oldFormula=cell.getFormula(),oldFormat=cell.getNumberFormat();
 if(before!==String(change.expected))throw Error('تغيرت الدرجة في الجدول، حدّث القائمة أولا');
 const input=String(change.value).trim().replace(/[٠-٩۰-۹]/g,c=>String(c.charCodeAt(0)-(c.charCodeAt(0)<1776?1632:1776))).replace(/[٫,،]/g,'.');
 if(input!==''&&!/^\d+(?:\.\d+)?$/.test(input))throw Error('أدخل درجة رقمية صحيحة أو اتركها فارغة');
 const value=input===''?null:Number(input);
 if(value!==null&&(!Number.isFinite(value)||value<0||value>t.max))throw Error('الدرجة خارج الحد المسموح');
 const log=ss.getSheetByName('سجل مراجعة الدرجات');if(!log)throw Error('سجل المراجعة غير موجود');
 const safe=v=>"'"+String(v);
 const next=log.getLastRow()+1;
 log.getRange(next,1,1,9).setValues([[new Date(),safe(code),safe(TERMS_[term]),safe(t.label),safe(before),value===null?'':value,safe(reason),safe(approval||'غير موثق – تعديل قيد المراجعة'),safe(email)]]);
 try{
 cell.setNumberFormat('0.##');
 if(value===null)cell.clearContent();else cell.setValue(value);
 SpreadsheetApp.flush();
 }catch(err){
 try{cell.setNumberFormat(oldFormat);if(oldFormula)cell.setFormula(oldFormula);else cell.setValue(oldRaw);log.getRange(next,8).setValue('فشل التعديل – تحقق من الجدول');}catch(_){}
 throw Error('تعذر حفظ الدرجة؛ راجع سجل المراجعة');
 }
 return {ok:true};
 }finally{lock.releaseLock();}
}
