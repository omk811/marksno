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

function parseInput_(v,max){
 const t=String(v==null?'':v).trim().replace(/[٠-٩۰-۹]/g,c=>String(c.charCodeAt(0)-(c.charCodeAt(0)<1776?1632:1776))).replace(/[٫,،]/g,'.');
 if(!t)return null;
 if(!/^\d+(?:\.\d+)?$/.test(t))throw Error('أدخل درجة رقمية صحيحة');
 const n=Number(t);if(!Number.isFinite(n)||n<0||n>max)throw Error('الدرجة خارج الحد المسموح');
 return n;
}
function total_(a){return a.every(x=>x!==null)?a.reduce((s,n)=>s+n,0):null;}
function validateCritical_(mode,old,next,changes,approval,confirmed){
 if(mode==='normal')return;
 if(!approval||confirmed!==true)throw Error('يلزم توثيق الاستحقاق والاعتماد قبل المعالجة');
 const first=total_(old[0]),second=old[1]?total_(old[1]):null;
 const annual=first!==null&&second!==null?(first+second)/2:null;
 const phase=mode==='critical1'?0:1;
 const current=phase===0?first:annual;
 const lower=phase===0?47:48;
 if(current===null||current<lower||current>=50)throw Error('الحالة ليست ضمن نطاق الدرجة الحرجة لهذه المرحلة');
 // لا يُمنح شيء تلقائيا. يحدد المعلم الدرجات المستحقة بعد المراجعة.
 const allowed=[1,3,4,5,6]; // الواجب (إذا كان تحريريا)، الاختباران، التعبير، الامتحان
 for(const x of changes){
  if(x.term!==phase||!allowed.includes(x.tool)||old[x.term][x.tool]===null||x.value===null||x.value<=old[x.term][x.tool])throw Error('المعالجة تخص الزيادة المستحقة في الأدوات التحريرية للفصل المحدد فقط');
 }
 const cap=(50-current)*(phase===0?1:2);
 const gain=total_(next[phase])-total_(old[phase]);
 if(gain<=0||gain>cap+1e-8)throw Error('الزيادة تتجاوز مقدار النقص المسموح');
}
function saveStudentGrades(token,payload){
 const {ss,email}=requireSession_(token),lock=LockService.getScriptLock();
 if(!lock.tryLock(10000))throw Error('الخدمة مشغولة، أعد المحاولة');
 try{
 const code=String(payload.code||''),mode=String(payload.mode||''),reason=String(payload.reason||'').trim(),approval=String(payload.approval||'').trim();
 if(!/^[123]\d{2}$/.test(code)||!['normal','critical1','criticalAnnual'].includes(mode)||!reason||reason.length>500||approval.length>250)throw Error('البيانات غير مكتملة');
 const requested=payload.changes;if(!Array.isArray(requested)||!requested.length||requested.length>14)throw Error('لا توجد تعديلات صالحة');
 const sheets=TERMS_.map(n=>ss.getSheetByName(n));
 const records=sheets.map(s=>readTerm_(s).find(x=>x.code===code)||null);
 if(!records[0])throw Error('تعذر تحديد الطالب');
 const old=records.map(r=>r?r.grades.slice():null),next=old.map(r=>r?r.slice():null);
 const seen=new Set(),changes=[];
 for(const c of requested){
  const term=Number(c.term),tool=Number(c.tool),key=term+':'+tool;
  if(![0,1].includes(term)||!Number.isInteger(tool)||!TOOLS_[tool]||!records[term]||seen.has(key))throw Error('تعديل غير صالح');
  seen.add(key);
  if(String(c.expected)!==records[term].display[tool])throw Error('تغيرت البيانات في الجدول، حدّث القائمة أولا');
  const value=parseInput_(c.value,TOOLS_[tool].max);
  if(value===old[term][tool]&&!records[term].invalid[tool])continue;
  next[term][tool]=value;changes.push({term,tool,value});
 }
 if(!changes.length)return {ok:true,count:0};
 if(mode!=='normal'){
  if(!Array.isArray(payload.snapshot)||payload.snapshot.length!==2||records.some((r,i)=>JSON.stringify(r?r.display:null)!==JSON.stringify(payload.snapshot[i])))throw Error('تغيرت درجات الطالب، حدّث البيانات قبل مراجعة الدرجة الحرجة');
 }
 validateCritical_(mode,old,next,changes,approval,payload.confirmed);
 const log=ss.getSheetByName('سجل مراجعة الدرجات');if(!log)throw Error('سجل المراجعة غير موجود');
 const safe=v=>"'"+String(v),rowMap={};
 const edits=changes.map(c=>{
  const s=sheets[c.term];
  if(!rowMap[c.term]){
   const ids=s.getRange(2,1,s.getLastRow()-1,2).getDisplayValues(),rs=ids.map((r,i)=>r[0].trim()===code&&r[1].trim()?i+2:0).filter(Boolean);
   if(rs.length!==1)throw Error('تعذر تحديد صف الطالب');rowMap[c.term]=rs[0];
  }
  const cell=s.getRange(rowMap[c.term],TOOLS_[c.tool].col),before=cell.getDisplayValue();
  if(before!==records[c.term].display[c.tool])throw Error('تغيرت الدرجة، حدّث القائمة');
  return {...c,cell,before,raw:cell.getValue(),formula:cell.getFormula(),format:cell.getNumberFormat()};
 });
 const logStart=log.getLastRow()+1,applied=[];
 const status=mode==='normal'?(approval?'رصد/تعديل اعتيادي – مرجع: '+approval:'رصد/تعديل اعتيادي – بواسطة المعلم'):'معالجة درجة حرجة – مرجع الاعتماد: '+approval;
 const label=mode==='critical1'?'الفصل الأول':mode==='criticalAnnual'?'متوسط الفصلين':'';
 try{
  for(const c of edits){applied.push(c);c.cell.setNumberFormat('0.##');if(c.value===null)c.cell.clearContent();else c.cell.setValue(c.value);}
  SpreadsheetApp.flush();
  log.getRange(logStart,1,edits.length,9).setValues(edits.map(c=>[new Date(),safe(code),safe(TERMS_[c.term]),safe(TOOLS_[c.tool].label),safe(c.before),c.value===null?'':c.value,safe((label?'['+label+'] ':'')+reason),safe(status),safe(email)]));
  SpreadsheetApp.flush();
 }catch(e){
  let restored=true;
  for(const c of applied){try{c.cell.setNumberFormat(c.format);if(c.formula)c.cell.setFormula(c.formula);else c.cell.setValue(c.raw);}catch(_){restored=false;}}
  try{SpreadsheetApp.flush();}catch(_){restored=false;}
  throw Error(restored?'تعذر الحفظ؛ تمت محاولة استعادة القيم السابقة. تحقق من الجدول والسجل.':'تعذر إكمال الحفظ والاستعادة؛ تحقق من الجدول والسجل قبل إعادة المحاولة.');
 }
 return {ok:true,count:edits.length};
 }finally{lock.releaseLock();}
}
