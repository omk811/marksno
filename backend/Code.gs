const CONFIG = { TOKEN_COLUMN: 12, MAX_ATTEMPTS: 5, BLOCK_MS: 15*60*1000 };
function onOpen(){SpreadsheetApp.getUi().createMenu('بوابة النتائج').addItem('تهيئة الورقة الحالية','setup').addItem('إنشاء الرموز الجديدة','generatePins').addToUi();}
function setup(){
 const ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName('الورقة1');
 if(!sh)throw Error('Missing first semester');
 PropertiesService.getScriptProperties().setProperties({SHEET_ID:ss.getId(),SHEET_NAME:sh.getName()});
}
function getSheet_(){const p=PropertiesService.getScriptProperties();const s=SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getSheetByName(p.getProperty('SHEET_NAME'));if(!s)throw Error('Sheet missing');return s;}
function digits_(v){return String(v).trim().replace(/[٠-٩۰-۹]/g,c=>String(c.charCodeAt(0)-(c.charCodeAt(0)<1776?1632:1776)));}
function generatePins(){
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
 const s=getSheet_(),n=s.getLastRow()-1;if(n<1)return;
 const h=s.getRange(1,12),heading=String(h.getValue()).trim(),range=s.getRange(2,12,n,1),pins=range.getDisplayValues(),ids=s.getRange(2,1,n,1).getDisplayValues();
 if(heading && !['رمز الوصول','الرمز السري'].includes(heading))throw Error('العمود L مستخدم');
 if(!heading && pins.some(r=>r[0]))throw Error('العمود L يحتوي بيانات');
 const seen=new Set();ids.forEach(r=>{const id=digits_(r[0]);if(id && seen.has(id))throw Error('يوجد كود طالب مكرر');if(id)seen.add(id);});
 const used=new Set(pins.map(r=>r[0]).filter(v=>/^\d{8}$/.test(v)));
 pins.forEach((r,i)=>{if(!ids[i][0])return;if(/^\d{8}$/.test(r[0]))return;let pin;do{const v=parseInt(Utilities.getUuid().slice(0,8),16);if(v>=4200000000)continue;pin=String(v%100000000).padStart(8,'0');}while(!pin||used.has(pin));r[0]=pin;used.add(pin);});
 h.setValue('الرمز السري');range.setNumberFormat('@');range.setValues(pins);
 }finally{lock.releaseLock();}
}
function respond_(d){return ContentService.createTextOutput(JSON.stringify(d)).setMimeType(ContentService.MimeType.JSON);}
function doGet(){return respond_({status:'online',version:'4.0',auth:'code-pin'});}
function grade_(v,max,display){
 const valid=n=>Number.isFinite(n)&&n>=0&&n<=max;
 if(typeof v==='number'&&valid(v))return v;
 const t=digits_(display==null?v:display).replace(/[٫,،]/g,'.');
 if(!/^\d+(?:\.\d+)?$/.test(t))return null;
 const n=Number(t);return valid(n)?n:null;
}
function semesterGrades_(sheet,row){
 const range=sheet.getRange(row,3,1,8),c=range.getValues()[0],d=range.getDisplayValues()[0];
 return {oral:grade_(c[0],10,d[0]),homework:grade_(c[1],5,d[1]),listening:grade_(c[2],5,d[2]),exam1:grade_(c[3],15,d[3]),exam2:grade_(c[4],15,d[4]),writing:grade_(c[5],10,d[5]),final:grade_(c[7],40,d[7])};
}
function secondGrades_(sheet,code){
 const s=sheet.getParent().getSheetByName('الفصل الدراسي الثاني');
 if(!s||s.getLastRow()<2)return null;
 const ids=s.getRange(2,1,s.getLastRow()-1,1).getDisplayValues();
 const rows=ids.map((r,i)=>digits_(r[0])===code?i+2:0).filter(Boolean);
 return rows.length===1?semesterGrades_(s,rows[0]):null;
}
function doPost(e){
 const p=e&&e.parameter||{},code=digits_(p.code||''),pin=digits_(p.pin||'');
 if(!/^[0-9A-Za-z_-]{1,40}$/.test(code)||!/^\d{8}$/.test(pin))return respond_({ok:false});
 const lock=LockService.getScriptLock();
 if(!lock.tryLock(5000))return respond_({ok:false,retryAfter:900});
 try{
 const props=PropertiesService.getScriptProperties(),now=Date.now(),key='attempt:'+code;
 const global=JSON.parse(props.getProperty('rate:global')||'{}');
 const g=now-(global.start||0)<60000?global:{start:now,n:0};
 if(g.n>=120)return respond_({ok:false,retryAfter:900});
 g.n++;props.setProperty('rate:global',JSON.stringify(g));
 const sheet=getSheet_(),n=sheet.getLastRow()-1;if(n<1)return respond_({ok:false});
 const ids=sheet.getRange(2,1,n,1).getDisplayValues();let row=0;
 for(let i=0;i<n;i++){if(digits_(ids[i][0])===code){if(row)return respond_({ok:false});row=i+2;}}
 if(!row||!sheet.getRange(row,2).getDisplayValue().trim())return respond_({ok:false});
 let a=JSON.parse(props.getProperty(key)||'{}');
 if(a.until>now)return respond_({ok:false,retryAfter:Math.ceil((a.until-now)/1000)});
 if(!a.start||now-a.start>=CONFIG.BLOCK_MS)a={start:now,n:0};
 const actual=sheet.getRange(row,12).getDisplayValue();
 if(!/^\d{8}$/.test(actual)||actual!==pin){a.n++;if(a.n>=CONFIG.MAX_ATTEMPTS)a.until=now+CONFIG.BLOCK_MS;props.setProperty(key,JSON.stringify(a));return respond_({ok:false,...(a.until?{retryAfter:900}:{})});}
 props.deleteProperty(key);
 const first=semesterGrades_(sheet,row);
 return respond_({ok:true,grades:first,semesters:{first,second:secondGrades_(sheet,code)},version:'4.0'});
 }catch(_){return respond_({ok:false});}finally{lock.releaseLock();}
}
