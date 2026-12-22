// 한푼노트 서버 (Google Apps Script)
const HEAD=['id','type','amount','date','merchant','source','cat','h','created','time'];
const props=()=>PropertiesService.getScriptProperties();
const kstNow=()=>new Date(Utilities.formatDate(new Date(),'Asia/Seoul','yyyy/MM/dd HH:mm:ss'));

/** 처음 한 번 실행: 저장용 시트와 비밀키를 만듭니다. 로그에 나온 키를 복사해 두세요. */
function setup(){
  const p=props();
  if(!p.getProperty('SHEET')){const ss=SpreadsheetApp.create('한푼노트 데이터');ss.getSheets()[0].appendRow(HEAD);p.setProperty('SHEET',ss.getId())}
  if(!p.getProperty('KEY'))p.setProperty('KEY',Utilities.getUuid().replace(/-/g,''));
  Logger.log('비밀키: '+p.getProperty('KEY'));
}
function check(key){if(!key||key!==props().getProperty('KEY'))throw new Error('BAD_KEY')}
const sheet=()=>SpreadsheetApp.openById(props().getProperty('SHEET')).getSheets()[0];
function locked(fn){const l=LockService.getScriptLock();l.waitLock(20000);try{return fn()}finally{l.releaseLock()}}
function readRows(){return sheet().getDataRange().getValues().slice(1).map(r=>Object.fromEntries(HEAD.map((k,i)=>[k,r[i]])))}
// 앞의 ' 는 시트가 수식이나 날짜로 바꾸지 않고 글자 그대로 저장하게 합니다.
const toRow=x=>HEAD.map(k=>k==='amount'||k==='created'?Number(x[k])||0:"'"+(x[k]==null?'':x[k]));
function save(id,v){
  const s=sheet();s.getRange(1,1,1,HEAD.length).setValues([HEAD]);
  const ids=s.getDataRange().getValues().map(r=>String(r[0])),i=ids.indexOf(id);
  const row=toRow(Object.assign({},v,{id:id,created:Date.now()}));
  s.getRange(i>0?i+1:s.getLastRow()+1,1,1,HEAD.length).setValues([row]);
}

/** 아이폰 단축어가 문자를 보내는 곳 */
function doPost(e){
  const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  try{
    const body=JSON.parse(e.postData.contents);check(body.key);
    // 웹 화면(GitHub Pages)이 부르는 요청. 정해진 함수만 실행합니다.
    if(body.fn){const api={apiList:apiList,apiPut:apiPut,apiDel:apiDel,apiMeta:apiMeta};
      if(!Object.prototype.hasOwnProperty.call(api,body.fn))return out({error:'BAD_FN'});
      return out({data:api[body.fn].apply(null,[body.key].concat(body.args||[]))})}
    // 문자는 sms만, 앱·카카오톡 알림은 title·sub·sms(본문)·app을 보냅니다.
    const text=[body.title,body.sub,body.sms].map(v=>String(v||'').trim()).filter(Boolean).join('\n').slice(0,2000);
    if(/\(광고\)/.test(text))return out({ok:false,reason:'광고'});
    if(!/승인|취소|입금|출금|결제/.test(text))return out({ok:false,reason:'결제 문자가 아님'});
    const item=parseOne(text,kstNow(),JSON.parse(readMeta().cats||'[]'));
    if(!item)return out({ok:false,reason:'금액을 찾지 못함'});
    if(!item.source)item.source=String(body.app||'').slice(0,20);
    return locked(()=>{
      const timed=/\d{1,2}:\d{2}/.test(text);
      // 시각이 없는 문자는 2분 안에 다시 온 경우만 중복으로 봅니다.
      // 같은 결제가 문자와 앱 알림으로 함께 오면 2분 안의 같은 가게·금액은 한 번만 기록합니다.
      const dup=readRows().some(r=>{const recent=Date.now()-r.created<120000;
        return r.h===item.h&&(timed||recent)||recent&&r.type===item.type&&Number(r.amount)===item.amount&&r.merchant===item.merchant});
      if(!dup)save('t'+Utilities.getUuid(),item);
      return out({ok:true,dup:dup});
    });
  }catch(err){return out({ok:false,reason:String(err.message||err)})}
}

/** 웹앱 화면과 화면이 부르는 함수 */
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('한푼노트').addMetaTag('viewport','width=device-width,initial-scale=1')}
// 예산·고정지출·자산 같은 설정값은 '설정' 탭에 이름별로 저장합니다.
function metaSheet(){const ss=SpreadsheetApp.openById(props().getProperty('SHEET'));return ss.getSheetByName('설정')||ss.insertSheet('설정')}
function readMeta(){const s=metaSheet();if(!s.getLastRow())return{};return Object.fromEntries(s.getDataRange().getValues().map(r=>[r[0],String(r[1])]))}
function writeMeta(name,value){
  const s=metaSheet(),names=s.getLastRow()?s.getDataRange().getValues().map(r=>r[0]):[],i=names.indexOf(name),json=JSON.stringify(value);
  if(json.length>45000)throw new Error('TOO_BIG');
  s.getRange(i>=0?i+1:s.getLastRow()+1,1,1,2).setValues([[name,json]]);
}
/** 날짜가 된 고정 수입·지출을 이번 달 내역에 한 번만 넣습니다. */
function runRecurring(){
  const rules=JSON.parse(readMeta().recurring||'[]'),today=ymd(kstNow()),month=today.slice(0,7);
  const last=new Date(+month.slice(0,4),+month.slice(5),0).getDate();let changed=false;
  rules.forEach(r=>{
    const date=month+'-'+pad(Math.min(r.day,last));
    if(!r.auto||r.last===month||date>today)return;
    save('r'+r.id+month,{type:r.type,amount:r.amount,date:date,merchant:r.name,source:r.kind==='sub'?'정기구독':'고정',cat:r.cat,h:'',time:''});
    r.last=month;changed=true;
  });
  if(changed)writeMeta('recurring',rules);
}
function snapshot(){
  const meta={};Object.entries(readMeta()).forEach(([k,v])=>{meta[k]=JSON.parse(v)});
  return{url:ScriptApp.getService().getUrl(),items:readRows().map(r=>({id:String(r.id),type:r.type,amount:Number(r.amount),date:String(r.date),merchant:String(r.merchant),source:String(r.source),cat:String(r.cat),h:String(r.h),time:String(r.time||'')})),meta:meta};
}
function apiList(key){check(key);return locked(()=>{runRecurring();return snapshot()})}
function apiPut(key,id,v){check(key);return locked(()=>{save(id,v);return snapshot()})}
function apiDel(key,id){check(key);return locked(()=>{const s=sheet(),i=s.getDataRange().getValues().map(r=>String(r[0])).indexOf(id);if(i>0)s.deleteRow(i+1);return snapshot()})}
function apiMeta(key,name,value){check(key);return locked(()=>{writeMeta(name,value);runRecurring();return snapshot()})}

// ---- 문자 해석 ----
const CATS={카페:['☕','스타벅스|커피|카페|투썸|이디야|메가|컴포즈|빽다방|폴바셋|할리스|베이커리|파리바게|뚜레쥬르|던킨|배스킨'],
식비:['🍚','식당|김밥|치킨|피자|버거|맥도날드|롯데리아|맘스터치|분식|국밥|고기|갈비|초밥|스시|반점|쌀국수|배달의민족|배민|요기요|쿠팡이츠|푸드|포차|주점'],
편의점·마트:['🛒','GS25|지에스25|CU|씨유|세븐일레븐|이마트|홈플러스|롯데마트|하나로|마트|코스트코|편의점|다이소'],
교통:['🚌','택시|카카오T|버스|지하철|교통|티머니|코레일|SRT|주유|칼텍스|오일|주차|하이패스|쏘카'],
쇼핑:['🛍️','쿠팡|네이버페이|11번가|G마켓|지마켓|무신사|올리브영|백화점|아울렛|유니클로|지그재그|에이블리'],
'주거·통신':['🏠','관리비|전기|가스|수도|월세|SKT|KT|LGU|유플러스|통신'],
'의료·건강':['💊','병원|의원|약국|치과|한의원|헬스|필라테스'],
'문화·구독':['🎬','CGV|메가박스|롯데시네마|넷플릭스|유튜브|YOUTUBE|NETFLIX|멜론|스포티파이|SPOTIFY|APPLE|애플|서점|교보'],
기타:['📌','']};
const catOf=m=>{if(/쿠팡이츠/.test(m))return'식비';if(/메가박스/.test(m))return'문화·구독';
  for(const[k,[,re]]of Object.entries(CATS))if(re&&new RegExp(re,'i').test(m))return k;return'기타'};
const SRC=/(KB국민카드|KB국민체크|국민카드|신한카드|신한체크|삼성카드|삼성\d{4}|현대카드|롯데카드|우리카드|하나카드|NH카드|NH농협카드|농협카드|BC카드|비씨카드|씨티카드|카카오뱅크|토스뱅크|케이뱅크|KB국민은행|신한은행|우리은행|하나은행|NH농협|농협|기업은행|IBK|KB|신한|우리|하나|현대|롯데|삼성)(카드|체크|은행)?/i;
const pad=n=>String(n).padStart(2,'0');
const ymd=d=>d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
function hash(s){let h=5381;for(const c of s)h=(h*33^c.codePointAt(0))>>>0;return h.toString(36)}
function parseOne(raw,now=new Date(),custom=[]){
  let t=raw.replace(/\[Web발신\]|\[국외발신\]/g,' ').replace(/\r/g,'').trim();
  const h=hash(t.replace(/\s+/g,''));
  // 누적·잔액·한도 금액은 결제 금액이 아니므로 먼저 지움
  let s=t.replace(/(누적|잔액|잔여한도|잔여|한도|가용)\s*(금액)?\s*:?\s*-?[\d,]+\s*원?/g,' ');
  const type=/취소/.test(s)?'cancel':/입금/.test(s)?'income':'expense';
  const am=s.match(/(\d{1,3}(?:,\d{3})+|\d+)\s*원/)||s.match(/(?:출금|입금|승인|결제)\s*:?\s*(\d{1,3}(?:,\d{3})+)/);
  if(!am)return null;
  const amount=+am[1].replace(/,/g,'');if(!amount)return null;
  const dm=s.match(/(?<!\d)(\d{1,2})[\/.](\d{1,2})(?!\d)/);
  let date=ymd(now);
  if(dm&&+dm[1]>=1&&+dm[1]<=12&&+dm[2]>=1&&+dm[2]<=31){
    const d=new Date(now.getFullYear(),dm[1]-1,+dm[2]);
    if(d-now>86400000*2)d.setFullYear(d.getFullYear()-1);date=ymd(d)}
  const tm=s.match(/(?<!\d)([01]?\d|2[0-3]):([0-5]\d)/);const time=tm?pad(+tm[1])+':'+tm[2]:pad(now.getHours())+':'+pad(now.getMinutes());
  const sm=s.match(SRC);const source=sm?sm[0].replace(/\d{4}$/,''):'';
  let rest=s.replace(am[0],'\n').replace(SRC,'\n')
    .replace(/\(?\d{4}[\/.-]\d{1,2}[\/.-]\d{1,2}\)?|(?<!\d)\d{1,2}[\/.]\d{1,2}(?!\d)|\d{1,2}:\d{2}(:\d{2})?/g,'\n')
    .replace(/\([\d*]{3,4}\)|[\d*-]*\*[\d*-]+|[가-힣]\*[가-힣*]{1,3}(님)?|[가-힣]{2,4}님/g,'\n')
    .replace(/\(?(일시불|\d{1,2}개월(할부)?|할부|체크)\)?/g,'\n')
    .replace(/(해외)?(승인취소|취소승인|승인|취소|결제|출금|입금|사용|이용|잔액|누적)|\(금액\)|사용처\s*:?|가맹점\s*:?/g,'\n');
  const parts=rest.split(/[\n|]/).map(x=>x.replace(/^[\s()\[\]:,·\-]+|[\s()\[\]:,·\-]+$/g,'')).filter(x=>/[가-힣A-Za-z]/.test(x)&&!/^\d{4}$/.test(x));
  const merchant=(parts[parts.length-1]||'알 수 없음').replace(/^\d{3,4}\s+/,'').slice(0,40);
  return{type,amount,date,merchant,source,cat:type==='income'?'기타':((custom.find(c=>c.words&&new RegExp(c.words.split(',').map(w=>w.trim().replace(/[.*+?^${}()|[\]\\]/g,'\\$&')).filter(Boolean).join('|')||'(?!)','i').test(merchant))||{}).name||catOf(merchant)),h,time}
}
function parseMany(text,now,custom){
  const blocks=/\[(Web|국외)발신\]/.test(text)?text.split(/(?=\[(?:Web|국외)발신\])/):text.split(/\n\s*\n/);
  return blocks.map(b=>b.trim()).filter(Boolean).map(b=>({raw:b,item:parseOne(b,now,custom)}))
}
