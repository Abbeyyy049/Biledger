import * as B from './backend.js';
import { exportWorkbook, parseWorkbook, exportMonthReport } from './excel.js';
import { GROUPS, svg as isvg, hasIcon } from './icons.js';
import { initLock, showLock, lockCfg, lockOn, setPin, checkPin, setLockOpt, clearLock, bioAvailable, bioRegister, lockPad, lockKind } from './lock.js';
initLock(()=>B.logout());
const APP_VER='43'; // keep in step with the cache name in sw.js

const ICON = {
  gear:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>',
  check:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"><path d="m5 12 5 5 9-10"/></svg>',
  x:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M6 6l12 12M18 6 6 18"/></svg>',
  trash:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/></svg>',
  pick:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="5"/><path d="m8 12 3 3 5-6"/></svg>',
  in:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 19V5M5 12l7 7 7-7"/></svg>',
  out:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 5v14M5 12l7-7 7 7"/></svg>',
  chat:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="width:11px;height:11px"><path d="M21 12a8 8 0 0 1-11.5 7.2L4 20l1-4.6A8 8 0 1 1 21 12z"/></svg>',
  bell:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M6 8a6 6 0 1 1 12 0c0 7 3 9 3 9H3s3-2 3-9M10.3 21a1.9 1.9 0 0 0 3.4 0"/></svg>',
  jar:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M8 3h8M9 3v3.2C6.6 7.4 5 9.6 5 12.5V19a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-6.5c0-2.9-1.6-5.1-4-6.3V3"/></svg>',
  pin:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 17v5M9 3h6l-1 6 4 4H6l4-4z"/></svg>',
};
const CYC = {once:['一次性',0],monthly:['每月',1],quarterly:['每季',3],half:['每半年',6],yearly:['每年',12]};
const NONE='none', NONE_LABEL='已結清';
const RENAME = ['elec','water','internet','phone','bodycorp','council','rego','carins','homeins'];

/* ---------- dates & money ---------- */
const pad=n=>String(n).padStart(2,'0');
const iso=d=>d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
const parse=s=>{const [y,m,d]=s.split('-').map(Number);return new Date(y,m-1,d)};
// a real calendar day in yyyy-mm-dd (2025-02-31 is not)
const realDate=s=>/^\d{4}-\d{2}-\d{2}$/.test(s||'')&&iso(parse(s))===s;
let TODAY=iso(new Date()); // refreshed when the app comes back to the front on a new day (see the end of this file)
const addMonths=(s,n)=>{const d=parse(s),day=d.getDate();d.setDate(1);d.setMonth(d.getMonth()+n);d.setDate(Math.min(day,new Date(d.getFullYear(),d.getMonth()+1,0).getDate()));return iso(d)};
const addDays=(s,n)=>{const d=parse(s);d.setDate(d.getDate()+n);return iso(d)};
const diff=(a,b)=>Math.round((parse(b)-parse(a))/864e5);
const slash=s=>s?s.replace(/-/g,'/'):'';
const md=s=>s?(+s.slice(5,7))+'/'+(+s.slice(8)):'';
const WEEK='日一二三四五六';
// currency code -> [name, symbol, decimals]; only changes how amounts are shown, nothing is converted
const CUR={AUD:['澳幣','$',2],TWD:['新台幣','NT$',0],USD:['美元','US$',2],NZD:['紐西蘭幣','NZ$',2],CAD:['加幣','C$',2],HKD:['港幣','HK$',2],SGD:['新加坡幣','S$',2],JPY:['日圓','¥',0],CNY:['人民幣','¥',2],KRW:['韓元','₩',0],EUR:['歐元','€',2],GBP:['英鎊','£',2]};
const cur=()=>CUR[S.currency]||CUR.AUD;
// amounts are kept to the currency's decimals (NT$ and ¥: none, others: 2), so what is saved is what is shown and added up
const roundAmt=a=>{const k=10**cur()[2];return Math.round((+a+Number.EPSILON)*k)/k};
const zeroText=()=>cur()[2]?'0.00':'0';
const money=(n,sign)=>{n=+n||0;const [,sym,dp]=cur();const s=Math.abs(n).toLocaleString('en-US',{minimumFractionDigits:dp,maximumFractionDigits:dp});return (n<0?'−':(sign&&n>0?'+':''))+sym+s};
const money0=n=>{const [,sym]=cur();return (n<0?'−':'')+sym+Math.round(Math.abs(n)).toLocaleString('en-US')};
function guessCurrency(){const tz=(Intl.DateTimeFormat().resolvedOptions().timeZone||'');
  return tz.startsWith('Australia')?'AUD':tz==='Asia/Taipei'?'TWD':tz==='Pacific/Auckland'?'NZD':tz==='Asia/Hong_Kong'?'HKD':tz==='Asia/Tokyo'?'JPY':tz==='Asia/Singapore'?'SGD':tz.startsWith('Europe/London')?'GBP':'USD'}
// Chinese fonts from Google Fonts: key -> [label, family, css2 query]
const FONTS={system:['系統預設','',''],noto:['思源黑體','Noto Sans TC','Noto+Sans+TC:wght@400;500;700'],goround:['昭源圓體','Chiron GoRound TC','Chiron+GoRound+TC:wght@400;500;700'],
  huninn:['粉圓','Huninn','Huninn'],wenkai:['霞鶩文楷','LXGW WenKai TC','LXGW+WenKai+TC:wght@400;700']};
const BASE_UI='-apple-system,BlinkMacSystemFont,"PingFang TC","Microsoft JhengHei","Noto Sans TC","Plus Jakarta Sans",sans-serif';
function loadFonts(keys){const q=keys.map(k=>FONTS[k]?.[2]).filter(Boolean);if(!q.length)return;const href=`https://fonts.googleapis.com/css2?${q.map(x=>'family='+x).join('&')}&display=swap`;
  if(document.querySelector(`link[href="${href}"]`))return;const l=document.createElement('link');l.rel='stylesheet';l.href=href;document.head.appendChild(l)}
// A font file someone uploads stays in this device's browser storage (IndexedDB) only.
const IDB={open(){return this.p??=new Promise((ok,no)=>{const r=indexedDB.open('biledger',1);r.onupgradeneeded=()=>r.result.createObjectStore('files');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)})},
  async run(mode,fn){const d=await this.open();return new Promise((ok,no)=>{const q=fn(d.transaction('files',mode).objectStore('files'));q.onsuccess=()=>ok(q.result);q.onerror=()=>no(q.error)})},
  get(k){return this.run('readonly',s=>s.get(k))},set(k,v){return this.run('readwrite',s=>s.put(v,k))},del(k){return this.run('readwrite',s=>s.delete(k))}};
let CUSTOM_FONT=null; // {name} once the file on this device is loaded
async function loadCustomFont(){
  try{const rec=await IDB.get('font');if(!rec)return false;
    const ff=new FontFace('BiledgerCustom',await rec.blob.arrayBuffer());await ff.load();document.fonts.add(ff);CUSTOM_FONT={name:rec.name};return true}
  catch(e){return false}
}
function applyFont(k){
  try{localStorage.setItem('font',k)}catch(e){}
  if(k==='custom'){
    const use=()=>document.documentElement.style.setProperty('--ui',`"BiledgerCustom",${BASE_UI}`);
    if(CUSTOM_FONT)use();else loadCustomFont().then(ok=>{if(ok)use();else document.documentElement.style.setProperty('--ui',BASE_UI)});
    return;
  }
  const f=FONTS[k]||FONTS.system;loadFonts([k]);document.documentElement.style.setProperty('--ui',f[1]?`"${f[1]}",${BASE_UI}`:BASE_UI);
}
try{applyFont(localStorage.getItem('font')||'system')}catch(e){}
loadCustomFont().then(ok=>{if(ok&&tab==='setup')scheduleRender()});
async function uploadFont(file){
  if(!/\.(ttf|otf|woff2?)$/i.test(file.name))throw new Error('請選 .ttf、.otf、.woff 或 .woff2 字型檔');
  try{await new FontFace('BiledgerTest',await file.arrayBuffer()).load()}catch(e){throw new Error('讀不到這個字型檔，可能檔案壞了或格式不支援')}
  await IDB.set('font',{name:file.name.replace(/\.\w+$/,''),blob:file});
  navigator.storage?.persist?.().catch(()=>{});
  CUSTOM_FONT=null;await loadCustomFont();
}
// pictures from the cloud (icons, receipts) are shown only when they are a plain base64 image; anything else could carry script
const SAFE_IMG=/^data:image\/(png|jpeg|webp|svg\+xml);base64,[A-Za-z0-9+/]+=*$/,SAFE_PDF=/^data:application\/pdf;base64,[A-Za-z0-9+/]+=*$/,okImg=new Map();
const safeImg=d=>{if(typeof d!=='string')return '';let ok=okImg.get(d);if(ok===undefined){ok=SAFE_IMG.test(d);if(okImg.size>500)okImg.clear();okImg.set(d,ok)}return ok?d:''};
const safePdf=d=>typeof d==='string'&&SAFE_PDF.test(d)?d:'';
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
// new ids: prefix + a random UUID (122 random bits), so ids made in the same millisecond (a big import) never collide.
// Older ids (prefix + time + 4 random characters) are only ever compared as plain strings, so they keep working.
const uid=p=>p+(crypto.randomUUID?crypto.randomUUID():[...crypto.getRandomValues(new Uint8Array(16))].map(b=>b.toString(16).padStart(2,'0')).join(''));
const sum=a=>a.reduce((t,e)=>t+(+e.amount||0),0);

/* ---------- state ---------- */
const DEFAULT_CATS=[
  {id:'life',name:'生活',subs:[['food','餐飲'],['grocery','日用品'],['shopping','購物'],['medical','醫療'],['edu','教育'],['fun','娛樂'],['subscr','訂閱服務']]},
  {id:'home',name:'住房',subs:[['rent','房租'],['mortgage','房貸'],['bodycorp','管理費'],['council','房屋稅／地價稅'],['homerepair','居家維修'],['garden','清潔／園藝']]},
  {id:'util',name:'水電網路',subs:[['elec','電費'],['water','水費'],['gas','瓦斯'],['internet','網路費'],['phone','電信費']]},
  {id:'car',name:'交通',subs:[['fuel','加油／充電'],['parking','停車'],['toll','過路費'],['transit','大眾運輸'],['service','汽車保養'],['carrepair','汽車維修'],['rego','牌照／Rego'],['caracc','汽車用品'],['license','駕照']]},
  {id:'ins',name:'保險',subs:[['homeins','房屋險'],['carins','汽車險'],['healthins','健康／醫療險'],['lifeins','人壽險']]},
  {id:'fee',name:'稅費規費',subs:[['stamp','印花稅／契稅'],['transferfee','過戶登記費'],['legal','律師／代書費'],['firb','政府規費'],['tax','其他稅金']]},
  {id:'buy',name:'購置',subs:[['housebuy','購屋'],['carbuy','購車'],['deposit','訂金'],['furniture','家具家電']]},
  {id:'misc',name:'其他',subs:[['other','其他']]},
  {id:'income',name:'收入',kind:'in',subs:[['salary','薪資'],['rentin','租金收入'],['interest','利息／股息'],['refund','退款'],['gift','紅包／贈與'],['otherin','其他收入']]},
];
const CFG_KEYS=['folders','assets','cats','methods','fields','jars','bills','buffer','currency','fyStart','budget','lastBackup','bankRules','bankImports','defAsset'];
function defaultConfig(){
  return {v:4,folders:[{id:'f_me',name:'個人'}],assets:[],
    cats:DEFAULT_CATS.map(c=>({...c,subs:c.subs.map(([id,name])=>({id,name}))})),
    methods:['現金 Cash','信用卡 Credit Card','簽帳金融卡 Debit Card','銀行轉帳 Bank Transfer','自動扣款 Direct Debit','行動支付 Mobile Pay'],
    fields:[],jars:[],bills:[],buffer:0,currency:guessCurrency(),fyStart:1,budget:{buffer:10,jar:'',every:'month',days:30,extra:0,plans:{}}};
}
// starting point for a company ledger (Australian financial year, GST/BAS)
function companyConfig(){
  const c=defaultConfig(),mk=(id,name,subs,kind)=>({id,name,...(kind?{kind}:{}),subs:subs.map(([sid,n])=>({id:sid,name:n}))});
  c.folders=[{id:'f_co',name:'公司'}];c.fyStart=7;c.currency='AUD';
  c.cats=[
    mk('income','營業收入',[['rentin','租金收入'],['adsin','廣告看板收入'],['farmin','農產收入'],['interest','利息'],['otherin','其他收入']],'in'),
    mk('ops','營運支出',[['homerepair','維修保養'],['elec','電費'],['water','水費'],['internet','網路／電話'],['homeins','保險'],['council','Council Rates'],['landtax','土地稅 Land Tax'],['legal','會計／法律費'],['bankfee','銀行手續費'],['wages','薪資／工資'],['contract','外包／顧問'],['supplies','用品耗材'],['fuel','交通／車輛'],['ads','廣告行銷']]),
    mk('buy','資本支出',[['equip','設備'],['renovate','改建／裝修'],['property','土地／建物']]),
    mk('taxes','稅務',[['gst','GST／BAS'],['incometax','公司所得稅'],['othertax','其他稅費']]),
    mk('misc','其他',[['other','其他']])];
  c.methods=['銀行轉帳 Bank Transfer','BPAY','PayID','PayTo','自動扣款 Direct Debit','簽帳金融卡 Debit Card','信用卡 Credit Card','現金 Cash'];
  return c;
}
/* ---------- ledger templates: what the ledger is for × which country ----------
   The country sets the currency, the financial year, local tax names and payment methods. */
const REGIONS={
  AU:{n:'澳洲',cur:'AUD',pfy:7,cfy:7,vat:'GST／BAS',corp:'公司所得稅',rates:'Council Rates',land:'土地稅 Land Tax',rego:'牌照／Rego',
    methods:['銀行轉帳 Bank Transfer','BPAY','PayID','自動扣款 Direct Debit','簽帳金融卡 Debit Card','信用卡 Credit Card','現金 Cash','行動支付 Mobile Pay']},
  TW:{n:'台灣',cur:'TWD',pfy:1,cfy:1,vat:'營業稅',corp:'營利事業所得稅',rates:'房屋稅',land:'地價稅',rego:'牌照稅／燃料費',
    methods:['現金','信用卡','金融卡','銀行轉帳','自動扣款','行動支付（LINE Pay、街口、Apple Pay）','超商繳費']},
  US:{n:'美國',cur:'USD',pfy:1,cfy:1,vat:'Sales Tax',corp:'公司所得稅',rates:'Property Tax',land:'其他財產稅',rego:'牌照／Registration',
    methods:['簽帳金融卡 Debit Card','信用卡 Credit Card','銀行轉帳 ACH','Zelle','支票 Check','自動扣款 Autopay','現金 Cash']},
  CA:{n:'加拿大',cur:'CAD',pfy:1,cfy:1,vat:'GST／HST',corp:'公司所得稅',rates:'Property Tax',land:'土地轉讓稅',rego:'牌照／Registration',
    methods:['Debit（Interac）','信用卡 Credit Card','e-Transfer','自動扣款 Pre-authorized Debit','支票 Cheque','現金 Cash']},
  UK:{n:'英國',cur:'GBP',pfy:4,cfy:4,vat:'VAT',corp:'Corporation Tax',rates:'Council Tax',land:'Business Rates',rego:'Road Tax／MOT',
    methods:['簽帳金融卡 Debit Card','信用卡 Credit Card','銀行轉帳 Bank Transfer','自動扣款 Direct Debit','Standing Order','現金 Cash']},
  NZ:{n:'紐西蘭',cur:'NZD',pfy:4,cfy:4,vat:'GST',corp:'公司所得稅',rates:'Council Rates',land:'其他財產稅',rego:'牌照／Rego・WOF',
    methods:['EFTPOS','信用卡 Credit Card','銀行轉帳 Bank Transfer','自動扣款 Direct Debit','現金 Cash']},
  HK:{n:'香港',cur:'HKD',pfy:4,cfy:4,vat:'',corp:'利得稅',rates:'差餉／地租',land:'物業稅',rego:'牌照費',
    methods:['八達通','轉數快 FPS','信用卡','銀行轉賬','自動轉賬','PayMe／AlipayHK','現金']},
  SG:{n:'新加坡',cur:'SGD',pfy:1,cfy:1,vat:'GST',corp:'公司所得稅',rates:'Property Tax',land:'其他財產稅',rego:'Road Tax／COE',
    methods:['PayNow','NETS','GIRO 自動扣款','信用卡 Credit Card','銀行轉帳 Bank Transfer','現金 Cash']},
  JP:{n:'日本',cur:'JPY',pfy:1,cfy:4,vat:'消費稅',corp:'法人稅',rates:'固定資產稅',land:'都市計畫稅',rego:'自動車稅／車檢',
    methods:['現金','信用卡','IC 卡（Suica 等）','銀行轉帳','自動扣款 口座振替','行動支付（PayPay 等）']},
  OTHER:{n:'其他地區',cur:'',pfy:1,cfy:1,vat:'營業稅／增值稅',corp:'公司所得稅',rates:'房屋稅',land:'土地稅',rego:'牌照／行照',
    methods:['現金 Cash','信用卡 Credit Card','簽帳金融卡 Debit Card','銀行轉帳 Bank Transfer','自動扣款 Direct Debit','行動支付 Mobile Pay']},
};
const KINDS=[['personal','個人'],['family','家庭'],['company','公司／生意'],['rental','出租房產'],['travel','旅行']];
function guessRegion(){const tz=Intl.DateTimeFormat().resolvedOptions().timeZone||'';
  return tz.startsWith('Australia')?'AU':tz==='Asia/Taipei'?'TW':tz==='Pacific/Auckland'?'NZ':tz==='Asia/Hong_Kong'?'HK':tz==='Asia/Tokyo'?'JP':tz==='Asia/Singapore'?'SG':tz==='Europe/London'?'UK'
    :/^America\/(Toronto|Vancouver|Edmonton|Winnipeg|Halifax|Regina|St_Johns|Montreal)/.test(tz)?'CA':/^America\/(New_York|Chicago|Denver|Los_Angeles|Phoenix|Anchorage|Detroit)|^Pacific\/Honolulu/.test(tz)?'US':'OTHER'}
// the region a ledger most likely belongs to (for its import date format etc.)
const ledgerRegion=()=>Object.keys(REGIONS).find(k=>REGIONS[k].cur&&REGIONS[k].cur===S.currency)||'OTHER';
function templateConfig(kind,rg){
  const R=REGIONS[rg]||REGIONS.OTHER,mk=(id,name,subs,kind)=>({id,name,...(kind?{kind}:{}),subs:subs.filter(Boolean).map(([sid,n])=>({id:sid,name:n}))});
  let c;
  if(kind==='company'&&rg==='AU')c=companyConfig(); // the original 澳洲公司 set, unchanged
  else{
    c=defaultConfig();c.methods=[...R.methods];
    if(kind==='company'){
      c.folders=[{id:'f_co',name:'公司'}];
      c.cats=[
        mk('income','營業收入',[['sales','銷售／服務收入'],['rentin','租金收入'],['interest','利息'],['refund','退款'],['otherin','其他收入']],'in'),
        mk('ops','營運支出',[['rent','租金'],['homerepair','維修保養'],['elec','電費'],['water','水費'],['internet','網路／電話'],['homeins','保險'],['council',R.rates],['legal','會計／法律費'],['bankfee','銀行手續費'],['wages','薪資／工資'],['contract','外包／顧問'],['supplies','用品耗材'],['fuel','交通／車輛'],['ads','廣告行銷'],['subscr','軟體／訂閱']]),
        mk('buy','資本支出',[['equip','設備'],['renovate','改建／裝修'],['property','土地／建物']]),
        mk('taxes','稅務',[R.vat&&['gst',R.vat],['incometax',R.corp],['othertax','其他稅費']]),
        mk('misc','其他',[['other','其他']])];
    }else if(kind==='rental'){
      c.folders=[{id:'f_prop',name:'房產'}];
      c.cats=[
        mk('income','收入',[['rentin','租金收入'],['bondin','押金'],['interest','利息'],['otherin','其他收入']],'in'),
        mk('home','房產支出',[['mortgage','房貸利息'],['council',R.rates],['landtax',R.land],['bodycorp','管理費'],['water','水費'],['homeins','房屋險'],['homerepair','維修保養'],['garden','清潔／園藝'],['agentfee','仲介／代管費'],['legal','會計／律師費'],['ads','刊登廣告']]),
        mk('buy','資本支出',[['renovate','改建／裝修'],['furniture','家具家電'],['housebuy','購屋']]),
        mk('fee','稅費規費',[['stamp','印花稅／契稅'],['transferfee','過戶登記費'],['tax','其他稅金']]),
        mk('misc','其他',[['other','其他']])];
    }else if(kind==='travel'){
      c.folders=[{id:'f_trip',name:'旅行'}];
      c.cats=[
        {...mk('trip','旅行',[['flight','機票'],['hotel','住宿'],['food','餐飲'],['transit','當地交通'],['fun','門票／活動'],['shopping','購物／伴手禮'],['travelins','旅遊保險'],['visa','簽證／網卡']]),color:'sky'},
        mk('misc','其他',[['other','其他']]),
        mk('income','收入',[['refund','退款'],['otherin','其他收入']],'in')];
    }else{
      c.cats.forEach(x=>x.subs.forEach(s=>{if(s.id==='council')s.name=R.rates;if(s.id==='rego')s.name=R.rego}));
      if(kind==='family'){const life=c.cats.find(x=>x.id==='life');life.subs.push({id:'kids',name:'孩子'},{id:'pet',name:'寵物'},{id:'parents',name:'孝親費'})}
    }
  }
  c.currency=R.cur||guessCurrency();
  c.fyStart=kind==='company'?R.cfy:R.pfy;
  return c;
}
// kind × country picker, used when a ledger is made and in 類別 → 套用範本
function tplPickerHTML(st,copy){
  const kinds=[...KINDS,...(copy?[['copy','複製目前帳本']]:[])];
  return `<div class="label">這本帳本是記什麼的</div><div class="seg wrap" data-tk>${kinds.map(([k,l])=>`<button type="button" data-k="${esc(k)}" aria-pressed="${esc(st.kind===k)}">${l}</button>`).join('')}</div>
    <div class="fgroup" data-trw${st.kind==='copy'?' hidden':''}><div class="f"><label>在哪個國家</label><select data-tr data-title="在哪個國家">${Object.entries(REGIONS).map(([k,r])=>`<option value="${esc(k)}"${st.region===k?' selected':''}>${r.n}</option>`).join('')}</select></div></div>
    <div class="hint" data-tp></div>`;
}
function tplPreview(st){
  if(st.kind==='copy')return '用目前這本帳本的類別、分組、付款方式、貨幣和財年，但不包含資產和紀錄。';
  const c=templateConfig(st.kind,st.region),cn=CUR[c.currency]?.[0]||c.currency;
  return `類別：${c.cats.map(x=>`${x.name}（${x.subs.slice(0,3).map(s=>s.name).join('、')}${x.subs.length>3?'…':''}）`).join('；')}。<br>貨幣：${cn}・財年從 ${c.fyStart} 月開始。之後都可以在設定裡改。`;
}
function bindTplPicker(root,st,onChange){
  const paint=()=>{root.querySelector('[data-tp]').innerHTML=tplPreview(st);root.querySelector('[data-trw]').hidden=st.kind==='copy';onChange&&onChange()};
  root.querySelectorAll('[data-tk] [data-k]').forEach(b=>b.onclick=()=>{st.kind=b.dataset.k;root.querySelectorAll('[data-tk] [data-k]').forEach(x=>x.setAttribute('aria-pressed',x===b));paint()});
  const sel=root.querySelector('[data-tr]');sel.onchange=()=>{st.region=sel.value;paint()};
  paint();
}
function tplConfigFor(st){
  if(st.kind==='copy')return {...defaultConfig(),...clean({folders:S.folders,cats:S.cats,methods:S.methods,fields:S.fields,currency:S.currency,fyStart:S.fyStart})};
  return templateConfig(st.kind,st.region);
}
// 類別 → 套用範本: bring back a template's categories (e.g. after a ledger was cleared)
function applyTemplateSheet(){
  const st={kind:S.cats.some(c=>c.id==='ops'||c.id==='taxes')?'company':'personal',region:ledgerRegion()};let mode='replace',meta=true;
  openSheet('套用類別範本',`<div class="stack">${tplPickerHTML(st)}
    <div class="label">怎麼套用</div><div class="seg wrap" id="tmode"><button type="button" data-m="replace" aria-pressed="true">換成範本的類別</button><button type="button" data-m="merge" aria-pressed="false">只補上缺少的</button></div>
    <div class="fgroup" id="tmetaw"><div class="f"><label class="grow" style="width:auto">貨幣、財年、付款方式也一起換<span class="tiny muted" style="display:block" id="tmetah"></span></label><div class="seg" id="tmeta"><button type="button" data-v="1" aria-pressed="true">要</button><button type="button" data-v="0" aria-pressed="false">不要</button></div></div></div>
    <div class="hint" id="tmh"></div></div>`,root=>{
    const $=q=>root.querySelector(q);
    const paint=()=>{const c=templateConfig(st.kind,st.region);
      $('#tmetah').textContent=`${CUR[c.currency]?.[0]||c.currency}・財年 ${c.fyStart} 月開始`;
      $('#tmh').textContent=mode==='replace'?'目前的類別會換成範本的。已經有紀錄、固定帳單在用的小類不會消失，會留在原本的大類或「其他」裡。自己改過的圖示和顏色會保留。按「套用」後幾秒內可以復原。':'保留目前所有類別，只把範本裡有、但目前沒有的大類和小類加進來。'};
    bindTplPicker(root,st,paint);
    root.querySelectorAll('#tmode [data-m]').forEach(b=>b.onclick=()=>{mode=b.dataset.m;root.querySelectorAll('#tmode [data-m]').forEach(x=>x.setAttribute('aria-pressed',x===b));paint()});
    root.querySelectorAll('#tmeta [data-v]').forEach(b=>b.onclick=()=>{meta=b.dataset.v==='1';root.querySelectorAll('#tmeta [data-v]').forEach(x=>x.setAttribute('aria-pressed',x===b))});
    $('#tapply').onclick=()=>{const c=templateConfig(st.kind,st.region);closeSheet();
      withUndo(mode==='replace'?'已換成範本的類別':'已補上範本的類別',()=>{
        S.cats=mode==='replace'?replaceCats(c.cats):mergeCats(S.cats,c.cats);
        if(meta){S.currency=c.currency;S.fyStart=c.fyStart;S.methods=[...new Set([...c.methods,...S.methods.filter(m=>S.expenses.some(e=>e.method===m))])]}
        if(!S.folders.length)S.folders=c.folders;
      })};
  },{label:'套用',id:'tapply'});
}
function mergeCats(cur,tpl){
  const out=clean(cur),have=new Set(out.flatMap(c=>c.subs.map(s=>s.id)));
  tpl.forEach(t=>{let c=out.find(x=>x.id===t.id);if(!c){c={...clean(t),subs:[]};out.push(c)}
    t.subs.forEach(s=>{if(!have.has(s.id)){c.subs.push(clean(s));have.add(s.id)}})});
  return out;
}
function replaceCats(tpl){
  const out=clean(tpl),old=S.cats,oldSub={};old.forEach(c=>c.subs.forEach(s=>oldSub[s.id]={...s,cat:c.id}));
  // keep icons / colours / settings people set on the same categories
  out.forEach(c=>{const o=old.find(x=>x.id===c.id);if(o){['icon','color'].forEach(k=>{if(o[k])c[k]=o[k]})}
    c.subs.forEach(s=>{const o=oldSub[s.id];if(o)['icon','period'].forEach(k=>{if(o[k]!==undefined)s[k]=o[k]})})});
  const have=new Set(out.flatMap(c=>c.subs.map(s=>s.id)));
  const used=new Set([...S.expenses,...(S.trash||[])].map(e=>e.sub).concat(S.bills.map(b=>b.sub)));
  Object.values(oldSub).filter(s=>used.has(s.id)&&!have.has(s.id)).forEach(s=>{const {cat,...sub}=s;
    let c=out.find(x=>x.id===cat);if(!c){const oc=old.find(x=>x.id===cat);const inc=oc?.kind==='in';c=out.find(x=>inc?x.kind==='in':x.id==='misc')||out.find(x=>!!x.kind===inc);
      if(!c){c={id:inc?'income':'misc',name:inc?'收入':'其他',...(inc?{kind:'in'}:{}),subs:[]};out.push(c)}}
    c.subs.push(sub);have.add(s.id)});
  return out;
}
// fiscal year: named by the calendar year it starts in
const fyStart=()=>+S.fyStart||1;
const fyOf=d=>{const y=+d.slice(0,4),m=+d.slice(5,7);return m>=fyStart()?y:y-1};
const fyRange=fy=>{const st=`${fy}-${pad(fyStart())}-01`;return [st,addDays(addMonths(st,12),-1)]};
const fyLabel=fy=>fyStart()===1?`${fy} 年`:`${fy}–${String(fy+1).slice(2)} 財年`;
const yearWord=()=>fyStart()===1?'今年':'本財年';
const inThisYear=e=>{const [a,b]=fyRange(fyOf(TODAY));return e.date>=a&&e.date<=b};
// Accounts made before v3 used house/car-specific categories, plain-Chinese payment
// methods and a pseudo-asset for "no asset". Move them onto the general setup.
function migrateV2(st){
  const kindOf=id=>st.assets.find(a=>a.id===id)?.kind;
  const cats=defaultConfig().cats, known=new Set(cats.flatMap(c=>c.subs.map(x=>x.id)));
  const CATMAP={buy:'buy',fee:'fee',util:'util',ins:'ins',fix:'home',misc:'misc'};
  st.cats.forEach(c=>{const target=cats.find(x=>x.id===CATMAP[c.id]);
    c.subs.forEach(x=>{if(known.has(x.id)||x.id==='repair'||x.id==='purchase')return;
      if(target)target.subs.push(x);else{let t=cats.find(y=>y.id===c.id);if(!t){t={id:c.id,name:c.name,subs:[]};cats.push(t)}t.subs.push(x)}})});
  const subOf=(sub,asset)=>sub==='repair'?(kindOf(asset)==='car'?'carrepair':'homerepair'):sub==='purchase'?(kindOf(asset)==='car'?'carbuy':'housebuy'):sub;
  const METH={'銀行轉帳':'銀行轉帳 Bank Transfer','轉帳':'銀行轉帳 Bank Transfer','簽帳金融卡':'簽帳金融卡 Debit Card','信用卡':'信用卡 Credit Card','現金':'現金 Cash','自動扣款':'自動扣款 Direct Debit'};
  const mm=m=>METH[m]||m;
  const dropNone=st.assets.some(a=>a.id==='a_none'), fixAsset=a=>dropNone&&a==='a_none'?'':a;
  const cfg={v:4};CFG_KEYS.forEach(k=>cfg[k]=clean(st[k]??defaultConfig()[k]));
  Object.assign(cfg,{cats,methods:[...new Set(st.methods.map(mm))],assets:st.assets.filter(a=>!(dropNone&&a.id==='a_none')),
    bills:st.bills.map(b=>({...b,asset:fixAsset(b.asset),sub:subOf(b.sub,b.asset)})),currency:'AUD',font:st.font||'system'});
  const expenses=st.expenses.map(e=>({...e,sub:subOf(e.sub,e.asset),asset:fixAsset(e.asset),method:mm(e.method)}));
  return {cfg,expenses};
}
let S={...defaultConfig(),expenses:[],moves:[],icons:[]};
const clean=o=>JSON.parse(JSON.stringify(o));
const fail=e=>{console.error(e);toast('沒有存到雲端：'+(e.code||e.message))};
let cfgTimer, cfgDirty=false;
// settings changes are batched for 300 ms; until written, incoming copies must not overwrite them
function saveCfg(){cfgDirty=true;clearTimeout(cfgTimer);cfgTimer=setTimeout(()=>flushCfg().catch(fail),300)}
// write waiting settings now (before switching ledgers, leaving the app, or to report a save); resolves when the cloud has them
function flushCfg(){clearTimeout(cfgTimer);if(!cfgDirty)return Promise.resolve();cfgDirty=false;const c={v:4};CFG_KEYS.forEach(k=>c[k]=S[k]);return B.saveConfig(clean(c))}
/* Honest save messages. A write is only called saved once the cloud confirms it. Offline (or slow), Firestore keeps it
   on this device and sends it later, so that is what we say; if the cloud refuses it, the error is shown.
   committed() resolves 'ok' (in the cloud) or 'later' (kept on this device), and throws when refused. */
const LATER_MSG='已存在這台裝置，連上網路後會自動上傳';
function committed(ps){
  const all=Promise.all([].concat(ps));
  if(!navigator.onLine){all.catch(fail);return Promise.resolve('later')}
  return Promise.race([all.then(()=>'ok'),new Promise(ok=>setTimeout(()=>ok('later'),6000))]).then(r=>{if(r==='later')all.catch(fail);return r});
}
// a form's save button: show 儲存中…, wait for the write, then close and report, or keep the form open on an error
async function saveFlow(btn,ps,okMsg,after){
  const label=btn?.textContent;if(btn){btn.disabled=true;btn.textContent='儲存中…'}
  try{const r=await committed(ps);after?.();if(okMsg!=null)toast(r==='ok'?okMsg:LATER_MSG);return r} // okMsg null: the caller reports
  catch(e){console.error(e);if(btn){btn.disabled=false;btn.textContent=label}toast('沒有存到雲端：'+(e.code||e.message)+'。資料還在畫面上，可以再按一次');return 'err'}
}
// settings saved from a form: write now and say what really happened
function cfgSaved(msg){committed(flushCfg()).then(r=>toast(r==='ok'?msg:LATER_MSG),e=>fail(e))}

const subMap=()=>{const m={};S.cats.forEach(c=>c.subs.forEach(s=>m[s.id]={...s,cat:c}));return m};
const subName=id=>subMap()[id]?.name||'未分類';
const catOf=id=>subMap()[id]?.cat;
const assetOf=id=>S.assets.find(a=>a.id===id)||{name:'未指定資產',nick:'',kind:'other',folder:''};
const withAsset=(text,id)=>id?text+'・'+assetShort(id):text;
const matchAsset=(e,sel)=>sel==='all'||(sel==='none'?!e.asset:sel.startsWith('f:')?!!e.asset&&assetOf(e.asset).folder===sel.slice(2):e.asset===sel);
const buyName=()=>S.cats.find(c=>c.id==='buy')?.name||'購置';
// asset icons people can pick from; for places, the nickname is shown in lists instead of the long address
// asset icons: any icon from js/icons.js; for places, the nickname is shown in lists instead of the long address
const PLACE=['house','apartment','land','shop','company','office','factory','barn'];
// default icons for the built-in categories; people can pick their own (cat.icon / sub.icon)
const CAT_DEF={trip:'plane',life:'utensils',home:'house',util:'bolt',car:'car',ins:'shield',fee:'receipt',buy:'bag',misc:'dots',income:'income',ops:'company',taxes:'percent'};
const SUB_DEF={food:'utensils',grocery:'basket',shopping:'bag',medical:'medical',edu:'book',fun:'ticket',subscr:'subscr',rent:'key',mortgage:'bank',bodycorp:'apartment',council:'doc',homerepair:'wrench',garden:'sprout',
  elec:'bolt',water:'water',gas:'flame',internet:'wifi',phone:'phone',fuel:'fuel',parking:'parking',toll:'road',transit:'bus',service:'gear',carrepair:'wrench',rego:'plate',caracc:'box',license:'license',
  homeins:'shieldhome',carins:'shield',healthins:'heart',lifeins:'umbrella',stamp:'stamp',transferfee:'transfer',legal:'scale',firb:'bank',tax:'percent',housebuy:'house',carbuy:'car',deposit:'dollar',furniture:'sofa',other:'dots',
  salary:'cash',rentin:'key',interest:'chartup',refund:'refund',gift:'gift',otherin:'plusc',adsin:'billboard',farmin:'wheat',bankfee:'bank',wages:'team',contract:'contract',supplies:'box',ads:'ads',
  equip:'hammer',sales:'shop',bondin:'key',agentfee:'contract',flight:'plane',hotel:'bed',travelins:'umbrella',visa:'globe',kids:'baby',pet:'pet',parents:'family',renovate:'roller',property:'house',gst:'percent',incometax:'doc',landtax:'doc',othertax:'percent'};
const KCOLOR={ops:'car',taxes:'fee'};
// colour keys (--k-<key> in styles.css); a category can pick its own (cat.color)
const COLORS=['life','red','buy','rose','util','x','income','car','sky','home','indigo','ins','fee','misc'];
const catColor=id=>{const c=S.cats.find(x=>x.id===id);if(c?.color&&COLORS.includes(c.color))return c.color;const k=KCOLOR[id]||id;return ['life','home','util','car','ins','fee','buy','misc','income'].includes(k)?k:'x'};
const catDefault=id=>S.cats.find(x=>x.id===id)?.icon||CAT_DEF[id]||'tag';
const subDefault=(id,sub)=>SUB_DEF[sub]||catDefault(id);
function catKey(id,sub){const c=S.cats.find(x=>x.id===id),s=sub&&c?.subs.find(x=>x.id===sub);return s?.icon||(sub?subDefault(id,sub):catDefault(id))}
const badge=(key,color,small)=>`<span class="cic${small?' s':''}" style="--k:var(--k-${esc(color)})">${iconHTML(key)}</span>`;
// coloured category badge: the sub-category's icon, else the main category's
const catIcon=(id,small,sub)=>badge(catKey(id,sub),catColor(id),small);
const assetIcon=(kind,small)=>`<span class="cic${small?' s':''}" style="--k:var(--muted)">${iconHTML(kind)}</span>`;
// icon name from js/icons.js, or 'u:<id>' for an icon the person uploaded
// uploaded icons: this ledger's (S.icons, seen by everyone in it) plus the ones this person uploaded anywhere (MYICONS)
let MYICONS=[];
const allIcons=()=>{const have=new Set((S.icons||[]).map(i=>i.id));return [...(S.icons||[]),...MYICONS.filter(i=>!have.has(i.id))]};
// icons uploaded before they were kept per person: remember them for this person too
function syncMyIcons(){if(!USER||!canEdit())return;const mine=new Set(MYICONS.map(i=>i.id));
  (S.icons||[]).filter(i=>!mine.has(i.id)).forEach(i=>{const {id,...data}=i;MYICONS.push(i);B.putMyIcon(USER.uid,id,data).catch(()=>{})})}
// using one of my icons in this ledger: copy it in so the others in the ledger see it too
function useIcon(k){if(!k?.startsWith('u:')||!canEdit())return;const id=k.slice(2);if((S.icons||[]).some(i=>i.id===id))return;
  const ic=MYICONS.find(i=>i.id===id);if(!ic)return;const {id:_,...data}=ic;S.icons=[...(S.icons||[]),ic];B.putIcon(id,data).catch(fail)}
function iconHTML(k){if(k?.startsWith('u:')){const ic=allIcons().find(i=>i.id===k.slice(2));if(ic&&safeImg(ic.data))return `<img src="${esc(safeImg(ic.data))}" alt="" style="width:70%;height:70%;object-fit:contain">`;return isvg('other')}return isvg(hasIcon(k)?k:'other')}
const assetShort=id=>{const a=assetOf(id);return a.nick&&PLACE.includes(a.kind)?a.nick:a.name};
const jarOf=id=>S.jars.find(j=>j.id===id);
// jar kinds: cash (default), credit card (balance below 0 = owed), investment (counts as available only if j.avail)
const JTYPE={cash:['現金／存款','存款','piggy','home'],credit:['信用卡','信用卡','card','ins'],invest:['理財／投資','投資','stock','income']};
const jtype=j=>JTYPE[j?.type]?j.type:'cash';
const jarAvail=j=>jtype(j)==='cash'||(jtype(j)==='invest'&&!!j.avail);
const jarAlerts=j=>jarAvail(j);
// a jar's icon: library icon, uploaded icon ('u:id') or a text badge ('t:CBA')
function jarIcon(j,small){
  const t=jtype(j),c=j?.color||JTYPE[t][3],k=j?.icon||JTYPE[t][2];
  if(k.startsWith('t:')){const x=k.slice(2),n=[...x].reduce((a,ch)=>a+(/[\x00-\x7f]/.test(ch)?1:1.6),0);
    return `<span class="cic tb${small?' s':''}${n>2.4?' l3':''}${n>3.4?' l4':''}" style="--k:var(--k-${esc(c)})">${esc(x)}</span>`}
  return badge(k,c,small);
}
const srcLabel=id=>id===NONE?NONE_LABEL:(jarOf(id)?.name||'已刪除的罐子');
const shortPeriod=e=>e.ps&&e.pe?md(e.ps)+'–'+md(e.pe):'';
// title shown in lists: own name if given, otherwise just the category
const title=e=>e.name||subName(e.sub);
// longer label for text exports (request slip)
const fullName=e=>e.name||(subName(e.sub)+(e.ps&&e.pe?' '+shortPeriod(e):' '+md(e.date)));
function timing(e){if(!e.ps||!e.pe||!e.date)return '';if(e.date<=e.ps)return '預付';if(e.date>=e.pe)return '後付';return '期間中';}
// 報銷 (e.rb): money paid for someone else who pays it back; not your own spending, but it still left the jar
// 不記入收支 (e.nc): kept as a record only (and still moves the jar), left out of totals, budget, charts and reports
// counts: a record that goes into income / spending totals (home, month report, charts, list totals): paid, not 報銷, not 不記入收支
const counts=e=>e.status==='paid'&&!e.rb&&!e.nc;
const paid=()=>S.expenses.filter(counts);
const paidAll=()=>S.expenses.filter(e=>e.status==='paid');
const notBuy=e=>catOf(e.sub)?.id!=='buy';
// money in or out is decided by the category: categories marked kind 'in' are income
const isInSub=sub=>catOf(sub)?.kind==='in';
const isIn=e=>isInSub(e.sub);
const sv=e=>isIn(e)?+e.amount:-e.amount;            // signed: income +, spending −
const net=list=>list.reduce((t,e)=>t+(counts(e)?sv(e):0),0);   // same scope as paid(), so a month adds up the same everywhere
const netAll=list=>list.reduce((t,e)=>t+sv(e),0);                // every record given (the ticked ones in the list)
// what a total leaves out, e.g. "不含待繳 2・報銷 1"
const leftOut=list=>{const d=list.filter(e=>e.status!=='paid'&&!e.rb&&!e.nc).length,r=list.filter(e=>e.rb).length,n=list.filter(e=>e.nc&&!e.rb).length;
  const p=[d&&`待繳 ${d}`,r&&`報銷 ${r}`,n&&`不記入 ${n}`].filter(Boolean);return p.length?'不含'+p.join('・'):''};
const spent=list=>sum(list.filter(e=>!isIn(e)));
const earned=list=>sum(list.filter(isIn));

// a transfer between two jars is saved as two moves (out of one, into the other) that share m.xfer
const moveLabel=m=>m.note||(m.xfer?(m.kind==='in'?`從「${jarOf(m.peer)?.name||'已刪除的罐子'}」轉入`:`轉到「${jarOf(m.peer)?.name||'已刪除的罐子'}」`):(m.kind==='in'?'存入':'取出'));
function jarLedger(jid){
  const rows=[...S.moves.filter(m=>m.jar===jid).map(m=>({date:m.date,amount:m.kind==='in'?+m.amount:-m.amount,label:moveLabel(m),mv:m})),
    ...paidAll().filter(e=>e.src===jid).map(e=>({date:e.date,amount:sv(e),label:fullName(e),exp:e}))];
  rows.sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:(b.amount>0)-(a.amount>0));
  let bal=0; rows.forEach(r=>{bal+=r.amount;r.bal=bal}); return rows;
}
const jarBalance=jid=>{const l=jarLedger(jid);return l.length?l.at(-1).bal:0};

/* ---------- bill forecasts (statistics, no AI) ----------
   For one recurring bill, the next amount is
     base   = average of the last year of payments (the last 12 / 4 / 2 / 1 for monthly / quarterly / half-yearly / yearly bills)
   × season = average of payments made within a month of the same calendar month ÷ average of the last 12 months
              (only with at least 11 months of history, limited to 0.6–1.6)
   × trend  = 1 + yearly growth × years from the middle of the base period (limited to ±15% a year), where yearly growth is
              – with seasonal data (≥ 11 months): average of the last 12 months ÷ average of the 12 months before − 1
                (comparing whole years keeps seasons out of the trend; needs payments in both years)
              – otherwise: least-squares slope of amount over time ÷ the average amount (at least 4 payments over 6 months)
   A manual amount always wins; with no history the bill's initial budget is used.  */
const PER_YEAR={monthly:12,quarterly:4,half:2,yearly:1};
const mean=a=>a.length?a.reduce((t,x)=>t+x,0)/a.length:0;
const clamp=(x,lo,hi)=>Math.min(hi,Math.max(lo,x));
const dayNo=d=>Math.round(parse(d)/864e5);
const billHist=b=>paid().filter(e=>e.asset===b.asset&&e.sub===b.sub&&!isIn(e)).sort((x,y)=>x.date<y.date?-1:1);
function forecastFor(b,when){
  if(+b.manual>0)return {amount:+b.manual,method:'manual',label:'手動設定的金額',parts:[]};
  const all=billHist(b),h=all.filter(e=>diff(e.date,TODAY)<=730);
  if(!h.length)return +b.init>0?{amount:+b.init,method:'init',label:'初始預算（還沒有實際帳單）',parts:[]}:{amount:0,method:'none',label:'還沒有資料，請設定初始預算',parts:[]};
  const k=PER_YEAR[b.cycle]||12, recent=h.slice(-k), base=mean(recent.map(e=>+e.amount));
  const parts=[`最近 ${recent.length} 次平均 ${money(base)}`];
  if(h.length<3)return {amount:base,method:'avg',label:`最近 ${recent.length} 次的平均`,parts,base,season:1,growth:0,n:recent.length};
  const span=diff(h[0].date,h.at(-1).date);
  let season=1;
  if(k>1&&span>=330&&when){
    const tm=+when.slice(5,7),near=h.filter(e=>{const d=Math.abs(+e.date.slice(5,7)-tm);return Math.min(d,12-d)<=1});
    const year=h.filter(e=>diff(e.date,h.at(-1).date)<=365);
    if(near.length&&mean(year.map(e=>+e.amount))>0)season=clamp(mean(near.map(e=>+e.amount))/mean(year.map(e=>+e.amount)),0.6,1.6);
  }
  let growth=0,trendHow='';
  if(span>=330){
    const end=h.at(-1).date,y1=h.filter(e=>diff(e.date,end)<365),y0=h.filter(e=>{const d=diff(e.date,end);return d>=365&&d<730});
    if(y0.length>=Math.max(1,Math.ceil(k/2))&&y1.length>=Math.max(1,Math.ceil(k/2))&&mean(y0.map(e=>+e.amount))>0){growth=clamp(mean(y1.map(e=>+e.amount))/mean(y0.map(e=>+e.amount))-1,-0.15,0.15);trendHow='比前一年'}
  }else if(h.length>=4&&span>=180){trendHow='直線趨勢';
    const xs=h.map(e=>(dayNo(e.date)-dayNo(h[0].date))/365),ys=h.map(e=>+e.amount),mx=mean(xs),my=mean(ys);
    const sxx=xs.reduce((t,x)=>t+(x-mx)**2,0);
    if(sxx>0&&my>0)growth=clamp(xs.reduce((t,x,i)=>t+(x-mx)*(ys[i]-my),0)/sxx/my,-0.15,0.15);
  }
  const midDay=mean(recent.map(e=>dayNo(e.date))),yrs=when?(dayNo(when)-midDay)/365:0;
  const trend=clamp(1+growth*yrs,0.7,1.3);
  if(Math.abs(season-1)>=0.005)parts.push(`季節係數 ×${season.toFixed(2)}`);
  if(Math.abs(growth)>=0.005)parts.push(`${trendHow} ${growth>0?'+':''}${(growth*100).toFixed(0)}%／年`);
  return {amount:base*season*trend,method:'stat',label:parts.length>1?'歷史平均＋季節與趨勢':`最近 ${recent.length} 次的平均`,parts,base,season,growth,trend,n:recent.length};
}
// one plain line for lists: where the estimate comes from
const fcShort=f=>f.method==='manual'?'手動設定金額':f.method==='init'?'用初始預算':f.method==='none'?'還沒有資料':`依過去 ${f.n} 次預估`;
// next due date of a bill: an unpaid record (待繳) if there is one, else the last payment plus one cycle, else the first due date set by hand
// a bill due on the 29th–31st keeps that day: Jan 31 → Feb 28 → Mar 31, not → Mar 28 (months shorter than the day are clipped)
const snapDay=(s,day)=>{const [y,m]=s.split('-').map(Number);return `${y}-${pad(m)}-${pad(Math.min(day,new Date(y,m,0).getDate()))}`};
function billDay(b){
  if(b.first)return +b.first.slice(8);
  const c={};billHist(b).forEach(e=>{const d=+e.date.slice(8);c[d]=(c[d]||0)+1});
  const top=Object.entries(c).sort((x,y)=>y[1]-x[1]||y[0]-x[0])[0];return top?+top[0]:0;
}
const monthEnd=(s,day)=>day>=29&&+s.slice(8)>=28?snapDay(s,day):s; // only month-end clipping is undone
function nextDue(b){
  const due=S.expenses.find(e=>e.status==='due'&&e.asset===b.asset&&e.sub===b.sub);
  if(due)return {date:due.due||due.date,exp:due};
  const last=billHist(b).at(-1);
  if(last)return {date:monthEnd(addMonths(last.date,CYC[b.cycle][1]),billDay(b)),last};
  return b.first?{date:b.first}:null;
}
// every expected payment of a bill from its next due date until `end` (an unpaid record keeps its own amount)
function occurrences(b,end){
  const n=nextDue(b),step=CYC[b.cycle][1],out=[];if(!n||!step)return out;
  // every date is counted from the same starting date (not from the one before), so short months don't pull later ones earlier
  const day=Math.max(billDay(b),+n.date.slice(8)),at=i=>monthEnd(addMonths(n.date,i*step),day);
  let i=0,d=n.date;
  if(n.exp){out.push({date:d,amount:+n.exp.amount||forecastFor(b,d).amount,known:true});d=at(++i)}
  while(d<=end&&out.length<200){out.push({date:d,amount:forecastFor(b,d).amount});d=at(++i)}
  return out.filter(o=>o.date<=end);
}
function upcoming(){
  const out=[];
  S.expenses.filter(e=>e.status==='due').forEach(e=>out.push({kind:'due',date:e.due||e.date,amount:+e.amount||0,asset:e.asset,sub:e.sub,exp:e,src:e.src}));
  S.bills.filter(b=>b.on&&CYC[b.cycle][1]).forEach(b=>{
    if(out.some(o=>o.asset===b.asset&&o.sub===b.sub)) return;
    const n=nextDue(b);if(!n)return;
    const f=forecastFor(b,n.date);
    out.push({kind:'bill',date:n.date,amount:f.amount,asset:b.asset,sub:b.sub,bill:b,last:n.last,src:n.last?.src||S.budget?.jar||NONE,f});
  });
  return out.sort((a,b)=>a.date<b.date?-1:1);
}
// expected money in/out of one jar over the next N months, from recurring bills + bills marked 待繳
function forecast(jid,months){
  const end=addMonths(TODAY,months), items=[];
  upcoming().filter(u=>u.src===jid).forEach(u=>{
    const sg=isInSub(u.sub)?1:-1;
    if(u.kind==='due'){items.push({key:'d'+u.exp.id,label:withAsset(title(u.exp),u.asset),n:1,each:sg*u.amount,total:sg*u.amount,note:'已記待繳'});return}
    const occ=occurrences(u.bill,end);
    if(occ.length){const tot=sum(occ);items.push({key:u.bill.id,label:withAsset(subName(u.sub),u.asset),n:occ.length,each:sg*tot/occ.length,total:sg*tot,note:CYC[u.bill.cycle][0]})}
  });
  return items.sort((a,b)=>Math.abs(b.total)-Math.abs(a.total));
}

/* ---------- annual budget and savings plan ----------
   budget year = the ledger's financial year. For each recurring bill in the budget:
     actual   = payments already recorded this year (matched by asset + category, so each record counts once)
     forecast = expected payments from the next due date to the end of the year (see forecastFor)
   The yearly budget is (actual + forecast) × (1 + buffer), unless a budget was locked for the year. */
function budgetModel(){
  const B=S.budget||{},fy=fyOf(TODAY),[fs,fe]=fyRange(fy),buf=(+B.buffer||0)/100;
  const items=S.bills.filter(b=>b.on&&b.inBudget!==false&&!isInSub(b.sub)&&CYC[b.cycle][1]).map(b=>{
    const actual=sum(billHist(b).filter(e=>e.date>=fs&&e.date<=fe));
    const occ=occurrences(b,fe).filter(o=>o.date>=fs);
    const remaining=sum(occ);
    return {b,actual,occ,remaining,total:actual+remaining,f:forecastFor(b,occ[0]?.date||nextDue(b)?.date||TODAY)};
  });
  // other everyday spending: a manual monthly amount compared with spending that is not a recurring bill
  const extraM=+B.extra||0,billKeys=new Set(S.bills.map(b=>b.asset+'|'+b.sub));
  const otherActual=extraM?sum(paid().filter(e=>!isIn(e)&&notBuy(e)&&e.date>=fs&&e.date<=fe&&!billKeys.has(e.asset+'|'+e.sub))):0;
  const monthsLeft=Math.max(0,diff(TODAY,fe)/30.44);
  const other=extraM?{actual:otherActual,remaining:extraM*monthsLeft,total:otherActual+extraM*monthsLeft}:null;
  const actual=sum(items.map(i=>({amount:i.actual})))+(other?.actual||0);
  const remaining=sum(items.map(i=>({amount:i.remaining})))+(other?.remaining||0);
  const projected=actual+remaining, plan=B.plans?.[fy];
  const budget=plan?plan.total:projected*(1+buf);
  return {fy,fs,fe,buf,items,other,actual,remaining,projected,budget,locked:!!plan,plan,monthly:budget/12,variance:budget-projected};
}
// how much to put into the bill account each period so it never runs dry before a bill is due
const SAVE_EVERY={week:['每週',7],biweek:['每兩週',14],month:['每月',0],days:['自訂天數',0]};
function contributionDates(end){
  const B=S.budget||{},out=[];let d=TODAY;
  for(let i=0;d<=end&&i<1000;i++){out.push(d);d=B.every==='month'?addMonths(TODAY,i+1):addDays(TODAY,(i+1)*(B.every==='week'?7:B.every==='biweek'?14:Math.max(1,+B.days||30)))}
  return out;
}
function savingsPlan(model){
  const B=S.budget||{},jid=B.jar&&jarOf(B.jar)?B.jar:null,bal=jid?jarBalance(jid):0,end=addDays(addMonths(TODAY,12),-1);
  const events=S.bills.filter(b=>b.on&&b.inBudget!==false&&!isInSub(b.sub)&&CYC[b.cycle][1])
    .flatMap(b=>occurrences(b,end).map(o=>({...o,amount:o.amount*(1+model.buf),b}))).sort((a,b)=>a.date<b.date?-1:1);
  const dates=contributionDates(end),K=dates.length,need=sum(events);
  const avg=K?Math.max(0,(need-bal)/K):0;
  // the smallest equal amount that keeps the balance at or above zero on every due date
  let req=0,cum=0,tight=null;
  // tight: the due date that sets the amount, how much is due by then, and the biggest bill among those
  events.forEach((ev,i)=>{cum+=ev.amount;const k=dates.filter(d=>d<=ev.date).length||1,c=(cum-bal)/k;
    if(c>req){req=c;const upto=events.slice(0,i+1);tight={date:ev.date,cum,k,big:upto.reduce((a,x)=>x.amount>a.amount?x:a,upto[0])}}});
  const dp=cur()[2],per=Math.ceil(Math.max(avg,req)*10**dp)/10**dp;
  // month-by-month projection with that amount
  const months=[];let run=bal;
  for(let m=0;m<12;m++){const ms=addMonths(TODAY.slice(0,7)+'-01',m),me=addDays(addMonths(ms,1),-1);
    const inn=dates.filter(d=>d>=ms&&d<=me&&d>=TODAY).length*per,out=sum(events.filter(e=>e.date>=ms&&e.date<=me));
    run+=inn-out;months.push({m:ms.slice(0,7),inn,out,bal:run,bills:events.filter(e=>e.date>=ms&&e.date<=me)})}
  const [fs,fe]=fyRange(fyOf(TODAY));
  const saved=jid?sum(S.moves.filter(m=>m.jar===jid&&m.kind==='in'&&m.date>=fs&&m.date<=fe)):0;
  const low=months.reduce((a,x)=>x.bal<a.bal?x:a,months[0]||{bal:bal});
  return {jid,bal,events,need,K,avg,req,per,tight:req>avg+0.005?tight:null,months,saved,toSave:Math.max(0,need-bal),low};
}

/* ---------- ui helpers ---------- */
const main=document.getElementById('main');
let tab='home';
const F={asset:'all',cat:'all',period:'year',src:'all',flow:'all',q:'',pick:false,sel:new Set(),from:'',to:''};
const periods=()=>[['all','全部時間'],['month','本月'],['m3','近 3 個月'],['year',yearWord()],['lastyear',fyStart()===1?'去年':'上財年'],['custom','自訂期間…']];
// [first day, last day] for the list's time filter; null = no limit
function periodRange(){
  const y=+TODAY.slice(0,4), som=TODAY.slice(0,7)+'-01', eom=s=>addDays(addMonths(s.slice(0,7)+'-01',1),-1);
  switch(F.period){
    case 'month': return [som,eom(som)];
    case 'm3': return [addMonths(som,-2),eom(som)];
    case 'year': return fyRange(fyOf(TODAY));
    case 'lastyear': return fyRange(fyOf(TODAY)-1);
    case 'custom': return [F.from||'0000-01-01',F.to||'9999-12-31'];
    default: return null;
  }
}
const C={by:'sub',asset:'all',cat:'all',picks:{sub:['elec','water'],cat:[],asset:[]},slot:{'sub:elec':0,'sub:water':1},mode:'service',range:12};
const MAXS=6;
let setupTab='ledger', curJar=null;
function toast(msg){const t=document.createElement('div');t.className='toast';t.textContent=msg;document.body.appendChild(t);setTimeout(()=>t.remove(),1800)}
function topbar(t,sub,right=''){return `<header class="top"><div class="grow"><h1>${t}</h1>${sub?`<div class="sub">${sub}</div>`:''}</div>${right}</header>`}
const gearBtn=()=>`<button class="fsel sel lpill" data-act="ledgers" aria-label="切換帳本"><span class="ell">${esc(LEDGER?.name||'帳本')}</span>${CHEV}</button>`;
// pages that share a tab: 收支 = 明細 + 圖表, 資金 = 預算 + 存錢罐
const SUBNAV={list:[['list','明細'],['chart','圖表'],['report','月報']],budget:[['budget','預算'],['jar','存錢罐']]};
const GROUP_OF={list:'list',chart:'list',report:'list',budget:'budget',jar:'budget'},LAST_SUB={list:'list',budget:'budget'};
const subNav=()=>{const g=GROUP_OF[tab];return g?`<div class="seg subnav" role="tablist">${SUBNAV[g].map(([k,l])=>`<button data-tab="${esc(k)}" role="tab" aria-pressed="${esc(tab===k)}">${l}</button>`).join('')}</div>`:''};
function assetOptions(sel,withAll){
  let h=withAll?`<option value="all"${sel==='all'?' selected':''}>全部資產</option>`:`<option value=""${!sel?' selected':''}>不指定資產</option>`;
  const groups=S.folders.map(f=>({f,as:S.assets.filter(a=>a.folder===f.id&&(withAll||!a.archived||a.id===sel))})).filter(g=>g.as.length);
  const label=a=>esc(a.name)+(a.nick&&PLACE.includes(a.kind)?'（'+esc(a.nick)+'）':'');
  groups.forEach(({f,as})=>{
    if(!withAll){h+=`<optgroup label="${esc(f.name)}">`+as.map(a=>`<option value="${esc(a.id)}" data-kind="${esc(a.kind)}"${a.id===sel?' selected':''}>${label(a)}</option>`).join('')+`</optgroup>`;return}
    // filters: the group is selectable itself and its assets are indented under it (one group: just the assets)
    const sub=groups.length>1;
    if(sub) h+=`<option value="f:${esc(f.id)}"${sel==='f:'+f.id?' selected':''}>${esc(f.name)}</option>`;
    h+=as.map(a=>`<option value="${esc(a.id)}" data-kind="${esc(a.kind)}"${a.id===sel?' selected':''}>${sub?'　└ ':''}${label(a)}</option>`).join('');});
  if(withAll) h+=`<option value="none"${sel==='none'?' selected':''}>未指定資產</option>`;
  return h;
}
function subOptions(sel,withAll,kind){
  let h=withAll?`<option value="all"${sel==='all'?' selected':''}>全部類別</option>`:'';
  S.cats.filter(c=>!kind||(c.kind==='in')===(kind==='in')).forEach(c=>{
    if(withAll){h+=`<option value="c:${esc(c.id)}" data-cat="${esc(c.id)}"${sel==='c:'+c.id?' selected':''}>${esc(c.name)}</option>`+c.subs.map(s=>`<option value="${esc(s.id)}" data-cat="${esc(c.id)}" data-sub="${esc(s.id)}"${s.id===sel?' selected':''}>　└ ${esc(s.name)}</option>`).join('');return}
    if(c.subs.length) h+=`<optgroup label="${esc(c.name)}">`+c.subs.map(s=>`<option value="${esc(s.id)}" data-cat="${esc(c.id)}" data-sub="${esc(s.id)}"${s.id===sel?' selected':''}>${esc(s.name)}</option>`).join('')+`</optgroup>`;});
  return h;
}
const srcTag=e=>e.src===NONE?(isIn(e)?'':`<span class="src none">${NONE_LABEL}</span>`):`<span class="src">${ICON.jar}${esc(srcLabel(e.src))}</span>`;
function expRow(e,pick){
  const a=assetOf(e.asset),on=F.sel.has(e.id),per=shortPeriod(e);
  return `<button class="item" data-act="${esc(pick?'toggle':'edit')}" data-id="${esc(e.id)}">
    ${pick?`<span class="chk${on?' on':''}">${on?ICON.check:''}</span>`:catIcon(catOf(e.sub)?.id,false,e.sub)}
    <span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(title(e))}${e.asset?`<span class="muted" style="font-weight:500">・${esc(assetShort(e.asset))}</span>`:''}</span>
      <span class="meta"><span class="tiny muted">${md(e.date)}${per?`・用 ${per}`:''}</span>
        ${e.status==='due'?'<span class="pill due">待繳</span>':''}${e.nc?'<span class="pill">不記入收支</span>':''}${e.rb?(e.rb.done?'<span class="pill">已報銷</span>':`<span class="pill due">待收回${rbGot(e)?' '+money(rbLeft(e)):''}${e.rb.who?'・'+esc(e.rb.who):''}</span>`):''}${srcTag(e)}${e.flag&&canEdit()?'<span class="pill neg">待確認</span>':''}${(()=>{const n=(S.comments||[]).filter(c=>c.exp===e.id).length;return n?`<span class="pill">${ICON.chat}${n}</span>`:''})()}</span></span>
    <span class="amt num${isIn(e)?' pos':''}">${money(sv(e),true)}</span></button>`;
}
const jarNote=(j,bal)=>{const t=jtype(j);
  if(t==='credit')return bal<0?`目前欠 <b class="num">${money(-bal)}</b>`:'沒有欠款';
  if(t==='invest')return j.avail?'算進可用的錢':'不算進可用的錢';
  return bal<0?`餘額不足 <b class="num">${money(-bal)}</b>`:bal<j.alert?`快見底了，低於 <span class="num">${money0(j.alert)}</span>`:`還可以扣 <span class="num">${money(bal)}</span>`};
const jarBad=(j,bal)=>jtype(j)==='cash'&&bal<0;
function jarCard(j,mini){
  const bal=jarBalance(j.id);
  const note=jarNote(j,bal);
  return `<section class="card jar ${mini?'mini':''} ${jarBad(j,bal)?'neg':''}">
    <div class="row between"><span class="label jl">${jarIcon(j,true)}${esc(j.name)}・${JTYPE[jtype(j)][1]}</span><button class="btn sm ghost" data-act="openjar" data-id="${esc(j.id)}">明細 ›</button></div>
    <div class="bal num">${money(bal)}</div><div class="note">${note}</div>
    <div class="acts"><button class="btn primary sm" data-act="request" data-eo data-id="${esc(j.id)}">匯出明細</button><button class="btn sm" data-act="deposit" data-eo data-id="${esc(j.id)}">存入</button><button class="btn sm" data-act="adjust" data-eo data-id="${esc(j.id)}">取出</button>${S.jars.length>1?`<button class="btn sm" data-act="xfer" data-eo data-id="${esc(j.id)}">互轉</button>`:''}</div>
  </section>`;
}

/* ---------- home ---------- */
function renderHome(){
  const d=new Date(), y=TODAY.slice(0,4), ym=TODAY.slice(0,7);
  const ops=paid().filter(notBuy);
  const mL=ops.filter(e=>e.date.startsWith(ym)), yL=ops.filter(inThisYear), anyIn=paid().some(isIn);
  const tile=(label,l)=>`<div class="card tile"><div class="label">${label}${anyIn?'收支':'花費'}</div><div class="v num${net(l)>0?' pos':''}">${money(net(l),true)}</div>
    <div class="tiny faint">${anyIn?`<span style="white-space:nowrap">收入 <span class="num">${money0(earned(l))}</span></span>・<span style="white-space:nowrap">支出 <span class="num">${money0(-spent(l))}</span></span>`:`不含${esc(buyName())}類`}</div></div>`;
  const up=upcoming().filter(u=>diff(TODAY,u.date)<=45).slice(0,6);
  const flags=S.expenses.filter(e=>e.flag).length;
  const pinned=S.jars.filter(j=>j.pin);
  const upHtml=up.length?up.map(u=>{const n=diff(TODAY,u.date);
      const state=n<0?`<span class="pill neg">已過 ${-n} 天，還沒記</span>`:u.kind==='due'?`<span class="pill due">待繳</span>`:(u.bill.mode==='post'?'<span class="pill">後付・帳單快出來了</span>':'<span class="pill">預付</span>');
      const quick=canEdit()&&n<=14?`<button class="btn sm quick" data-act="quick" data-k="${esc(u.kind)}" data-id="${esc(u.kind==='due'?u.exp.id:u.bill.id)}">${u.kind==='due'?'已繳':'記下'}</button>`:'';
      return `<div class="uprow"><button class="item" data-act="${esc(u.kind==='due'?'edit':'addfrom')}" data-id="${esc(u.kind==='due'?u.exp.id:u.bill.id)}">
        <span class="when"><b class="num">${md(u.date)}</b><span>${n===0?'今天':n>0?n+' 天後':'星期'+WEEK[parse(u.date).getDay()]}</span></span>
        <span class="grow"><span style="display:block;font-weight:600" class="ell">${esc(subName(u.sub))}${u.asset?`<span class="muted" style="font-weight:500">・${esc(assetShort(u.asset))}</span>`:''}</span><span class="meta">${state}</span></span>
        <span class="amt num muted">${u.kind==='due'?'':'約 '}${money(isInSub(u.sub)?u.amount:-u.amount,true)}</span></button>${quick}</div>`}).join(''):'<div class="empty">接下來 45 天沒有要繳的帳單</div>';
  const groups=S.folders.map(f=>({f,as:S.assets.filter(a=>a.folder===f.id&&!a.archived)})).filter(g=>g.as.length);
  const card=a=>{const es=paid().filter(e=>e.asset===a.id);const last=es.sort((x,z)=>x.date<z.date?1:-1)[0];
    return `<button class="asset" data-act="assetlist" data-id="${esc(a.id)}"><span class="row"><span class="dot" style="width:30px;height:30px">${iconHTML(a.kind)}</span><span class="tiny muted ell grow">${esc(a.nick||'')}</span></span>
      <span class="nm">${esc(a.name)}</span><span class="v num">${money0(net(es.filter(e=>notBuy(e)&&inThisYear(e))))}</span><span class="tiny faint">${yearWord()}・${last?'最近 '+md(last.date)+' '+esc(subName(last.sub)):'還沒有紀錄'}</span></button>`};
  const folders=groups.length?groups.map(g=>`<div>${groups.length>1?`<div class="gh" style="padding-top:0"><span>${esc(g.f.name)}</span><span class="num">${money0(net(ops.filter(e=>inThisYear(e)&&g.as.some(a=>a.id===e.asset))))}／${yearWord()}</span></div>`:''}<div class="agrid">${g.as.map(card).join('')}</div></div>`).join('')
    :`<div class="card empty">還沒有資產。<br>房子、車子或任何想分開記帳的東西都可以設成資產，這是選填的。<br><button class="btn sm ghost" style="margin-top:8px" data-act="goassets" data-eo>新增資產</button></div>`;
  main.innerHTML=topbar(`${d.getMonth()+1}月${d.getDate()}日 星期${WEEK[d.getDay()]}`,syncLabel(),gearBtn())+`
  <div class="homegrid"><div class="stack">
    ${homeBanners()}
    ${pinned.length?`<div class="jarcards">${pinned.map(j=>jarCard(j)).join('')}</div>`:`<button class="card pad row" data-tab="jar" style="text-align:left"><span class="dot">${ICON.pin}</span><span class="grow small muted">首頁沒有釘選存錢罐。到存錢罐頁面按「釘選到首頁」</span><span class="muted">›</span></button>`}
    <div class="tiles">
      ${tile(`${d.getMonth()+1} 月`,mL)}
      ${tile(fyStart()===1?`${y} 年`:fyLabel(fyOf(TODAY)),yL)}
    </div>
    ${LEDGERS.length>1?`<button class="card pad row" data-act="allledgers" style="text-align:left;padding-block:10px"><span class="dot">${isvg('layers')}</span><span class="grow"><b class="small">全部帳本總覽</b><span class="tiny muted" style="display:block">${LEDGERS.map(l=>esc(l.name)).join('、')}合起來看</span></span><span class="muted">›</span></button>`:''}
    ${flags&&canEdit()?`<button class="card pad row" data-act="goreview" data-eo style="text-align:left;border-color:var(--warn)"><span class="dot" style="background:var(--warn-soft);color:var(--warn)">${ICON.bell}</span><span class="grow"><b>${flags} 筆匯入資料要請你確認</b><span class="tiny muted" style="display:block">匯入時發現可能有問題的資料，點進去逐筆確認</span></span><span class="muted">›</span></button>`:''}
    ${rbCard()}
    <section class="card"><div class="row between pad" style="padding-bottom:6px"><h2 class="h2">接下來要繳</h2><button class="btn sm ghost" data-act="gobills" data-eo>提醒設定</button></div><div class="list">${upHtml}</div></section>
  </div>
  <div class="stack"><div class="row between" style="padding:4px 4px 0"><h2 class="h2">我的資產</h2><button class="btn sm ghost" data-act="goassets" data-eo>管理</button></div><div class="folders">${folders}</div></div></div>`;
}

/* ---------- list ---------- */
function filtered(){
  const y=TODAY.slice(0,4), ym=TODAY.slice(0,7), q=F.q.trim().toLowerCase();
  const range=periodRange();
  return S.expenses.filter(e=>{
    if(!matchAsset(e,F.asset)) return false;
    if(F.cat!=='all'){ if(F.cat.startsWith('c:')){ if(catOf(e.sub)?.id!==F.cat.slice(2)) return false;} else if(e.sub!==F.cat) return false;}
    if(F.src!=='all'&&e.src!==F.src) return false;
    if(F.flow!=='all'&&(F.flow==='in')!==isIn(e)) return false;
    if(range&&(e.date<range[0]||e.date>range[1])) return false;
    if(q&&!(title(e)+' '+e.note+' '+(e.orig||'')+' '+subName(e.sub)+' '+assetOf(e.asset).name+' '+assetOf(e.asset).nick).toLowerCase().includes(q)) return false;
    return true;}).sort((a,b)=>a.date<b.date?1:a.date>b.date?-1:0);
}
function renderList(keepFocus){
  const rows=filtered();
  const groups={}; rows.forEach(e=>{(groups[e.date.slice(0,7)]??=[]).push(e)});
  const selRows=S.expenses.filter(e=>F.sel.has(e.id));
  main.innerHTML=topbar('收支',`${rows.length} 筆`,`<button class="iconbtn" data-act="pickmode" aria-pressed="${esc(F.pick)}" aria-label="勾選計算" style="${esc(F.pick?'background:var(--accent);color:var(--accent-ink);border-color:var(--accent)':'')}">${ICON.pick}</button>${gearBtn()}`)+subNav()+`
  <div class="stack">
    <input id="q" class="search" type="search" placeholder="搜尋名稱、備註、資產…" value="${esc(F.q)}">
    <div class="filters">
      <select id="fa" data-title="資產" class="sel${F.asset!=='all'?' on':''}">${assetOptions(F.asset,true)}</select>
      <select id="fc" data-title="類別" class="sel${F.cat!=='all'?' on':''}">${subOptions(F.cat,true)}</select>
      <select id="fp" data-title="時間" class="sel${F.period!=='all'?' on':''}">${periods().map(([v,l])=>`<option value="${esc(v)}"${F.period===v?' selected':''}>${l}</option>`).join('')}</select>
      <select id="fw" data-title="收入或支出" class="sel${F.flow!=='all'?' on':''}"><option value="all">收入和支出</option><option value="out"${F.flow==='out'?' selected':''}>只看支出</option><option value="in"${F.flow==='in'?' selected':''}>只看收入</option></select>
      <select id="fy" data-title="扣款來源" class="sel${F.src!=='all'?' on':''}"><option value="all">扣款來源：全部</option>${S.jars.map(j=>`<option value="${esc(j.id)}"${F.src===j.id?' selected':''}>存錢罐：${esc(j.name)}</option>`).join('')}<option value="${esc(NONE)}"${F.src===NONE?' selected':''}>${NONE_LABEL}</option></select>
    </div>
    ${F.period==='custom'?`<div class="inline"><span class="small muted">從</span><input id="ffrom" class="search" type="date" value="${esc(F.from)}" style="width:auto"><span class="small muted">到</span><input id="fto" class="search" type="date" value="${esc(F.to)}" style="width:auto"></div>`:''}
    <div class="card sumbar"><div><div class="label">篩選結果合計</div><div class="tiny faint">${rows.length} 筆${leftOut(rows)?'・'+leftOut(rows):''}${F.pick?'・點選項目來勾選':''}</div></div><div class="v num">${money(net(rows),true)}</div></div>
    ${rows.length?Object.entries(groups).map(([m,es])=>`<div><div class="gh"><span>${m.slice(0,4)} 年 ${+m.slice(5)} 月</span><span class="num">${money(net(es),true)}</span></div><div class="card list">${es.map(e=>expRow(e,F.pick)).join('')}</div></div>`).join(''):'<div class="card empty">沒有符合條件的開銷</div>'}
  </div>
  ${F.pick?`<div class="picktray"><div class="card sumbar"><div><div class="tiny muted">已勾選 ${selRows.length} 筆${selRows.some(e=>!counts(e))?'・含待繳／報銷／不記入':''}</div><div class="v num">${money(netAll(selRows),true)}</div></div><div class="inline"><button class="btn sm" data-act="pickall">全選這些</button><button class="btn sm" data-act="pickclear">清除</button></div></div>${selRows.length&&canEdit()?'<div class="row pbatch"><button class="btn sm grow" data-act="pickedit">批次修改</button><button class="btn sm grow" data-act="pickdel">刪除</button></div>':''}</div></div>`:''}`;
  const q=document.getElementById('q');
  q.oninput=()=>{F.q=q.value;renderList(true)};
  if(keepFocus){q.focus();q.setSelectionRange(q.value.length,q.value.length)}
  [['fa','asset'],['fc','cat'],['fy','src'],['fw','flow']].forEach(([id,k])=>document.getElementById(id).onchange=ev=>{F[k]=ev.target.value;renderList()});
  document.getElementById('fp').onchange=ev=>{F.period=ev.target.value;
    if(F.period==='custom'&&!F.from){F.from=TODAY.slice(0,7)+'-01';F.to=TODAY}
    renderList()};
  [['ffrom','from'],['fto','to']].forEach(([id,k])=>{const el=document.getElementById(id);if(el)el.onchange=()=>{F[k]=el.value;renderList()}});
}

/* ---------- chart ---------- */
function monthly(exps,mode){
  const m={};
  exps.forEach(e=>{
    if(mode==='service'&&e.ps&&e.pe&&e.pe>=e.ps){
      const n=diff(e.ps,e.pe)+1,per=e.amount/n;const d=parse(e.ps);
      for(let i=0;i<n;i++){const k=iso(d).slice(0,7);m[k]=(m[k]||0)+per;d.setDate(d.getDate()+1)}
    } else { const k=e.date.slice(0,7); m[k]=(m[k]||0)+(+e.amount); }
  });
  return m;
}
function monthsRange(range,first){
  const end=TODAY.slice(0,7);let start;
  if(range==='all') start=first||end; else start=addMonths(end+'-01',-(range-1)).slice(0,7);
  const out=[];let k=start+'-01';while(k.slice(0,7)<=end){out.push(k.slice(0,7));k=addMonths(k,1)}return out;
}
// what can be compared in each mode: [{key, id, name, group?, test(e)}]
function chartChoices(){
  if(C.by==='cat') return [{id:'all',name:`全部支出（不含${buyName()}）`,test:e=>notBuy(e)&&!isIn(e)},...(paid().some(isIn)?[{id:'allin',name:'全部收入',inc:true,test:isIn}]:[]),...S.cats.map(c=>({id:c.id,name:c.name,inc:c.kind==='in',icon:catIcon(c.id,true),test:e=>catOf(e.sub)?.id===c.id}))];
  if(C.by==='asset') return [...S.assets.filter(a=>!a.archived||S.expenses.some(e=>e.asset===a.id)).map(a=>({id:a.id,name:assetShort(a.id),icon:assetIcon(a.kind,true),test:e=>e.asset===a.id&&!isIn(e)})),{id:'none',name:'未指定資產',test:e=>!e.asset&&!isIn(e)}];
  return S.cats.flatMap(c=>c.subs.map(x=>({id:x.id,name:x.name,group:c.name,cat:c.id,inc:c.kind==='in',icon:catIcon(c.id,true,x.id),test:e=>e.sub===x.id})));
}
function renderChart(){
  const pool=paid().filter(e=>C.by==='asset'?(C.cat==='all'||(C.cat.startsWith('c:')?catOf(e.sub)?.id===C.cat.slice(2):e.sub===C.cat)):matchAsset(e,C.asset));
  const choices=chartChoices(), picks=C.picks[C.by];
  // first visit to a mode: start with the two biggest in the chosen time range (big purchases left out)
  if(!picks.length){const from=C.range==='all'?'':addMonths(TODAY.slice(0,7)+'-01',-(C.range-1)),tot=c=>sum(pool.filter(e=>e.date>=from&&c.test(e)));choices.filter(c=>c.id!=='all'&&c.id!=='buy'&&c.cat!=='buy'&&!c.inc).map(c=>[c,tot(c)]).filter(x=>x[1]>0).sort((a,b)=>b[1]-a[1]).slice(0,2).forEach(([c])=>{picks.push(c.id);slotFor(c.id)})}
  const chip=c=>{const on=picks.includes(c.id),k=C.slot[C.by+':'+c.id];return `<button class="chip" data-act="csub" data-id="${esc(c.id)}" aria-pressed="${esc(on)}" style="${esc(on?`border-color:var(--s${k+1})`:'')}">${on?`<i style="background:var(--s${k+1})"></i>`:(c.icon||'')}<span style="color:var(--ink)">${esc(c.name)}</span></button>`};
  const groups=[];choices.forEach(c=>{const g=groups.find(x=>x.name===c.group);if(g)g.items.push(c);else groups.push({name:c.group,items:[c]})});
  const chips=groups.map(g=>`<div class="stack" style="gap:6px">${g.name?`<div class="tiny muted" style="font-weight:600">${esc(g.name)}</div>`:''}<div class="chips">${g.items.map(chip).join('')}</div></div>`).join('');
  const series=picks.map(id=>choices.find(c=>c.id===id)).filter(Boolean).map(c=>({id:c.id,name:c.name,sg:c.inc?1:-1,color:`var(--s${C.slot[C.by+':'+c.id]+1})`,m:monthly(pool.filter(c.test),C.mode)}));
  const firstAll=series.flatMap(s=>Object.keys(s.m)).sort()[0];
  const months=monthsRange(C.range,firstAll);
  while(months.length>2&&series.every(s=>!(s.m[months.at(-1)]>0)))months.pop();
  series.forEach(s=>{s.v=months.map(k=>s.m[k]||0);s.total=s.v.reduce((a,b)=>a+b,0);s.avg=s.total/months.length;s.max=Math.max(0,...s.v);s.maxAt=months[s.v.indexOf(s.max)]});
  const filterSel=C.by==='asset'?`<select id="ccat" data-title="只看這個類別" class="sel${C.cat!=='all'?' on':''}">${subOptions(C.cat,true)}</select>`:`<select id="ca" data-title="只看這個資產" class="sel${C.asset!=='all'?' on':''}">${assetOptions(C.asset,true)}</select>`;
  const pickedChips=series.map(x=>`<button class="chip" data-act="csub" data-id="${esc(x.id)}" aria-label="移除 ${esc(x.name)}" style="border-color:${esc(x.color)}"><i style="background:${esc(x.color)}"></i><span style="color:var(--ink)">${esc(x.name)}</span><span class="faint" aria-hidden="true">×</span></button>`).join('');
  main.innerHTML=topbar('收支','每月金額比較',gearBtn())+subNav()+`
  <div class="stack">
    <div class="filters">
      <select id="cby" data-title="比較什麼" class="sel on">${[['sub','比較小類'],['cat','比較大類'],['asset','比較資產']].map(([v,l])=>`<option value="${esc(v)}"${C.by===v?' selected':''}>${l}</option>`).join('')}</select>
      ${filterSel}
      <select id="cmode" data-title="怎麼算月份" class="sel">${[['service','按使用期間'],['paid','按付款日']].map(([v,l])=>`<option value="${esc(v)}"${C.mode===v?' selected':''}>${l}</option>`).join('')}</select>
      <select id="crange" data-title="時間範圍" class="sel">${[['12','近 12 個月'],['24','近 24 個月'],['all','全部']].map(([v,l])=>`<option value="${esc(v)}"${String(C.range)===v?' selected':''}>${l}</option>`).join('')}</select>
    </div>
    <div class="filters" style="padding-top:0;flex-wrap:wrap">${pickedChips}<button class="chip addchip" data-act="cpick">＋ 選擇項目</button></div>
    ${series.length?`<div class="card pad stack" style="gap:6px">
      <div class="chartwrap" id="cw"></div>
      <div class="tiny faint">${C.mode==='service'?'按使用期間：帳單金額平均分到它涵蓋的月份':'按付款日：金額算在付款的月份'}・圖上是金額大小</div>
    </div>
    <div class="stats">${series.map(s=>`<div class="card tile"><div class="row"><i style="width:10px;height:10px;border-radius:50%;background:${esc(s.color)};display:inline-block;flex:none"></i><span class="label ell">${esc(s.name)}</span></div><div class="v num">${money(s.sg*s.total)}</div><div class="tiny muted">月平均 <span class="num">${money(s.sg*s.avg)}</span>・最多在 <span class="num">${s.max&&s.maxAt?+s.maxAt.slice(5)+'月':'—'}</span></div></div>`).join('')}</div>
    <div class="card scrollx"><table class="tbl num"><thead><tr><th>月份</th>${series.map(s=>`<th>${esc(s.name)}</th>`).join('')}</tr></thead><tbody>
      ${months.map((k,i)=>({k,i})).reverse().map(({k,i})=>`<tr><td>${k.replace('-','/')}</td>${series.map(s=>{const v=s.v[i],p=i?s.v[i-1]:null;const dlt=p!=null&&p>0&&v>0?(v-p)/p*100:null;
        return `<td>${v?money(s.sg*v):'<span class="faint">—</span>'}${dlt!=null&&Math.abs(dlt)>=1?` <span class="${esc(dlt>0?'up':'down')}">${dlt>0?'▲':'▼'}${Math.abs(dlt).toFixed(0)}%</span>`:''}</td>`}).join('')}</tr>`).join('')}
    </tbody></table></div>`:'<div class="card empty">按「＋ 選擇項目」挑要比較的類別或資產</div>'}
  </div>`;
  const ca=document.getElementById('ca');if(ca)ca.onchange=ev=>{C.asset=ev.target.value;renderChart()};
  document.getElementById('cby').onchange=ev=>{C.by=ev.target.value;renderChart()};
  document.getElementById('cmode').onchange=ev=>{C.mode=ev.target.value;renderChart()};
  document.getElementById('crange').onchange=ev=>{C.range=ev.target.value==='all'?'all':+ev.target.value;renderChart()};
  C._chips=chips;
  const cc=document.getElementById('ccat');if(cc)cc.onchange=ev=>{C.cat=ev.target.value;renderChart()};
  if(series.length) drawChart(document.getElementById('cw'),months,series);
}
// choose what to compare: the same chips as before, in a sheet
function chartPicker(){
  openSheet('選擇要比較的項目',`<div class="hint" style="margin-bottom:8px">最多同時 ${MAXS} 項，點一下選取或取消。</div><div class="stack" id="cpk">${C._chips||''}</div>`,root=>{
    root.querySelector('#cpk').addEventListener('click',ev=>{const b=ev.target.closest('[data-act=csub]');if(!b)return;ev.stopPropagation();
      const p=C.picks[C.by],id=b.dataset.id,i=p.indexOf(id);if(i>=0)p.splice(i,1);else{if(p.length>=MAXS){toast(`最多同時比較 ${MAXS} 項`);return}p.push(id);slotFor(id)}
      renderChart();root.querySelector('#cpk').innerHTML=C._chips});
    root.querySelector('#cpdone').onclick=closeSheet;
  },{label:'完成',id:'cpdone'});
}
// colours stay with an item while it is picked (lowest free colour)
function slotFor(id){const used=C.picks[C.by].filter(x=>x!==id).map(x=>C.slot[C.by+':'+x]);const k=C.by+':'+id;if(C.slot[k]==null||used.includes(C.slot[k]))C.slot[k]=[...Array(MAXS).keys()].find(n=>!used.includes(n));return C.slot[k]}
function niceMax(v){if(v<=0)return 100;const p=Math.pow(10,Math.floor(Math.log10(v)));const n=v/p;return (n<=1?1:n<=2?2:n<=2.5?2.5:n<=5?5:10)*p}
function drawChart(el,months,series){
  const W=Math.max(300,el.clientWidth),H=Math.round(Math.min(300,Math.max(210,W*.42))),L=52,R=10,T=10,B=26;
  const max=niceMax(Math.max(...series.flatMap(s=>s.v)));
  const x=i=>L+(months.length<2?0:i*(W-L-R)/(months.length-1)), y=v=>T+(H-T-B)*(1-v/max);
  let g='';for(let i=0;i<=4;i++){const v=max*i/4;g+=`<line x1="${esc(L)}" x2="${esc(W-R)}" y1="${esc(y(v))}" y2="${esc(y(v))}" stroke="var(--line)" stroke-width="1"/><text x="${esc(L-8)}" y="${esc(y(v)+4)}" text-anchor="end" font-size="11" fill="var(--faint)">${v>=1000?(v/1000).toFixed(v%1000?1:0)+'k':Math.round(v)}</text>`}
  const step=Math.ceil(months.length/(W<500?6:12));
  months.forEach((k,i)=>{if(i%step===0) g+=`<text x="${esc(x(i))}" y="${esc(H-6)}" text-anchor="middle" font-size="11" fill="var(--faint)">${k.slice(5)==='01'||i===0?k.slice(2,4)+'/':''}${+k.slice(5)}</text>`});
  const lines=series.map(s=>{const pts=s.v.map((v,i)=>x(i).toFixed(1)+','+y(v).toFixed(1));const li=s.v.length-1;
    return `<polyline fill="none" stroke="${esc(s.color)}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round" points="${esc(pts.join(' '))}"/>`+
      s.v.map((v,i)=>v>0&&months.length<=24?`<circle cx="${esc(x(i))}" cy="${esc(y(v))}" r="${esc(i===li?4:2.5)}" fill="${esc(s.color)}" stroke="var(--surface)" stroke-width="2"/>`:'').join('')}).join('');
  el.innerHTML=`<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="每月金額折線圖">${g}${lines}<line id="xh" x1="0" x2="0" y1="${esc(T)}" y2="${esc(H-B)}" stroke="var(--muted)" stroke-dasharray="3 3" visibility="hidden"/><rect x="${esc(L)}" y="0" width="${esc(W-L-R)}" height="${esc(H)}" fill="transparent"/></svg><div class="tip" hidden></div>`;
  const svg=el.querySelector('svg'),tip=el.querySelector('.tip'),xh=el.querySelector('#xh');
  const move=ev=>{const r=svg.getBoundingClientRect(),px=(ev.clientX-r.left)*W/r.width;
    const i=Math.max(0,Math.min(months.length-1,Math.round((px-L)/((W-L-R)/Math.max(1,months.length-1)))));
    xh.setAttribute('x1',x(i));xh.setAttribute('x2',x(i));xh.setAttribute('visibility','visible');
    tip.hidden=false;tip.innerHTML=`<div style="font-weight:700;margin-bottom:4px">${months[i].replace('-',' 年 ')} 月</div>`+series.map(s=>`<div class="r"><span><i style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${esc(s.color)};margin-right:6px"></i>${esc(s.name)}</span><b class="num">${money(s.v[i])}</b></div>`).join('');
    const sx=x(i)*r.width/W;tip.style.left=Math.min(r.width-tip.offsetWidth,Math.max(0,sx+12>r.width-tip.offsetWidth?sx-tip.offsetWidth-12:sx+12))+'px';tip.style.top='8px'};
  svg.addEventListener('pointermove',move);svg.addEventListener('pointerdown',move);
  svg.addEventListener('pointerleave',()=>{tip.hidden=true;xh.setAttribute('visibility','hidden')});
}

/* ---------- monthly report ----------
   One month of one ledger (optionally one asset or group): income, spending and net with the month before and the
   financial year to date; each jar's opening balance, money in, money out and closing balance; spending and income by
   category; totals per asset; unpaid bills; next month's expected bills; and every record of the month. */
const RP={month:addMonths(TODAY.slice(0,7)+'-01',-1).slice(0,7),asset:'all',photos:true};
function monthReport(ym,assetSel){
  const ms=ym+'-01',me=addDays(addMonths(ms,1),-1),pms=addMonths(ms,-1),pme=addDays(ms,-1),[fs]=fyRange(fyOf(ms));
  const inSel=e=>matchAsset(e,assetSel),inRange=(a,b)=>e=>e.date>=a&&e.date<=b;
  const rows=paid().filter(e=>inSel(e)&&inRange(ms,me)(e)).sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:0);
  const prev=paid().filter(e=>inSel(e)&&inRange(pms,pme)(e)),ytd=paid().filter(e=>inSel(e)&&inRange(fs,me)(e));
  const tot=l=>({income:earned(l),spend:spent(l),net:earned(l)-spent(l)});
  const group=(list,inc)=>S.cats.filter(c=>(c.kind==='in')===inc).map(c=>{const subs=c.subs.map(x=>({id:x.id,name:x.name,amount:sum(list.filter(e=>e.sub===x.id))})).filter(x=>x.amount>0);
    return {id:c.id,name:c.name,amount:sum(subs),subs}}).filter(c=>c.amount>0).sort((a,b)=>b.amount-a.amount);
  const spendCats=group(rows.filter(e=>!isIn(e)),false),incomeCats=group(rows.filter(isIn),true);
  const assetIds=[...new Set(rows.map(e=>e.asset||''))];
  const assets=S.folders.flatMap(f=>S.assets.filter(a=>a.folder===f.id&&assetIds.includes(a.id)).map(a=>({group:f.name,id:a.id,name:a.name,...tot(rows.filter(e=>e.asset===a.id))})))
    .concat(assetIds.includes('')?[{group:'',id:'',name:'未指定資產',...tot(rows.filter(e=>!e.asset))}]:[]);
  // jars are whole accounts, so their balances ignore the asset filter
  const jars=S.jars.map(j=>{const l=jarLedger(j.id),before=l.filter(r=>r.date<ms),inM=l.filter(r=>r.date>=ms&&r.date<=me);
    const open=before.length?before.at(-1).bal:0,inn=inM.filter(r=>r.amount>0).reduce((t,r)=>t+r.amount,0),out=-inM.filter(r=>r.amount<0).reduce((t,r)=>t+r.amount,0);
    return {id:j.id,name:j.name,open,inn,out,close:open+inn-out}}).filter(j=>j.open||j.inn||j.out);
  const due=S.expenses.filter(e=>e.status==='due'&&inSel(e)&&(e.due||e.date)<=me).sort((a,b)=>(a.due||a.date)<(b.due||b.date)?-1:1);
  const nms=addMonths(ms,1),nme=addDays(addMonths(nms,1),-1);
  const next=S.bills.filter(b=>b.on&&CYC[b.cycle][1]&&(assetSel==='all'||matchAsset({asset:b.asset},assetSel))).flatMap(b=>occurrences(b,nme).filter(o=>o.date>=nms).map(o=>({...o,b,inc:isInSub(b.sub)}))).sort((a,b)=>a.date<b.date?-1:1);
  return {ym,ms,me,label:`${+ym.slice(0,4)} 年 ${+ym.slice(5)} 月`,assetLabel:assetSel==='all'?'全部資產':assetSel==='none'?'未指定資產':assetSel.startsWith('f:')?`分組：${S.folders.find(f=>'f:'+f.id===assetSel)?.name||''}`:assetOf(assetSel).name,
    rows,cur:tot(rows),prev:tot(prev),ytd:tot(ytd),ytdLabel:`${fyLabel(fyOf(ms))}累計（${slash(fs)} 起）`,spendCats,incomeCats,assets,jars,due,next};
}
const pctTxt=(a,b)=>b>0?`${a>=b?'+':''}${((a-b)/b*100).toFixed(0)}%`:'';
function renderReport(){
  const R=monthReport(RP.month,RP.asset),c=R.cur,p=R.prev;
  const tile=(label,v,note,cls='')=>`<div class="card tile"><div class="label">${label}</div><div class="v num ${cls}">${v}</div>${note?`<div class="tiny faint">${note}</div>`:''}</div>`;
  const catBlock=(cats,total,inc)=>cats.map(k=>`<div class="rp-cat"><div class="row">${catIcon(k.id,true)}<b class="grow">${esc(k.name)}</b><span class="tiny muted">${total?(k.amount/total*100).toFixed(0):0}%</span><b class="num ${inc?'pos':''}">${money(inc?k.amount:-k.amount,inc)}</b></div>
    <div class="bar"><i style="width:${total?k.amount/total*100:0}%;${inc?'background:var(--pos)':''}"></i></div>
    <div class="rp-subs">${k.subs.map(x=>`<span>${esc(x.name)} <span class="num">${money0(x.amount)}</span></span>`).join('')}</div></div>`).join('');
  main.innerHTML=topbar('收支',`月報・${esc(R.assetLabel)}`,gearBtn())+subNav()+`
  <div class="stack">
    <div class="row" style="gap:8px;flex-wrap:wrap">
      <div class="seg" role="group" aria-label="月份"><button data-act="rpm" data-v="-1" aria-label="上個月">‹</button><button aria-pressed="true" style="min-width:120px">${R.label}</button><button data-act="rpm" data-v="1" aria-label="下個月">›</button></div>
      <select id="rpa" data-title="資產範圍" class="sel${RP.asset!=='all'?' on':''}">${assetOptions(RP.asset,true)}</select>
    </div>
    <div class="homegrid"><div class="stack">
      <div class="tiles t3">
        ${tile('收入',(c.income?'+':'')+money0(c.income),p.income||c.income?`上月 ${money0(p.income)}`:'','pos')}
        ${tile('支出',money0(-c.spend),p.spend?`上月 ${money0(p.spend)}・${pctTxt(c.spend,p.spend)}`:'')}
        ${tile('淨額',(c.net>0?'+':'')+money0(c.net),p.net?`上月 ${money0(p.net)}`:'',c.net>=0?'pos':'negc')}
      </div>
      <div class="card pad small"><b>${esc(R.ytdLabel)}</b><div class="row between" style="margin-top:4px"><span>收入 <span class="num pos">${money0(R.ytd.income)}</span></span><span>支出 <span class="num">${money0(-R.ytd.spend)}</span></span><span>淨額 <b class="num">${money0(R.ytd.net)}</b></span></div></div>
      ${R.jars.length?`<section class="card"><div class="pad" style="padding-bottom:4px"><h2 class="h2">帳戶</h2><div class="tiny muted">期末餘額應該和銀行對帳單一致</div></div><div class="scrollx"><table class="tbl num"><thead><tr><th>帳戶</th><th>期初</th><th>存入</th><th>扣除</th><th>期末</th></tr></thead><tbody>
        ${R.jars.map(j=>`<tr><td>${esc(j.name)}</td><td>${money0(j.open)}</td><td class="pos">${j.inn?'+'+money0(j.inn):'—'}</td><td>${j.out?money0(-j.out):'—'}</td><td class="${esc(j.close<0?'negc':'')}"><b>${money0(j.close)}</b></td></tr>`).join('')}</tbody></table></div></section>`:''}
      <section class="card pad stack" style="gap:10px"><div class="row between"><h2 class="h2">支出</h2><b class="num">${money(-c.spend)}</b></div>${catBlock(R.spendCats,c.spend,false)||'<div class="empty">這個月沒有支出</div>'}</section>
      ${R.incomeCats.length?`<section class="card pad stack" style="gap:10px"><div class="row between"><h2 class="h2">收入</h2><b class="num pos">${money(c.income,true)}</b></div>${catBlock(R.incomeCats,c.income,true)}</section>`:''}
    </div><div class="stack">
      ${R.assets.length?`<section class="card"><div class="pad" style="padding-bottom:4px"><h2 class="h2">依資產</h2></div><div class="scrollx"><table class="tbl num"><thead><tr><th>資產</th><th>收入</th><th>支出</th><th>淨額</th></tr></thead><tbody>
        ${R.assets.map(a=>`<tr><td>${a.group&&S.folders.length>1?`<span class="tiny faint">${esc(a.group)}・</span>`:''}${esc(a.name)}</td><td class="pos">${a.income?money0(a.income):'—'}</td><td>${a.spend?money0(-a.spend):'—'}</td><td><b>${money0(a.net)}</b></td></tr>`).join('')}</tbody></table></div></section>`:''}
      ${R.due.length||R.next.length?`<section class="card"><div class="pad" style="padding-bottom:4px"><h2 class="h2">待繳和下個月預計</h2></div><div class="list">
        ${R.due.map(e=>`<button class="item" data-act="edit" data-id="${esc(e.id)}"><span class="when"><b class="num">${md(e.due||e.date)}</b><span>待繳</span></span><span class="grow ell">${esc(withAsset(title(e),e.asset))}</span><span class="amt num">${money(-e.amount)}</span></button>`).join('')}
        ${R.next.map(o=>`<div class="item"><span class="when"><b class="num">${md(o.date)}</b><span>預計</span></span><span class="grow ell">${esc(withAsset(subName(o.b.sub),o.b.asset))}</span><span class="amt num muted">約 ${money(o.inc?o.amount:-o.amount,o.inc)}</span></div>`).join('')}</div></section>`:''}
      <section class="card pad stack" style="gap:8px"><b>輸出</b>
        <label class="row small" style="gap:8px"><input type="checkbox" id="rpph" ${RP.photos?'checked':''}> Excel 附上收據照片</label>
        <div class="inline"><button class="btn primary sm" data-act="rpx">匯出單月報表 Excel</button><button class="btn sm" data-act="rptxt">複製文字摘要</button></div>
        <div class="tiny muted">Excel 有「月報」「明細」兩頁${RP.photos?'，有收據的話再加「收據」一頁':''}。</div></section>
    </div></div>
    <div><div class="gh"><span>本月明細（${R.rows.length} 筆）</span><span class="num">${money(c.net,true)}</span></div>
      <div class="card list">${R.rows.slice().reverse().map(e=>expRow(e,false)).join('')||'<div class="empty">這個月沒有紀錄</div>'}</div></div>
  </div>`;
  document.getElementById('rpa').onchange=ev=>{RP.asset=ev.target.value;renderReport()};
  document.getElementById('rpph').onchange=ev=>{RP.photos=ev.target.checked;renderReport()};
}
function reportText(R){
  const L=[`${LEDGER?.name||''}・${R.label}月報${RP.asset!=='all'?`（${R.assetLabel}）`:''}`,'',
    `收入 ${money(R.cur.income,true)}｜支出 ${money(-R.cur.spend)}｜淨額 ${money(R.cur.net,true)}`,
    `上個月：收入 ${money0(R.prev.income)}｜支出 ${money0(-R.prev.spend)}`,`${R.ytdLabel}：收入 ${money0(R.ytd.income)}｜支出 ${money0(-R.ytd.spend)}｜淨額 ${money0(R.ytd.net)}`];
  if(R.jars.length)L.push('','帳戶：',...R.jars.map(j=>`・${j.name}：期初 ${money(j.open)} → 期末 ${money(j.close)}（存入 ${money0(j.inn)}，扣除 ${money0(j.out)}）`));
  if(R.spendCats.length)L.push('','支出：',...R.spendCats.map(k=>`・${k.name} ${money0(k.amount)}（${k.subs.map(x=>`${x.name} ${money0(x.amount)}`).join('、')}）`));
  if(R.incomeCats.length)L.push('','收入：',...R.incomeCats.map(k=>`・${k.name} ${money0(k.amount)}（${k.subs.map(x=>`${x.name} ${money0(x.amount)}`).join('、')}）`));
  if(R.due.length)L.push('','待繳：',...R.due.map(e=>`・${slash(e.due||e.date)} ${withAsset(title(e),e.asset)} ${money0(e.amount)}`));
  return L.join('\n');
}
async function exportReport(){
  const R=monthReport(RP.month,RP.asset);toast('正在產生月報…');
  try{
    let photos=[];
    if(RP.photos){
      for(const e of R.rows)for(const it of rcList(e)){
        const r=await B.getReceipt(it.k).catch(()=>null);if(!r)continue;
        if(r.type==='application/pdf'){photos.push({e,pdf:r.name});continue}
        if(!safeImg(r.data))continue;
        const size=await new Promise(ok=>{const im=new Image();im.onload=()=>ok({w:im.naturalWidth,h:im.naturalHeight});im.onerror=()=>ok({w:800,h:600});im.src=r.data});
        photos.push({e,data:r.data,...size});
      }
    }
    const X=xctx();
    const blob=await exportMonthReport(X,{...R,photos:photos.map(p=>({date:p.e.date,name:withAsset(title(p.e),p.e.asset),amount:sv(p.e),data:p.data,w:p.w,h:p.h,pdf:p.pdf})),
      rows:R.rows.map(e=>({date:e.date,asset:e.asset?assetOf(e.asset).name:'',cat:catOf(e.sub)?.name||'',sub:subName(e.sub),name:e.name||subName(e.sub),inc:isIn(e),amount:+e.amount,
        jar:e.src===NONE?'':srcLabel(e.src),method:e.method||'',note:e.note||'',receipt:rcList(e).length,comments:(S.comments||[]).filter(c=>c.exp===e.id).map(c=>`${c.name||''}：${c.text}`).join('\n')})),
      due:R.due.map(e=>({date:e.due||e.date,name:withAsset(title(e),e.asset),amount:+e.amount})),next:R.next.map(o=>({date:o.date,name:withAsset(subName(o.b.sub),o.b.asset),amount:o.amount,inc:o.inc}))});
    const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=`${LEDGER?.name||'Biledger'}_月報_${RP.month}.xlsx`;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},4000);
  }catch(e){console.error(e);toast('匯出失敗：'+e.message)}
}

/* ---------- budget page ---------- */
function renderBudget(){
  const m=budgetModel(),sp=savingsPlan(m),B=S.budget||{},ed=canEdit(),fyName=fyLabel(m.fy);
  const pct=m.budget>0?Math.min(100,m.actual/m.budget*100):0;
  const tile=(label,v,note,cls='')=>`<div class="card tile"><div class="label">${label}</div><div class="v num ${cls}">${v}</div>${note?`<div class="tiny faint">${note}</div>`:''}</div>`;
  const every=SAVE_EVERY[B.every||'month'][0].replace('自訂天數',`每 ${+B.days||30} 天`);
  const billRows=m.items.map(i=>`<button class="item" data-act="${esc(ed?'editbill':'')}" data-id="${esc(i.b.id)}">${catIcon(catOf(i.b.sub)?.id,false,i.b.sub)}
      <span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(withAsset(subName(i.b.sub),i.b.asset))}</span>
        <span class="tiny muted">${CYC[i.b.cycle][0]}・${esc(fcShort(i.f))}</span>
        <span class="meta">${i.actual?`<span class="pill acc">實際 ${money0(i.actual)}</span>`:''}${i.occ.length?`<span class="pill">預估 ${i.occ.length} 次 ${money0(i.remaining)}</span>`:''}${i.f.method==='none'?'<span class="pill neg">需要設定</span>':''}</span></span>
      <span class="amt num">${money0(i.total)}</span></button>`).join('');
  main.innerHTML=topbar('資金',`${fyName}・${slash(m.fs)} – ${slash(m.fe)}`,gearBtn())+subNav()+`
  <div class="homegrid"><div class="stack">
    <section class="card pad stack" style="gap:10px">
      <div class="row between"><span class="label">${fyName}支出預算</span><span class="pill ${m.locked?'acc':''}">${m.locked?'已鎖定':'自動計算'}</span></div>
      <div class="num" style="font-size:32px;font-weight:700">${money(m.budget)}</div>
      <div class="bar" role="img" aria-label="已用 ${pct.toFixed(0)}%"><i style="width:${pct}%"></i></div>
      <div class="tiny muted">已付 ${pct.toFixed(0)}%・${m.locked?`鎖定於 ${slash(new Date(m.plan.at).toISOString().slice(0,10))}`:`預估全年 × (1 + 緩衝 ${(m.buf*100).toFixed(0)}%)`}</div>
      ${ed?`<div class="inline">${m.locked?'<button class="btn sm" data-act="bplan">用目前的預估更新預算</button><button class="btn sm ghost" data-act="bunlock">取消鎖定</button>':'<button class="btn sm" data-act="bplan">鎖定為本年度預算</button>'}</div>`:''}
    </section>
    <div class="tiles">
      ${tile('每月平均',money(m.monthly),'預算 ÷ 12')}
      ${tile('實際已付',money(m.actual),'本年度已記錄的帳單')}
      ${tile('預估剩餘',money(m.remaining),'從下次到期日到年底')}
      ${tile('預算差異',money(m.variance,true),m.variance>=0?'預估會在預算內':'預估會超出預算',m.variance>=0?'pos':'negc')}
    </div>
    <div class="hint">預估全年 = 實際已付 ${money(m.actual)} ＋ 預估剩餘 ${money(m.remaining)} = <b>${money(m.projected)}</b>。點一筆帳單可以看計算方式、手動調整金額或設定初始預算。</div>
    <section class="card"><div class="row between pad" style="padding-bottom:6px"><h2 class="h2">帳單預估</h2>${ed?'<button class="btn sm ghost" data-act="newbill">＋ 固定帳單</button>':''}</div>
      <div class="list">${billRows||'<div class="empty">還沒有固定帳單。到「設定 → 提醒」新增，或在這裡按「＋ 固定帳單」。</div>'}
      ${m.other?`<div class="item">${catIcon('misc')}<span class="grow"><b>其他支出</b><span class="tiny muted" style="display:block">每月 ${money0(+B.extra)}・不屬於固定帳單的支出</span><span class="meta"><span class="pill acc">實際 ${money0(m.other.actual)}</span><span class="pill">預估 ${money0(m.other.remaining)}</span></span></span><span class="amt num">${money0(m.other.total)}</span></div>`:''}</div></section>
  </div><div class="stack">
    <section class="card pad stack" style="gap:10px">
      <div class="row between"><h2 class="h2">存錢計畫</h2><span class="tiny muted">未來 12 個月</span></div>
      ${ed?`<div class="filters" style="flex-wrap:wrap">
        <select data-edit="bjar" data-title="帳單帳戶" class="sel${sp.jid?' on':''}"><option value="">不指定帳戶</option>${S.jars.map(j=>`<option value="${esc(j.id)}"${B.jar===j.id?' selected':''}>帳單帳戶：${esc(j.name)}</option>`).join('')}</select>
        <select data-edit="bevery" data-title="多久存一次" class="sel on">${Object.entries(SAVE_EVERY).map(([k,[l]])=>`<option value="${esc(k)}"${(B.every||'month')===k?' selected':''}>${l}</option>`).join('')}</select>
        ${B.every==='days'?`<span class="inline small">每 <input type="number" class="search num" data-edit="bdays" value="${esc(+B.days||30)}" style="width:70px;padding:6px 8px" aria-label="天數"> 天</span>`:''}</div>`:''}
      <div><div class="label">建議${every}存入</div><div class="num" style="font-size:30px;font-weight:700">${money(sp.per)}</div>
        <div class="tiny muted">共 ${sp.K} 期・平均每期 ${money(sp.avg)}</div></div>
      ${sp.tight?`<div class="proto">比平均多存，是因為到 <b>${slash(sp.tight.date)}</b> 前要付 ${money0(sp.tight.cum)} 的帳單（最大的一筆是 ${slash(sp.tight.big.date)} ${esc(withAsset(subName(sp.tight.big.b.sub),sp.tight.big.b.asset))} 約 ${money0(sp.tight.big.amount)}），那之前只能存 ${sp.tight.k} 期。只存平均值的話，到時帳戶會不夠付。</div>`:''}
      <div class="fgroup">
        <div class="f"><label>未來 12 個月帳單</label><span class="num" style="margin-left:auto">${money(sp.need)}</span></div>
        <div class="f"><label>帳戶目前餘額</label><span class="num" style="margin-left:auto">${sp.jid?money(sp.bal):'—'}</span></div>
        <div class="f"><label>還需要存</label><span class="num" style="margin-left:auto;font-weight:700">${money(sp.toSave)}</span></div>
        <div class="f"><label>本年度已存入</label><span class="num" style="margin-left:auto">${sp.jid?money(sp.saved):'—'}</span></div>
        <div class="f"><label>最低餘額</label><span class="num ${sp.low&&sp.low.bal<0?'negc':''}" style="margin-left:auto">${sp.low?`${money(sp.low.bal)}（${+sp.low.m.slice(5)} 月）`:'—'}</span></div></div>
      ${sp.jid&&ed?`<button class="btn primary" data-act="budgetin" data-id="${esc(sp.jid)}">記一筆存入 ${money(sp.per)}</button>`:''}
      ${sp.jid?'':'<div class="hint">選一個存錢罐當「帳單帳戶」，就會算出目前餘額、已存入，以及每個月底的預估餘額。</div>'}
      <div class="scrollx"><table class="tbl num"><thead><tr><th>月份</th><th>帳單</th><th>存入</th><th>月底餘額</th></tr></thead><tbody>
        ${sp.months.map(x=>`<tr><td>${x.m.replace('-','/')}</td><td title="${esc(x.bills.map(e=>withAsset(subName(e.b.sub),e.b.asset)).join('、'))}">${x.out?money(-x.out):'<span class="faint">—</span>'}</td><td>${x.inn?money(x.inn,true):'<span class="faint">—</span>'}</td><td class="${esc(x.bal<0?'negc':'')}">${money(x.bal)}</td></tr>`).join('')}
      </tbody></table></div>
      <div class="hint">建議金額是「讓每一筆帳單到期時，帳戶都夠付」的最小固定金額，和「平均每期」取比較大的那個。帳單金額已加上 ${(m.buf*100).toFixed(0)}% 緩衝。</div>
    </section>
    ${ed?`<section class="card pad stack" style="gap:8px"><b>預算設定</b>
      <div class="fgroup">
        <div class="f"><label for="bbuf">緩衝比例</label><span class="inline" style="margin-left:auto"><input id="bbuf" type="number" inputmode="decimal" data-edit="bbuf" value="${esc(B.buffer??10)}" style="width:70px;text-align:right"> %</span></div>
        <div class="f"><label for="bext">其他支出／月</label><span class="inline" style="margin-left:auto">${cur()[1]}<input id="bext" type="number" inputmode="decimal" data-edit="bextra" value="${esc(+B.extra||0)}" style="width:100px;text-align:right"></span></div></div>
      <div class="hint">緩衝：帳單可能比預估貴一點，預算和存錢金額都會多留這個比例。其他支出：吃飯、購物等不是固定帳單的花費，每月抓一個數字，0 代表不列入。</div></section>`:''}
  </div></div>`;
}

/* ---------- jars ---------- */
function renderJar(){
  if(!jarOf(curJar)) curJar=S.jars[0]?.id||null;
  const j=jarOf(curJar);
  const picker=`<div class="chips">${S.jars.map(x=>`<button class="chip" data-act="pickjar" data-id="${esc(x.id)}" aria-pressed="${esc(x.id===curJar)}" style="${esc(x.id===curJar?'color:var(--accent)':'')}">${jarIcon(x,true)}<span style="color:var(--ink)">${esc(x.name)}</span><span class="num tiny ${jarBad(x,jarBalance(x.id))?'':'muted'}" style="${esc(jarBad(x,jarBalance(x.id))?'color:var(--neg)':'')}">${money0(jarBalance(x.id))}</span></button>`).join('')}<button class="chip addchip" data-act="newjar" data-eo>＋ 新增存錢罐</button>${S.jars.length>1?'<button class="chip" data-act="sortjars" data-eo>調整順序</button>':''}</div>`;
  if(!j){main.innerHTML=topbar('資金','',gearBtn())+subNav()+`<div class="stack">${picker}<div class="card empty">還沒有存錢罐。按「新增存錢罐」建立第一個。</div></div>`;return}
  const l=jarLedger(j.id),bal=l.length?l.at(-1).bal:0;
  const tot=S.jars.reduce((a,x)=>{const b=jarBalance(x.id);if(jarAvail(x))a.av+=b;if(jtype(x)==='credit'&&b<0)a.debt-=b;a.all+=b;return a},{av:0,debt:0,all:0});
  const sum3=S.jars.length>1?`<div class="card pad jsum"><div><span class="tiny muted">可用</span><b class="num">${money(tot.av)}</b></div>${tot.debt?`<div><span class="tiny muted">信用卡欠款</span><b class="num" style="color:var(--neg)">${money(tot.debt)}</b></div>`:''}<div><span class="tiny muted">全部合計</span><b class="num">${money(tot.all)}</b></div></div>`:'';
  main.innerHTML=topbar('資金','存錢罐：預先存好、專門用來付某些開銷的錢',gearBtn())+subNav()+`
  <div class="stack">
    ${sum3}${picker}
    <section class="card jar ${jarBad(j,bal)?'neg':''}">
      <div class="row between"><span class="label jl">${jarIcon(j,true)}${esc(j.name)}</span><div class="inline"><button class="btn sm ${j.pin?'primary':'ghost'}" data-act="pinjar" data-eo data-id="${esc(j.id)}">${j.pin?'已釘選到首頁':'釘選到首頁'}</button><button class="btn sm ghost" data-act="editjar" data-eo data-id="${esc(j.id)}">編輯</button></div></div>
      ${j.desc?`<div class="small muted">${esc(j.desc)}</div>`:''}
      <div class="bal num">${money(bal)}</div>
      <div class="note">${jarNote(j,bal)}${jarAlerts(j)?`・低於 <span class="num">${money0(j.alert)}</span> 會提醒你`:''}</div>
      <div class="acts"><button class="btn primary sm" data-act="request" data-eo data-id="${esc(j.id)}">匯出明細</button><button class="btn sm" data-act="deposit" data-eo data-id="${esc(j.id)}">存入</button>${S.jars.length>1?`<button class="btn sm" data-act="xfer" data-eo data-id="${esc(j.id)}">互轉</button>`:''}<button class="btn sm" data-act="adjust" data-eo data-id="${esc(j.id)}">取出</button><label class="btn sm ghost" data-eo>匯入銀行明細<input type="file" accept=".csv,.ofx,.qfx,.qif,.txt,text/csv" hidden data-bankjar="${esc(j.id)}"></label></div>
    </section>
    <div class="hint">記開銷時「從哪裡扣」選這個存錢罐，就會自動從這裡扣掉，不用再記第二次。</div>
    <div class="card list">${l.slice().reverse().map(r=>`<button class="item" data-act="${esc(r.exp?'edit':'editmove')}" data-id="${esc(r.exp?r.exp.id:r.mv.id)}">
      <span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(r.exp?title(r.exp):r.label)}${r.exp?.asset?`<span class="muted" style="font-weight:500">・${esc(assetShort(r.exp.asset))}</span>`:''}</span><span class="tiny muted">${slash(r.date)}${r.exp&&shortPeriod(r.exp)?'・用 '+shortPeriod(r.exp):''}${r.mv?.xfer?'・互轉':r.mv?(r.amount>0?'・存入':'・取出'):''}</span></span>
      <span style="text-align:right"><span class="amt num" style="display:block;${r.amount>0?'color:var(--accent)':''}">${money(r.amount,true)}</span><span class="tiny num ${r.bal<0?'':'faint'}" style="${esc(r.bal<0?'color:var(--neg)':'')}">餘 ${money(r.bal)}</span></span></button>`).join('')||'<div class="empty">還沒有紀錄</div>'}</div>
  </div>`;
}
// 匯出明細: a jar's statement for a period (opening, in, out, closing), copied as text or saved as a CSV that Excel opens.
// When bills are paid from this jar, the forecast and 建議存入 (how much to put in) are added below.
function requestSheet(jid){
  const j=jarOf(jid),l=jarLedger(jid);
  let lastIn=-1;l.forEach((r,i)=>{if(r.amount>0)lastIn=i});
  const mStart=TODAY.slice(0,8)+'01',pm=addMonths(mStart,-1),[fs]=fyRange(fyOf(TODAY));
  const P={since:['上次存入起',l[Math.max(0,lastIn)]?.date||TODAY,TODAY],month:['本月',mStart,TODAY],last:['上個月',pm,addDays(mStart,-1)],fy:['本財年',fs,TODAY],custom:['自訂']};
  let months=j.months||12,off=new Set(),hasFc=forecast(jid,12).length>0;
  let per=j.per&&P[j.per]?j.per:hasFc?'since':'month',from=j.from||mStart,to=j.to||TODAY;
  openSheet('匯出明細',`<div class="form">
    <div class="fgroup">
      <div class="f col"><label>期間</label><div class="seg" id="rp">${Object.entries(P).map(([k,v])=>`<button type="button" data-p="${esc(k)}" aria-pressed="${esc(k===per)}">${v[0]}</button>`).join('')}</div></div>
      <div class="f" id="rcust" hidden><label>從</label><span class="inline" style="margin-left:auto"><input id="rfrom" type="date"><span class="small muted">到</span><input id="rto" type="date"></span></div>
    </div>
    <div class="card pad stack" style="gap:6px" id="rsum"></div>
    ${hasFc?`<details class="how" id="rfc"${per==='since'?' open':''}><summary>未來要繳和建議存入</summary>
      <div class="fgroup" style="margin-top:10px"><div class="f"><label>預估未來</label><div class="seg" style="margin-left:auto" id="rm">${[3,6,12].map(m=>`<button type="button" data-m="${esc(m)}" aria-pressed="${esc(m===months)}">${m} 個月</button>`).join('')}</div></div><div id="estlist"></div></div>
      <div class="hint">只算從「${esc(j.name)}」扣的固定帳單，金額和「預算」頁同一套算法。不想算進去的點一下取消勾選。</div>
      <div class="card pad stack" style="gap:6px" id="calc"></div></details>`:''}
    <pre class="req" id="reqtxt"></pre>
    <div class="row" style="gap:8px"><button class="btn primary grow" id="copy">複製文字</button><button class="btn grow" id="rcsv">下載 Excel（CSV）</button></div></div>`,root=>{
    const $=s=>root.querySelector(s);
    $('#rfrom').value=from;$('#rto').value=to;
    const range=()=>per==='custom'?[from,to]:[P[per][1],P[per][2]];
    const draw=()=>{
      const [a,b]=range(),rows=l.filter(r=>r.date>=a&&r.date<=b),before=l.filter(r=>r.date<a),open=before.length?before.at(-1).bal:0;
      const inn=rows.filter(r=>r.amount>0).reduce((t,r)=>t+r.amount,0),out=rows.filter(r=>r.amount<0).reduce((t,r)=>t+r.amount,0),close=open+inn+out;
      $('#rcust').hidden=per!=='custom';
      const line=(k,v,b,sg)=>`<div class="row between ${b?'':'small'}"${b?' style="border-top:1px solid var(--line);padding-top:8px"':''}><span class="${esc(b?'':'muted')}">${b?`<b>${k}</b>`:k}</span>${b?`<b class="num">${money(v)}</b>`:`<span class="num">${money(v,sg)}</span>`}</div>`;
      $('#rsum').innerHTML=`<div class="tiny muted">${slash(a)} – ${slash(b)}・${rows.length} 筆</div>`+line('期初餘額',open)+line('存入／收入',inn,0,1)+line('支出／取出',out,0,1)+line('期末餘額',close,1);
      let txt=`${j.name}・明細（${slash(a)} – ${slash(b)}）\n\n期初餘額：${money(open)}\n`+(rows.map(r=>`${slash(r.date).slice(5)}  ${r.exp?withAsset(fullName(r.exp),r.exp.asset):r.label}  ${money(r.amount,true)}`).join('\n')||'（這段期間沒有紀錄）')+
        `\n\n存入／收入：${money(inn,true)}\n支出／取出：${money(out,true)}\n期末餘額：${money(close)}`;
      if(hasFc){const items=forecast(jid,months),flow=items.filter(i=>!off.has(i.key)).reduce((t,i)=>t+i.total,0),bal=jarBalance(jid),need=Math.max(0,-(bal+flow));
        $('#estlist').innerHTML=items.map(i=>`<button class="est" data-k="${esc(i.key)}"><span class="chk${off.has(i.key)?'':' on'}">${off.has(i.key)?'':ICON.check}</span><span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(i.label)}</span><span class="tiny muted">${i.note}・${i.n} 次 × 約 <span class="num">${money(i.each)}</span></span></span><span class="num" style="font-weight:600">${money(i.total)}</span></button>`).join('')||'<div class="empty">這段時間沒有預估的帳單</div>';
        $('#calc').innerHTML=`<div class="row between small"><span class="muted">目前餘額</span><span class="num">${money(bal)}</span></div><div class="row between small"><span class="muted">未來 ${months} 個月要繳</span><span class="num">${money(flow)}</span></div><div class="row between" style="border-top:1px solid var(--line);padding-top:8px"><b>建議存入</b><b class="num" style="font-size:20px">${money(need)}</b></div>`;
        root.querySelectorAll('.est').forEach(x=>x.onclick=()=>{off.has(x.dataset.k)?off.delete(x.dataset.k):off.add(x.dataset.k);draw()});
        if($('#rfc').open)txt+=`\n\n未來 ${months} 個月要繳：\n`+items.filter(i=>!off.has(i.key)).map(i=>`・${i.label} ${i.n} 次 約 ${money(i.total)}`).join('\n')+`\n合計：${money(flow)}\n建議存入：${money(need)}`;
      }
      $('#reqtxt').textContent=txt;
      return {a,b,rows,open,close};
    };
    root.querySelectorAll('#rp [data-p]').forEach(x=>x.onclick=()=>{per=x.dataset.p;j.per=per;saveCfg();root.querySelectorAll('#rp [data-p]').forEach(y=>y.setAttribute('aria-pressed',y===x));draw()});
    $('#rfrom').onchange=()=>{from=$('#rfrom').value||from;j.from=from;saveCfg();draw()};$('#rto').onchange=()=>{to=$('#rto').value||to;j.to=to;saveCfg();draw()};
    root.querySelectorAll('#rm [data-m]').forEach(x=>x.onclick=()=>{months=+x.dataset.m;j.months=months;saveCfg();root.querySelectorAll('#rm [data-m]').forEach(y=>y.setAttribute('aria-pressed',y===x));draw()});
    if($('#rfc'))$('#rfc').addEventListener('toggle',draw);
    $('#copy').onclick=()=>{const p=$('#reqtxt'),t=p.textContent;(navigator.clipboard?navigator.clipboard.writeText(t):Promise.reject()).then(()=>toast('已複製')).catch(()=>{const r=document.createRange();r.selectNodeContents(p);const s=getSelection();s.removeAllRanges();s.addRange(r);toast('已選取，請長按複製')})};
    $('#rcsv').onclick=()=>{const {a,b,rows,open,close}=draw(),q=v=>`"${String(v).replace(/"/g,'""')}"`,n=v=>(+v).toFixed(cur()[2]);
      const lines=[['日期','項目','資產','類別','金額','餘額','備註'].map(q).join(','),[a,'期初餘額','','','',n(open),''].map(q).join(','),
        ...rows.map(r=>[r.date,r.exp?fullName(r.exp):r.label,r.exp?.asset?assetOf(r.exp.asset).name:'',r.exp?subName(r.exp.sub):(r.mv?.xfer?'互轉':r.amount>0?'存入':'取出'),n(r.amount),n(r.bal),r.exp?.note||r.mv?.note||''].map(q).join(',')),
        [b,'期末餘額','','','',n(close),''].map(q).join(',')];
      const blob=new Blob(['﻿'+lines.join('\r\n')],{type:'text/csv;charset=utf-8'}),x=document.createElement('a');
      x.href=URL.createObjectURL(blob);x.download=`${j.name}_明細_${a}_${b}.csv`;document.body.appendChild(x);x.click();setTimeout(()=>{URL.revokeObjectURL(x.href);x.remove()},4000);toast('已下載')};
    draw();
  });
}
function moveForm(m,kind,jid){
  const isNew=!m; m=m||{id:uid('m'),date:stickyDate(),amount:'',kind,note:'',jar:jid};
  openSheet(isNew?(m.kind==='in'?'存入':'取出'):'編輯',`<div class="form">
    <div class="fgroup"><div class="amountin"><span>${cur()[1]}</span><input id="ja" type="number" inputmode="decimal" placeholder="${esc(zeroText())}" value="${esc(m.amount)}"></div></div>
    <div class="fgroup">
      <div class="f"><label for="jj">存錢罐</label><select id="jj">${S.jars.map(j=>`<option value="${esc(j.id)}"${j.id===m.jar?' selected':''}>${esc(j.name)}</option>`).join('')}</select></div>
      <div class="f"><label for="jk">類型</label><select id="jk"><option value="in"${m.kind==='in'?' selected':''}>存入</option><option value="out"${m.kind==='out'?' selected':''}>取出（不算開銷）</option></select></div>
      <div class="f"><label for="jd">日期</label><input id="jd" type="date" value="${esc(m.date)}"></div>
      <div class="f"><label for="jn">說明</label><input id="jn" type="text" maxlength="5000" value="${esc(m.note)}" placeholder="${esc(m.kind==='in'?'例如：媽媽匯入':'例如：領現金、數字對不上的調整')}"></div></div>
    <div class="hint">${m.kind==='in'?'存入：錢放進這個罐子。':'取出：錢從罐子拿走，但不算一筆開銷（例如領現金、修正餘額）。要記成開銷的話，請用「記一筆」並選從這個罐子扣。'}</div>
    ${isNew?'':'<div id="jdelwrap"><button class="btn danger" style="width:100%" id="jdel">刪除</button></div>'}</div>`,root=>{
    root.querySelector('#jsave').onclick=async ev=>{const a=roundAmt(root.querySelector('#ja').value);if(!(a>0)){toast('請輸入大於 0 的金額');return}
      if(isNew)m.at=Date.now();Object.assign(m,{amount:a,jar:root.querySelector('#jj').value,kind:root.querySelector('#jk').value,date:root.querySelector('#jd').value||TODAY,note:root.querySelector('#jn').value.trim()});
      if(isNew){S.moves.push(m);putSticky({date:m.date})}rerender();
      await saveFlow(ev.currentTarget,B.putMove(clean(m)),'已儲存',closeSheet)};
    const del=root.querySelector('#jdel');if(del)del.onclick=()=>{closeSheet();trashMoves([m])};
  },{label:'儲存',id:'jsave'});
}
// move money from one jar to another (e.g. Saver → everyday account); not income or spending
function xferForm(xid,fromJar){
  const pair=xid?S.moves.filter(m=>m.xfer===xid):[], out0=pair.find(m=>m.kind==='out'), in0=pair.find(m=>m.kind==='in');
  const isNew=!xid, from=out0?.jar||fromJar||S.jars[0]?.id, to=in0?.jar||S.jars.find(j=>j.id!==from)?.id;
  const opts=sel=>S.jars.map(j=>`<option value="${esc(j.id)}"${j.id===sel?' selected':''}>${esc(j.name)}</option>`).join('');
  openSheet(isNew?'存錢罐互轉':'編輯互轉',`<div class="form">
    <div class="fgroup"><div class="amountin"><span>${cur()[1]}</span><input id="xa" type="number" inputmode="decimal" placeholder="${esc(zeroText())}" value="${esc(out0?.amount??'')}"></div></div>
    <div class="fgroup">
      <div class="f"><label for="xf">從</label><select id="xf" data-title="從哪個存錢罐轉出">${opts(from)}</select></div>
      <div class="f"><label for="xt">轉到</label><select id="xt" data-title="轉到哪個存錢罐">${opts(to)}</select></div>
      <div class="f"><label for="xd">日期</label><input id="xd" type="date" value="${esc(out0?.date||stickyDate())}"></div>
      <div class="f"><label for="xn">說明</label><input id="xn" type="text" maxlength="5000" value="${esc(out0?.note||'')}" placeholder="選填，例如：每月轉生活費"></div></div>
    <div class="hint">互轉只是把錢從一個罐子搬到另一個，不算收入也不算支出，總額不變。</div>
    ${isNew?'':'<div id="xdelwrap"><button class="btn danger" style="width:100%" id="xdel">刪除這筆互轉</button></div>'}</div>`,root=>{
    const $=q=>root.querySelector(q);
    $('#xsave').onclick=async ev=>{const a=roundAmt($('#xa').value),f=$('#xf').value,t=$('#xt').value;
      if(!(a>0)){toast('請輸入大於 0 的金額');return} if(f===t){toast('「從」和「轉到」要選不同的存錢罐');return}
      const id=xid||uid('x'),date=$('#xd').value||TODAY,note=$('#xn').value.trim();
      const o=out0||{id:uid('m'),at:Date.now()},i=in0||{id:uid('m'),at:Date.now()};
      if(isNew)putSticky({date});Object.assign(o,{xfer:id,kind:'out',jar:f,peer:t,amount:a,date,note});Object.assign(i,{xfer:id,kind:'in',jar:t,peer:f,amount:a,date,note});
      if(!out0)S.moves.push(o);if(!in0)S.moves.push(i);
      rerender();await saveFlow(ev.currentTarget,[B.putMove(clean(o)),B.putMove(clean(i))],'已儲存',closeSheet)};
    const del=$('#xdel');if(del)del.onclick=()=>{closeSheet();trashMoves(pair)};
  },{label:'儲存',id:'xsave'});
}
/* ---------- 報銷: paid for someone else, waiting to get the money back ---------- */
const rbWhos=()=>[...new Set([...S.expenses.map(e=>e.rb?.who).filter(Boolean),...LEDGERS.filter(l=>l.id!==LID).map(l=>l.name)])].slice(0,12);
// money received back so far: e.rb.recv [{d,a,mv}] (one entry per payment); older records only have done/got (all of it at once)
const rbGot=e=>!e.rb?0:Array.isArray(e.rb.recv)?r2x(e.rb.recv.reduce((t,r)=>t+(+r.a||0),0)):e.rb.done?+(e.rb.got??e.amount):0;
const rbLeft=e=>Math.max(0,r2x(+e.amount-rbGot(e)));
const rbOpen=()=>S.expenses.filter(e=>e.rb&&!e.rb.done).sort((a,b)=>a.date<b.date?-1:1);
function rbCard(){
  const L=rbOpen();if(!L.length)return '';
  return `<section class="card"><div class="row between pad" style="padding-bottom:6px"><h2 class="h2">待收回</h2><b class="num">${money(L.reduce((t,e)=>t+rbLeft(e),0))}</b></div><div class="list">
    ${L.slice(0,6).map(e=>`<div class="uprow"><button class="item" data-act="edit" data-id="${esc(e.id)}">${catIcon(catOf(e.sub)?.id,false,e.sub)}<span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(title(e))}</span><span class="tiny muted">${md(e.date)}${e.rb.who?'・'+esc(e.rb.who):''}${rbGot(e)?`・已收 ${money(rbGot(e))}`:''}</span></span><span class="amt num">${money(rbLeft(e))}</span></button>${canEdit()?`<button class="btn sm" data-act="rbdone" data-id="${esc(e.id)}">收回</button>`:''}</div>`).join('')}
    ${L.length>6?`<div class="tiny muted pad" style="padding-top:4px">還有 ${L.length-6} 筆</div>`:''}</div></section>`;
}
function rbDone(e){
  const jars=S.jars.filter(j=>jtype(j)!=='credit');let jar=jarOf(e.src)&&jtype(jarOf(e.src))!=='credit'?e.src:'',waive=false;
  const left=rbLeft(e),got=rbGot(e);
  openSheet('收回報銷',`<div class="form">
    <div class="small muted">${esc(title(e))}${e.rb.who?`・${esc(e.rb.who)}`:''}・${slash(e.date)}・${money(e.amount)}${got?`・已收 ${money(got)}，還差 ${money(left)}`:''}</div>
    <div class="fgroup"><div class="amountin"><span>${cur()[1]}</span><input id="rba" type="number" inputmode="decimal" value="${esc(left)}"></div></div>
    <div class="hint" id="rbpart" hidden></div>
    <div class="fgroup"><div class="f"><label for="rbd">收到日期</label><input id="rbd" type="date" value="${esc(TODAY)}"></div>
      <div class="f col"><label>存到哪裡</label><div class="seg wrap" id="rbj">${[...jars.map(j=>[j.id,j.name]),['','不存進存錢罐']].map(([k,l])=>`<button type="button" data-v="${esc(k)}" aria-pressed="${esc(jar===k)}">${esc(l)}</button>`).join('')}</div></div>
      <div class="f" id="rbww" hidden><label>剩下的</label><div class="seg" id="rbw" style="margin-left:auto"><button type="button" data-v="0" aria-pressed="true">之後還會收</button><button type="button" data-v="1" aria-pressed="false">不用收了</button></div></div></div></div>`,root=>{
    const $=q=>root.querySelector(q);
    // less than what is owed: the rest stays in 待收回, unless it is marked 不用收了
    const part=()=>{const a=roundAmt($('#rba').value),rest=r2x(left-a),p=a>0&&rest>0.004;$('#rbww').hidden=!p;$('#rbpart').hidden=!p;
      if(p)$('#rbpart').textContent=waive?`這次收 ${money(a)}，剩下的 ${money(rest)} 不收了，這筆報銷就完成。`:`這次收 ${money(a)}，剩下的 ${money(rest)} 會繼續留在「待收回」。`};
    $('#rba').oninput=part;
    root.querySelectorAll('#rbw [data-v]').forEach(b=>b.onclick=()=>{waive=b.dataset.v==='1';root.querySelectorAll('#rbw [data-v]').forEach(x=>x.setAttribute('aria-pressed',x===b));part()});
    root.querySelectorAll('#rbj [data-v]').forEach(b=>b.onclick=()=>{jar=b.dataset.v;root.querySelectorAll('#rbj [data-v]').forEach(x=>x.setAttribute('aria-pressed',x===b))});
    let m=null;
    $('#rbok').onclick=async ev=>{const a=roundAmt($('#rba').value),d=realDate($('#rbd').value)?$('#rbd').value:TODAY;if(!(a>0)){toast('請輸入大於 0 的金額');return}
      const before=clean(e.rb);
      if(jar){m=m||{id:uid('m'),at:Date.now()};Object.assign(m,{jar,kind:'in',amount:a,date:d,note:`報銷收回：${title(e)}${e.rb.who?`（${e.rb.who}）`:''}`,rb:e.id});if(!S.moves.includes(m))S.moves.push(m)}
      else if(m){S.moves=S.moves.filter(x=>x!==m);m=null}
      // older records that were already partly marked keep what they had as the first entry
      const recv=[...(Array.isArray(e.rb.recv)?e.rb.recv:got?[{d:e.rb.done||d,a:got,...(e.rb.mv?{mv:e.rb.mv}:{})}]:[]),{d,a,...(m?{mv:m.id}:{})}];
      const total=r2x(recv.reduce((t,r)=>t+r.a,0)),full=total>=+e.amount-0.004;
      e.rb={...e.rb,recv,got:total};delete e.rb.mv;if(full||waive)e.rb.done=d;else delete e.rb.done;
      rerender();
      const r=await saveFlow(ev.currentTarget,[B.putExpense(clean(e)),...(m?[B.putMove(clean(m))]:[])],null,closeSheet);
      if(r==='err'){e.rb=before;rerender();return}
      const mm=m;undoToast((full?'已收回':waive?'已收回，剩下的不收了':`已收 ${money(a)}，還差 ${money(r2x(e.amount-total))}`)+(r==='later'?`（${LATER_MSG}）`:''),()=>{if(mm){mm.deleted=Date.now();B.putMove(clean(mm)).catch(fail);S.moves=S.moves.filter(x=>x!==mm)}e.rb=before;B.putExpense(clean(e)).catch(fail);rerender()})};
  },{label:'收回',id:'rbok'});
}
function jarForm(j){
  const isNew=!j; j=j||{id:uid('jar'),name:'',desc:'',alert:500,pin:false};
  const used=!isNew&&([...S.moves,...(S.movesTrash||[])].some(m=>m.jar===j.id)||[...S.expenses,...(S.trash||[])].some(e=>e.src===j.id));
  const d={type:jtype(j),icon:j.icon||null,color:j.color||null,avail:!!j.avail,pin:!!j.pin};
  const view=()=>({...j,...d});
  const segH=(id,opts,v)=>`<div class="seg" id="${esc(id)}" style="margin-left:auto">${opts.map(([k,l])=>`<button type="button" data-v="${esc(k)}" aria-pressed="${esc(String(v)===String(k))}">${l}</button>`).join('')}</div>`;
  openSheet(isNew?'新增存錢罐':'編輯存錢罐',`<div class="form">
    <div class="fgroup">
      <div class="f"><label for="jn">名稱</label><input id="jn" type="text" value="${esc(j.name)}" placeholder="例如：CommBank、國泰、媽媽"></div>
      <div class="f"><label>圖示</label><button type="button" class="fsel" id="jicon"></button></div>
      <div class="f col"><label>顏色</label><div class="swatches" id="jcol">${COLORS.map(k=>`<button type="button" class="sw" data-col="${esc(k)}" style="--k:var(--k-${esc(k)})" aria-label="顏色 ${k}"></button>`).join('')}</div></div>
      <div class="f col"><label>類型</label><div class="seg fill" id="jtype">${Object.entries(JTYPE).map(([k,[l]])=>`<button type="button" data-v="${esc(k)}" aria-pressed="${esc(d.type===k)}">${l}</button>`).join('')}</div></div>
      <div class="f" id="javw"><label>算進可用的錢</label>${segH('jav',[[1,'算'],[0,'不算']],d.avail?1:0)}</div>
      <div class="f" id="jalw"><label for="jal">低於多少提醒</label><input id="jal" type="number" inputmode="decimal" value="${esc(j.alert)}" class="num"></div>
      <div class="f"><label>首頁顯示</label>${segH('jpin',[[1,'釘選'],[0,'不顯示']],d.pin?1:0)}</div>
      <div class="f col"><label for="jdsc">說明</label><textarea id="jdsc" placeholder="選填">${esc(j.desc)}</textarea></div>
    </div>
    <div class="hint" id="jth"></div>
    ${isNew?'':`<div id="jdelwrap">${used?'<div class="hint" style="text-align:center">已經有紀錄，不能刪除。</div>':'<button class="btn danger" style="width:100%" id="jdel">刪除這個存錢罐</button>'}</div>`}</div>`,root=>{
    const $=q=>root.querySelector(q);
    const HINT={cash:'餘額跟銀行對不上時，按「存入」或「取出」補差額。',credit:'刷卡時「從哪裡扣」選這張卡；繳卡費用「互轉」從銀行轉進來。負數是欠款。',invest:'市值變動用「存入」或「取出」調整。'};
    const paint=()=>{const v=view();
      $('#jicon').innerHTML=`${jarIcon(v,true)}<span>換圖示</span>${CHEV}`;
      root.querySelectorAll('#jcol [data-col]').forEach(x=>x.setAttribute('aria-pressed',x.dataset.col===(d.color||JTYPE[d.type][3])));
      $('#javw').hidden=d.type!=='invest';$('#jalw').hidden=!jarAlerts(v);$('#jth').textContent=HINT[d.type]};
    const seg=(id,fn)=>root.querySelectorAll(`#${id} [data-v]`).forEach(b=>b.onclick=()=>{fn(b.dataset.v);root.querySelectorAll(`#${id} [data-v]`).forEach(x=>x.setAttribute('aria-pressed',x===b));paint()});
    seg('jtype',v=>d.type=v);seg('jav',v=>d.avail=v==='1');seg('jpin',v=>d.pin=v==='1');
    root.querySelectorAll('#jcol [data-col]').forEach(b=>b.onclick=()=>{d.color=b.dataset.col===JTYPE[d.type][3]?null:b.dataset.col;paint()});
    $('#jicon').onclick=()=>iconPicker(d.icon,k=>{d.icon=k;paint()},{color:d.color||JTYPE[d.type][3],def:JTYPE[d.type][2],text:true});
    paint();
    $('#jsave').onclick=()=>{const n=$('#jn').value.trim();if(!n){toast('請輸入名稱');return}
      Object.assign(j,{name:n,desc:$('#jdsc').value.trim(),alert:+$('#jal').value||0,pin:d.pin,type:d.type,avail:d.type==='invest'&&d.avail});
      ['icon','color'].forEach(k=>{if(d[k])j[k]=d[k];else delete j[k]});
      if(isNew){S.jars.push(j);curJar=j.id}saveCfg();closeSheet();rerender();cfgSaved('已儲存')};
    const del=$('#jdel');if(del)del.onclick=()=>confirmIn($('#jdelwrap'),()=>{S.jars=S.jars.filter(x=>x!==j);saveCfg();closeSheet();rerender();cfgSaved('已刪除')});
  },{label:'儲存',id:'jsave'});
}

/* ---------- expense form ---------- */
// how often this kind of record repeats: from its recurring bill, if there is one
const billCycle=(asset,sub)=>S.bills.find(b=>b.sub===sub&&(b.asset||'')===(asset||''))?.cycle||null;
// the 使用期間 field is only for bills that cover a period (utilities, insurance, rent, subscriptions…)
const PERIOD_SUBS=new Set(['subscr','rent','mortgage','bodycorp','council','rego','landtax','internet','phone','elec','water','gas']);
// a sub-category can switch it on or off itself (sub.period); otherwise the built-in guess is used
const periodAuto=(sub,cat)=>['util','ins'].includes(cat)||PERIOD_SUBS.has(sub);
const wantsPeriod=(asset,sub)=>{const p=subMap()[sub]?.period;return typeof p==='boolean'?p:!!billCycle(asset,sub)||periodAuto(sub,catOf(sub)?.id)};
function lastOf(asset,sub,except){return paid().filter(e=>e.asset===asset&&e.sub===sub&&e.id!==except).sort((a,b)=>a.date<b.date?-1:1).at(-1)}
/* 沿用上一筆: a new record starts with what the last one saved on this device used (支出 and 收入 kept apart):
   category, asset and jar; the date carries over while entering a batch (saved within the last 30 minutes). */
const STICKY_MS=30*60000;
function sticky(){try{return JSON.parse(localStorage.getItem('sticky:'+LID))||{}}catch(e){return {}}}
function putSticky(f){try{const s={...sticky(),...f,at:Date.now()};localStorage.setItem('sticky:'+LID,JSON.stringify(s))}catch(e){}}
const stickyDate=()=>{const s=sticky();return s.date&&Date.now()-(s.at||0)<STICKY_MS?s.date:TODAY};
const okSub=id=>S.cats.some(c=>c.subs.some(x=>x.id===id)),okSrc=k=>k===NONE||S.jars.some(j=>j.id===k),okAsset=a=>a===''||S.assets.some(x=>x.id===a&&!x.archived);
const fixedAsset=()=>S.defAsset==='-'||S.assets.some(a=>a.id===S.defAsset&&!a.archived);
// asset picked for a new record: the one set in 設定 → 資產 (or none), otherwise the last one used
function defAsset(last){const d=S.defAsset;if(d==='-')return '';if(d&&S.assets.some(a=>a.id===d&&!a.archived))return d;return last?.asset||S.assets.find(a=>!a.archived)?.id||''}
function expenseForm(e,preset){
  const isNew=!e;
  const lastNew=S.expenses.filter(x=>x.status==='paid').sort((a,b)=>a.date<b.date?-1:1).at(-1);
  const st=sticky(),k0=preset?.sub?(isInSub(preset.sub)?'in':'out'):st.kind||'out',m0=st[k0]||{};
  const firstSub=k=>S.cats.find(c=>(c.kind==='in')===(k==='in')&&c.subs.length)?.subs[0]?.id||'';
  e=e?{...e,extra:{...(e.extra||{})}}:{id:uid('e'),name:'',asset:!fixedAsset()&&m0.asset!==undefined&&okAsset(m0.asset)?m0.asset:defAsset(lastNew),date:stickyDate(),amount:'',
    sub:okSub(m0.sub)&&isInSub(m0.sub)===(k0==='in')?m0.sub:st[k0]?firstSub(k0):lastNew?.sub||firstSub('out'),src:okSrc(m0.src)?m0.src:k0==='in'?NONE:S.jars[0]?.id||NONE,note:'',ps:'',pe:'',status:'paid',due:'',extra:{},...(preset||{})};
  const orig=isNew?null:S.expenses.find(x=>x.id===e.id);
  let kind=isInSub(e.sub)?'in':'out';
  const srcs=[...S.jars.map(j=>[j.id,j.name]),[NONE,NONE_LABEL]];
  openSheet(isNew?'記一筆':(kind==='in'?'編輯收入':'編輯支出'),`<div class="form">
    <div class="seg" id="xkind" style="align-self:center;padding:4px">${[['out','支出'],['in','收入']].map(([k,l])=>`<button type="button" data-kind="${esc(k)}" aria-pressed="${esc(kind===k)}" style="min-width:96px;padding:8px 16px">${l}</button>`).join('')}</div>
    <div class="fgroup"><div class="amountin"><span>${cur()[1]}</span><input id="xa" type="number" inputmode="decimal" placeholder="${esc(zeroText())}" value="${esc(e.amount)}"></div><div class="hint" id="xlast" style="text-align:center;padding-bottom:12px"></div></div>
    <div class="fgroup">
      <div class="f"><label for="xs">類別</label><select id="xs" data-layout="grid" data-title="選擇類別">${subOptions(e.sub,false,kind)}</select></div>
      <div class="f"><label for="xas">資產</label><select id="xas" data-title="選擇資產">${assetOptions(e.asset)}</select></div>
      <div class="f"><label for="xn">名稱</label><input id="xn" type="text" maxlength="500" value="${esc(e.name)}" placeholder="選填，不填就顯示類別"></div>
    </div>
    <div class="fgroup">
      <div class="f"><label>狀態</label><div class="seg" style="margin-left:auto"><button type="button" data-st="paid" aria-pressed="${esc(e.status==='paid')}">已付</button><button type="button" data-st="due" aria-pressed="${esc(e.status==='due')}">待繳</button></div></div>
      <div class="f"><label for="xd" id="xdl">${e.status==='due'?'截止日':'付款日'}</label><input id="xd" type="date" value="${esc(e.status==='due'?(e.due||e.date):e.date)}"></div>
      <div class="f xper"><label>使用期間</label><div class="inline" style="flex:1;justify-content:flex-end;gap:4px"><input id="xps" type="date" value="${esc(e.ps||'')}" style="max-width:140px;flex:none"><span class="faint">–</span><input id="xpe" type="date" value="${esc(e.pe||'')}" style="max-width:140px;flex:none"></div></div>
      <div class="f xper" style="min-height:0;padding-top:0;border-top:0"><span class="hint" id="xtime" style="margin-left:auto"></span></div>
    </div>
    <div class="fgroup">
      <div class="f col"><label id="xsrcl">${kind==='in'?'存到哪裡':'從哪裡扣'}</label><div class="seg" id="xsrc">${srcs.map(([k,v])=>`<button type="button" data-src="${esc(k)}" aria-pressed="${esc(e.src===k)}">${esc(k===NONE&&kind==='in'?'不存進存錢罐':v)}</button>`).join('')}</div></div>
    </div>
    <div class="fgroup">
      <div class="f"><label>記入收支</label><div class="seg" id="xnc" style="margin-left:auto"><button type="button" data-v="0" aria-pressed="${esc(!e.nc)}">記入</button><button type="button" data-v="1" aria-pressed="${esc(!!e.nc)}">不記入</button></div></div>
      <div class="f" id="xnch" style="min-height:0"${e.nc?'':' hidden'}><span class="hint">只留紀錄，不算進收支、預算、圖表和月報</span></div>
    </div>
    <div class="fgroup" id="xrbg"${kind==='in'?' hidden':''}>
      <div class="f"><label>報銷</label><div class="seg" id="xrb" style="margin-left:auto"><button type="button" data-v="0" aria-pressed="${esc(!e.rb)}">不用</button><button type="button" data-v="1" aria-pressed="${esc(!!e.rb)}">要報銷</button></div></div>
      <div class="f" id="xrbw"${e.rb?'':' hidden'}><label for="xrbn">誰要還</label><input id="xrbn" type="text" list="xrbl" value="${esc(e.rb?.who||'')}" placeholder="例如：公司、媽媽"><datalist id="xrbl">${rbWhos().map(w=>`<option value="${esc(w)}">`).join('')}</datalist></div>
      ${e.rb&&rbGot(e)?`<div class="f" style="min-height:0"><span class="hint" style="margin-left:auto;text-align:right">${(Array.isArray(e.rb.recv)?e.rb.recv:[{d:e.rb.done,a:rbGot(e)}]).map(r=>`${slash(r.d)} 收回 ${money(r.a)}`).join('<br>')}${e.rb.done?(rbLeft(e)?`<br>其餘 ${money(rbLeft(e))} 不收了`:''):`<br>還差 ${money(rbLeft(e))}`}</span></div>`:''}
    </div>
    <div class="fgroup">
      <div class="f col"><label for="xno">備註</label><textarea id="xno" maxlength="5000" placeholder="例如：帳單期間、幫誰代付">${esc(e.note)}</textarea></div>
      ${S.fields.map((f,i)=>`<div class="f"><label for="xf${i}">${esc(f)}</label><input id="xf${i}" type="text" value="${esc(e.extra[f]||'')}"></div>`).join('')}
      <div class="f col"><div class="row between"><label>收據・附件</label><label class="btn sm ghost"><input id="xr" type="file" accept="image/*,application/pdf" multiple hidden><span id="xrlabel">＋ 照片或 PDF</span></label></div><div class="rclist" id="xrlist"></div></div>
    </div>
    ${e.orig?`<div class="hint">Excel 原始名稱：${esc(e.orig)}</div>`:''}
    ${e.flag?`<div class="proto" id="xflag"><b>請確認：</b>${esc(e.flag)} <button class="btn sm" id="xok" style="margin-left:6px">沒問題</button></div>`:''}
    ${isNew?'':commentsBlock(e.id)}
    ${isNew?'':'<div id="xdelwrap"><button class="btn danger" style="width:100%" id="xdel">刪除這筆</button></div>'}
  </div>`,root=>{
    const $=s=>root.querySelector(s);
    const hadPeriod=!!(orig?.ps||orig?.pe);
    const sync=()=>{e.sub=$('#xs').value;e.asset=$('#xas').value;e.ps=$('#xps').value;e.pe=$('#xpe').value;e.date=$('#xd').value;
      const per=hadPeriod||wantsPeriod(e.asset,e.sub);root.querySelectorAll('.xper').forEach(x=>x.hidden=!per);if(!per){e.ps='';e.pe=''}
      const t=timing(e);$('#xtime').innerHTML=t?`這筆是 <b>${t}</b>（付款日在使用期間${t==='預付'?'之前':t==='後付'?'之後':'中間'}）`:'選填。有填的話圖表可以把金額平均分到每個月';
      const last=lastOf(e.asset,e.sub,e.id);$('#xlast').innerHTML=last?`上次：<b class="num">${money(last.amount)}</b>・${slash(last.date)}`:'';syncSelects(root);};
    const setSrc=k=>{if(!srcs.some(s=>s[0]===k))return;e.src=k;root.querySelectorAll('[data-src]').forEach(b=>b.setAttribute('aria-pressed',b.dataset.src===k))};
    const amountColor=()=>{$('#xa').style.color=kind==='in'?'var(--pos)':''};
    root.querySelectorAll('#xkind [data-kind]').forEach(b=>b.onclick=()=>{if(b.dataset.kind===kind)return;kind=b.dataset.kind;
      root.querySelectorAll('#xkind [data-kind]').forEach(x=>x.setAttribute('aria-pressed',x===b));
      const lastK=S.expenses.filter(x=>isInSub(x.sub)===(kind==='in')).sort((a,b)=>a.date<b.date?-1:1).at(-1),mk=sticky()[kind]||{};
      const first=okSub(mk.sub)&&isInSub(mk.sub)===(kind==='in')?mk.sub:lastK?.sub||S.cats.find(c=>(c.kind==='in')===(kind==='in')&&c.subs.length)?.subs[0]?.id||'';
      if(isNew&&!fixedAsset()&&mk.asset!==undefined&&okAsset(mk.asset))$('#xas').value=mk.asset;
      const xs=$('#xs');xs.innerHTML=subOptions(first,false,kind);
      $('#xsrcl').textContent=kind==='in'?'存到哪裡':'從哪裡扣';
      const nb=root.querySelector(`[data-src="${NONE}"]`);if(nb)nb.textContent=kind==='in'?'不存進存錢罐':NONE_LABEL;
      if(isNew&&okSrc(mk.src))setSrc(mk.src);else if(kind==='in')setSrc(NONE);
      $('#xrbg').hidden=kind==='in';if(kind==='in')rbOn=false;
      amountColor();prefill(!!mk.src);sync()});
    // new entries: fill cycle, method, period and the amount hint from the last record of this category
    // keepSrc: the jar came from 沿用上一筆, so the category's usual jar doesn't replace it
    const prefill=keepSrc=>{ if(!isNew) return; $('#xps').value='';$('#xpe').value='';$('#xa').placeholder=zeroText(); const last=lastOf($('#xas').value,$('#xs').value);
      const step=CYC[billCycle($('#xas').value,$('#xs').value)||last?.cycle]?.[1];
      if(last){ if(keepSrc!==true)setSrc(last.src);
        $('#xa').placeholder=(+last.amount).toFixed(cur()[2]);
        if(last.ps&&last.pe&&step){const ns=addDays(last.pe,1);$('#xps').value=ns;$('#xpe').value=addDays(addMonths(ns,step),-1);} }
      sync(); };
    root.querySelectorAll('[data-src]').forEach(b=>b.onclick=()=>setSrc(b.dataset.src));
    let rbOn=!!e.rb,ncOn=!!e.nc;
    root.querySelectorAll('#xnc [data-v]').forEach(b=>b.onclick=()=>{ncOn=b.dataset.v==='1';root.querySelectorAll('#xnc [data-v]').forEach(x=>x.setAttribute('aria-pressed',x===b));$('#xnch').hidden=!ncOn});
    root.querySelectorAll('#xrb [data-v]').forEach(b=>b.onclick=()=>{rbOn=b.dataset.v==='1';root.querySelectorAll('#xrb [data-v]').forEach(x=>x.setAttribute('aria-pressed',x===b));$('#xrbw').hidden=!rbOn;if(rbOn)$('#xrbn').focus()});
    root.querySelectorAll('[data-st]').forEach(b=>b.onclick=()=>{e.status=b.dataset.st;root.querySelectorAll('[data-st]').forEach(x=>x.setAttribute('aria-pressed',x===b));$('#xdl').textContent=e.status==='due'?'截止日':'付款日'});
    ['#xps','#xpe','#xd'].forEach(s=>$(s).oninput=sync);
    const keep=()=>prefill(!!sticky()[kind]?.src);$('#xs').onchange=keep;$('#xas').onchange=keep;
    // attachments: kept in a list until 儲存; removed ones are deleted then
    const rcs=rcList(e).map(x=>({...x})),rcGone=[];
    const drawRc=()=>{$('#xrlist').innerHTML=rcs.map((r,i)=>rcChip(r,i,true)).join('');
      $('#xrlist').querySelectorAll('[data-rv]').forEach(b=>b.onclick=()=>showReceipt(rcs,+b.dataset.rv));
      $('#xrlist').querySelectorAll('[data-rx]').forEach(b=>b.onclick=()=>{const [r]=rcs.splice(+b.dataset.rx,1);if(!r.data)rcGone.push(r.k);drawRc()})};
    $('#xr').onchange=async ev=>{const fs=[...ev.target.files];ev.target.value='';if(!fs.length)return;
      if(rcs.length+fs.length>RC_MAX){toast(`每筆最多 ${RC_MAX} 個附件`);fs.length=Math.max(0,RC_MAX-rcs.length)}
      $('#xrlabel').textContent='處理中…';
      for(const f of fs){try{const r=await readReceipt(f);rcs.push({k:rcs.some(x=>x.k===e.id)||rcGone.includes(e.id)?uid(e.id+'_'):e.id,...r})}catch(err){toast(`${f.name}：${err.message}`)}}
      $('#xrlabel').textContent='＋ 照片或 PDF';drawRc()};
    drawRc();
    if($('#xok'))$('#xok').onclick=()=>{e.flag=null;$('#xflag').remove();toast('按儲存後就不會再提醒')};
    $('#xsave').onclick=async ev=>{const btn=ev.currentTarget;
      const a=roundAmt($('#xa').value===''&&$('#xa').placeholder!==zeroText()?$('#xa').placeholder:$('#xa').value);
      if(!(a>0)){toast('請輸入大於 0 的金額');return}
      if(!realDate($('#xd').value)){toast('請選日期');$('#xd').focus();return}
      sync();
      if(!orig)e.cycle=billCycle(e.asset,e.sub)||'once';
      Object.assign(e,{amount:a,note:$('#xno').value.trim(),name:$('#xn').value.trim()});
      e.due=e.status==='due'?e.date:'';
      if(rbOn&&kind!=='in')e.rb={...(e.rb||{}),who:$('#xrbn').value.trim()};
      else if(e.rb){const mv=new Set([e.rb.mv,...(e.rb.recv||[]).map(r=>r.mv)].filter(Boolean));S.moves.filter(x=>mv.has(x.id)).forEach(m=>{m.deleted=Date.now();B.putMove(clean(m)).catch(fail)});S.moves=S.moves.filter(x=>!mv.has(x.id));delete e.rb}
      if(ncOn)e.nc=true;else delete e.nc;
      S.fields.forEach((f,i)=>{e.extra[f]=$('#xf'+i).value});
      rcGone.filter(k=>!rcs.some(r=>r.k===k)).forEach(k=>B.delReceipt(k).catch(fail));
      const writes=rcs.filter(r=>r.data).map(r=>B.putReceipt(r.k,{name:r.name,type:r.type,data:r.data}));
      if(rcs.length){e.files=rcs.map(({k,name,type})=>({k,name,type}));e.receipt={name:rcs[0].name,type:rcs[0].type}}else{delete e.files;delete e.receipt}
      if(!orig){e.at=Date.now();putSticky({kind,[kind]:{asset:e.asset,src:e.src,sub:e.sub},date:e.date})}
      if(orig)Object.assign(orig,e);else if(!S.expenses.includes(e))S.expenses.push(e);
      writes.push(B.putExpense(clean(e)));rerender();
      if(await saveFlow(btn,writes,isNew?(kind==='in'?'已記下收入':'已記下'):'已更新',closeSheet)!=='err')rcs.forEach(r=>delete r.data); // saved: don't upload again
    };
    if($('#xdel'))$('#xdel').onclick=()=>{closeSheet();trashExpense(orig)};
    if(!isNew)bindComments(root,e.id);
    amountColor();isNew?prefill(!preset?.src&&!!m0.src&&okSrc(m0.src)):sync();
    if(isNew)setTimeout(()=>$('#xa').focus(),250);
  },{label:'儲存',id:'xsave'});
}
/* ---------- 批次修改／刪除: records ticked in the list ---------- */
// every field starts at 不改 (leave as is); only the ones changed are written. One 復原 puts all of them back.
function batchEdit(list){
  if(!list.length)return;const K='__keep',keep=`<option value="${esc(K)}" selected>不改</option>`;
  const seg=(id,opts)=>`<div class="seg" id="${esc(id)}" style="margin-left:auto"><button type="button" data-v="${esc(K)}" aria-pressed="true">不改</button>${opts.map(([v,l])=>`<button type="button" data-v="${esc(v)}" aria-pressed="false">${l}</button>`).join('')}</div>`;
  openSheet(`批次修改 ${list.length} 筆`,`<div class="form">
    <div class="hint">只會改你有動到的欄位，其他保留原本的。</div>
    <div class="fgroup">
      <div class="f"><label for="bsub">類別</label><select id="bsub" data-title="類別">${keep}${subOptions('')}</select></div>
      <div class="f"><label for="bas">資產</label><select id="bas" data-title="資產">${keep}${assetOptions(null).replace(' selected','')}</select></div>
      <div class="f"><label for="bsrc">存錢罐</label><select id="bsrc" data-title="存錢罐">${keep}${S.jars.map(j=>`<option value="${esc(j.id)}">${esc(j.name)}</option>`).join('')}<option value="${esc(NONE)}">${NONE_LABEL}</option></select></div>
      <div class="f"><label for="bdate">日期</label><input id="bdate" type="date" placeholder="不改"></div>
      <div class="f"><label for="bname">名稱</label><input id="bname" type="text" placeholder="不改"></div>
    </div>
    <div class="fgroup">
      <div class="f"><label>狀態</label>${seg('bst',[['paid','已付'],['due','待繳']])}</div>
      <div class="f"><label>記入收支</label>${seg('bnc',[['0','記入'],['1','不記入']])}</div>
    </div></div>`,root=>{
    const $=q=>root.querySelector(q),val={bst:K,bnc:K};
    ['bst','bnc'].forEach(id=>root.querySelectorAll(`#${id} [data-v]`).forEach(b=>b.onclick=()=>{val[id]=b.dataset.v;root.querySelectorAll(`#${id} [data-v]`).forEach(x=>x.setAttribute('aria-pressed',x===b))}));
    syncSelects(root);
    $('#bok').onclick=async ev=>{
      const sub=$('#bsub').value,as=$('#bas').value,src=$('#bsrc').value,d=$('#bdate').value,nm=$('#bname').value.trim();
      if(sub===K&&as===K&&src===K&&!d&&!nm&&val.bst===K&&val.bnc===K){toast('沒有要改的欄位');return}
      const before=list.map(e=>[e,clean(e)]);
      list.forEach(e=>{
        if(sub!==K)e.sub=sub;if(as!==K)e.asset=as;if(src!==K)e.src=src;if(d)e.date=d;if(nm)e.name=nm;
        if(val.bst!==K)e.status=val.bst;if(val.bnc==='1')e.nc=true;else if(val.bnc==='0')delete e.nc;
        e.due=e.status==='due'?(d||e.due||e.date):''});
      rerender();const btn=ev.currentTarget;btn.disabled=true;btn.textContent='儲存中…';
      let r;try{r=await committed(list.map(e=>B.putExpense(clean(e))))}
      catch(err){console.error(err);btn.disabled=false;btn.textContent='套用';toast('沒有存到雲端：'+(err.code||err.message));return}
      closeSheet();
      undoToast(r==='ok'?`已修改 ${list.length} 筆`:`已修改 ${list.length} 筆（${LATER_MSG}）`,()=>{before.forEach(([e,o])=>{Object.keys(e).forEach(k=>delete e[k]);Object.assign(e,o);B.putExpense(clean(e)).catch(fail)});rerender();toast('已復原')});
    };
  },{label:'套用',id:'bok'});
}
function batchDelete(list){
  if(!list.length)return;const t=Date.now();
  list.forEach(e=>{e.deleted=t;B.putExpense(clean(e)).catch(fail)});
  const ids=new Set(list.map(e=>e.id));S.expenses=S.expenses.filter(x=>!ids.has(x.id));S.trash=[...(S.trash||[]),...list];F.sel.clear();rerender();
  undoToast(`已刪除 ${list.length} 筆，可以在「最近刪除」救回`,()=>{list.forEach(e=>{delete e.deleted;if(!S.expenses.includes(e))S.expenses.push(e);B.putExpense(clean(e)).catch(fail)});S.trash=S.trash.filter(x=>!ids.has(x.id));rerender();toast('已救回')});
}
/* ---------- 最近刪除: deleted records can be brought back for 30 days ---------- */
const TRASH_DAYS=30;
function trashExpense(e){
  e.deleted=Date.now();S.expenses=S.expenses.filter(x=>x!==e);S.trash=[...(S.trash||[]),e];B.putExpense(clean(e)).catch(fail);rerender();
  undoToast('已刪除，可以在「設定 → 帳號 → 最近刪除」救回',()=>restoreExpense(e));
}
function restoreExpense(e){delete e.deleted;S.trash=(S.trash||[]).filter(x=>x!==e);if(!S.expenses.includes(e))S.expenses.push(e);B.putExpense(clean(e)).catch(fail);rerender();toast('已救回')}
function trashMoves(ms){
  const t=Date.now();ms.forEach(m=>{m.deleted=t;B.putMove(clean(m)).catch(fail)});S.moves=S.moves.filter(x=>!ms.includes(x));S.movesTrash=[...(S.movesTrash||[]),...ms];rerender();
  undoToast('已刪除，可以在「設定 → 帳號 → 最近刪除」救回',()=>restoreMoves(ms));
}
function restoreMoves(ms){ms.forEach(m=>{delete m.deleted;if(!S.moves.includes(m))S.moves.push(m);B.putMove(clean(m)).catch(fail)});S.movesTrash=(S.movesTrash||[]).filter(x=>!ms.includes(x));rerender();toast('已救回')}
// permanently remove what has been in 最近刪除 for more than 30 days (done by whoever can edit, once per ledger opening)
let purged=null;
function purgeTrash(){
  if(!got.exp||!got.mov||!canEdit()||purged===LID)return;purged=LID;const old=Date.now()-TRASH_DAYS*864e5;
  (S.trash||[]).filter(e=>e.deleted<old).forEach(e=>B.delExpense(e.id,rcList(e).map(r=>r.k)).catch(()=>{}));
  (S.movesTrash||[]).filter(m=>m.deleted<old).forEach(m=>B.delMove(m.id).catch(()=>{}));
}
// one entry per deleted record (a transfer's two halves count as one)
function trashItems(){
  const xs=new Set(),out=[];
  (S.trash||[]).forEach(e=>out.push({at:e.deleted,label:withAsset(title(e),e.asset),sub:`${slash(e.date)}・${isIn(e)?'收入':'支出'}`,amount:sv(e),restore:()=>restoreExpense(e),purge:()=>{S.trash=S.trash.filter(x=>x!==e);B.delExpense(e.id,rcList(e).map(r=>r.k)).catch(fail)}}));
  (S.movesTrash||[]).forEach(m=>{if(m.xfer){if(xs.has(m.xfer))return;xs.add(m.xfer)}
    const pair=m.xfer?S.movesTrash.filter(x=>x.xfer===m.xfer):[m],o=pair.find(x=>x.kind==='out')||m,i=pair.find(x=>x.kind==='in');
    out.push({at:m.deleted,label:m.xfer?`互轉：${jarOf(o.jar)?.name||'?'} → ${jarOf(i?.jar)?.name||'?'}`:`${jarOf(m.jar)?.name||'存錢罐'}・${moveLabel(m)}`,sub:`${slash(m.date)}・存錢罐`,amount:m.xfer?+m.amount:(m.kind==='in'?+m.amount:-m.amount),
      restore:()=>restoreMoves(pair),purge:()=>{S.movesTrash=S.movesTrash.filter(x=>!pair.includes(x));pair.forEach(x=>B.delMove(x.id).catch(fail))}});
  });
  return out.sort((a,b)=>b.at-a.at);
}
function trashSheet(){
  const draw=root=>{const items=trashItems(),left=t=>Math.max(1,TRASH_DAYS-Math.floor((Date.now()-t)/864e5));
    root.querySelector('#tlist').innerHTML=items.map((it,k)=>`<div class="srow"><span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(it.label)}</span><span class="tiny muted">${it.sub}・${left(it.at)} 天後永久刪除</span></span>
      <span class="num small" style="white-space:nowrap">${money(it.amount,true)}</span><button class="btn sm" data-rs="${esc(k)}">救回</button><button class="xbtn" data-pg="${esc(k)}" aria-label="永久刪除">${ICON.trash}</button></div>`).join('')||'<div class="empty">沒有最近刪除的紀錄</div>';
    root.querySelectorAll('[data-rs]').forEach(b=>b.onclick=()=>{items[+b.dataset.rs].restore();draw(root)});
    root.querySelectorAll('[data-pg]').forEach(b=>b.onclick=()=>{if(b.dataset.sure){items[+b.dataset.pg].purge();draw(root);toast('已永久刪除')}else{b.dataset.sure=1;b.style.color='var(--neg)';toast('再按一次永久刪除')}});};
  openSheet('最近刪除',`<div class="stack"><div class="hint">刪除的紀錄會在這裡保留 ${TRASH_DAYS} 天，之後自動永久刪除。救回後會回到原本的位置。</div><div class="card list" id="tlist"></div></div>`,draw);
}
function confirmIn(wrap,fn){wrap.innerHTML='<div class="inline" style="justify-content:center"><span class="small muted">確定要刪除嗎？</span><button class="btn sm" id="cn">取消</button><button class="btn sm danger" id="cy">刪除</button></div>';
  wrap.querySelector('#cy').onclick=fn;wrap.querySelector('#cn').onclick=()=>{closeSheet()}}

/* ---------- setup ---------- */
const delBtn=(act,id,label)=>`<button class="xbtn" data-act="${esc(act)}" data-id="${esc(id)}" aria-label="${esc(label)}">${ICON.trash}</button>`;
function renderSetup(){
  const tabs=canEdit()?[['ledger','帳本'],['assets','資產'],['cats','類別'],['bills','提醒'],['prefs','偏好'],['data','帳號']]:[['ledger','帳本'],['prefs','偏好'],['data','帳號']];
  if(!tabs.some(t=>t[0]===setupTab))setupTab='ledger';
  let body='';
  if(setupTab==='ledger'){body=ledgerSettings();
  } else if(setupTab==='assets'){
    const dsel=S.defAsset==='-'||S.assets.some(a=>a.id===S.defAsset&&!a.archived)?S.defAsset:'';
    body=`<div class="card pad stack" style="gap:8px"><b>記一筆時預設資產</b><select data-edit="defasset" data-id="" data-title="記一筆時預設資產" style="width:100%">
      <option value=""${!dsel?' selected':''}>上次用的</option><option value="-"${dsel==='-'?' selected':''}>不指定資產</option>
      ${S.folders.map(f=>{const as=S.assets.filter(a=>a.folder===f.id&&!a.archived);return as.length?`<optgroup label="${esc(f.name)}">${as.map(a=>`<option value="${esc(a.id)}"${a.id===dsel?' selected':''}>${esc(a.name)}</option>`).join('')}</optgroup>`:''}).join('')}</select></div>
      <div class="hint">點資產可以改名稱、暱稱、圖示、分組，或封存、刪除。</div>`+S.folders.map(f=>{const as=S.assets.filter(a=>a.folder===f.id);
      return `<div class="card"><div class="srow"><b class="grow">${esc(f.name)}</b><button class="btn sm ghost" data-act="editfolder" data-id="${esc(f.id)}">編輯分組</button></div>
      ${as.map(a=>`<button class="item" data-act="editasset" data-id="${esc(a.id)}" style="${esc(a.archived?'opacity:.55':'')}">${assetIcon(a.kind)}<span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(a.name)}</span>${a.nick?`<span class="tiny muted">${esc(a.nick)}</span>`:''}</span>${a.archived?'<span class="pill">已封存</span>':''}<span class="faint">›</span></button>`).join('')}
      <button class="item" data-act="newasset" data-id="${esc(f.id)}"><span class="cic" style="--k:var(--accent)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg></span><span class="grow" style="color:var(--accent);font-weight:600">新增資產</span></button></div>`}).join('')+
      `<div class="inline"><button class="btn ghost" data-act="newfolder">＋ 新增分組</button>${S.folders.length>1?'<button class="btn ghost" data-act="sortfolders">調整分組順序</button>':''}</div>
      <div class="hint">資產可以是房子、車子或任何想分開記帳的東西，記帳時是選填的。分組用來把資產分開，例如個人、公司、家人；只有一組時首頁不會顯示組名。</div>`;
  } else if(setupTab==='cats'){
    const cnt=id=>S.expenses.filter(e=>e.sub===id).length;
    body=`<div class="hint">點小類可以改名、搬到別的大類或刪除；點「編輯」可以改大類名稱、設定它是支出還是收入、調整小類順序。</div>`+
      S.cats.map(c=>`<div class="card pad stack" style="gap:12px"><div class="row">${catIcon(c.id)}<b class="grow">${esc(c.name)}${c.kind==='in'?' <span class="pill acc">收入</span>':''}</b><button class="btn sm ghost" data-act="editcat" data-id="${esc(c.id)}">編輯</button></div>
        <div class="subgrid">${c.subs.map(x=>`<button class="stile" data-act="editsub" data-id="${esc(x.id)}">${catIcon(c.id,true,x.id)}<span class="ell">${esc(x.name)}</span>${cnt(x.id)?`<span class="tiny faint num">${cnt(x.id)}</span>`:''}</button>`).join('')}<button class="stile add" data-act="newsub" data-id="${esc(c.id)}">＋ 新增小類</button></div></div>`).join('')+
      `<div class="inline"><button class="btn ghost" data-act="newcat">＋ 新增大類</button><button class="btn ghost" data-act="sortcats">調整大類順序</button><button class="btn ghost" data-act="tplcats">套用範本…</button></div>
      <details class="card adv"${S.fields.length?' open':''}><summary class="srow"><b class="grow">進階設定</b><span class="tiny muted">自訂欄位${S.fields.length?`（${S.fields.length}）`:''}</span></summary>
        <div class="pad stack" style="gap:12px;padding-top:0"><div class="row"><b class="grow small">自訂欄位</b>${S.fields.length>1?'<button class="btn sm ghost" data-act="sortlist" data-id="fields">調整順序</button>':''}</div>
        <div class="small muted">需要多記一些資訊時才用，例如「發票號碼」「里程數」。新增後會出現在記一筆的最下面。</div>
        <div class="chips">${S.fields.map((f,i)=>`<button class="chip" data-act="edititem" data-id="fields:${i}">${esc(f)}</button>`).join('')}<button class="chip addchip" data-act="newitem" data-id="fields">＋ 新增</button></div></div></details>`;
  } else if(setupTab==='bills'){
    const up=upcoming();
    body=`<div class="hint">App 會用「上一次付款日 + 週期」推算下次大概什麼時候要繳。記了新的一筆，下次日期就會自動往後推。點帳單可以修改或刪除。</div>
    <div class="card">${S.bills.map(b=>{const u=up.find(x=>x.asset===b.asset&&x.sub===b.sub);return `<div class="billrow"><button class="item" data-act="editbill" data-id="${esc(b.id)}" style="${esc(b.on?'':'opacity:.55')}">${catIcon(catOf(b.sub)?.id,false,b.sub)}<span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(withAsset(subName(b.sub),b.asset))}</span><span class="tiny muted">${CYC[b.cycle][0]}・${b.mode==='pre'?'預付':'後付'}・下次 ${u?slash(u.date):'—'}・提前 ${b.lead} 天</span></span></button>
      <button class="btn sm ${b.on?'primary':'ghost'}" data-act="billon" data-id="${esc(b.id)}" aria-label="${esc(b.on?'關閉提醒':'開啟提醒')}">${b.on?'開':'關'}</button></div>`}).join('')||'<div class="empty">還沒有固定帳單</div>'}
      <button class="item" data-act="newbill"><span class="cic" style="--k:var(--accent)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg></span><span class="grow" style="color:var(--accent);font-weight:600">新增固定帳單</span></button></div>
      <div class="card"><div class="srow"><b class="grow">存錢罐低於多少時提醒</b></div>${S.jars.filter(jarAlerts).map(j=>`<div class="srow" style="padding-left:28px"><span class="grow">${esc(j.name)}</span><input type="number" class="search num" style="width:120px;text-align:right;padding:6px 10px" value="${esc(j.alert)}" data-edit="jaralert" data-id="${esc(j.id)}" aria-label="${esc(j.name)} 提醒金額"></div>`).join('')||'<div class="srow small muted">還沒有存錢罐</div>'}</div>
      <div class="hint">提醒會顯示在首頁的「接下來要繳」。要收到 iPhone 推播通知，到「設定 → 偏好 → 推播通知」開啟。</div>`;
  } else if(setupTab==='prefs'){
    loadFonts(Object.keys(FONTS));
    body=lockCard()+pushCard()+`<button class="card pad row" data-act="guide" style="text-align:left"><span class="dot">${ICON.pick}</span><span class="grow"><b>使用說明</b><span class="tiny muted" style="display:block">再看一次第一次打開時的介紹${isIOS()?'・加入主畫面的步驟':''}</span></span><span class="muted">›</span></button>
      ${isIOS()?'<button class="btn ghost sm" data-act="a2hs" style="align-self:flex-start">iPhone／iPad 加入主畫面的步驟</button>':''}
      <div class="card"><div class="srow"><b class="grow">字體</b></div>${Object.entries(FONTS).map(([k,[n,fam]])=>`<button class="item" data-act="font" data-id="${esc(k)}" style="font-family:${fam?`'${fam}',`:''}${BASE_UI.replace(/"/g,"'")}">
        <span class="chk${(PREFS.font||'system')===k?' on':''}" style="border-radius:50%">${(PREFS.font||'system')===k?ICON.check:''}</span>
        <span class="grow"><span style="display:block;font-weight:600">${n}</span><span class="small muted">比記本・十一月電費 ${money(-238.68)}・存錢罐</span></span></button>`).join('')}</div>
      <div class="card"><div class="srow"><b class="grow">自己的字型檔</b></div>
        ${CUSTOM_FONT?`<button class="item" data-act="font" data-id="custom" style="font-family:'BiledgerCustom',${BASE_UI.replace(/"/g,"'")}">
          <span class="chk${PREFS.font==='custom'?' on':''}" style="border-radius:50%">${PREFS.font==='custom'?ICON.check:''}</span>
          <span class="grow"><span style="display:block;font-weight:600">${esc(CUSTOM_FONT.name)}</span><span class="small muted">比記本・十一月電費 ${money(-238.68)}・存錢罐</span></span></button>`
          :PREFS.font==='custom'?'<div class="srow small muted">你在別的裝置選了自己的字型，這台裝置還沒上傳字型檔，所以先用系統字體。</div>':''}
        <div class="srow"><label class="btn sm"><input type="file" id="fontup" accept=".ttf,.otf,.woff,.woff2" hidden>${CUSTOM_FONT?'換一個字型檔':'上傳字型檔'}</label>${CUSTOM_FONT?'<button class="btn sm ghost" data-act="fontdel">從這台裝置移除</button>':''}<span id="fontmsg" class="tiny muted"></span></div></div>
      <div class="hint">字型檔只存在這台裝置，不會上傳到雲端，所以 iPhone、iPad、Mac 要各自上傳一次。建議把 App 加到主畫面，Safari 才不會在你很久沒打開時清掉它。</div>
      <div class="card"><div class="srow"><b class="grow">我的圖示</b><label class="btn sm"><input type="file" id="icup2" accept="image/svg+xml,image/png,image/jpeg,image/webp" multiple hidden>＋ 上傳</label></div>
        ${allIcons().map(ic=>`<div class="srow"><span class="dot" style="width:34px;height:34px">${iconHTML('u:'+ic.id)}</span><span class="grow">${esc(ic.name)}</span>${delBtn('delicon',ic.id,'刪除圖示')}</div>`).join('')||'<div class="srow small muted">還沒有自己的圖示。上傳後，在「資產」點圖示就可以選。</div>'}</div><div class="tiny faint" style="text-align:center">比記本 版本 ${APP_VER}</div>`;
  } else {
    const flags=S.expenses.filter(e=>e.flag), u=USER||{}, linked=(u.providerData||[]).map(p=>p.providerId);
    body=`<div class="card"><div class="srow"><span class="grow"><b>${esc(u.displayName||u.email||'已登入')}</b><span class="tiny muted" style="display:block">${esc(u.email||'')}</span></span><button class="btn sm ghost" data-act="logout">登出</button></div>
      ${[['google','google.com'],['github','github.com']].map(([k,p])=>`<div class="srow"><span class="grow">${B.providerLabel(p)} 登入</span>${linked.includes(p)?'<span class="small" style="color:var(--accent);font-weight:600">已連結 ✓</span>':`<button class="btn sm" data-act="linkp" data-id="${esc(k)}">連結</button>`}</div>`).join('')}
      <div class="srow"><span class="grow">Email 和密碼登入</span>${linked.includes('password')?'<span class="small" style="color:var(--accent);font-weight:600">已設定 ✓</span>':'<button class="btn sm" data-act="addpw">設定密碼</button>'}</div></div>
      <div class="hint">連結多種登入方式後，用哪一種登入都會看到同一份資料。</div>
      <div class="card"><div class="srow"><b class="grow">Excel 匯出與備份</b></div>
        <div class="srow xrow"><span class="grow"><b>備份到 iCloud</b><span class="tiny muted" style="display:block">把完整帳本 Excel 存進 iCloud 雲碟（也可以選 Google 雲端硬碟）。</span></span><button class="btn primary sm" data-act="icloud">備份</button></div>
        <div class="srow xrow"><span class="grow"><b>完整帳本 Excel</b><span class="tiny muted" style="display:block">所有紀錄：總覽、收支明細、月度損益、年度類別、資產收支、存錢罐和預算。也是完整備份（含留言、圖示、最近刪除和收據；收據太多放不下時會另外提示），可以用「匯入」還原。</span><span class="tiny" style="display:block;margin-top:2px;${backupDays()>30?'color:var(--warn)':'color:var(--muted)'}">${backupText()}</span></span><button class="btn sm" data-act="exportx">匯出</button></div>
        <div class="srow xrow"><span class="grow"><b>單月報表 Excel</b><span class="tiny muted" style="display:block">只有一個月：收支摘要、明細和收據照片，適合每月給家人或會計看。</span></span><button class="btn sm" data-tab="report">選月份</button></div>
        ${canEdit()?`<button class="item" data-act="trash"><span class="cic" style="--k:var(--muted)">${ICON.trash}</span><span class="grow"><b>最近刪除</b><span class="tiny muted" style="display:block">刪掉的紀錄保留 ${TRASH_DAYS} 天，可以救回</span></span><span class="tiny muted num">${trashItems().length||''}</span><span class="faint">›</span></button>`:''}
        ${canEdit()?`<div class="srow xrow"><span class="grow"><b>匯入銀行明細</b><span class="tiny muted" style="display:block">任何銀行或信用卡網銀下載的 CSV、OFX／QFX、QIF 檔（台灣、澳洲、美國、英國、日本…都可以）。會自動判斷類別、跳過重複，確認後才加進帳本。</span>
          ${[...new Set([...(S.bankImports||[]).filter(i=>!i.undone).map(i=>i.jar||''),...S.expenses.filter(e=>e.bankRef).map(e=>e.src&&e.src!==NONE?e.src:'')])].map(j=>{const d=lastImported(j);return d?`<span class="tiny" style="display:block;margin-top:2px;color:var(--accent)">${esc(j?jarOf(j)?.name||'存錢罐':'不對應存錢罐')}：上次匯入到 ${slash(d)}</span>`:''}).join('')}
          <details class="how" style="margin-top:4px"><summary>怎麼下載明細檔</summary><div class="tiny muted">用瀏覽器登入網路銀行（手機 App 常常不能下載）→ 帳戶 → 交易明細／Transactions → 選日期範圍 → 下載／匯出／Export → 選 <b>CSV</b>（或 Excel 旁邊的 CSV、OFX、QIF、Quicken、Money）。<br>Excel 檔（.xlsx）請先用 Excel 或 Numbers 另存成 CSV。<br>不同銀行的欄位不一樣也沒關係，匯入時可以在「檔案格式」指定哪一欄是日期、說明、金額。</div></details></span><label class="btn sm"><input type="file" id="bankfile" accept=".csv,.ofx,.qfx,.qif,.txt,text/csv" hidden>選檔案</label></div>
        ${(S.bankImports||[]).some(i=>!i.undone)?`<button class="item" data-act="imports"><span class="cic" style="--k:var(--muted)">${ICON.in}</span><span class="grow"><b>匯入紀錄</b><span class="tiny muted" style="display:block">匯入錯了可以整批移除，不用清除帳本</span></span><span class="faint">›</span></button>`:''}`:''}
        <div class="srow"><span class="grow small muted">從 Excel 還原或搬家</span><label class="btn sm ghost" data-eo><input type="file" id="impfile" accept=".xlsx" hidden>匯入 Excel</label></div><div id="impwrap"></div></div>

      ${flags.length&&canEdit()?`<div class="card"><div class="srow"><b class="grow">匯入資料確認（${flags.length}）</b></div>
      ${flags.map(e=>`<button class="item" data-act="edit" data-id="${esc(e.id)}"><span class="grow"><b class="ell" style="display:block">${esc(withAsset(title(e),e.asset))}</b><span class="tiny muted">${esc(e.flag)}</span></span><span class="muted">›</span></button>`).join('')}</div>`:''}`;
  }
  main.innerHTML=topbar('設定','',gearBtn())+`<div class="stack"><div class="seg fill" role="tablist">${tabs.map(([k,l])=>`<button data-act="stab" data-v="${esc(k)}" aria-pressed="${esc(setupTab===k)}">${l}</button>`).join('')}</div>${body}</div>`;
  if(setupTab==='ledger')bindLedgerSettings();
  if(setupTab==='prefs'){bindPush();bindLock()}
  const bf=document.getElementById('bankfile');if(bf)bf.onchange=ev=>{const f=ev.target.files[0];ev.target.value='';if(f)bankImport(f)};
  const imp=document.getElementById('impfile');if(imp)imp.onchange=ev=>{const f=ev.target.files[0];if(f)importFlow(f,document.getElementById('impwrap'))};
  const fu=document.getElementById('fontup');if(fu)fu.onchange=async ev=>{const f=ev.target.files[0];if(!f)return;document.getElementById('fontmsg').textContent='讀取中…';
    try{await uploadFont(f);S.font='custom';applyFont('custom');saveCfg();toast('已套用字型');renderSetup()}catch(e){document.getElementById('fontmsg').textContent='';toast(e.message)}};
  const iu=document.getElementById('icup2');if(iu)iu.onchange=async ev=>{if(await uploadIcons(ev.target.files))renderSetup()};
}
function setupEdit(el){
  const id=el.dataset.id,v=el.value.trim(),k=el.dataset.edit;
  const sub=()=>{for(const c of S.cats){const s=c.subs.find(s=>s.id===id);if(s)return s}};
  if(k==='folder')S.folders.find(f=>f.id===id).name=v||'未命名';
  if(k==='asset')S.assets.find(a=>a.id===id).name=v||'未命名';
  if(k==='nick')S.assets.find(a=>a.id===id).nick=v;
  if(k==='defasset'){S.defAsset=v;toast(v?'已設定預設資產':'改回用上次的資產')}
  if(k==='move'){S.assets.find(a=>a.id===id).folder=v;renderSetup()}
  if(k==='cat')S.cats.find(c=>c.id===id).name=v||'未命名';
  if(k==='sub')sub().name=v||'未命名';
  if(k==='method'){const old=S.methods[+id];S.methods[+id]=v;S.expenses.forEach(e=>{if(e.method===old){e.method=v;B.putExpense(clean(e)).catch(fail)}})}
  if(k==='field')S.fields[+id]=v;
  if(k==='bcycle'){S.bills.find(b=>b.id===id).cycle=v;renderSetup()}
  if(k==='jaralert')jarOf(id).alert=+v||0;
  if(k==='currency'){S.currency=v;renderSetup()}
  if(k==='fy'){S.fyStart=+v;renderSetup()}
  if(['bbuf','bextra','bjar','bevery','bdays'].includes(k)){S.budget={...defaultConfig().budget,...(S.budget||{})};
    const f={bbuf:'buffer',bextra:'extra',bjar:'jar',bevery:'every',bdays:'days'}[k];S.budget[f]=['jar','every'].includes(f)?v:Math.max(0,+v||0);rerender()}
  if(k==='kind'){S.assets.find(a=>a.id===id).kind=v;renderSetup()}
  saveCfg();
}

/* ---------- sheet ---------- */
// ok = {label,id}: the confirming button sits at the top right; layer 'pick' opens above another sheet
function openSheet(t,html,mount,ok,layer){
  const pick=layer==='pick',r=document.getElementById(pick?'pickroot':'sheetroot'),close=pick?closePicker:closeSheet,sid=pick?'pscrim':'scrim';
  r.innerHTML=`<div class="scrim" id="${esc(sid)}"><div class="sheet" role="dialog" aria-modal="true" aria-label="${esc(t)}"><div class="grab"></div><div class="sh"><button class="btn sm ghost" data-close>取消</button><h3>${esc(t)}</h3>${ok?`<button class="btn sm primary" id="${esc(ok.id)}">${esc(ok.label)}</button>`:'<span style="width:58px"></span>'}</div>${html}</div></div>`;
  r.querySelector('#'+sid).addEventListener('click',ev=>{if(ev.target.id===sid)close()});
  r.querySelector('[data-close]').onclick=close;
  mount&&mount(r);
}
// deletions in settings happen at once, with a few seconds to undo
const cfgSnap=()=>clean(Object.fromEntries(CFG_KEYS.map(k=>[k,S[k]])));
function undoToast(msg,undo){
  document.querySelectorAll('.toast.undo').forEach(t=>t.remove());
  const t=document.createElement('div');t.className='toast undo';t.innerHTML=`<span>${esc(msg)}</span><button type="button">復原</button>`;
  document.body.appendChild(t);const timer=setTimeout(()=>t.remove(),6000);
  t.querySelector('button').onclick=()=>{clearTimeout(timer);t.remove();undo()};
}
function withUndo(msg,change){const snap=cfgSnap();change();saveCfg();rerender();undoToast(msg,()=>{Object.assign(S,snap);saveCfg();rerender();toast('已復原')})}
const GRIP='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M5 8h14M5 12h14M5 16h14"/></svg>';
function reorderSheet(title,items,onDone){
  openSheet(title,`<div class="hint" style="margin-bottom:8px">按住右邊的 ☰ 上下拖曳，排好後按「完成」。</div>
    <div class="card list" id="rl">${items.map(it=>`<div class="srow ro" data-id="${esc(it.id)}">${it.icon||''}<span class="grow ell">${esc(it.label)}</span><span class="grip" aria-label="拖曳">${GRIP}</span></div>`).join('')}</div>`,root=>{
    const list=root.querySelector('#rl');let drag=null;
    list.addEventListener('pointerdown',ev=>{const g=ev.target.closest('.grip');if(!g)return;ev.preventDefault();drag=g.closest('.ro');drag.classList.add('dragging');g.setPointerCapture(ev.pointerId)});
    list.addEventListener('pointermove',ev=>{if(!drag)return;
      const after=[...list.children].filter(r=>r!==drag).find(r=>{const b=r.getBoundingClientRect();return ev.clientY<b.top+b.height/2});
      list.insertBefore(drag,after||null)});
    const end=()=>{drag?.classList.remove('dragging');drag=null};
    list.addEventListener('pointerup',end);list.addEventListener('pointercancel',end);
    root.querySelector('#rdone').onclick=()=>{onDone([...list.children].map(r=>r.dataset.id));saveCfg();closeSheet();rerender();cfgSaved('已更新順序')};
  },{label:'完成',id:'rdone'});
}
function closeSheet(){document.getElementById('sheetroot').innerHTML=''}
document.addEventListener('keydown',ev=>{if(ev.key!=='Escape')return;if(document.getElementById('pickroot').innerHTML)closePicker();else closeSheet()});

/* ---------- boot, routing & events ---------- */

const VIEWS={home:renderHome,list:renderList,report:renderReport,budget:renderBudget,chart:renderChart,jar:renderJar,setup:renderSetup};
function go(t){tab=VIEWS[t]?t:'home';if(GROUP_OF[tab])LAST_SUB[GROUP_OF[tab]]=tab;
  document.querySelectorAll('.tab[data-tab]').forEach(b=>b.setAttribute('aria-current',b.dataset.tab===tab||(b.dataset.group||'').split(',').includes(tab)?'page':'false'));
  VIEWS[tab]();window.scrollTo(0,0);try{if(location.hash.slice(1)!==tab)history.replaceState(null,'','#'+tab)}catch(e){}}
function rerender(){const y=window.scrollY;VIEWS[tab]();window.scrollTo(0,y)}
document.addEventListener('click',ev=>{
  const t=ev.target.closest('[data-tab]');if(t&&!t.closest('#sheetroot')){go(t.dataset.group&&!t.closest('.subnav')?LAST_SUB[t.dataset.tab]||t.dataset.tab:t.dataset.tab);return}
  const b=ev.target.closest('[data-act]');if(!b||b.closest('#sheetroot .form'))return;const id=b.dataset.id,act=b.dataset.act;
  ({
    add:()=>{if(canEdit())expenseForm()},
    edit:()=>{const x=S.expenses.find(e=>e.id===id);if(!x)return;canEdit()?expenseForm(x):viewExpense(x)},
    addfrom:()=>{if(!canEdit())return;const bl=S.bills.find(x=>x.id===id);expenseForm(null,{asset:bl.asset,sub:bl.sub,cycle:bl.cycle})},
    toggle:()=>{F.sel.has(id)?F.sel.delete(id):F.sel.add(id);rerender()},
    pickmode:()=>{F.pick=!F.pick;if(!F.pick)F.sel.clear();rerender()},
    pickall:()=>{filtered().forEach(e=>F.sel.add(e.id));rerender()},
    pickclear:()=>{F.sel.clear();rerender()},
    pickedit:()=>{if(canEdit())batchEdit(S.expenses.filter(e=>F.sel.has(e.id)))},
    pickdel:()=>{if(canEdit())batchDelete(S.expenses.filter(e=>F.sel.has(e.id)))},
    assetlist:()=>{F.asset=id;F.cat='all';F.period='year';F.q='';go('list')},
    request:()=>requestSheet(id||curJar), deposit:()=>moveForm(null,'in',id||curJar), xfer:()=>xferForm(null,id||curJar), adjust:()=>moveForm(null,'out',id||curJar),
    editmove:()=>{if(!canEdit())return;const m=S.moves.find(x=>x.id===id);m?.xfer?xferForm(m.xfer):moveForm(m)},
    openjar:()=>{curJar=id;go('jar')}, pickjar:()=>{curJar=id;renderJar()},
    newjar:()=>jarForm(), editjar:()=>jarForm(jarOf(id)),
    pinjar:()=>{const j=jarOf(id);j.pin=!j.pin;saveCfg();renderJar();toast(j.pin?'已釘選到首頁':'已從首頁移除')},
    goreview:()=>{setupTab='data';go('setup')}, gobills:()=>{setupTab='bills';go('setup')}, goassets:()=>{setupTab='assets';go('setup')},
    csub:()=>{const p=C.picks[C.by],i=p.indexOf(id);if(i>=0)p.splice(i,1);else{if(p.length>=MAXS){toast(`最多同時比較 ${MAXS} 項`);return}p.push(id);slotFor(id)}renderChart()},
    cby:()=>{C.by=b.dataset.v;renderChart()},
    cpick:()=>chartPicker(),
    cmode:()=>{C.mode=b.dataset.v;renderChart()}, crange:()=>{C.range=b.dataset.v==='all'?'all':+b.dataset.v;renderChart()},
    stab:()=>{setupTab=b.dataset.v;renderSetup()},
    tplcats:()=>applyTemplateSheet(),
    imports:()=>importsSheet(),
    fontdel:async()=>{await IDB.del('font').catch(()=>{});CUSTOM_FONT=null;if(PREFS.font==='custom'){PREFS.font='system';B.setPrefs(USER.uid,{font:'system'})}applyFont(PREFS.font);renderSetup()},
    logout:()=>B.logout(),
    lockset:()=>pinSheet('set'), lockoff:()=>pinSheet('off'), locknow:()=>showLock(()=>B.logout()),
    linkp:()=>B.linkProvider(id).then(()=>{toast('已連結');renderSetup()}).catch(e=>toast(e.message)),
    exportx:()=>doExport(),
    icloud:()=>cloudBackup(),
    rbdone:()=>rbDone(S.expenses.find(x=>x.id===id)),
    editasset:()=>assetForm(S.assets.find(a=>a.id===id)), newasset:()=>assetForm(null,id),
    editfolder:()=>folderForm(S.folders.find(f=>f.id===id)), newfolder:()=>folderForm(null),
    sortfolders:()=>reorderSheet('調整分組順序',S.folders.map(f=>({id:f.id,label:f.name})),ids=>{S.folders=ids.map(i=>S.folders.find(f=>f.id===i))}),
    editcat:()=>catForm(S.cats.find(c=>c.id===id)), newcat:()=>catForm(null),
    sortcats:()=>reorderSheet('調整大類順序',S.cats.map(c=>({id:c.id,label:c.name,icon:catIcon(c.id,true)})),ids=>{S.cats=ids.map(i=>S.cats.find(c=>c.id===i))}),
    editsub:()=>subForm(id), newsub:()=>subForm(null,id),
    edititem:()=>{const [k,i]=id.split(':');itemForm(k,+i)}, newitem:()=>itemForm(id,null),
    sortlist:()=>reorderSheet(id==='methods'?'調整付款方式順序':'調整自訂欄位順序',S[id].map((x,i)=>({id:String(i),label:x})),ids=>{S[id]=ids.map(i=>S[id][+i])}),
    editbill:()=>billForm(S.bills.find(b=>b.id===id)), newbill:()=>billForm(null),
    billon:()=>{const x=S.bills.find(x=>x.id===id);x.on=!x.on;saveCfg();renderSetup()},
    sortjars:()=>reorderSheet('調整存錢罐順序',S.jars.map(j=>({id:j.id,label:j.name})),ids=>{S.jars=ids.map(i=>S.jars.find(j=>j.id===i))}),
    delicon:()=>{const ic=allIcons().find(i=>i.id===id);if(!ic)return;const inL=(S.icons||[]).includes(ic)||(S.icons||[]).some(i=>i.id===id),inM=MYICONS.some(i=>i.id===id);const {id:_,...data}=ic;
      if(inL&&canEdit()){S.icons=S.icons.filter(i=>i.id!==id);B.delIcon(id).catch(fail)}if(inM){MYICONS=MYICONS.filter(i=>i.id!==id);B.delMyIcon(USER.uid,id).catch(()=>{})}renderSetup();
      undoToast(`已刪除圖示「${ic.name}」`,()=>{if(inL&&canEdit()){S.icons=[...S.icons,ic];B.putIcon(id,data).catch(fail)}if(inM){MYICONS.push(ic);B.putMyIcon(USER.uid,id,data).catch(()=>{})}renderSetup()})},
    clearall:()=>clearAllForm(),
    font:()=>{PREFS.font=id;applyFont(id);B.setPrefs(USER.uid,{font:id});renderSetup()},
    ledgers:()=>ledgerSheet(),
    pushon:()=>pushOn(b),
    pushoff:async()=>{await B.disablePush(USER.uid);PUSH=await B.getPush(USER.uid);if(!Object.keys(PUSH.tokens||{}).length)await B.setPush(USER.uid,{on:false});toast('這台裝置已關閉通知');renderSetup()},
    pushtest:()=>pushTest(),
    rpm:()=>{RP.month=addMonths(RP.month+'-01',+b.dataset.v).slice(0,7);renderReport()},
    rpx:()=>exportReport(),
    rptxt:()=>{const t=reportText(monthReport(RP.month,RP.asset));(navigator.clipboard?navigator.clipboard.writeText(t):Promise.reject()).then(()=>toast('已複製文字摘要')).catch(()=>openSheet('文字摘要',`<pre class="req">${esc(t)}</pre>`))},
    bplan:()=>{const m=budgetModel();S.budget={...defaultConfig().budget,...(S.budget||{})};S.budget.plans={...(S.budget.plans||{}),[m.fy]:{total:Math.round(m.projected*(1+m.buf)*100)/100,at:Date.now(),items:Object.fromEntries(m.items.map(i=>[i.b.id,Math.round(i.total*100)/100]))}};saveCfg();rerender();toast('已鎖定本年度預算')},
    bunlock:()=>{const fy=fyOf(TODAY);withUndo('已取消鎖定',()=>{const p={...(S.budget.plans||{})};delete p[fy];S.budget={...S.budget,plans:p}})},
    budgetin:()=>{const sp=savingsPlan(budgetModel());moveForm(null,'in',id);setTimeout(()=>{const a=document.getElementById('ja'),n=document.getElementById('jn');if(a)a.value=sp.per.toFixed(cur()[2]);if(n)n.value='帳單存款'},60)},
    addpw:()=>passwordForm(),
    trash:()=>trashSheet(),
    quick:()=>quickRecord(b.dataset.k,id),
    banx:()=>{const days=id==='backup'?7:id==='ios'?3650:0;LS.set('ban:'+id+':'+LID,addDays(TODAY,days));b.closest('.banner')?.remove()},
    a2hs:()=>a2hsSheet(),
    allledgers:()=>allLedgersSheet(),
    guide:()=>onboarding(),
  })[act]?.();
});
document.addEventListener('change',ev=>{const bj=ev.target.closest('[data-bankjar]');if(bj){const f=bj.files[0];bj.value='';if(f)bankImport(f,bj.dataset.bankjar);return}
  const el=ev.target.closest('[data-edit]');if(el&&!el.closest('#sheetroot'))setupEdit(el)});
window.addEventListener('hashchange',()=>{const h=location.hash.slice(1);if(h&&h!==tab&&VIEWS[h])go(h)});
let rt;window.addEventListener('resize',()=>{clearTimeout(rt);rt=setTimeout(()=>{if(tab==='chart')renderChart()},150)});

/* ---------- cloud glue ---------- */
let USER=null, SYNCED=true, OFFLINE=false;
function syncLabel(){return `<span class="syncdot${SYNCED&&!OFFLINE?'':' off'}"></span>${OFFLINE?'離線中，連上網路後會同步':SYNCED?'已同步':'同步中…'}`}

// photos are shrunk so each receipt fits in one database document (< 1 MB)
async function readReceipt(f){
  const asData=blob=>new Promise((ok,no)=>{const r=new FileReader();r.onload=()=>ok(r.result);r.onerror=no;r.readAsDataURL(blob)});
  if(f.type==='application/pdf'){
    if(f.size>700000) throw new Error('PDF 太大了（上限 700 KB），可以改拍照片');
    return {name:f.name,type:f.type,data:await asData(f)};
  }
  if(!f.type.startsWith('image/')) throw new Error('只能放照片或 PDF');
  const img=await createImageBitmap(f).catch(()=>{throw new Error('讀不到這張照片，請換一張試試')});
  let max=1600,q=0.8,data='';
  for(let i=0;i<5;i++){
    const k=Math.min(1,max/Math.max(img.width,img.height)),c=document.createElement('canvas');
    c.width=Math.round(img.width*k);c.height=Math.round(img.height*k);c.getContext('2d').drawImage(img,0,0,c.width,c.height);
    data=c.toDataURL('image/jpeg',q); if(data.length<900000) break; max*=0.8;q-=0.1;
  }
  if(data.length>=900000) throw new Error('照片太大了，請換一張');
  return {name:f.name.replace(/\.\w+$/,'')+'.jpg',type:'image/jpeg',data};
}
// a record's attachments: e.files [{k,name,type}] (k = id in receipts); older records have one, stored under the record's own id
const RC_MAX=10;
function rcList(e){return e?.files?.length?e.files:e?.receipt?[{k:e.id,name:e.receipt.name||'收據',type:e.receipt.type||''}]:[]}
function rcChip(r,i,edit){const pdf=r.type==='application/pdf';
  return `<span class="rcchip"><button type="button" class="rcv" data-rv="${esc(i)}">${safeImg(r.data)&&!pdf?`<img src="${esc(safeImg(r.data))}" alt="">`:`<span class="rci">${isvg(pdf?'doc':'camera')}</span>`}<span class="rcn">${esc(pdf?r.name:`照片 ${i+1}`)}</span></button>${edit?`<button type="button" class="rcx" data-rx="${esc(i)}" aria-label="移除">×</button>`:''}</span>`}
// list: attachments (saved ones are fetched; unsaved ones carry their data); swipe or ‹ › to move between them
async function showReceipt(list,at=0){
  if(typeof list==='string')list=[{k:list}];
  const cache={};let i=at;
  openSheet(list.length>1?'收據・附件':'收據','<div class="rcview"><div class="rcbody"><div class="spin"></div></div>'+(list.length>1?'<div class="row between rcnav"><button type="button" class="btn sm" id="rcp">‹</button><span class="small muted num" id="rcc"></span><button type="button" class="btn sm" id="rcn">›</button></div>':'')+'</div>',root=>{
    const body=root.querySelector('.rcbody');
    const show=async()=>{const c=root.querySelector('#rcc');if(c)c.textContent=`${i+1} / ${list.length}`;
      const it=list[i];body.innerHTML='<div class="spin"></div>';
      try{const r=it.data?it:(cache[it.k]??=await B.getReceipt(it.k));if(list[i]!==it)return;
        if(!r){body.innerHTML='<div class="empty">找不到這個附件</div>';return}
        if(r.type==='application/pdf'){if(!safePdf(r.data)){body.innerHTML='<div class="empty">這個附件的格式不對，沒辦法顯示</div>';return}const bin=atob(r.data.split(',')[1]),u=new Uint8Array(bin.length);for(let j=0;j<bin.length;j++)u[j]=bin.charCodeAt(j);
          const url=URL.createObjectURL(new Blob([u],{type:'application/pdf'}));body.innerHTML=`<div class="stack" style="align-items:center;padding:24px 0"><div>${esc(r.name)}</div><a class="btn primary" href="${esc(url)}" target="_blank" rel="noopener">打開 PDF</a></div>`}
        else if(safeImg(r.data))body.innerHTML=`<div class="receipt"><img src="${esc(safeImg(r.data))}" alt="收據"></div>`;
        else body.innerHTML='<div class="empty">這個附件的格式不對，沒辦法顯示</div>';
      }catch(e){body.innerHTML=`<div class="empty">讀取失敗：${esc(e.message)}</div>`}};
    const step=d=>{if(list.length<2)return;i=(i+d+list.length)%list.length;show()};
    const p=root.querySelector('#rcp'),n=root.querySelector('#rcn');if(p){p.onclick=()=>step(-1);n.onclick=()=>step(1)}
    let x0=null;body.addEventListener('touchstart',ev=>{x0=ev.touches[0].clientX},{passive:true});
    body.addEventListener('touchend',ev=>{if(x0==null)return;const dx=ev.changedTouches[0].clientX-x0;x0=null;if(Math.abs(dx)>50)step(dx<0?1:-1)});
    show();
  },null,'pick');
}
// how a bill's next amount is worked out, with the numbers used
function billForecastBlock(b,isNew){
  if(isNew)return '';
  const n=nextDue(b),f=forecastFor(b,n?.date||TODAY),h=billHist(b);
  return `<div class="card pad stack" style="gap:6px"><div class="row between"><b>下次預估</b><b class="num">${money(f.amount)}</b></div>
    <div class="small muted">${n?`下次到期 ${slash(n.date)}・`:''}${esc(fcShort(f))}</div>
    ${f.parts.length?`<details class="how"><summary>怎麼算的</summary><div class="small">${esc(f.label)}：${f.parts.map(esc).join(' × ')}</div>
    <div class="tiny faint">共有 ${h.length} 筆實際帳單${h.length?`，最近一筆 ${slash(h.at(-1).date)} ${money(h.at(-1).amount)}`:''}。會參考同月份往年的金額（季節）和逐年漲跌（趨勢），變化太大時會自動限制。</div></details>`:''}</div>`;
}
function billForm(b){
  const isNew=!b;b=b||{id:uid('b'),asset:S.assets.find(a=>!a.archived)?.id||'',sub:S.cats.find(c=>c.subs.length)?.subs[0]?.id||'',cycle:'monthly',mode:'pre',lead:5,on:true};
  openSheet(isNew?'新增固定帳單':'編輯固定帳單',`<div class="form"><div class="fgroup">
    <div class="f"><label for="bs">類別</label><select id="bs" data-layout="grid" data-title="選擇類別">${subOptions(b.sub)}</select></div>
    <div class="f"><label for="ba">資產</label><select id="ba" data-title="選擇資產">${assetOptions(b.asset)}</select></div>
    <div class="f"><label for="bc">週期</label><select id="bc">${Object.entries(CYC).filter(([k])=>k!=='once').map(([k,[l]])=>`<option value="${esc(k)}"${b.cycle===k?' selected':''}>${l}</option>`).join('')}</select></div>
    <div class="f"><label for="bm">付費方式</label><select id="bm"><option value="pre"${b.mode==='pre'?' selected':''}>預付（先付錢再使用）</option><option value="post"${b.mode==='post'?' selected':''}>後付（用完才收帳單）</option></select></div>
    <div class="f"><label for="bl">提前幾天提醒</label><input id="bl" type="number" inputmode="numeric" value="${esc(b.lead)}"></div></div>
    <div class="hint">下次繳費日會用這個資產、這個類別最近一次付款的日期加上週期來推算。</div>
    ${billForecastBlock(b,isNew)}
    <div class="fgroup">
      <div class="f"><label for="bman">預估金額</label><span class="inline" style="margin-left:auto">${cur()[1]}<input id="bman" type="number" inputmode="decimal" value="${esc(+b.manual||'')}" placeholder="自動" style="width:110px;text-align:right"></span></div>
      <div class="f"><label for="binit">初始預算</label><span class="inline" style="margin-left:auto">${cur()[1]}<input id="binit" type="number" inputmode="decimal" value="${esc(+b.init||'')}" placeholder="沒有資料時用" style="width:130px;text-align:right"></span></div>
      <div class="f"><label for="bfirst">第一次繳費日</label><input id="bfirst" type="date" value="${esc(b.first||'')}"></div>
      <div class="f"><label>列入預算</label><div class="seg" style="margin-left:auto"><button type="button" data-inb="1" aria-pressed="${esc(b.inBudget!==false)}">列入</button><button type="button" data-inb="0" aria-pressed="${esc(b.inBudget===false)}">不列入</button></div></div></div>
    <div class="hint">「預估金額」留空就自動計算；填了就一律用你填的。「初始預算」和「第一次繳費日」是給還沒有任何實際帳單的時候用。</div>
    ${isNew?'':'<div id="bdelwrap"><button class="btn danger" style="width:100%" id="bdel">刪除這個固定帳單</button></div>'}</div>`,root=>{
    const $=q=>root.querySelector(q);
    let inb=b.inBudget!==false;root.querySelectorAll('[data-inb]').forEach(x=>x.onclick=()=>{inb=x.dataset.inb==='1';root.querySelectorAll('[data-inb]').forEach(y=>y.setAttribute('aria-pressed',y===x))});
    $('#bsave').onclick=()=>{const v={asset:$('#ba').value,sub:$('#bs').value,cycle:$('#bc').value,mode:$('#bm').value,lead:+$('#bl').value||0,
      manual:+$('#bman').value>0?+$('#bman').value:'',init:+$('#binit').value>0?+$('#binit').value:'',first:$('#bfirst').value||'',inBudget:inb};
      if(S.bills.some(x=>x!==b&&x.asset===v.asset&&x.sub===v.sub)){toast('這個資產的這個類別已經有固定帳單了');return}
      Object.assign(b,v);if(isNew)S.bills.push(b);saveCfg();closeSheet();renderSetup();cfgSaved(isNew?'已新增':'已更新')};
    if($('#bdel'))$('#bdel').onclick=()=>confirmIn($('#bdelwrap'),()=>{closeSheet();withUndo(`已刪除「${withAsset(subName(b.sub),b.asset)}」的提醒`,()=>{S.bills=S.bills.filter(x=>x!==b)})});
  },{label:isNew?'新增':'儲存',id:'bsave'});
}
function assetForm(a,folderId){
  const isNew=!a;a=a?{...a}:{id:uid('a'),name:'',nick:'',folder:folderId||S.folders[0]?.id,kind:'house'};
  const orig=isNew?null:S.assets.find(x=>x.id===a.id);
  openSheet(isNew?'新增資產':'編輯資產',`<div class="form"><div class="fgroup">
    <div class="f"><label>圖示</label><button type="button" class="fsel" id="aicon" style="flex:1;justify-content:flex-end">${assetIcon(a.kind,true)}<span>換圖示</span>${CHEV}</button></div>
    <div class="f"><label for="aname">名稱</label><input id="aname" type="text" value="${esc(a.name)}" placeholder="例如：我的公寓、Mazda CX-8"></div>
    <div class="f"><label for="anick">暱稱</label><input id="anick" type="text" value="${esc(a.nick||'')}" placeholder="選填"></div>
    <div class="f"><label for="afold">分組</label><select id="afold" data-title="選擇分組">${S.folders.map(f=>`<option value="${esc(f.id)}"${f.id===a.folder?' selected':''}>${esc(f.name)}</option>`).join('')}</select></div>
    ${isNew?'':`<div class="f"><label>狀態</label><div class="seg" style="margin-left:auto"><button type="button" data-arch="0" aria-pressed="${esc(!a.archived)}">使用中</button><button type="button" data-arch="1" aria-pressed="${esc(!!a.archived)}">封存</button></div></div>`}</div>
    <div class="hint">房子、公寓、土地、店面、公司這類地點，列表裡會顯示暱稱，不會顯示完整地址。封存的資產記帳時不會出現，但舊紀錄會保留。</div>
    ${isNew?'':'<button class="btn danger" id="adelbtn">刪除這個資產</button>'}</div>`,root=>{
    const $=q=>root.querySelector(q);
    $('#aicon').onclick=()=>iconPicker(a.kind,k=>{if(!k)return;a.kind=k;$('#aicon').innerHTML=`${assetIcon(k,true)}<span>換圖示</span>${CHEV}`});
    root.querySelectorAll('[data-arch]').forEach(b=>b.onclick=()=>{a.archived=b.dataset.arch==='1';root.querySelectorAll('[data-arch]').forEach(x=>x.setAttribute('aria-pressed',x===b))});
    $('#asave').onclick=()=>{const name=$('#aname').value.trim();if(!name){toast('請輸入名稱');return}
      Object.assign(a,{name,nick:$('#anick').value.trim(),folder:$('#afold').value});
      if(orig)Object.assign(orig,a);else S.assets.push(a);saveCfg();closeSheet();renderSetup();cfgSaved(isNew?'已新增':'已更新')};
    if($('#adelbtn'))$('#adelbtn').onclick=()=>deleteAsset(orig);
  },{label:isNew?'新增':'儲存',id:'asave'});
}
function folderForm(f){
  const isNew=!f, as=isNew?[]:S.assets.filter(a=>a.folder===f.id);
  openSheet(isNew?'新增分組':'編輯分組',`<div class="form"><div class="fgroup">
    <div class="f"><label for="fname">名稱</label><input id="fname" type="text" value="${esc(f?.name||'')}" placeholder="例如：個人、公司、家人"></div></div>
    ${as.length>1?'<button class="btn ghost" id="fsort">調整這組資產的順序</button>':''}
    ${isNew?'':S.folders.length<2?'<div class="hint">至少要有一個分組，所以這個分組不能刪除。</div>':as.length?`<div class="hint">這個分組裡還有 ${as.length} 個資產，先把它們移到別的分組，才能刪除這個分組。</div>`:'<button class="btn danger" id="fdel">刪除這個分組</button>'}</div>`,root=>{
    const $=q=>root.querySelector(q);
    $('#fsave').onclick=()=>{const name=$('#fname').value.trim();if(!name){toast('請輸入名稱');return}
      if(isNew)S.folders.push({id:uid('f'),name});else f.name=name;saveCfg();closeSheet();renderSetup();cfgSaved(isNew?'已新增':'已更新')};
    if($('#fsort'))$('#fsort').onclick=()=>reorderSheet(`調整「${f.name}」的資產順序`,as.map(a=>({id:a.id,label:a.name,icon:assetIcon(a.kind,true)})),ids=>{S.assets=[...S.assets.filter(a=>a.folder!==f.id),...ids.map(i=>S.assets.find(a=>a.id===i))]});
    if($('#fdel'))$('#fdel').onclick=()=>{closeSheet();withUndo(`已刪除分組「${f.name}」`,()=>{S.folders=S.folders.filter(x=>x!==f)})};
  },{label:isNew?'新增':'儲存',id:'fsave'});
}
function catForm(c){
  const isNew=!c;let kind=c?.kind==='in'?'in':'out',icon=c?.icon||null,color=c?.color||null;
  const used=isNew?0:S.expenses.filter(e=>catOf(e.sub)?.id===c.id).length;
  const def=()=>(c&&CAT_DEF[c.id])||(kind==='in'?'income':'tag');
  const baseColor=()=>{if(!c)return kind==='in'?'income':'x';const k=KCOLOR[c.id]||c.id;return ['life','home','util','car','ins','fee','buy','misc','income'].includes(k)?k:'x'};
  const col=()=>color||baseColor();
  const face=()=>`${badge(icon||def(),col(),true)}<span>換圖示</span>${CHEV}`;
  const others=isNew?[]:S.cats.filter(x=>x!==c&&(x.kind==='in')===(c.kind==='in'));
  openSheet(isNew?'新增大類':'編輯大類',`<div class="form"><div class="fgroup">
    <div class="f"><label>圖示</label><button type="button" class="fsel" id="cicon">${face()}</button></div>
    <div class="f col"><label>顏色</label><div class="swatches" id="ccol">${COLORS.map(k=>`<button type="button" class="sw" data-col="${esc(k)}" style="--k:var(--k-${esc(k)})" aria-pressed="${esc(col()===k)}" aria-label="顏色 ${k}"></button>`).join('')}</div></div>
    <div class="f"><label for="cname">名稱</label><input id="cname" type="text" value="${esc(c?.name||'')}" placeholder="例如：寵物、旅行、兼職收入"></div>
    <div class="f"><label>類型</label><div class="seg" style="margin-left:auto">${[['out','支出'],['in','收入']].map(([k,l])=>`<button type="button" data-ck="${esc(k)}" aria-pressed="${esc(kind===k)}">${l}</button>`).join('')}</div></div></div>
    ${used?`<div class="hint">這個大類有 ${used} 筆紀錄。改成${kind==='in'?'支出':'收入'}的話，這些紀錄也會一起變成${kind==='in'?'支出':'收入'}。</div>`:''}
    ${c?.subs.length>1?'<button class="btn ghost" id="csort">調整小類順序</button>':''}
    ${others.length&&c.subs.length?`<div class="fgroup"><div class="f"><label for="cmto">合併到</label><select id="cmto" data-title="併進哪個大類">${others.map(x=>`<option value="${esc(x.id)}" data-cat="${esc(x.id)}">${esc(x.name)}</option>`).join('')}</select></div></div>
    <button class="btn ghost" id="cmerge">把 ${c.subs.length} 個小類併進去，並移除「${esc(c.name)}」</button>
    <div class="hint">紀錄和固定帳單都會保留，只是改成屬於另一個大類。按錯可以馬上復原。</div>`:''}
    ${isNew?'':c.subs.length?`<div class="hint">這個大類裡還有 ${c.subs.length} 個小類，先把小類刪除、搬到別的大類，或用上面的「合併」，才能刪除這個大類。</div>`:'<button class="btn danger" id="cdel">刪除這個大類</button>'}</div>`,root=>{
    const $=q=>root.querySelector(q);
    root.querySelectorAll('[data-ck]').forEach(b=>b.onclick=()=>{kind=b.dataset.ck;root.querySelectorAll('[data-ck]').forEach(x=>x.setAttribute('aria-pressed',x===b));paint()});
    const paint=()=>{$('#cicon').innerHTML=face();root.querySelectorAll('[data-col]').forEach(x=>x.setAttribute('aria-pressed',x.dataset.col===col()))};
    root.querySelectorAll('[data-col]').forEach(b=>b.onclick=()=>{color=b.dataset.col===baseColor()?null:b.dataset.col;paint()});
    $('#cicon').onclick=()=>iconPicker(icon,k=>{icon=k;paint()},{color:col(),def:def()});
    if($('#cmerge'))$('#cmerge').onclick=()=>{const to=S.cats.find(x=>x.id===$('#cmto').value);if(!to)return;closeSheet();
      withUndo(`已把「${c.name}」的 ${c.subs.length} 個小類併進「${to.name}」`,()=>{to.subs.push(...c.subs);S.cats=S.cats.filter(x=>x!==c)})};
    $('#csave').onclick=()=>{const name=$('#cname').value.trim();if(!name){toast('請輸入名稱');return}
      if(isNew)S.cats.push({id:uid('c'),name,subs:[],...(kind==='in'?{kind:'in'}:{}),...(icon?{icon}:{}),...(color?{color}:{})});else{c.name=name;if(kind==='in')c.kind='in';else delete c.kind;if(icon)c.icon=icon;else delete c.icon;if(color)c.color=color;else delete c.color}saveCfg();closeSheet();renderSetup();cfgSaved(isNew?'已新增':'已更新')};
    if($('#csort'))$('#csort').onclick=()=>reorderSheet(`調整「${c.name}」的小類順序`,c.subs.map(x=>({id:x.id,label:x.name,icon:catIcon(c.id,true,x.id)})),ids=>{c.subs=ids.map(i=>c.subs.find(x=>x.id===i))});
    if($('#cdel'))$('#cdel').onclick=()=>{closeSheet();withUndo(`已刪除大類「${c.name}」`,()=>{S.cats=S.cats.filter(x=>x!==c)})};
  },{label:isNew?'新增':'儲存',id:'csave'});
}
function subForm(subId,catId){
  const isNew=!subId, home=isNew?S.cats.find(c=>c.id===catId):catOf(subId), sub=isNew?{id:uid('s'),name:''}:home.subs.find(x=>x.id===subId);
  const used=isNew?0:S.expenses.filter(e=>e.sub===subId).length;let icon=sub.icon||null;
  const cid=()=>root0?.querySelector('#scat')?.value||home.id,def=()=>subDefault(cid(),sub.id);let root0=null;
  const face=()=>`${badge(icon||def(),catColor(cid()),true)}<span>換圖示</span>${CHEV}`;
  let per=typeof sub.period==='boolean'?sub.period:(!isNew&&S.bills.some(b=>b.sub===sub.id))||periodAuto(sub.id,home.id);
  openSheet(isNew?'新增小類':'編輯小類',`<div class="form"><div class="fgroup">
    <div class="f"><label>圖示</label><button type="button" class="fsel" id="sicon">${face()}</button></div>
    <div class="f"><label for="sname">名稱</label><input id="sname" type="text" value="${esc(sub.name)}" placeholder="例如：保母、健身房"></div>
    <div class="f"><label for="scat">大類</label><select id="scat" data-title="放在哪個大類">${S.cats.map(c=>`<option value="${esc(c.id)}" data-cat="${esc(c.id)}"${c.id===home.id?' selected':''}>${esc(c.name)}</option>`).join('')}</select></div>
    <div class="f"><label class="grow" style="width:auto">使用期間<span class="tiny muted" style="display:block;font-weight:400">記這類帳時可以填「用了哪段時間」，例如電費 3/1–3/31</span></label><div class="seg" id="sper"><button type="button" data-per="1" aria-pressed="${esc(per)}">要</button><button type="button" data-per="0" aria-pressed="${esc(!per)}">不要</button></div></div></div>
    <div class="hint">按月、按季付的帳單（水電、保險、房租、訂閱、保母、健身房…）建議選「要」，圖表就能把金額平均分到它涵蓋的月份。</div>
    ${isNew?'':used?`<div class="hint">有 ${used} 筆開銷用這個小類，所以不能刪除；可以改名或搬到別的大類。</div>`:'<button class="btn danger" id="sdel">刪除這個小類</button>'}</div>`,root=>{
    const $=q=>root.querySelector(q);
    root0=root;
    $('#sicon').onclick=()=>iconPicker(icon,k=>{icon=k;$('#sicon').innerHTML=face()},{color:catColor(cid()),def:def()});
    $('#scat').addEventListener('change',()=>{$('#sicon').innerHTML=face()});
    root.querySelectorAll('[data-per]').forEach(b=>b.onclick=()=>{per=b.dataset.per==='1';root.querySelectorAll('[data-per]').forEach(x=>x.setAttribute('aria-pressed',x===b))});
    $('#ssave').onclick=()=>{const name=$('#sname').value.trim();if(!name){toast('請輸入名稱');return}
      sub.name=name;sub.period=per;if(icon)sub.icon=icon;else delete sub.icon;const to=S.cats.find(c=>c.id===$('#scat').value);
      if(!isNew&&to!==home)home.subs=home.subs.filter(x=>x!==sub);if(isNew||to!==home)to.subs.push(sub);
      saveCfg();closeSheet();renderSetup();cfgSaved(isNew?'已新增':'已更新')};
    if($('#sdel'))$('#sdel').onclick=()=>{closeSheet();withUndo(`已刪除小類「${sub.name}」`,()=>{home.subs=home.subs.filter(x=>x!==sub)})};
  },{label:isNew?'新增':'儲存',id:'ssave'});
}
// payment methods and custom fields are plain lists of names
function itemForm(key,idx){
  const isNew=idx==null, old=isNew?'':S[key][idx], what=key==='methods'?'付款方式':'自訂欄位';
  openSheet((isNew?'新增':'編輯')+what,`<div class="form"><div class="fgroup">
    <div class="f"><label for="iname">名稱</label><input id="iname" type="text" value="${esc(old)}" placeholder="${esc(key==='methods'?'例如：信用卡 Credit Card':'例如：發票號碼')}"></div></div>
    ${isNew?'':'<button class="btn danger" id="idel">刪除</button>'}</div>`,root=>{
    const $=q=>root.querySelector(q);
    $('#isave').onclick=()=>{const v=$('#iname').value.trim();if(!v){toast('請輸入名稱');return}
      if(S[key].some((x,i)=>x===v&&i!==idx)){toast('已經有這個名稱了');return}
      if(isNew)S[key].push(v);else{S[key][idx]=v;
        S.expenses.forEach(e=>{let hit=false;
          if(key==='methods'&&e.method===old){e.method=v;hit=true}
          if(key==='fields'&&e.extra&&old in e.extra){e.extra[v]=e.extra[old];delete e.extra[old];hit=true}
          if(hit)B.putExpense(clean(e)).catch(fail)})}
      saveCfg();closeSheet();renderSetup();cfgSaved(isNew?'已新增':'已更新')};
    if($('#idel'))$('#idel').onclick=()=>{closeSheet();withUndo(`已刪除${what}「${old}」`,()=>{S[key]=S[key].filter((x,i)=>i!==idx)})};
  },{label:isNew?'新增':'儲存',id:'isave'});
}
// budget figures for the Excel 預算 sheet (plain values)
function budgetExport(){
  if(!S.bills.length)return null;
  const m=budgetModel(),sp=savingsPlan(m),B=S.budget||{};
  return {yearName:fyLabel(m.fy),range:`${slash(m.fs)} – ${slash(m.fe)}`,budget:r2x(m.budget),projected:r2x(m.projected),actual:r2x(m.actual),remaining:r2x(m.remaining),variance:r2x(m.variance),monthly:r2x(m.monthly),buffer:+(B.buffer??10),locked:m.locked,
    items:[...m.items.map(i=>({name:subName(i.b.sub),asset:i.b.asset?assetOf(i.b.asset).name:'',cycle:CYC[i.b.cycle][0],method:['avg','stat'].includes(i.f.method)?i.f.parts.join(' × '):i.f.label,actual:r2x(i.actual),n:i.occ.length,remaining:r2x(i.remaining)})),
      ...(m.other?[{name:'其他支出',asset:'',cycle:'每月',method:`手動設定每月 ${+B.extra}`,actual:r2x(m.other.actual),n:null,remaining:r2x(m.other.remaining)}]:[])],
    savings:{jar:sp.jid?jarOf(sp.jid).name:'',every:SAVE_EVERY[B.every||'month'][0].replace('自訂天數',`每 ${+B.days||30} 天`),per:sp.per,avg:r2x(sp.avg),need:r2x(sp.need),bal:r2x(sp.bal),toSave:r2x(sp.toSave),
      months:sp.months.map(x=>({m:x.m.replace('-','/'),out:r2x(x.out),inn:r2x(x.inn),bal:r2x(x.bal)}))}};
}
const r2x=n=>Math.round((+n||0)*100)/100;
const xctx=()=>({assetShort,moveLabel,fyStart:fyStart(),ledgerName:LEDGER?.name||'',currencyCode:S.currency,budget:budgetExport(),S,CYC,NONE,NONE_LABEL,assetOf,subName,catOf,jarOf,title,timing,defaultConfig,uid,isIn,sv,cur:cur(),buyName:buyName(),CFG_KEYS,receipts:B.allReceipts});
// opts: {color: category colour key, def: icon used when nothing is picked}
function iconPicker(current,onPick,opts={}){
  const btn=k=>`<button type="button" class="ib" data-icon="${esc(k)}" aria-selected="${esc(current===k)}" aria-label="${esc(k.startsWith('u:')?(allIcons().find(i=>'u:'+i.id===k)?.name||''):k)}">${iconHTML(k)}</button>`;
  const mine=allIcons();
  openSheet('選擇圖示',`<div class="ipk" style="${esc(opts.color?`--k:var(--k-${opts.color})`:'')}">
    ${opts.def?`<button type="button" class="btn ghost ipdef" data-icon="" aria-pressed="${esc(!current)}"><span class="ib s">${iconHTML(opts.def)}</span>使用預設圖示</button>`:''}
    ${opts.text?`<div class="ph">文字</div><div class="row" style="gap:8px"><span id="iptp"></span><input id="iptx" type="text" maxlength="4" placeholder="例如 CBA、國泰" value="${esc(current?.startsWith('t:')?current.slice(2):'')}" style="flex:1;min-width:0"><button type="button" class="btn sm primary" id="iptok">使用</button></div>`:''}
    <label class="btn ghost" style="margin-top:12px;width:100%"><input type="file" id="icup0" accept="image/*" hidden>＋ 從相簿上傳</label>
    ${mine.length?`<div class="ph">我的圖示</div><div class="igrid">${mine.map(ic=>btn('u:'+ic.id)).join('')}</div>`:''}
    ${GROUPS.map(([n,ks])=>`<div class="ph">${esc(n)}</div><div class="igrid">${ks.map(btn).join('')}</div>`).join('')}
    <label class="btn ghost" style="margin-top:16px;width:100%"><input type="file" id="icup" accept="image/svg+xml,image/png,image/jpeg,image/webp" multiple hidden>＋ 上傳自己的圖示</label>
    <div class="hint" style="margin-top:6px">可以選 SVG、PNG 或 JPG，一次選好幾個也可以。上傳一次，所有帳本和裝置都能用；在「設定 → 偏好」可以刪除。</div></div>`,root=>{
    root.querySelector('#icup').onchange=async ev=>{if(await uploadIcons(ev.target.files))iconPicker(current,onPick,opts)};
    // from the photo library: upload and pick it straight away
    root.querySelector('#icup0').onchange=async ev=>{const before=new Set((S.icons||[]).map(i=>i.id));if(await uploadIcons(ev.target.files)){const nw=(S.icons||[]).find(i=>!before.has(i.id));if(nw){onPick('u:'+nw.id);closePicker()}}};
    const tx=root.querySelector('#iptx');if(tx){const pv=()=>{root.querySelector('#iptp').innerHTML=tx.value.trim()?jarIcon({icon:'t:'+tx.value.trim(),color:opts.color}):''};pv();tx.oninput=pv;
      root.querySelector('#iptok').onclick=()=>{const v=tx.value.trim();if(!v){toast('請輸入文字');return}onPick('t:'+v);closePicker()}}
    root.querySelectorAll('[data-icon]').forEach(b=>b.onclick=()=>{useIcon(b.dataset.icon);onPick(b.dataset.icon||null);closePicker()});
    root.querySelector('[aria-selected="true"]')?.scrollIntoView({block:'center'});
  },null,'pick');
}
async function readIcon(f){
  const asData=blob=>new Promise((ok,no)=>{const r=new FileReader();r.onload=()=>ok(r.result);r.onerror=no;r.readAsDataURL(blob)});
  if(f.type==='image/svg+xml'){if(f.size>150000)throw new Error(`${f.name} 太大了（SVG 上限 150 KB）`);return asData(f)}
  const img=await createImageBitmap(f).catch(()=>{throw new Error(`讀不到 ${f.name}`)});
  const c=document.createElement('canvas');c.width=c.height=128;const k=Math.min(128/img.width,128/img.height);
  c.getContext('2d').drawImage(img,(128-img.width*k)/2,(128-img.height*k)/2,img.width*k,img.height*k);return c.toDataURL('image/png');
}
async function uploadIcons(files){
  let n=0;
  for(const f of files){try{const data=await readIcon(f);const id=uid('i');const ic={name:f.name.replace(/\.\w+$/,''),data};
    S.icons=[...(S.icons||[]),{id,...ic}];MYICONS.push({id,...ic});await B.putIcon(id,ic);B.putMyIcon(USER.uid,id,ic).catch(()=>{});n++}catch(e){toast(e.message)}}
  if(n)toast(`已加入 ${n} 個圖示`);return n;
}
function deleteAsset(a){
  const used=S.expenses.filter(e=>e.asset===a.id);
  openSheet('刪除資產',`<div class="form"><div class="card pad stack" style="gap:6px"><b>${esc(a.name)}</b>
    <div class="small muted">${used.length?`有 <b>${used.length}</b> 筆開銷屬於這個資產。刪除後，這些開銷會保留，但會變成「不指定資產」，這個資產的固定帳單提醒也會一起刪除。如果只是暫時不用，建議改用「封存」。`:'這個資產還沒有任何開銷，可以放心刪除。'}</div></div>
    <button class="btn danger" id="adel">刪除</button></div>`,root=>{
    root.querySelector('#adel').onclick=()=>{
      used.forEach(e=>{e.asset='';B.putExpense(clean(e)).catch(fail)});
      S.assets=S.assets.filter(x=>x!==a);S.bills=S.bills.filter(b=>b.asset!==a.id);
      saveCfg();closeSheet();renderSetup();cfgSaved('已刪除');
    };
  });
}
function clearAllForm(del){
  const WORD=del?'刪除':'清除';let keep=!del;
  const what=()=>keep?`・${S.expenses.length} 筆收支和它們的收據<br>・${S.moves.length} 筆存錢罐的存入／取出／互轉<br><span style="color:var(--accent)">保留：類別、資產、存錢罐、固定帳單、圖示和設定</span>`
    :`・${S.expenses.length} 筆收支和它們的收據<br>・${S.jars.length} 個存錢罐和 ${S.moves.length} 筆存入／取出<br>・${S.assets.length} 個資產、類別、固定帳單、自己的圖示和所有設定`;
  const what2=()=>`${what()}<br>・所有留言${trashItems().length?`和 ${trashItems().length} 筆「最近刪除」的紀錄`:''}`;
  openSheet(del?'刪除這本帳本':'清除這本帳本的資料',`<div class="form">
    ${!del&&(S.bankImports||[]).some(i=>!i.undone)?'<div class="proto" style="text-align:left">如果只是銀行明細匯入錯了，不用清除帳本：到「設定 → 帳號 → 匯入紀錄」把那次匯入整批移除，再重新匯入就好。<div style="margin-top:8px"><button class="btn sm" id="cimp">打開匯入紀錄</button></div></div>':''}
    ${del?'':`<div class="seg wrap" id="ckeep"><button type="button" data-v="1" aria-pressed="true">只清除紀錄</button><button type="button" data-v="0" aria-pressed="false">全部清除（連類別和設定）</button></div>`}
    <div class="card pad stack" style="gap:8px"><b>這會永久刪除：</b><div class="small muted" id="cwhat">${what2()}</div>
      <div class="small" style="color:var(--neg)">刪除後沒辦法復原。按下按鈕後會先<b>自動下載一份完整備份</b>，之後可以用「匯入」還原。</div>
      <div><button class="btn sm" id="cbak">先匯出 Excel 備份</button></div></div>
    <div class="fgroup"><div class="f"><label for="cword">確認</label><input id="cword" type="text" autocomplete="off" placeholder="請輸入「${WORD}」"></div></div>
    ${del&&Object.keys(LEDGER?.members||{}).length>1?'<div class="hint">分享給別人的也會一起消失，他們就看不到這本帳本了。</div>':''}
    <button class="btn danger" id="cgo" disabled>${del?'永久刪除這本帳本':'永久清除所有資料'}</button></div>`,root=>{
    const w=root.querySelector('#cword'),go=root.querySelector('#cgo');
    root.querySelector('#cbak').onclick=()=>doExport();
    const ci=root.querySelector('#cimp');if(ci)ci.onclick=()=>importsSheet();
    root.querySelectorAll('#ckeep [data-v]').forEach(b=>b.onclick=()=>{keep=b.dataset.v==='1';root.querySelectorAll('#ckeep [data-v]').forEach(x=>x.setAttribute('aria-pressed',x===b));root.querySelector('#cwhat').innerHTML=what2()});
    w.oninput=()=>{go.disabled=w.value.trim()!==WORD};
    go.onclick=async()=>{if(w.value.trim()!==WORD)return;go.disabled=true;go.textContent='正在下載備份…';
      if(!await safetyBackup(WORD)){go.disabled=false;go.textContent=del?'永久刪除這本帳本':'永久清除所有資料';
        go.insertAdjacentHTML('beforebegin','<div class="proto" style="text-align:left">自動備份沒有成功，所以沒有'+WORD+'，帳本沒有變動。請檢查網路後再試一次。</div>');return}
      go.textContent=WORD+'中…';
      try{if(del){const name=LEDGER?.name;await B.deleteLedger();closeSheet();toast(`已刪除「${name}」`)}else{await B.clearAll(keep);if(keep){S.bankImports=[];saveCfg()}closeSheet();toast(keep?'已清除所有紀錄，類別和設定都還在':'已清除所有資料')}}
      catch(e){go.disabled=false;go.textContent=del?'永久刪除這本帳本':'永久清除所有資料';toast('沒有成功：'+(e.code||e.message)+'。剛剛下載的備份可以用「匯入」還原')}};
  });
}
function passwordForm(){
  openSheet('設定密碼',`<div class="form"><div class="fgroup">
    <div class="f"><label for="pe">Email</label><input id="pe" type="email" autocomplete="email" value="${esc(USER?.email||'')}"></div>
    <div class="f"><label for="pp">密碼</label><input id="pp" type="password" autocomplete="new-password" placeholder="至少 6 個字"></div></div>
    <div class="hint">設定後，也可以用這個 Email 和密碼登入，看到的是同一份資料。</div>
    </div>`,root=>{
    root.querySelector('#psave').onclick=async ev=>{ev.target.disabled=true;
      try{await B.addPassword(root.querySelector('#pe').value,root.querySelector('#pp').value);closeSheet();toast('已設定密碼');renderSetup()}
      catch(e){ev.target.disabled=false;toast(e.message)}};
  },{label:'設定',id:'psave'});
}
// days since this ledger was last exported to Excel (the full workbook doubles as a backup); Infinity = never
const backupDays=()=>S.lastBackup?Math.floor((Date.now()-S.lastBackup)/864e5):Infinity;
const backupText=()=>S.lastBackup?`上次備份：${backupDays()===0?'今天':backupDays()+' 天前'}（${slash(iso(new Date(S.lastBackup)))}）`:'還沒有備份過';
// 備份到 iCloud: make the workbook, then hand it to the share sheet (iPhone: 儲存到檔案 → iCloud Drive).
// Sharing needs a fresh tap, so the file is made first and a second button shares it.
async function cloudBackup(){
  const name=`${LEDGER?.name||'Biledger'}_完整帳本_${TODAY}.xlsx`;
  openSheet('備份到 iCloud',`<div class="stack" style="align-items:center;text-align:center;gap:12px" id="cbw"><div class="spin"></div><div class="small muted">正在產生備份…</div></div>`);
  let file,X=xctx();try{const blob=await exportWorkbook(X);file=new File([blob],name,{type:blob.type||'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
  catch(e){console.error(e);closeSheet();toast('備份失敗：'+e.message);return}
  const w=document.getElementById('cbw');if(!w)return;
  const canShare=!!navigator.canShare?.({files:[file]});
  const done=()=>{if(canEdit()){S.lastBackup=Date.now();saveCfg()}rerender()};
  w.innerHTML=`<span class="dot big">${ICON.in}</span><div class="small"><b>${esc(name)}</b></div>
    <div class="small muted">${canShare?'按下面的按鈕，選「<b>儲存到檔案</b>」→「<b>iCloud 雲碟</b>」→ 儲存。':'這台裝置不能直接存到 iCloud，會下載到「下載項目」。Mac 可以把它拖到 iCloud 雲碟。'}</div>
    <button class="btn primary" id="cbgo" style="width:100%">${canShare?'存到 iCloud':'下載'}</button>
    ${X.backupInfo?.omitted?`<div class="proto" style="text-align:left">${rcOmitText(X.backupInfo)}</div>`:''}
    <div class="tiny muted">還原：設定 → 帳號 → 匯入 Excel，從「檔案」選這個備份。</div>`;
  w.querySelector('#cbgo').onclick=async()=>{
    if(canShare){try{await navigator.share({files:[file],title:name});done();closeSheet();toast('已備份')}catch(e){if(e.name!=='AbortError')toast('沒有成功：'+e.message)}}
    else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([file],{type:file.type}));a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},4000);done();closeSheet()}};
}
const saveBlob=(blob,name)=>{const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},4000)};
const rcOmitText=i=>`<b>這份備份不含收據</b>（${esc(i.why)}）。其他資料（紀錄、設定、留言、圖示、最近刪除）都在裡面。收據還在雲端，匯入這份備份不會刪掉它們。`;
async function doExport(){
  toast('正在產生 Excel…');
  try{const X=xctx(),blob=await exportWorkbook(X);if(canEdit()){S.lastBackup=Date.now();saveCfg();if(tab==='setup')renderSetup()}
    saveBlob(blob,`${LEDGER?.name||'Biledger'}_完整帳本_${TODAY}.xlsx`);
    if(X.backupInfo?.omitted)openSheet('備份不含收據',`<div class="stack"><div class="small">${rcOmitText(X.backupInfo)}</div></div>`)}
  catch(e){console.error(e);toast('匯出失敗：'+e.message)}
}
// before an import or a clear replaces this ledger, a backup of what is there now is downloaded first,
// so it can be put back with 匯入 if something goes wrong halfway (these steps are not all-or-nothing)
async function safetyBackup(what){
  try{const blob=await exportWorkbook(xctx());const t=new Date();
    saveBlob(blob,`${LEDGER?.name||'Biledger'}_${what}前備份_${TODAY}_${String(t.getHours()).padStart(2,'0')}${String(t.getMinutes()).padStart(2,'0')}.xlsx`);return true}
  catch(e){console.error(e);toast(`自動備份失敗，所以沒有${what}：`+e.message);return false}
}
async function importFlow(file,wrap,createName){
  wrap.innerHTML='<div class="spin"></div>';
  let d;try{d=await parseWorkbook(file,xctx())}catch(e){console.error(e);wrap.innerHTML=`<div class="proto">讀不懂這個檔案：${esc(e.message)}</div>`;return}
  const hasData=!createName&&(S.expenses.length||S.moves.length);
  const full=d.backup&&d.full;
  wrap.innerHTML=`<div class="stack" style="gap:8px"><div class="small">找到 <b>${d.expenses.length}</b> 筆收支、<b>${d.moves.length}</b> 筆存錢罐存入／取出、<b>${d.cfg.assets.length}</b> 個資產${full?`、${d.comments.length} 則留言、${d.trash.length+d.movesTrash.length} 筆最近刪除、${d.receipts.length} 個收據`:''}${d.backup?(d.receiptsOmitted?'（備份，不含收據）':'（完整備份）'):''}。</div>
    ${d.skipped||d.skippedOther?`<div class="proto" style="text-align:left">有 ${d.skipped?`<b>${d.skipped}</b> 筆紀錄`:''}${d.skipped&&d.skippedOther?'、':''}${d.skippedOther?`<b>${d.skippedOther}</b> 個留言／圖示／收據`:''}格式不對（金額、日期或編號有問題），會略過不匯入。</div>`:''}
    ${hasData?`<div class="proto" style="text-align:left">匯入會<b>取代</b>目前雲端上的收支、存錢罐紀錄和設定。<br>${full?'留言和「最近刪除」會換成備份檔裡的，目前有、備份裡沒有的會<b>被刪除</b>。':'<b>所有留言和「最近刪除」的紀錄都會被刪除</b>（這個檔案裡沒有它們）。'}<br>收據和自訂圖示會保留。開始前會<b>自動下載一份目前帳本的備份</b>，萬一出錯可以用它還原。</div>`:''}
    <div class="inline"><button class="btn sm" id="imno">取消</button><button class="btn sm ${hasData?'danger':'primary'}" id="imyes">${hasData?'取代並匯入':'匯入'}</button></div></div>`;
  wrap.querySelector('#imno').onclick=()=>{wrap.innerHTML=''};
  wrap.querySelector('#imyes').onclick=async()=>{wrap.innerHTML='<div class="spin"></div><div class="tiny muted" style="text-align:center">匯入中…</div>';
    if(hasData&&!await safetyBackup('匯入')){wrap.innerHTML='';openSheet('沒有匯入','<div class="stack"><div class="proto" style="text-align:left">自動備份沒有成功，所以沒有匯入，帳本沒有變動。</div></div>');return}
    let started=false;
    try{if(createName){const id=await B.createLedger(createName,clean(d.cfg));openLedger(id,'owner')}
      started=true;
      const extra=d.backup?{trash:clean(d.trash||[]),movesTrash:clean(d.movesTrash||[]),icons:clean(d.icons||[]),receipts:d.receipts||[],...(d.full?{comments:clean(d.comments)}:{})}:{};
      const r=await B.replaceAll(clean(d.cfg),clean(d.expenses),clean(d.moves),extra);
      toast(r?.commentsFailed?`匯入完成，有 ${r.commentsFailed} 則別人的留言沒辦法還原`:'匯入完成');go('home')}
    catch(e){console.error(e);wrap.innerHTML='';
      // shown in its own sheet: the page under it redraws as the cloud updates, which would wipe a message left in wrap
      openSheet('匯入沒有完成',`<div class="stack"><div class="proto" style="text-align:left">匯入沒有完成：${esc(e.code||e.message)}${started&&hasData?'<br><br>帳本可能只更新了一部分（舊的紀錄都還在，可能多了一些新的）。剛剛自動下載的「匯入前備份」可以用「匯入」還原成匯入前的樣子。':''}</div></div>`)}};
}

/* ---------- selector buttons + picker sheet (replace the browser's dropdowns) ---------- */
const CHEV='<svg class="chev" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg>';
const OKMARK='<svg class="ok" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><path d="m5 12 5 5 9-10"/></svg>';
const optText=o=>o.textContent.replace(/^　└ /,'');
const optVisual=(o,small)=>o.dataset.cat?catIcon(o.dataset.cat,small,o.dataset.sub):o.dataset.kind?assetIcon(o.dataset.kind,small):'';
function paintSel(sel){const b=sel._fx;if(!b)return;const o=sel.options[sel.selectedIndex];
  b.className='fsel '+sel.className;b.innerHTML=(o?optVisual(o,true):'')+`<span class="ell">${esc(o?optText(o):'')}</span>${CHEV}`}
function enhance(root=document){root.querySelectorAll('select:not([data-fx])').forEach(sel=>{
  sel.dataset.fx='1';const b=document.createElement('button');b.type='button';b.setAttribute('aria-haspopup','listbox');
  sel._fx=b;sel.hidden=true;sel.after(b);b.onclick=()=>openPicker(sel);paintSel(sel)})}
const syncSelects=root=>root.querySelectorAll('select[data-fx]').forEach(paintSel);
new MutationObserver(()=>enhance()).observe(document.body,{childList:true,subtree:true});
function openPicker(sel){
  const title=sel.dataset.title||document.querySelector(`label[for="${sel.id}"]`)?.textContent||sel.getAttribute('aria-label')||'選擇';
  const grid=sel.dataset.layout==='grid', parts=[];
  [...sel.children].forEach(n=>{if(n.tagName==='OPTGROUP')parts.push({head:n.label,opts:[...n.children]});else{const last=parts.at(-1);if(last&&!last.head)last.opts.push(n);else parts.push({opts:[n]})}});
  const row=o=>{const kid=o.textContent.startsWith('　└ '),grp=/^[cf]:/.test(o.value);
    return `<button class="po${kid?' kid':''}${grp?' grp':''}" data-i="${esc(o.index)}" role="option" aria-selected="${esc(o.selected)}">${kid?'':optVisual(o)}<span class="lbl">${esc(optText(o))}</span>${o.selected?OKMARK:''}</button>`};
  const tile=o=>`<button class="pt" data-i="${esc(o.index)}" role="option" aria-selected="${esc(o.selected)}" style="${esc(o.dataset.cat?`--k:var(--k-${catColor(o.dataset.cat)})`:'')}">${optVisual(o)}<span>${esc(optText(o))}</span></button>`;
  const body=parts.map(p=>(p.head?`<div class="ph">${esc(p.head)}</div>`:'')+(grid?`<div class="pgrid">${p.opts.map(tile).join('')}</div>`:`<div class="plist">${p.opts.map(row).join('')}</div>`)).join('');
  const search=!grid&&sel.options.length>12?'<input class="search psearch" type="search" placeholder="搜尋…" aria-label="搜尋選項">':'';
  const root=document.getElementById('pickroot');
  root.innerHTML=`<div class="scrim" id="pscrim"><div class="sheet" role="dialog" aria-modal="true" aria-label="${esc(title)}"><div class="grab"></div><div class="sh"><button class="btn sm ghost" id="pkx">取消</button><h3>${esc(title)}</h3><span style="width:58px"></span></div>${search}<div class="pk" role="listbox">${body}</div></div></div>`;
  root.querySelector('#pscrim').addEventListener('click',ev=>{if(ev.target.id==='pscrim')closePicker()});
  root.querySelector('#pkx').onclick=closePicker;
  root.querySelectorAll('[data-i]').forEach(b=>b.onclick=()=>{sel.selectedIndex=+b.dataset.i;paintSel(sel);closePicker();sel.dispatchEvent(new Event('change',{bubbles:true}))});
  const q=root.querySelector('.psearch');if(q)q.oninput=()=>{const t=q.value.trim().toLowerCase();root.querySelectorAll('.po').forEach(b=>b.hidden=!!t&&!b.textContent.toLowerCase().includes(t))};
  root.querySelector('[aria-selected="true"]')?.scrollIntoView({block:'center'});
}
function closePicker(){document.getElementById('pickroot').innerHTML=''}

/* ---------- ledgers: which one is open and what this person may do in it ---------- */
let LID=null, LEDGER=null, ROLE='owner', LEDGERS=[], INVITES=[], PREFS={};
const canEdit=()=>ROLE==='owner'||ROLE==='editor';
const canComment=()=>canEdit()||ROLE==='commenter';
const isOwner=()=>ROLE==='owner';
const ROLE_LABEL={owner:'擁有者',editor:'可以記帳',commenter:'可以留言',viewer:'只能看'};
const ROLE_HINT={viewer:'看得到所有紀錄、圖表和收據，也可以匯出 Excel',commenter:'可以看，也可以在每一筆紀錄下面留言',editor:'可以記帳、修改資料和設定，但不能管理成員'};
function applyRole(){document.body.classList.toggle('readonly',!canEdit())}
const memberName=uid=>{const n=LEDGER?.names?.[uid];return n?.name||n?.email||'成員'};
function ledgerSheet(){
  const unverified=USER?.email&&!USER.emailVerified;
  openSheet('帳本',`<div class="stack">
    <div class="card list">${LEDGERS.map(l=>{const r=l.members?.[USER.uid];return `<button class="item" data-lid="${esc(l.id)}"><span class="cic" style="--k:var(--accent)">${ICON.jar}</span>
      <span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(l.name)}</span><span class="tiny muted">${ROLE_LABEL[r]||''}${r==='owner'&&Object.keys(l.members||{}).length>1?'・已分享':''}</span></span>${l.id===LID?OKMARK:''}</button>`}).join('')}</div>
    ${INVITES.length?`<div class="gh">別人分享給你的</div><div class="card list">${INVITES.map(l=>{const r=l.invites?.[B.emailKey(USER.email)];return `<div class="srow"><span class="grow"><b>${esc(l.name)}</b><span class="tiny muted" style="display:block">${esc(l.names?.[l.owner]?.name||'')} 邀請你・${ROLE_LABEL[r]||''}</span></span><button class="btn sm primary" data-accept="${esc(l.id)}" data-role="${esc(r)}">加入</button></div>`}).join('')}</div>`:''}
    ${unverified?`<div class="proto">你的 Email 還沒驗證。別人用 Email 分享帳本給你時，要先驗證才看得到。<div class="inline" style="margin-top:8px"><button class="btn sm" id="vsend">寄驗證信</button><button class="btn sm ghost" id="vdone">我已經驗證了</button></div></div>`:''}
    ${LEDGERS.length>1?'<button class="btn" id="lall">全部帳本總覽</button>':''}
    <button class="btn ghost" data-act="newledger">＋ 新增帳本</button></div>`,root=>{
    const la=root.querySelector('#lall');if(la)la.onclick=()=>allLedgersSheet();
    root.querySelectorAll('[data-lid]').forEach(b=>b.onclick=()=>{closeSheet();if(b.dataset.lid!==LID){openLedger(b.dataset.lid);go('home')}});
    root.querySelectorAll('[data-accept]').forEach(b=>b.onclick=async()=>{b.disabled=true;try{await B.acceptInvite(b.dataset.accept,b.dataset.role);closeSheet();openLedger(b.dataset.accept,b.dataset.role);go('home');toast('已加入')}catch(e){b.disabled=false;toast('沒有成功：'+(e.code||e.message))}});
    root.querySelector('[data-act=newledger]').onclick=()=>newLedgerForm();
    const vs=root.querySelector('#vsend');if(vs)vs.onclick=async()=>{try{await B.sendVerify();toast(`已寄驗證信到 ${USER.email}`)}catch(e){toast(e.message)}};
    const vd=root.querySelector('#vdone');if(vd)vd.onclick=async()=>{const u=await B.refreshUser();if(u.emailVerified){toast('Email 已驗證');location.reload()}else toast('還沒有驗證，請點信裡的連結')};
  });
}
function newLedgerForm(first){
  const st={kind:'personal',region:ledgerRegion()};
  openSheet('新增帳本',`<div class="form"><div class="fgroup">
    <div class="f"><label for="lname">名稱</label><input id="lname" type="text" placeholder="例如：公司帳本、我的帳本"></div></div>
    ${tplPickerHTML(st,!!LID)}</div>`,root=>{
    bindTplPicker(root,st);
    root.querySelector('#lnew').onclick=async ev=>{const name=root.querySelector('#lname').value.trim();if(!name){toast('請輸入名稱');return}
      const cfg=tplConfigFor(st);
      ev.target.disabled=true;try{const id=await B.createLedger(name,clean(cfg));closeSheet();openLedger(id,'owner');go('home');toast(`已建立「${name}」`)}catch(e){ev.target.disabled=false;toast('沒有成功：'+(e.code||e.message))}};
  },{label:'建立',id:'lnew'});
}
function ledgerSettings(){
  const all=`<div class="card"><div class="srow"><b class="grow">所有帳本</b><button class="btn sm ghost" data-act="newledger2">＋ 新增帳本</button></div>
    ${LEDGERS.map(l=>{const r=l.members?.[USER.uid],n=Object.keys(l.members||{}).length,inv=Object.keys(l.invites||{}).length;return `<button class="item" data-lid2="${esc(l.id)}"><span class="cic" style="--k:var(--accent)">${ICON.jar}</span>
      <span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(l.name)}${l.id===LID?' <span class="pill acc">目前</span>':''}</span><span class="tiny muted">${ROLE_LABEL[r]||''}・${n} 位成員${inv?`・${inv} 個邀請待接受`:''}</span></span>${l.id===LID?OKMARK:'<span class="faint">›</span>'}</button>`}).join('')}
    ${INVITES.map(l=>{const r=l.invites?.[B.emailKey(USER.email)];return `<div class="srow"><span class="grow"><b>${esc(l.name)}</b><span class="tiny muted" style="display:block">${esc(l.names?.[l.owner]?.name||'')} 邀請你・${ROLE_LABEL[r]||''}</span></span><button class="btn sm primary" data-accept2="${esc(l.id)}" data-role="${esc(r)}">加入</button></div>`}).join('')}</div>
    <div class="gh" style="padding-top:6px">目前的帳本</div>`;
  return all+ledgerSettingsCurrent();
}
function ledgerSettingsCurrent(){
  const L=LEDGER||{},members=Object.entries(L.members||{}).sort((a,b)=>(a[1]==='owner'?-1:0)-(b[1]==='owner'?-1:0)),invites=Object.entries(L.invites||{});
  return `<div class="card"><div class="srow"><span class="grow"><b>${esc(L.name||'')}</b><span class="tiny muted" style="display:block">你的權限：${ROLE_LABEL[ROLE]}</span></span>${isOwner()?'<button class="btn sm ghost" id="lrename">改名</button>':''}</div>
      ${canEdit()?`<div class="srow"><span class="grow">貨幣</span><select class="sel" data-edit="currency" data-title="貨幣">${Object.entries(CUR).map(([k,[n,sym]])=>`<option value="${esc(k)}"${S.currency===k?' selected':''}>${n} ${k}（${sym}）</option>`).join('')}</select></div>
      <div class="srow"><span class="grow">財年從幾月開始</span><select class="sel" data-edit="fy" data-title="財年從幾月開始">${[...Array(12)].map((_,i)=>`<option value="${esc(i+1)}"${fyStart()===i+1?' selected':''}>${i+1} 月${i===0?'（一般年度）':i===6?'（澳洲）':''}</option>`).join('')}</select></div>`:''}</div>
    ${canEdit()?'<div class="hint">貨幣只改金額前面的符號，不會換算匯率。財年會影響「本財年」篩選、首頁的年度金額和 Excel 的年度統計。</div>':''}
    <div class="card"><div class="srow"><b class="grow">誰看得到這本帳本</b>${isOwner()?'<button class="btn sm primary" id="linvite">＋ 邀請</button>':''}</div>
      ${members.map(([uid,r])=>`<${isOwner()&&r!=='owner'?`button class="item" data-member="${esc(uid)}"`:'div class="srow"'}><span class="grow"><span style="display:block;font-weight:600">${esc(memberName(uid))}${uid===USER?.uid?'（你）':''}</span><span class="tiny muted">${esc(L.names?.[uid]?.email||'')}</span></span><span class="pill${r==='owner'?' acc':''}">${ROLE_LABEL[r]}</span>${isOwner()&&r!=='owner'?'<span class="faint">›</span></button>':'</div>'}`).join('')}
      ${invites.map(([k,r])=>`<div class="srow"><span class="grow"><span style="display:block">${esc(B.keyEmail(k))}</span><span class="tiny muted">已邀請，等對方登入・${ROLE_LABEL[r]}</span></span>${isOwner()?`<button class="btn sm ghost" data-uninvite="${esc(k)}">取消</button>`:''}</div>`).join('')}</div>
    ${isOwner()?'<div class="hint">被邀請的人用那個 Email 登入 Biledger（Google 或 Email 加密碼都可以；用 Email 加密碼的話要先驗證 Email），按右上角的帳本名稱，就會看到邀請。</div>':''}
    ${isOwner()?`<div class="card pad stack" style="gap:8px;border-color:color-mix(in srgb,var(--neg) 35%,var(--line))"><b style="color:var(--neg)">危險區域</b>
      <div class="small muted">清除資料可以只刪紀錄（保留類別和設定），或全部清除；帳本和成員都還在。刪除帳本會連帳本本身一起刪掉。都沒辦法復原。匯入銀行明細錯了，用「帳號 → 匯入紀錄」整批移除就好。</div>
      <div class="inline"><button class="btn danger sm" id="lclear">清除這本帳本的資料…</button><button class="btn danger sm" id="ldel">刪除這本帳本…</button></div></div>`
      :`<div class="card pad stack" style="gap:8px"><b>離開這本帳本</b><div class="small muted">離開後就看不到這本帳本了，要對方再邀請一次才能回來。</div><div id="lleavewrap"><button class="btn danger sm" id="lleave">離開</button></div></div>`}`;
}
function bindLedgerSettings(){
  const $=q=>document.getElementById(q);
  document.querySelectorAll('[data-lid2]').forEach(b=>b.onclick=()=>{if(b.dataset.lid2!==LID){openLedger(b.dataset.lid2);toast('已切換帳本')}});
  document.querySelectorAll('[data-accept2]').forEach(b=>b.onclick=async()=>{b.disabled=true;try{await B.acceptInvite(b.dataset.accept2,b.dataset.role);openLedger(b.dataset.accept2,b.dataset.role);toast('已加入')}catch(e){b.disabled=false;toast('沒有成功：'+(e.code||e.message))}});
  if(document.querySelector('[data-act=newledger2]'))document.querySelector('[data-act=newledger2]').onclick=()=>newLedgerForm();
  if($('lrename'))$('lrename').onclick=()=>openSheet('帳本名稱',`<div class="form"><div class="fgroup"><div class="f"><label for="lrn">名稱</label><input id="lrn" type="text" value="${esc(LEDGER?.name||'')}"></div></div></div>`,root=>{
    root.querySelector('#lrsave').onclick=()=>{const v=root.querySelector('#lrn').value.trim();if(!v){toast('請輸入名稱');return}B.renameLedger(v).catch(fail);closeSheet();toast('已更新')}},{label:'儲存',id:'lrsave'});
  if($('linvite'))$('linvite').onclick=()=>inviteForm();
  document.querySelectorAll('[data-member]').forEach(b=>b.onclick=()=>memberForm(b.dataset.member));
  document.querySelectorAll('[data-uninvite]').forEach(b=>b.onclick=()=>{B.cancelInvite(b.dataset.uninvite).catch(fail);toast('已取消邀請')});
  if($('lclear'))$('lclear').onclick=()=>clearAllForm(false);
  if($('ldel'))$('ldel').onclick=()=>clearAllForm(true);
  if($('lleave'))$('lleave').onclick=()=>confirmIn($('lleavewrap'),async()=>{try{await B.leaveLedger(LID);toast('已離開')}catch(e){toast('沒有成功：'+(e.code||e.message))}});
}
const roleSeg=(sel,id)=>`<div class="stack" style="gap:6px" id="${esc(id)}">${['viewer','commenter','editor'].map(r=>`<button type="button" class="item" data-r="${esc(r)}" style="border:1px solid ${sel===r?'var(--accent)':'var(--line)'};border-radius:12px"><span class="chk${sel===r?' on':''}" style="border-radius:50%">${sel===r?ICON.check:''}</span><span class="grow"><b>${ROLE_LABEL[r]}</b><span class="tiny muted" style="display:block">${ROLE_HINT[r]}</span></span></button>`).join('')}</div>`;
function bindRoleSeg(root,id,cb){root.querySelectorAll(`#${id} [data-r]`).forEach(b=>b.onclick=()=>{cb(b.dataset.r);const w=root.querySelector('#'+id);w.outerHTML=roleSeg(b.dataset.r,id);bindRoleSeg(root,id,cb)})}
function inviteForm(){
  let role='viewer';
  openSheet('邀請別人看這本帳本',`<div class="form"><div class="fgroup"><div class="f"><label for="iemail">Email</label><input id="iemail" type="email" autocomplete="off" placeholder="對方登入用的 Email"></div></div>
    <div class="gh" style="padding-top:4px">權限</div>${roleSeg(role,'irole')}<div class="hint">之後隨時可以改權限或移除。</div></div>`,root=>{
    bindRoleSeg(root,'irole',r=>{role=r});
    root.querySelector('#isend').onclick=async()=>{const em=root.querySelector('#iemail').value.trim();if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)){toast('Email 格式不對');return}
      if(Object.values(LEDGER?.names||{}).some(n=>(n.email||'').toLowerCase()===em.toLowerCase())){toast('這個人已經在帳本裡了');return}
      try{await B.invite(em,role);closeSheet();toast(`已邀請 ${em}`)}catch(e){toast('沒有成功：'+(e.code||e.message))}};
  },{label:'邀請',id:'isend'});
}
function memberForm(uid){
  let role=LEDGER?.members?.[uid]||'viewer';
  openSheet(memberName(uid),`<div class="form"><div class="small muted" style="padding:0 4px">${esc(LEDGER?.names?.[uid]?.email||'')}</div>${roleSeg(role,'mrole')}
    <div id="mdelwrap"><button class="btn danger" style="width:100%" id="mdel">從這本帳本移除</button></div></div>`,root=>{
    bindRoleSeg(root,'mrole',r=>{role=r});
    root.querySelector('#msave').onclick=()=>{B.setRole(uid,role).catch(fail);closeSheet();toast('已更新權限')};
    root.querySelector('#mdel').onclick=()=>confirmIn(root.querySelector('#mdelwrap'),()=>{B.removeMember(uid).catch(fail);closeSheet();toast('已移除')});
  },{label:'儲存',id:'msave'});
}

/* ---------- comments under a record ---------- */
const fmtTime=t=>{const d=new Date(t);return `${d.getMonth()+1}/${d.getDate()} ${pad(d.getHours())}:${pad(d.getMinutes())}`};
function threadHTML(expId){
  const list=(S.comments||[]).filter(c=>c.exp===expId).sort((a,b)=>a.at-b.at);
  return list.map(c=>`<div class="cmt"><div class="row between"><b class="small">${esc(c.name||c.email||'')}</b><span class="tiny faint">${fmtTime(c.at)}${c.uid===USER?.uid||canEdit()?` <button class="xbtn" data-cdel="${esc(c.id)}" aria-label="刪除留言" style="display:inline-grid;width:24px;height:24px;vertical-align:middle">${ICON.trash}</button>`:''}</span></div><div class="selectable" style="white-space:pre-wrap">${esc(c.text)}</div></div>`).join('')||'<div class="tiny faint" style="padding:6px 2px">還沒有留言</div>';
}
function commentsBlock(expId){
  return `<div class="fgroup pad stack" style="gap:8px"><b class="small">留言</b><div id="cthread" data-exp="${esc(expId)}" class="stack" style="gap:8px">${threadHTML(expId)}</div>
    ${canComment()?`<div class="row" style="align-items:flex-end"><textarea id="ctext" class="search" rows="1" placeholder="寫一則留言…" style="resize:vertical"></textarea><button type="button" class="btn sm primary" id="csend">送出</button></div>`:''}</div>`;
}
function bindComments(root,expId){
  const send=root.querySelector('#csend');
  if(send)send.onclick=async()=>{const t=root.querySelector('#ctext'),v=t.value.trim();if(!v)return;send.disabled=true;try{await B.addComment(expId,v);t.value=''}catch(e){toast('沒有成功：'+(e.code||e.message))}send.disabled=false};
  root.addEventListener('click',ev=>{const d=ev.target.closest('[data-cdel]');if(d){B.delComment(d.dataset.cdel).catch(fail)}});
}
function refreshThreads(){document.querySelectorAll('#cthread').forEach(el=>{el.innerHTML=threadHTML(el.dataset.exp)})}
// what people who can't edit see when they open a record
function viewExpense(e){
  const row=(k,v)=>v?`<div class="f"><label>${k}</label><span style="margin-left:auto;text-align:right" class="selectable">${v}</span></div>`:'';
  const c=catOf(e.sub);
  openSheet(isIn(e)?'收入紀錄':'支出紀錄',`<div class="form">
    <div class="fgroup"><div class="amountin"><span class="num${isIn(e)?' pos':''}" style="font-size:36px;font-weight:700;color:${isIn(e)?'var(--pos)':'var(--ink)'}">${money(sv(e),true)}</span></div></div>
    <div class="fgroup">${row('類別',`${catIcon(c?.id,true,e.sub)} ${esc(c?.name||'')}・${esc(subName(e.sub))}`)}${row('名稱',esc(e.name))}${row('資產',e.asset?esc(assetOf(e.asset).name):'')}
      ${row(e.status==='due'?'截止日':'日期',slash(e.status==='due'?(e.due||e.date):e.date))}${row('使用期間',e.ps&&e.pe?`${slash(e.ps)} – ${slash(e.pe)}`:'')}
      ${row(isIn(e)?'存到':'從哪裡扣',e.src===NONE?(isIn(e)?'':NONE_LABEL):esc(srcLabel(e.src)))}${row('狀態',e.status==='due'?'待繳':'')}${e.nc?row('記入收支','不記入'):''}${e.rb?row('報銷',`${e.rb.done?`已收回 ${money(rbGot(e))}${rbLeft(e)?`（不收的 ${money(rbLeft(e))}）`:''}`:rbGot(e)?`已收 ${money(rbGot(e))}，還差 ${money(rbLeft(e))}`:'待收回'}${e.rb.who?'・'+esc(e.rb.who):''}`):''}
      ${row('備註',esc(e.note))}${S.fields.map(f=>row(esc(f),esc(e.extra?.[f]||''))).join('')}
      ${rcList(e).length?`<div class="f col"><label>收據・附件</label><div class="rclist">${rcList(e).map((r,i)=>rcChip(r,i)).join('')}</div></div>`:''}</div>
    ${commentsBlock(e.id)}</div>`,root=>{
    root.querySelectorAll('[data-rv]').forEach(b=>b.onclick=()=>showReceipt(rcList(e),+b.dataset.rv));
    bindComments(root,e.id);
  });
}

/* ---------- 匯入銀行明細: CSV, OFX/QFX or QIF from any bank or card ----------
   Read on this device only. Columns are found by their names (English, 中文, 日本語 …) or by their contents;
   when that guess is wrong the person can point at the right columns, date order and text encoding.
   Each imported row keeps the bank's description (orig), a reference (bankRef) so the same row is never imported twice,
   and the import it came from (imp) so a whole import can be taken back. The category picked for a merchant is
   remembered (cfg.bankRules); each import is logged (cfg.bankImports) so the app knows the last day already imported. */
function parseCSV(t,d=','){
  t=t.replace(/^﻿/,'');const rows=[];let row=[],f='',q=false;
  const end=()=>{row.push(f);f='';if(row.some(x=>x.trim()))rows.push(row.map(x=>x.trim()));row=[]};
  for(let i=0;i<t.length;i++){const c=t[i];
    if(q){if(c==='"'){if(t[i+1]==='"'){f+='"';i++}else q=false}else f+=c}
    else if(c==='"')q=true;else if(c===d){row.push(f);f=''}
    else if(c==='\n'||c==='\r'){if(c==='\r'&&t[i+1]==='\n')i++;end()}else f+=c}
  end();return rows;
}
const csvDelim=t=>{const ls=t.split(/\r?\n/).filter(l=>l.trim()).slice(0,20),cnt=d=>ls.reduce((n,l)=>n+(l.replace(/"[^"]*"/g,'').split(d).length-1),0);
  return [',',';','\t','|'].sort((a,b)=>cnt(b)-cnt(a))[0]};
const MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
// order: 'dmy' (most of the world) or 'mdy' (US); only matters for dates like 03/04/2025
function bankDate(v,order='dmy'){
  const s=String(v||'').trim().replace(/^'/,''),y4=y=>+y<100?2000+ +y:+y,ok=(y,m,d)=>y>1990&&y<2100&&m>=1&&m<=12&&d>=1&&d<=new Date(y,m,0).getDate()?`${y}-${pad(m)}-${pad(d)}`:null;let m;
  if((m=s.match(/^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})(?!\d)/)))return ok(+m[1],+m[2],+m[3]);
  if((m=s.match(/^(\d{4})(\d{2})(\d{2})(?!\d{1,3}\b)/))||(m=s.match(/^(\d{4})(\d{2})(\d{2})\d{6}/)))return ok(+m[1],+m[2],+m[3]);
  if((m=s.match(/^(1\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})(?!\d)/)))return ok(+m[1]+1911,+m[2],+m[3]); // 民國年 113/12/01
  if((m=s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.'](\d{2}|\d{4})(?!\d)/)))return order==='mdy'?ok(y4(m[3]),+m[1],+m[2]):ok(y4(m[3]),+m[2],+m[1]);
  if((m=s.match(/^(\d{1,2})[ -]([A-Za-z]{3})[a-z]*\.?[ -,]+(\d{2}|\d{4})(?!\d)/))&&MON[m[2].toLowerCase()])return ok(y4(m[3]),MON[m[2].toLowerCase()],+m[1]);
  if((m=s.match(/^([A-Za-z]{3})[a-z]*\.? (\d{1,2}),? (\d{4})(?!\d)/))&&MON[m[1].toLowerCase()])return ok(+m[3],MON[m[1].toLowerCase()],+m[2]);
  return null;
}
const anyDate=v=>bankDate(v,'dmy')||bankDate(v,'mdy');
// which way round "03/04/2025" goes in this column; null when no value settles it
function dateOrder(vals){let dm=0,md=0;vals.forEach(v=>{const m=String(v||'').trim().match(/^(\d{1,2})[-/.](\d{1,2})[-/.']\d{2,4}/);if(!m)return;if(+m[1]>12)dm++;if(+m[2]>12)md++});
  return dm>md?'dmy':md>dm?'mdy':null}
// dec: the decimal mark, '.' or ','
function bankNum(v,dec='.'){
  let s=String(v??'').trim(),neg=false;if(!s)return null;
  if(/^\(.*\)$/.test(s)){neg=true;s=s.slice(1,-1)}
  if(/\bCR\.?$/i.test(s))s=s.replace(/\s*CR\.?$/i,'');else if(/\bDR\.?$/i.test(s)){neg=!neg;s=s.replace(/\s*DR\.?$/i,'')}
  s=s.replace(/[−–]/g,'-').replace(/\s+/g,'').replace(/^([+-]?)(?:[A-Z]{2,3}\$?|NT\$|US\$|[$€£¥₩₹]|元|円)/i,'$1').replace(/(?:[A-Z]{3}|元|円|[$€£¥₩₹])$/i,'');
  if(/^-?[$€£¥₩₹]/.test(s))s=s.replace(/[$€£¥₩₹]/,'');
  if(/^[\d.,]+-$/.test(s)){neg=!neg;s=s.slice(0,-1)}
  s=dec===','?s.replace(/\./g,'').replace(',','.'):s.replace(/,/g,'');
  if(!/^[+-]?\d+(\.\d+)?$/.test(s)&&!/^[+-]?\.\d+$/.test(s))return null;const n=parseFloat(s);return neg?-n:n;
}
const decMark=vals=>{let c=0,d=0;vals.forEach(v=>{v=String(v||'');if(/\d,\d{1,2}(\D*)$/.test(v)&&!/\.\d{1,2}(\D*)$/.test(v))c++;else if(/\d\.\d{1,2}(\D*)$/.test(v))d++});return c>d?',':'.'};
const SIGN_OUT=/^(dr|d|debit|withdrawal|out|支出|支|提出|提款|轉出|出|出金|借|payment|purchase|charge)$/i,SIGN_IN=/^(cr|c|credit|deposit|in|收入|收|存入|轉入|入|入金|貸|refund)$/i;
// any statement file → a plain table; OFX and QIF come back with ISO dates and one amount column
function bankTable(text){
  if(/<OFX>|OFXHEADER/i.test(text)){
    const rows=text.split(/<STMTTRN>/i).slice(1).map(b=>{const g=t=>(b.match(new RegExp('<'+t+'>\\s*([^<\\r\\n]*)','i'))||[])[1]?.trim()||'';
      const name=g('NAME'),memo=g('MEMO');return [bankDate(g('DTPOSTED'))||'',[name,memo&&memo!==name?memo:''].filter(Boolean).join(' ').replace(/&amp;/g,'&'),g('TRNAMT')]});
    return {kind:'OFX',head:['Date','Description','Amount'],rows:rows.filter(r=>r[0])};
  }
  if(/^!Type:/im.test(text)){
    const rows=text.split(/^\^\s*$/m).map(b=>{const g=c=>(b.match(new RegExp('^'+c+'(.*)$','m'))||[])[1]?.trim()||'';
      const p=g('P'),m=g('M');return [g('D'),[p,m&&m!==p?m:''].filter(Boolean).join(' '),g('T')||g('U')]}).filter(r=>r[0]&&r[2]);
    return {kind:'QIF',head:['Date','Description','Amount'],rows};
  }
  const rows=parseCSV(text,csvDelim(text));let i=0,head=null;
  while(i<rows.length&&i<15&&!rows[i].some(anyDate)){head=rows[i];i++}
  return {kind:'CSV',head,rows:rows.slice(i).filter(r=>r.some(anyDate))};
}
const HD={date:/date|日期|交易日|記帳日|入帳日|交易時間|日付|取引日|datum|fecha|data|날짜|거래일/,
  desc:/narrative|description|transaction details|details|particulars|payee|merchant|摘要|說明|说明|交易內容|交易内容|交易說明|內容|内容|對象|对方|商店|特店|明細|お取引内容|取引内容|verwendungszweck|beschreibung|omschrijving|libell|concepto|적요|내용|name/,
  memo:/memo|備註|备注|附言|remark|note|reference|用途/,
  bal:/balance|餘額|余额|結餘|残高|saldo|잔액|solde/,
  deb:/debit|withdraw|支出|提款|支取|付款|扣款|轉出|转出|お支払|出金|ausgang|soll|cargo|출금|paid out|money out/,
  cre:/credit|deposit|存入|收入|轉入|转入|入金|お預り|預入|eingang|haben|abono|입금|paid in|money in/,
  amt:/amount|金額|金额|betrag|montant|importe|금액|value|sum/,
  sign:/dr\/cr|debit\/credit|d\/c|cr\/dr|type|借貸|收支|入出|類型|类型/};
// guess which column is which
function bankAuto(tb){
  const {head,rows}=tb,n=Math.max(0,...rows.map(r=>r.length)),cols=[...Array(n).keys()],sample=rows.slice(0,80);
  const frac=(c,fn)=>sample.length?sample.filter(r=>fn(r[c])).length/sample.length:0;
  const H=c=>(head?.[c]||'').toLowerCase(),find=(re,not)=>cols.find(c=>re.test(H(c))&&!HD.bal.test(H(c))&&!(not&&not.includes(c)));
  let dc=find(HD.date);if(dc===undefined||frac(dc,anyDate)<.8)dc=cols.find(c=>frac(c,anyDate)>=.8);
  const letters=c=>sample.reduce((t,r)=>t+((r[c]||'').match(/[A-Za-z぀-ヿ一-鿿가-힯]/g)||[]).length,0);
  const isNumCol=c=>frac(c,x=>bankNum(x)!==null)>=.9;
  let dsc=find(HD.desc,[dc]);if(dsc===undefined||!letters(dsc))dsc=cols.filter(c=>c!==dc&&!isNumCol(c)).sort((a,b)=>letters(b)-letters(a))[0];
  let dsc2=find(HD.memo,[dc,dsc]);if(dsc2!==undefined&&!letters(dsc2))dsc2=undefined;
  let deb=find(HD.deb,[dc,dsc]),cre=find(HD.cre,[dc,dsc,deb]);
  let amt=deb!==undefined&&cre!==undefined?undefined:find(HD.amt,[dc,dsc]);
  if(amt===undefined&&(deb===undefined||cre===undefined)){deb=cre=undefined;amt=cols.find(c=>c!==dc&&c!==dsc&&!HD.bal.test(H(c))&&isNumCol(c))}
  let sign=cols.find(c=>c!==dc&&c!==dsc&&c!==amt&&frac(c,x=>SIGN_OUT.test(String(x||'').trim())||SIGN_IN.test(String(x||'').trim()))>=.8);
  if(sign===undefined)sign=find(HD.sign,[dc,dsc,amt,deb,cre]);
  if(sign!==undefined&&!(frac(sign,x=>SIGN_OUT.test(String(x||'').trim())||SIGN_IN.test(String(x||'').trim()))>=.8))sign=undefined;
  const numCols=[amt,deb,cre].filter(c=>c!==undefined);
  const dec=decMark(sample.flatMap(r=>numCols.map(c=>r[c])));
  const order=tb.kind==='OFX'?'dmy':dateOrder(rows.map(r=>r[dc]))||(['US'].includes(ledgerRegion())?'mdy':'dmy');
  const ambiguous=tb.kind!=='OFX'&&dc!==undefined&&!dateOrder(rows.map(r=>r[dc]))&&rows.some(r=>/^\d{1,2}[-/.]\d{1,2}[-/.']\d{2,4}/.test(String(r[dc]||'').trim()));
  const allPos=amt!==undefined&&sign===undefined&&tb.kind!=='OFX'&&rows.length>1&&rows.every(r=>!(bankNum(r[amt],dec)<0));
  return {dc,dsc,dsc2,amt,deb,cre,sign,dec,order,ambiguous,allPos,flip:false,n};
}
// table + column choices → transactions
function bankApply(tb,m){
  if(m.dc===undefined||(m.amt===undefined&&m.deb===undefined&&m.cre===undefined))return [];
  const seen={};
  return tb.rows.map(r=>{const date=bankDate(r[m.dc],m.order);let a;
    if(m.amt!==undefined){a=bankNum(r[m.amt],m.dec)||0;
      if(m.sign!==undefined){const w=String(r[m.sign]||'').trim();a=Math.abs(a)*(SIGN_OUT.test(w)?-1:SIGN_IN.test(w)?1:Math.sign(a)||1)}
      else if(m.flip)a=-a}
    else a=Math.abs(bankNum(r[m.cre],m.dec)||0)-Math.abs(bankNum(r[m.deb],m.dec)||0);
    const desc=[r[m.dsc],m.dsc2!==undefined?r[m.dsc2]:''].map(x=>(x||'').replace(/\s+/g,' ').trim()).filter((x,i,a)=>x&&a.indexOf(x)===i).join(' ｜ ').slice(0,1000);
    a=Math.round(a*100)/100;
    const base=`${date}|${a}|${desc.toLowerCase()}`,k=seen[base]=(seen[base]||0)+1;
    return {date,amount:a,desc,ref:base+'|'+k}}).filter(x=>x.date&&x.amount);
}
// kept for older callers/tests: text → transactions with the automatic guess
function bankRows(text){const tb=bankTable(text);if(!tb.rows.length)throw new Error('找不到交易紀錄。請確認是從網路銀行下載的 CSV、OFX 或 QIF 檔');return bankApply(tb,bankAuto(tb))}
// read the file in the right text encoding (Taiwan banks often use Big5, Japanese ones Shift_JIS)
const ENCODINGS=[['utf-8','UTF-8（大部分）'],['big5','Big5（繁體中文）'],['gbk','GBK（簡體中文）'],['shift_jis','Shift_JIS（日文）'],['euc-kr','EUC-KR（韓文）'],['windows-1252','Western（歐美舊系統）']];
function decodeBank(buf,enc){
  if(enc)return new TextDecoder(enc).decode(buf);
  try{return new TextDecoder('utf-8',{fatal:true}).decode(buf)}catch(e){}
  const pref={TWD:'big5',HKD:'big5',CNY:'gbk',JPY:'shift_jis',KRW:'euc-kr'}[S.currency];
  for(const e of [pref,'big5','shift_jis','gbk','euc-kr','windows-1252'].filter(Boolean)){try{return new TextDecoder(e,{fatal:true}).decode(buf)}catch(x){}}
  return new TextDecoder('windows-1252').decode(buf);
}
// merchant key: the first words of the description without card numbers, dates and states
const bankKey=d=>String(d||'').toLowerCase().replace(/value date.*$/,' ').replace(/\b(card|xx+\d*|aus|au|nsw|qld|vic|sa|wa|tas|nt|act|pty|ltd|usa|us|uk|gbr|twn|tw)\b/g,' ')
  .replace(/[^a-z぀-ヿ一-鿿가-힯 ]+/g,' ').replace(/\s+/g,' ').trim().split(' ').filter(w=>w.length>1||/[^\x00-\x7f]/.test(w)).slice(0,3).join(' ');
const BANK_OUT=[[/woolworths|coles|aldi|\biga\b|costco|harris farm|foodworks|asian grocer|walmart|kroger|safeway|trader joe|whole foods|publix|tesco|sainsbury|asda|morrisons|waitrose|lidl|countdown|pak ?n ?save|new world|fairprice|全聯|家樂福|好市多|美廉社|頂好|愛買|超市|イオン|西友|ライフ/,'grocery'],
  [/uber ?eats|doordash|menulog|grubhub|deliveroo|foodpanda|mcdonald|kfc|hungry jack|starbucks|cafe|coffee|restaurant|sushi|domino|pizza|guzman|grill'?d|subway|bakery|noodle|ramen|bubble tea|chatime|gong cha|chipotle|pret|greggs|餐|飲|咖啡|麵|飯|小吃|手搖|星巴克|麥當勞|摩斯|吉野家|すき家|松屋/,'food'],
  [/origin|\bagl\b|energy ?australia|alinta|red energy|simply energy|powershop|ergon|energex|momentum energy|british gas|octopus energy|edf|e\.on|pg&e|con ?edison|duke energy|台電|電費|電力|東京電力|関西電力/,'elec'],[/urban utilities|unitywater|thames water|water|自來水|水費|水道/,'water'],[/\bgas\b|elgas|origin lpg|瓦斯|天然氣|ガス/,'gas'],
  [/telstra|optus|vodafone|belong|amaysim|boost mobile|lebara|felix mobile|aldi mobile|verizon|at&t|t-?mobile|\bee\b|\bo2\b|singtel|starhub|中華電信|台灣大哥大|遠傳|台灣之星|亞太電信|docomo|softbank|\bau\b/,'phone'],[/aussie broadband|\btpg\b|iinet|superloop|\bdodo\b|launtel|\bnbn\b|internode|comcast|xfinity|spectrum|\bbt\b|virgin media|hinet|凱擘|寬頻/,'internet'],
  [/netflix|spotify|disney|\bstan\b|youtube|apple\.com|icloud|google|openai|chatgpt|anthropic|claude|binge|kayo|prime video|microsoft|adobe|quizlet|hulu|hbo|kkbox|line music/,'subscr'],
  [/ampol|caltex|\bbp\b|shell|7-?eleven|puma|united petrol|liberty|metro petroleum|supercharg|evie|chargefox|chevron|exxon|mobil|texaco|esso|中油|台塑石油|加油|eneos|出光/,'fuel'],[/translink|\bopal\b|myki|go card|\buber\b(?! ?eats)|didi|lyft|taxi|13cabs|qantas|virgin|jetstar|\btfl\b|oyster|悠遊卡|一卡通|捷運|高鐵|台鐵|客運|計程車|suica|pasmo|jr東日本|地下鉄/,'transit'],
  [/parking|care park|carepark|停車|駐車/,'parking'],[/linkt|e-?toll|citylink|transurban|go via|e-?zpass|遠通|etc|國道|高速/,'toll'],[/chemist|pharmacy|priceline|medical|clinic|doctor|dental|physio|pathology|hospital|cvs|walgreens|boots|藥局|診所|醫院|牙醫|薬局|病院/,'medical'],
  [/bunnings|ikea|kmart|target|big w|officeworks|jb ?hi|harvey norman|good guys|amazon|ebay|uniqlo|myer|david jones|temu|shein|best buy|argos|蝦皮|momo|pchome|博客來|無印|楽天|ユニクロ|ニトリ/,'shopping'],[/hoyts|event cinema|cinema|ticketek|ticketmaster|steam|playstation|nintendo|威秀|電影|影城|kktix|映画/,'fun'],
  [/university|tafe|school|\buq\b|\bqut\b|griffith|tuition|學費|補習|大學|学費/,'edu'],[/\brent\b|ray white|lj hooker|harcourts|property management|realestate|房租|租金|家賃/,'rent'],[/council|rates|房屋稅|地價稅|固定資産税/,'council'],[/body corp|strata|hoa|管理費|管理費/,'bodycorp'],
  [/transport and main roads|\btmr\b|rego|registration|service nsw|vicroads|\bdmv\b|dvla|牌照稅|燃料費|監理/,'rego'],[/mycar|ultra ?tune|mechanic|tyre|car service|midas|jiffy|保養廠|車檢|車検/,'service'],
  [/nib|bupa|medibank|\bhcf\b|\bahm\b|health insurance|健保|健康保険/,'healthins'],[/aami|nrma|racq|racv|budget direct|allianz|qbe|suncorp|youi|bingle|\bgio\b|geico|state farm|progressive|insurance|保險|保険/,'carins'],
  [/fee|手續費|手数料|service charge|account fee/,'bankfee']];
const BANK_IN=[[/salary|payroll|wage|\bpay\b|centrelink|薪資|薪轉|薪水|給与|給料/,'salary'],[/interest|bonus interest|利息|利子/,'interest'],[/dividend|distribution|股息|股利|配当/,'interest'],[/refund|reversal|cashback|return|退款|退費|返金/,'refund'],[/rent|ray white|lj hooker|harcourts|property|租金|家賃/,'rentin']];
const BANK_XFER=/transfer|\btfr\b|osko|payid|fast transfer|internal|own account|to saver|from saver|savings|netbank|anz internet|nab internet|westpac online|cash deposit|\batm\b|zelle to self|轉帳|转账|跨行|自行|提款|存款|振替|振込|atm/;
function bankGuess(r){
  const out=r.amount<0,txt=r.desc.toLowerCase(),key=bankKey(r.desc),M=subMap(),okSub=x=>M[x]&&isInSub(x)===!out;
  const rule=S.bankRules?.[key];if(rule&&(rule.sub==='__move'||okSub(rule.sub)))return {sub:rule.sub,asset:rule.asset||'',how:'上次的選擇'};
  const hist=S.expenses.filter(e=>e.orig&&bankKey(e.orig)===key&&okSub(e.sub)).sort((a,b)=>a.date<b.date?1:-1)[0];
  if(hist)return {sub:hist.sub,asset:hist.asset||'',how:'之前的紀錄'};
  const kw=()=>{for(const [re,x] of out?BANK_OUT:BANK_IN)if(re.test(txt)&&okSub(x))return {sub:x,asset:'',how:'自動判斷'}};
  // money coming in: a salary or refund word beats the generic "transfer" wording many banks use
  if(!out){const k=kw();if(k)return k}
  if(BANK_XFER.test(txt))return {sub:'__move',asset:'',how:'看起來是轉帳'};
  const k=kw();if(k)return k;
  const fb=out?(okSub('other')?'other':S.cats.find(c=>c.kind!=='in'&&c.subs.length)?.subs.at(-1)?.id):(okSub('otherin')?'otherin':S.cats.find(c=>c.kind==='in'&&c.subs.length)?.subs.at(-1)?.id);
  return {sub:fb||'',asset:'',how:'',unsure:true};
}
// the last day already imported for a bank account (a jar, or '' for none)
function lastImported(jar){
  const live=S.bankImports?.filter(i=>!i.undone&&(i.jar||'')===(jar||'')).map(i=>i.to)||[];
  const recs=[...S.expenses.filter(e=>e.bankRef&&(e.src===jar||(!jar&&(!e.src||e.src===NONE)))),...S.moves.filter(m=>m.bankRef&&m.jar===jar&&jar)].map(x=>x.date);
  return [...live,...recs].filter(Boolean).sort().at(-1)||null;
}
const lastImportText=jar=>{const d=lastImported(jar);return d?`上次匯入到 <b>${slash(d)}</b>，下次從 <b>${slash(addDays(d,1))}</b> 開始下載就好。`:'這個帳戶還沒有匯入過。'};
// take back a whole import: its records go to 最近刪除
function undoImport(id){
  const t=Date.now(),es=S.expenses.filter(e=>e.imp===id),ms=S.moves.filter(m=>m.imp===id),im=S.bankImports?.find(x=>x.id===id);
  es.forEach(e=>{e.deleted=t;B.putExpense(clean(e)).catch(fail)});ms.forEach(m=>{m.deleted=t;B.putMove(clean(m)).catch(fail)});
  S.expenses=S.expenses.filter(e=>!es.includes(e));S.moves=S.moves.filter(m=>!ms.includes(m));
  S.trash=[...(S.trash||[]),...es];S.movesTrash=[...(S.movesTrash||[]),...ms];
  if(im)im.undone=t;saveCfg();rerender();
  undoToast(`已移除這次匯入的 ${es.length+ms.length} 筆，可以在「最近刪除」救回`,()=>{
    es.forEach(e=>{delete e.deleted;B.putExpense(clean(e)).catch(fail)});ms.forEach(m=>{delete m.deleted;B.putMove(clean(m)).catch(fail)});
    S.expenses.push(...es);S.moves.push(...ms);S.trash=S.trash.filter(x=>!es.includes(x));S.movesTrash=S.movesTrash.filter(x=>!ms.includes(x));
    if(im)delete im.undone;saveCfg();rerender();toast('已救回')});
}
function importsSheet(){
  const list=()=>(S.bankImports||[]).filter(i=>!i.undone).slice().reverse();
  openSheet('匯入紀錄',`<div class="stack"><div class="hint">每次匯入銀行明細都會記在這裡。匯入錯了（選錯帳戶、類別亂掉），可以整批移除後重新匯入，不用清除帳本。移除的紀錄會放到「最近刪除」${TRASH_DAYS} 天。</div><div class="card" id="implist"></div></div>`,root=>{
    const draw=()=>{const L=list();root.querySelector('#implist').innerHTML=L.map(i=>{const n=S.expenses.filter(e=>e.imp===i.id).length+S.moves.filter(m=>m.imp===i.id).length;
      return `<div class="srow xrow"><span class="grow"><b>${esc(i.jar?jarOf(i.jar)?.name||'存錢罐':'不對應存錢罐')}・${slash(i.from)}–${slash(i.to)}</b><span class="tiny muted" style="display:block">${md(iso(new Date(i.at)))} 匯入${i.file?`・${esc(i.file)}`:''}・目前還有 ${n} 筆</span></span>
        <span id="impw${esc(i.id)}">${n?`<button class="btn sm danger" data-undo="${esc(i.id)}">整批移除</button>`:''}</span></div>`}).join('')||'<div class="empty">還沒有匯入過</div>';
      root.querySelectorAll('[data-undo]').forEach(b=>b.onclick=()=>confirmIn(root.querySelector('#impw'+b.dataset.undo),()=>{undoImport(b.dataset.undo);draw()}));};
    draw();
  });
}
async function bankImport(file,jarHint){
  let buf;try{buf=await file.arrayBuffer()}catch(e){toast('讀不到這個檔案');return}
  let enc='',text=decodeBank(buf),tb=bankTable(text);
  if(!tb.rows.length){toast('找不到交易紀錄。請確認是從網路銀行下載的 CSV、OFX 或 QIF 檔');return}
  let map=bankAuto(tb);
  const refs=new Set([...S.expenses,...S.moves,...[...(S.trash||[]),...(S.movesTrash||[])].filter(x=>!x.imp||!S.bankImports?.find(i=>i.id===x.imp)?.undone)].map(x=>x.bankRef).filter(Boolean));
  let jar=jarHint&&jarOf(jarHint)?jarHint:S.jars[0]?.id||'',items=[],view='all';
  const build=()=>{items=bankApply(tb,map).sort((a,b)=>a.date<b.date?1:-1).map(r=>{const g=bankGuess(r);let on=true,flag='';
    if(refs.has(r.ref)){on=false;flag='已經匯入過'}
    else if(S.expenses.some(e=>!e.bankRef&&Math.abs(+e.amount-Math.abs(r.amount))<0.005&&isIn(e)===(r.amount>0)&&Math.abs(diff(e.date,r.date))<=3)){on=false;flag='可能已經記過'}
    return {...r,...g,on,flag}})};
  build();
  const subLabel=it=>it.sub==='__move'?'存錢罐轉帳':it.sub?subName(it.sub):'選類別';
  const colOpts=(sel,none)=>(none?`<option value=""${sel===undefined?' selected':''}>${none}</option>`:'')+[...Array(map.n).keys()].map(c=>{const h=tb.head?.[c],ex=tb.rows.find(r=>r[c])?.[c]||'';
    return `<option value="${esc(c)}"${sel===c?' selected':''}>${esc(h?`${h}`:`第 ${c+1} 欄`)}${ex?`（例：${esc(String(ex).slice(0,18))}）`:''}</option>`}).join('');
  openSheet('匯入銀行明細',`<div class="stack">
    <div class="small muted">匯入到「<b>${esc(LEDGER?.name||'這本帳本')}</b>」帳本・${esc(file.name)}</div>
    <div class="fgroup"><div class="f"><label for="bkjar">這是哪個帳戶</label><select id="bkjar" data-title="這份明細是哪個帳戶">${S.jars.map(j=>`<option value="${esc(j.id)}"${j.id===jar?' selected':''}>${esc(j.name)}</option>`).join('')}<option value=""${jar?'':' selected'}>不對應存錢罐</option></select></div></div>
    <div class="hint" id="bklast"></div>
    <div class="hint">選這個銀行帳戶對應的存錢罐：支出會從罐子扣、收入存進罐子，罐子餘額就會跟銀行一致。標成「存錢罐轉帳」的是自己帳戶之間搬錢，不算收入或支出。</div>
    <details class="card adv" id="bkmapw"><summary class="srow"><b class="grow">檔案格式</b><span class="tiny muted" id="bkmaps"></span></summary><div class="pad stack" style="gap:10px;padding-top:0" id="bkmap"></div></details>
    <div class="seg wrap" id="bkf"></div>
    <div class="card list" id="bklist"></div>
    <div id="bkpick" hidden></div></div>`,root=>{
    const $=q=>root.querySelector(q);
    const paintLast=()=>{$('#bklast').innerHTML=lastImportText(jar)};
    const ok=()=>map.dc!==undefined&&(map.amt!==undefined||(map.deb!==undefined&&map.cre!==undefined));
    const drawMap=()=>{
      const two=map.amt===undefined;
      $('#bkmaps').textContent=ok()?`${tb.kind}${tb.kind==='OFX'?'':`・${map.order==='mdy'?'月/日/年':'日/月/年'}`}${map.ambiguous?'・請確認日期':''}${map.allPos&&!map.flip?'・請確認正負':''}`:'需要設定';
      if(!ok()||map.ambiguous||map.allPos)$('#bkmapw').open=true;
      $('#bkmap').innerHTML=`${ok()?'':'<div class="proto" style="text-align:left">看不出哪一欄是日期或金額，請在下面指定。</div>'}
        ${map.allPos&&!map.flip?'<div class="proto" style="text-align:left">這個檔案的金額都是正數，看不出哪些是支出。信用卡帳單通常是這樣：如果大部分是消費，把「支出在檔案裡是」改成<b>正數</b>。</div>':''}
        <div class="small muted">自動判斷錯了才需要改。改了下面的清單會馬上更新。</div>
        <div class="fgroup">
          <div class="f"><label>日期</label><select data-m="dc" data-title="哪一欄是日期">${colOpts(map.dc,'（選一欄）')}</select></div>
          <div class="f"><label>說明</label><select data-m="dsc" data-title="哪一欄是說明">${colOpts(map.dsc,'（沒有）')}</select></div>
          <div class="f"><label>補充說明</label><select data-m="dsc2" data-title="哪一欄是補充說明">${colOpts(map.dsc2,'（沒有）')}</select></div>
          <div class="f"><label>金額在</label><div class="seg" id="bktwo"><button type="button" data-v="0" aria-pressed="${esc(!two)}">同一欄</button><button type="button" data-v="1" aria-pressed="${esc(two)}">支出、收入分開</button></div></div>
          ${two?`<div class="f"><label>支出（提款）</label><select data-m="deb" data-title="哪一欄是支出">${colOpts(map.deb,'（選一欄）')}</select></div>
          <div class="f"><label>收入（存入）</label><select data-m="cre" data-title="哪一欄是收入">${colOpts(map.cre,'（選一欄）')}</select></div>`
          :`<div class="f"><label>金額</label><select data-m="amt" data-title="哪一欄是金額">${colOpts(map.amt,'（選一欄）')}</select></div>
          <div class="f"><label>收支標記</label><select data-m="sign" data-title="哪一欄寫著支出／收入（DR/CR、借/貸）">${colOpts(map.sign,'（沒有，看正負號）')}</select></div>
          ${map.sign===undefined?`<div class="f"><label class="grow" style="width:auto">支出在檔案裡是</label><div class="seg" id="bkflip"><button type="button" data-v="0" aria-pressed="${esc(!map.flip)}">負數</button><button type="button" data-v="1" aria-pressed="${esc(map.flip)}">正數</button></div></div>`:''}`}
          ${tb.kind!=='OFX'?`<div class="f"><label class="grow" style="width:auto">日期格式${map.ambiguous?'<span class="tiny" style="display:block;color:var(--warn)">看不出來，請確認</span>':''}</label><div class="seg" id="bkord"><button type="button" data-v="dmy" aria-pressed="${esc(map.order==='dmy')}">日/月/年</button><button type="button" data-v="mdy" aria-pressed="${esc(map.order==='mdy')}">月/日/年</button></div></div>`:''}
          <div class="f"><label class="grow" style="width:auto">小數點</label><div class="seg" id="bkdec"><button type="button" data-v="." aria-pressed="${esc(map.dec==='.')}">1,234.50</button><button type="button" data-v="," aria-pressed="${esc(map.dec===',')}">1.234,50</button></div></div>
          ${tb.kind==='CSV'?`<div class="f"><label>文字編碼</label><select id="bkenc" data-title="文字編碼（中文變亂碼時改這裡）"><option value="">自動</option>${ENCODINGS.map(([k,l])=>`<option value="${esc(k)}"${enc===k?' selected':''}>${l}</option>`).join('')}</select></div>`:''}
        </div>
        ${tb.kind==='CSV'?'<div class="tiny muted">中文或日文變成亂碼時，換「文字編碼」試試看。</div>':''}`;
      const redo=()=>{build();drawMap();draw()};
      root.querySelectorAll('#bkmap select[data-m]').forEach(s=>s.onchange=()=>{map[s.dataset.m]=s.value===''?undefined:+s.value;redo()});
      root.querySelectorAll('#bktwo [data-v]').forEach(b=>b.onclick=()=>{if(b.dataset.v==='1'){map.amt=undefined;map.sign=undefined}else{map.deb=map.cre=undefined;if(map.amt===undefined)map.amt=[...Array(map.n).keys()].find(c=>c!==map.dc&&c!==map.dsc&&tb.rows.slice(0,40).every(r=>!r[c]||bankNum(r[c],map.dec)!==null))}redo()});
      root.querySelectorAll('#bkflip [data-v]').forEach(b=>b.onclick=()=>{map.flip=b.dataset.v==='1';redo()});
      root.querySelectorAll('#bkord [data-v]').forEach(b=>b.onclick=()=>{map.order=b.dataset.v;map.ambiguous=false;redo()});
      root.querySelectorAll('#bkdec [data-v]').forEach(b=>b.onclick=()=>{map.dec=b.dataset.v;redo()});
      const es=$('#bkenc');if(es)es.onchange=()=>{enc=es.value;text=decodeBank(buf,enc||undefined);tb=bankTable(text);const old=map;map=bankAuto(tb);map.order=old.order;redo()};
    };
    const draw=()=>{
      const n={all:items.length,on:items.filter(x=>x.on).length,check:items.filter(x=>x.unsure||x.flag).length,off:items.filter(x=>!x.on).length};
      $('#bkf').innerHTML=[['all','全部'],['on','要匯入'],['check','需要確認'],['off','略過']].map(([k,l])=>`<button type="button" data-v="${esc(k)}" aria-pressed="${esc(view===k)}">${l} ${n[k]}</button>`).join('');
      const vis=items.map((x,i)=>[x,i]).filter(([x])=>view==='all'||(view==='on'?x.on:view==='off'?!x.on:(x.unsure||x.flag)));
      $('#bklist').innerHTML=vis.slice(0,400).map(([x,i])=>`<div class="bkrow${x.on?'':' off'}"><button type="button" class="chk${x.on?' on':''}" data-t="${esc(i)}" aria-label="${esc(x.on?'不要匯入':'要匯入')}">${x.on?ICON.check:''}</button>
        <span class="grow"><span class="ell" style="display:block;font-weight:600">${esc(x.desc||'（沒有說明）')}</span><span class="tiny muted">${slash(x.date)}${x.flag?`・<span style="color:var(--warn)">${x.flag}</span>`:x.how?`・${x.how}`:''}</span></span>
        <span class="bkr"><span class="num${x.amount>0?' pos':''}" style="font-weight:700">${money(x.amount,true)}</span><button type="button" class="btn sm${x.unsure?' warnb':''}" data-c="${esc(i)}">${x.sub&&x.sub!=='__move'?catIcon(catOf(x.sub)?.id,true,x.sub):''}${esc(subLabel(x))}</button></span></div>`).join('')+(vis.length>400?`<div class="empty">還有 ${vis.length-400} 筆，先處理上面的，或用上方分類篩選</div>`:'')||`<div class="empty">${ok()?'沒有資料':'先在「檔案格式」指定日期和金額是哪一欄'}</div>`;
      $('#bkok').textContent=`匯入 ${n.on} 筆`;
      root.querySelectorAll('#bkf [data-v]').forEach(b=>b.onclick=()=>{view=b.dataset.v;draw()});
      root.querySelectorAll('[data-t]').forEach(b=>b.onclick=()=>{const x=items[+b.dataset.t];x.on=!x.on;draw()});
      root.querySelectorAll('[data-c]').forEach(b=>b.onclick=()=>{const x=items[+b.dataset.c],box=$('#bkpick');
        box.innerHTML=`<select data-title="${esc(x.desc)}" data-layout="grid">${subOptions(x.sub==='__move'?'':x.sub,false,x.amount>0?'in':'out')}<optgroup label="不算收入或支出"><option value="__move"${x.sub==='__move'?' selected':''}>存錢罐轉帳</option></optgroup></select>`;
        const sel=box.querySelector('select');
        sel.onchange=()=>{const k=bankKey(x.desc);items.forEach(y=>{if(y===x||(bankKey(y.desc)===k&&(y.unsure||y.how==='自動判斷')&&(y.amount>0)===(x.amount>0))){y.sub=sel.value;y.unsure=false;y.how=y===x?'':'同一家，跟著改'}});x.on=true;draw()};
        setTimeout(()=>openPicker(sel),0)});
    };
    $('#bkjar').onchange=()=>{jar=$('#bkjar').value;paintLast()};
    $('#bkok').onclick=async ev=>{
      const pick=items.filter(x=>x.on);if(!pick.length){toast('沒有勾選要匯入的資料');return}
      if(!jar&&pick.some(x=>x.sub==='__move')){toast('「存錢罐轉帳」要先選這是哪個存錢罐');return}
      if(pick.some(x=>!x.sub)){toast('有幾筆還沒選類別');view='check';draw();return}
      const t=Date.now(),imp=uid('i'),rules={...(S.bankRules||{})};let ne=0,nm=0;const writes=[],made=[];
      pick.forEach((x,k)=>{
        if(x.sub==='__move'){const m={id:uid('m'),jar,kind:x.amount>0?'in':'out',amount:Math.abs(x.amount),date:x.date,note:x.desc,bankRef:x.ref,imp,at:t+k};S.moves.push(m);made.push(m);writes.push(B.putMove(clean(m)));nm++}
        else{const e={id:uid('e'),name:'',asset:x.asset||'',sub:x.sub,date:x.date,amount:Math.abs(x.amount),src:jar||NONE,note:'',ps:'',pe:'',status:'paid',due:'',extra:{},cycle:billCycle(x.asset||'',x.sub)||'once',orig:x.desc,bankRef:x.ref,imp,at:t+k};
          S.expenses.push(e);made.push(e);writes.push(B.putExpense(clean(e)));ne++}
        rules[bankKey(x.desc)]={sub:x.sub,...(x.asset?{asset:x.asset}:{})};
      });
      const keys=Object.keys(rules);if(keys.length>800)keys.slice(0,keys.length-800).forEach(k=>delete rules[k]);
      const ds=items.map(x=>x.date).sort();
      // the import is logged (last date, 匯入紀錄) only after every record is written; if any is refused, none of it counts
      // and the records written so far are removed, so importing the file again is not skipped as already done
      const btn=ev.currentTarget;btn.disabled=true;btn.textContent='匯入中…';rerender();
      let r;try{r=await committed(writes)}
      catch(err){console.error(err);const es=new Set(made);S.expenses=S.expenses.filter(x=>!es.has(x));S.moves=S.moves.filter(x=>!es.has(x));
        made.forEach(x=>(x.kind&&x.jar!==undefined&&!x.sub?B.delMove(x.id):B.delExpense(x.id)).catch(()=>{}));rerender();
        btn.disabled=false;btn.textContent=`匯入 ${pick.length} 筆`;toast('匯入沒有成功：'+(err.code||err.message)+'。沒有記成已匯入，可以再匯一次');return}
      S.bankImports=[...(S.bankImports||[]),{id:imp,at:t,jar,from:ds[0],to:ds.at(-1),n:ne+nm,file:file.name.slice(0,60)}].slice(-60);
      S.bankRules=rules;saveCfg();flushCfg().catch(fail);closeSheet();rerender();
      undoToast(`已匯入 ${ne} 筆收支${nm?`、${nm} 筆存錢罐轉帳`:''}。這份明細到 ${slash(ds.at(-1))}${r==='later'?`（${LATER_MSG}）`:''}`,()=>undoImport(imp));
    };
    paintLast();drawMap();draw();
  },{label:'匯入',id:'bkok'});
}

/* ---------- home banners: logging reminder, backup, iPhone home screen ---------- */
const LS={get(k){try{return localStorage.getItem(k)}catch(e){return null}},set(k,v){try{localStorage.setItem(k,v)}catch(e){}}};
// the newest day anything was written in this ledger (record date or the day it was entered)
function lastLogged(){const st=[...S.expenses,...S.moves].map(x=>[x.date||'',x.at?iso(new Date(x.at)):''].sort().at(-1)).filter(Boolean).sort();return st.at(-1)||null}
function homeBanners(){
  const out=[],ban=(key,icon,text,btn,warn)=>`<div class="banner${warn?' warn':''}" data-ban="${esc(key)}"><span class="dot">${icon}</span><span class="grow small">${text}</span>${btn}<button class="xbtn" data-act="banx" data-id="${esc(key)}" aria-label="關閉">${ICON.x}</button></div>`;
  const off=k=>{const v=LS.get('ban:'+k+':'+LID);return v&&v>=TODAY};
  if(isIOS()&&!isInstalled()&&!off('ios'))
    out.push(ban('ios',ICON.bell,'<b>iPhone 要先「加入主畫面」才收得到通知</b><span class="tiny muted" style="display:block">用 Safari 開的比記本收不到推播</span>','<button class="btn sm" data-act="a2hs">怎麼做</button>'));
  const N=+PUSH?.types?.log||0,last=canEdit()&&N?lastLogged():null,days=last?diff(last,TODAY):0;
  if(last&&days>=N&&!off('log'))
    out.push(ban('log',ICON.pick,`<b>已經 ${days} 天沒有記帳了</b><span class="tiny muted" style="display:block">上次是 ${md(last)}，記得把最近的收支補上</span>`,'<button class="btn sm primary" data-act="add">記一筆</button>'));
  if(canEdit()&&S.expenses.length>=10&&backupDays()>30&&!off('backup'))
    out.push(ban('backup',ICON.in,`<b>${S.lastBackup?`上次備份是 ${backupDays()} 天前`:'還沒有備份過'}</b><span class="tiny muted" style="display:block">存一份到 iCloud，自己留一份</span>`,'<button class="btn sm" data-act="icloud">備份</button>'));
  return out.join('');
}
// how to put the app on the iPhone / iPad home screen
function a2hsSheet(){
  const share='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="width:18px;height:18px;vertical-align:-3px"><path d="M12 3v12M8 7l4-4 4 4M5 12v7a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-7"/></svg>';
  const plus='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" style="width:18px;height:18px;vertical-align:-3px"><rect x="3" y="3" width="18" height="18" rx="4"/><path d="M12 8v8M8 12h8"/></svg>';
  openSheet('加入主畫面',`<div class="stack">
    <ol class="steps">
      <li><b>用 Safari 打開比記本</b><span>Chrome、LINE 裡面開的不行，要用 Safari。</span></li>
      <li><b>按下方的「分享」${share}</b><span>iPad 在網址列右邊。</span></li>
      <li><b>往下滑，選「加入主畫面」${plus}</b><span>名稱用 Biledger 就好，按右上角「加入」。</span></li>
      <li><b>回到主畫面，點 Biledger 圖示打開</b><span>之後都從這個圖示打開。到「設定 → 偏好 → 推播通知」按「在這台裝置開啟通知」，再按「允許」。</span></li>
    </ol>
    <div class="hint">需要 iOS 16.4 以上（設定 → 一般 → 關於本機 → iOS 版本）。從主畫面打開的比記本，資料和現在一樣，不用重新登入。</div></div>`);
}

/* ---------- one tap: record an upcoming bill / mark a 待繳 record as paid ---------- */
function quickRecord(kind,id){
  const isDue=kind==='due',ex=isDue?S.expenses.find(e=>e.id===id):null,bl=isDue?null:S.bills.find(b=>b.id===id);if(!ex&&!bl)return;
  const sub=ex?ex.sub:bl.sub,asset=ex?ex.asset:bl.asset,last=lastOf(asset,sub);
  const amt=ex?+ex.amount:forecastFor(bl,nextDue(bl)?.date||TODAY).amount, dp=cur()[2];
  let src=ex?.src||last?.src||S.budget?.jar||S.jars[0]?.id||NONE;if(src!==NONE&&!jarOf(src))src=NONE;
  const srcs=[...S.jars.map(j=>[j.id,j.name]),[NONE,NONE_LABEL]];
  openSheet(isDue?'標成已繳':'記下這筆帳單',`<div class="form">
    <div class="row pad" style="gap:10px">${catIcon(catOf(sub)?.id,false,sub)}<span class="grow"><b>${esc(ex?title(ex):subName(sub))}</b>${asset?`<span class="muted">・${esc(assetShort(asset))}</span>`:''}<span class="tiny muted" style="display:block">${isDue?`截止日 ${slash(ex.due||ex.date)}`:`預估 ${esc(fcShort(forecastFor(bl,nextDue(bl)?.date||TODAY)))}，請改成帳單上的實際金額`}</span></span></div>
    <div class="fgroup"><div class="amountin"><span>${cur()[1]}</span><input id="qa" type="number" inputmode="decimal" value="${esc(amt?amt.toFixed(dp):'')}"></div></div>
    <div class="fgroup"><div class="f"><label for="qd">付款日</label><input id="qd" type="date" value="${esc(TODAY)}"></div>
      <div class="f col"><label>${isInSub(sub)?'存到哪裡':'從哪裡扣'}</label><div class="seg" id="qsrc">${srcs.map(([k,v])=>`<button type="button" data-src="${esc(k)}" aria-pressed="${esc(src===k)}">${esc(v)}</button>`).join('')}</div></div></div>
    <button class="btn ghost sm" id="qmore" style="align-self:center">要填更多內容（備註、收據…）</button></div>`,root=>{
    const $=q=>root.querySelector(q);
    root.querySelectorAll('#qsrc [data-src]').forEach(b=>b.onclick=()=>{src=b.dataset.src;root.querySelectorAll('#qsrc [data-src]').forEach(x=>x.setAttribute('aria-pressed',x===b))});
    $('#qmore').onclick=()=>{closeSheet();ex?expenseForm(ex):expenseForm(null,{asset,sub,src})};
    let qe=null; // the new record, kept so a second press after an error saves the same one
    $('#qsave').onclick=async ev=>{const a=roundAmt($('#qa').value);if(!(a>0)){toast('請輸入大於 0 的金額');return}const date=$('#qd').value||TODAY;let w;
      if(ex){Object.assign(ex,{amount:a,date,status:'paid',due:'',src});w=B.putExpense(clean(ex))}
      else{const e=qe||={id:uid('e'),name:'',asset,sub,date,amount:a,src,note:'',ps:'',pe:'',status:'paid',due:'',extra:{},cycle:bl.cycle,at:Date.now()};
        const step=CYC[bl.cycle]?.[1];if(last?.ps&&last?.pe&&step){e.ps=addDays(last.pe,1);e.pe=addDays(addMonths(e.ps,step),-1)}
        Object.assign(e,{amount:a,date,src});if(!S.expenses.includes(e))S.expenses.push(e);w=B.putExpense(clean(e))}
      rerender();await saveFlow(ev.currentTarget,w,isDue?'已標成已繳':'已記下',closeSheet)};
    setTimeout(()=>$('#qa').select(),250);
  },{label:isDue?'已繳':'記下',id:'qsave'});
}

/* ---------- all ledgers together (read only) ---------- */
function ledgerSummary(d){
  const cfg=d.cfg||{},kind={},cat={};(cfg.cats||[]).forEach(c=>(c.subs||[]).forEach(x=>{kind[x.id]=c.kind==='in';cat[x.id]=c.id}));
  const paidJ=(d.expenses||[]).filter(e=>e.status==='paid'),paidL=paidJ.filter(e=>!e.rb&&!e.nc),fs=+cfg.fyStart||1,y=+TODAY.slice(0,4),fy=+TODAY.slice(5,7)>=fs?y:y-1;
  const ys=`${fy}-${pad(fs)}-01`,ye=addDays(addMonths(ys,12),-1),ym=TODAY.slice(0,7);
  const tot=l=>({inc:l.filter(e=>kind[e.sub]).reduce((t,e)=>t+ +e.amount,0),out:l.filter(e=>!kind[e.sub]).reduce((t,e)=>t+ +e.amount,0)});
  const ops=paidL.filter(e=>cat[e.sub]!=='buy');
  const jars=(cfg.jars||[]).map(j=>({name:j.name,bal:(d.moves||[]).filter(m=>m.jar===j.id).reduce((t,m)=>t+(m.kind==='in'?+m.amount:-m.amount),0)+paidJ.filter(e=>e.src===j.id).reduce((t,e)=>t+(kind[e.sub]?+e.amount:-e.amount),0)}));
  return {cur:cfg.currency||'AUD',fyName:fs===1?`${fy} 年`:`${fy}–${String(fy+1).slice(2)} 財年`,month:tot(ops.filter(e=>e.date.startsWith(ym))),year:tot(ops.filter(e=>e.date>=ys&&e.date<=ye)),jars,due:(d.expenses||[]).filter(e=>e.status==='due').length};
}
function allLedgersSheet(){
  openSheet('全部帳本總覽','<div class="spin"></div>',async root=>{
    const box=root.querySelector('.spin');
    try{
      const rows=await Promise.all(LEDGERS.map(async l=>({l,s:ledgerSummary(l.id===LID?{cfg:S,expenses:S.expenses,moves:S.moves}:await B.ledgerSnapshot(l.id))})));
      const fm=(n,c,sign)=>{const [,sym,dp]=CUR[c]||CUR.AUD;return (n<0?'−':sign&&n>0?'+':'')+sym+Math.abs(n).toLocaleString('en-US',{minimumFractionDigits:dp,maximumFractionDigits:dp})};
      const one=new Set(rows.map(r=>r.s.cur)).size===1,c0=rows[0]?.s.cur;
      const add=k=>rows.reduce((t,r)=>({inc:t.inc+r.s[k].inc,out:t.out+r.s[k].out}),{inc:0,out:0});
      const line=(label,v,c)=>`<div class="row between small"><span class="muted">${label}</span><span class="num">收 ${fm(v.inc,c)}・支 ${fm(v.out,c)}・<b class="${esc(v.inc-v.out>=0?'pos':'')}">${fm(v.inc-v.out,c,true)}</b></span></div>`;
      box.outerHTML=`<div class="stack">
        ${one&&rows.length>1?`<div class="card pad stack" style="gap:6px"><b>合計（${rows.length} 本）</b>${line('本月',add('month'),c0)}${line(yearWord(),add('year'),c0)}<div class="row between small"><span class="muted">存錢罐合計</span><b class="num">${fm(rows.reduce((t,r)=>t+r.s.jars.reduce((a,j)=>a+j.bal,0),0),c0)}</b></div></div>`:''}
        ${rows.map(({l,s:x})=>`<div class="card pad stack" style="gap:6px"><div class="row between"><b>${esc(l.name)}</b>${l.id!==LID?`<button class="btn sm ghost" data-open="${esc(l.id)}">打開 ›</button>`:'<span class="pill acc">目前</span>'}</div>
          ${line('本月',x.month,x.cur)}${line(x.fyName,x.year,x.cur)}
          ${x.jars.map(j=>`<div class="row between small"><span>${ICON.jar.replace('<svg','<svg style="width:12px;height:12px;vertical-align:-1px;margin-right:4px"')}${esc(j.name)}</span><span class="num ${j.bal<0?'negc':''}">${fm(j.bal,x.cur)}</span></div>`).join('')}
          ${x.due?`<div class="tiny" style="color:var(--warn)">${x.due} 筆待繳</div>`:''}</div>`).join('')}
        <div class="hint">只能看，不能在這裡修改。收入和支出都不含「購置」類。${one?'':'帳本的貨幣不同，所以不加總。'}</div></div>`;
      root.querySelectorAll('[data-open]').forEach(b=>b.onclick=()=>{closeSheet();openLedger(b.dataset.open);go('home')});
    }catch(e){box.outerHTML=`<div class="empty">讀取失敗：${esc(e.code||e.message)}</div>`}
  });
}

/* ---------- first run: three short cards ---------- */
function onboarding(){
  const ios=isIOS()&&!isInstalled(),ed=canEdit();
  const cards=[
    ['記一筆','<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>',ed?'按畫面下方中間的 <b>＋</b>，輸入金額、選類別，按右上角「儲存」就好。<br><br>從存錢罐付的錢，「從哪裡扣」選那個罐子，罐子的餘額會自動扣掉。':'這本帳本是別人分享給你的，你可以看所有紀錄、圖表和收據，也可以匯出 Excel。'],
    ['看帳',ICON.pick,'<b>首頁</b>：本月和今年的收支、快到期的帳單。<br><b>收支</b>：所有紀錄、圖表和每月報表。<br><b>資金</b>：預算和存錢罐。'+(ed?'<br><br>首頁的帳單旁邊有「記下」，一按就能記這筆帳單。':'')],
    ['收通知',ICON.bell,(ios?'<b>iPhone 要先把比記本加入主畫面</b>：用 Safari 按「分享」→「加入主畫面」，之後從主畫面的圖示打開。<br><br>':'')+'到 <b>設定 → 偏好 → 推播通知</b> 開啟，可以選要提醒帳單、存錢罐、預算，或好幾天沒記帳時提醒你。'],
  ];
  let i=0;
  openSheet('歡迎使用比記本','<div class="onb" id="onb"></div>',root=>{
    const draw=()=>{const [t,ic,body]=cards[i];root.querySelector('#onb').innerHTML=`<div class="onbcard"><span class="dot big">${ic}</span><h3>${t}</h3><p>${body}</p></div>
      <div class="dots">${cards.map((_,k)=>`<i class="${esc(k===i?'on':'')}"></i>`).join('')}</div>
      <div class="row" style="gap:8px">${i?'<button class="btn ghost" id="onbp">上一步</button>':''}<button class="btn primary grow" id="onbn">${i<cards.length-1?'下一步':'開始使用'}</button></div>
      ${ios&&i===2?'<button class="btn sm ghost" id="onba" style="align-self:center">看加入主畫面的步驟</button>':''}`;
      root.querySelector('#onbn').onclick=()=>{if(i<cards.length-1){i++;draw()}else closeSheet()};
      const pv=root.querySelector('#onbp');if(pv)pv.onclick=()=>{i--;draw()};
      const a=root.querySelector('#onba');if(a)a.onclick=()=>a2hsSheet();};
    draw();
  });
  PREFS.onboarded=true;B.setPrefs(USER.uid,{onboarded:true});
}

/* ---------- push notifications (settings → 偏好) ---------- */
let PUSH=null, PUSH_OK=null; // saved settings for this person; whether this browser can receive pushes
const isIOS=()=>/iPhone|iPad|iPod/.test(navigator.userAgent)||(navigator.platform==='MacIntel'&&navigator.maxTouchPoints>1);
const isInstalled=()=>matchMedia('(display-mode: standalone)').matches||navigator.standalone===true;
/* ---------- App 鎖 (js/lock.js): passcode / Face ID on this device ---------- */
let BIO_OK=null;
const LOCK_AFTER=[[0,'立即'],[1,'1 分鐘'],[5,'5 分鐘'],[15,'15 分鐘'],[60,'1 小時']];
function lockCard(){
  if(BIO_OK===null)bioAvailable().then(ok=>{BIO_OK=ok;if(tab==='setup'&&setupTab==='prefs')renderSetup()});
  const c=lockCfg();
  if(!lockOn())return `<div class="card"><div class="srow"><span class="grow"><b>App 鎖</b><span class="tiny muted" style="display:block">打開比記本時要輸入密碼或畫圖形${BIO_OK?'，也可以用 Face ID／Touch ID':''}，只在這台裝置</span></span><button class="btn sm primary" data-act="lockset">設定</button></div></div>`;
  return `<div class="card"><div class="srow"><span class="grow"><b>App 鎖</b><span class="tiny muted" style="display:block">已開啟，只在這台裝置</span></span><button class="btn sm ghost" data-act="locknow">現在上鎖</button></div>
    <div class="srow"><span class="grow">解鎖方式<span class="tiny muted" style="display:block">${c.kind==='pattern'?'圖形':(c.len||4)+' 位數密碼'}</span></span><button class="btn sm ghost" data-act="lockset">改成密碼／圖形</button></div>
    <div class="srow"><span class="grow">離開多久後上鎖</span><select id="lkafter" style="width:auto">${LOCK_AFTER.map(([v,l])=>`<option value="${esc(v)}"${(c.after??1)===v?' selected':''}>${l}</option>`).join('')}</select></div>
    ${BIO_OK?`<div class="srow"><span class="grow">Face ID／Touch ID</span><div class="seg" id="lkbio"><button type="button" data-v="0" aria-pressed="${esc(!c.bio)}">關</button><button type="button" data-v="1" aria-pressed="${esc(!!c.bio)}">開</button></div></div>`:''}
    <div class="srow"><span class="grow"></span><button class="btn sm danger" data-act="lockoff">關閉 App 鎖</button></div></div>`;
}
function bindLock(){
  const a=document.getElementById('lkafter');if(a)a.onchange=()=>{setLockOpt({after:+a.value});toast('已更新')};
  document.querySelectorAll('#lkbio [data-v]').forEach(b=>b.onclick=async()=>{
    if(b.dataset.v==='1'){try{await bioRegister();toast('已開啟 Face ID／Touch ID')}catch(e){toast('沒有開啟：'+(e.name==='NotAllowedError'?'已取消':e.message))}}
    else{setLockOpt({bio:null});toast('已關閉 Face ID／Touch ID')}
    renderSetup()});
}
// ask for the new passcode or pattern twice (and the current one first when changing or turning it off)
function pinSheet(mode){
  const old=lockOn(),oldKind=lockKind();let kind=old?oldKind:'pin',len=lockCfg()?.len||4,step=old?'old':'new',first='';
  openSheet(mode==='off'?'關閉 App 鎖':old?'更改密碼／圖形':'設定 App 鎖',`<div class="lkset"><b id="pst"></b><div class="tiny muted" id="pstep"></div><div class="seg" id="plen"><button type="button" data-k="pin" data-l="4">4 位數</button><button type="button" data-k="pin" data-l="6">6 位數</button><button type="button" data-k="pattern">圖形</button></div><div id="phost"></div>
    <div class="hint">只存在這台裝置。忘記的話，登出再重新登入帳號就能重設，資料不會不見。</div></div>`,root=>{
    const $=q=>root.querySelector(q);
    const draw=(msg,bad)=>{
      const k=step==='old'?oldKind:kind,pat=k==='pattern';
      $('#pst').textContent=step==='old'?(pat?'畫出目前的圖形':'輸入目前的密碼'):step==='new'?(pat?'畫一個新圖形':'輸入新密碼'):(pat?'再畫一次':'再輸入一次');
      $('#plen').hidden=step!=='new';$('#pstep').textContent=step==='old'&&mode!=='off'?'確認後，下一步可以選 4 位數、6 位數或圖形':step==='new'?'選一種方式：':'';root.querySelectorAll('#plen button').forEach(b=>b.setAttribute('aria-pressed',b.dataset.k===kind&&(kind==='pattern'||+b.dataset.l===len)));
      const kp=lockPad($('#phost'),k,step==='old'?(lockCfg()?.len||4):len,async pin=>{
        if(step==='old'){if(!await checkPin(pin)){draw(pat?'圖形不對':'密碼不對',true);return}
          if(mode==='off'){clearLock();closeSheet();renderSetup();toast('已關閉 App 鎖');return}
          step='new';draw();return}
        if(step==='new'){first=pin;step='again';draw();return}
        if(pin!==first){step='new';draw(pat?'兩次不一樣，再畫一次':'兩次不一樣，再輸入一次',true);return}
        await setPin(pin);closeSheet();renderSetup();toast(old?'已更新':'已開啟 App 鎖');
      });
      if(msg)kp.msg(msg,bad);
    };
    root.querySelectorAll('#plen button').forEach(b=>b.onclick=()=>{kind=b.dataset.k;if(b.dataset.l)len=+b.dataset.l;draw()});
    draw();
  });
}
function pushCard(){
  if(PUSH===null||PUSH_OK===null){Promise.all([B.getPush(USER.uid),B.pushSupported()]).then(([p,ok])=>{PUSH=p;PUSH_OK=ok;if(tab==='setup'&&setupTab==='prefs')renderSetup()});
    return '<div class="card pad"><div class="spin"></div></div>'}
  const perm=typeof Notification!=='undefined'?Notification.permission:'unsupported',mine=B.thisDeviceToken(),onHere=perm==='granted'&&mine&&PUSH.tokens?.[mine];
  const devices=Object.keys(PUSH.tokens||{}).length;
  let state;
  if(!B.VAPID_KEY)state='<div class="small muted">推播通知還沒完成設定：需要在 Firebase 產生 Web Push 金鑰。</div>';
  else if(isIOS()&&!isInstalled())state='<div class="proto" style="text-align:left">iPhone 要先把 App 加到主畫面才能收通知：用 Safari 打開這個網站 → 按下方的「分享」→「加入主畫面」→ 從主畫面的 Biledger 圖示打開，再回到這裡開啟通知。（需要 iOS 16.4 以上）</div>';
  else if(!PUSH_OK)state='<div class="small muted">這個瀏覽器不支援推播通知。iPhone 請用 iOS 16.4 以上、從主畫面打開的 Biledger；電腦可以用 Chrome、Edge 或 Safari。</div>';
  else if(perm==='denied')state='<div class="proto" style="text-align:left">通知被關閉了。iPhone：設定 → 通知 → Biledger → 允許通知；電腦：在瀏覽器網址列旁的網站設定裡允許通知。</div>';
  else state=onHere?`<div class="row between"><span class="small" style="color:var(--accent);font-weight:600">這台裝置已開啟 ✓</span><span class="inline"><button class="btn sm ghost" data-act="pushtest">測試</button><button class="btn sm ghost" data-act="pushoff">關閉</button></span></div>`
    :`<button class="btn primary" data-act="pushon">在這台裝置開啟通知</button>`;
  const P={hour:9,types:{bills:true,jars:true},ledgers:{},...PUSH},types=P.types||{};
  const onoff=(k,on)=>`<div class="seg" style="margin-left:auto"><button type="button" data-pt="${esc(k)}" data-v="1" aria-pressed="${esc(on)}">提醒</button><button type="button" data-pt="${esc(k)}" data-v="0" aria-pressed="${esc(!on)}">不要</button></div>`;
  const logN=+types.log||0;
  const has=devices||onHere;
  const opts=`${has?`<div class="fgroup">
      <div class="f"><label for="phour">每天幾點提醒</label><select id="phour" data-title="每天幾點提醒">${[...Array(24)].map((_,h)=>`<option value="${esc(h)}"${+P.hour===h?' selected':''}>${pad(h)}:00</option>`).join('')}</select></div></div>`:''}
    <div class="label" style="margin-top:4px">要提醒什麼</div>
    <div class="fgroup">
      <div class="f"><label class="grow" style="width:auto">固定帳單快到期<span class="tiny muted" style="display:block">依每筆帳單的「提前幾天提醒」</span></label>${onoff('bills',types.bills!==false)}</div>
      <div class="f"><label class="grow" style="width:auto">待繳的紀錄<span class="tiny muted" style="display:block">標成「待繳」、截止日快到或已過</span></label>${onoff('due',(types.due??types.bills)!==false)}</div>
      <div class="f"><label class="grow" style="width:auto">存錢罐餘額不足<span class="tiny muted" style="display:block">低於每個罐子設定的提醒金額</span></label>${onoff('jars',types.jars!==false)}</div>
      <div class="f"><label class="grow" style="width:auto">預算快用完<span class="tiny muted" style="display:block">今年預算用到 90% 和超出時各提醒一次</span></label>${onoff('budget',types.budget!==false)}</div>
      <div class="f"><label class="grow" style="width:auto">每月備份提醒<span class="tiny muted" style="display:block">每月 1 號，超過 25 天沒備份時</span></label>${onoff('backup',types.backup!==false)}</div>
      <div class="f col"><label>記帳提醒<span class="tiny muted" style="display:block;font-weight:400">太久沒有新紀錄就提醒你記帳</span></label><div class="seg">${[[0,'不要'],[3,'3 天'],[7,'7 天'],[14,'14 天'],[30,'30 天']].map(([n,l])=>`<button type="button" data-plog="${esc(n)}" aria-pressed="${esc(logN===n)}">${l}</button>`).join('')}</div></div></div>
    <div class="fgroup"><div class="f"><label class="grow" style="width:auto">通知不顯示金額<span class="tiny muted" style="display:block">鎖定畫面只寫「有帳單快到期」，不顯示帳本、帳單名稱和金額</span></label><div class="seg" style="margin-left:auto"><button type="button" data-phide="1" aria-pressed="${esc(!!P.hideAmounts)}">開</button><button type="button" data-phide="0" aria-pressed="${esc(!P.hideAmounts)}">關</button></div></div></div>
    ${LEDGERS.length>1?`<div class="label" style="margin-top:4px">要提醒哪些帳本</div><div class="fgroup">${LEDGERS.map(l=>`<div class="f"><label class="ell" style="width:auto;flex:1">${esc(l.name)}</label><div class="seg"><button type="button" data-pl="${esc(l.id)}" data-v="1" aria-pressed="${esc(P.ledgers?.[l.id]!==false)}">包含</button><button type="button" data-pl="${esc(l.id)}" data-v="0" aria-pressed="${esc(P.ledgers?.[l.id]===false)}">不要</button></div></div>`).join('')}</div>`:''}
    <div class="hint">${has?`每天在這個時間（${esc(Intl.DateTimeFormat().resolvedOptions().timeZone||'')}）檢查一次，有需要提醒的事，每本帳本送一則通知。通知最多可能晚 15 分鐘左右。`:'還沒開啟推播的話，記帳提醒只會在打開 App 時顯示在首頁。'}${logN?`記帳提醒：超過 ${logN} 天沒有新紀錄時提醒，之後每 ${logN} 天再提醒一次。`:''}${devices>1?`目前有 ${devices} 台裝置會收到。`:''}</div>`;
  return `<div class="card pad stack" style="gap:10px"><b>推播通知</b>${state}${opts}</div>`;
}
function bindPush(){
  const save=patch=>{PUSH={...PUSH,...patch};B.setPush(USER.uid,patch).catch(fail);renderSetup()};
  const h=document.getElementById('phour');if(h)h.onchange=()=>save({hour:+h.value,tz:Intl.DateTimeFormat().resolvedOptions().timeZone});
  document.querySelectorAll('[data-pt]').forEach(b=>b.onclick=()=>save({types:{...(PUSH.types||{}),[b.dataset.pt]:b.dataset.v==='1'}}));
  document.querySelectorAll('[data-phide]').forEach(b=>b.onclick=()=>save({hideAmounts:b.dataset.phide==='1'}));
  document.querySelectorAll('[data-plog]').forEach(b=>b.onclick=()=>save({types:{...(PUSH.types||{}),log:+b.dataset.plog}}));
  document.querySelectorAll('[data-pl]').forEach(b=>b.onclick=()=>save({ledgers:{...(PUSH.ledgers||{}),[b.dataset.pl]:b.dataset.v==='1'}}));
}
async function pushOn(btn){
  if(btn)btn.disabled=true;
  try{
    // the permission prompt has to come straight from the tap
    const perm=await Notification.requestPermission();
    if(perm!=='granted'){toast('沒有允許通知');if(tab==='setup')renderSetup();return false}
    await B.enablePush(USER.uid,{hour:PUSH?.hour??9,tz:Intl.DateTimeFormat().resolvedOptions().timeZone,types:PUSH?.types||{bills:true,jars:true}});
    PUSH=await B.getPush(USER.uid);toast('已開啟通知');if(tab==='setup')renderSetup();return true;
  }catch(e){console.error(e);toast('開啟失敗：'+(e.code||e.message));if(btn)btn.disabled=false;return false}
}
// once the app is on the home screen, ask (once per device) whether to turn notifications on
async function maybeAskPush(){
  try{
    if(!USER||!isInstalled()||typeof Notification==='undefined'||Notification.permission!=='default'||LS.get('askpush'))return;
    if(document.querySelector('#sheetroot .scrim'))return; // something else is open; ask next time
    if(!(await B.pushSupported()))return;
    LS.set('askpush',TODAY);
    openSheet('要開啟通知嗎？',`<div class="stack" style="align-items:center;text-align:center;gap:12px">
      <span class="dot big">${ICON.bell}</span>
      <div class="small muted">比記本已經在主畫面了，可以收通知。開啟後會在這些時候提醒你：</div>
      <div class="small" style="text-align:left">・固定帳單快到期、待繳快截止<br>・存錢罐餘額不夠、預算快用完<br>・太久沒記帳、該備份了</div>
      <button class="btn primary" id="apon" style="width:100%">開啟通知</button><button class="btn ghost" id="apno" style="width:100%">先不要</button>
      <div class="tiny muted">只會問這一次。之後想開或想改提醒什麼，到「設定 → 偏好 → 推播通知」。</div></div>`,root=>{
      root.querySelector('#apon').onclick=async ev=>{if(await pushOn(ev.target))closeSheet()};
      root.querySelector('#apno').onclick=()=>closeSheet();
    });
  }catch(e){console.error(e)}
}
async function pushTest(){
  try{const reg=await navigator.serviceWorker.ready;await reg.showNotification('Biledger 測試通知',{body:'通知可以正常顯示。每天的提醒會在你設定的時間送出。',icon:'icons/icon-192.png',tag:'test'});toast('已送出測試通知')}
  catch(e){toast('測試失敗：'+e.message)}
}

/* ---------- sign-in gate ---------- */
const gate=document.getElementById('gate'), shell=document.getElementById('shell');
const GLOGO=`<div class="logo">${ICON.jar}</div>`;
const GICON={google:'<svg viewBox="0 0 24 24"><path fill="#4285F4" d="M22.5 12.3c0-.8-.1-1.5-.2-2.2H12v4.2h5.9a5 5 0 0 1-2.2 3.3v2.7h3.6c2-1.9 3.2-4.7 3.2-8z"/><path fill="#34A853" d="M12 23c3 0 5.5-1 7.3-2.7l-3.6-2.7c-1 .7-2.2 1.1-3.7 1.1-2.9 0-5.3-1.9-6.2-4.5H2.1v2.8A11 11 0 0 0 12 23z"/><path fill="#FBBC05" d="M5.8 14.2a6.6 6.6 0 0 1 0-4.3V7.1H2.1a11 11 0 0 0 0 9.9z"/><path fill="#EA4335" d="M12 5.4c1.6 0 3.1.6 4.2 1.7l3.2-3.2A11 11 0 0 0 2.1 7.1l3.7 2.8C6.7 7.3 9.1 5.4 12 5.4z"/></svg>',
  github:'<svg viewBox="0 0 24 24" fill="currentColor"><path d="M12 .5a11.5 11.5 0 0 0-3.6 22.4c.6.1.8-.3.8-.6v-2c-3.2.7-3.9-1.5-3.9-1.5-.5-1.3-1.3-1.7-1.3-1.7-1-.7.1-.7.1-.7 1.2.1 1.8 1.2 1.8 1.2 1 1.8 2.8 1.3 3.5 1 .1-.8.4-1.3.7-1.6-2.6-.3-5.3-1.3-5.3-5.7 0-1.3.5-2.3 1.2-3.1-.1-.3-.5-1.5.1-3.1 0 0 1-.3 3.2 1.2a11 11 0 0 1 5.8 0c2.2-1.5 3.2-1.2 3.2-1.2.6 1.6.2 2.8.1 3.1.7.8 1.2 1.8 1.2 3.1 0 4.4-2.7 5.4-5.3 5.7.4.4.8 1.1.8 2.2v3.3c0 .3.2.7.8.6A11.5 11.5 0 0 0 12 .5z"/></svg>'};
// a loading screen that is still there after 20 s gets an explanation and a 重試 button (no network, Firebase not answering…)
let gateT;
function showGate(html){gate.hidden=false;shell.hidden=true;closeSheet();gate.innerHTML=`<div class="card">${html}</div>`;clearTimeout(gateT);
  if(gate.querySelector('.spin'))gateT=setTimeout(()=>{if(gate.hidden||!gate.querySelector('.spin')||gate.querySelector('#gretry'))return;
    gate.querySelector('.card').insertAdjacentHTML('beforeend','<div class="small muted">載入得比平常久，可能是網路不穩或連不到雲端。</div><button class="btn primary" id="gretry">重試</button>');
    gate.querySelector('#gretry').onclick=()=>location.reload()},20000)}
function showLogin(err){
  const keep=gate.querySelector('#lem')?.value||'';
  showGate(`${GLOGO}<h1>Biledger <span style="font-weight:500;color:var(--muted)">比記本</span></h1><div class="small muted">記帳、管理資產和存錢罐，還會提醒你繳費。資料存在雲端，手機、平板、電腦都能用。</div>
    ${err?`<div class="${esc(err.ok?'proto':'err')}">${esc(err.ok?err.ok:err)}</div>`:''}
    <button class="btn ghost" data-login="google">${GICON.google}用 Google 登入</button>
    <button class="btn ghost" data-login="github">${GICON.github}用 GitHub 登入</button>
    <div class="row tiny faint" style="gap:10px"><span class="grow" style="border-top:1px solid var(--line)"></span>或用 Email<span class="grow" style="border-top:1px solid var(--line)"></span></div>
    <form id="lform" class="stack" style="gap:8px">
      <input class="search" id="lem" type="email" autocomplete="email" placeholder="Email" value="${esc(keep)}">
      <input class="search" id="lpw" type="password" autocomplete="current-password" placeholder="密碼">
      <button class="btn primary" type="submit">登入</button>
      <div class="row between"><button type="button" class="btn sm ghost" id="lnew">建立新帳號</button><button type="button" class="btn sm ghost" id="lforgot">忘記密碼</button></div>
    </form>`);
  gate.querySelectorAll('[data-login]').forEach(b=>b.onclick=async()=>{b.disabled=true;try{await B.login(b.dataset.login)}catch(e){showLogin(e.message)}});
  const em=gate.querySelector('#lem'), pw=gate.querySelector('#lpw');
  const go2=async create=>{if(!em.value.trim()){showLogin('請輸入 Email');return}gate.querySelectorAll('button').forEach(b=>b.disabled=true);
    try{await B.emailLogin(em.value,pw.value,create)}catch(e){showLogin(e.message)}};
  gate.querySelector('#lform').onsubmit=ev=>{ev.preventDefault();go2(false)};
  gate.querySelector('#lnew').onclick=()=>{if(pw.value.length<6){showLogin('建立新帳號：請輸入 Email，並設定至少 6 個字的密碼');return}go2(true)};
  gate.querySelector('#lforgot').onclick=async()=>{if(!em.value.trim()){showLogin('請先輸入 Email，再按「忘記密碼」');return}
    try{await B.resetPassword(em.value);showLogin({ok:`已寄出重設密碼的信到 ${em.value.trim()}，請到信箱收信（也看一下垃圾信件匣）。`})}catch(e){showLogin(e.message)}};
}
const WST={kind:'personal',region:guessRegion()};
function showWelcome(){
  const unverified=USER?.email&&!USER.emailVerified;
  showGate(`${GLOGO}<h1>歡迎</h1>
    ${INVITES.length?`<div class="small muted">有人分享帳本給你：</div>${INVITES.map(l=>{const r=l.invites?.[B.emailKey(USER.email)];return `<button class="btn primary" data-accept="${esc(l.id)}" data-role="${esc(r)}">加入「${esc(l.name)}」（${ROLE_LABEL[r]}）</button>`}).join('')}<div class="tiny faint">或是建立你自己的帳本：</div>`
      :`<div class="small muted">先建立第一本帳本。可以匯入之前匯出的 Excel，或從空白開始。${unverified?'如果有人用 Email 分享帳本給你，要先驗證 Email 才看得到。':''}</div>`}
    <input class="search" id="gname" type="text" value="我的帳本" aria-label="帳本名稱">
    <div class="stack tplbox" id="gtpl">${tplPickerHTML(WST)}</div>
    <label class="btn primary"><input type="file" id="gimp" accept=".xlsx" hidden>匯入 Excel</label><div id="gwrap"></div>
    <button class="btn ghost" id="gblank">從空白開始</button>
    ${unverified?`<div class="proto" style="text-align:left">驗證信已經寄到 ${esc(USER.email)}（也看一下垃圾信件匣）。點信裡的連結後，按下面的「我已經驗證了」。<div class="inline" style="margin-top:8px"><button class="btn sm" id="gvdone">我已經驗證了</button><button class="btn sm ghost" id="gverify">再寄一次</button></div></div>`:''}<button class="btn sm ghost" id="gout">登出</button>`);
  const $=q=>gate.querySelector(q);bindTplPicker($('#gtpl'),WST);
  const name=()=>$('#gname').value.trim()||'我的帳本';
  $('#gimp').onchange=ev=>{const f=ev.target.files[0];if(f)importFlow(f,$('#gwrap'),name())};
  $('#gblank').onclick=async ev=>{ev.target.disabled=true;try{const id=await B.createLedger(name(),clean(templateConfig(WST.kind,WST.region)));openLedger(id,'owner')}catch(e){ev.target.disabled=false;toast('沒有成功：'+(e.code||e.message))}};
  gate.querySelectorAll('[data-accept]').forEach(b=>b.onclick=async()=>{b.disabled=true;try{await B.acceptInvite(b.dataset.accept,b.dataset.role);openLedger(b.dataset.accept,b.dataset.role)}catch(e){b.disabled=false;toast('沒有成功：'+(e.code||e.message))}});
  if($('#gverify'))$('#gverify').onclick=async()=>{try{await B.sendVerify();toast(`已寄驗證信到 ${USER.email}`)}catch(e){toast(e.message)}};
  if($('#gvdone'))$('#gvdone').onclick=async()=>{const u=await B.refreshUser();if(u.emailVerified)location.reload();else toast('還沒有驗證，請點信裡的連結')};
  $('#gout').onclick=()=>B.logout();
}
// a ledger with no settings yet (just created by someone else, or cleared)
function showEmptyLedger(){
  if(/公司|生意|商行|農場|工作室|pty|ltd|inc\b|llc|company|farm|business/i.test(LEDGER?.name||''))WST.kind='company';
  if(!canEdit()){showGate(`${GLOGO}<h1>${esc(LEDGER?.name||'帳本')}</h1><div class="small muted">這本帳本目前是空的。</div>${LEDGERS.length>1?'<button class="btn ghost" id="gsw">切換帳本</button>':''}<button class="btn sm ghost" id="gout">登出</button>`);}
  else showGate(`${GLOGO}<h1>${esc(LEDGER?.name||'帳本')}</h1><div class="small muted">這本帳本是空的。可以匯入之前匯出的 Excel，或從空白開始。</div>
    <label class="btn primary"><input type="file" id="gimp" accept=".xlsx" hidden>匯入 Excel</label><div id="gwrap"></div>
    <div class="stack tplbox" id="gtpl"><div class="small muted" style="text-align:left">或從空白開始，先選要用哪一種類別：</div>${tplPickerHTML(WST)}</div>
    <button class="btn ghost" id="gblank">從空白開始</button>${LEDGERS.length>1?'<button class="btn ghost" id="gsw">切換帳本</button>':''}<button class="btn sm ghost" id="gout">登出</button>`);
  const $=q=>gate.querySelector(q);
  if($('#gimp'))$('#gimp').onchange=ev=>{const f=ev.target.files[0];if(f)importFlow(f,$('#gwrap'))};
  if($('#gtpl'))bindTplPicker($('#gtpl'),WST);
  if($('#gblank'))$('#gblank').onclick=()=>B.saveConfig(clean(templateConfig(WST.kind,WST.region))).catch(e=>toast(e.message));
  if($('#gsw'))$('#gsw').onclick=()=>{const o=LEDGERS.find(l=>l.id!==LID);if(o)openLedger(o.id)};
  $('#gout').onclick=()=>B.logout();
}
function rulesError(e){
  showGate(`<div class="err">讀不到資料（${esc(e.code||e.message)}）。<br>如果你剛更新 App，請到 Firebase 主控台 → Firestore Database → 規則，貼上最新的安全規則後按「發布」。</div><button class="btn ghost" onclick="location.reload()">重新整理</button><button class="btn sm ghost" id="gout">登出</button>`);
  gate.querySelector('#gout').onclick=()=>B.logout();
}
let unsub=null, booted=false, renderT, got={}, migrating=false;
function tryMigrate(){
  if(migrating||!canEdit()||!got.cfg||!got.exp||!got.mov||S.v>=3)return;
  migrating=true;const {cfg,expenses}=migrateV2(S);
  B.replaceAll(clean(cfg),clean(expenses),clean(S.moves),{trash:clean(S.trash||[]),movesTrash:clean(S.movesTrash||[]),comments:clean(S.comments||[])}).then(()=>toast('已更新成新版的類別和付款方式')).catch(fail).finally(()=>{migrating=false});
}
// re-draw after cloud updates, but never while a field on the page is being edited
function scheduleRender(){clearTimeout(renderT);renderT=setTimeout(()=>{if(!booted)return;const a=document.activeElement;
  if(a&&main.contains(a)&&/^(INPUT|SELECT|TEXTAREA)$/.test(a.tagName)&&a.id!=='q'){a.addEventListener('blur',scheduleRender,{once:true});return}rerender();syncBudgetCache()},60)}
function startApp(){gate.hidden=true;shell.hidden=false;if(!booted){booted=true;go(location.hash.slice(1)||'home');if(!PREFS.onboarded&&USER)setTimeout(onboarding,400);else setTimeout(maybeAskPush,900)}else rerender()}
// keep this year's budget total in the settings so the reminder job can tell when 90% / 100% is reached
function syncBudgetCache(){
  if(!canEdit()||!got.cfg||!got.exp||!got.mov||!S.bills.length)return;
  const m=budgetModel(),t=Math.round(m.budget),c=S.budget?.cur;
  if(t>0&&(!c||c.fy!==m.fy||Math.abs(c.total-t)>=1)){S.budget={...defaultConfig().budget,...(S.budget||{}),cur:{fy:m.fy,total:t}};saveCfg()}
}
// automated tests read the calculations directly
// automated tests (tests/) reach the money logic through this; nothing here runs for normal use
if(window.__BILEDGER_TEST__)window.__bl={forecastFor,budgetModel,savingsPlan,occurrences,monthReport,reportText,state:()=>S,
  jarBalance,jarLedger,paid,paidAll,net,sum,nextDue,billHist,bankDate,bankRows,realDate,addMonths,rbGot,rbLeft,today:()=>TODAY,flushCfg,saveCfg,openLedger};
let unsubL=null;
function openLedger(id,roleHint){
  flushCfg().catch(fail); // a settings change still waiting goes to the ledger it was made in (B still points there)
  unsub?.();unsub=null;LID=id;
  if(USER){PREFS.last=id;B.setPrefs(USER.uid,{last:id})}
  S={...defaultConfig(),expenses:[],moves:[],icons:[],comments:[],trash:[],movesTrash:[]};got={cfg:false,exp:false,mov:false};curJar=null;
  F.asset='all';F.cat='all';F.src='all';F.sel.clear();C.asset='all';C.cat='all';C.picks={sub:[],cat:[],asset:[]};
  LEDGER=LEDGERS.find(l=>l.id===id)||null;ROLE=LEDGER?.members?.[USER?.uid]||roleHint||'viewer';applyRole();
  if(!booted)showGate('<div class="spin"></div><div class="small muted">讀取資料中…</div>');
  unsub=B.subscribe(id,{
    onLedger:l=>{if(!l||l.id!==LID)return;LEDGER=l;ROLE=l.members?.[USER.uid]||'viewer';applyRole();scheduleRender()},
    onConfig:(cfg,fromCache,e)=>{
      if(e){rulesError(e);return}
      if(!cfg){if(!fromCache){booted=false;showEmptyLedger()}return}
      if(cfgDirty)return;
      got.cfg=true;Object.assign(S,defaultConfig(),cfg);S.v=cfg.v||2;
      if(S.v===3&&canEdit()){if(!S.cats.some(c=>c.kind==='in'))S.cats.push(clean(defaultConfig().cats.find(c=>c.kind==='in')));S.v=4;saveCfg()}
      if(!jarOf(curJar))curJar=S.jars[0]?.id||null;
      startApp();tryMigrate();
    },
    // deleted records stay in the cloud for 30 days (最近刪除) with a `deleted` time
    onExpenses:list=>{S.expenses=list.filter(e=>!e.deleted);S.trash=list.filter(e=>e.deleted);got.exp=true;tryMigrate();purgeTrash();scheduleRender()},
    onMoves:list=>{S.moves=list.filter(m=>!m.deleted);S.movesTrash=list.filter(m=>m.deleted);got.mov=true;tryMigrate();purgeTrash();scheduleRender()},
    onIcons:list=>{S.icons=list;syncMyIcons();scheduleRender()},
    onComments:list=>{S.comments=list;refreshThreads();scheduleRender()},
    onSync:(ok)=>{SYNCED=ok;if(tab==='home'&&booted){const el=document.querySelector('.top .sub');if(el)el.innerHTML=syncLabel()}},
  });
}
B.onUser(async(user,err)=>{
  if(err){showLogin(err.message);return}
  unsub?.();unsub=null;unsubL?.();unsubL=null;USER=user;booted=false;LID=null;LEDGERS=[];INVITES=[];PUSH=null;PUSH_OK=null;
  if(!user){showLogin();return}
  showGate('<div class="spin"></div><div class="small muted">讀取資料中…</div>');
  PREFS=await B.getPrefs(user.uid);if(PREFS.font)applyFont(PREFS.font);
  B.myIcons(user.uid).then(l=>{MYICONS=l;syncMyIcons();scheduleRender()}).catch(()=>{});
  B.getPush(user.uid).then(p=>{if(USER===user&&PUSH===null){PUSH=p;scheduleRender()}}).catch(()=>{});
  let first=true;
  unsubL=B.watchLedgers(user,async(res,e)=>{
    if(e){rulesError(e);return}
    LEDGERS=res.mine.sort((a,b)=>(a.created||0)-(b.created||0));INVITES=res.invites;
    const cur=LEDGERS.find(l=>l.id===LID);if(cur){LEDGER=cur;ROLE=cur.members?.[user.uid]||'viewer';applyRole()}
    if(first){first=false;
      if(!LEDGERS.length){
        // accounts from before ledgers existed: move their data into a ledger called 房車帳本
        const legacy=await B.legacyData(user.uid).catch(()=>null);
        if(legacy){showGate('<div class="spin"></div><div class="small muted">正在把你的資料搬進「房車帳本」…</div>');
          try{const id=await B.moveLegacy(user.uid,'房車帳本',legacy);openLedger(id,'owner')}catch(err2){rulesError(err2)}return}
        showWelcome();return;
      }
      const deep=new URLSearchParams(location.search).get('ledger');if(deep)try{history.replaceState(null,'',location.pathname+location.hash)}catch(e){}
      openLedger((LEDGERS.find(l=>l.id===deep)||LEDGERS.find(l=>l.id===PREFS.last)||LEDGERS[0]).id);return;
    }
    if(LID&&!cur){if(LEDGERS.length){openLedger(LEDGERS[0].id);go('home')}else{LID=null;booted=false;unsub?.();showWelcome()}}
    else if(!LID&&!LEDGERS.length&&!gate.hidden)showWelcome();
    else if(booted)scheduleRender();
  });
});
window.addEventListener('online',()=>{OFFLINE=false;scheduleRender()});
window.addEventListener('offline',()=>{OFFLINE=true;scheduleRender()});
OFFLINE=!navigator.onLine;
if('serviceWorker' in navigator&&location.protocol==='https:')navigator.serviceWorker.register('sw.js').catch(()=>{});
// "today" is worked out again when the app comes back to the front (or a minute passes) on a new day,
// and settings still waiting to be written are sent when the app goes to the background
function refreshToday(){const t=iso(new Date());if(t!==TODAY){TODAY=t;if(booted)rerender()}}
document.addEventListener('visibilitychange',()=>{if(document.hidden)flushCfg().catch(()=>{});else refreshToday()});
window.addEventListener('pagehide',()=>{flushCfg().catch(()=>{})});
window.addEventListener('focus',refreshToday);setInterval(refreshToday,60000);
window.__appStarted=true; // index.html shows an error instead of 載入中… if this line is never reached
