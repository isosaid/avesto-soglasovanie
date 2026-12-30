/* Бюджети сармоягузорӣ — клиентская часть.
   Данные: Google Sheets через веб-приложение Apps Script (см. config.js).
   Разработано Отделом автоматизации холдинга ООО «Авесто Групп» */
(function () {
"use strict";

var CFG = window.AVESTO_CONFIG || {};
var API = String(CFG.API_URL || "").trim();
var SHEET = String(CFG.SHEET_ID || "").trim();
/* три режима: полный (есть API), только чтение таблицы (есть SHEET_ID),
   автономный (нет ни того, ни другого — данные в этом браузере) */
var READONLY = !API && !!SHEET;
var OFFLINE = !API && !SHEET;

/* ─── юрлица и проекты холдинга: выбор организации в заявке и фильтр списка ─── */
var COMPANIES = [
  'ООО "Филиззот"',
  'ОАО "Азот"',
  'ООО "КМ Муосир"',
  'ООО "Авесто Групп"',
  "NERU",
  'ООО "Мармари"',
  'ООО "Арвис"',
  'ОАО "Гулистони Душанбе"',
  'ООО "Комбинати орди Душанбе"',
  'ТСРЦ "Сиёма Молл"',
  'ООО "Нет Солюшенс"',
  'ООО "Артел Авесто Электроникс"',
  'ООО "Душанбе Сити Банк"',
  'ПП "Сиёма"',
  'ООО "Акиа Авесто Автоматив Индастри"',
  'ООО МДО "Доро Молия"',
  'ООО "Таком"',
  'ООО "Олуча Авто"',
  'Проект "Сити Кард"',
  'ООО "Джура-такси"',
  'ООО "Композит Т.А."',
  'Проект "Сити Лайн"',
  'ООО "Чилтан"',
  "IMEI",
  'ООО "ДС Маркет"',
  'ООО МДО "Пайванд Групп"',
  'ООО "Строй-центр"',
  'ООО "Тоджик-мобайл"',
  'ООО "Осие Кемикал"',
  'ООО "Форум Душанбе"',
  'ООО "Асим"',
  'ЗАО "Душанбе Сити Банк" Кубодиён',
  "IT Park",
  "Барки Точик (проект)",
  'ООО "Зарфон"',
  "Центр управления платежами",
  "Служба связи",
  "Яккитория, HUA",
  'ООО "Баракат 2013"',
  'ООО "Сити Сервис ЛТД"'
];
/* Одна и та же организация пишется по-разному: ҶДММ «Мармарӣ» и ООО "Мармари".
   Для сравнения отбрасываем форму собственности, кавычки и таджикские буквы. */
var COMP_FORMS={"ҷдмм":1,"чдмм":1,"ооо":1,"оао":1,"зао":1,"пп":1,"тсрц":1,"мдо":1,"проект":1};
function compKey(name){
  var s=String(name||"").toLowerCase()
    .replace(/ӣ/g,"и").replace(/ҳ/g,"х").replace(/қ/g,"к")
    .replace(/ғ/g,"г").replace(/ҷ/g,"ч").replace(/ӯ/g,"у")
    .replace(/[^a-zа-яё0-9]+/g," ").trim();
  // слова вроде «ООО», «ҶДММ», «проект» отбрасываем: граница слова \b
  // с кириллицей не работает, поэтому разбираем по словам, а не регуляркой
  return s.split(" ").filter(function(w){
    return w && !COMP_FORMS[w];
  }).join(" ");
}
function sameCompany(a,b){ return compKey(a)===compKey(b); }

/* Выпадающий список организаций; если в заявке стоит название не из списка
   (старые записи, импорт из Excel) — добавляем его первым, чтобы не потерять. */
function companyOptions(cur){
  var list=COMPANIES.slice();
  var v=String(cur||"").trim(), has=false;
  for(var i=0;i<list.length;i++) if(sameCompany(list[i],v))has=true;
  if(v&&!has)list.unshift(v);
  return list.map(function(c){
    return '<option value="'+esc(c)+'"'+(sameCompany(c,v)?" selected":"")+">"+esc(c)+"</option>";
  }).join("");
}

/* ─── статьи инвестиционного бюджета (лист «КОД» из буҷети 2026) ─── */
var DEFAULT_CODES = [
  {code:"1000", name:"Хароҷотҳои сохтмонӣ:",            ru:"Строительные расходы", group:true},
  {code:"1010", name:"Хариди масолеҳи сохтмонӣ",        ru:"Закуп стройматериалов", parent:"1000"},
  {code:"1020", name:"Ҳаққи кори кормандони сохтмон",   ru:"Оплата труда строителей", parent:"1000"},
  {code:"2000", name:"Воситаҳои асосӣ:",                ru:"Основные средства", group:true},
  {code:"2010", name:"Таҷҳизот (оборудование)",         ru:"Оборудование", parent:"2000"},
  {code:"2020", name:"Техника ва лавозимот",            ru:"Техника и принадлежности", parent:"2000"},
  {code:"3000", name:"Хароҷоти пеш аз лоиҳавӣ",         ru:"Предпроектные расходы"},
  {code:"4000", name:"Дигар хароҷотҳо",                 ru:"Прочие расходы"}
];
/* «1000» в таблице холдинга пишется как «1 000» */
/* Рабочий справочник: из листа «Моддаҳо», а пока он пуст — исходные восемь
   статей. Группой считается статья, у которой есть подстатьи. */
var BUDGET_CODES = normCodes(DEFAULT_CODES);
function normCodes(list){
  var out=list.map(function(c){
    return {code:String(c.code),name:c.name||"",ru:c.ru||"",parent:c.parent?String(c.parent):""};
  });
  out.forEach(function(c){
    c.group=out.some(function(k){return k.parent===c.code;});
    if(!c.parent)delete c.parent;
  });
  return out;
}
function codeLabel(code){
  var c=String(code||"");
  return c.length===4?c.slice(0,1)+" "+c.slice(1):c;
}
function childrenOf(code){
  return BUDGET_CODES.filter(function(c){return c.parent===String(code);});
}
var MONTHS_TJ = ["Январ","Феврал","Март","Апрел","Май","Июн","Июл","Август","Сентябр","Октябр","Ноябр","Декабр"];
function codeName(code){
  for(var i=0;i<BUDGET_CODES.length;i++)if(BUDGET_CODES[i].code===String(code))return BUDGET_CODES[i].name;
  return "";
}

/* ─── цеха (подразделения) — из реестра «Мархилаи-2», графа «Цех (Подразделение)» ─── */
var DEFAULT_CEHS = [
  "Выращивание бройлеров — 12 птичников",
  "Ремонтный молодняк родительского стада",
  "Родительское стадо",
  "Инкубаторий",
  "Убойный цех",
  "Холодильные камеры 2000 тн",
  "Отдел продаж",
  "Комбикормовый завод",
  "Административное здание и организационные расходы"
];
var CEHS = DEFAULT_CEHS.slice();
function cehOptions(cur,emptyLabel){
  var v=String(cur||"");
  var list=CEHS.slice();
  if(v&&list.indexOf(v)<0)list.unshift(v);   // старое значение не теряем
  return '<option value="">'+esc(emptyLabel||"— бе сех · без цеха —")+"</option>"+
    list.map(function(c){return '<option value="'+esc(c)+'"'+(c===v?" selected":"")+">"+esc(c)+"</option>";}).join("");
}

/* ─── маршрут по умолчанию (пока справочник не пришёл с сервера) ─── */
var DEFAULT_SIGNERS = [
  {key:"branch",    posTj:"Муовини директори генералӣ оид ба самти паррандапарварӣ ҶДММ «Мармарӣ»", posRu:"Зам. ген. директора по птицеводству", name:"Ҳакимов З.", order:1},
  {key:"finance",   posTj:"Муовини директори генералӣ оиди молияи ҶДММ «Мармарӣ»", posRu:"Зам. ген. директора по финансам", name:"Ибодов Д.М.", order:2},
  {key:"chiefacc",  posTj:"Сармуҳосиби ҶДММ «Мармарӣ»", posRu:"Главный бухгалтер", name:"Зоиров С.А.", order:3},
  {key:"initiator", posTj:"Директори генералии ҶДММ «Мармарӣ»", posRu:"Ген. директор предприятия-заявителя", name:"Турсунов А.Г.", order:4},
  {key:"holding",   posTj:"Директори генералӣ ҶДММ «Авесто Гуруҳ»", posRu:"Ген. директор холдинга — утверждение", name:"Муҳамад Мирзо", order:5}
];
/* Порядок подписей на бумажном бланке — как в исходном Excel */
var SHEET_ORDER = ["holding","initiator","chiefacc","finance","branch"];

var STATUS = {
  draft:    {ru:"Лоиҳа · черновик", short:"Лоиҳа", cls:"draft"},
  review:   {ru:"Дар мувофиқа · на согласовании", short:"Дар мувофиқа", cls:"review"},
  approved: {ru:"Тасдиқшуда · утверждена", short:"Тасдиқшуда", cls:"approved"},
  rejected: {ru:"Радшуда · отклонена", short:"Радшуда", cls:"rejected"},
  paid:     {ru:"Пардохтшуда · оплачена", short:"Пардохтшуда", cls:"paid"}
};

/* ═══ таджикские числительные и даты ═══ */
var U=["","як","ду","се","чор","панҷ","шаш","ҳафт","ҳашт","нӯҳ"];
var TEEN=["даҳ","ёздаҳ","дувоздаҳ","сенздаҳ","чордаҳ","понздаҳ","шонздаҳ","ҳабдаҳ","ҳаждаҳ","нуздаҳ"];
var TENS=["","","бист","сӣ","чил","панҷоҳ","шаст","ҳафтод","ҳаштод","навад"];
var HUND=["","сад","дусад","сесад","чорсад","панҷсад","шашсад","ҳафтсад","ҳаштсад","нӯҳсад"];
var SCALE=["","ҳазор","миллион","миллиард"];
function joinU(parts){
  var a=parts.filter(Boolean);
  return a.map(function(p,i){return i<a.length-1?p+"у":p;}).join(" ");
}
function under1000(n){
  var p=[];
  if(n>=100){p.push(HUND[Math.floor(n/100)]);n%=100;}
  if(n>=20){p.push(TENS[Math.floor(n/10)]);n%=10;}
  else if(n>=10){p.push(TEEN[n-10]);n=0;}
  if(n>0)p.push(U[n]);
  return joinU(p);
}
function tjWords(n){
  n=Math.floor(Math.abs(Number(n)||0));
  if(n===0)return "сифр";
  var g=[],s=0;
  while(n>0&&s<4){g.unshift({v:n%1000,s:s});n=Math.floor(n/1000);s++;}
  return joinU(g.filter(function(x){return x.v>0;}).map(function(x){
    return under1000(x.v)+(SCALE[x.s]?" "+SCALE[x.s]:"");
  }));
}
var MON_TJ=["Январи","Феврали","Марти","Апрели","Майи","Июни","Июли","Августи","Сентябри","Октябри","Ноябри","Декабри"];
function dTj(iso){
  if(!iso)return "—";
  var d=new Date(iso); if(isNaN(d))return "—";
  return "«"+String(d.getDate()).padStart(2,"0")+"» "+MON_TJ[d.getMonth()]+" "+d.getFullYear()+"с";
}
function dRu(iso){
  if(!iso)return "—";
  var d=new Date(iso); if(isNaN(d))return "—";
  return String(d.getDate()).padStart(2,"0")+"."+String(d.getMonth()+1).padStart(2,"0")+"."+d.getFullYear();
}
function dStamp(iso){
  if(!iso)return "";
  var d=new Date(iso); if(isNaN(d))return "";
  return dRu(iso)+" "+String(d.getHours()).padStart(2,"0")+":"+String(d.getMinutes()).padStart(2,"0");
}
function nf(v,dec){
  var n=Number(v)||0;
  return n.toLocaleString("ru-RU",{minimumFractionDigits:dec||0,maximumFractionDigits:dec===undefined?2:dec});
}
function money(v,cur){return nf(v,2)+(cur?" "+cur:"");}
function esc(s){return String(s==null?"":s).replace(/[&<>"']/g,function(c){
  return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c];});}

/* ═══ расчёты ═══ */
function reqTotalCur(r){return (r.items||[]).reduce(function(s,i){return s+(Number(i.qty)||0)*(Number(i.price)||0);},0);}
function reqTotalTjs(r){return reqTotalCur(r)*(Number(r.rate)||0);}
function paidSum(c){return (c.payments||[]).reduce(function(s,p){return s+(Number(p.amount)||0);},0);}
/* Эквивалент в сомони берём по курсу самой оплаты, а не по курсу заявки:
   курс выделения и курс платежа различаются, иначе итог расходится с реестром. */
function paidTjs(c){
  return (c.payments||[]).reduce(function(s,p){
    var t=Number(p.tjs)||0;
    return s+(t||(Number(p.amount)||0)*(Number(p.rate)||Number(c.rate)||0));
  },0);
}
function balance(c){return (Number(c.invoice)||0)-paidSum(c);}
/* Порядок виз свободный: первые четверо подписывают когда угодно,
   ген. директор холдинга утверждает последним — только после остальных. */
function finalKey(){return S.signers.length?S.signers[S.signers.length-1].key:null;}
/* сколько виз уже стоит на заявке */
function visaCount(r){
  var n=0,ap=(r&&r.approvals)||{};
  for(var k in ap) if(ap[k]&&ap[k].decision==="approved")n++;
  return n;
}
function signed(r,key){var v=(r.approvals||{})[key];return !!(v&&v.decision==="approved");}
function allSigned(r){
  if(!S.signers.length)return false;
  for(var i=0;i<S.signers.length;i++) if(!signed(r,S.signers[i].key))return false;
  return true;
}
function othersSigned(r){
  var fk=finalKey();
  for(var i=0;i<S.signers.length;i++){
    var k=S.signers[i].key;
    if(k!==fk&&!signed(r,k))return false;
  }
  return true;
}
function pendingNames(r,skipFinal){
  var fk=finalKey(),out=[];
  for(var i=0;i<S.signers.length;i++){
    var p=S.signers[i];
    if(skipFinal&&p.key===fk)continue;
    if(!signed(r,p.key))out.push(p.name);
  }
  return out;
}
function canSign(r,key){
  if(!key||key==="observer")return false;
  if(derivedStatus(r)!=="review")return false;
  if(signed(r,key))return false;
  if(!signerBy(key))return false;
  if(key===finalKey())return othersSigned(r);
  return true;
}
function derivedStatus(r){
  var a=r.approvals||{},keys=Object.keys(a);
  for(var i=0;i<keys.length;i++) if(a[keys[i]]&&a[keys[i]].decision==="rejected")return "rejected";
  if(r.paidAt)return "paid";
  if(allSigned(r))return "approved";
  return r.submittedAt?"review":"draft";
}
function signerBy(key){
  for(var i=0;i<S.signers.length;i++) if(S.signers[i].key===key)return S.signers[i];
  return null;
}

/* ═══ состояние ═══ */
var S={
  tab:"budget", filter:"all",
  contracts:[], requests:[], budget:[], protocols:[], signers:DEFAULT_SIGNERS.slice(),
  bYear:new Date().getFullYear(),
  ceh:"all", dFrom:"", dTo:"",
  selReq:null, selCon:null, sheetFor:null,
  q:"", cur:"all", rest:"all", comp:"all", conMode:"cards",
  session:null, me:null, busy:false, loaded:false, error:null, gateErr:null
};
function lsGet(k){try{return localStorage.getItem(k);}catch(e){return null;}}
function lsSet(k,v){try{localStorage.setItem(k,v);}catch(e){}}
function ssGet(k){try{return sessionStorage.getItem(k);}catch(e){return null;}}
function ssSet(k,v){try{sessionStorage.setItem(k,v);}catch(e){}}

/* ═══ транспорт ═══
   POST отправляется с Content-Type: text/plain намеренно: это «простой»
   запрос, браузер не шлёт предварительный OPTIONS, который Apps Script
   не умеет обрабатывать. Тело при этом остаётся JSON. */
function apiGet(){
  return fetch(API+"?t="+Date.now(),{method:"GET"})
    .then(function(r){return r.json();})
    .then(function(j){ if(!j.ok)throw new Error(j.error||"Хатогии сервер"); return j.data; });
}
function apiPost(action,payload){
  if(S.session&&S.session.token&&action!=="login")payload=Object.assign({token:S.session.token},payload);
  return fetch(API,{
    method:"POST",
    headers:{"Content-Type":"text/plain;charset=utf-8"},
    body:JSON.stringify({action:action,payload:payload})
  }).then(function(r){return r.json();})
    .then(function(j){ if(!j.ok)throw new Error(j.error||"Хатогии сервер"); return j; });
}

/* автономный режим — данные в этом браузере */
function localLoad(){
  try{
    var raw=lsGet("avesto.soglasovanie.data");
    if(raw){var d=JSON.parse(raw);S.contracts=d.contracts||[];S.requests=d.requests||[];S.budget=d.budget||[];
      if(d.codes&&d.codes.length)BUDGET_CODES=normCodes(d.codes);
      if(d.cehs&&d.cehs.length)CEHS=d.cehs;}
  }catch(e){}
}
function localSave(){
  try{lsSet("avesto.soglasovanie.data",
    JSON.stringify({contracts:S.contracts,requests:S.requests,budget:S.budget,codes:BUDGET_CODES,cehs:CEHS}));}catch(e){}
}

/* Какая версия Code.gs нужна этому сайту. 3 — перенос и цепочки кодов статей. */
var NEED_SERVER=8;   // 7 — блоки «Иловагӣ», 8 — № т/р заявок
var NEED_SERVER_OLD=6;   // 4 — документы контракта, 5 — № т/р договора, 6 — выбор дархостов в контракте
function serverOld(){ return !!API&&!OFFLINE&&S.loaded&&(Number(S.serverVer)||0)<NEED_SERVER; }
var OLD_SERVER_MSG="Сервер кӯҳна аст · на сервере старый Code.gs: откройте Apps Script, вставьте новый Code.gs и "+
  "Deploy → Manage deployments → ✏️ → New version → Deploy";
function applyState(d){
  S.serverVer=Number(d.serverVer)||0;
  S.contracts=d.contracts||[];
  S.requests=d.requests||[];
  S.budget=d.budget||[];
  S.protocols=d.protocols||[];
  if(d.codes&&d.codes.length)BUDGET_CODES=normCodes(d.codes);
  if(d.cehs&&d.cehs.length)CEHS=d.cehs.map(function(c){return String(c.name||c);}).filter(Boolean);
  if(d.log)S.log=d.log;            // журнал приходит только администратору и только в ответ на POST
  if(d.signers&&d.signers.length)S.signers=d.signers;
  S.loaded=true; S.error=null;
}
function reload(){
  if(OFFLINE){localLoad();S.loaded=true;render();return Promise.resolve();}
  var p = API ? apiGet() : loadFromSheet(SHEET);
  return p.then(function(d){applyState(d);render();})
    .catch(function(e){S.loaded=true;S.error=e.message||String(e);render();});
}
function send(action,payload,okMsg){
  if(READONLY){toast("Режими танҳо дидан · режим только просмотра: запись в таблицу не подключена",true);return Promise.reject();}
  if(OFFLINE)return localDo(action,payload,okMsg);
  S.busy=true;render();
  return apiPost(action,payload).then(function(j){
    if(j.state)applyState(j.state);
    S.busy=false;render();
    if(okMsg)toast(okMsg);
    return j.data;
  }).catch(function(e){
    S.busy=false;
    var m=e&&e.message||"";
    if(m.indexOf("Сессия")>-1||m.indexOf("сессия")>-1){
      S.session=null; S.me=null; clearSession(); render();
      openLogin("Сессия тамом шуд · войдите заново");
    }else render();
    toast(m||"Хатогӣ",true);
    throw e;
  });
}

/* ═══ PIN ═══ */
/* Без базы (демонстрация) те же действия записываются в этот браузер. */
function localDo(action,payload,okMsg){
  var r=payload&&payload.requestId?findReq(payload.requestId):null;
  if(action==="linkRequests"){
    var want={};(payload.requestIds||[]).forEach(function(id){want[id]=1;});
    S.requests.forEach(function(q){
      if(want[q.id])q.contractId=payload.contractId;
      else if(q.contractId===payload.contractId)q.contractId="";
    });
  }else if(action==="decide"){
    if(!r||!S.me)return Promise.reject(new Error("Дархост ёфт нашуд"));
    var who=signerBy(S.me)||{name:""};
    r.approvals=r.approvals||{};
    r.approvals[S.me]={decision:payload.decision,at:new Date().toISOString(),
      byName:who.name,comment:payload.comment||""};
    if(payload.decision==="rejected")r.status="rejected";
  }else if(action==="markPaid"){
    if(!r)return Promise.reject(new Error("Дархост ёфт нашуд"));
    var c=findCon(r.contractId);
    if(c){
      c.payments=(c.payments||[]).concat([{amount:Number(payload.amount)||0,
        date:payload.date||new Date().toISOString().slice(0,10),
        rate:Number(payload.rate)||0,
        tjs:(Number(payload.amount)||0)*(Number(payload.rate)||0),
        note:payload.note||"",requestId:r.id}]);
    }
    r.paidAt=new Date().toISOString(); r.status="paid";
  }else if(action==="deleteRequest"){
    S.requests=S.requests.filter(function(x){return x.id!==payload.requestId;});
    if(S.selReq===payload.requestId)S.selReq=null;
  }else if(action==="saveCehs"){
    var rc=payload.renames||{};
    S.requests.forEach(function(r){if(rc[r.ceh])r.ceh=rc[r.ceh];});
    S.contracts.forEach(function(c){if(rc[c.ceh])c.ceh=rc[c.ceh];});
    S.budget.forEach(function(b){if(rc[b.ceh])b.ceh=rc[b.ceh];});
    CEHS=(payload.cehs||[]).slice();
  }else if(action==="saveCodes"){
    var rn=payload.renames||{};
    S.requests.forEach(function(r){if(rn[r.code])r.code=rn[r.code];});
    S.contracts.forEach(function(c){if(rn[c.code])c.code=rn[c.code];});
    S.budget.forEach(function(b){if(rn[b.code])b.code=rn[b.code];});
    BUDGET_CODES=normCodes(payload.codes||[]);
  }else if(action==="deleteContract"){
    S.requests.forEach(function(x){if(x.contractId===payload.contractId)x.contractId="";});
    S.contracts=S.contracts.filter(function(x){return x.id!==payload.contractId;});
    if(S.selCon===payload.contractId)S.selCon=null;
  }else{
    toast("Бе база ин амал дастрас нест · без базы это действие недоступно",true);
    return Promise.reject(new Error("offline"));
  }
  localSave();render();
  if(okMsg)toast(okMsg);
  return Promise.resolve({});
}

/* ═══ сессия подписанта ═══ */
function loadSession(){
  try{
    var raw=lsGet("avesto.session");
    if(!raw)return null;
    var s=JSON.parse(raw);
    if(!s.token||!s.role)return null;
    if(s.expiresAt&&new Date(s.expiresAt)<new Date())return null;
    return s;
  }catch(e){return null;}
}
function saveSession(s){ try{localStorage.setItem("avesto.session",JSON.stringify(s));}catch(e){} }
function clearSession(){ try{localStorage.removeItem("avesto.session");}catch(e){} }

/* ═══ рендер ═══ */
var view=document.getElementById("view");
function render(){
  syncAdminTabs();
  var gate=!S.session;                       // до входа — только экран входа
  document.body.classList.toggle("gate",gate);
  if(gate){ view.innerHTML=renderGate(); wireGate(); return; }
  view.innerHTML=(OFFLINE?offlineNotice():(READONLY?readonlyNotice():""))+(S.error?errorNotice():"")+
    (serverOld()&&isAdminMe()?'<div class="notice warn"><b>Code.gs кӯҳна аст · старая версия сервера.</b> '+
      esc(OLD_SERVER_MSG.split(": ")[1]||"")+". Без этого не работают документы контракта (кнопка «+») и перенос статей.</div>":"")+
    (S.tab==="log"?"":filterBar())+
    (S.tab==="budget"?renderBudget():
     S.tab==="protocols"?renderProtocols():
     S.tab==="docs"?renderDocs():
     (S.tab==="log"&&isAdminMe())?renderLog():
     S.tab==="requests"?renderRequests():renderContracts());
  wire();
  var sub=document.getElementById("brandSub");
  if(sub)sub.textContent=(S.comp&&S.comp!=="all")
    ? S.comp+" · согласование заявок на оплату"
    : "ҶДММ «Авесто Гуруҳ» · согласование заявок на оплату";
  var btn=document.getElementById("meBtn");
  var s=S.session.role;
  btn.textContent=s?s.name:"Баромад · выйти";
  btn.title=s?(s.posRu+" — смена пароля и выход"):"Выйти";
}

/* ── первый экран: вход ── */
function renderGate(){
  var list=S.signers&&S.signers.length?S.signers:DEFAULT_SIGNERS;
  var body=API
    ? '<label class="f" for="gU">Логин</label>'+
      '<input id="gU" autocomplete="username" placeholder="hakimov" value="'+esc(lsGet("avesto.lastLogin")||"")+'">'+
      '<label class="f" for="gP" style="margin-top:14px">Рамз · пароль</label>'+
      '<div class="pwrap"><input id="gP" type="password" autocomplete="current-password">'+
      '<button type="button" class="eye" id="gEye" title="Рамзро нишон додан · показать пароль">👁</button></div>'+
      '<p class="pwwarn" id="gWarn" hidden></p>'+
      '<button class="btn pri wide" id="gIn"'+(S.busy?" disabled":"")+">"+
      (S.busy?"Санҷиш…":"Даромадан · войти")+"</button>"
    : '<label class="f" for="gR">Вазифа · должность</label>'+
      '<select id="gR">'+list.map(function(r){
        return '<option value="'+esc(r.key)+'">'+esc(r.name)+" — "+esc(r.posRu)+"</option>";
      }).join("")+"</select>"+
      '<button class="btn pri wide" id="gIn">Ворид шудан · войти</button>'+
      '<p class="hint">База не подключена, поэтому пароль проверять негде: это демонстрация '+
      "в одном браузере. На рабочем сайте вход по логину и паролю.</p>";
  return '<div class="gatewrap"><form class="gatecard" autocomplete="on" onsubmit="return false">'+
    '<div class="gatehead"><div class="seal">А</div>'+
    "<h1>Бюджети сармоягузорӣ</h1></div>"+
    '<label class="f" for="gC">Ташкилот · организация</label>'+
    '<select id="gC" style="margin-bottom:14px">'+
    '<option value="all">Ҳама ташкилотҳо · все организации</option>'+
    companyOptions(S.comp==="all"?lsGet("avesto.lastCompany"):S.comp)+"</select>"+
    (S.gateErr?'<div class="gateerr">'+esc(S.gateErr)+"</div>":"")+
    body+"</form></div>";
}
/* организация, выбранная на экране входа: ею ограничивается список заявок
   и она же подставляется в новую заявку */
function takeCompany(){
  var c=document.getElementById("gC");
  S.comp=c?c.value:"all";
  if(S.comp!=="all")lsSet("avesto.lastCompany",S.comp); else lsSet("avesto.lastCompany","");
  S.selReq=null;
}
function wireGate(){
  var go=document.getElementById("gIn"); if(!go)return;
  if(API){
    var u=document.getElementById("gU"),p=document.getElementById("gP");
    (u.value?p:u).focus();
    var onKey=function(e){if(e.key==="Enter"){e.preventDefault();go.click();}};
    u.onkeydown=onKey; p.onkeydown=onKey;
    /* Пароли латиницей: русская раскладка или Caps Lock — частая причина
       «неверного пароля», предупреждаем до отправки. */
    var warn=document.getElementById("gWarn");
    var check=function(e){
      var msg="";
      if(/[а-яёӣҳқғҷӯ]/i.test(p.value))msg="Рамз бо ҳарфҳои кириллӣ навишта шуд — раскладка русская, переключите на английскую (EN).";
      else if(e&&e.getModifierState&&e.getModifierState("CapsLock"))msg="Caps Lock фаъол аст · включён Caps Lock.";
      warn.textContent=msg; warn.hidden=!msg;
    };
    p.addEventListener("keyup",check); p.addEventListener("input",function(){check();});
    var eye=document.getElementById("gEye");
    if(eye)eye.onclick=function(){
      p.type=p.type==="password"?"text":"password";
      eye.title=p.type==="password"?"Рамзро нишон додан · показать пароль":"Пинҳон кардан · скрыть пароль";
      p.focus();
    };
    go.onclick=function(){
      var lg=u.value.trim(),pw=p.value;
      if(!lg||!pw){S.gateErr="Логин ва рамзро ворид кунед · введите логин и пароль";render();return;}
      lsSet("avesto.lastLogin",lg); takeCompany();
      S.gateErr=null; S.busy=true; render();
      apiPost("login",{login:lg,password:pw}).then(function(j){
        S.session=j.data; S.me=j.data.role.key; saveSession(S.session);
        S.busy=false; S.error=null;
        if(j.state)applyState(j.state); else reload();
        render(); toast("Хуш омадед, "+j.data.role.name);
      }).catch(function(e){
        S.busy=false; S.gateErr=e.message||"Даромад нашуд"; render();
        var f=document.getElementById("gP"); if(f){f.value="";f.focus();}
      });
    };
  }else{
    go.onclick=function(){
      var k=document.getElementById("gR").value,list=S.signers&&S.signers.length?S.signers:DEFAULT_SIGNERS,r=null;
      for(var i=0;i<list.length;i++)if(list[i].key===k)r=list[i];
      if(!r)return;
      takeCompany();
      S.session={token:"",role:{key:r.key,name:r.name,posRu:r.posRu,posTj:r.posTj,order:r.order}};
      S.me=r.key; saveSession(S.session);
      if(S.loaded)render(); else reload();
      toast("Хуш омадед, "+r.name);
    };
  }
}
function offlineNotice(){
  return '<div class="notice"><span>⚠</span><span><b>База не подключена.</b> '+
    'Данные видны только в этом браузере. Загрузите реестр кнопкой <b>«Импорт Excel»</b> '+
    'или пропишите таблицу в <code>assets/config.js</code> — инструкция в README.</span></div>';
}
function readonlyNotice(){
  return '<div class="notice"><span>👁</span><span><b>Режим просмотра.</b> '+
    'Данные читаются прямо из таблицы Google Sheets. Визы и платежи записывать нельзя — '+
    'для этого нужно развернуть веб-приложение Apps Script и указать его адрес в <code>config.js</code>.</span></div>';
}
function errorNotice(){
  return '<div class="notice bad"><span>✕</span><span><b>Сервер недоступен.</b> '+esc(S.error)+
    ' <button class="btn sm" data-act="retry" style="margin-left:6px">Такрор</button></span></div>';
}

/* ═══ общий фильтр: организация и цех — действует на всех вкладках ═══ */
/* ── фильтр по датам: «аз — то» (с — по), пусто = без границы ──
   Дата в данных бывает ISO (2026-06-17), русской (17.06.2026) или
   с припиской («10.06.2026/01.09.2026», «10.08.2026 — ч/з Паранда-1»):
   берём первую дату в строке. */
function dayOf(s){
  s=String(s||"");
  var m=/(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if(m)return m[1]+"-"+m[2]+"-"+m[3];
  m=/(\d{2})\.(\d{2})\.(\d{4})/.exec(s);
  if(m)return m[3]+"-"+m[2]+"-"+m[1];
  return "";
}
function dActive(){ return !!(S.dFrom||S.dTo); }
/* Сортировка по дате. Строкой сравнивать нельзя: «10.06.2026» > «02.09.2026».
   Без даты — в конец списка. */
function byDate(a,b){
  var x=dayOf(a&&a.date),y=dayOf(b&&b.date);
  if(x===y)return 0; if(!x)return 1; if(!y)return -1;
  return x<y?-1:1;
}
/* контракты — по № т/р (1, 2, 3…), без номера — в конце, по дате */
function bySeq(a,b){
  var x=seqOf(a),y=seqOf(b);
  if(x&&y&&x!==y)return x-y;
  if(x&&!y)return -1; if(y&&!x)return 1;
  return byDate(a,b);
}
function byDateDesc(a,b){
  var x=dayOf(a&&a.date),y=dayOf(b&&b.date);
  if(x===y)return 0; if(!x)return 1; if(!y)return -1;
  return x<y?1:-1;
}
function inDates(s){
  if(!dActive())return true;
  var d=dayOf(s); if(!d)return false;
  if(S.dFrom&&d<S.dFrom)return false;
  if(S.dTo&&d>S.dTo)return false;
  return true;
}
/* месяц плана попадает в период, если пересекается с ним */
function monthInDates(y,m){
  if(!dActive())return true;
  var mm=("0"+m).slice(-2), first=y+"-"+mm+"-01", last=y+"-"+mm+"-31";
  if(S.dFrom&&last<S.dFrom)return false;
  if(S.dTo&&first>S.dTo)return false;
  return true;
}
function dLabel(){
  if(!dActive())return "";
  return (S.dFrom?dRu(S.dFrom):"…")+" — "+(S.dTo?dRu(S.dTo):"…");
}
function filterBar(){
  if(S.ceh!=="all"&&CEHS.indexOf(S.ceh)<0){S.ceh="all";lsSet("avesto.ceh","all");}
  var nReq=S.requests.filter(function(r){return inScope(r.company)&&inCeh(r)&&inDates(r.date);}).length;
  var nCon=S.contracts.filter(conInScope).length;
  return '<div class="fbar">'+
    '<label><span>Ташкилот</span><select id="fbComp">'+
    '<option value="all"'+(S.comp==="all"?" selected":"")+">Ҳама ташкилотҳо · все</option>"+
    companyOptions(S.comp==="all"?"":S.comp)+"</select></label>"+
    '<label><span>Сех</span><select id="fbCeh">'+
    cehOptions(S.ceh==="all"?"":S.ceh,"Ҳама сехҳо · все цеха").replace('<option value="">','<option value="all">')+
    "</select></label>"+
    '<label class="fbdate"><span>Сана</span><input type="date" id="fbFrom" value="'+esc(S.dFrom)+'" title="аз · с">'+
    '<i class="fbdash">—</i><input type="date" id="fbTo" value="'+esc(S.dTo)+'" title="то · по"></label>'+
    '<select id="fbPreset" title="Давра · период"><option value="">Давра · период…</option>'+
    '<option value="m0">Ин моҳ · этот месяц</option><option value="m1">Моҳи гузашта · прошлый месяц</option>'+
    '<option value="q0">Ин семоҳа · этот квартал</option><option value="y0">Ин сол · этот год</option></select>'+
    '<span class="fbinfo">'+(S.comp==="all"&&S.ceh==="all"&&!dActive()?"Фильтр нест · без фильтра":
      "Дархостҳо: <b>"+nReq+"</b> · шартномаҳо: <b>"+nCon+"</b>")+"</span>"+
    ((S.comp!=="all"||S.ceh!=="all"||dActive())?'<button class="btn sm" id="fbReset">Тоза кардан · сбросить</button>':"")+
    "</div>";
}
/* Контракт виден по цеху, если цех стоит у него самого или у любой его заявки:
   один контракт бывает разделён между цехами (VDL — 68 % / 32 %). */
function conInScope(c){
  var reqs=S.requests.filter(function(r){return r.contractId===c.id;});
  /* контракт в периоде, если в нём его дата, заявка или оплата */
  if(dActive()&&!inDates(c.date)&&!reqs.some(function(r){return inDates(r.date);})&&
     !(c.payments||[]).some(function(p){return inDates(p.date);}))return false;
  if(S.comp!=="all"&&reqs.length&&!reqs.some(function(r){return inScope(r.company);}))return false;
  if(S.ceh==="all")return true;
  if(String(c.ceh||"")===S.ceh)return true;
  if((c.extra||[]).some(function(x){return String(x.ceh||"")===S.ceh;}))return true;
  return reqs.some(function(r){return String(r.ceh||"")===S.ceh;});
}

function renderRequests(){
  var list=S.requests.slice().sort(byReqSeq);   // по № т/р, как контракты
  var shown=list.filter(function(r){
    if(S.filter!=="all"&&derivedStatus(r)!==S.filter)return false;
    if(S.comp!=="all"&&!sameCompany(r.company,S.comp))return false;
    if(!inCeh(r))return false;
    if(!inDates(r.date))return false;
    return true;
  });
  /* в выпадающем фильтре — организации, по которым заявки есть, плюс выбранная при входе */
  var used=[],seenC={};
  list.forEach(function(r){
    var c=String(r.company||"").trim();
    if(!c||seenC[compKey(c)])return;
    seenC[compKey(c)]=1; used.push(c);
  });
  if(S.comp!=="all"&&!seenC[compKey(S.comp)]){seenC[compKey(S.comp)]=1;used.push(S.comp);}
  used.sort(function(a,b){return a.localeCompare(b,"ru");});
  var sel=null;
  for(var i=0;i<shown.length;i++) if(shown[i].id===S.selReq)sel=shown[i];
  if(!sel)sel=shown[0]||null;
  if(sel)S.selReq=sel.id;
  if(S.sheetFor&&sel&&S.sheetFor===sel.id)return sheetView(sel);

  var fdefs=[["all","Ҳама"],["draft","Лоиҳа"],["review","Дар мувофиқа"],["approved","Тасдиқшуда"],["paid","Пардохтшуда"],["rejected","Радшуда"]];
  return '<div class="cols"><div class="panel">'+
    '<div class="head"><h2>Дархостҳо</h2><span class="count">'+shown.length+" / "+list.length+'</span></div>'+
    '<div class="filters">'+fdefs.map(function(f){
      return '<button data-filter="'+f[0]+'" aria-pressed="'+(S.filter===f[0])+'">'+f[1]+"</button>";
    }).join("")+"</div>"+
    (false?'<div class="compfilter"><select id="compSel" aria-label="Ташкилот · организация">'+
      '<option value="all"'+(S.comp==="all"?" selected":"")+">Ҳама ташкилотҳо · все организации</option>"+
      used.map(function(c){
        return '<option value="'+esc(c)+'"'+(sameCompany(S.comp,c)?" selected":"")+">"+esc(c)+"</option>";
      }).join("")+"</select></div>":"")+
    (shown.length?'<ul class="list">'+shown.map(function(r){return reqRow(r,sel);}).join("")+"</ul>":
      '<div class="empty"><h3>Дархост нест</h3><p>'+
      (S.loaded?"По этому фильтру заявок нет.":'<span class="spin"></span> Маълумот бор мешавад…')+"</p></div>")+
    reqTotalFoot(shown)+
    '<div class="foot"><button class="btn sm" id="newReq">+ Дархости нав</button></div></div>'+
    (sel?reqDoc(sel):'<div class="panel"><div class="empty"><h3>Дархост интихоб нашуд</h3>'+
      "<p>Выберите заявку слева — откроются позиции, маршрут согласования и печатный бланк на таджикском.</p></div></div>")+
    "</div>";
}
/* итог под списком заявок: всего в сомони и по каждой валюте (по текущему фильтру) */
function reqTotalFoot(list){
  if(!list.length)return "";
  var tjs=0,byCur={};
  list.forEach(function(r){
    tjs+=reqTotalTjs(r);
    var c=normCur(r.currency)||"—"; byCur[c]=(byCur[c]||0)+reqTotalCur(r);
  });
  var curs=Object.keys(byCur);
  var line=function(l,v){return '<div style="display:flex;gap:8px"><span>'+l+'</span><b class="num" style="margin-left:auto">'+v+"</b></div>";};
  return '<div class="foot" style="font-size:13px;color:var(--ink-soft);display:grid;gap:3px">'+
    line("Ҳамагӣ · "+list.length+" дархост",nf(tjs,2)+" сомонӣ")+
    (curs.length>1||curs[0]!=="СОМ"?curs.map(function(c){return line("&nbsp;&nbsp;"+esc(c),nf(byCur[c],2));}).join(""):"")+
    "</div>";
}
function reqRow(r,sel){
  var st=derivedStatus(r);
  var dots=S.signers.map(function(p){
    var v=(r.approvals||{})[p.key];
    if(v&&v.decision==="approved")return '<i class="on"></i>';
    if(v&&v.decision==="rejected")return '<i class="no"></i>';
    if(st==="review"&&canSign(r,p.key))return '<i class="now"></i>';
    return "<i></i>";
  }).join("");
  var c=null;
  for(var i=0;i<S.contracts.length;i++) if(S.contracts[i].id===r.contractId)c=S.contracts[i];
  return '<li><button class="row" data-req="'+esc(r.id)+'" aria-current="'+(sel&&sel.id===r.id)+'">'+
    '<span class="l1"><span class="seq" title="№ т/р — порядковый номер заявки">'+reqSeqOf(r)+"</span>"+
      "<b>№ "+esc(r.number||"—")+'</b><span class="badge '+STATUS[st].cls+'">'+STATUS[st].short+"</span>"+
    "<time>"+dRu(r.date)+"</time></span>"+
    '<span class="l2">'+esc(r.purpose||(c&&c.product)||"—")+"</span>"+
    '<span class="l3"><span class="dots">'+dots+'</span><span class="sum">'+money(reqTotalCur(r),r.currency)+"</span></span>"+
    "</button></li>";
}
function reqDoc(r){
  var st=derivedStatus(r);
  var c=null;
  for(var i=0;i<S.contracts.length;i++) if(S.contracts[i].id===r.contractId)c=S.contracts[i];
  var cur=reqTotalCur(r),tjs=reqTotalTjs(r);
  var myTurn=canSign(r,S.me);
  var canSubmit=st==="draft";
  var canPay=st==="approved"&&c&&S.me&&S.me!=="observer";

  return '<div class="panel doc">'+
    '<div class="dhead"><div class="t"><h2><span class="seq big">'+reqSeqOf(r)+"</span> Дархости № "+esc(r.number||"—")+"</h2>"+
    '<div class="sub">'+esc(r.company||"—")+" · "+dTj(r.date)+"</div></div>"+
    '<span class="badge '+STATUS[st].cls+'">'+STATUS[st].ru+"</span></div>"+

    "<section><h3>Асос · основание</h3>"+
    '<p class="purpose">'+esc(r.purpose||"—")+"</p>"+
    (c?'<dl class="kv" style="margin-top:14px">'+
      "<div><dt>Шартнома</dt><dd>№ "+esc(c.no)+" · "+dRu(c.date)+"</dd></div>"+
      "<div><dt>Интиқолдиҳанда</dt><dd>"+esc(c.supplier)+(c.country?" · "+esc(c.country):"")+"</dd></div>"+
      '<div><dt>Бақия барои пардохт</dt><dd class="num">'+money(balance(c),c.currency)+"</dd></div></dl>":
      '<div class="hint" style="margin-top:12px">Шартнома пайваст нашуд · контракт не привязан</div>')+
    '<dl class="kv" style="margin-top:14px">'+
    (r.tranche&&c?"<div><dt>Транш</dt><dd>"+esc(trancheLabel(c,r.tranche))+"</dd></div>":"")+
    (effCeh(r)?"<div><dt>Сех</dt><dd>"+esc(effCeh(r))+"</dd></div>":"")+
    '<div><dt>Рамзи буҷет</dt><dd>'+
    (r.code?'<span class="mono">'+esc(r.code)+"</span> · "+esc(codeName(r.code))
          :'<span style="color:var(--no)">нишон дода нашуд · код не указан</span>')+"</dd></div></dl>"+
    "</section>"+

    "<section><h3>Маблағ · сумма</h3>"+
    '<dl class="kv"><div><dt>Маблағи умумӣ</dt><dd class="num"><b>'+nf(cur,2)+"</b> "+esc(r.currency||"")+"</dd></div>"+
    '<div><dt>Курси ҳисобӣ</dt><dd class="num">'+nf(r.rate,4)+" сомонӣ / "+esc(r.currency||"")+"</dd></div>"+
    '<div><dt>Ба сомонӣ</dt><dd class="num"><b>'+nf(tjs,2)+"</b> сомонӣ</dd></div></dl>"+
    (cur?"":'<p class="hint codehint warn" style="margin-top:8px">Сумма не указана — откройте «Таҳрир» и введите общую сумму.</p>')+
    "</section>"+

    reqPayBlock(r,c)+
    docsBlock(r)+
    "<section><h3>Масири мувофиқа · маршрут</h3>"+
    '<ol class="route">'+S.signers.map(function(p,i){return routeStep(p,i,r,st);}).join("")+"</ol></section>"+

    '<section><div class="acts">'+
    (canSubmit?'<button class="btn pri" data-act="submit" data-id="'+esc(r.id)+'">Ба мувофиқа фиристодан</button>':"")+
    (myTurn?'<button class="btn pri" data-act="approve" data-id="'+esc(r.id)+'">Имзо гузоштан · завизировать</button>'+
      '<button class="btn dang" data-act="reject" data-id="'+esc(r.id)+'">Рад кардан</button>':"")+
    (canPay?'<button class="btn pri" data-act="pay" data-id="'+esc(r.id)+'">Пардохтро қайд кардан</button>':"")+
    '<button class="btn" data-act="sheet" data-id="'+esc(r.id)+'">Бланк дархост</button>'+
    '<button class="btn sm" data-act="editreq" data-id="'+esc(r.id)+'">Таҳрир</button>'+
    '<button class="btn sm dang" data-act="delreq" data-id="'+esc(r.id)+'">Нест кардан</button>'+
    "</div>"+
    (st==="review"&&!myTurn?'<p class="hint" style="margin-top:10px">'+waitHint(r)+"</p>":"")+
    (st==="paid"?'<p class="hint" style="margin-top:10px">Пардохт қайд шуд '+dStamp(r.paidAt)+".</p>":"")+
    (st==="approved"&&!canPay?'<p class="hint" style="margin-top:10px">Масир пурра шуд. Отметить оплату может любой подписант.</p>':"")+
    "</section></div>";
}
/* Пардохтҳо в карточке дархоста: платежи контракта с её номером, итог и «+ Пардохт» */
function reqPayBlock(r,c){
  if(!c)return "<section><h3>Пардохтҳо · платежи</h3>"+
    '<p class="hint">Платежи записываются по контракту. Привяжите заявку к контракту '+
    "(карточка контракта → «Таҳрир» → «Заявка ва тақсим»), и здесь появится «+ Пардохт».</p></section>";
  var ps=(c.payments||[]).filter(function(p){return String(p.requestId||"")===String(r.id);}).sort(byDate);
  var paid=0,tj=0;
  ps.forEach(function(p){paid+=Number(p.amount)||0;tj+=Number(p.tjs)||(Number(p.amount)||0)*(Number(p.rate)||0);});
  return "<section><h3>Пардохтҳо · платежи</h3>"+
    '<div class="paylist">'+(ps.map(function(p,i){
      return '<div class="pay"><span class="n">'+(i+1)+"</span><span>"+esc(p.note||"Пардохт")+
        (p.date?' · <span class="num" style="font-size:12px;color:var(--ink-faint)">'+dRu(p.date)+"</span>":"")+
        '<br><span class="num" style="font-size:12px;color:var(--ink-faint)">курс '+nf(p.rate,4)+" · "+
        nf(Number(p.tjs)||(Number(p.amount)||0)*(Number(p.rate)||0),2)+" сомонӣ</span>"+
        '</span><span class="a">'+nf(p.amount,2)+" "+esc(c.currency||"")+"</span>"+
        (p.id?'<button class="x" data-act="delpay" data-id="'+esc(c.id)+'" data-pay="'+esc(p.id)+
          '" title="Пардохтро нест кардан">×</button>':"")+"</div>";
    }).join("")||'<p class="hint">Пардохт сабт нашудааст · платежей нет</p>')+"</div>"+
    '<p class="hint" style="margin-top:10px">'+reqPaySum(r,c,paid,tj)+"</p>"+
    '<div class="acts" style="margin-top:10px"><button class="btn sm pri" data-act="reqpay" data-id="'+esc(r.id)+
    '">+ Пардохт</button></div></section>';
}
function waitHint(r){
  var fk=finalKey(),tail="";
  if(!S.me)tail=" Войдите под своей учётной записью, чтобы визировать.";
  if(S.me&&S.me!=="observer"&&signed(r,S.me)){
    var left=pendingNames(r,false);
    return "Шумо имзо гузоштаед · вы уже подписали. Ожидают подписи: <b>"+esc(left.join(", "))+"</b>.";
  }
  if(S.me===fk&&!othersSigned(r)){
    return "Утверждение — последнее. Сначала должны подписать: <b>"+esc(pendingNames(r,true).join(", "))+"</b>.";
  }
  return "Ожидают подписи: <b>"+esc(pendingNames(r,false).join(", "))+"</b>."+tail;
}
function routeStep(p,i,r,st){
  var v=(r.approvals||{})[p.key];
  var cls="",mark=String(i+1),note="";
  if(v&&v.decision==="approved"){cls="done";mark="✓";}
  else if(v&&v.decision==="rejected"){cls="no";mark="✕";}
  else if(st==="review"&&canSign(r,p.key)){cls="now";}
  else if(st==="review"&&p.key===finalKey()){note="Утверждает после остальных";}
  return '<li class="'+cls+'"><span class="mark">'+mark+'</span><span class="step">'+
    '<span class="pos">'+esc(p.posTj)+'</span><span class="posru">'+esc(p.posRu)+'</span>'+
    '<span class="who">'+esc(p.name)+(note?' · <span style="color:var(--ink-faint)">'+note+"</span>":"")+"</span>"+
    (v?'<span class="vis '+(v.decision==="approved"?"ok":"no")+'">'+
      (v.decision==="approved"?"Имзо гузошт":"Рад кард")+' · <span class="meta">'+dStamp(v.at)+"</span>"+
      (v.byName?" · "+esc(v.byName):"")+
      (v.comment?'<span class="c">«'+esc(v.comment)+"»</span>":"")+"</span>":"")+
    "</span></li>";
}

/* ── печатный бланк ── */
function sheetView(r){
  var cur=reqTotalCur(r),tjs=reqTotalTjs(r);
  var c=null;
  for(var i=0;i<S.contracts.length;i++) if(S.contracts[i].id===r.contractId)c=S.contracts[i];
  var curName=r.currency==="EUR"?"евро":(r.currency==="USD"?"доллар":(r.currency||""));
  var order=S.signers.slice().sort(function(a,b){
    var ia=SHEET_ORDER.indexOf(a.key),ib=SHEET_ORDER.indexOf(b.key);
    return (ia<0?99:ia)-(ib<0?99:ib);
  });
  return '<div class="sheetbar"><button class="btn sm" data-act="closesheet">← Бозгашт</button>'+
    '<button class="btn sm" data-act="print">Чоп кардан · печать</button>'+
    '<span class="hint">Печать браузера: оттуда же сохранение в PDF.</span></div>'+
    '<div class="sheet" id="sheetBody">'+
    '<div class="org">'+esc(r.company||"")+"</div>"+
    '<div class="nomer">Дархости № '+esc(r.number||"")+" аз "+dTj(r.date)+"</div>"+
    '<p class="body">Аз Шумо эҳтиромона хоҳиш менамоем, ки '+esc(r.purposeShort||r.purpose||"")+
    " маблағи зерин дар ҳаҷми "+nf(cur,0)+" ("+tjWords(cur)+") "+esc(curName)+" ҷудо намоед.</p>"+
    '<table><thead><tr><th style="width:32px">№</th><th>Номгӯй</th><th style="width:78px">Воҳ. ченак</th>'+
    '<th class="r" style="width:66px">Миқдор</th><th class="r" style="width:104px">Нарх бо '+esc(curName)+"</th>"+
    '<th class="r" style="width:112px">Ҷамъ бо '+esc(curName)+'</th><th class="r" style="width:118px">Ҷамъ бо сомонӣ</th></tr></thead><tbody>'+
    (r.items||[]).map(function(it,i){
      var s=(Number(it.qty)||0)*(Number(it.price)||0);
      return "<tr><td>"+(i+1)+".0</td><td>"+esc(it.name)+"</td><td>"+esc(it.unit||"")+'</td><td class="r">'+
        nf(it.qty,0)+'</td><td class="r">'+nf(it.price,0)+'</td><td class="r">'+nf(s,0)+'</td><td class="r">'+
        nf(s*(Number(r.rate)||0),0)+"</td></tr>";
    }).join("")+
    '<tr><td></td><td><b>Ҳамагӣ</b></td><td></td><td></td><td></td><td class="r"><b>'+nf(cur,0)+
    '</b></td><td class="r"><b>'+nf(tjs,0)+"</b></td></tr></tbody></table>"+
    '<p class="after">Маблағи мазкур аз хазина дар ҳаҷми '+nf(cur,0)+" ("+tjWords(cur)+") "+esc(curName)+" ҷудо карда шавад.</p>"+
    (c?'<p class="after" style="font-size:13px">Асос: шартномаи № '+esc(c.no)+" аз "+dTj(c.date)+" бо "+
      esc(c.supplier)+" ("+esc(c.country||"")+"). Курси ҳисобӣ: "+nf(r.rate,4)+" сомонӣ.</p>":"")+
    '<div class="sigs">'+order.map(function(p){
      var v=(r.approvals||{})[p.key];
      return '<div class="sig"><span class="pos">'+esc(p.posTj)+'</span><span><span class="ln">'+
        (v?'<span class="vz '+(v.decision==="rejected"?"no":"")+'">'+
          (v.decision==="approved"?"имзо":"рад")+" · "+dRu(v.at)+"</span>":"")+
        '</span><span class="nm"> '+esc(p.name)+"</span></span></div>";
    }).join("")+"</div></div>";
}

/* ── контракты ── */
function conMatches(c){
  if(!conInScope(c))return false;
  var q=(S.q||"").trim().toLowerCase();
  if(q){
    var hay=[c.no,c.supplier,c.product,c.country,c.object].join(" ").toLowerCase();
    if(hay.indexOf(q)<0)return false;
  }
  if(S.cur&&S.cur!=="all"&&(c.currency||"—")!==S.cur)return false;
  if(S.rest==="open"&&balance(c)<=0.0001)return false;
  if(S.rest==="done"&&!((Number(c.invoice)||0)>0&&balance(c)<=0.0001))return false;
  if(S.rest==="over"&&balance(c)>=-0.0001)return false;
  return true;
}

/* ═══════════════ буҷети сармоягузорӣ ═══════════════
 * Нақша вводится по статьям и месяцам, иҷроиш берётся из заявок:
 * оплата по заявке с этим кодом попадает в месяц своей даты.
 * Фарқият = нақша − иҷроиш.
 */
function inScope(company){ return S.comp==="all"||sameCompany(company,S.comp); }
/* Цех заявки: свой, а если не указан — контракта. Фильтр цеха на бюджете
   сравнивает с ним. */
function effCeh(r){
  if(r.ceh)return String(r.ceh);
  var c=findCon(r.contractId);
  return c&&c.ceh?String(c.ceh):"";
}
function inCeh(r){ return S.ceh==="all"||effCeh(r)===S.ceh; }
/* Код заявки: свой, а если не проставлен — берётся у контракта.
   Так статья бюджета задаётся один раз на контракт и работает для всех
   заявок по нему. */
function effCode(r){
  if(r.code)return String(r.code);
  var c=findCon(r.contractId);
  return c&&c.code?String(c.code):"";
}

/* ── годы бюджета ──
   Без фильтра дат — выбранный год. С периодом «01.01.2026 — 31.12.2027»
   — все годы периода (2026 и 2027), иначе 2027 пропадал из итога. */
function bYears(){
  var y=Number(S.bYear);
  if(!dActive())return [y];
  var a=S.dFrom?Number(S.dFrom.slice(0,4)):0, b=S.dTo?Number(S.dTo.slice(0,4)):0;
  if(a&&!b)b=Math.max(a,y);
  if(b&&!a)a=Math.min(b,y);
  if(a>b){var t=a;a=b;b=t;}
  if(b-a>9)a=b-9;
  var out=[];for(var k=a;k<=b;k++)out.push(k);
  return out;
}
function inBYears(y){ return bYears().indexOf(Number(y))>-1; }
function yearsLabel(){
  var ys=bYears();
  return ys.length>1?ys[0]+"–"+ys[ys.length-1]:String(ys[0]);
}
/* месяцы бюджета по порядку: {y,m}, только попавшие в период */
function bPeriods(){
  var out=[];
  bYears().forEach(function(y){
    for(var m=1;m<=12;m++)if(monthInDates(y,m))out.push({y:y,m:m});
  });
  return out;
}
/* план по статье за месяц m (1..12) года y; без y — за все годы периода */
function planOf(code,m,y){
  var sum=0;
  S.budget.forEach(function(b){
    if(String(b.code)!==String(code))return;
    var by=Number(b.year);
    if(y?by!==Number(y):!inBYears(by))return;
    if(!inScope(b.company))return;
    if(S.ceh!=="all"&&String(b.ceh||"")!==S.ceh)return;
    if(!monthInDates(by,m))return;
    sum+=Number(b["m"+m])||0;
  });
  return sum;
}

/* Оплаты по заявке: платежи контракта, помеченные её номером. Если заявка
   закрыта, но платежей не нашлось (контракт не указан) — берём саму заявку. */
function reqPayments(r){
  var out=[];
  S.contracts.forEach(function(c){
    (c.payments||[]).forEach(function(p){
      if(String(p.requestId||"")!==String(r.id))return;
      var t=Number(p.tjs)||(Number(p.amount)||0)*(Number(p.rate)||Number(c.rate)||0);
      out.push({date:p.date||r.paidAt||"",tjs:t});
    });
  });
  if(!out.length&&r.paidAt)out.push({date:r.paidAt,tjs:reqTotalTjs(r)});
  return out;
}
function monthOf(d){
  var s=String(d||"");
  var m=/^(\d{4})-(\d{2})/.exec(s);
  if(m)return {year:Number(m[1]),month:Number(m[2])};
  m=/^(\d{2})\.(\d{2})\.(\d{4})/.exec(s);
  if(m)return {year:Number(m[3]),month:Number(m[2])};
  var dt=new Date(s);
  if(!isNaN(dt.getTime()))return {year:dt.getFullYear(),month:dt.getMonth()+1};
  return null;
}
/* иҷроиш по статье и месяцу */
/* ── Иҷроиш: все оплаты, каждая ровно один раз ──
   1) оплата привязана к заявке → статья, цех и ташкилот заявки;
   2) оплата по контракту без заявки → статья и цех контракта, а если у
      контракта их нет — общие для всех его заявок (одна статья на всех);
   3) заявка отмечена «оплачено», а оплат по ней нет → её сумма, но только
      если по контракту нет оплат без заявки (иначе это одни и те же деньги). */
function factEntries(){
  var out=[];
  var one=function(list){
    var u={};list.forEach(function(v){if(v)u[v]=1;});
    var k=Object.keys(u);return k.length===1?k[0]:"";
  };
  S.contracts.forEach(function(c){
    var reqs=S.requests.filter(function(r){return r.contractId===c.id;});
    var byId={};reqs.forEach(function(r){byId[r.id]=r;});
    var cCode=String(c.code||"")||one(reqs.map(function(r){return String(r.code||"");}));
    var cCeh=String(c.ceh||"")||one(reqs.map(function(r){return String(r.ceh||"");}));
    var cComp=one(reqs.map(function(r){return String(r.company||"");}));
    var loose=false;
    (c.payments||[]).forEach(function(p){
      var tjs=Number(p.tjs)||(Number(p.amount)||0)*(Number(p.rate)||Number(c.rate)||0);
      var r=p.requestId?byId[p.requestId]||findReq(p.requestId):null;
      if(r)out.push({code:effCode(r),ceh:effCeh(r),company:r.company,date:p.date||r.paidAt||"",tjs:tjs,con:c.id,req:r.id});
      else{loose=true;out.push({code:cCode,ceh:cCeh,company:cComp,date:p.date||"",tjs:tjs,con:c.id});}
    });
    reqs.forEach(function(r){
      if(!r.paidAt||loose)return;
      var has=(c.payments||[]).some(function(p){return String(p.requestId||"")===String(r.id);});
      if(!has)out.push({code:effCode(r),ceh:effCeh(r),company:r.company,date:r.paidAt,tjs:reqTotalTjs(r),con:c.id,req:r.id});
    });
  });
  // заявки без контракта, отмеченные оплаченными
  S.requests.forEach(function(r){
    if(r.paidAt&&!findCon(r.contractId))
      out.push({code:effCode(r),ceh:effCeh(r),company:r.company,date:r.paidAt,tjs:reqTotalTjs(r),req:r.id});
  });
  return out;
}
function factInScope(e){
  if(S.comp!=="all"&&e.company&&!sameCompany(e.company,S.comp))return false;
  if(S.ceh!=="all"&&e.ceh!==S.ceh)return false;
  return true;
}
function factOf(code,m,y){
  var sum=0;
  factEntries().forEach(function(e){
    if(e.code!==String(code)||!factInScope(e))return;
    var t=monthOf(e.date);
    if(!t||(y?t.year!==Number(y):!inBYears(t.year)))return;
    if(m&&t.month!==m)return;
    if(!inDates(e.date))return;
    sum+=e.tjs;
  });
  return sum;
}
/* заявки на согласовании и утверждённые, но ещё не оплаченные */
function pipelineOf(code){
  var sum=0;
  S.requests.forEach(function(r){
    if(effCode(r)!==String(code))return;
    if(!inScope(r.company)||!inCeh(r))return;
    var st=derivedStatus(r);
    if(st!=="review"&&st!=="approved")return;
    if(!inDates(r.date))return;
    var t=monthOf(r.date);
    if(t&&!inBYears(t.year))return;
    sum+=reqTotalTjs(r);
  });
  return sum;
}
function codesNoCode(){
  var sum=0;
  S.requests.forEach(function(r){
    if(effCode(r)!=="")return;
    if(!inScope(r.company)||!inCeh(r))return;
    sum+=reqTotalTjs(r);
  });
  return sum;
}


/* Что стоит за статьёй: контракты с этим кодом и заявки по ним. */
function codeContracts(code){
  var out=[],seen={};
  S.contracts.forEach(function(c){
    if(String(c.code||"")===String(code)&&(S.ceh==="all"||String(c.ceh||"")===S.ceh))
      {out.push(c);seen[c.id]=1;}
  });
  // контракт без кода попадает сюда, если по нему есть заявка с этим кодом
  S.requests.forEach(function(r){
    if(effCode(r)!==String(code)||!inScope(r.company)||!inCeh(r))return;
    var c=findCon(r.contractId);
    if(c&&!seen[c.id]){out.push(c);seen[c.id]=1;}
  });
  return out;
}
function codeRequests(code){
  return S.requests.filter(function(r){
    return effCode(r)===String(code)&&inScope(r.company)&&inCeh(r)&&inDates(r.date);
  }).sort(byDate);
}

/* Заявки, оставшиеся без статьи: финансовый отдел проставляет их здесь —
   заявителю код знать не обязательно. */
function fixCodes(){
  var list=S.requests.filter(function(r){return effCode(r)===""&&inScope(r.company)&&inCeh(r);});
  if(!list.length){toast("Ҳама дархостҳо рамз доранд · все заявки с кодом");return;}
  var opts=BUDGET_CODES.map(function(c){
    return '<option value="'+c.code+'">'+c.code+" — "+esc(c.name)+"</option>";
  }).join("");
  var h='<div class="tablescroll"><table class="grid"><thead><tr><th>№</th><th>Сана</th>'+
    "<th>Шартнома</th><th class=r>Маблағ, сомонӣ</th><th>Рамзи буҷет</th></tr></thead><tbody>"+
    list.map(function(r){
      var c=findCon(r.contractId);
      return '<tr data-rid="'+esc(r.id)+'"><td class=mono>'+esc(r.number)+"</td><td>"+dRu(r.date)+"</td>"+
        "<td>"+esc(c?c.no:"—")+"</td>"+'<td class="r">'+nf(reqTotalTjs(r),2)+"</td>"+
        '<td><select class="codesel"><option value="">— бе рамз —</option>'+opts+"</select></td></tr>";
    }).join("")+"</tbody></table></div>";

  modal({
    title:"Дархостҳои бе рамз · заявки без статьи",
    wide:true,
    body:h+'<p class="hint">Статья, проставленная контракту, подтянется сама — '+
      "здесь остаются только заявки, у которых её нет ни у себя, ни у контракта.</p>",
    okText:"Нигоҳ доштан",
    onOk:function(root){
      var trs=root.querySelectorAll("tr[data-rid]"),todo=[];
      for(var i=0;i<trs.length;i++){
        var v=trs[i].querySelector(".codesel").value;
        if(!v)continue;
        var r=findReq(trs[i].dataset.rid);
        if(!r)continue;
        var copy=JSON.parse(JSON.stringify(r)); copy.code=v;
        todo.push(copy);
      }
      if(!todo.length)return;
      var done=0;
      todo.forEach(function(d){
        send("saveRequest",{request:d}).then(function(){
          done++;
          if(done===todo.length)toast("Рамз гузошта шуд: "+done);
        });
      });
    }
  });
}

function openCode(code){
  var cons=codeContracts(code),reqs=codeRequests(code);
  var plan=0; for(var m=1;m<=12;m++)plan+=planOf(code,m);   // за все годы периода
  var fact=factOf(code,0),pipe=pipelineOf(code);

  var h='<dl class="kv"><div><dt>Нақша</dt><dd class="num">'+nf(plan,2)+"</dd></div>"+
    '<div><dt>Иҷроиш</dt><dd class="num">'+nf(fact,2)+"</dd></div>"+
    '<div><dt>Фарқият</dt><dd class="num" style="color:'+(plan-fact<0?"var(--no)":"var(--ok)")+'">'+
    nf(plan-fact,2)+"</dd></div></dl>"+
    (pipe?'<p class="hint">Дар раванд: '+nf(pipe,2)+" сомонӣ</p>":"");

  h+="<h4 class=dh>Шартномаҳо · контракты</h4>"+
    (cons.length?'<div class="tablescroll"><table class="grid"><thead><tr><th>№</th><th>Интиқолдиҳанда</th>'+
      '<th class=r>Маблағ</th><th class=r>Пардохтшуда, сомонӣ</th></tr></thead><tbody>'+
      cons.map(function(c){
        return '<tr><td class=mono>'+esc(c.no)+"</td><td>"+esc(c.supplier||"")+"</td>"+
          '<td class="r">'+nf(c.invoice,2)+" "+esc(c.currency||"")+"</td>"+
          '<td class="r">'+nf(paidTjs(c),2)+"</td></tr>";
      }).join("")+"</tbody></table></div>"
     :'<p class="hint">Шартнома нест · контрактов нет</p>');

  h+="<h4 class=dh>Дархостҳо · заявки</h4>"+
    (reqs.length?'<div class="tablescroll"><table class="grid"><thead><tr><th>№</th><th>Сана</th><th>Ҳолат</th>'+
      '<th class=r>Маблағ, сомонӣ</th><th class=r>Пардохтшуда</th></tr></thead><tbody>'+
      reqs.map(function(r){
        var pay=reqPayments(r).reduce(function(s,p){return s+p.tjs;},0);
        return '<tr><td class=mono>'+esc(r.number)+"</td><td>"+dRu(r.date)+"</td>"+
          "<td>"+esc((STATUS[derivedStatus(r)]||{}).short||"")+"</td>"+
          '<td class="r">'+nf(reqTotalTjs(r),2)+"</td>"+
          '<td class="r">'+(pay?nf(pay,2):"—")+"</td></tr>";
      }).join("")+"</tbody></table></div>"
     :'<p class="hint">Дархост нест · заявок нет</p>');

  modal({
    title:code+" · "+codeName(code),
    wide:true,
    body:h,
    okText:"Пӯшидан",
    noCancel:true
  });
}


/* ═══ транши контракта ═══
 * График из контракта (шарт + маблағ) — это и есть транши: заявка
 * указывает, какой из них она закрывает. */
function tranches(c){
  if(!c)return [];
  return (c.plan||[]).map(function(x,i){
    return {n:i+1,cond:x.cond||"",amount:Number(x.amount)||0};
  }).filter(function(x){return x.amount||x.cond;});
}
function trancheRequests(c,n){
  if(!c)return [];
  return S.requests.filter(function(r){
    return r.contractId===c.id&&Number(r.tranche)===Number(n);
  });
}
/* Заявка на конкретный транш: контракт, сумма, валюта и статья уже заполнены */
function newTrancheRequest(c,n){
  if(!c)return;
  var tr=tranches(c).filter(function(x){return x.n===n;})[0];
  if(!tr)return;
  S.tab="requests";
  editRequest(null,{
    contractId:c.id, tranche:String(n), code:c.code||"",
    currency:c.currency||"EUR", rate:Number(c.rate)||10.81,
    company:(S.comp&&S.comp!=="all")?S.comp:'ҶДММ «Мармарӣ»',
    purposeShort:"транши "+n+" аз рӯи шартномаи № "+c.no,
    items:[{name:"Транш "+n+(tr.cond?" — "+tr.cond:"")+" (шартномаи № "+c.no+")",
            unit:c.currency||"", qty:1, price:tr.amount}]
  });
}

/* ── «+ Транш» прямо из карточки контракта ── */
function addTranche(c){
  if(!c)return;
  var tr=tranches(c);
  var planned=tr.reduce(function(s,x){return s+x.amount;},0);
  var rest=Math.max(0,(Number(c.invoice)||0)-planned);
  modal({
    title:"Транши нав · шартнома № "+c.no,
    body:'<div class="fgrid"><div><label class="f">Шарт · условие / сана</label>'+
      '<input id="tCond" placeholder="Пас аз боркашонӣ / 15.12.2026"></div>'+
      '<div><label class="f">Маблағ, '+esc(c.currency||"")+'</label>'+
      '<input id="tSum" class="num" inputmode="decimal" value="'+(rest?Math.round(rest*100)/100:"")+'"></div></div>'+
      '<p class="hint">Это будет транш № '+(tr.length+1)+'. По графику уже '+nf(planned,2)+" из "+
      nf(c.invoice,2)+" "+esc(c.currency||"")+(rest?", не распределено "+nf(rest,2):"")+".</p>",
    okText:"Илова кардан",
    onOpen:function(root){root.querySelector("#tCond").focus();},
    onOk:function(root){
      var cond=root.querySelector("#tCond").value.trim();
      var sum=Number(String(root.querySelector("#tSum").value).replace(/\s/g,"").replace(",","."))||0;
      if(!cond&&!sum){toast("Шарт ё маблағро нависед · укажите условие или сумму",true);return false;}
      var d=JSON.parse(JSON.stringify(c));
      d.plan=(c.plan||[]).concat([{cond:cond,amount:sum}]);
      delete d.payments;
      if(OFFLINE){c.plan=d.plan;localSave();render();toast("Транш илова шуд");return;}
      send("saveContract",{contract:d},"Транш илова шуд · транш добавлен");
    }
  });
}

/* ── Редактор платежей: одна и та же таблица в форме контракта, в форме
   дархоста и в окне «+ Пардохт». Старые платежи — список с × (удаление при
   сохранении), новые — строки «сана · маблағ · курс · дархост», «+ Пардохт»
   добавляет ещё строку: транши 2-3 раза вносятся за один раз. ──
   cfg: box, add (селекторы), pays (внесённые), cur(), rate(), reqs() — список
   дархостов для выбора, или fixedReq — id одного дархоста, sum(paid,tjs,n) */
function payEditor(root,cfg){
  var old=(cfg.pays||[]).slice().sort(byDate),del={},neu=[];
  var box=root.querySelector(cfg.box);
  var tjsOf=function(p){return Number(p.tjs)||(Number(p.amount)||0)*(Number(p.rate)||0);};
  var read=function(){
    [].forEach.call(box.querySelectorAll(".newpay"),function(row){
      var x=neu[Number(row.dataset.i)],g=function(k){var e=row.querySelector('[data-k="'+k+'"]');return e?e.value:"";};
      x.date=g("date");x.amount=cellNum(g("amount"));x.rate=cellNum(g("rate"));
      x.requestId=cfg.fixedReq||g("req");
    });
  };
  var sum=function(){
    var paid=0,tj=0;
    old.forEach(function(p){if(!del[p.id]){paid+=Number(p.amount)||0;tj+=tjsOf(p);}});
    neu.forEach(function(p){paid+=p.amount||0;tj+=(p.amount||0)*(p.rate||0);});
    var el=box.querySelector(".paysum"); if(el)el.innerHTML=cfg.sum(paid,tj,neu.length);
  };
  var draw=function(){
    var cur=cfg.cur(),rq=cfg.fixedReq?[]:(cfg.reqs?cfg.reqs():[]);
    var reqOpts=function(v){return '<option value="">— бе дархост —</option>'+rq.map(function(r){
      return '<option value="'+esc(r.id)+'"'+(r.id===v?" selected":"")+">№ "+esc(r.number)+"</option>";}).join("");};
    var cols=cfg.fixedReq?"140px 1fr 110px 30px":"140px 1fr 100px 1fr 30px";
    box.innerHTML=(old.length?'<table class="grid trgrid"><thead><tr><th>Сана</th><th class=r>Маблағ</th>'+
      '<th class=r>Курс</th><th class=r>Сомонӣ</th>'+(cfg.fixedReq?"":"<th>Дархост</th>")+"<th></th></tr></thead><tbody>"+
      old.map(function(p){
        var rr=p.requestId?findReq(p.requestId):null,dl=!!del[p.id];
        return "<tr"+(dl?' style="opacity:.45;text-decoration:line-through"':"")+"><td>"+dRu(p.date)+
          '</td><td class="r num">'+nf(p.amount,2)+'</td><td class="r num">'+nf(p.rate,4)+'</td><td class="r num">'+
          nf(tjsOf(p),2)+"</td>"+(cfg.fixedReq?"":"<td>"+(rr?"№ "+esc(rr.number):"—")+"</td>")+'<td class="r">'+
          (p.id?'<button type="button" class="x" data-pdel="'+esc(p.id)+'" title="'+(dl?"Бекор · вернуть":"Нест кардан")+'">'+(dl?"↶":"×")+"</button>":"")+
          "</td></tr>";
      }).join("")+"</tbody></table>":"")+
      (neu.length?'<div class="hint" style="margin-top:8px">Пардохти нав · новые платежи (сана · маблағ, '+esc(cur)+" · курс"+
        (cfg.fixedReq?"":" · дархост")+")</div>":"")+
      neu.map(function(p,i){
        return '<div class="fgrid newpay" data-i="'+i+'" style="margin-top:6px;grid-template-columns:'+cols+'">'+
          '<input type="date" data-k="date" value="'+esc(p.date)+'">'+
          '<input data-k="amount" class="num" inputmode="decimal" placeholder="Маблағ, '+esc(cur)+'" value="'+(p.amount?planCell(p.amount):"")+'">'+
          '<input data-k="rate" class="num" inputmode="decimal" placeholder="Курс" value="'+(p.rate?planCell(p.rate):"")+'">'+
          (cfg.fixedReq?"":'<select data-k="req">'+reqOpts(p.requestId)+"</select>")+
          '<button type="button" class="x" data-ndel="'+i+'" title="Убрать">×</button></div>';
      }).join("")+
      (!old.length&&!neu.length?'<p class="hint">Пардохт сабт нашудааст · платежей нет</p>':"")+
      '<p class="hint paysum" style="margin-top:8px"></p>';
    sum();
    [].forEach.call(box.querySelectorAll("[data-pdel]"),function(b){b.onclick=function(){read();
      var id=b.dataset.pdel; if(del[id])delete del[id]; else del[id]=1; draw();};});
    [].forEach.call(box.querySelectorAll("[data-ndel]"),function(b){b.onclick=function(){read();neu.splice(Number(b.dataset.ndel),1);draw();};});
    // при вводе только пересчитываем итог: перерисовка сбила бы фокус и дату
    [].forEach.call(box.querySelectorAll(".newpay input,.newpay select"),function(inp){
      inp.oninput=function(){read();sum();}; inp.onchange=function(){read();sum();};});
  };
  var addRow=function(){
    read();
    var rq=cfg.fixedReq?[]:(cfg.reqs?cfg.reqs():[]);
    neu.push({date:new Date().toISOString().slice(0,10),amount:0,rate:Number(cfg.rate())||0,
      requestId:cfg.fixedReq||(rq.length===1?rq[0].id:"")});
    draw();
    var a=box.querySelectorAll('.newpay [data-k="amount"]'); if(a.length)a[a.length-1].focus();
  };
  if(cfg.add)root.querySelector(cfg.add).onclick=addRow;
  if(cfg.startRow)neu.push({date:new Date().toISOString().slice(0,10),amount:cfg.startAmount||0,rate:Number(cfg.rate())||0,
    requestId:cfg.fixedReq||cfg.startReq||""});
  draw();
  return {
    get:function(){read();return {add:neu.filter(function(p){return p.amount>0;}),del:Object.keys(del)};},
    sum:sum,
    redraw:function(){read();draw();}
  };
}
/* проверка новых платежей перед сохранением */
function payCheck(pays){
  for(var i=0;i<pays.add.length;i++){
    if(!pays.add[i].date){toast("Санаи пардохтро нависед · укажите дату платежа",true);return false;}
    if(!pays.add[i].rate){toast("Курси пардохтро нависед · укажите курс платежа",true);return false;}
  }
  return true;
}
/* запись: сначала удаления, потом новые — по одному, затем перезагрузка */
function savePays(conId,pays){
  var c=findCon(conId),n0=((c&&c.payments)||[]).length-pays.del.length;
  if(OFFLINE){
    if(!c)return Promise.resolve();
    c.payments=(c.payments||[]).filter(function(p){return pays.del.indexOf(p.id)<0;}).concat(pays.add.map(function(p,k){
      return {id:"p"+Date.now().toString(36)+k,amount:p.amount,rate:p.rate,tjs:p.amount*p.rate,date:p.date,
        note:"Пардохти "+(n0+k+1)+"-ум",requestId:p.requestId||""};}));
    localSave();render();toast("Пардохтҳо сабт шуданд · платежи записаны");return Promise.resolve();
  }
  var chain=Promise.resolve();
  pays.del.forEach(function(id){chain=chain.then(function(){return apiPost("deletePayment",{paymentId:id});});});
  pays.add.forEach(function(p,k){chain=chain.then(function(){return apiPost("addPayment",{contractId:conId,amount:p.amount,
    rate:p.rate,date:p.date,requestId:p.requestId||"",note:"Пардохти "+(n0+k+1)+"-ум"});});});
  return chain.then(function(){toast("Пардохтҳо сабт шуданд · платежи записаны: +"+pays.add.length+
      (pays.del.length?" / −"+pays.del.length:""));return reload();})
    .catch(function(e){toast("Платёж не записан: "+(e.message||e),true);return reload();});
}
/* сумма заявки и оплаты по ней: в валюте контракта, если совпадает, иначе в сомони */
function reqPaySum(r,c,paid,tj,n){
  var same=c&&normCur(c.currency)===normCur(r.currency);
  var tot=same?reqTotalCur(r):reqTotalTjs(r),got=same?paid:tj,u=same?(c.currency||""):"сомонӣ";
  var rest=tot-got;
  return 'Маблағи дархост: <b class="num">'+nf(tot,2)+" "+esc(u)+"</b> · пардохтшуда: <b class=\"num\">"+nf(got,2)+
    "</b> · "+(rest< -0.005?'<span style="color:var(--no)">зиёд: <b class="num">'+nf(-rest,2)+"</b></span>"
      :'бақия: <b class="num" style="color:'+(rest>0.005?"var(--wait)":"var(--ok)")+'">'+nf(rest,2)+"</b>")+
    (same?' · ба сомонӣ: <b class="num">'+nf(tj,2)+"</b>":"");
}

/* ── «+ Пардохт»: платёж по контракту, привязанный к заявке ──
 * Иҷроиш бюджета считается по заявкам, поэтому платёж по возможности
 * привязывается к заявке; без неё он виден в контракте, но не в бюджете. */
function addPayment(c,reqId){
  if(!c)return;
  var reqs=S.requests.filter(function(r){return r.contractId===c.id;});
  var fixed=reqId?findReq(reqId):null, ed=null;
  var paidC=(c.payments||[]).reduce(function(s,p){return s+(Number(p.amount)||0);},0);
  modal({
    title:"Пардохт · "+(fixed?"дархости № "+esc(fixed.number)+" · ":"")+"шартнома № "+esc(c.no),
    body:'<div id="pyBox"></div>'+
      '<button class="btn sm" type="button" id="pyAdd" style="margin-top:8px">+ Пардохт · ещё платёж</button>'+
      '<p class="hint" style="margin-top:8px">Если оплата шла траншами — нажмите «+» и внесите каждую дату и сумму отдельно. '+
      (fixed?"Платежи войдут в иҷроиш бюджета по статье и цеху этой заявки."
        :"Без заявки платёж будет виден в контракте, но в бюджет не попадёт.")+"</p>",
    okText:"Сабт кардан",
    onOpen:function(root){
      ed=payEditor(root,{box:"#pyBox",add:"#pyAdd",pays:[],startRow:true,
        cur:function(){return c.currency||"";},rate:function(){return c.rate;},
        fixedReq:fixed?fixed.id:"",reqs:function(){return reqs;},startReq:reqs.length===1?reqs[0].id:"",
        sum:function(paid,tj){
          var bal=(Number(c.invoice)||0)-paidC-paid;
          return "Ҳамагӣ нав: <b class=\"num\">"+nf(paid,2)+" "+esc(c.currency||"")+"</b> · ба сомонӣ: <b class=\"num\">"+nf(tj,2)+
            "</b> · бақияи шартнома пас аз ин: <b class=\"num\">"+nf(bal,2)+"</b>";
        }});
    },
    onOk:function(){
      var pays=ed.get();
      if(!pays.add.length){toast("Маблағро нависед · укажите сумму",true);return false;}
      if(!payCheck(pays))return false;
      savePays(c.id,pays);
    }
  });
}

function delPayment(c,payId){
  if(!c)return;
  var p=(c.payments||[]).filter(function(x){return x.id===payId;})[0];
  if(!p)return;
  modal({
    title:"Нест кардани пардохт",
    danger:true,
    body:"<p>"+esc(p.note||"Пардохт")+" · "+dRu(p.date)+" · <b>"+nf(p.amount,2)+" "+esc(c.currency||"")+
      "</b> аз шартномаи № "+esc(c.no)+" нест карда мешавад.</p>"+
      '<p class="hint">Сумма уйдёт и из оплаченного по контракту, и из иҷроиш бюджета.</p>',
    okText:"Нест кардан",
    onOk:function(){
      if(OFFLINE){c.payments=c.payments.filter(function(x){return x.id!==payId;});localSave();render();return;}
      send("deletePayment",{paymentId:payId},"Пардохт нест карда шуд");
    }
  });
}

function trancheLabel(c,n){
  var tr=tranches(c);
  for(var i=0;i<tr.length;i++)if(tr[i].n===Number(n))
    return "Транш "+tr[i].n+(tr[i].cond?" — "+tr[i].cond:"")+
      (tr[i].amount?" · "+nf(tr[i].amount,2)+" "+(c.currency||""):"");
  return n?"Транш "+n:"";
}


/* ═══ протоколҳои ҷаласаи Шӯрои директорон ═══
 * Решение совета — основание для контрактов: контракт ссылается на протокол,
 * и в карточке протокола видно, что по нему пошло в работу. */
function protoList(){
  return (S.protocols||[]).filter(function(x){return inScope(x.company)&&inDates(x.date);})
    .sort(byDateDesc);
}
function findProto(id){
  var l=S.protocols||[];
  for(var i=0;i<l.length;i++)if(l[i].id===id)return l[i];
  return null;
}
function protoContracts(id){
  return S.contracts.filter(function(c){return String(c.protocolId||"")===String(id)&&conInScope(c);});
}

function renderProtocols(){
  var list=protoList();
  var h='<section class="panel"><div class="bhead"><div>'+
    "<h2>Протоколҳои ҷаласаи Шӯрои директорон</h2>"+
    '<p>'+esc(S.comp==="all"?"ҳамаи ташкилотҳо · все организации":S.comp)+"</p></div>"+
    '<div class="btools"><button class="btn" id="newProto">+ Протоколи нав</button></div></div>';

  if(!list.length){
    h+='<p class="hint" style="padding:18px 20px">Протокол сабт нашудааст · протоколов пока нет. '+
       "Нажмите «+ Протоколи нав», чтобы внести решение совета.</p></section>";
    return h;
  }

  h+='<div class="tablewrap"><table class="grid"><thead><tr><th>№</th><th>Сана</th>'+
    "<th>Мавзӯъ</th><th class=r>Шартномаҳо</th><th>Ҳуҷҷат</th></tr></thead><tbody>"+
    list.map(function(x){
      var cs=protoContracts(x.id);
      return '<tr class="clickrow" data-proto="'+esc(x.id)+'"><td class=mono>'+esc(x.number)+"</td>"+
        "<td>"+dRu(x.date)+"</td><td>"+esc(x.subject||"—")+"</td>"+
        '<td class="r">'+(cs.length||"—")+"</td>"+
        "<td>"+(x.fileUrl?'<a href="'+esc(x.fileUrl)+'" target="_blank" rel="noopener">кушодан</a>':"—")+
        "</td></tr>";
    }).join("")+"</tbody></table></div>"+
    '<p class="hint bhint">Сатрро пахш кунед · нажмите строку, чтобы открыть протокол</p></section>';
  return h;
}

function openProto(id){
  var x=findProto(id); if(!x)return;
  var cs=protoContracts(id);
  var h='<dl class="kv"><div><dt>Рақам</dt><dd class="mono">'+esc(x.number)+"</dd></div>"+
    "<div><dt>Сана</dt><dd>"+dRu(x.date)+"</dd></div>"+
    "<div><dt>Ташкилот</dt><dd>"+esc(x.company||"—")+"</dd></div></dl>"+
    (x.subject?"<h4 class=dh>Мавзӯъ · тема</h4><p>"+esc(x.subject)+"</p>":"")+
    (x.decisions?"<h4 class=dh>Қарорҳо · решения</h4><p class=pre>"+esc(x.decisions)+"</p>":"")+
    (x.fileUrl?'<p><a href="'+esc(x.fileUrl)+'" target="_blank" rel="noopener">'+
      esc(x.fileName||"ҳуҷҷат")+"</a></p>":"")+
    "<h4 class=dh>Шартномаҳои аз рӯи ин протокол</h4>"+
    (cs.length?'<div class="tablescroll"><table class="grid"><thead><tr><th>№</th>'+
      "<th>Интиқолдиҳанда</th><th class=r>Маблағ</th></tr></thead><tbody>"+
      cs.map(function(c){
        return "<tr><td class=mono>"+esc(c.no)+"</td><td>"+esc(c.supplier||"")+"</td>"+
          '<td class="r">'+nf(c.invoice,2)+" "+esc(c.currency||"")+"</td></tr>";
      }).join("")+"</tbody></table></div>"
     :'<p class="hint">Шартнома пайваст нашудааст · контрактов по этому протоколу нет. '+
      "Привязать можно в карточке контракта, поле «Протокол».</p>");

  modal({
    title:"Протоколи № "+x.number,
    wide:true,
    body:h,
    okText:"Таҳрир",
    onOk:function(){ setTimeout(function(){editProto(x);},0); }
  });
}

function editProto(x){
  var d=x?JSON.parse(JSON.stringify(x)):{id:"",number:"",date:new Date().toISOString().slice(0,10),
    company:(S.comp&&S.comp!=="all")?S.comp:"",subject:"",decisions:"",fileUrl:"",fileName:""};
  modal({
    title:x?"Таҳрири протокол":"Протоколи нав",
    wide:true,
    body:'<div class="fgrid">'+
      '<div><label class="f">Рақам</label><input id="pNum" value="'+esc(d.number)+'"></div>'+
      '<div><label class="f">Сана</label><input id="pDate" type="date" value="'+esc(d.date)+'"></div>'+
      '<div><label class="f">Ташкилот</label><select id="pComp">'+companyOptions(d.company)+"</select></div></div>"+
      '<div><label class="f">Мавзӯъ · тема</label><input id="pSubj" value="'+esc(d.subject)+'"></div>'+
      '<div><label class="f">Қарорҳо · решения</label><textarea id="pDec" rows="5">'+esc(d.decisions)+"</textarea></div>"+
      '<div><label class="f">Истиноди ҳуҷҷат · ссылка на файл</label>'+
      '<input id="pUrl" value="'+esc(d.fileUrl)+'" placeholder="https://drive.google.com/..."></div>'+
      (x?'<button class="btn wide dang" id="pDel" type="button">Протоколро нест кардан</button>':""),
    okText:"Нигоҳ доштан",
    onOpen:function(root,close){
      var del=root.querySelector("#pDel");
      if(del)del.onclick=function(){
        close();
        setTimeout(function(){
          modal({title:"Нест кардани протокол",danger:true,
            body:"<p>Протоколи № <b>"+esc(d.number)+"</b> нест карда мешавад. "+
              "Шартномаҳо мемонанд, вале истинод ба протокол гум мешавад.</p>",
            okText:"Нест кардан",
            onOk:function(){send("deleteProtocol",{protocolId:d.id},"Протокол нест карда шуд");}});
        },0);
      };
    },
    onOk:function(root){
      d.number=root.querySelector("#pNum").value.trim();
      d.date=root.querySelector("#pDate").value;
      d.company=root.querySelector("#pComp").value;
      d.subject=root.querySelector("#pSubj").value.trim();
      d.decisions=root.querySelector("#pDec").value.trim();
      d.fileUrl=root.querySelector("#pUrl").value.trim();
      if(!d.number){toast("Рақами протокол лозим аст · нужен номер",true);return false;}
      send("saveProtocol",{protocol:d},"Протокол сабт шуд");
    }
  });
}


/* ═══ ҳуҷҷатҳои тасдиқкунанда ═══
 * Файл уходит на Диск в base64; в таблице остаётся ссылка. */
var DOC_KINDS = [
  "Супоришномаи пардохтӣ",
  "SWIFT",
  "ГТД",
  "Инвойс",
  "Мақсади истифодабарӣ",
  "Дигар"
];
var DOC_MAX = 8*1024*1024;

function docsBlock(r){
  var list=r.docs||[];
  return '<section class="docs"><h3>Ҳуҷҷатҳои тасдиқкунанда · подтверждающие документы'+
    '<button class="plus" data-act="adddoc" data-id="'+esc(r.id)+'" title="Ҳуҷҷат замима кардан">+</button></h3>'+
    (list.length?'<ul class="doclist">'+list.map(function(d){
      return '<li><span class="kind">'+esc(d.kind||"Ҳуҷҷат")+"</span>"+
        '<a href="'+esc(d.url)+'" target="_blank" rel="noopener">'+esc(d.name||"файл")+"</a>"+
        '<span class="meta">'+(d.size?nf(Math.round(Number(d.size)/1024),0)+" КБ · ":"")+
        esc(d.byName||"")+"</span>"+
        '<button class="x" data-act="deldoc" data-id="'+esc(d.id)+'" title="Нест кардан">×</button></li>';
    }).join("")+"</ul>"
    :'<p class="hint">Ҳуҷҷат замима нашудааст · документов нет. Нажмите «+», чтобы приложить '+
     "супоришнома, SWIFT, ГТД, инвойс или обоснование.</p>")+"</section>";
}

function addDoc(r){
  if(!API){toast("Бе база замима кардан мумкин нест · без базы вложения недоступны",true);return;}
  var pick=!r;
  var reqs=S.requests.filter(function(x){return inScope(x.company);});
  if(pick&&!reqs.length){toast("Аввал дархост созед · сначала создайте заявку",true);return;}
  modal({
    title:"Ҳуҷҷати тасдиқкунанда"+(r?" · дархости № "+r.number:""),
    body:(pick?'<div><label class="f">Дархост · заявка</label><select id="dReq">'+
      reqs.map(function(x){
        return '<option value="'+esc(x.id)+'">№ '+esc(x.number)+" · "+dRu(x.date)+"</option>";
      }).join("")+"</select></div>":"")+
      '<div><label class="f">Навъ · тип</label><select id="dKind">'+
      DOC_KINDS.map(function(k){return '<option value="'+esc(k)+'">'+esc(k)+"</option>";}).join("")+
      "</select></div>"+
      '<div><label class="f">Файл</label><input type="file" id="dFile"></div>'+
      '<p class="hint">PDF, фото или скан — до 8 МБ. Файл ложится в папку «Ҳуҷҷатҳои дархостҳо» '+
      "на Диске рядом с таблицей и открывается по ссылке.</p>",
    okText:"Замима кардан",
    onOk:function(root){
      var f=root.querySelector("#dFile").files[0];
      var kind=root.querySelector("#dKind").value;
      if(pick)r=findReq(root.querySelector("#dReq").value);
      if(!r)return false;
      if(!f){toast("Файл интихоб нашуд · файл не выбран",true);return false;}
      if(f.size>DOC_MAX){toast("Файл калон аст · файл больше 8 МБ",true);return false;}
      S.busy=true;render();
      var fr=new FileReader();
      fr.onload=function(){
        var b64=String(fr.result).split(",")[1]||"";
        apiPost("uploadDoc",{requestId:r.id,kind:kind,name:f.name,
          mime:f.type||"application/octet-stream",data:b64}).then(function(){
          S.busy=false; toast("Ҳуҷҷат замима шуд"); reload();
        }).catch(function(e){
          S.busy=false;render(); toast(e.message||"Замима нашуд",true);
        });
      };
      fr.onerror=function(){S.busy=false;render();toast("Файл хонда нашуд",true);};
      fr.readAsDataURL(f);
    }
  });
}

/* ── документы контракта: договор, спецификация, допсоглашение — любые файлы ── */
var CON_DOC_KINDS=["Шартнома · договор","Замима · спецификация","Созишномаи иловагӣ · допсоглашение","Инвойс","Дигар · другое"];
function conDocsBlock(c){
  var list=(c.docs||[]).slice().sort(function(a,b){return String(a.addedAt).localeCompare(String(b.addedAt));});
  return '<section class="docs"><h3>Ҳуҷҷатҳои шартнома · документы контракта'+
    '<button class="plus" data-act="addcondoc" data-id="'+esc(c.id)+'" title="Замима кардан · приложить файл">+</button></h3>'+
    (list.length?'<ul class="doclist">'+list.map(function(d){
      return '<li><span class="kind">'+esc(d.kind||"")+'</span><a href="'+esc(d.url)+'" target="_blank" rel="noopener">'+
        esc(d.name)+'</a><span class="meta">'+(d.size?nf(d.size/1024,0)+" КБ · ":"")+dRu(d.addedAt)+
        (d.byName?" · "+esc(d.byName):"")+'</span><button class="x" data-act="deldoc" data-id="'+esc(d.id)+
        '" title="Нест кардан">×</button></li>';
    }).join("")+"</ul>"
    :'<p class="hint">Файл замима нашудааст. Нажмите «+», чтобы приложить договор, спецификацию '+
     "или допсоглашение — PDF, Word, Excel, скан или фото.</p>")+"</section>";
}
function uploadConFile(conId,f,kind){
  return readBuf(f).then(function(buf){
    var bytes=new Uint8Array(buf),bin="",CH=0x8000;
    for(var i=0;i<bytes.length;i+=CH)bin+=String.fromCharCode.apply(null,bytes.subarray(i,i+CH));
    return apiPost("uploadDoc",{contractId:conId,kind:kind,name:f.name,
      mime:f.type||"application/octet-stream",data:btoa(bin)});
  });
}
function addConDoc(c,preset,after){
  if(!API){toast("Бе база замима кардан мумкин нест · без базы вложения недоступны",true);return;}
  if(serverOld()){toast(OLD_SERVER_MSG,true);return;}
  preset=preset||[];
  modal({
    title:"Ҳуҷҷати шартнома · № "+(c.no||""),
    onCancel:after||null,
    body:'<div><label class="f">Навъ · тип</label><select id="dKind">'+
      CON_DOC_KINDS.map(function(k){return '<option value="'+esc(k)+'">'+esc(k)+"</option>";}).join("")+
      "</select></div>"+
      (preset.length?'<div><label class="f">Файл</label><p class="acc"><b>'+
        preset.map(function(f){return esc(f.name);}).join("<br>")+"</b></p></div>"
      :'<div><label class="f">Файлҳо · можно несколько</label><input type="file" id="dFile" multiple '+
      'accept=".pdf,.doc,.docx,.xls,.xlsx,.jpg,.jpeg,.png,.zip,.rar,.txt,.rtf,.odt"></div>')+
      '<p class="hint">PDF, Word, Excel, скан или фото — до 8 МБ каждый. Файлы ложатся в ту же папку на Диске, '+
      "что и документы заявок, и открываются по ссылке.</p>",
    okText:"Замима кардан",
    onOk:function(root){
      var files=preset.length?preset:[].slice.call(root.querySelector("#dFile").files||[]);
      var kind=root.querySelector("#dKind").value;
      if(!files.length){toast("Файл интихоб нашуд · файл не выбран",true);return false;}
      var big=files.filter(function(f){return f.size>DOC_MAX;});
      if(big.length){toast("Файл калон аст (больше 8 МБ): "+big.map(function(f){return f.name;}).join(", "),true);return false;}
      S.busy=true;render();
      var done=0,fail=[];
      // по одному: Apps Script не любит параллельные записи в лист
      var next=function(i){
        if(i>=files.length){
          S.busy=false;
          toast(fail.length?"Замима нашуд: "+fail.join(", "):"Замима шуд · приложено файлов: "+done,!!fail.length);
          reload().then(function(){if(after)after();});return;
        }
        var f=files[i],fr=new FileReader();
        fr.onload=function(){
          apiPost("uploadDoc",{contractId:c.id,kind:kind,name:f.name,
            mime:f.type||"application/octet-stream",data:String(fr.result).split(",")[1]||""})
            .then(function(){done++;next(i+1);})
            .catch(function(e){fail.push(f.name+" ("+(e.message||"хатогӣ")+")");next(i+1);});
        };
        fr.onerror=function(){fail.push(f.name);next(i+1);};
        fr.readAsDataURL(f);
      };
      next(0);
    }
  });
}

function delDoc(id){
  modal({
    title:"Нест кардани ҳуҷҷат",
    danger:true,
    body:"<p>Ҳуҷҷат аз дархост ва аз Диск нест карда мешавад.</p>",
    okText:"Нест кардан",
    onOk:function(){ send("deleteDoc",{docId:id},"Ҳуҷҷат нест карда шуд"); }
  });
}


/* ═══ вкладка «+ Ҳуҷҷатҳо»: что приложено к каждой заявке ═══
 * Строка — заявка, столбец — вид документа. Пустая клетка сразу показывает,
 * чего не хватает: SWIFT после оплаты, ГТД после растаможки и т.д. */
function renderDocs(){
  var reqs=S.requests.filter(function(r){return inScope(r.company)&&inCeh(r)&&inDates(r.date);})
    .sort(byDateDesc);
  var kinds=DOC_KINDS;
  var h='<section class="panel"><div class="bhead"><div>'+
    "<h2>Ҳуҷҷатҳои тасдиқкунанда</h2>"+
    "<p>Супоришномаи пардохтӣ, SWIFT, ГТД, инвойс, мақсади истифодабарӣ — аз рӯи ҳар дархост</p></div>"+
    '<div class="btools"><button class="btn" id="newDoc">+ Ҳуҷҷат замима кардан</button></div></div>';
  if(!reqs.length){
    return h+'<p class="hint" style="padding:18px 20px">Дархост нест · заявок пока нет — '+
      "документы прикладываются к заявке.</p></section>";
  }
  h+='<div class="tablewrap scrollx"><table class="grid docgrid"><thead><tr><th>Дархост</th><th>Сана</th>'+
    "<th>Ҳолат</th>"+kinds.map(function(k){return '<th class="c">'+esc(k)+"</th>";}).join("")+
    '<th></th></tr></thead><tbody>'+
    reqs.map(function(r){
      var docs=r.docs||[];
      return '<tr><td class=mono><a href="#" class="trlink" data-req="'+esc(r.id)+'">№ '+esc(r.number)+"</a></td>"+
        "<td>"+dRu(r.date)+"</td><td>"+esc((STATUS[derivedStatus(r)]||{}).short||"")+"</td>"+
        kinds.map(function(k){
          var ds=docs.filter(function(d){return (d.kind||"Дигар")===k;});
          return '<td class="c">'+(ds.length?ds.map(function(d){
            return '<span class="dcell"><a class="dok" href="'+esc(d.url)+'" target="_blank" rel="noopener" title="'+
              esc(d.name||"")+'">✓</a><button class="x" data-act="deldoc" data-id="'+esc(d.id)+
              '" title="Нест кардан · удалить '+esc(d.name||"")+'">×</button></span>';
          }).join(" "):'<span class="dno">—</span>')+"</td>";
        }).join("")+
        '<td class="r"><button class="plus" data-act="adddoc" data-id="'+esc(r.id)+
        '" title="Ба ин дархост ҳуҷҷат замима кардан">+</button></td></tr>';
    }).join("")+"</tbody></table></div>"+
    '<p class="hint bhint">✓ — ҳуҷҷат замима шудааст (пахш кунед, кушода мешавад) · '+
    "— ещё не приложен · × рядом с галочкой удаляет файл · «+» в строке прикладывает документ</p></section>";
  return h;
}


/* ═══ журнал: кто, когда и что сделал ═══ */
var LOG_ACTIONS = {
  login:"Даромад · вход", logout:"Баромад · выход", changePassword:"Ивази рамз · смена пароля",
  saveContract:"Шартнома сабт шуд · контракт сохранён", deleteContract:"Шартнома нест шуд · контракт удалён",
  saveRequest:"Дархост сабт шуд · заявка сохранена", submitRequest:"Ба мувофиқа фиристода шуд · отправлена",
  deleteRequest:"Дархост нест шуд · заявка удалена",
  decide:"Қарор · решение", markPaid:"Пардохт қайд шуд · оплата отмечена",
  importRegistry:"Импорт аз Excel", saveBudget:"Нақшаи буҷет · план бюджета",
  saveProtocol:"Протокол сабт шуд · сохранён", deleteProtocol:"Протокол нест шуд · удалён",
  uploadDoc:"Ҳуҷҷат замима шуд · документ приложен", deleteDoc:"Ҳуҷҷат нест шуд · документ удалён"
};
function logTime(iso){
  var d=new Date(iso); if(isNaN(d.getTime()))return esc(String(iso||""));
  function z(n){return (n<10?"0":"")+n;}
  return z(d.getDate())+"."+z(d.getMonth()+1)+"."+d.getFullYear()+" "+z(d.getHours())+":"+z(d.getMinutes());
}
function isAdminMe(){ return !!(S.session&&S.session.role&&S.session.role.admin); }
/* вкладка «Журнал» есть только у администратора; при входе в неё тянем свежие записи */
function syncAdminTabs(){
  var t=document.querySelector('#tabs [data-tab="log"]');
  if(t)t.hidden=!isAdminMe();
  if(S.tab==="log"&&!isAdminMe())S.tab="budget";
}
function loadLog(){
  if(!API||!isAdminMe())return;
  apiPost("getLog",{}).then(function(j){
    if(j.state)applyState(j.state);
    if(S.tab==="log")render();
  }).catch(function(){});
}
function renderLog(){
  var all=S.log||[];
  var people=[];
  all.forEach(function(x){var n=x.byName||"—";if(people.indexOf(n)<0)people.push(n);});
  people.sort(function(a,b){return a.localeCompare(b,"ru");});
  var who=S.logWho||"all";
  var list=all.filter(function(x){return (who==="all"||(x.byName||"—")===who)&&inDates(x.at);});
  var h='<section class="panel"><div class="bhead"><div><h2>Журнал</h2>'+
    "<p>Кӣ, кай ва чӣ кор кард · кто, когда и что сделал — последние "+all.length+" действий</p></div>"+
    '<div class="btools"><select id="logWho"><option value="all">Ҳама · все</option>'+
    people.map(function(n){
      return '<option value="'+esc(n)+'"'+(n===who?" selected":"")+">"+esc(n)+"</option>";
    }).join("")+"</select></div></div>";
  if(!all.length){
    return h+'<p class="hint" style="padding:18px 20px">Журнал холӣ аст · записей пока нет. '+
      "Они появятся после первого действия на сайте.</p></section>";
  }
  h+='<div class="tablewrap scrollx"><table class="grid loggrid"><thead><tr><th>Вақт</th><th>Кӣ</th>'+
    "<th>Амал</th><th>Объект</th><th>Тафсилот</th></tr></thead><tbody>"+
    list.map(function(x){
      return "<tr><td class=mono>"+logTime(x.at)+"</td><td>"+esc(x.byName||"—")+"</td>"+
        "<td>"+esc(LOG_ACTIONS[x.action]||x.action||"")+"</td>"+
        "<td>"+esc(x.object||"")+"</td><td>"+esc(x.details||"")+"</td></tr>";
    }).join("")+"</tbody></table></div></section>";
  return h;
}

/* Строка статьи: своё плюс подстатьи, как «1 000» в таблице холдинга —
   итог по группе, а не отдельный расход. */
/* mp/mf — по месяцам из bPeriods(): при периоде на два года 24 месяца */
function budgetLine(c){
  var mp=[],mf=[],plan=0,fact=0,kids=childrenOf(c.code);
  bPeriods().forEach(function(q){
    var p=planOf(c.code,q.m,q.y),f=factOf(c.code,q.m,q.y);
    kids.forEach(function(k){p+=planOf(k.code,q.m,q.y);f+=factOf(k.code,q.m,q.y);});
    mp.push(p); mf.push(f); plan+=p; fact+=f;
  });
  var pipe=pipelineOf(c.code);
  kids.forEach(function(k){pipe+=pipelineOf(k.code);});
  return {c:c,plan:plan,fact:fact,mp:mp,mf:mf,pipe:pipe,group:!!c.group,sub:!!c.parent};
}
function budgetTotals(rows){
  var n=bPeriods().length,tot={plan:0,fact:0,pipe:0,mp:[],mf:[]};
  for(var m=0;m<n;m++){tot.mp[m]=0;tot.mf[m]=0;}
  rows.forEach(function(r){
    if(r.sub)return;   // подстатьи уже в группе
    tot.plan+=r.plan; tot.fact+=r.fact; tot.pipe+=r.pipe;
    for(var m=0;m<n;m++){tot.mp[m]+=r.mp[m];tot.mf[m]+=r.mf[m];}
  });
  return tot;
}
/* подпись месяца: «Январ», а при нескольких годах — «Январ 2027» */
function periodLabel(q){
  return MONTHS_TJ[q.m-1]+(bYears().length>1?" "+q.y:"");
}
function renderBudget(){
  var years={},nowY=new Date().getFullYear();
  years[nowY]=1; years[S.bYear]=1;
  S.budget.forEach(function(b){if(b.year)years[b.year]=1;});
  S.requests.forEach(function(r){var t=monthOf(r.date);if(t)years[t.year]=1;});
  var ylist=Object.keys(years).map(Number).sort();

  var rows=BUDGET_CODES.map(budgetLine);

  /* В итог берём только верхний уровень: иначе подстатьи сосчитались бы дважды */
  var tot=budgetTotals(rows);

  var mode=S.bMode==="months"?"months":"year";
  var head='<div class="bhead">'+
    '<div><p class="borg">'+esc(S.comp==="all"?"Ҳамаи ташкилотҳо":S.comp)+"</p>"+
    "<h2>Маълумот оиди рафти иҷрои буҷет дар "+(bYears().length>1?"солҳои ":"соли ")+esc(yearsLabel())+"</h2>"+
    (S.ceh!=="all"?'<p class="bceh">'+esc(S.ceh)+"</p>":"")+
    (dActive()?'<p class="bceh">Давра · период: '+esc(dLabel())+"</p>":"")+"</div>"+
    '<div class="btools">'+

    '<select id="bYear"'+(bYears().length>1?' disabled title="Годы заданы периодом в фильтре «Сана»"':"")+'>'+ylist.map(function(y){
      return '<option value="'+y+'"'+(y===Number(S.bYear)?" selected":"")+">"+y+"</option>";
    }).join("")+"</select>"+
    '<div class="seg"><button data-bmode="year" aria-pressed="'+(mode==="year")+'">Сол</button>'+
    '<button data-bmode="months" aria-pressed="'+(mode==="months")+'">Моҳҳо</button></div>'+
    '<button class="btn" id="bCodes">Моддаҳо · статьи</button>'+
    '<button class="btn" id="bCehs">Сехҳо · цеха</button>'+
    '<button class="btn" id="bEdit">Нақшаро таҳрир кардан</button></div></div>';

  var body = mode==="year" ? budgetYear(rows,tot) : budgetMonths(rows,tot);

  var hint='<p class="hint bhint">Сатрро пахш кунед — шартномаҳо ва дархостҳои он · '+
    "нажмите строку, чтобы увидеть контракты и заявки статьи</p>";
  var orphan=codesNoCode();
  var note=orphan>0?'<p class="hint bnote">Дархостҳо бе рамзи буҷет: '+nf(orphan,2)+
    ' сомонӣ — в бюджет не попадают. <button class="linkbtn" id="fixCodes">Рамз гузоштан · '+
    "проставить статьи</button></p>":"";
  /* оплаты, которым не нашлась статья: контракт без статьи, а у заявок разные или никаких */
  var lost={sum:0,cons:{}};
  factEntries().forEach(function(e){
    if(e.code||!factInScope(e))return;
    var t=monthOf(e.date);if(!t||!inBYears(t.year)||!inDates(e.date))return;
    lost.sum+=e.tjs;if(e.con)lost.cons[e.con]=1;
  });
  if(lost.sum>0)note+='<p class="hint bnote">Пардохтҳо бе рамзи буҷет: '+nf(lost.sum,2)+' сомонӣ ('+
    Object.keys(lost.cons).length+' шартнома) — оплаты по контрактам без статьи в иҷроиш не попадают. '+
    'Укажите статью в карточке контракта.</p>';

  return '<section class="panel budget">'+head+body+
    (S.bMode==="months"?"":hint)+note+"</section>";
}

function pct(f,p){ return p>0?(f/p*100):(f>0?null:0); }
function pctCell(f,p){
  var v=pct(f,p);
  if(v===null)return '<td class="r muted">—</td>';
  var cls=v>100?"over":(v>=90?"ok":"");
  return '<td class="r pct '+cls+'">'+nf(v,1)+" %</td>";
}
function diffCell(d){
  return '<td class="r '+(d<0?"over":"")+'">'+nf(d,2)+"</td>";
}

function budgetYear(rows,tot){
  var h='<table class="grid bgrid"><thead>'+
    '<tr><th rowspan=2>КОД</th><th rowspan=2>Номгӯй</th>'+
    '<th colspan=4 class="c yr">'+(bYears().length>1?"Солҳои ":"Соли ")+esc(yearsLabel())+"</th>"+
    '<th rowspan=2 class="r">Дар раванд</th></tr>'+
    '<tr><th class=r>Нақша</th><th class=r>Иҷроиш</th><th class=r>Фарқият</th>'+
    '<th class="r pcth">Иҷроиш бо %</th></tr></thead><tbody>';
  rows.forEach(function(r){
    h+='<tr class="clickrow'+(r.sub?" lvl2":" grp")+
       '" data-code="'+r.c.code+'"><td class=mono>'+esc(codeLabel(r.c.code))+"</td>"+
       "<td>"+esc(r.c.name)+'<span class="sub">'+esc(r.c.ru)+"</span></td>"+
       '<td class="r">'+nf(r.plan,2)+"</td>"+
       '<td class="r">'+nf(r.fact,2)+"</td>"+
       diffCell(r.plan-r.fact)+pctCell(r.fact,r.plan)+
       '<td class="r muted">'+(r.pipe?nf(r.pipe,2):"—")+"</td></tr>";
  });
  h+='</tbody><tfoot><tr><td></td><td>Ҳамагӣ</td>'+
     '<td class="r">'+nf(tot.plan,2)+"</td>"+
     '<td class="r">'+nf(tot.fact,2)+"</td>"+
     diffCell(tot.plan-tot.fact)+pctCell(tot.fact,tot.plan)+
     '<td class="r">'+(tot.pipe?nf(tot.pipe,2):"—")+"</td></tr></tfoot></table>";
  return '<div class="tablewrap">'+h+"</div>";
}

function budgetMonths(rows,tot){
  var P=bPeriods(),n=P.length;
  var h='<table class="grid bgrid months"><thead><tr><th rowspan=2>Рамз</th><th rowspan=2>Номгӯй</th>';
  for(var m=0;m<n;m++)h+='<th colspan=2 class="r mgrp">'+esc(periodLabel(P[m]))+"</th>";
  h+='<th colspan=2 class="r mgrp">Ҳамагӣ</th></tr><tr>';
  for(m=0;m<n;m++)h+='<th class="r sm">Нақша</th><th class="r sm">Иҷроиш</th>';
  h+='<th class="r sm">Нақша</th><th class="r sm">Иҷроиш</th></tr></thead><tbody>';
  rows.forEach(function(r){
    h+='<tr class="'+(r.sub?"lvl2":"grp")+'"><td class=mono>'+
       esc(codeLabel(r.c.code))+"</td><td>"+esc(r.c.name)+"</td>";
    for(var m=0;m<n;m++){
      h+='<td class="r sm">'+(r.mp[m]?nf(r.mp[m],0):"")+"</td>"+
         '<td class="r sm fact">'+(r.mf[m]?nf(r.mf[m],0):"")+"</td>";
    }
    h+='<td class="r">'+nf(r.plan,0)+'</td><td class="r fact">'+nf(r.fact,0)+"</td></tr>";
  });
  h+='</tbody><tfoot><tr><td></td><td>Ҳамагӣ</td>';
  for(m=0;m<n;m++)h+='<td class="r sm">'+(tot.mp[m]?nf(tot.mp[m],0):"")+"</td>"+
    '<td class="r sm fact">'+(tot.mf[m]?nf(tot.mf[m],0):"")+"</td>";
  h+='<td class="r">'+nf(tot.plan,0)+'</td><td class="r fact">'+nf(tot.fact,0)+
     "</td></tr></tfoot></table>";
  return '<div class="tablewrap scrollx">'+h+"</div>";
}

/* ── ввод плана: статьи × месяцы ── */

/* ═══ справочник статей: код, название, группа ═══
 * Строки можно добавлять, переименовывать и удалять. Удалить статью,
 * которая уже стоит в заявке, контракте или плане, сервер не даст. */
function codeInUse(code){
  code=String(code);
  if(S.requests.some(function(r){return String(r.code||"")===code;}))return "дархост";
  if(S.contracts.some(function(c){return String(c.code||"")===code;}))return "шартнома";
  if(S.budget.some(function(b){
    if(String(b.code)!==code)return false;
    for(var m=1;m<=12;m++)if(Number(b["m"+m]))return true;
    return false;
  }))return "нақша";
  return "";
}

function editCodes(){
  var rows=BUDGET_CODES.map(function(c){
    return {code:c.code,name:c.name,ru:c.ru||"",parent:c.parent||"",orig:c.code};
  });

  /* Группу можно и выбрать из подсказки, и ввести руками: код (1000, 1 000)
     или начало названия (Сохт…). Пустое поле — верхний уровень. */
  function groupText(code){
    if(!code)return "";
    var g=rows.filter(function(x){return x.code===code;})[0];
    return code+(g&&g.name?" "+g.name:"");
  }
  function groupList(){
    return rows.filter(function(x){return !x.parent&&x.code;}).map(function(x){
      return '<option value="'+esc(x.code+" "+x.name)+'"></option>';
    }).join("");
  }
  function parseGroup(t){
    t=String(t||"").trim();
    if(!t||/^[—-]/.test(t))return "";
    var m=t.replace(/(\d)\s+(?=\d)/g,"$1").match(/^(\d+)/);
    if(m)return m[1];
    var norm=function(v){return String(v||"").toLowerCase().replace(/[:\s]+$/,"");};
    var low=norm(t);
    var tops=rows.filter(function(x){return x.code&&!x.parent;});
    var hit=tops.filter(function(x){return norm(x.name)===low||norm(x.ru)===low;});
    if(!hit.length)hit=tops.filter(function(x){return norm(x.name).indexOf(low)===0||norm(x.ru).indexOf(low)===0;});
    return hit.length===1?hit[0].code:"?"+t;
  }
  function table(){
    return '<table class="grid codegrid codes"><thead><tr><th>Рамз</th><th>Номгӯй (тоҷикӣ)</th>'+
      "<th>Название (рус.)</th><th>Гурӯҳ · входит в</th><th></th></tr></thead><tbody>"+
      rows.map(function(x,i){
        var used=x.orig?codeInUse(x.orig):"";
        /* Подстатья в работе удаляется переносом: её план, заявки и контракты
           уходят в группу — итог группы не меняется. */
        if(x.drop)return '<tr data-i="'+i+'" class="dropped"><td class="mono">'+esc(x.orig)+"</td>"+
          '<td colspan="3"><s>'+esc(x.name||x.ru)+"</s> — нест мешавад · будет удалена; "+
          esc(used)+" перейдёт в группу "+esc(groupText(x.moveTo))+"</td>"+
          '<td class="r"><button class="addsub" type="button" data-undo="'+i+'" title="Бекор · вернуть">↶</button></td></tr>';
        return '<tr data-i="'+i+'"'+(x.parent?' class="lvl2"':' class="grp"')+'><td><input class="cc" inputmode="numeric" value="'+esc(x.code)+'"></td>'+
          '<td><input class="cn" value="'+esc(x.name)+'"></td>'+
          '<td><input class="cr" value="'+esc(x.ru)+'"></td>'+
          '<td><input class="cp" list="codeGroups" placeholder="— асосӣ · верхний уровень —" value="'+esc(groupText(x.parent))+'"></td>'+
          '<td class="r nowrap"><button class="addsub" type="button" data-sub="'+i+'"'+(x.parent?" hidden":"")+
            ' title="Зермоддаи нав дар ин гурӯҳ · подстатья в эту группу">+</button>'+(used&&!x.parent
            ?'<span class="hint" title="Группа в работе: '+esc(used)+' — удалить нельзя, можно переименовать">●</span>'
            :used?'<button class="x" type="button" data-drop="'+i+'" title="Нест кардан · удалить (план и заявки перейдут в группу)">×</button>'
            :'<button class="x" type="button" data-del="'+i+'" title="Нест кардан">×</button>')+"</td></tr>";
      }).join("")+'</tbody></table><datalist id="codeGroups">'+groupList()+"</datalist>";
  }
  function collect(root){
    var trs=root.querySelectorAll(".codegrid tr[data-i]");
    for(var i=0;i<trs.length;i++){
      var x=rows[Number(trs[i].dataset.i)];
      if(x.drop)continue;
      x.code=trs[i].querySelector(".cc").value.replace(/\s+/g,"");
      x.name=trs[i].querySelector(".cn").value.trim();
      x.ru=trs[i].querySelector(".cr").value.trim();
      x.parent=parseGroup(trs[i].querySelector(".cp").value);
    }
  }

  modal({
    title:"Моддаҳои буҷет · статьи бюджета",
    wide:true,
    body:'<div class="codebox" id="codeBox">'+table()+"</div>"+
      '<div class="codeadd"><button class="btn" type="button" id="grpAdd">+ Гурӯҳи нав · новая группа</button>'+
      '<button class="btn" type="button" id="codeAdd">+ Моддаи нав · новая статья</button></div>'+
      '<p class="hint">Группа — строка с пустым полем «Гурӯҳ» (выделена жирным); переименовать группу — исправить её название, '+
      'перенести статью в другую группу — ввести код группы в поле «Гурӯҳ». «+» в строке группы добавляет в неё подстатью. '+
      '× у подстатьи в работе удаляет её, а план и заявки переносит в её группу (до «Нигоҳ доштан» можно вернуть ↶). '+
      'Название можно ввести на одном языке — таджикском или русском. Код — только цифры, например 1030 или 5000. «Гурӯҳ» делает статью подстатьёй: '+
      "её план и иҷроиш войдут в итог группы. ● — группа уже в заявке, контракте или плане: "+
      "её можно переименовать и сменить ей код (заявки, контракты и план перейдут на новый код), но не удалить.</p>",
    okText:"Нигоҳ доштан",
    onOpen:function(root){
      var box=root.querySelector("#codeBox");
      function redraw(){box.innerHTML=table();wire();}
      function refreshGroups(){
        var trs=box.querySelectorAll("tr[data-i]");
        for(var i=0;i<trs.length;i++){
          var x=rows[Number(trs[i].dataset.i)],inp=trs[i].querySelector(".cp");
          if(x.drop)continue;
          if(x.parent&&x.parent.charAt(0)!=="?")inp.value=groupText(x.parent);
          trs[i].className=x.parent?"lvl2":"grp";
          var sb=trs[i].querySelector(".addsub");if(sb)sb.hidden=!!x.parent;
        }
        var dl=box.querySelector("#codeGroups");if(dl)dl.innerHTML=groupList();
      }
      function wire(){
        var dr=box.querySelectorAll("[data-drop],[data-undo]");
        for(var w=0;w<dr.length;w++)(function(b){b.onclick=function(){
          collect(root);
          var x=rows[Number(b.dataset.drop||b.dataset.undo)];
          if(b.dataset.drop){
            if(!x.parent||x.parent.charAt(0)==="?"){toast("Сначала укажите группу статьи",true);return;}
            x.drop=true;x.moveTo=x.parent;
          }else{x.drop=false;x.code=x.orig;}
          redraw();
        };})(dr[w]);
        var sbs=box.querySelectorAll("[data-sub]");
        for(var q=0;q<sbs.length;q++)(function(b){b.onclick=function(){addSub(Number(b.dataset.sub));};})(sbs[q]);
        var ds=box.querySelectorAll("[data-del]");
        for(var i=0;i<ds.length;i++)(function(b){
          b.onclick=function(){
            collect(root);
            var x=rows[Number(b.dataset.del)];
            var kids=rows.filter(function(y){return !y.drop&&x.code&&y.parent===x.code;});
            if(kids.length){toast("Дар гурӯҳ зермоддаҳо ҳастанд · в группе есть подстатьи ("+
              kids.map(function(y){return y.code;}).join(", ")+") — сначала удалите их или перенесите в другую группу",true);return;}
            rows.splice(Number(b.dataset.del),1);redraw();
          };
        })(ds[i]);
        /* Смена кода или группы обновляет только списки групп: перерисовка
           всей таблицы стёрла бы то, что человек в этот момент набирает. */
        var cs=box.querySelectorAll(".cc");
        for(var k=0;k<cs.length;k++){
          cs[k].onfocus=function(){this.dataset.was=this.value.replace(/\s+/g,"");};
          cs[k].onchange=function(){
            var was=this.dataset.was||"",now=this.value.replace(/\s+/g,"");
            collect(root);
            if(was)rows.forEach(function(y){if(y.parent===was)y.parent=now;});
            refreshGroups();
          };
        }
        var ps=box.querySelectorAll(".cp,.cn");
        for(var j=0;j<ps.length;j++)ps[j].onchange=function(){collect(root);refreshGroups();};
      }
      function used(){var u={};rows.forEach(function(y){if(y.code)u[y.code]=1;});return u;}
      function focusRow(idx,sel){
        var tr=box.querySelector('tr[data-i="'+idx+'"]');
        if(tr){tr.scrollIntoView({block:"nearest"});tr.querySelector(sel).focus();}
      }
      // новая группа: следующая свободная тысяча (7000, 8000…)
      root.querySelector("#grpAdd").onclick=function(){
        collect(root);
        var u=used(),max=0;
        rows.forEach(function(y){if(!y.parent&&/^\d+$/.test(y.code))max=Math.max(max,Number(y.code));});
        var c=(Math.floor(max/1000)+1)*1000;while(u[String(c)])c+=1000;
        rows.push({code:String(c),name:"",ru:"",parent:"",orig:""});
        redraw();focusRow(rows.length-1,".cn");
      };
      // подстатья: сразу после последней подстатьи группы, код группа+10, +20…
      function addSub(gi){
        collect(root);
        var g=rows[gi];if(!g||!g.code){toast("Сначала укажите код группы",true);return;}
        var u=used(),c=Number(g.code)+10;while(u[String(c)])c+=10;
        var at=gi;rows.forEach(function(y,k){if(y.parent===g.code&&k>at)at=k;});
        rows.splice(at+1,0,{code:String(c),name:"",ru:"",parent:g.code,orig:""});
        redraw();focusRow(at+1,".cn");
      }
      root.querySelector("#codeAdd").onclick=function(){
        collect(root);
        rows.push({code:"",name:"",ru:"",parent:"",orig:""});
        redraw();
        var last=box.querySelectorAll(".cc");
        if(last.length)last[last.length-1].focus();
      };
      wire();
    },
    onOk:function(root){
      collect(root);
      var list=rows.filter(function(x){return !x.drop&&(x.code||x.name);});
      var seen={};
      for(var i=0;i<list.length;i++){
        var x=list[i];
        if(!/^\d{1,10}$/.test(x.code)){toast("Рамз бояд рақам бошад · код из цифр: «"+x.code+"»",true);return false;}
        if(seen[x.code]){toast("Рамз такрор шуд · код повторяется: "+x.code,true);return false;}
        /* Достаточно одного языка: если таджикского названия нет, берём русское */
        if(!x.name&&x.ru)x.name=x.ru;
        if(!x.name){toast("Номгӯй холӣ · нет названия у кода "+x.code+" (введите по-таджикски или по-русски)",true);return false;}
        seen[x.code]=x;
      }
      for(i=0;i<list.length;i++){
        var p=list[i].parent;
        if(!p)continue;
        if(p.charAt(0)==="?"){toast("Гурӯҳ ёфт нашуд · нет группы «"+p.slice(1)+"» — введите код (1000) или выберите из списка",true);return false;}
        if(p===list[i].code){toast("Модда наметавонад гурӯҳи худ бошад · "+p,true);return false;}
        if(!seen[p]){toast("Гурӯҳ ёфт нашуд · нет группы "+p,true);return false;}
        if(seen[p].parent){toast("Танҳо як сатҳ · группа "+p+" сама входит в группу",true);return false;}
      }
      /* Смена кода — не удаление: старый код переносится на новый во всех
         заявках, контрактах и плане. Удалённой считаем только статью,
         которой больше нет ни под старым, ни под новым кодом. */
      var renames={};
      rows.forEach(function(x){if(!x.drop&&x.orig&&x.code&&x.orig!==x.code&&seen[x.code])renames[x.orig]=x.code;});
      for(i=0;i<rows.length;i++){
        var d=rows[i];if(!d.drop)continue;
        if(!seen[d.moveTo]){toast("Группа "+d.moveTo+" для статьи "+d.orig+" удалена — верните статью (↶) или оставьте группу",true);return false;}
        renames[d.orig]=d.moveTo;
      }
      /* Цепочки разрешены: 2000→4000 и одновременно 1000→2000. Каждая ссылка
         переносится один раз — по своему старому коду. */
      var gone=BUDGET_CODES.filter(function(c){return !seen[c.code]&&!renames[c.code]&&codeInUse(c.code);});
      if(gone.length){
        toast("Рамзи "+gone[0].code+" истифода мешавад · статья в работе, удалить нельзя",true);
        return false;
      }
      // подстатьи сразу за своей группой — так их и видно в бюджете
      var top=list.filter(function(x){return !x.parent;});
      top.sort(function(a,b){return Number(a.code)-Number(b.code);});
      var ordered=[];
      top.forEach(function(t){
        ordered.push(t);
        list.filter(function(x){return x.parent===t.code;})
          .sort(function(a,b){return Number(a.code)-Number(b.code);})
          .forEach(function(k){ordered.push(k);});
      });
      // старый сервер не знает переноса — он бы ответил «статья в работе, удалить нельзя»
      if(Object.keys(renames).length&&serverOld()){toast(OLD_SERVER_MSG,true);return false;}
      send("saveCodes",{codes:ordered.map(function(x){
        return {code:x.code,name:x.name,ru:x.ru,parent:x.parent};
      }),renames:renames},"Моддаҳо сабт шуданд · статьи сохранены");
    }
  });
}


/* ═══ справочник цехов ═══ */
function cehInUse(name){
  if(S.requests.some(function(r){return String(r.ceh||"")===name;}))return "дархост";
  if(S.contracts.some(function(c){return String(c.ceh||"")===name;}))return "шартнома";
  if(S.budget.some(function(b){return String(b.ceh||"")===name;}))return "нақша";
  return "";
}
function editCehs(){
  var rows=CEHS.map(function(n){return {name:n,orig:n};});
  function table(){
    return '<table class="grid codegrid"><thead><tr><th>Сех · цех (подразделение)</th><th></th></tr></thead><tbody>'+
      rows.map(function(x,i){
        var used=x.orig?cehInUse(x.orig):"";
        return '<tr data-i="'+i+'"><td><input class="hn" value="'+esc(x.name)+'"></td>'+
          '<td class="r">'+(used?'<span class="hint" title="Цех в работе: '+esc(used)+'">●</span>'
            :'<button class="x" type="button" data-del="'+i+'">×</button>')+"</td></tr>";
      }).join("")+"</tbody></table>";
  }
  function collect(root){
    var trs=root.querySelectorAll("tr[data-i]");
    for(var i=0;i<trs.length;i++)rows[Number(trs[i].dataset.i)].name=trs[i].querySelector(".hn").value.trim();
  }
  modal({
    title:"Сехҳо · цеха (подразделения)",
    body:'<div class="codebox" id="cehBox">'+table()+"</div>"+
      '<button class="btn" type="button" id="cehAdd">+ Сехи нав · новый цех</button>'+
      '<p class="hint">Название можно исправить у любого цеха: заявки, контракты и план перейдут на новое. '+
      "● — цех уже в работе, его нельзя удалить.</p>",
    okText:"Нигоҳ доштан",
    onOpen:function(root){
      var box=root.querySelector("#cehBox");
      function wire(){
        var ds=box.querySelectorAll("[data-del]");
        for(var i=0;i<ds.length;i++)(function(b){
          b.onclick=function(){collect(root);rows.splice(Number(b.dataset.del),1);box.innerHTML=table();wire();};
        })(ds[i]);
      }
      root.querySelector("#cehAdd").onclick=function(){
        collect(root);rows.push({name:"",orig:""});box.innerHTML=table();wire();
        var ins=box.querySelectorAll(".hn");ins[ins.length-1].focus();
      };
      wire();
    },
    onOk:function(root){
      collect(root);
      var seen={},list=[];
      for(var i=0;i<rows.length;i++){
        var n=rows[i].name;
        if(!n)continue;
        if(seen[n.toLowerCase()]){toast("Сех такрор шуд · цех повторяется: "+n,true);return false;}
        seen[n.toLowerCase()]=1; list.push(n);
      }
      var renames={};
      rows.forEach(function(x){if(x.orig&&x.name&&x.orig!==x.name)renames[x.orig]=x.name;});
      var gone=CEHS.filter(function(n){return list.indexOf(n)<0&&!renames[n]&&cehInUse(n);});
      if(gone.length){toast("Сехи «"+gone[0]+"» истифода мешавад · цех в работе, удалить нельзя",true);return false;}
      // выбранный в фильтре цех переходит на новое название
      if(renames[S.ceh]){S.ceh=renames[S.ceh];lsSet("avesto.ceh",S.ceh);}
      CEHS=list.slice();   // сразу, чтобы фильтр не сбросился, пока сервер отвечает
      send("saveCehs",{cehs:list,renames:renames},"Сехҳо сабт шуданд · цеха сохранены");
    }
  });
}

/* число для клетки плана: без разрядов, до двух знаков, запятая: 104166,67 */
function planCell(v){
  v=cellNum(v);
  if(!v)return "";
  var r=Math.round(v*100)/100;
  return String(r).replace(".",",");
}
function editBudget(){
  if(S.comp==="all"){
    toast("Аввал ташкилотро интихоб кунед · сначала выберите организацию",true);
    return;
  }
  var cur={};
  S.budget.forEach(function(b){
    if(Number(b.year)!==Number(S.bYear)||!sameCompany(b.company,S.comp))return;
    if(String(b.ceh||"")!==(S.ceh==="all"?"":S.ceh))return;
    /* После удаления подстатьи её план переходит в группу — у группы может
       оказаться две строки. Складываем, иначе при сохранении одна потерялась бы. */
    var k=String(b.code),o=cur[k];
    if(!o){cur[k]=Object.assign({},b);return;}
    for(var m=1;m<=12;m++)o["m"+m]=(Number(o["m"+m])||0)+(Number(b["m"+m])||0);
  });
  var h='<div class="bedit"><table class="grid"><thead><tr><th>Рамз</th><th>Номгӯй</th>';
  for(var m=0;m<12;m++)h+='<th class="r sm">'+MONTHS_TJ[m].slice(0,3)+"</th>";
  h+='<th class="r">Ҳамагӣ</th></tr></thead><tbody>';
  BUDGET_CODES.forEach(function(c){
    var b=cur[c.code]||{};
    h+='<tr class="'+(c.parent?"lvl2":"grp")+'" data-code="'+c.code+'">'+
       '<td class=mono>'+esc(codeLabel(c.code))+"</td><td>"+esc(c.name)+"</td>";
    for(var m=1;m<=12;m++){
      /* было nf(v,0): 104166,67 показывалось как 104167, и при сохранении
         копейки терялись — план за год менялся. Показываем как есть. */
      h+='<td class="sm"><input class="bin" data-m="'+m+'" inputmode="decimal" value="'+
         planCell(b["m"+m])+'"></td>';
    }
    h+='<td class="r"><input class="byr" inputmode="decimal" title="Сумма за год: введите — разложится по 12 месяцам, '+
       'копейки остатка уйдут в декабрь, итог совпадёт до дирама"></td></tr>';
  });
  h+="</tbody></table></div>";

  modal({
    title:"Нақшаи буҷет · план на "+S.bYear+" — "+S.comp+
      " · "+(S.ceh==="all"?"умумӣ, бе сех · общий, без цеха":S.ceh),
    wide:true,
    body:h+'<p class="hint">Суммы в сомони, с дирамами (104166,67). «Ҳамагӣ» можно ввести за год — сумма разложится по 12 месяцам, остаток дирамов уйдёт в декабрь. Пустая клетка — ноль. Иҷроиш считается от заявок и здесь не вводится. '+
      'Нужна новая статья или другое название — <a href="#" id="toCodes">Моддаҳо · статьи</a>.</p>',
    okText:"Нигоҳ доштан",
    onOpen:function(root,close){
      var tc=root.querySelector("#toCodes");
      if(tc)tc.onclick=function(e){e.preventDefault();close();setTimeout(editCodes,0);};
      // считаем в дирамах (целые), чтобы 0,1+0,2 не давало 0,30000000004
      var recalc=function(){
        var trs=root.querySelectorAll("tr[data-code]");
        for(var i=0;i<trs.length;i++){
          var ins=trs[i].querySelectorAll(".bin"),cents=0;
          for(var j=0;j<ins.length;j++)cents+=Math.round(cellNum(ins[j].value)*100);
          var y=trs[i].querySelector(".byr");
          if(document.activeElement!==y)y.value=cents?nf(cents/100,2):"";
        }
      };
      root.addEventListener("input",function(e){if(e.target.classList.contains("bin"))recalc();});
      /* сумма за год → 12 равных частей; остаток дирамов — в декабрь */
      root.addEventListener("change",function(e){
        var y=e.target;if(!y.classList.contains("byr"))return;
        var cents=Math.round(cellNum(y.value)*100);
        var base=Math.round(cents/12),last=cents-base*11;
        var ins=y.closest("tr").querySelectorAll(".bin");
        for(var j=0;j<ins.length;j++){
          var c=j===ins.length-1?last:base;
          ins[j].value=c?planCell(c/100):"";
        }
        y.blur();recalc();
      });
      recalc();
    },
    onOk:function(root){
      var rows=[],trs=root.querySelectorAll("tr[data-code]");
      for(var i=0;i<trs.length;i++){
        var code=trs[i].dataset.code,o={code:code},any=false;
        var ins=trs[i].querySelectorAll(".bin");
        for(var j=0;j<ins.length;j++){
          var v=Math.round(cellNum(ins[j].value)*100)/100;
          o["m"+ins[j].dataset.m]=v;
          if(v)any=true;
        }
        var old=cur[code];
        if(old)o.id=old.id;
        if(any||old)rows.push(o);
      }
      send("saveBudget",{company:S.comp,year:Number(S.bYear),ceh:S.ceh==="all"?"":S.ceh,rows:rows},
        "Нақша нигоҳ дошта шуд");
    }
  });
}

function renderContracts(){
  var all=S.contracts.slice().sort(bySeq);
  var list=all.filter(conMatches);
  var curs=[];
  all.forEach(function(c){var k=c.currency||"—";if(curs.indexOf(k)<0)curs.push(k);});
  var totalTjs=list.reduce(function(s,c){return s+paidTjs(c);},0);

  var bar='<div class="toolbar">'+
    '<input id="conQ" type="search" placeholder="Поиск: поставщик, номер контракта, продукция" value="'+esc(S.q||"")+'">'+
    '<div class="chips">'+
      '<button data-cur="all" aria-pressed="'+(!S.cur||S.cur==="all")+'">Ҳама асъор</button>'+
      curs.map(function(k){
        return '<button data-cur="'+esc(k)+'" aria-pressed="'+(S.cur===k)+'">'+esc(k)+"</button>";}).join("")+
    '</div><div class="chips">'+
      [["all","Ҳама"],["open","Бо бақия"],["done","Пӯшида"],["over","Зиёдпардохт"]].map(function(f){
        return '<button data-rest="'+f[0]+'" aria-pressed="'+((S.rest||"all")===f[0])+'">'+f[1]+"</button>";}).join("")+
    '</div><div class="chips modes">'+
      [["cards","Корточкаҳо"],["table","Ҷадвал"]].map(function(m){
        return '<button data-mode="'+m[0]+'" aria-pressed="'+((S.conMode||"cards")===m[0])+'">'+m[1]+"</button>";}).join("")+
    "</div></div>";

  if((S.conMode||"cards")==="table")
    return bar+conTable(list)+
      '<div class="panel" style="margin-top:14px"><div class="foot"><button class="btn sm" id="newCon">+ Шартномаи нав</button></div></div>';

  var sel=null;
  for(var i=0;i<list.length;i++) if(list[i].id===S.selCon)sel=list[i];
  if(!sel)sel=list[0]||null;
  if(sel)S.selCon=sel.id;
  return bar+'<div class="cols"><div class="panel">'+
    '<div class="head"><h2>Шартномаҳо</h2><span class="count">'+list.length+" / "+all.length+"</span></div>"+
    (list.length?'<ul class="list">'+list.map(function(c){return conRow(c,sel);}).join("")+"</ul>":
      '<div class="empty"><h3>Ёфт нашуд</h3><p>'+
      (S.loaded?"По этому запросу контрактов нет.":'<span class="spin"></span> Маълумот бор мешавад…')+"</p></div>")+
    (list.length?'<div class="foot" style="font-size:13px;color:var(--ink-soft);display:flex;gap:8px">'+
      '<span>Ҳамагӣ пардохт</span><b class="num" style="margin-left:auto">'+nf(totalTjs,2)+" сом.</b></div>":"")+
    '<div class="foot"><button class="btn sm" id="newCon">+ Шартномаи нав</button></div></div>'+
    (sel?conDoc(sel):'<div class="panel"><div class="empty"><h3>Шартнома интихоб нашуд</h3>'+
      "<p>Выберите контракт — откроется график платежей и остаток к оплате.</p></div></div>")+"</div>";
}
function conRow(c,sel){
  var inv=Number(c.invoice)||0,pd=paidSum(c),bal=balance(c);
  var pct=inv?Math.max(0,Math.min(100,pd/inv*100)):0;
  var state=bal<-0.0001?"over":(inv>0&&bal<=0.0001?"done":(pd>0?"part":"none"));
  var tag={over:'<span class="badge rejected">Зиёд</span>',
           done:'<span class="badge approved">Пӯшида</span>',
           part:"",none:""}[state];
  return '<li><button class="row conrow" data-con="'+esc(c.id)+'" aria-current="'+(sel&&sel.id===c.id)+'">'+
    '<span class="l1">'+(seqOf(c)?'<span class="seq" title="№ т/р — как в реестре Excel">'+seqOf(c)+"</span>":"")+
      "<b>"+esc(c.no||"—")+"</b>"+tag+"<time>"+dRu(c.date)+"</time></span>"+
    '<span class="l2">'+esc(c.supplier||"—")+(c.product?" · "+esc(c.product):"")+"</span>"+
    '<span class="money"><span class="num">'+nf(pd,0)+"</span>"+
    '<span class="sep">/</span><span class="num tot">'+nf(inv,0)+"</span>"+
    '<span class="cur">'+esc(c.currency||"")+"</span>"+
    '<span class="rest '+state+'">'+(bal<-0.0001?"зиёд "+nf(-bal,0):"бақия "+nf(bal,0))+"</span></span>"+
    '<span class="bar"><i class="'+state+'" style="width:'+pct.toFixed(1)+'%"></i></span>'+
    "</button></li>";
}
function conTable(list){
  var tot={};
  list.forEach(function(c){
    var k=c.currency||"—";
    tot[k]=tot[k]||{inv:0,paid:0,rest:0,n:0};
    tot[k].inv+=Number(c.invoice)||0; tot[k].paid+=paidSum(c);
    tot[k].rest+=balance(c); tot[k].n++;
  });
  var body=list.map(function(c,i){
    var bal=balance(c);
    return '<tr data-con="'+esc(c.id)+'" tabindex="0">'+
      '<td class="num">'+(i+1)+"</td>"+
      "<td>"+esc(c.no||"—")+'<span class="sub">'+dRu(c.date)+"</span></td>"+
      "<td>"+esc(c.supplier||"—")+'<span class="sub">'+esc(c.product||"")+"</span></td>"+
      "<td>"+esc(c.currency||"")+'</td><td class="r num">'+nf(c.invoice,0)+"</td>"+
      '<td class="r num">'+nf(paidSum(c),0)+'</td><td class="r num'+(bal<-0.0001?" neg":"")+'">'+
      nf(bal,0)+'</td><td class="r num">'+nf(paidTjs(c),0)+"</td></tr>";
  }).join("");
  var foot=Object.keys(tot).map(function(k){
    var g=tot[k];
    return '<tr class="sum"><td></td><td colspan="2">Итого '+esc(k)+" · "+g.n+'</td><td>'+esc(k)+
      '</td><td class="r num">'+nf(g.inv,0)+'</td><td class="r num">'+nf(g.paid,0)+
      '</td><td class="r num">'+nf(g.rest,0)+"</td><td></td></tr>";
  }).join("");
  return '<div class="panel"><div class="head"><h2>Реестр контрактов</h2>'+
    '<span class="count">'+list.length+"</span></div>"+
    '<div class="tw"><table class="grid"><thead><tr><th>№</th><th>Шартнома</th><th>Интиқолдиҳанда</th>'+
    '<th>Асъор</th><th class="r">Инвойс</th><th class="r">Пардохтшуда</th><th class="r">Бақия</th>'+
    '<th class="r">Сомонӣ</th></tr></thead><tbody>'+
    (body||'<tr><td colspan="8" class="hint">Ничего не найдено</td></tr>')+
    "</tbody><tfoot>"+foot+"</tfoot></table></div></div>";
}
function conDoc(c){
  var inv=Number(c.invoice)||0,pd=paidSum(c),bal=balance(c);
  var linked=S.requests.filter(function(r){return r.contractId===c.id;});
  return '<div class="panel doc"><div class="dhead"><div class="t"><h2>'+(seqOf(c)?'<span class="seq big">'+seqOf(c)+"</span> ":"")+'Шартномаи № '+esc(c.no||"—")+"</h2>"+
    '<div class="sub">'+esc(c.supplier||"")+" · "+esc(c.country||"")+" · "+dTj(c.date)+"</div></div>"+
    '<span class="badge '+(bal<-0.0001?"rejected":(bal<=0.0001&&inv>0?"approved":"review"))+'">'+
    (bal<-0.0001?"Зиёдпардохт "+nf(-bal,0)+" "+esc(c.currency||"")
      :(bal<=0.0001&&inv>0?"Пурра пардохт":"Бақия "+nf(bal,0)+" "+esc(c.currency||"")))+"</span></div>"+
    "<section><h3>Маълумот · реквизиты</h3>"+
    '<dl class="kv"><div><dt>Объекти дахлдор</dt><dd>'+esc(c.object||"—")+"</dd></div>"+
    "<div><dt>Маҳсулот</dt><dd>"+esc(c.product||"—")+"</dd></div>"+
    '<div><dt>Асъор / курс</dt><dd>'+esc(c.currency||"—")+' · <span class="num">'+nf(c.rate,4)+"</span></dd></div>"+
    (function(){
      var pr=findProto(c.protocolId);
      return pr?"<div><dt>Протокол</dt><dd>№ "+esc(pr.number)+" · "+dRu(pr.date)+"</dd></div>":"";
    })()+
    '<div><dt>Рамзи буҷет</dt><dd>'+(c.code?'<span class="mono">'+esc(c.code)+"</span> · "+
      esc(codeName(c.code)):"—")+"</dd></div>"+
    "<div><dt>Бонки пардохткунанда</dt><dd>"+esc(c.bank||"—")+"</dd></div>"+
    '<div><dt>Маблағи ИНВОЙС</dt><dd class="num">'+money(inv,c.currency)+"</dd></div>"+
    "<div><dt>ГТД</dt><dd>"+esc(c.gtd||"—")+"</dd></div>"+
    (c.file?"<div><dt>Файли шартнома</dt><dd>"+esc(c.file)+"</dd></div>":"")+"</dl></section>"+
    (c.extra||[]).map(function(x,i){
      var pr=findProto(x.protocolId),kv=function(t,v){return v?"<div><dt>"+t+"</dt><dd>"+v+"</dd></div>":"";};
      return "<section><h3>Иловагӣ "+(i+2)+'</h3><dl class="kv">'+
        kv("Сех · цех",esc(x.ceh))+kv("Протокол",pr?"№ "+esc(pr.number)+" · "+dRu(pr.date):"")+
        kv("Рамзи буҷет",x.code?'<span class="mono">'+esc(x.code)+"</span> · "+esc(codeName(x.code)):"")+
        kv("Бонки пардохткунанда",esc(x.bank))+kv("ГТД",esc(x.gtd))+kv("Файли шартнома",esc(x.file))+
        "</dl></section>";
    }).join("")+
    (function(){
      var n=function(x){return Number(x)||0;};
      // есть дархосты — показываем их: номер, дата, сумма
      var tbl=conReqTable(c);
      if(tbl){
        var A=conAlloc(c);
        return "<section><h3>Заявка ва тақсим · из дархостов</h3>"+tbl+
          '<p class="hint" style="margin-top:8px">Ҷудошуда (утверждено и оплачено): <b class="num">'+
          nf(A.total,2)+" "+esc(c.currency||"")+"</b></p></section>";
      }
      var hasReq=n(c.reqAmount)||n(c.allocAmount)||n(c.req2Amount)||n(c.alloc2Amount)||n(c.allocTotal);
      if(!hasReq)return "";
      return "<section><h3>Заявка ва тақсим · из реестра Excel</h3>"+
        '<dl class="kv">'+
        (n(c.reqAmount)?"<div><dt>Заявка аз рӯи шартнома</dt><dd class=\"num\">"+nf(c.reqAmount,0)+" "+esc(c.currency||"")+"</dd></div>":"")+
        (n(c.allocAmount)?"<div><dt>Ҷудошуда</dt><dd class=\"num\">"+nf(c.allocAmount,0)+" "+esc(c.currency||"")+"</dd></div>":"")+
        (n(c.req2Amount)?"<div><dt>Заявка-2</dt><dd class=\"num\">"+nf(c.req2Amount,0)+
          (n(c.req2Rate)?' <span style="color:var(--ink-faint);font-size:12px">курс '+nf(c.req2Rate,4)+"</span>":"")+"</dd></div>":"")+
        (n(c.alloc2Amount)?"<div><dt>Ҷудошуда-2</dt><dd class=\"num\">"+nf(c.alloc2Amount,0)+
          (n(c.alloc2Rate)?' <span style="color:var(--ink-faint);font-size:12px">курс '+nf(c.alloc2Rate,4)+"</span>":"")+"</dd></div>":"")+
        (n(c.allocTotal)?"<div><dt>Ҳамагӣ ҷудошуда</dt><dd class=\"num\">"+nf(c.allocTotal,0)+"</dd></div>":"")+
        "</dl></section>";
    })()+
    /* документы — сразу под реквизитами, чтобы «+» был виден без прокрутки */
    conDocsBlock(c)+
    (function(){
      var tr=tranches(c);
      if(!tr.length)return "<section><h3>Графики пардохт · транши</h3>"+
        '<p class="hint">График не задан.</p>'+
        '<button class="btn sm" data-act="addtr" data-id="'+esc(c.id)+'">+ Транш</button></section>';
      var ps=tr.reduce(function(s,x){return s+x.amount;},0);
      return "<section><h3>Графики пардохт · транши</h3>"+
        '<table class="grid trgrid"><thead><tr><th>Транш</th><th>Шарт · условие</th>'+
        '<th class=r>Маблағ</th><th>Дархост</th><th class=r>Пардохтшуда</th></tr></thead><tbody>'+
        tr.map(function(x){
          var rs=trancheRequests(c,x.n);
          var paid=rs.reduce(function(s,r){
            return s+reqPayments(r).reduce(function(a,p){return a+p.tjs;},0);},0);
          return "<tr><td class=mono>"+x.n+"</td><td>"+esc(x.cond||"—")+"</td>"+
            '<td class="r">'+nf(x.amount,2)+" "+esc(c.currency||"")+"</td>"+
            "<td>"+rs.map(function(r){
              return '<a href="#" class="trlink" data-req="'+esc(r.id)+'">№ '+esc(r.number)+"</a>";
            }).join(", ")+(rs.length?" ":"")+
            '<button class="btn sm" data-act="trreq" data-id="'+esc(c.id)+'" data-n="'+x.n+
              '" title="Дархости нав барои ин транш">+ Дархост</button></td>'+
            '<td class="r">'+(paid?nf(paid,2)+" сомонӣ":"—")+"</td></tr>";
        }).join("")+"</tbody></table>"+
        '<p class="hint" style="margin-top:9px">По графику: <b class="num">'+nf(ps,0)+"</b> "+esc(c.currency||"")+
        " · по инвойсу: <b class=\"num\">"+nf(c.invoice,0)+"</b>"+
        (Math.abs(ps-(Number(c.invoice)||0))>0.5?' · <span style="color:var(--wait)">расхождение '+
          nf((Number(c.invoice)||0)-ps,0)+"</span>":"")+"</p>"+
        '<button class="btn sm" data-act="addtr" data-id="'+esc(c.id)+'">+ Транш</button></section>';
    })()+
    "<section><h3>Пардохтҳо · платежи</h3>"+
    '<div class="paylist">'+((c.payments||[]).map(function(p,i){
      return '<div class="pay"><span class="n">'+(i+1)+"</span><span>"+esc(p.note||"Пардохт")+
        (p.date?' · <span class="num" style="font-size:12px;color:var(--ink-faint)">'+dRu(p.date)+"</span>":"")+
        (p.tjs?'<br><span class="num" style="font-size:12px;color:var(--ink-faint)">'+nf(p.tjs,2)+" сомонӣ</span>":"")+
        '</span><span class="a">'+nf(p.amount,2)+" "+esc(c.currency||"")+"</span>"+
        (p.id?'<button class="x" data-act="delpay" data-id="'+esc(c.id)+'" data-pay="'+esc(p.id)+
          '" title="Пардохтро нест кардан">×</button>':"")+"</div>";
    }).join("")||'<p class="hint">Пардохт сабт нашудааст · платежей нет</p>')+"</div>"+
    '<dl class="kv" style="margin-top:16px"><div><dt>Пардохтшуда</dt><dd class="num">'+money(pd,c.currency)+"</dd></div>"+
    '<div><dt>Бақия барои пардохт</dt><dd class="num" style="color:'+(bal>0.0001?"var(--wait)":"var(--ok)")+'">'+
    money(bal,c.currency)+"</dd></div>"+
    '<div><dt>Эквиваленти сомонӣ</dt><dd class="num">'+nf(paidTjs(c),2)+"</dd></div></dl>"+
    '<div class="bar" style="margin-top:12px;height:9px"><i style="width:'+(inv?Math.min(100,pd/inv*100).toFixed(1):0)+'%"></i></div></section>'+
    "<section><h3>Дархостҳои вобаста · связанные заявки</h3>"+
    (linked.length?'<div class="paylist">'+linked.map(function(r){
      var st=derivedStatus(r);
      return '<div class="pay"><span class="n">№'+esc(r.number)+'</span><span><span class="badge '+
        STATUS[st].cls+'">'+STATUS[st].short+"</span> · "+dRu(r.date)+'</span><span class="a">'+
        nf(reqTotalCur(r),2)+" "+esc(r.currency||"")+"</span></div>";
    }).join("")+"</div>":'<p class="hint">Дархост нест</p>')+
    '<div class="acts" style="margin-top:14px">'+
    '<button class="btn sm pri" data-act="addpay" data-id="'+esc(c.id)+'">+ Пардохт</button>'+
    '<button class="btn sm" data-act="editcon" data-id="'+esc(c.id)+'">Таҳрир</button>'+
    '<button class="btn sm dang" data-act="delcon" data-id="'+esc(c.id)+'">Нест кардан</button></div>'+
    "</section></div>";
}

/* ═══ события ═══ */
function wire(){
  var i,els;
  els=view.querySelectorAll("[data-filter]");
  for(i=0;i<els.length;i++)(function(b){b.onclick=function(){S.filter=b.dataset.filter;render();};})(els[i]);
  var cs=document.getElementById("compSel");
  if(cs)cs.onchange=function(){
    S.comp=cs.value; S.selReq=null;
    lsSet("avesto.lastCompany",S.comp==="all"?"":S.comp);
    render();
  };
  els=view.querySelectorAll("[data-req]");
  for(i=0;i<els.length;i++)(function(b){b.onclick=function(){S.selReq=b.dataset.req;S.sheetFor=null;render();};})(els[i]);
  els=view.querySelectorAll("[data-con]");
  for(i=0;i<els.length;i++)(function(b){
    b.onclick=function(){
      S.selCon=b.dataset.con;
      if((S.conMode||"cards")==="table")S.conMode="cards";
      render();
    };
    if(b.tagName==="TR")b.onkeydown=function(e){if(e.key==="Enter")b.onclick();};
  })(els[i]);
  var q=view.querySelector("#conQ");
  if(q){
    q.oninput=function(){
      S.q=q.value;
      clearTimeout(S._qT);
      S._qT=setTimeout(function(){
        var pos=q.selectionStart; render();
        var nq=view.querySelector("#conQ");
        if(nq){nq.focus();try{nq.setSelectionRange(pos,pos);}catch(e){}}
      },220);
    };
  }
  els=view.querySelectorAll("[data-cur]");
  for(i=0;i<els.length;i++)(function(b){b.onclick=function(){S.cur=b.dataset.cur;render();};})(els[i]);
  els=view.querySelectorAll("[data-rest]");
  for(i=0;i<els.length;i++)(function(b){b.onclick=function(){S.rest=b.dataset.rest;render();};})(els[i]);
  els=view.querySelectorAll("[data-mode]");
  for(i=0;i<els.length;i++)(function(b){b.onclick=function(){S.conMode=b.dataset.mode;render();};})(els[i]);
  els=view.querySelectorAll("[data-act]");
  for(i=0;i<els.length;i++)(function(b){b.onclick=function(){act(b.dataset.act,b.dataset.id,b);};})(els[i]);
  var be=document.getElementById("bEdit"); if(be)be.onclick=editBudget;
  var bc=document.getElementById("bCodes"); if(bc)bc.onclick=editCodes;
  var bcx=document.getElementById("bCehs"); if(bcx)bcx.onclick=editCehs;
  var fc=document.getElementById("fbComp");
  if(fc)fc.onchange=function(){
    S.comp=fc.value||"all"; S.selReq=null; S.selCon=null;
    lsSet("avesto.lastCompany",S.comp==="all"?"":S.comp); render();
  };
  var fh=document.getElementById("fbCeh");
  if(fh)fh.onchange=function(){S.ceh=fh.value||"all";S.selReq=null;S.selCon=null;lsSet("avesto.ceh",S.ceh);render();};
  var setDates=function(a,b){
    S.dFrom=a||"";S.dTo=b||"";S.selReq=null;S.selCon=null;
    if(S.dFrom&&S.dTo&&S.dFrom>S.dTo){var t=S.dFrom;S.dFrom=S.dTo;S.dTo=t;}
    lsSet("avesto.dFrom",S.dFrom);lsSet("avesto.dTo",S.dTo);
    // бюджет считается по году: период из другого года переключает год
    var y=Number((S.dFrom||S.dTo||"").slice(0,4));
    if(y&&S.tab==="budget"&&y!==Number(S.bYear))S.bYear=y;
    render();
  };
  var ff=document.getElementById("fbFrom"),ft=document.getElementById("fbTo");
  if(ff)ff.onchange=function(){setDates(ff.value,S.dTo);};
  if(ft)ft.onchange=function(){setDates(S.dFrom,ft.value);};
  var fp=document.getElementById("fbPreset");
  if(fp)fp.onchange=function(){
    var d=new Date(),y=d.getFullYear(),m=d.getMonth();
    var iso=function(dt){return dt.getFullYear()+"-"+("0"+(dt.getMonth()+1)).slice(-2)+"-"+("0"+dt.getDate()).slice(-2);};
    var v=fp.value;
    if(v==="m0")setDates(iso(new Date(y,m,1)),iso(new Date(y,m+1,0)));
    else if(v==="m1")setDates(iso(new Date(y,m-1,1)),iso(new Date(y,m,0)));
    else if(v==="q0"){var q=Math.floor(m/3)*3;setDates(iso(new Date(y,q,1)),iso(new Date(y,q+3,0)));}
    else if(v==="y0")setDates(y+"-01-01",y+"-12-31");
  };
  var fr=document.getElementById("fbReset");
  if(fr)fr.onclick=function(){
    S.comp="all";S.ceh="all";S.dFrom="";S.dTo="";S.selReq=null;S.selCon=null;
    lsSet("avesto.lastCompany","");lsSet("avesto.ceh","all");lsSet("avesto.dFrom","");lsSet("avesto.dTo","");render();
  };
  var bh=document.getElementById("bCeh");
  if(bh)bh.onchange=function(){S.ceh=bh.value||"all";lsSet("avesto.ceh",S.ceh);render();};
  var lw=document.getElementById("logWho");
  if(lw)lw.onchange=function(){S.logWho=lw.value;render();};
  var nd=document.getElementById("newDoc"); if(nd)nd.onclick=function(){addDoc(null);};
  var np=document.getElementById("newProto"); if(np)np.onclick=function(){editProto(null);};
  els=view.querySelectorAll("tr.clickrow[data-proto]");
  for(i=0;i<els.length;i++)(function(t){
    t.onclick=function(){openProto(t.dataset.proto);};
  })(els[i]);
  els=view.querySelectorAll("a.trlink[data-req]");
  for(i=0;i<els.length;i++)(function(t){
    t.onclick=function(e){e.preventDefault();S.tab="requests";S.selReq=t.dataset.req;render();};
  })(els[i]);
  var fx=document.getElementById("fixCodes"); if(fx)fx.onclick=fixCodes;
  els=view.querySelectorAll("tr.clickrow[data-code]");
  for(i=0;i<els.length;i++)(function(t){
    t.onclick=function(){openCode(t.dataset.code);};
  })(els[i]);
  var by=document.getElementById("bYear");
  if(by)by.onchange=function(){S.bYear=Number(by.value);render();};
  els=view.querySelectorAll("[data-bmode]");
  for(i=0;i<els.length;i++)(function(b){
    b.onclick=function(){S.bMode=b.dataset.bmode;render();};
  })(els[i]);
  var nr=document.getElementById("newReq"); if(nr)nr.onclick=function(){editRequest(null);};
  var nc=document.getElementById("newCon"); if(nc)nc.onclick=function(){editContract(null);};
}
document.getElementById("tabs").onclick=function(e){
  var b=e.target.closest("[data-tab]"); if(!b)return;
  S.tab=b.dataset.tab; S.sheetFor=null;
  if(S.tab==="log")loadLog();
  var all=document.querySelectorAll("#tabs [data-tab]");
  for(var i=0;i<all.length;i++)all[i].setAttribute("aria-selected",String(all[i]===b));
  render();
};
document.getElementById("meBtn").onclick=function(){
  if(S.session)openAccount(); else openLogin();
};
document.getElementById("reloadBtn").onclick=function(){reload();};
document.getElementById("importBtn").onclick=openImport;
/* Экспорт выгружает то, что на экране: на вкладке «Буҷет» — бюджет,
   на остальных — реестр контрактов «Мархилаи-2». Оба — по текущему фильтру. */
document.getElementById("exportBtn").onclick=function(){
  if(S.tab==="budget")exportBudget(); else exportRegistry();
};
document.getElementById("xlsxInput").onchange=function(e){
  handleFiles(e.target.files);
  e.target.value="";
};

function findReq(id){for(var i=0;i<S.requests.length;i++)if(S.requests[i].id===id)return S.requests[i];return null;}
function findCon(id){for(var i=0;i<S.contracts.length;i++)if(S.contracts[i].id===id)return S.contracts[i];return null;}

function act(a,id,btn){
  if(a==="retry"){reload();return;}
  if(a==="sheet"){S.sheetFor=id;render();return;}
  if(a==="closesheet"){S.sheetFor=null;render();return;}
  if(a==="print"){window.print();return;}
  var r=findReq(id);
  if(a==="submit"){doSubmit(r);return;}
  if(a==="approve"||a==="reject"){decide(r,a==="approve"?"approved":"rejected");return;}
  if(a==="pay"){markPaid(r);return;}
  if(a==="reqpay"){if(r)addPayment(findCon(r.contractId),r.id);return;}
  if(a==="editreq"){editRequest(r);return;}
  if(a==="editcon"){editContract(findCon(id));return;}
  if(a==="delreq"){delRequest(r);return;}
  if(a==="trreq"){newTrancheRequest(findCon(id),Number(btn.dataset.n));return;}
  if(a==="addtr"){addTranche(findCon(id));return;}
  if(a==="addpay"){addPayment(findCon(id));return;}
  if(a==="delpay"){delPayment(findCon(id),btn.dataset.pay);return;}
  if(a==="addcondoc"){var cc=findCon(id);if(cc)addConDoc(cc);return;}
  if(a==="adddoc"){addDoc(r);return;}
  if(a==="deldoc"){delDoc(id);return;}
  if(a==="delcon"){delContract(findCon(id));return;}
}


/* ── удаление: спрашиваем всегда и пишем, что именно исчезнет ── */
function delRequest(r){
  if(!r)return;
  var vis=visaCount(r);
  modal({
    title:"Нест кардани дархост",
    danger:true,
    body:"<p>Дархости № <b>"+esc(r.number)+"</b> аз "+dRu(r.date)+
      " ва ҳамаи сатрҳои он нест карда мешаванд."+
      (vis?" Имзоҳои гузошташуда ("+vis+") низ нест мешаванд.":"")+"</p>"+
      '<p class="hint">Удаление не отменить. Оплаты по контракту останутся, '+
      "но пропадут из бюджета, если считались по этой заявке.</p>",
    okText:"Нест кардан",
    onOk:function(){
      send("deleteRequest",{requestId:r.id},"Дархост нест карда шуд").then(function(){
        S.selReq=null;render();
      });
    }
  });
}

function delContract(c){
  if(!c)return;
  var reqs=S.requests.filter(function(r){return r.contractId===c.id;});
  var pays=(c.payments||[]).length;
  modal({
    title:"Нест кардани шартнома",
    danger:true,
    body:"<p>Шартномаи № <b>"+esc(c.no)+"</b> ("+esc(c.supplier||"")+") нест карда мешавад.</p>"+
      (pays?'<p class="hint" style="color:var(--no)">Пардохтҳо: '+pays+
        " — онҳо низ нест мешаванд.</p>":"")+
      (reqs.length?'<p class="hint">Дархостҳо: '+reqs.length+
        " — онҳо мемонанд, вале робита бо шартнома гум мешавад.</p>":"")+
      '<p class="hint">Удаление не отменить.</p>',
    okText:"Нест кардан",
    onOk:function(){
      send("deleteContract",{contractId:c.id},"Шартнома нест карда шуд").then(function(){
        S.selCon=null;render();
      });
    }
  });
}

function doSubmit(r){
  if(!(r.items||[]).length){toast("Маблағ холӣ · добавьте хотя бы одну позицию",true);return;}
  if(OFFLINE){r.submittedAt=new Date().toISOString();localSave();render();toast("Фиристода шуд");return;}
  send("submitRequest",{requestId:r.id},"Ба мувофиқа фиристода шуд");
}

function decide(r,decision){
  var s=signerBy(S.me);
  if(!s){toast("Вазифаи худро интихоб кунед · выберите свою должность",true);return;}
  modal({
    title:decision==="approved"?"Имзо гузоштан":"Рад кардан",
    body:'<div><label class="f">'+(decision==="approved"?"Шарҳ (ихтиёрӣ) · комментарий":"Сабаби рад · причина отказа")+
      '</label><textarea id="mComment"></textarea></div>'+
      '<p class="hint">Визу поставит: <b>'+esc(s.name)+"</b> — "+esc(s.posRu)+"</p>",
    okText:decision==="approved"?"Имзо гузоштан":"Рад кардан",
    danger:decision==="rejected",
    onOk:function(root){
      var cm=root.querySelector("#mComment").value.trim();
      if(decision==="rejected"&&!cm){toast("Сабабро нависед · укажите причину",true);return false;}
      send("decide",{requestId:r.id,decision:decision,comment:cm},
        decision==="approved"?"Имзо сабт шуд":"Дархост рад шуд");
    }
  });
}

function markPaid(r){
  var c=findCon(r.contractId);
  if(!c){toast("Шартнома пайваст нашуд",true);return;}
  modal({
    title:"Пардохтро қайд кардан",
    body:'<div class="fgrid">'+
      '<div><label class="f">Маблағ, '+esc(r.currency||"")+'</label><input id="pAmt" class="num" value="'+reqTotalCur(r)+'"></div>'+
      '<div><label class="f">Сана</label><input id="pDate" type="date" value="'+new Date().toISOString().slice(0,10)+'"></div>'+
      '<div><label class="f">Курс</label><input id="pRate" class="num" value="'+esc(r.rate||c.rate||"")+'"></div></div>'+
      '<div><label class="f">Шарҳ</label><input id="pNote" value="Пардохт аз рӯи дархости № '+esc(r.number||"")+'"></div>'+
      '<p class="hint">Бақия то пардохт: <b class="num">'+nf(balance(c),2)+" "+esc(c.currency||"")+"</b></p>",
    okText:"Қайд кардан",
    onOk:function(root){
      var amount=Number(root.querySelector("#pAmt").value)||0;
      if(amount<=0){toast("Маблағ нодуруст",true);return false;}
      send("markPaid",{requestId:r.id,amount:amount,
        date:root.querySelector("#pDate").value,rate:Number(root.querySelector("#pRate").value)||0,
        note:root.querySelector("#pNote").value.trim()},"Пардохт сабт шуд");
    }
  });
}

/* ── редакторы ── */
function editRequest(r,preset){
  var isNew=!r;
  var d=r?JSON.parse(JSON.stringify(r)):{
    number:"",date:new Date().toISOString().slice(0,10),
    company:(S.comp&&S.comp!=="all")?S.comp:'ҶДММ «Мармарӣ»',
    code:"", tranche:"",
    contractId:"",purpose:"",purposeShort:"",
    currency:"EUR",rate:10.81,items:[{name:"",unit:"евро",qty:1,price:0}],approvals:{}
  };
  if(isNew&&preset)for(var pk in preset)d[pk]=preset[pk];
  /* общая сумма заявки; у старой записи «10 000 000 × 0» сумма потерялась
     в «миқдор» — подставляем её, чтобы проверили и сохранили */
  var amt0=reqTotalCur(d),amtHint="";
  if(!amt0){
    var guess=0;(d.items||[]).forEach(function(it){if(!Number(it.price)&&Number(it.qty)>guess)guess=Number(it.qty);});
    if(guess>1){amt0=guess;amtHint="Сумма была введена в поле «миқдор» при нархе 0 — подставлено "+nf(guess,2)+". Проверьте.";}
  }
  var opts=S.contracts.map(function(c){
    return '<option value="'+esc(c.id)+'"'+(c.id===d.contractId?" selected":"")+">№ "+esc(c.no)+" — "+esc(c.supplier)+"</option>";
  }).join("");
  var rc=!isNew&&d.id?findCon(d.contractId):null;
  modal({
    title:isNew?"Дархости нав":"Таҳрири дархост",
    body:'<div class="fgrid">'+
      '<div><label class="f">Рақам · номер</label><input id="fNum" value="'+esc(d.number)+'" placeholder="01/01"></div>'+
      '<div><label class="f">Сана</label><input id="fDate" type="date" value="'+esc(d.date)+'"></div>'+
      '<div><label class="f">Ташкилот</label><select id="fComp">'+companyOptions(d.company)+"</select></div></div>"+
      /* Цех, контракт, транш и статью при заполнении заявки не знают — полей нет.
         Контракт выбирают в форме контракта («Заявка ва тақсим»), статья и цех
         берутся из контракта. Уже стоящие значения сохраняются как были. */
      '<p class="hint">№ т/р: <b>'+(isNew?"присвоится при сохранении":reqSeqOf(d))+"</b>"+
      (findCon(d.contractId)?" · шартнома № "+esc(findCon(d.contractId).no):"")+"</p>"+

      '<div class="fgrid"><div><label class="f">Асъор</label>'+curSelect("fCur",d.currency)+'</div>'+
      '<div><label class="f">Курс, сомонӣ</label><input id="fRate" class="num" value="'+esc(d.rate)+'"></div></div>'+
      '<div><label class="f">Асос · обоснование</label><textarea id="fPurp">'+esc(d.purpose)+"</textarea></div>"+
      '<div><label class="f">Матни бланк (пас аз «хоҳиш менамоем, ки …»)</label>'+
      '<input id="fShort" value="'+esc(d.purposeShort||"")+'" placeholder="барои хариди таҷҳизот …"></div>'+
      /* Позиции (миқдор × нарх) не нужны — вводится только общая сумма */
      '<div class="fgrid"><div><label class="f">Маблағи умумӣ · общая сумма</label>'+
      '<input id="fAmt" class="num" inputmode="decimal" value="'+esc(amt0?planCell(amt0):"")+'" placeholder="0"></div>'+
      '<div><label class="f">Ба сомонӣ · в сомони</label><input id="fTjs" class="num" disabled></div></div>'+
      (amtHint?'<p class="hint codehint warn">'+amtHint+"</p>":"")+
      /* Пардохтҳо — платежи по этой заявке (хранятся в контракте): транши 2-3 раза через «+» */
      (rc?'<fieldset class="grp"><legend>Пардохтҳо · платежи (шартнома № '+esc(rc.no)+", "+esc(rc.currency||"")+")</legend>"+
        '<div id="rpBox"></div><button class="btn sm" type="button" id="rpAdd">+ Пардохт</button></fieldset>'
       :(isNew?"":'<p class="hint">Пардохт: заявка не привязана к контракту — платежи вносятся после привязки '+
        "(карточка контракта → «Таҳрир» → «Заявка ва тақсим»).</p>")),
    okText:"Нигоҳ доштан",
    onOpen:function(root){
      wireCur(root,"fCur","fRate");
      if(rc){
        var rped=payEditor(root,{box:"#rpBox",add:"#rpAdd",fixedReq:d.id,
          pays:(rc.payments||[]).filter(function(p){return String(p.requestId||"")===String(d.id);}),
          cur:function(){return rc.currency||"";},
          rate:function(){return normCur(rc.currency)===normCur(root.querySelector("#fCur").value)?
            (Number(root.querySelector("#fRate").value)||rc.rate):rc.rate;},
          sum:function(paid,tj){
            var t=JSON.parse(JSON.stringify(d));t.currency=root.querySelector("#fCur").value;
            t.rate=Number(root.querySelector("#fRate").value)||0;
            var tot=Math.round(cellNum(root.querySelector("#fAmt").value)*100)/100;
            t.items=[{qty:1,price:tot}];
            return reqPaySum(t,rc,paid,tj);
          }});
        ["#fAmt","#fRate","#fCur"].forEach(function(q){root.querySelector(q).addEventListener("input",rped.sum);root.querySelector(q).addEventListener("change",rped.sum);});
        root._pays=rped.get;
      }

      var amt=root.querySelector("#fAmt"),tj=root.querySelector("#fTjs"),rt=root.querySelector("#fRate");
      var upd=function(){tj.value=nf(cellNum(amt.value)*(Number(rt.value)||0),2);};
      amt.oninput=upd; rt.addEventListener("input",upd);
      root.querySelector("#fCur").addEventListener("change",function(){setTimeout(upd,0);});
      upd();
    },
    onOk:function(root){
      d.number=root.querySelector("#fNum").value.trim();
      d.date=root.querySelector("#fDate").value;
      d.company=root.querySelector("#fComp").value;
      // contractId, code, tranche, ceh не трогаем: их в форме нет
      d.currency=root.querySelector("#fCur").value.trim();
      d.rate=Number(root.querySelector("#fRate").value)||0;
      d.purpose=root.querySelector("#fPurp").value.trim();
      d.purposeShort=root.querySelector("#fShort").value.trim();
      if(!d.number){toast("Рақами дархостро нависед",true);return false;}
      var total=Math.round(cellNum(root.querySelector("#fAmt").value)*100)/100;
      if(!(total>0)){toast("Маблағи умумиро нависед · укажите общую сумму",true);return false;}
      // одна строка «сумма»: бланк, бюджет и реестр считают по ней, как раньше
      if(total!==Math.round(reqTotalCur(d)*100)/100||(d.items||[]).length!==1){
        var it0=(d.items||[])[0]||{};
        var UNIT={USD:"доллар",EUR:"евро","СОМ":"сомонӣ",CNY:"юан",RUB:"рубл"};
        d.items=[{name:it0.name||d.purposeShort||"",unit:UNIT[normCur(d.currency)]||d.currency||"",qty:1,price:total}];
      }
      var pays=root._pays?root._pays():{add:[],del:[]},hasPays=pays.add.length||pays.del.length;
      if(!payCheck(pays))return false;
      /* изменились ли сами поля заявки (а не только платежи): только платежи —
         заявку не пересохраняем, иначе у подписанной снялись бы визы */
      var KEYS=["number","date","company","currency","rate","purpose","purposeShort"];
      var changed=isNew||KEYS.some(function(k){return String(d[k]==null?"":d[k])!==String(r[k]==null?"":r[k]);})||
        Math.round(reqTotalCur(d)*100)!==Math.round(reqTotalCur(r)*100)||JSON.stringify(d.items)!==JSON.stringify(r.items);
      if(!changed){
        if(hasPays)savePays(rc.id,pays); else toast("Тағйирот нест · изменений нет");
        return;
      }
      if(OFFLINE){
        if(!d.id)d.id="r"+Date.now().toString(36);
        var i=S.requests.findIndex(function(x){return x.id===d.id;});
        if(i>=0)S.requests[i]=d; else S.requests.push(d);
        S.selReq=d.id;localSave();render();toast("Сабт шуд");
        if(hasPays)savePays(rc.id,pays);
        return;
      }
      /* Правка уже отправленной заявки: сервер требует force и снимает визы —
         подписывали другой документ. Предупреждаем до отправки. */
      var sent=!isNew&&r&&r.submittedAt, vis=sent?visaCount(r):0;
      var go=function(){
        send("saveRequest",{request:d,force:sent?true:undefined},
          isNew?"Дархост сохта шуд":"Сабт шуд").then(function(res){
          if(res&&res.id)S.selReq=res.id; render();
          if(hasPays&&rc)return savePays(rc.id,pays);
        });
      };
      if(vis){
        /* это окно закроется после onOk и затёрло бы новое — открываем следом */
        setTimeout(function(){ modal({
          title:"Таҳрири дархости имзошуда",
          danger:true,
          body:"<p>Дархост аллакай "+vis+" имзо дорад. Пас аз таҳрир имзоҳо бекор "+
            "мешаванд ва мувофиқа аз нав оғоз меёбад.</p>"+
            '<p class="hint">Подписывали другой текст, поэтому визы снимаются.</p>',
          okText:"Таҳрир кардан",
          onOk:go
        }); },0);
        return;
      }
      go();
    }
  });
}
/* opts (необязательно): prefill — поля из разобранного договора,
   attach — файл договора, прикрепляется к контракту после сохранения,
   note — пояснение сверху формы, after — что делать дальше (следующий файл). */
/* ── № т/р — порядковый номер контракта из реестра Excel (колонка «№»).
   Он хранится в id: строка 1 реестра → «c-01», 22 → «c-22». ── */
function seqOf(c){
  if(!c)return 0;
  if(Number(c.seq))return Number(c.seq);          // «№ Договора» из реестра или из карточки
  var m=/^c-(\d{1,4})$/.exec(String(c.id||""));    // старые записи: номер строки реестра в id
  return m?Number(m[1]):0;
}
/* № т/р заявки: с сервера, а у старых заявок без него — по порядку создания
   (сервер раздаёт им номера тем же правилом при следующем сохранении) */
function reqSeqOf(r){
  if(!r)return 0;
  if(Number(r.seq))return Number(r.seq);
  var order=S.requests.slice().sort(function(a,b){
    return String(a.createdAt||"").localeCompare(String(b.createdAt||""))||String(a.id).localeCompare(String(b.id));
  });
  for(var i=0;i<order.length;i++)if(order[i].id===r.id)return i+1;
  return 0;
}
function byReqSeq(a,b){ return reqSeqOf(a)-reqSeqOf(b); }
function conIdFor(n){ return "c-"+(n<10?"0"+n:String(n)); }
function conBySeq(n){
  for(var i=0;i<S.contracts.length;i++)if(seqOf(S.contracts[i])===n)return S.contracts[i];
  return null;
}
function nextSeq(){
  var max=0; S.contracts.forEach(function(c){max=Math.max(max,seqOf(c));});
  return max+1;
}
/* «(01) Договор…pdf», «01 Договор», «1. Договор», «№3 — …» → 1, 1, 1, 3 */
function seqFromName(name){
  var m=/^\s*[(\[]?\s*№?\s*(\d{1,4})\s*[)\].\-_–—\s]/.exec(String(name||""));
  return m?Number(m[1]):0;
}
/* ── валюты: один список для контракта и заявки ──
   «СОМ» — как в реестре финотдела; TJS, сомони, сомонӣ приводим к нему. */
var CURRENCIES=[["USD","USD · доллар"],["EUR","EUR · евро"],["СОМ","СОМ · сомонӣ"],["CNY","CNY · юань"],["RUB","RUB · рубль"]];
function normCur(v){
  var s=String(v||"").trim().toUpperCase();
  if(/^(TJS|СОМ|СОМОНИ|СОМОНӢ|SOM|SOMONI)$/.test(s))return "СОМ";
  if(/^(RMB|CNY|ЮАНЬ)$/.test(s))return "CNY";
  if(/^(RUR|RUB|РУБ|РУБЛЬ)$/.test(s))return "RUB";
  if(/^(\$|ДОЛЛАР)$/.test(s))return "USD";
  if(/^(€|ЕВРО)$/.test(s))return "EUR";
  return s;
}
function curSelect(id,cur){
  var v=normCur(cur),has=false;
  var opts=CURRENCIES.map(function(c){if(c[0]===v)has=true;
    return '<option value="'+c[0]+'"'+(c[0]===v?" selected":"")+">"+esc(c[1])+"</option>";}).join("");
  // редкая валюта из старых записей не теряется
  if(v&&!has&&v!=="—")opts='<option value="'+esc(v)+'" selected>'+esc(v)+"</option>"+opts;
  if(!v||v==="—")opts='<option value="" selected>— интихоб кунед —</option>'+opts;
  return '<select id="'+id+'">'+opts+"</select>";
}
/* сомонӣ → курс 1, при смене обратно курс не трогаем */
function wireCur(root,curId,rateId){
  var sel=root.querySelector("#"+curId),rate=rateId&&root.querySelector("#"+rateId);
  if(sel&&rate)sel.addEventListener("change",function(){if(sel.value==="СОМ")rate.value="1";});
}
/* ── «Заявка ва тақсим» из дархостов контракта ──
   Заявка — каждая поданная заявка, выделено — утверждённые и оплаченные.
   Первая заявка — колонки «Заявка / Выделено» реестра, вторая и следующие —
   «Заявка-2 / Выделено-2». Если заявок в системе нет — старые цифры реестра. */
function conRequests(c){
  return S.requests.filter(function(r){return r.contractId===c.id&&derivedStatus(r)!=="draft";})
    .sort(byDate);
}
function conAlloc(c){
  var n=function(x){return Number(x)||0;};
  var rs=conRequests(c);
  if(!rs.length)return {fromReq:false,
    req1:n(c.reqAmount),req1Tjs:n(c.reqTjs),alloc1:n(c.allocAmount),alloc1Tjs:n(c.allocTjs),
    req2Rate:n(c.req2Rate),req2:n(c.req2Amount),req2Tjs:n(c.req2Tjs),
    alloc2Rate:n(c.alloc2Rate),alloc2:n(c.alloc2Amount),alloc2Tjs:n(c.alloc2Tjs),total:n(c.allocTotal)};
  var ok=function(r){var st=derivedStatus(r);return st==="approved"||st==="paid";};
  var a={fromReq:true,req1:0,req1Tjs:0,alloc1:0,alloc1Tjs:0,req2Rate:0,req2:0,req2Tjs:0,
    alloc2Rate:0,alloc2:0,alloc2Tjs:0,total:0};
  rs.forEach(function(r,i){
    var cur=reqTotalCur(r),tjs=reqTotalTjs(r),k=i===0?"1":"2";
    a["req"+k]+=cur; a["req"+k+"Tjs"]+=tjs;
    if(i>0&&!a.req2Rate)a.req2Rate=n(r.rate);
    if(ok(r)){a["alloc"+k]+=cur;a["alloc"+k+"Tjs"]+=tjs;a.total+=cur;
      if(i>0&&!a.alloc2Rate)a.alloc2Rate=n(r.rate);}
  });
  return a;
}
function conReqTable(c){
  var rs=conRequests(c);
  if(!rs.length)return "";
  var tc=0,tt=0;
  return '<div class="tablescroll"><table class="grid trgrid"><thead><tr><th>Рақам · номер</th><th>Сана</th>'+
    '<th class=r>Маблағ ('+esc(c.currency||"")+')</th><th class=r>Сомонӣ</th><th>Ҳолат</th></tr></thead><tbody>'+
    rs.map(function(r){
      var cur=reqTotalCur(r),tjs=reqTotalTjs(r),st=STATUS[derivedStatus(r)];
      tc+=cur; tt+=tjs;
      return '<tr><td class="mono">'+esc(r.number||"—")+"</td><td>"+dRu(r.date)+'</td><td class="r num">'+nf(cur,2)+
        '</td><td class="r num">'+nf(tjs,2)+'</td><td><span class="badge '+st.cls+'">'+esc(st.short)+"</span></td></tr>";
    }).join("")+'</tbody><tfoot><tr><td colspan=2>Ҳамагӣ</td><td class="r num">'+nf(tc,2)+
    '</td><td class="r num">'+nf(tt,2)+"</td><td></td></tr></tfoot></table></div>";
}
/* поля блока «Иловагӣ» без id — для дополнительных блоков */
function extraFields(x){
  return '<div class="fgrid">'+
    '<div><label class="f">Сех · цех</label><select data-k="ceh">'+cehOptions(x.ceh)+"</select></div>"+
    '<div><label class="f">Протокол</label><select data-k="protocolId"><option value="">— бе протокол —</option>'+
    (S.protocols||[]).map(function(p){
      return '<option value="'+esc(p.id)+'"'+(String(x.protocolId||"")===p.id?" selected":"")+">№ "+esc(p.number)+" · "+dRu(p.date)+"</option>";
    }).join("")+"</select></div>"+
    '<div><label class="f">Рамзи буҷет · статья</label><select data-k="code"><option value="">— бе рамз —</option>'+
    BUDGET_CODES.map(function(c){
      return '<option value="'+c.code+'"'+(String(x.code||"")===c.code?" selected":"")+">"+c.code+" — "+esc(c.name)+"</option>";
    }).join("")+"</select></div>"+
    '<div><label class="f">Бонки пардохткунанда</label><input data-k="bank" value="'+esc(x.bank||"")+'"></div>'+
    '<div><label class="f">ГТД</label><input data-k="gtd" value="'+esc(x.gtd||"")+'"></div>'+
    '<div><label class="f">Файли шартнома</label><input data-k="file" value="'+esc(x.file||"")+'" placeholder="контракт.pdf"></div>'+
    "</div>";
}
function editContract(c,opts){
  opts=opts||{};
  var isNew=!c;
  var d=c?JSON.parse(JSON.stringify(c)):{
    no:"",date:new Date().toISOString().slice(0,10),supplier:"",country:"",object:"Мармарӣ",
    product:"",currency:"EUR",rate:10.81,bank:"",invoice:0,gtd:"",file:"",payments:[]
  };
  if(opts.prefill)for(var pk in opts.prefill){var pv=opts.prefill[pk];if(pv)d[pk]=pv;}
  /* Новый контракт получает следующий порядковый номер (№ т/р), как строки
     реестра Excel: id «c-23». № шартнома — свой, из договора. */
  if(isNew&&!d.seq)d.seq=opts.seq&&!conBySeq(opts.seq)?opts.seq:nextSeq();
  if(!isNew&&!d.seq)d.seq=seqOf(d)||"";
  if(opts.attach&&!d.file)d.file=opts.attach.name;
  var pl=(d.plan&&d.plan.length?d.plan:[{},{},{}]).slice();
  var num=function(id,label,val,hint){
    return '<div><label class="f">'+label+'</label><input id="'+id+'" class="num" inputmode="decimal" value="'+
      esc(val===0||val?val:"")+'">'+(hint?'<span class="fh">'+hint+"</span>":"")+"</div>";
  };
  modal({
    title:isNew?"Шартномаи нав":"Таҳрири шартнома",
    wide:true,
    onCancel:opts.after||null,
    body:(opts.note?'<div class="notice">'+opts.note+"</div>":"")+
      '<fieldset class="grp"><legend>Шартнома</legend>'+
      '<div class="fgrid"><div><label class="f">№ т/р · № договора</label><input id="cSeq" class="num" inputmode="numeric" value="'+
        esc(d.seq||"")+'"><span class="fh">порядковый, как в реестре Excel; файлы «('+esc(d.seq||"1")+') …» прикладываются сюда</span></div>'+
      '<div><label class="f">№ шартнома *</label><input id="cNo" value="'+esc(d.no)+'"></div>'+
      '<div><label class="f">Сана</label><input id="cDate" type="date" value="'+esc(d.date)+'"></div>'+
      '<div><label class="f">Объекти дахлдор</label><input id="cObj" value="'+esc(d.object)+'"></div></div>'+
      '<div class="fgrid"><div><label class="f">Интиқолдиҳанда *</label><input id="cSup" value="'+esc(d.supplier)+'"></div>'+
      '<div><label class="f">Давлат</label><input id="cCty" value="'+esc(d.country)+'"></div></div>'+
      '<div><label class="f">Маҳсулот</label><input id="cProd" value="'+esc(d.product)+'"></div></fieldset>'+

      '<fieldset class="grp"><legend>Маблағ ва курс</legend><div class="fgrid">'+
      '<div><label class="f">Асъор</label>'+curSelect("cCur",d.currency)+'</div>'+
      num("cRate","Курси ҳисобӣ",d.rate,"курс заявки")+
      num("cInv","Маблағи ИНВОЙС *",d.invoice)+
      "</div></fieldset>"+

      /* Заявка ва тақсим — не вводится руками: берётся из дархостов контракта */
      /* Пардохтҳо — уже внесённые и новые прямо в форме: сохраняются вместе с контрактом */
      '<fieldset class="grp"><legend>Пардохтҳо · платежи</legend><div id="payBox"></div>'+
      '<button class="btn sm" type="button" id="payAdd">+ Пардохт</button></fieldset>'+
      '<fieldset class="grp"><legend>Заявка ва тақсим · из дархостов</legend>'+
      '<div id="reqPick"></div>'+
      '<button class="btn sm" type="button" id="reqAdd">+ Дархост</button>'+
      '<p class="hint" style="margin-top:8px">Выберите заявки этого контракта из списка — номер, дата и сумма '+
      "подставятся сами. Новая заявка создаётся на вкладке «Дархостҳо».</p></fieldset>"+

      '<fieldset class="grp"><legend>Графики пардохт</legend>'+
      '<div class="splitbar"><span>Маблағи шартномаро ба</span>'+
      '<select id="cSplitN">'+[1,2,3,4,5,6,8,10,12].map(function(n){
        return "<option"+(n===3?" selected":"")+">"+n+"</option>";}).join("")+"</select>"+
      '<span>транш</span>'+
      '<input id="cSplitP" placeholder="30/60/10" title="доли в процентах; пусто — поровну">'+
      '<button class="btn sm" type="button" id="cSplit">Ҷудо кардан · разбить</button></div>'+
      '<div id="trList"></div>'+
      '<button class="btn sm" type="button" id="cTrAdd">+ Транш</button>'+
      '<p class="hint" id="planHint"></p></fieldset>'+

      '<fieldset class="grp"><legend>Иловагӣ</legend><div class="fgrid">'+
      '<div><label class="f">Сех · цех</label><select id="cCeh">'+cehOptions(d.ceh)+"</select></div>"+
      '<div><label class="f">Протокол</label><select id="cProto">'+
      '<option value="">— бе протокол —</option>'+(S.protocols||[]).map(function(x){
        return '<option value="'+esc(x.id)+'"'+(String(d.protocolId||"")===x.id?" selected":"")+">"+
          "№ "+esc(x.number)+" · "+dRu(x.date)+"</option>";
      }).join("")+"</select></div>"+
      '<div><label class="f">Рамзи буҷет · статья</label><select id="cCode">'+
      '<option value="">— бе рамз —</option>'+BUDGET_CODES.map(function(x){
        return '<option value="'+x.code+'"'+(String(d.code||"")===x.code?" selected":"")+">"+
          x.code+" — "+esc(x.name)+"</option>";
      }).join("")+"</select></div>"+
      '<div><label class="f">Бонки пардохткунанда</label><input id="cBank" value="'+esc(d.bank)+'"></div>'+
      '<div><label class="f">ГТД</label><input id="cGtd" value="'+esc(d.gtd)+'"></div>'+
      '<div><label class="f">Файли шартнома</label><input id="cFile" value="'+esc(d.file||"")+
      '" placeholder="контракт.pdf"></div></div></fieldset>'+
      /* ещё блоки «Иловагӣ» — те же 6 полей ещё раз (другой цех, статья, ГТД…) */
      '<div id="extraSets"></div>'+
      '<button class="btn sm" type="button" id="extraAdd">+ Иловагӣ · ещё блок</button>',
    okText:"Нигоҳ доштан",
    onOpen:function(root){
      wireCur(root,"cCur","cRate");
      /* выбор дархостов: строки с выпадающим списком всех заявок */
      var pick=(d.id?S.requests.filter(function(r){return r.contractId===d.id;}).sort(byDate)
        .map(function(r){return r.id;}):[]);
      var reqLabel=function(r){
        return (r.number||"—")+" · "+dRu(r.date)+" · "+nf(reqTotalCur(r),2)+" "+(r.currency||"")+
          " · "+STATUS[derivedStatus(r)].short;
      };
      /* Дархост пишется на один контракт. В список — только заявки этого контракта
         и свободные (без контракта); заявки чужих контрактов не предлагаем. */
      var pickable=function(q){ return (d.id&&q.contractId===d.id)||!q.contractId||!findCon(q.contractId); };
      var drawPick=function(){
        var box=root.querySelector("#reqPick");
        var all=S.requests.filter(pickable).sort(byDateDesc);
        var tc=0,tt=0;
        box.innerHTML=pick.map(function(id,i){
          var r=findReq(id);
          if(r){tc+=reqTotalCur(r);tt+=reqTotalTjs(r);}
          return '<div class="trrow reqrow"><span class="trn">'+(i+1)+'</span><select data-i="'+i+'">'+
            '<option value="">— дархостро интихоб кунед · выберите заявку —</option>'+
            all.map(function(q){
              var taken=pick.indexOf(q.id)>-1&&q.id!==id;
              return taken?"":'<option value="'+esc(q.id)+'"'+(q.id===id?" selected":"")+">"+esc(reqLabel(q))+"</option>";
            }).join("")+"</select>"+
            '<span class="num r">'+(r?nf(reqTotalCur(r),2):"")+'</span><button type="button" class="x" data-del="'+i+
            '" title="Хориҷ кардан · убрать">×</button></div>';
        }).join("")+(pick.length?'<p class="hint">Ҳамагӣ: <b class="num">'+nf(tc,2)+"</b> · сомонӣ <b class=\"num\">"+
          nf(tt,2)+"</b></p>":"")+
          (all.filter(function(q){return pick.indexOf(q.id)<0;}).length?"":
            '<p class="hint">Свободных заявок нет: все дархосты уже относятся к своим контрактам. '+
            "Заявку на этот контракт создайте на вкладке «Дархостҳо», выбрав в ней этот контракт.</p>");
        var add=root.querySelector("#reqAdd");
        if(add)add.disabled=!all.filter(function(q){return pick.indexOf(q.id)<0;}).length;
        [].forEach.call(box.querySelectorAll("select"),function(sl){
          sl.onchange=function(){pick[Number(sl.dataset.i)]=sl.value;drawPick();};
        });
        [].forEach.call(box.querySelectorAll("[data-del]"),function(b){
          b.onclick=function(){pick.splice(Number(b.dataset.del),1);drawPick();};
        });
      };
      root.querySelector("#reqAdd").onclick=function(){pick.push("");drawPick();};
      root._pick=function(){return pick.filter(Boolean);};
      drawPick();
      function recalc(){
        var inv=Number(root.querySelector("#cInv").value)||0;
        var s=0,ins=root.querySelectorAll("#trList .ts");
        for(var i=0;i<ins.length;i++)s+=Number(ins[i].value)||0;
        var h=root.querySelector("#planHint");
        if(!s){h.textContent="График не задан — остаток считается от фактических оплат.";h.style.color="";return;}
        var diff=inv-s;
        h.innerHTML="По графику <b>"+nf(s,0)+"</b> из <b>"+nf(inv,0)+"</b>"+
          (Math.abs(diff)>0.5?" · расхождение <b>"+nf(diff,0)+"</b>":" · сходится");
        h.style.color=Math.abs(diff)>0.5?"var(--wait)":"var(--ok)";
      }
      /* Разбивка суммы инвойса на транши: поровну или по долям «30/60/10».
         Последнему траншу достаётся остаток, чтобы сумма сходилась до копейки. */
      root.querySelector("#cSplit").onclick=function(){
        var inv=Number(root.querySelector("#cInv").value)||0;
        if(!inv){toast("Аввал маблағи инвойсро ворид кунед · сначала сумма инвойса",true);return;}
        var n=Number(root.querySelector("#cSplitN").value)||3;
        var raw=root.querySelector("#cSplitP").value.trim();
        var parts=raw?raw.split(/[^0-9.,]+/).filter(Boolean).map(function(x){
          return Number(String(x).replace(",","."))||0;}):[];
        if(parts.length){
          n=parts.length;
          var ps=parts.reduce(function(a,b){return a+b;},0);
          if(Math.abs(ps-100)>0.01){toast("Ҳиссаҳо бояд 100% шаванд · доли должны давать 100 %",true);return;}
        }else{
          parts=[];for(var k=0;k<n;k++)parts.push(100/n);
        }
        var old=readTr(),used=0;
        pl=[];
        for(var i=0;i<n;i++){
          var sum=(i===n-1)?Math.round((inv-used)*100)/100:Math.round(inv*parts[i])/100;
          used+=sum;
          pl.push({cond:(old[i]&&old[i].cond)||(nf(parts[i],parts[i]%1?1:0)+" %"),amount:sum});
        }
        drawTr();
      };
      /* Транши — список любой длины: «+ Транш» добавляет строку, × убирает. */
      function readTr(){
        var out=[],rs=root.querySelectorAll("#trList .trrow");
        for(var i=0;i<rs.length;i++)out.push({cond:rs[i].querySelector(".tc").value.trim(),
          amount:Number(rs[i].querySelector(".ts").value)||0});
        return out;
      }
      function drawTr(){
        root.querySelector("#trList").innerHTML=pl.map(function(x,i){
          return '<div class="trrow"><span class="trn">'+(i+1)+'</span>'+
            '<input class="tc" value="'+esc(x.cond||"")+'" placeholder="Транш '+(i+1)+' — шарт / сана">'+
            '<input class="ts num" inputmode="decimal" value="'+esc(x.amount||x.amount===0&&x.cond?x.amount:"")+
            '" placeholder="Маблағ">'+
            '<button class="x" type="button" data-trdel="'+i+'" title="Траншро нест кардан">×</button></div>';
        }).join("");
        var ds=root.querySelectorAll("[data-trdel]");
        for(var k=0;k<ds.length;k++)(function(b){
          b.onclick=function(){pl=readTr();pl.splice(Number(b.dataset.trdel),1);drawTr();};
        })(ds[k]);
        var ts=root.querySelectorAll("#trList .ts");
        for(var j=0;j<ts.length;j++)ts[j].oninput=recalc;
        recalc();
      }
      root.querySelector("#cTrAdd").onclick=function(){
        pl=readTr();pl.push({});drawTr();
        var cs=root.querySelectorAll("#trList .tc");cs[cs.length-1].focus();
      };
      root.querySelector("#cInv").oninput=recalc;
      drawTr();
      var ex=(d.extra||[]).map(function(x){return Object.assign({},x);});
      var drawEx=function(){
        var box=root.querySelector("#extraSets");
        box.innerHTML=ex.map(function(x,i){
          return '<fieldset class="grp exset" data-i="'+i+'"><legend>Иловагӣ '+(i+2)+
            ' <button type="button" class="x" data-exdel="'+i+'" title="Нест кардан · убрать блок">×</button></legend>'+
            extraFields(x)+"</fieldset>";
        }).join("");
        [].forEach.call(box.querySelectorAll("[data-exdel]"),function(b){
          b.onclick=function(){readEx();ex.splice(Number(b.dataset.exdel),1);drawEx();};
        });
      };
      var readEx=function(){
        [].forEach.call(root.querySelectorAll("#extraSets .exset"),function(fs){
          var x=ex[Number(fs.dataset.i)],g=function(k){return fs.querySelector('[data-k="'+k+'"]').value.trim();};
          x.ceh=g("ceh");x.protocolId=g("protocolId");x.code=g("code");x.bank=g("bank");x.gtd=g("gtd");x.file=g("file");
        });
      };
      root.querySelector("#extraAdd").onclick=function(){
        if(API&&serverOld()){toast(OLD_SERVER_MSG,true);return;}
        readEx();ex.push({});drawEx();
      };
      root._extra=function(){readEx();return ex.filter(function(x){return x.ceh||x.protocolId||x.code||x.bank||x.gtd||x.file;});};
      /* ── платежи в форме ── */
      var linkedReqs=function(){return d.id?S.requests.filter(function(r){return r.contractId===d.id;}):[];};
      var ped=payEditor(root,{box:"#payBox",add:"#payAdd",pays:d.payments||[],
        cur:function(){return root.querySelector("#cCur").value;},
        rate:function(){return Number(root.querySelector("#cRate").value)||Number(d.rate)||0;},
        reqs:linkedReqs,
        sum:function(paid,tj,n){
          var cur=root.querySelector("#cCur").value,inv=cellNum(root.querySelector("#cInv").value);
          return 'Пардохтшуда: <b class="num">'+nf(paid,2)+" "+esc(cur)+"</b> · "+
            'бақия: <b class="num">'+nf(inv-paid,2)+"</b> · ба сомонӣ: <b class=\"num\">"+nf(tj,2)+"</b>"+
            (n&&!linkedReqs().length?' · <span style="color:var(--wait)">без дархоста платёж в бюджет не попадёт</span>':"");
        }});
      ["#cCur","#cInv"].forEach(function(q){root.querySelector(q).addEventListener("input",ped.sum);root.querySelector(q).addEventListener("change",ped.sum);});
      root._pays=ped.get;
      drawEx();
    },
    onOk:function(root){
      d.no=root.querySelector("#cNo").value.trim();
      d.code=root.querySelector("#cCode").value;
      d.protocolId=root.querySelector("#cProto").value;
      d.ceh=root.querySelector("#cCeh").value;
      d.date=root.querySelector("#cDate").value;
      d.supplier=root.querySelector("#cSup").value.trim();
      d.country=root.querySelector("#cCty").value.trim();
      d.seq=Number(root.querySelector("#cSeq").value)||"";
      var dupSeq=d.seq?conBySeq(d.seq):null;
      if(dupSeq&&dupSeq.id!==d.id){toast("№ т/р "+d.seq+" уже у контракта № "+dupSeq.no,true);return false;}
      d.object=root.querySelector("#cObj").value.trim();
      d.product=root.querySelector("#cProd").value.trim();
      d.currency=root.querySelector("#cCur").value.trim();
      d.rate=Number(root.querySelector("#cRate").value)||0;
      d.invoice=Number(root.querySelector("#cInv").value)||0;
      d.bank=root.querySelector("#cBank").value.trim();
      d.gtd=root.querySelector("#cGtd").value.trim();
      d.file=root.querySelector("#cFile").value.trim();
      if(root._extra)d.extra=root._extra();
      // reqAmount, allocAmount… (цифры старого реестра) не трогаем — они хранятся как были
      d.plan=[];
      var trs=root.querySelectorAll("#trList .trrow");
      for(var ti=0;ti<trs.length;ti++){
        var tx={cond:trs[ti].querySelector(".tc").value.trim(),amount:Number(trs[ti].querySelector(".ts").value)||0};
        if(tx.cond||tx.amount)d.plan.push(tx);
      }
      if(!d.no){toast("Рақами шартномаро нависед",true);return false;}
      if(!d.supplier){toast("Интиқолдиҳандаро нависед · укажите поставщика",true);return false;}
      if(!(Number(d.invoice)||0)){toast("Маблағи ИНВОЙС холӣ · укажите сумму инвойса",true);return false;}
      var pays=root._pays?root._pays():{add:[],del:[]};
      if(!payCheck(pays))return false;
      if(OFFLINE){
        if(!d.id)d.id="c"+Date.now().toString(36);
        var i=S.contracts.findIndex(function(x){return x.id===d.id;});
        if(i>=0)S.contracts[i]=d; else S.contracts.push(d);
        S.selCon=d.id;localSave();render();toast("Сабт шуд");
        if(pays.add.length||pays.del.length)savePays(d.id,pays);
        return;
      }
      var picks=root._pick?root._pick():[];
      var before=d.id?S.requests.filter(function(r){return r.contractId===d.id;}).map(function(r){return r.id;}).sort().join(","):"";
      var linkChanged=picks.slice().sort().join(",")!==before;
      if(linkChanged&&API&&serverOld()){toast(OLD_SERVER_MSG,true);return false;}
      send("saveContract",{contract:d},isNew?"Шартнома сохта шуд":"Сабт шуд").then(function(res){
        if(res&&res.id)S.selCon=res.id; render();
        // привязка выбранных дархостов к контракту
        var chain=Promise.resolve();
        if(linkChanged&&res&&res.id)chain=send("linkRequests",{contractId:res.id,requestIds:picks},
          "Дархостҳо пайваст шуданд · заявки привязаны: "+picks.length);
        // платежи из формы: сначала удаления, потом новые — по одному
        if(res&&res.id&&(pays.add.length||pays.del.length))
          chain.then(function(){return savePays(res.id,pays);});
        if(opts.attach&&res&&res.id){
          uploadConFile(res.id,opts.attach,"Шартнома · договор").then(function(){
            toast("Шартнома сохта шуд, файл замима шуд · «"+opts.attach.name+"»");
            reload().then(function(){if(opts.after)opts.after();});
          }).catch(function(e){
            toast("Шартнома сохта шуд, но файл не приложился: "+(e.message||e),true);
            if(opts.after)opts.after();
          });
        }else if(opts.after)opts.after();
      });
    }
  });
}

/* ── выбор роли ── */
function openLogin(note){
  S.session=null; S.me=null; clearSession();
  S.gateErr=note||null; render();
}

/* ── личный кабинет: смена пароля и выход ── */
function openAccount(){
  var r=S.session&&S.session.role; if(!r)return;
  modal({
    title:"Ҳисоби корбар · учётная запись",
    body:'<div class="acc"><b>'+esc(r.name)+"</b>"+
      (r.admin?'<span class="adm">Маъмур · администратор — визы не ставит</span>':"")+
      "<span>"+esc(r.posRu)+"</span>"+
      (r.posTj?"<span>"+esc(r.posTj)+"</span>":"")+"</div>"+
      (API?'<button class="btn wide" id="acPw" type="button">Иваз кардани рамз · сменить пароль</button>':"")+
      '<button class="btn wide dang" id="acOut" type="button">Баромадан · выйти</button>',
    okText:"Пӯшидан",
    noCancel:true,
    onOpen:function(root,close){
      var pw=root.querySelector("#acPw");
      if(pw)pw.onclick=function(){close();openChangePassword();};
      root.querySelector("#acOut").onclick=function(){close();doLogout();};
    }
  });
}

function openChangePassword(){
  modal({
    title:"Иваз кардани рамз · смена пароля",
    body:'<div><label class="f">Рамзи ҳозира · текущий пароль</label>'+
      '<input id="cpOld" type="password" autocomplete="current-password"></div>'+
      '<div><label class="f">Рамзи нав · новый пароль</label>'+
      '<input id="cpNew" type="password" autocomplete="new-password"></div>'+
      '<div><label class="f">Такрори рамзи нав · ещё раз</label>'+
      '<input id="cpNew2" type="password" autocomplete="new-password"></div>'+
      '<p class="hint">Не короче 6 символов. Новый пароль сразу заменит старый в таблице — '+
      "запомните его: прочитать пароль там уже нельзя. Входы с других устройств закроются.</p>",
    okText:"Нигоҳ доштан",
    onOpen:function(root){root.querySelector("#cpOld").focus();},
    onOk:function(root){
      var o=root.querySelector("#cpOld").value,
          n=root.querySelector("#cpNew").value,
          n2=root.querySelector("#cpNew2").value;
      if(!o||!n){toast("Ҳар ду майдонро пур кунед · заполните поля",true);return false;}
      if(n.length<6){toast("Рамзи нав кӯтоҳ аст · не короче 6 символов",true);return false;}
      if(n!==n2){toast("Такрори рамз мувофиқ нест · пароли не совпадают",true);return false;}
      if(n===o){toast("Рамзи нав бояд фарқ кунад · новый пароль совпадает со старым",true);return false;}
      S.busy=true;render();
      apiPost("changePassword",{oldPassword:o,newPassword:n}).then(function(){
        S.busy=false;render();
        toast("Рамз иваз шуд · пароль изменён");
      }).catch(function(e){
        S.busy=false;render();
        toast(e.message||"Иваз нашуд",true);
        if(/Сессия|сессия/.test(e.message||""))openLogin("Сессия тамом шуд · войдите заново");
      });
    }
  });
}

function doLogout(){
  var name=S.session&&S.session.role?S.session.role.name:"";
  modal({
    title:"Баромад · выход",
    body:"<p>Выйти из учётной записи <b>"+esc(name)+"</b>?</p>"+
      '<p class="hint">Данные останутся видны, но ставить визы будет нельзя до следующего входа.</p>',
    okText:"Баромадан",
    onOk:function(){
      var t=S.session&&S.session.token;
      S.session=null; S.me=null; clearSession(); render();
      if(t)apiPost("logout",{token:t}).catch(function(){});
      toast("Шумо баромадед");
    }
  });
}

/* ── диалог и уведомление ── */
function modal(opt){
  var host=document.getElementById("modalHost");
  host.innerHTML='<div class="scrim"><div class="modal'+(opt.wide?" wide":"")+'" role="dialog" aria-modal="true">'+
    '<div class="mh"><h3>'+esc(opt.title)+'</h3></div><div class="mb">'+opt.body+"</div>"+
    '<div class="mf">'+(opt.noCancel?"":'<button class="btn" data-x="c">Бекор</button>')+
    '<button class="btn '+(opt.danger?"dang":"pri")+'" data-x="o">'+esc(opt.okText||"ОК")+"</button></div></div></div>";
  var root=host.querySelector(".modal");
  function close(){host.innerHTML="";document.removeEventListener("keydown",onKey);}
  // закрыли без «ОК» (Бекор, Esc, клик мимо) — сообщаем, например чтобы взять следующий файл
  function dismiss(){close();if(opt.onCancel)setTimeout(opt.onCancel,0);}
  function onKey(e){if(e.key==="Escape")dismiss();}
  var cancel=host.querySelector('[data-x="c"]'); if(cancel)cancel.onclick=dismiss;
  host.querySelector('[data-x="o"]').onclick=function(){
    if(opt.onOk&&opt.onOk(root)===false)return;
    close();
  };
  host.querySelector(".scrim").onclick=function(e){if(e.target===e.currentTarget)dismiss();};
  document.addEventListener("keydown",onKey);
  if(opt.onOpen)opt.onOpen(root,close);
  var f=root.querySelector("input,textarea,select,[data-role]"); if(f)f.focus();
}
var toastT=null;
function toast(msg,bad){
  var h=document.getElementById("toastHost");
  h.innerHTML='<div class="toast'+(bad?" bad":"")+'">'+esc(msg)+"</div>";
  clearTimeout(toastT);
  toastT=setTimeout(function(){h.innerHTML="";},bad?6000:3600);
}

/* ═══ импорт реестра из Excel ═══
   Структура файла «Мархилаи-2»: строка заголовков с «Номи Ташкилоти
   интиколдиханда», под ней два ряда подзаголовков, затем данные.
   Колонки ищем по названиям, а не по буквам — в разных версиях файла
   они сдвинуты. Первый «Курс» — курс заявки, последний — курс оплаты,
   по которому реально прошёл платёж. */
function cellText(v){ return v==null?"":String(v).replace(/\s+/g," ").trim(); }
function cellNum(v){
  if(v==null||v==="")return 0;
  if(typeof v==="number")return v;
  var s=String(v).replace(/\s| /g,"").replace(",",".").replace(/[^\d.\-]/g,"");
  var n=parseFloat(s);
  return isNaN(n)?0:n;
}
function excelDate(v){
  if(v==null||v==="")return "";
  if(v instanceof Date)return v.toISOString().slice(0,10);
  if(typeof v==="number"&&v>20000&&v<80000){
    var d=new Date(Date.UTC(1899,11,30+Math.floor(v)));
    return d.toISOString().slice(0,10);
  }
  var s=cellText(v);
  // 10.06.2026, 1.6.2026 и короткий год 31.03.26
  var m=s.match(/(\d{1,2})[.\/](\d{1,2})[.\/](\d{4}|\d{2})(?!\d)/);
  if(m){
    var y=Number(m[3]); if(y<100)y+=2000;
    return y+"-"+("0"+m[2]).slice(-2)+"-"+("0"+m[1]).slice(-2);
  }
  if(/^\d{4}-\d{2}-\d{2}/.test(s))return s.slice(0,10);
  return "";
}
function findCol(hdr,needle){
  for(var i=0;i<hdr.length;i++){
    var t=cellText(hdr[i]).toLowerCase();
    if(t&&t.indexOf(needle.toLowerCase())>-1)return i;
  }
  return -1;
}
function allCols(hdr,needle){
  var out=[];
  for(var i=0;i<hdr.length;i++){
    var t=cellText(hdr[i]).toLowerCase();
    if(t&&t.indexOf(needle.toLowerCase())>-1)out.push(i);
  }
  return out;
}
function parseRegistry(wb){
  var best=null;
  wb.SheetNames.forEach(function(name){
    var rows=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null});
    var hdr=-1;
    for(var i=0;i<Math.min(rows.length,15);i++){
      if(findCol(rows[i]||[],"номи ташкилоти")>-1){hdr=i;break;}
    }
    if(hdr<0)return;
    var r=readSheet(rows,hdr,name);
    if(r&&(!best||r.contracts.length>best.contracts.length))best=r;
  });
  return best;
}
/* Шапка реестра трёхэтажная: строка групп («ПО ДОГОВОРАМ», «ЗАЯВКА-2»,
   «Фактическая Оплата»), под ней подгруппы («Заявка», «Выделено»,
   «Оплата-1»), под ними — что лежит в колонке («Курс», «Сумма (Валюта)»,
   «Сумма (СОМ)», «Дата»). Ищем по этим надписям, а не по буквам. */
function groupRange(H,name){
  var from=-1;
  for(var i=0;i<H.length;i++){
    var t=cellText(H[i]).toLowerCase();
    if(t&&t.indexOf(name.toLowerCase())>-1){from=i;break;}
  }
  if(from<0)return null;
  var to=H.length;
  for(var j=from+1;j<H.length;j++){ if(cellText(H[j])){to=j;break;} }
  return [from,to];
}
function subRange(sub,range,name){
  if(!range)return null;
  var from=-1;
  for(var i=range[0];i<range[1];i++){
    var t=cellText(sub[i]).toLowerCase();
    if(t&&t.indexOf(name.toLowerCase())>-1){from=i;break;}
  }
  if(from<0)return null;
  var to=range[1];
  for(var j=from+1;j<range[1];j++){ if(cellText(sub[j])){to=j;break;} }
  return [from,to];
}
function colIn(sub,range,name){
  if(!range)return -1;
  for(var i=range[0];i<range[1];i++){
    var t=cellText(sub[i]).toLowerCase();
    if(t&&t.indexOf(name.toLowerCase())>-1)return i;
  }
  return -1;
}
function pairsIn(sub,range){
  var out=[],pending=-1;
  if(!range)return out;
  for(var k=range[0];k<range[1];k++){
    var s=cellText(sub[k]).toLowerCase();
    if(s.indexOf("дата")>-1)pending=k;
    else if(s.indexOf("сумма")>-1&&pending>-1){out.push([pending,k]);pending=-1;}
  }
  return out;
}

function readSheet(rows,hdr,sheetName){
  var H=rows[hdr]||[], sub=rows[hdr+2]||[], mid=rows[hdr+1]||[];
  var ci={
    date:findCol(H,"сана"), supplier:findCol(H,"номи ташкилоти"), country:findCol(H,"давлати"),
    no:findCol(H,"шартнома"), object:findCol(H,"объекти"), product:findCol(H,"номи махсулоти"),
    cur:findCol(H,"асъор"), invoice:findCol(H,"инвойс")
  };
  if(ci.supplier<0||ci.invoice<0)return null;
  /* «№ Договора» — порядковый номер договора (не путать с «№ шартнома» и группой «ПО ДОГОВОРАМ») */
  ci.seq=-1;
  for(var hi=0;hi<H.length;hi++)if(/№\s*договор|т\/р|№\s*тартиб/i.test(cellText(H[hi]))){ci.seq=hi;break;}
  /* «Курс» встречается и в шапке, и в ряду подзаголовков: первый по счёту —
     курс заявки, последний — курс, по которому деньги реально выделены. */
  var rates=allCols(H,"курс").concat(allCols(sub,"курс")).sort(function(a,b){return a-b;});
  var rateCol=rates.length?rates[0]:-1;
  var payRateCol=rates.length>1?rates[rates.length-1]:rateCol;

  var gPay=groupRange(H,"фактическая оплата")||groupRange(H,"факт оплата");
  var pairs=pairsIn(sub,gPay);

  /* остальные группы реестра — нужны, чтобы выгрузка вернула такой же файл */
  var gDog=groupRange(H,"по договорам")||groupRange(H,"заявка (по договорам)");
  var gZ2=groupRange(H,"заявка-2");
  var gPlan=groupRange(H,"к оплате");
  var dogReq=subRange(mid,gDog,"заявка"), dogAlloc=subRange(mid,gDog,"выделено");
  var z2Req=subRange(mid,gZ2,"заявка"), z2Alloc=subRange(mid,gZ2,"выделено");
  var planPairs=pairsIn(sub,gPlan);
  var colAllocTotal=findCol(H,"всего выделено");
  var cDogReqV=colIn(sub,dogReq,"валюта"), cDogReqS=colIn(sub,dogReq,"сом");
  var cDogAllV=colIn(sub,dogAlloc,"валюта"), cDogAllS=colIn(sub,dogAlloc,"сом");
  var cZ2ReqR=colIn(sub,z2Req,"курс"), cZ2ReqV=colIn(sub,z2Req,"валюта"), cZ2ReqS=colIn(sub,z2Req,"сом");
  var cZ2AllR=colIn(sub,z2Alloc,"курс"), cZ2AllV=colIn(sub,z2Alloc,"валюта"), cZ2AllS=colIn(sub,z2Alloc,"сом");

  /* Начало данных ищем, а не отсчитываем: в одних версиях файла под шапкой
     два ряда подзаголовков, в других строки идут сразу. */
  var start=-1;
  for(var si=hdr+1;si<Math.min(rows.length,hdr+7);si++){
    var rr=rows[si]||[];
    if(cellText(rr[ci.supplier])&&cellNum(rr[ci.invoice])>0){start=si;break;}
  }
  if(start<0)start=hdr+3;

  var contracts=[],payments=[],skipped=0;
  for(var rI=start;rI<rows.length;rI++){
    var row=rows[rI]||[];
    var sup=cellText(row[ci.supplier]);
    var first=cellText(row[0]).toLowerCase();
    if(first.indexOf("итог")>-1)break;
    var inv=cellNum(row[ci.invoice]);
    var line=row.slice(0,10).map(cellText).join(" ").toLowerCase();
    if(line.indexOf("итого")>-1)continue;           // строки итогов из нашей же выгрузки
    if(!sup){ if(inv)skipped++; continue; }
    if(/^(свод|заявка|выделено|остаток|основные|строител)/i.test(sup))continue;
    var num=cellText(row[0]).replace(/\D/g,"");
    var cid="c-"+(num?("00"+num).slice(-2):String(contracts.length+1));
    var rate=rateCol>-1?cellNum(row[rateCol]):1; if(!rate)rate=1;
    var rp=payRateCol>-1?cellNum(row[payRateCol]):rate; if(!rp)rp=rate;
    var at=function(col){return col>-1?cellNum(row[col]):0;};
    contracts.push({
      id:cid, seq:(ci.seq>-1?cellNum(row[ci.seq]):0)||Number(num)||"",
      no:cellText(row[ci.no])||"—", date:excelDate(row[ci.date]),
      supplier:sup, country:cellText(row[ci.country]), object:cellText(row[ci.object]),
      product:cellText(row[ci.product]), currency:cellText(row[ci.cur])||"—",
      rate:rate, bank:"", invoice:inv, gtd:"", file:"", payments:[],
      reqAmount:at(cDogReqV), reqTjs:at(cDogReqS),
      allocAmount:at(cDogAllV), allocTjs:at(cDogAllS),
      req2Rate:at(cZ2ReqR), req2Amount:at(cZ2ReqV), req2Tjs:at(cZ2ReqS),
      alloc2Rate:at(cZ2AllR)||rp, alloc2Amount:at(cZ2AllV), alloc2Tjs:at(cZ2AllS),
      allocTotal:at(colAllocTotal),
      plan:planPairs.slice(0,3).map(function(pp){
        /* дата транша в выгрузке — настоящая дата Excel (число дней) */
        var cv=row[pp[0]];
        var cond=(typeof cv==="number"&&cv>20000&&cv<80000)||cv instanceof Date?excelDate(cv):(cellText(cv)||excelDate(cv));
        return {cond:cond, amount:cellNum(row[pp[1]])};
      })
    });
    var c=contracts[contracts.length-1], n=0;
    pairs.forEach(function(p){
      var am=cellNum(row[p[1]]);
      if(!am)return;
      n++;
      c.payments.push({amount:am, date:excelDate(row[p[0]]), rate:rp,
                       tjs:Math.round(am*rp*100)/100, note:"Пардохти "+n});
    });
    payments.push.apply(payments,c.payments);
  }
  return {sheet:sheetName, contracts:contracts, payments:payments, skipped:skipped};
}

/* ═══ импорт договоров из PDF и Word ═══
   Каждый файл: читаем текст → находим номер, дату, поставщика, страну, валюту,
   сумму и товар → открываем форму «Шартномаи нав» с этими полями → после
   сохранения сам файл прикрепляется к контракту. Если такой номер уже есть —
   файл просто прикладывается к найденному контракту. */
var LIBCDN="https://cdnjs.cloudflare.com/ajax/libs/";
function loadScriptAny(urls){
  return new Promise(function(res,rej){
    var i=0;
    var next=function(){
      if(i>=urls.length)return rej(new Error("модуль не загрузился"));
      var u=urls[i++],sc=document.createElement("script");
      sc.src=u; sc.onload=function(){res(u);}; sc.onerror=next; document.head.appendChild(sc);
    };
    next();
  });
}
var PDF_READY=null,DOCX_READY=null;
function needPdf(){
  if(!PDF_READY)PDF_READY=loadScriptAny([LIBCDN+"pdf.js/3.11.174/pdf.min.js","lib/pdf.min.js"]).then(function(u){
    window.pdfjsLib.GlobalWorkerOptions.workerSrc=u.replace("pdf.min.js","pdf.worker.min.js");
  });
  return PDF_READY;
}
function needDocx(){
  if(!DOCX_READY)DOCX_READY=loadScriptAny([LIBCDN+"mammoth/1.6.0/mammoth.browser.min.js","lib/mammoth.browser.min.js"]);
  return DOCX_READY;
}
function readBuf(file){
  return new Promise(function(res,rej){
    var fr=new FileReader();
    fr.onload=function(){res(fr.result);}; fr.onerror=function(){rej(new Error("файл не прочитан"));};
    fr.readAsArrayBuffer(file);
  });
}
/* текст PDF построчно: куски одной строки склеиваем, строки — переводом строки */
function pdfToText(buf){
  var J="https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/";
  return window.pdfjsLib.getDocument({data:buf,cMapUrl:J+"cmaps/",cMapPacked:true,
    standardFontDataUrl:J+"standard_fonts/"}).promise.then(function(doc){
    var pages=[],n=Math.min(doc.numPages,10);
    var one=function(p){
      return doc.getPage(p).then(function(pg){return pg.getTextContent();}).then(function(tc){
        var out="",lastY=null;
        tc.items.forEach(function(it){
          var y=it.transform[5];
          if(lastY!==null&&Math.abs(y-lastY)>3)out+="\n";
          else if(out&&!/\s$/.test(out)&&it.str&&!/^\s/.test(it.str))out+=" ";
          out+=it.str; if(it.str)lastY=y;
          if(it.hasEOL){out+="\n";lastY=null;}
        });
        pages.push(out);
      });
    };
    var chain=Promise.resolve();
    for(var p=1;p<=n;p++)(function(p){chain=chain.then(function(){return one(p);});})(p);
    return chain.then(function(){return pages.join("\n\n");});
  });
}
function fileToText(file){
  var nm=file.name.toLowerCase();
  if(/\.pdf$/.test(nm))return needPdf().then(function(){return readBuf(file);}).then(pdfToText);
  if(/\.docx$/.test(nm))return needDocx().then(function(){return readBuf(file);}).then(function(buf){
    return window.mammoth.extractRawText({arrayBuffer:buf}).then(function(r){return r.value||"";});
  });
  if(/\.(txt|csv)$/.test(nm))return file.text();
  return Promise.resolve(null);   // .doc, сканы-картинки — текста не достать
}
function sameNo(a,b){
  var k=function(x){return String(x||"").toLowerCase().replace(/[\s_\-.\/№]/g,"");};
  return k(a)&&k(a)===k(b);
}
function importContractDocs(files){
  if(!API&&!OFFLINE){toast("Режими танҳо дидан",true);return;}
  if(API&&serverOld()){toast(OLD_SERVER_MSG,true);return;}
  var queue=files.slice(),total=files.length;
  var next=function(){
    var f=queue.shift();
    if(!f){if(total>1)toast("Ҳамаи файлҳо коркард шуданд · все файлы обработаны: "+total);return;}
    if(f.size>DOC_MAX){toast("«"+f.name+"» больше 8 МБ — пропущен",true);next();return;}
    var pos=(total>1?" ("+(total-queue.length)+" из "+total+")":"");
    toast("Хондани «"+f.name+"»…"+pos);
    /* «(01) Договор…» — номер строки реестра Excel: прикладываем к этому контракту */
    var sq=seqFromName(f.name), bySeq=sq?conBySeq(sq):null;
    if(bySeq){
      toast("«"+f.name+"» → № т/р "+sq+" · шартномаи № "+bySeq.no);
      S.tab="contracts";S.selCon=bySeq.id;render();
      addConDoc(bySeq,[f],next);
      return;
    }
    fileToText(f).then(function(text){
      var r=text?window.AvestoContractParse.parse(text):{found:[],chars:0};
      var ex=r.no?S.contracts.filter(function(c){return sameNo(c.no,r.no);})[0]:null;
      if(ex){
        toast("Шартномаи № "+ex.no+" аллакай ҳаст · такой контракт уже есть — прикладываем файл к нему");
        S.tab="contracts";S.selCon=ex.id;render();
        addConDoc(ex,[f],next);
        return;
      }
      var labels={no:"№",date:"сана",supplier:"интиқолдиҳанда",country:"давлат",currency:"асъор",invoice:"маблағ",product:"маҳсулот"};
      var note;
      if(text===null)note="<b>«"+esc(f.name)+"»</b>"+pos+": из этого формата текст не читается (старый .doc или картинка). "+
        "Заполните поля вручную — файл приложится к контракту после сохранения. Совет: сохраните договор как .docx или PDF.";
      else if(!r.chars)note="<b>«"+esc(f.name)+"»</b>"+pos+": в PDF нет текста — похоже на скан. Заполните поля вручную, файл приложится к контракту.";
      else note="<b>«"+esc(f.name)+"»</b>"+pos+": из договора взято — "+
        (r.found.length?r.found.map(function(k){return labels[k];}).join(", "):"ничего")+
        ". Проверьте поля и допишите недостающее (отмечены *). Файл приложится к контракту после сохранения.";
      S.tab="contracts";render();
      editContract(null,{seq:sq,prefill:{no:r.no,date:r.date,supplier:r.supplier,country:r.country,
        currency:r.currency,invoice:r.invoice,product:r.product},attach:f,note:note,after:next});
    }).catch(function(e){
      toast("«"+f.name+"» хонда нашуд: "+(e.message||e),true);
      next();
    });
  };
  next();
}

function openImport(){
  document.getElementById("xlsxInput").click();
}
function handleFiles(list){
  var files=[].slice.call(list||[]);
  if(!files.length)return;
  var xl=files.filter(function(f){return /\.(xlsx|xlsm|xls)$/i.test(f.name);});
  var docs=files.filter(function(f){return !/\.(xlsx|xlsm|xls)$/i.test(f.name);});
  if(xl.length)handleFile(xl[0]);            // Excel — реестр «Мархилаи-2», как раньше
  else if(docs.length)importContractDocs(docs); // PDF и Word — договоры по одному
}
function handleFile(file){
  if(!file)return;
  if(typeof XLSX==="undefined"){toast("Модули хониши Excel бор нашуд · не загрузился модуль чтения Excel",true);return;}
  var fr=new FileReader();
  fr.onerror=function(){toast("Файлро хондан нашуд · не удалось прочитать файл",true);};
  fr.onload=function(e){
    var parsed;
    try{
      /* без cellDates: иначе библиотека отдаёт даты объектом Date в местном
         поясе и число месяца уезжает на день. Серийный номер переводим сами. */
      var wb=XLSX.read(new Uint8Array(e.target.result),{type:"array"});
      parsed=parseRegistry(wb);
    }catch(err){ toast("Файл хонда нашуд: "+(err.message||err),true); return; }
    if(!parsed||!parsed.contracts.length){
      toast("Дар файл реестр ёфт нашуд · в файле не найден реестр контрактов",true);
      return;
    }
    previewImport(parsed,file.name);
  };
  fr.readAsArrayBuffer(file);
}
function previewImport(p,fname){
  var byCur={};
  p.contracts.forEach(function(c){
    var k=c.currency||"—";
    byCur[k]=byCur[k]||{inv:0,paid:0,n:0};
    byCur[k].inv+=Number(c.invoice)||0;
    byCur[k].paid+=paidSum(c);
    byCur[k].n++;
  });
  var rowsHtml=Object.keys(byCur).map(function(k){
    var g=byCur[k];
    return "<tr><td>"+esc(k)+'</td><td class="r num">'+g.n+'</td><td class="r num">'+nf(g.inv,2)+
      '</td><td class="r num">'+nf(g.paid,2)+'</td><td class="r num">'+nf(g.inv-g.paid,2)+"</td></tr>";
  }).join("");
  var over=p.contracts.filter(function(c){return paidSum(c)>(Number(c.invoice)||0)+0.5;});
  modal({
    title:"Импорт реестра",
    body:'<p class="hint">Файл: <b>'+esc(fname)+"</b> · лист «"+esc(p.sheet)+"»</p>"+
      '<div class="tw"><table class="items"><thead><tr><th>Асъор</th><th class="r">Шартнома</th>'+
      '<th class="r">Инвойс</th><th class="r">Пардохтшуда</th><th class="r">Бақия</th></tr></thead>'+
      "<tbody>"+rowsHtml+"</tbody></table></div>"+
      '<p class="hint">Распознано: <b>'+p.contracts.length+"</b> контрактов и <b>"+
      p.payments.length+"</b> фактических платежей."+
      (p.skipped?" Пропущено строк без поставщика: "+p.skipped+".":"")+"</p>"+
      (over.length?'<div class="notice" style="margin:0"><span>⚠</span><span>Переплата по '+over.length+
        " контракту(ам): "+esc(over.map(function(c){return c.supplier;}).slice(0,3).join(", "))+
        (over.length>3?" и др.":"")+"</span></div>":"")+
      '<div><label class="f">Что сделать с текущими данными</label>'+
      '<select id="impMode"><option value="replace">Заменить реестр целиком</option>'+
      '<option value="merge">Добавить и обновить по номеру контракта</option></select></div>'+
      (OFFLINE?'<p class="hint">База не подключена — данные сохранятся в этом браузере.</p>'
              :'<p class="hint">Данные будут записаны в таблицу Google Sheets.</p>'),
    okText:"Импорт",
    onOk:function(root){
      var mode=root.querySelector("#impMode").value;
      applyImport(p,mode);
    }
  });
}
function applyImport(p,mode){
  /* id контракта держит заявки, оплаты и файлы. Номер строки в Excel может
     сдвинуться (вставили новый договор сверху) — поэтому известным контрактам
     оставляем их прежний id, а новым даём такой, которого ещё нет. */
  var used={};
  p.contracts.forEach(function(c){
    var old=S.contracts.filter(function(x){return sameNo(x.no,c.no)&&(!x.supplier||!c.supplier||
      compKey(x.supplier).slice(0,8)===compKey(c.supplier).slice(0,8));})[0];
    if(old&&!used[old.id]){c.id=old.id;used[old.id]=1;}
    else c._new=1;
  });
  p.contracts.forEach(function(c){
    if(!c._new)return;
    delete c._new;
    var taken=function(id){return used[id]||S.contracts.some(function(x){return x.id===id;});};
    if(taken(c.id)){var k=1;while(taken("c-n"+k))k++;c.id="c-n"+k;}
    used[c.id]=1;
  });
  var next;
  if(mode==="replace")next=p.contracts.slice();
  else{
    next=S.contracts.slice();
    p.contracts.forEach(function(c){
      var i=-1;
      for(var j=0;j<next.length;j++)
        if(next[j].no&&c.no&&next[j].no===c.no&&next[j].supplier===c.supplier){i=j;break;}
      if(i>=0)next[i]=c; else next.push(c);
    });
  }
  if(!API){
    S.contracts=next; localSave(); render();
    toast("Импорт шуд: "+p.contracts.length+" шартнома"+(READONLY?" (танҳо дар ин браузер)":""));
    return;
  }
  send("importRegistry",{contracts:next},"Импорт шуд: "+p.contracts.length+" шартнома");
}

/* ═══ выгрузка реестра в Excel — та же шапка, что в файле финотдела ═══ */
var XCOL = 43; // A..AO — шапка финотдела, AP..AQ — цех и статья бюджета
function exportRegistry(){
  if(typeof XLSX==="undefined"){toast("Модули Excel бор нашуд",true);return;}
  /* по № т/р, как в реестре финотдела; без номера — в конце, по дате */
  var list=S.contracts.filter(conInScope).sort(bySeq);
  var A=function(){var r=[];for(var i=0;i<XCOL;i++)r.push(null);return r;};
  var rows=[A(),A(),A(),A(),A(),A()];
  rows[1][0]="Мархилаи -2 - ЗАЯВКИ на выделение ДС на "+dRu(new Date().toISOString());
  var h4=rows[3],h5=rows[4],h6=rows[5];
  ["№","Сана","Номи Ташкилоти интиколдиханда","Давлати интиколдиханда","№ шартнома",
   "Объекти дахлдор","Номи махсулоти воридшаванда","Асъор"].forEach(function(t,i){h4[i]=t;});
  h4[9]="Маблаги ИНВОЙС"; h4[10]="Курс";
  h4[11]="ПО ДОГОВОРАМ"; h4[17]="ЗАЯВКА-2"; h4[25]="ВСЕГО ВЫДЕЛЕНО";
  h4[26]="К оплате - согласно инвойса"; h4[33]="Фактическая Оплата";
  h4[39]="ВСЕГО ОПЛАТА"; h4[40]="Фактический Остаток к выплате от суммы контракта";
  h4[41]="Цех (Подразделение)"; h4[42]="Моддаи буҷет · статья";
  h5[11]="Заявка"; h5[13]="Выделено"; h5[15]="Остаток";
  h5[17]="Заявка"; h5[20]="Выделено"; h5[23]="Остаток";
  h5[26]="К оплате-1транш"; h5[28]="К оплате-2транш"; h5[30]="К оплате-3транш"; h5[32]="ИТОГО";
  h5[33]="Оплата-1"; h5[35]="Оплата-2"; h5[37]="Оплата-3";
  var V="Сумма (Валюта)", C="Сумма (СОМ)";
  [11,13,15].forEach(function(i){h6[i]=V;h6[i+1]=C;});
  h6[17]="Курс"; h6[18]=V; h6[19]=C;
  h6[20]="Курс"; h6[21]=V; h6[22]=C;
  h6[23]=V; h6[24]=C;
  [26,28,30].forEach(function(i){h6[i]="Дата";h6[i+1]="Сумма";});
  [33,35,37].forEach(function(i){h6[i]="Дата";h6[i+1]="Сумма";});

  var tot={};
  list.forEach(function(c,idx){
    var r=A(), n=function(x){return Number(x)||0;};
    var inv=n(c.invoice), paid=paidSum(c), plan=(c.plan||[]);
    var planSum=plan.reduce(function(s,x){return s+n(x.amount);},0);
    /* даты пишем как «дд.мм.гггг»: ISO-строку Excel распознаёт как дату
       и сдвигает её на день по часовому поясу */
    /* дата: «2026-06-10», «10.06.2026» или ISO со временем → 10.06.2026;
       строка с припиской («10.06.2026/01.09.2026») остаётся как есть.
       new Date("10.06.2026") в браузере — 6 октября, поэтому разбираем сами. */
    var dOut=function(s){
      s=String(s==null?"":s).trim(); var d=dayOf(s);
      if(!d)return s;
      return /^(\d{4}-\d{2}-\d{2}([T ][\d:.]+Z?)?|\d{2}\.\d{2}\.\d{4})$/.test(s)?d.slice(8)+"."+d.slice(5,7)+"."+d.slice(0,4):s;
    };
    /* условие транша: дата из графика (2026-06-17) → 17.06.2026, текст оставляем */
    var cOut=function(s){ s=String(s||""); return /^\d{4}-\d{2}-\d{2}/.test(s)?dRu(s):s; };
    /* копейки без «хвостов» плавающей точки: 606.87058999 → 606.87 */
    var m2=function(x){ return Math.round(n(x)*100)/100; };
    /* В шаблоне три места под транш и три под оплату. Если их больше,
       третье место — сумма остальных, чтобы итоги строки сходились. */
    var fold=function(list,dateOf,amtOf){
      if(list.length<=3)return list.map(function(x){return [dateOf(x),amtOf(x)];});
      var head=list.slice(0,2).map(function(x){return [dateOf(x),amtOf(x)];});
      var rest=list.slice(2);
      head.push([dateOf(rest[0])+" … "+dateOf(rest[rest.length-1])+" ("+rest.length+")",
        rest.reduce(function(a,x){return a+amtOf(x);},0)]);
      return head;
    };
    // № — как в реестре Excel (№ т/р)
    r[0]=seqOf(c)||idx+1; r[1]=dOut(c.date); r[2]=c.supplier||""; r[3]=c.country||"";
    r[4]=String(c.no||""); r[5]=c.object||""; r[6]=c.product||""; r[7]=c.currency||"";
    r[9]=inv; r[10]=n(c.rate);
    var AL=conAlloc(c);   // «Заявка / Выделено» — из дархостов, а без них — как в реестре
    r[11]=AL.req1; r[12]=AL.req1Tjs;
    r[13]=AL.alloc1; r[14]=AL.alloc1Tjs;
    r[15]=AL.req1-AL.alloc1; r[16]=AL.req1Tjs-AL.alloc1Tjs;
    r[17]=AL.req2Rate; r[18]=AL.req2; r[19]=AL.req2Tjs;
    r[20]=AL.alloc2Rate; r[21]=AL.alloc2; r[22]=AL.alloc2Tjs;
    r[23]=AL.req2-AL.alloc2; r[24]=AL.req2Tjs-AL.alloc2Tjs;
    r[25]=AL.total;
    fold(plan.filter(function(x){return x.cond||n(x.amount);}),
      function(x){return cOut(x.cond);},function(x){return n(x.amount);}).forEach(function(v,k){
      r[26+k*2]=v[0]; r[27+k*2]=m2(v[1]);
    });
    r[32]=m2(inv-planSum);
    fold((c.payments||[]).slice().sort(byDate),function(p){return dOut(p.date);},function(p){return n(p.amount);}).forEach(function(v,k){
      r[33+k*2]=v[0]; r[34+k*2]=m2(v[1]);
    });
    r[39]=m2(paid); r[40]=m2(inv-paid);
    r[41]=c.ceh||""; r[42]=c.code?codeLabel(c.code)+" "+codeName(c.code):"";
    for(var q=9;q<26;q++)if(typeof r[q]==="number")r[q]=(q===10||q===17||q===20)?r[q]:m2(r[q]);
    rows.push(r);
    var cur=c.currency||"—";
    tot[cur]=tot[cur]||{inv:0,paid:0,rest:0};
    tot[cur].inv+=inv; tot[cur].paid+=paid; tot[cur].rest+=inv-paid;
  });

  rows.push(A());
  Object.keys(tot).forEach(function(cur){
    var r=A();
    r[6]="Итого:"; r[7]=cur; r[9]=Math.round(tot[cur].inv*100)/100;
    r[39]=Math.round(tot[cur].paid*100)/100; r[40]=Math.round(tot[cur].rest*100)/100;
    rows.push(r);
  });
  var rt=A();
  rt[6]="Итого оплачено в сомонӣ (ВСЕГО ОПЛАТА):";
  rt[39]=Math.round(list.reduce(function(s,c){return s+paidTjs(c);},0)*100)/100;
  rows.push(rt);

  /* Пустая колонка I из шаблона финотдела не несёт данных — убираем её,
     всё правее сдвигается на одну. Импорт ищет колонки по шапке, не по буквам. */
  var X=function(c){return c>8?c-1:c;};
  rows=rows.map(function(r){return r.slice(0,8).concat(r.slice(9));});
  var ws=XLSX.utils.aoa_to_sheet(rows);
  var mg=[
    [1,0,1,25],
    [3,11,3,16],[3,17,3,24],[3,26,3,32],[3,33,3,38],
    [4,11,4,12],[4,13,4,14],[4,15,4,16],[4,17,4,19],[4,20,4,22],[4,23,4,24],
    [4,26,4,27],[4,28,4,29],[4,30,4,31],[4,33,4,34],[4,35,4,36],[4,37,4,38]
  ];
  [0,1,2,3,4,5,6,7,9,10,25,32,39,40,41,42].forEach(function(c){mg.push([3,c,5,c]);});
  ws["!merges"]=mg.map(function(m){return {s:{r:m[0],c:X(m[1])},e:{r:m[2],c:X(m[3])}};});
  /* ширина колонки — по самому длинному значению, но не уже 6 и не шире 48 */
  var vert={};[0,1,2,3,4,5,6,7,9,10,25,32,39,40,41,42].forEach(function(c){vert[X(c)]=1;});
  var NC=rows[0].length,wch=[];
  for(var cc=0;cc<NC;cc++){
    var w=6;
    rows.forEach(function(r,ri){
      if(ri<3)return;
      if(ri===3&&!vert[cc])return;              // групповые заголовки шире одной колонки
      var v=r[cc]; if(v===null||v===undefined||v==="")return;
      var t=typeof v==="number"?nf(v,2):String(v);
      if(ri>=6&&typeof r[6]==="string"&&/^Итого/.test(r[6])&&cc<8)return;
      w=Math.max(w,t.length+2);
    });
    wch.push({wch:Math.min(w,48)});
  }
  ws["!cols"]=wch;
  /* Даты — настоящими датами Excel (сортируются и фильтруются), формат дд.мм.гггг.
     Число дней считаем от 30.12.1899 в UTC — без сдвига на часовой пояс. */
  var R=XLSX.utils.decode_range(ws["!ref"]);
  var last=5+list.length;
  [1,25,27,29,32,34,36].forEach(function(ci){
    for(var ri=6;ri<=last;ri++){
      var cell=ws[XLSX.utils.encode_cell({r:ri,c:ci})];
      if(!cell||cell.t!=="s")continue;
      var m=/^(\d{2})\.(\d{2})\.(\d{4})$/.exec(String(cell.v).trim());
      if(!m)continue;
      cell.t="n"; cell.v=(Date.UTC(+m[3],+m[2]-1,+m[1])-Date.UTC(1899,11,30))/864e5; cell.z="dd.mm.yyyy";
      delete cell.w;
    }
  });
  if(list.length)ws["!autofilter"]={ref:"A6:"+XLSX.utils.encode_cell({r:last,c:R.e.c})};
  /* суммы — с разрядами, курсы — четыре знака */
  for(var ri=6;ri<=R.e.r;ri++)for(var ci=8;ci<=39;ci++){
    var cell=ws[XLSX.utils.encode_cell({r:ri,c:ci})];
    if(cell&&cell.t==="n"&&cell.z!=="dd.mm.yyyy")cell.z=(ci===9||ci===16||ci===19)?"0.0000":"#,##0.00";
  }
  var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,"общ");
  var out=XLSX.write(wb,{bookType:"xlsx",type:"array"});
  var blob=new Blob([out],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  var fname="Мархилаи-2 — реестр "+filterSuffix()+new Date().toISOString().slice(0,10)+".xlsx";
  saveFile(blob,fname,list.length);
}
function filterSuffix(){
  var t=[];
  if(S.comp!=="all")t.push(S.comp);
  if(S.ceh!=="all")t.push(S.ceh);
  if(dActive())t.push(dLabel().replace(/ — /,"–").replace(/…/g,""));
  return t.length?t.join(", ").replace(/["«»\/\\:*?<>|]/g,"")+" — ":"";
}

/* ═══ выгрузка бюджета — как таблица на экране: год и помесячно ═══ */
function exportBudget(){
  if(typeof XLSX==="undefined"){toast("Модули Excel бор нашуд",true);return;}
  var rows=BUDGET_CODES.map(budgetLine);
  var tot=budgetTotals(rows);
  var P=bPeriods(),n=P.length;
  var rnd=function(v){return Math.round(v*100)/100;};
  /* процент — долей, чтобы Excel показал «12,5 %» и мог считать */
  var pc=function(f,p){return p>0?Math.round(f/p*10000)/10000:"";};
  /* формат чисел: разряды и копейки; пустые клетки не трогаем */
  var fmt=function(ws,fromRow,cols,z){
    var R=XLSX.utils.decode_range(ws["!ref"]);
    for(var r=fromRow;r<=R.e.r;r++)cols.forEach(function(c){
      var cell=ws[XLSX.utils.encode_cell({r:r,c:c})];
      if(cell&&cell.t==="n")cell.z=z;
    });
  };
  var title="Маълумот оиди рафти иҷрои буҷет дар "+(bYears().length>1?"солҳои ":"соли ")+yearsLabel();
  var scope=(S.comp==="all"?"Ҳамаи ташкилотҳо":S.comp)+(S.ceh!=="all"?" · "+S.ceh:"")+
    (dActive()?" · давра: "+dLabel():"");

  var a=[[title],[scope],[],
    ["КОД","Номгӯй","Название","Нақша","Иҷроиш","Фарқият","Иҷроиш бо %","Дар раванд"]];
  rows.forEach(function(r){
    a.push([codeLabel(r.c.code),(r.sub?"   ":"")+r.c.name,r.c.ru||"",rnd(r.plan),rnd(r.fact),
      rnd(r.plan-r.fact),pc(r.fact,r.plan),r.pipe?rnd(r.pipe):""]);
  });
  a.push(["","Ҳамагӣ","",rnd(tot.plan),rnd(tot.fact),rnd(tot.plan-tot.fact),pc(tot.fact,tot.plan),tot.pipe?rnd(tot.pipe):""]);
  var ws=XLSX.utils.aoa_to_sheet(a);
  fmt(ws,4,[3,4,5,7],"#,##0.00");
  fmt(ws,4,[6],"0.0%");
  ws["!cols"]=[{wch:8},{wch:34},{wch:28},{wch:15},{wch:15},{wch:15},{wch:12},{wch:15}];

  var h1=["Рамз","Номгӯй"],h2=["",""];
  for(var m=0;m<n;m++){h1.push(periodLabel(P[m]),"");h2.push("Нақша","Иҷроиш");}
  h1.push("Ҳамагӣ","");h2.push("Нақша","Иҷроиш");
  var b=[[title],[scope],[],h1,h2];
  rows.forEach(function(r){
    var x=[codeLabel(r.c.code),(r.sub?"   ":"")+r.c.name];
    // как на экране: пустая клетка вместо нуля по месяцу
    for(var m=0;m<n;m++)x.push(r.mp[m]?rnd(r.mp[m]):"",r.mf[m]?rnd(r.mf[m]):"");
    x.push(rnd(r.plan),rnd(r.fact));b.push(x);
  });
  var t=["","Ҳамагӣ"];for(m=0;m<n;m++)t.push(tot.mp[m]?rnd(tot.mp[m]):"",tot.mf[m]?rnd(tot.mf[m]):"");
  t.push(rnd(tot.plan),rnd(tot.fact));b.push(t);
  var ws2=XLSX.utils.aoa_to_sheet(b);
  var mc=[];for(m=2;m<4+n*2;m++)mc.push(m);
  fmt(ws2,5,mc,"#,##0");
  ws2["!merges"]=[];for(m=0;m<=n;m++)ws2["!merges"].push({s:{r:3,c:2+m*2},e:{r:3,c:3+m*2}});
  ws2["!cols"]=[{wch:8},{wch:30}].concat(new Array(2+n*2).fill({wch:12}));

  var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,"Сол");
  XLSX.utils.book_append_sheet(wb,ws2,"Моҳҳо");
  var out=XLSX.write(wb,{bookType:"xlsx",type:"array"});
  var blob=new Blob([out],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  saveFile(blob,"Буҷет "+yearsLabel()+" — "+filterSuffix()+new Date().toISOString().slice(0,10)+".xlsx",
    rows.length,"Буҷет выгружен: "+rows.length+" моддаҳо · статей");
}
/* Обычная страница скачивает ссылкой; страница, открытая внутри Claude,
   отдаёт файл только через механизм площадки. */
function saveFile(blob,fname,count,msg){
  var done=function(){toast(msg||("Реестр выгружен: "+count+" шартнома"));};
  var fail=function(){toast("Боргирӣ нашуд · не удалось выгрузить файл",true);};
  if(window.claude&&window.claude.use){
    window.claude.use("downloads").then(function(d){
      if(!d)return linkSave(blob,fname)?done():fail();
      d.save({filename:fname,data:blob}).then(done).catch(function(e){
        if(e&&e.code==="declined")return;
        if(!linkSave(blob,fname))fail();
      });
    }).catch(function(){ linkSave(blob,fname)?done():fail(); });
    return;
  }
  linkSave(blob,fname)?done():fail();
}
function linkSave(blob,fname){
  try{
    var url=URL.createObjectURL(blob), a=document.createElement("a");
    a.href=url; a.download=fname;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(function(){URL.revokeObjectURL(url);},1500);
    return true;
  }catch(e){ return false; }
}

/* ═══ чтение опубликованной таблицы (без Apps Script) ═══ */
function csvUrl(id,sheet){
  return "https://docs.google.com/spreadsheets/d/"+encodeURIComponent(id)+
         "/gviz/tq?tqx=out:csv&sheet="+encodeURIComponent(sheet);
}
function parseCsv(text){
  var rows=[],row=[],cur="",q=false;
  for(var i=0;i<text.length;i++){
    var ch=text[i];
    if(q){
      if(ch==='"'){ if(text[i+1]==='"'){cur+='"';i++;} else q=false; }
      else cur+=ch;
    }else if(ch==='"')q=true;
    else if(ch===","){row.push(cur);cur="";}
    else if(ch==="\n"){row.push(cur);rows.push(row);row=[];cur="";}
    else if(ch!=="\r")cur+=ch;
  }
  if(cur!==""||row.length){row.push(cur);rows.push(row);}
  return rows;
}
function objects(rows){
  if(!rows.length)return [];
  var h=rows[0].map(function(x){return String(x).trim();});
  return rows.slice(1).filter(function(r){return r.join("").trim()!=="";}).map(function(r){
    var o={};
    h.forEach(function(k,i){o[k]=r[i]!==undefined?r[i]:"";});
    return o;
  });
}
function loadFromSheet(id){
  var names=["Шартномаҳо","Пардохтҳо","Дархостҳо","Сатрҳо","Имзоҳо","Имзокунандагон"];
  return Promise.all(names.map(function(n){
    return fetch(csvUrl(id,n)).then(function(r){
      if(!r.ok)throw new Error("лист «"+n+"» недоступен ("+r.status+")");
      return r.text();
    }).then(function(t){return objects(parseCsv(t));});
  })).then(function(res){
    var contracts=res[0],pays=res[1],reqs=res[2],items=res[3],apprs=res[4],signers=res[5];
    contracts.forEach(function(c){
      c.rate=Number(c.rate)||0; c.invoice=Number(c.invoice)||0;
      c.payments=pays.filter(function(p){return p.contractId===c.id;}).map(function(p){
        return {amount:Number(p.amount)||0,date:p.date,rate:Number(p.rate)||0,
                tjs:Number(p.tjs)||0,note:p.note,requestId:p.requestId};
      });
    });
    reqs.forEach(function(r){
      r.rate=Number(r.rate)||0;
      r.items=items.filter(function(i){return i.requestId===r.id;}).map(function(i){
        return {name:i.name,unit:i.unit,qty:Number(i.qty)||0,price:Number(i.price)||0};
      });
      r.approvals={};
      apprs.filter(function(a){return a.requestId===r.id;}).forEach(function(a){
        r.approvals[a.roleKey]={decision:a.decision,at:a.at,byName:a.byName,comment:a.comment};
      });
    });
    return {contracts:contracts,requests:reqs,
            signers:signers.filter(function(s){return s.key;}).sort(function(a,b){
              return (Number(a.order)||0)-(Number(b.order)||0);})};
  });
}

/* ═══ запуск ═══ */
/* ── фон: светлый или тёмный, выбор запоминается ── */
function themeNow(){
  var t=document.documentElement.getAttribute("data-theme");
  if(t==="light"||t==="dark")return t;
  return (window.matchMedia&&window.matchMedia("(prefers-color-scheme: dark)").matches)?"dark":"light";
}
function paintThemeBtn(){
  var b=document.getElementById("themeBtn"); if(!b)return;
  var dark=themeNow()==="dark";
  b.textContent=dark?"☀":"☾";
  b.title=dark?"Заминаи равшан · светлый фон":"Заминаи торик · тёмный фон";
}
(function(){
  var b=document.getElementById("themeBtn"); if(!b)return;
  b.onclick=function(){
    var next=themeNow()==="dark"?"light":"dark";
    document.documentElement.setAttribute("data-theme",next);
    lsSet("avesto.theme",next);
    paintThemeBtn();
  };
  paintThemeBtn();
})();

S.session=loadSession();
S.me=S.session?S.session.role.key:null;
if(S.session)S.comp=lsGet("avesto.lastCompany")||"all";
S.ceh=lsGet("avesto.ceh")||"all";
S.dFrom=lsGet("avesto.dFrom")||""; S.dTo=lsGet("avesto.dTo")||"";   // организация, выбранная при входе
var foot=document.getElementById("footText");
if(foot&&CFG.FOOTER)foot.textContent=CFG.FOOTER;
render();
if(S.session)reload();
})();
