/* Разбор договора из PDF / Word: текст → поля карточки контракта.
   Работает в браузере; отдельным файлом, чтобы его можно было проверить в node.
   Ничего не сохраняет сам: результат подставляется в форму «Шартномаи нав»,
   человек проверяет и правит. */
(function (root) {
"use strict";

var MON = {
  "январ":1,"феврал":2,"март":3,"апрел":4,"ма":5,"июн":6,"июл":7,"август":8,"сентябр":9,"октябр":10,"ноябр":11,"декабр":12,
  "january":1,"february":2,"march":3,"april":4,"may":5,"june":6,"july":7,"august":8,"september":9,"october":10,"november":11,"december":12,
  "jan":1,"feb":2,"mar":3,"apr":4,"jun":6,"jul":7,"aug":8,"sep":9,"sept":9,"oct":10,"nov":11,"dec":12
};
function pad(n){ return (n<10?"0":"")+n; }
function iso(y,m,d){
  y=+y; m=+m; d=+d;
  if(y<100) y+=2000;
  if(!(y>=2000&&y<=2100&&m>=1&&m<=12&&d>=1&&d<=31)) return "";
  return y+"-"+pad(m)+"-"+pad(d);
}
function monthNo(w){
  w=String(w||"").toLowerCase().replace(/[^a-zа-яё]/g,"");
  if(MON[w]) return MON[w];
  for(var k in MON) if(k.length>=3 && w.indexOf(k)===0) return MON[k];
  if(/^ма[яй]/.test(w)) return 5;
  return 0;
}

/* все даты текста по порядку появления */
function findDates(t){
  var out=[], m, re;
  re=/(\d{1,2})[.\/](\d{1,2})[.\/](\d{2,4})/g;
  while((m=re.exec(t))) { var v=iso(m[3],m[2],m[1]); if(v) out.push({at:m.index,v:v}); }
  re=/(\d{4})-(\d{2})-(\d{2})/g;
  while((m=re.exec(t))) { v=iso(m[1],m[2],m[3]); if(v) out.push({at:m.index,v:v}); }
  // «30» сентября 2026 г. / 30 September 2026
  re=/[«"]?(\d{1,2})[»"]?\s+([A-Za-zА-Яа-яЁё]{3,})\.?\s+(\d{4})/g;
  while((m=re.exec(t))) { var mo=monthNo(m[2]); if(mo){ v=iso(m[3],mo,m[1]); if(v) out.push({at:m.index,v:v}); } }
  // September 30, 2026
  re=/([A-Za-z]{3,})\.?\s+(\d{1,2}),?\s+(\d{4})/g;
  while((m=re.exec(t))) { mo=monthNo(m[1]); if(mo){ v=iso(m[3],mo,m[2]); if(v) out.push({at:m.index,v:v}); } }
  return out.sort(function(a,b){return a.at-b.at;});
}

/* «1 667 000,00», «1,667,000.00», «157300» → число */
function num(s){
  s=String(s||"").replace(/[\s\u00a0\u202f']/g,"");
  if(!s) return 0;
  var c=s.lastIndexOf(","), d=s.lastIndexOf(".");
  if(c>-1&&d>-1){ if(c>d) s=s.replace(/\./g,"").replace(",","."); else s=s.replace(/,/g,""); }
  else if(c>-1){ s=(s.length-c-1===3&&s.split(",").length>1&&!/,\d{1,2}$/.test(s))?s.replace(/,/g,""):s.replace(",","."); }
  else if(d>-1 && s.split(".").length>2) s=s.replace(/\./g,"");
  var n=parseFloat(s);
  return isFinite(n)?n:0;
}

/* \b в JS не видит границ кириллических слов, поэтому граница — своя */
var L="A-Za-zА-Яа-яЁёӢӣӮӯҲҳҶҷҚқҒғ";
function wre(body){ return new RegExp("(?:^|[^"+L+"])(?:"+body+")(?![" + L + "])","gi"); }
var CUR = [
  {code:"USD", re:wre("USD|US\\s?dollars?|U\\.S\\.\\s?dollars?|долл(?:ар(?:ов|а|ы)?)?\\.?\\s*США|долларов|dollars?"), sign:/\$/g},
  {code:"EUR", re:wre("EUR|euros?|евро"), sign:/€/g},
  {code:"CNY", re:wre("CNY|RMB|юан(?:ей|я|ь)"), sign:/¥/g},
  {code:"RUB", re:wre("RUB|руб(?:л(?:ей|я|ь))?\\.?"), sign:/₽/g},
  {code:"СОМ", re:wre("TJS|сомони|сомонӣ|сомон")}
];
function curOf(t){
  var best="", n=0;
  CUR.forEach(function(c){
    var k=(t.match(c.re)||[]).length+(c.sign?(t.match(c.sign)||[]).length:0);
    if(k>n){n=k;best=c.code;}
  });
  return best;
}

var NUM = "(\\d{1,3}(?:[\\s\\u00a0\\u202f.,']\\d{3})+(?:[.,]\\d{1,2})?|\\d+(?:[.,]\\d{1,2})?)";
/* сумма договора: сначала рядом со словами «общая сумма / total», затем
   самое крупное число, стоящее рядом с валютой */
function amountOf(t){
  var kw=/(?:общая\s+(?:стоимость|сумма)|сумма\s+(?:договора|контракта|настоящего\s+(?:договора|контракта))|стоимость\s+(?:договора|контракта|товара)|итого(?:\s+к\s+оплате)?|всего|total\s+(?:contract\s+)?(?:amount|value|price|sum|cost)|contract\s+(?:amount|value|price)|grand\s+total|total|маблағи\s+(?:умумии\s+)?шартнома|ҳамагӣ)/gi;
  var m, best=0;
  while((m=kw.exec(t))){
    var tail=t.slice(m.index+m[0].length, m.index+m[0].length+160);
    var re=new RegExp(NUM,"g"), x, pick=0;
    while((x=re.exec(tail))){
      var v=num(x[1]);
      // год и номера пунктов не сумма
      if(v>=100 && !(v>=1990&&v<=2100&&!/[.,\s]/.test(x[1]))) { pick=v; break; }
    }
    if(pick>best) best=pick;
  }
  if(best) return best;
  var re2=new RegExp(NUM+"\\s*(?:USD|EUR|CNY|RUB|TJS|долл|евро|сомон|руб|юан|\\$|€)|(?:USD|EUR|CNY|RUB|TJS|\\$|€)\\s*"+NUM,"gi");
  while((m=re2.exec(t))){ var w=num(m[1]||m[2]); if(w>best) best=w; }
  return best;
}

/* номер договора */
function noOf(t){
  var re=/(?:договор(?:а|у)?|контракт(?:а|у)?|contract|agreement|шартномаи|шартнома|sales\s+contract|purchase\s+contract)\s*(?:купли[-\s]продажи\s*|поставки\s*|подряда\s*|on\s+supply\s*)?(?:№|No\.?|N[o°º]?\.?|#|number|рақами)\s*[:.]?\s*([A-ZА-ЯЁ0-9][A-ZА-ЯЁa-zа-яё0-9\-\/._]{1,40}(?: \d[\d.\-\/]{2,20})?)/i;
  var m=re.exec(t);
  if(!m){ m=/(?:^|\s)(?:№|No\.|Contract\s+No)\s*[:.]?\s*([A-ZА-ЯЁ0-9][A-ZА-ЯЁa-zа-яё0-9\-\/._]{1,40})/i.exec(t); }
  if(!m) return {no:"",at:-1};
  var no=m[1].replace(/[.,;:]+$/,"");
  if(/^(от|from|dated|dd)$/i.test(no)) return {no:"",at:-1};
  return {no:no,at:m.index};
}

/* продавец / поставщик — та сторона, что не наша */
var OURS=/мармар|авесто|avesto|marmari|marmar/i;
var FORM="(?:Ltd\\.?\\s*[SŞ]ti\\.?|Co\\.?,?\\s*Ltd\\.?|Co\\.?\\s*LTD|LTD\\.?|Ltd\\.?|LLC|L\\.L\\.C\\.|GmbH|B\\.V\\.?|BV|S\\.A\\.|S\\.r\\.l\\.|Sp\\.?\\s*z\\s*o\\.?\\s*o\\.?|Spolka\\s+Komandytowa|Sp\\.?\\s*k\\.|A\\.S\\.|San\\.?\\s*ve\\s*Tic\\.?(?:\\s*A\\.?\\s*S\\.?|\\s*Ltd\\.?\\s*Sti\\.?)?|Inc\\.?|Corp\\.?|Limited|PLC|AG|OY|AB)";
function cleanName(s){
  s=String(s||"").replace(/\s+/g," ").replace(/^[\s,:;(-]+|[\s,;:)]+$/g,"").trim();
  // кавычки по краям снимаем, только если у них нет пары внутри: «Аркон» оставляем
  if(/^[«"“]/.test(s)&&!/[»"”]$/.test(s))s=s.slice(1);
  if(/[»"”]$/.test(s)&&!/[«"“]/.test(s.slice(0,-1)))s=s.slice(0,-1);
  return s.trim();
}
/* «Имя Co LTD, Китай, г. Циндао» → «Имя Co LTD»: всё после правовой формы — адрес */
function cutName(s){
  s=cleanName(s);
  var m=new RegExp("^(.*?"+FORM+")(?=[\\s,;(]|$)").exec(s);
  if(m)return cleanName(m[1]);
  m=/^((?:ООО|ОАО|ЗАО|ЧДММ|ҶДММ|ҶСК|ИП)\s*[«"“][^»"”]+[»"”])/.exec(s);
  if(m)return m[1];
  return cleanName(s.split(",")[0]);
}
function supplierOf(t){
  var lines=t.split(/\n/);
  // 1) «Продавец: …», «Seller: …», «Поставщик …» — имя в той же или следующей строке
  var roleRe=/^(?:\s*\d+[.)]?\s*)?(?:продавец|поставщик|исполнитель|подрядчик|seller|supplier|vendor|the\s+seller|фурӯшанда|иҷрокунанда|таъминкунанда)(?![A-Za-zА-Яа-яЁёӣӯҳҷқғ])\s*[:\-–]?\s*(.*)$/i;
  for(var i=0;i<lines.length;i++){
    var m=roleRe.exec(lines[i]);
    if(!m) continue;
    var cand=cleanName(m[1])||cleanName(lines[i+1]||"");
    cand=cand.replace(/[,;]\s*(?:в\s+лице|in\s+the\s+person|represented|именуем|hereinafter|далее).*$/i,"");
    cand=cutName(cand.split(/\s{2,}|\t/)[0]);
    if(cand && cand.length>=3 && cand.length<=120 && !OURS.test(cand)) return cand;
  }
  // 2) «… именуемое в дальнейшем Продавец / hereinafter referred to as the Seller»
  var re=/([A-ZА-ЯЁ«"][^\n]{2,140}?)\s*,?\s*(?:именуем\S*\s+в\s+дальнейшем|hereinafter\s+(?:referred\s+to\s+as|called)|далее)\s*[«"“(]?\s*(?:the\s+)?(?:продавец|поставщик|исполнитель|подрядчик|seller|supplier|vendor)/gi;
  var x;
  while((x=re.exec(t))){
    var c=cleanName(x[1].replace(/^.*?(?:между|between)\s+/i,"").replace(/,\s*(?:в\s+лице|represented|in\s+the\s+person).*$/i,""));
    c=cutName(c);
    if(c && !OURS.test(c)) return c.slice(0,120);
  }
  // 3) первая компания с иностранной правовой формой
  var cre=new RegExp("([A-Z][A-Za-z0-9&.,'\\- ]{2,80}?\\s"+FORM+")","g");
  while((x=cre.exec(t))){ c=cleanName(x[1]); if(!OURS.test(c)) return c; }
  // 4) таджикские и российские формы
  cre=/((?:ООО|ОАО|ЗАО|ЧДММ|ҶДММ|ҶСК|ИП)\s*[«"“][^»"”\n]{2,60}[»"”])/g;
  while((x=cre.exec(t))){ c=cleanName(x[1]); if(!OURS.test(c)) return c; }
  return "";
}

var COUNTRIES=[
  ["Китай",wre("China|P\\.?R\\.?C\\.?|Китай|КНР|Чин|Qingdao|Shandong|Shanghai|Guangzhou|Shenzhen|Beijing|Xinjiang|Zhejiang|Jiangsu|Hebei|Henan")],
  ["Турция",wre("Turkey|T[üu]rkiye|Турция|Туркия|Istanbul|Ankara|Izmir|Bursa|Konya")],
  ["Нидерландия",wre("Netherlands|Holland|Нидерланд\\S*|Голланд\\S*")],
  ["Польша",wre("Poland|Polska|Польш\\S*|Лаҳистон")],
  ["Германия",wre("Germany|Deutschland|Германи\\S*|Олмон")],
  ["Российская Федерация",wre("Russia|Russian\\s+Federation|Росси\\S*|РФ|Москва|Moscow")],
  ["Италия",wre("Italy|Italia|Итали\\S*")],
  ["Бельгия",wre("Belgium|Бельги\\S*")],
  ["Казахстан",wre("Kazakhstan|Казахстан\\S*|Қазоқистон|Алматы|Almaty")],
  ["Узбекистан",wre("Uzbekistan|Узбекистан\\S*|Ӯзбекистон|Ташкент|Tashkent")],
  ["Иран",wre("Iran|Иран\\S*")],
  ["Индия",wre("India|Инди[яи]")]
];
function countryOf(t,supplier){
  var src=(supplier||"")+"\n"+t, best="", n=0;
  COUNTRIES.forEach(function(c){ var k=(src.match(c[1])||[]).length; if(k>n){n=k;best=c[0];} });
  if(best) return best;
  if(/(?:ЧДММ|ҶДММ|ҶСК|Душанбе|Dushanbe|Tajikistan|Таджикистан|Тоҷикистон)/i.test((supplier||"")+" "+t)) return "Тоҷикистон";
  return "";
}

function productOf(t){
  var m=/(?:предмет\s+(?:договора|контракта)|subject\s+of\s+(?:the\s+)?(?:contract|agreement)|наименование\s+товара|description\s+of\s+goods|name\s+of\s+(?:goods|commodity)|commodity|goods\s*:|товар\s*:)\s*[:.\-–]?[ \t]*\n?\s*(?:\d+\.\d+\.?\s*)?([^\n]{5,220})/i.exec(t);
  if(!m) return "";
  var s=m[1].replace(/^(?:the\s+)?(?:продавец|поставщик|подрядчик|исполнитель|seller|supplier|contractor)\s+/i,"")
    .replace(/^(?:обязуется|undertakes|agrees|shall)\s+(?:to\s+)?(?:поставить|передать|выполнить|продать|sell|supply|deliver|perform)\s*(?:покупателю|заказчику|to\s+the\s+buyer)?\s*/i,"")
    .replace(/\s+/g," ").trim();
  s=s.split(/(?:,\s*(?:а\s+покупатель|and\s+the\s+buyer)|;|\.\s)/i)[0];
  return s.slice(0,100).trim();
}

/* главный разбор */
function parseContractText(text){
  var t=String(text||"").replace(/\r/g,"").replace(/[ \t\u00a0]+/g," ");
  var head=t.slice(0,4000);
  var n=noOf(head.length>200?head:t);
  var dates=findDates(head), date="";
  if(dates.length){
    // дата рядом с номером договора, иначе первая
    var near=dates.filter(function(d){return n.at<0||Math.abs(d.at-n.at)<300;});
    date=(near[0]||dates[0]).v;
  }
  var sup=supplierOf(t);
  var out={
    no:n.no, date:date, supplier:sup, country:countryOf(t,sup),
    currency:curOf(t), invoice:amountOf(t), product:productOf(t)
  };
  out.found=["no","date","supplier","country","currency","invoice","product"].filter(function(k){return !!out[k];});
  out.chars=t.replace(/\s/g,"").length;
  return out;
}

root.AvestoContractParse={parse:parseContractText, num:num, findDates:findDates};
})(typeof window!=="undefined"?window:globalThis);
