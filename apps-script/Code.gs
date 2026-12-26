// An die private Verwaltungstabelle gebundenes Apps Script.
// Nur die beiden Mitgliederfunktionen dürfen per google.script.run Daten austauschen.
const SITE_ = 'https://moncheri.pflavio.com/';
function onOpen() {
  SpreadsheetApp.getUi().createMenu('MonChéri')
    .addItem('Mitgliederlink erstellen', 'mitgliederlink_')
    .addItem('Auswertungen aktualisieren', 'auswertungen_')
    .addToUi();
}
function mitgliederlink_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const settings = book.getSheetByName('Einrichtung');
  const url = String(settings.getRange('B10').getValue()).trim();
  const match = /^https:\/\/script\.google\.com\/macros\/s\/([A-Za-z0-9_-]{12,})\/exec$/.exec(url);
  if (!match) throw new Error('Kopiere die Web-App-URL mit /exec in Einrichtung!B10.');
  const props = PropertiesService.getScriptProperties();
  const invite = props.getProperty('INVITE') || Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  props.setProperties({ BOOK: book.getId(), INVITE: invite });
  settings.getRange('B8:B9').setValues([[SITE_ + '#k=' + invite],[url + '#k=' + invite]]);
  SpreadsheetApp.getUi().alert('Die beiden Links stehen im Blatt „Einrichtung“. Nach der Freigabe in B5 kannst du den Mitgliederlink teilen.');
}
function doGet(e) {
  const channel=e && e.parameter && e.parameter.bridge;
  if(typeof channel==='string' && /^[a-f0-9-]{36}$/.test(channel)){
    const html='<!doctype html><script>('+bridgeClient_.toString()+')('+JSON.stringify(channel)+');</script>';
    return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutput(formular_())
    .setTitle('MonChéri · Merchandise')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
// Runs inside the Apps Script HTML sandbox. Each reply goes to its own MessagePort.
function bridgeClient_(channel) {
  const allowed=['https://moncheri.pflavio.com','https://www.moncheri.pflavio.com'];
  window.addEventListener('message',event=>{
    const data=event.data, port=event.ports[0];
    if(event.source!==window.top || !allowed.includes(event.origin) || !port ||
       data?.type!=='moncheri-request' || data.channel!==channel || !Array.isArray(data.args))return;
    const api=google.script.run.withSuccessHandler(value=>port.postMessage({value}))
      .withFailureHandler(err=>port.postMessage({error:String(err.message||err)}));
    if(data.method==='getCatalog')api.getCatalog(data.args[0]);
    if(data.method==='submitOrder')api.submitOrder(data.args[0],data.args[1]);
  });
  for(const origin of allowed)window.top.postMessage({type:'moncheri-ready',channel},origin);
}
function bookFor_(token) {
  const props = PropertiesService.getScriptProperties();
  if (typeof token !== 'string' || !token || token !== props.getProperty('INVITE')) throw new Error('Bitte öffne den vollständigen Einladungslink aus der Vereinsgruppe.');
  return SpreadsheetApp.openById(props.getProperty('BOOK'));
}
function rows_(sheet, columns) {
  const n = sheet.getLastRow() - 4;
  return n <= 0 ? [] : sheet.getRange(5,1,n,columns).getValues();
}
function options_(v) {
  const xs = [...new Set(String(v || '').split(',').map(x=>x.trim()).filter(Boolean))];
  return xs.length ? xs : ['Standard'];
}
function catalog_(book) {
  const fields = book.getSheetByName('Einrichtung').getRange('B5:B12').getValues().flat();
  const lastDay=fields[7];
  const berlinDay=date=>Utilities.formatDate(date,'Europe/Berlin','yyyy-MM-dd');
  const deadline=lastDay instanceof Date ? berlinDay(lastDay) : '';
  const open=fields[0]===true && (!deadline || berlinDay(new Date())<=deadline);
  const products = rows_(book.getSheetByName('Artikel'),14).filter(r=>r[6] === true).map(r=>{
    const cents = Math.round(r[2] * 100);
    if (!/^[A-Za-z0-9_-]{1,40}$/.test(String(r[0])) || !String(r[1]).trim() || typeof r[2] !== 'number' || !Number.isSafeInteger(cents) || cents < 0 || cents > 1000000)
      throw new Error('Der Artikelkatalog wird überarbeitet. Bitte melde dich bei der Orga.');
    const product = {id:String(r[0]),name:String(r[1]).trim(),cents,sizes:options_(r[3]),colors:options_(r[4]),custom:r[5]===true};
    if ([r[7], r[8]].every(v => v == null || v === '')) return product;
    if (![r[7], r[8]].every(v => typeof v === 'number' && Number.isFinite(v) && v >= 0))
      throw new Error('Bitte Artikel- und Veredelungskosten im Katalog prüfen.');
    const baseCents = Math.round(r[7] * 100), stitchCents = Math.round(r[8] * 100);
    if (baseCents + stitchCents !== cents) throw new Error('Bitte die Preissumme im Katalog prüfen.');
    return {...product, baseCents, stitchCents, model:String(r[9]||product.name), fit:String(r[10]||''),
      photo:String(r[11]||''), productUrl:String(r[12]||''), fallbackPhoto:String(r[13]||'')};
  });
  if (new Set(products.map(p=>p.id)).size !== products.length) throw new Error('Im Katalog sind Artikel-IDs doppelt vergeben.');
  return {open,deadline,payment:String(fields[1]||''),privacy:String(fields[2]||''),products};
}
function getCatalog(token) { return catalog_(bookFor_(token)); }
function plain_(s,max) {
  if (typeof s !== 'string' || s.trim().length > max || /[\u0000-\u001f\u007f]/.test(s)) throw new Error('Bitte prüfe deine Texteingabe.');
  return s.trim();
}
function literal_(v) { return typeof v==='string' && /^[\s]*[=+@'-]/.test(v) ? "'"+v : v; }
function quote_(catalog, request) {
  if (!Array.isArray(request.items) || !request.items.length || request.items.length>40) throw new Error('Wähle zwischen 1 und 40 Positionen.');
  const lines=request.items.map(line=>{
    const p=catalog.products.find(x=>x.id===line.id);
    const mode = line.mode === undefined ? 'bundle' : line.mode;
    const own = mode === 'own';
    const available = mode === 'bundle' || (own && p && Number.isInteger(p.stitchCents));
    const unitCents = p && (own ? p.stitchCents : p.cents);
    if(!p || !available || !p.colors.includes(line.color) || !p.sizes.includes(line.size) || line.cents!==unitCents || line.name!==p.name)
      throw new Error('Das Sortiment oder ein Preis hat sich geändert. Bitte lade die Seite neu und prüfe deine Auswahl.');
    if(!Number.isInteger(line.qty) || line.qty<1 || line.qty>99) throw new Error('Die Menge muss zwischen 1 und 99 liegen.');
    const custom=plain_(line.text,30);
    if(custom && !p.custom) throw new Error('Für diesen Artikel ist kein Wunschtext vorgesehen.');
    const saved = {id:p.id,name:p.name,color:line.color,size:line.size,text:custom,qty:line.qty,cents:unitCents,mode};
    if (Number.isInteger(p.stitchCents)) {
      saved.baseCents = own ? 0 : p.baseCents;
      saved.stitchCents = p.stitchCents;
      if (line.baseCents !== undefined && (line.baseCents !== saved.baseCents || line.stitchCents !== saved.stitchCents))
        throw new Error('Das Sortiment oder ein Preis hat sich geändert. Bitte lade die Seite neu und prüfe deine Auswahl.');
    }
    return saved;
  });
  return {lines,total:lines.reduce((sum,l)=>sum+l.cents*l.qty,0)};
}
function submitOrder(token,request) {
  const book=bookFor_(token);
  if(!request || !/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(request.key)) throw new Error('Bitte öffne das Formular erneut.');
  const name=plain_(request.name,60);
  if(!name) throw new Error('Trage deinen vollständigen Namen ein.');
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try {
    const sheet=book.getSheetByName('Bestellungen');
    const prior=sheet.getLastRow()>4 ? sheet.getRange(5,8,sheet.getLastRow()-4,1).createTextFinder(request.key).matchEntireCell(true).findNext() : null;
    const catalog=catalog_(book);
    if(prior){
      const old=sheet.getRange(prior.getRow(),1,1,8).getValues()[0];
      return {ref:String(old[0]),total:Math.round(old[3]*100),payment:catalog.payment};
    }
    if(!catalog.open) throw new Error('Die Bestellrunde ist geschlossen.');
    const {lines,total}=quote_(catalog,request);
    const ref='MC-'+Utilities.getUuid().replace(/-/g,'').slice(0,12).toUpperCase();
    const summary=lines.map(l=>l.qty+' × '+l.name+' · '+l.color+' · '+l.size+' · '+(l.mode==='own'?'Nur Veredelung (Selbstabgabe)':'Sammelbestellung')+(l.text?' · '+l.text:'')).join('\n');
    const target=sheet.getLastRow()+1;
    if(target>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),100);
    const row=[ref,new Date(),literal_(name),total/100,false,summary,JSON.stringify(lines),request.key];
    if (lines.every(l => Number.isInteger(l.stitchCents))) {
      row.push(lines.reduce((n,l)=>n+l.baseCents*l.qty,0)/100, lines.reduce((n,l)=>n+l.stitchCents*l.qty,0)/100);
    }
    sheet.getRange(target,1,1,row.length).setValues([row]);
    sheet.getRange(target,5).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    sheet.getRange(target,4).setNumberFormat('#,##0.00 "€"');
    sheet.getRange(target,2).setNumberFormat('dd.MM.yyyy HH:mm');
    SpreadsheetApp.flush();
    // The order is durable before either derived view is refreshed.
    try { writeReports_(book); } catch (err) { console.warn('Auswertungen bitte im Tabellenmenü aktualisieren.'); }
    return {ref,total,payment:catalog.payment};
  } finally {lock.releaseLock();}
}
function aggregate_(orders) {
  const variants=new Map(),people=new Map();
  for(const r of orders){
    if(!r[0]) continue;
    const name=String(r[2]).trim(), key=name.toLocaleLowerCase('de-DE'), cents=Math.round(r[3]*100);
    const p=people.get(key)||{name,count:0,total:0,paid:0};
    p.count++;p.total+=cents;if(r[4]===true)p.paid+=cents;people.set(key,p);
    for(const x of JSON.parse(r[6])){
      const parts=[x.id,x.name,x.color,x.size,x.text], supply=x.mode==='own'?'Selbstabgabe bei Philip':'Über den Verein bestellen',k=JSON.stringify([...parts,supply]);
      const previous=variants.get(k);variants.set(k,{parts,supply,qty:(previous?previous.qty:0)+x.qty});
    }
  }
  const cmp=(a,b)=>a.localeCompare(b,'de',{numeric:true});
  return {
    supplier:[...variants.values()].sort((a,b)=>cmp(a.parts.join(' '),b.parts.join(' '))).map(v=>[...v.parts.map(literal_),v.qty,v.supply]),
    people:[...people.values()].sort((a,b)=>cmp(a.name,b.name)).map(p=>[literal_(p.name),p.count,p.total/100,p.paid/100,(p.total-p.paid)/100])
  };
}
function replaceReport_(sheet,values,width) {
  const old=sheet.getLastRow()-4;
  if(values.length+4>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),values.length+4-sheet.getMaxRows());
  if(values.length) sheet.getRange(5,1,values.length,width).setValues(values);
  if(old>values.length) sheet.getRange(5+values.length,1,old-values.length,width).clearContent();
}
function writeReports_(book) {
  const a=aggregate_(rows_(book.getSheetByName('Bestellungen'),8));
  replaceReport_(book.getSheetByName('Stickerei'),a.supplier,7);
  replaceReport_(book.getSheetByName('Personensummen'),a.people,5);
}
function auswertungen_() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    writeReports_(book);
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
}
function onEdit(e){
  if(e && e.range.getSheet().getName()==='Bestellungen' && e.range.getColumn()<=5 && e.range.getLastColumn()>=5 && e.range.getLastRow()>=5) auswertungen_();
}

// Eingebettetes Formular aus docs/index.html
function formular_() {
  return [
    "<!doctype html>",
    "<html lang=\"de\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width, initial-scale=1\"><meta name=\"robots\" content=\"noindex,nofollow,noarchive\"><meta name=\"referrer\" content=\"no-referrer\"><title>Merchandise · MonChéri Pétanque</title>",
    "<style>",
    ":root{--ink:#232229;--pink:#ff91b6;--line:#dedde0;--muted:#625e66;font:16px/1.45 Arial,Helvetica,sans-serif;color:var(--ink)}",
    "*{box-sizing:border-box}",
    "[hidden],#notice:empty,#status:empty{display:none!important}",
    "body,h1,h2,h3,p,figure,ul{margin:0}",
    "body:has(dialog[open]){overflow:hidden}",
    "header,main,footer{width:min(1180px,92%);margin:auto}",
    "header,footer,.row,.total,.subtotals div,.brand,button,#basket,.filters{display:flex;align-items:center;gap:12px}",
    "header,footer,.row,.total,.subtotals div{justify-content:space-between}",
    "header{height:86px}",
    "a{color:inherit;text-underline-offset:4px}",
    ".brand{text-decoration:none;font-size:14px;font-weight:bold}",
    ".brand img{width:126px;height:62px;object-fit:contain}",
    ".brand span{padding-left:16px;border-left:1px solid var(--line)}",
    "button,input,select{font:inherit;color:inherit}",
    "button,summary,select{cursor:pointer}",
    "button{background:var(--ink);color:white;border:0;border-radius:30px;padding:12px 20px;justify-content:center;font-weight:700}",
    "button:disabled{opacity:.48;cursor:default}",
    ":focus-visible{outline:3px solid #8c2461;outline-offset:3px}",
    "#basket{font-size:14px;padding:10px 15px}",
    "#count,.plus,.close{display:grid;place-items:center;border-radius:50%;background:var(--pink);color:var(--ink);width:24px;height:24px}",
    ".hero{background:#ff9abd;position:relative;isolation:isolate;overflow:hidden;border-radius:22px;padding:clamp(26px,4vw,56px)}",
    ".art{position:absolute;right:1%;top:0;height:100%;width:39%;z-index:-1}",
    ".kicker,.finish{font-size:12px;font-weight:800;letter-spacing:.1em;text-transform:uppercase}",
    ".kicker{display:flex;align-items:center;gap:10px}",
    ".kicker:before{content:\"\";width:30px;height:3px;background:currentColor}",
    "h1{font-size:clamp(42px,6.9vw,90px);line-height:1;letter-spacing:-.065em;margin:12px 0 22px;font-weight:1000}",
    ".deadline{display:flex;align-items:center;gap:8px;font-size:16px}",
    "#notice,#fallback,.self-supply,#status{background:#fff0f5;padding:12px 16px;border-radius:12px;font-size:15px;margin-top:14px}",
    "#notice{border-left:4px solid var(--pink)}",
    ".toolbar{margin:32px 0 18px;flex-wrap:wrap}",
    ".filters{gap:6px;flex-wrap:wrap}",
    ".filters button{font-size:14px;padding:10px 17px}",
    ".filters button[aria-pressed=false]{background:#f1f0f2;color:var(--ink)}",
    "#catalog{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:32px 22px}",
    ".product{position:relative;display:block;text-align:left;background:none;color:inherit;padding:0;border-radius:15px;width:100%}",
    ".media{display:block;background:#f4f3f4;aspect-ratio:1.32;border-radius:16px;overflow:hidden}",
    ".product-photo{width:100%;height:100%;object-fit:cover;object-position:center 28%;transition:transform .3s}",
    ".studio{object-fit:contain;mix-blend-mode:multiply;padding:10px}",
    ".finish{max-width:calc(100% - 20px);position:absolute;top:14px;left:14px;background:white;padding:6px 10px;border-radius:6px;font-size:11px}",
    ".plus,.close{width:38px;height:38px;font-size:25px;font-weight:400;padding:0}",
    ".plus{position:absolute;right:14px;bottom:14px;background:white;border:1px solid var(--line)}",
    ".media{position:relative}",
    ".product strong{display:block;font-size:20px;letter-spacing:-.035em;margin:12px 0 2px}",
    ".price{font-size:16px;font-weight:400}",
    "@media(hover:hover){.product:hover .product-photo{transform:scale(1.045)}.product:hover .plus,.filters button:hover[aria-pressed=false]{background:var(--pink)}}",
    "details{border-top:1px solid var(--line);padding:16px 0}",
    "summary{font-weight:bold}",
    "details p,.empty,.fit-note,.preserve,footer,.line small,#preview-caption{color:var(--muted);font-size:15px}",
    "details p{margin-top:10px;max-width:78ch}",
    "#info{margin:36px 0 20px;scroll-margin:18px}",
    ".cart,.receipt{background:#f8f7f8;border-radius:18px;padding:clamp(18px,4vw,44px);scroll-margin:18px}",
    ".cart{display:grid;grid-template-columns:1fr 1fr;gap:6%}",
    ".cart>div,.line>div{min-width:0}",
    "h2{font-size:30px;line-height:1.1;letter-spacing:-.05em;margin-bottom:16px}",
    "h3{font-size:18px;margin-bottom:6px}",
    "ul{padding:0;list-style:none}",
    ".line{display:grid;grid-template-columns:1fr auto;gap:5px;padding:14px 0;border-top:1px solid var(--line);overflow-wrap:anywhere}",
    ".line small{display:block}",
    ".remove{background:none;color:inherit;text-decoration:underline;padding:6px 0;font-size:14px;justify-self:start}",
    ".subtotals,.total{border-top:1px solid var(--line);margin-top:16px;padding-top:16px}",
    ".total{font-size:20px}",
    ".preserve{white-space:pre-line;overflow-wrap:anywhere}",
    "#order,.details,.receipt,.receipt p,footer{margin-top:22px}",
    "#send{width:100%;margin-top:16px}",
    "footer{flex-wrap:wrap;padding:22px 0 36px;font-size:14px}",
    "dialog{width:min(890px,96%);border:0;border-radius:20px;color:inherit;padding:0;max-height:92dvh}",
    "dialog::backdrop{background:#19161bc4}",
    ".close{position:sticky;top:12px;margin:12px 12px -50px auto;z-index:1;background:white;border:1px solid var(--line)}",
    ".sheet{display:grid;grid-template-columns:42% 1fr}",
    "figure{background:#f4f3f4;text-align:center;padding-bottom:16px}",
    "figure img{width:100%;max-height:64vh;object-fit:contain}",
    "#preview-caption{padding:10px}",
    ".options{padding:32px 26px}",
    ".options h2{padding-right:32px}",
    ".controls{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}",
    ".full,.controls a{grid-column:1/-1}",
    ".controls a,.fit-note{font-size:14px}",
    "label{display:block;font-size:14px;font-weight:700}",
    "select,input{display:block;margin-top:5px;width:100%;border:1px solid #c8c5cb;border-radius:9px;padding:10px;background:white;font-size:16px;min-height:46px;font-weight:400}",
    ".breakdown{font-weight:bold}",
    ".sr{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}",
    "@media(max-width:800px){",
    "#catalog{grid-template-columns:repeat(2,minmax(0,1fr));gap:24px 14px}",
    ".cart{display:block}.payment-options{margin-top:24px}",
    ".brand span{display:none}.hero{padding:28px 22px}.deadline{font-size:14px}",
    "}",
    "@media(max-width:640px){",
    "header{height:70px}.brand img{width:100px}#basket{gap:7px;padding:8px 11px;font-size:13px}",
    ".hero{border-radius:16px;padding:24px 16px 18px}",
    ".art{width:43%;height:auto;right:0;top:7%}",
    "h1{font-size:clamp(34px,10.6vw,60px);max-width:6em;overflow-wrap:normal;margin:14px 0 20px;line-height:.92}",
    ".kicker{font-size:10px;letter-spacing:.04em;gap:6px}.kicker:before{width:15px}",
    ".deadline{font-size:13px;gap:5px}.deadline svg{width:16px;flex:none}",
    "#notice{font-size:14px;padding:10px 12px}",
    ".toolbar{margin:22px 0 14px;gap:8px}.filters button{padding:10px 12px;font-size:13px}",
    ".product strong{font-size:16px;line-height:1.12;margin:9px 0 4px}",
    ".product{align-self:start}.media{aspect-ratio:.85;border-radius:12px}",
    ".finish{top:7px;left:7px;font-size:9px;padding:4px 6px;letter-spacing:.04em}",
    ".plus{width:30px;height:30px;bottom:7px;right:7px;font-size:21px}",
    ".price,footer{font-size:14px}.sheet{display:block}figure img{height:24dvh}figure{padding:0}",
    ".options{padding:18px 16px}.options h2{font-size:25px}.controls{gap:12px}",
    "footer{display:grid}h2{font-size:26px}",
    "}",
    "@media(prefers-reduced-motion:reduce){*{transition:none!important}}",
    "#help{color:inherit;background:none;padding:8px 0;font-size:14px;text-decoration:underline;text-underline-offset:4px}",
    "#toast{position:fixed;bottom:20px;left:50%;transform:translateX(-50%);white-space:nowrap;box-shadow:0 4px 18px #0003}",
    "</style></head><body>",
    "<iframe id=\"frame\" title=\"Verbindung zur Bestellverwaltung\" referrerpolicy=\"no-referrer\" hidden></iframe>",
    "<div id=\"page\">",
    "<header>",
    " <a class=\"brand\" href=\"https://www.moncheri-petanque.de/\" target=\"_blank\" rel=\"noreferrer\"><img id=\"logo\" alt=\"MonChéri Pétanque\" src=\"https://assets.zyrosite.com/A3QEqxZZ8VSnn6x7/mon_chi_trans-YbNDp1VqNViX14VW.png\"><span>TV Groß-Zimmern 1863 e.V. ↗</span></a>",
    " <button id=\"basket\" hidden><svg width=\"19\" height=\"21\" viewBox=\"0 0 22 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"1.8\" aria-hidden=\"true\"><path d=\"M3 7h16l1 15H2zM7 10V6a4 4 0 0 1 8 0v4\"/></svg>Bestellung <span id=\"count\">0</span></button>",
    "</header>",
    "<main>",
    "<div class=\"hero\">",
    " <svg class=\"art\" viewBox=\"0 0 440 290\" fill=\"none\" aria-hidden=\"true\">",
    "  <defs>",
    "   <pattern id=\"dots\" width=\"5\" height=\"5\" patternUnits=\"userSpaceOnUse\" patternTransform=\"rotate(25)\"><circle cx=\"2\" cy=\"2\" r=\"1.45\" fill=\"#232229\"/></pattern>",
    "   <g id=\"ball\" stroke=\"#232229\" stroke-width=\"4\">",
    "    <circle r=\"91\" fill=\"#fff6ed\"/>",
    "    <path d=\"M-89 13Q-32 75 35 10Q70-23 55-72A91 91 0 1 1-89 13\" fill=\"url(#dots)\" stroke=\"none\"/>",
    "    <path d=\"M-84-35C-94 31 67 74 90-9M-87-24C-94 40 63 85 91 2M-90-13C-92 48 57 96 89 14M-57-39Q-45-60-23-65\" stroke-linecap=\"round\"/>",
    "   </g>",
    "   <path id=\"spark\" fill=\"#232229\" d=\"M0-23Q1-2 18 0Q1 2 0 23Q-2 2-18 0Q-2-2 0-23\"/>",
    "  </defs>",
    "  <path d=\"M10 200Q-9 64 183 30T420 116\" stroke=\"#232229\" stroke-dasharray=\"8 8\" stroke-width=\"2.5\"/>",
    "  <ellipse cx=\"226\" cy=\"241\" rx=\"171\" ry=\"13\" fill=\"#232229\"/>",
    "  <use href=\"#ball\" transform=\"translate(291 125) rotate(43) scale(.96)\"/>",
    "  <use href=\"#ball\" transform=\"translate(148 153) rotate(-43)\"/>",
    "  <circle cx=\"312\" cy=\"219\" r=\"29\" fill=\"#ff4f68\" stroke=\"#232229\" stroke-width=\"4\"/>",
    "  <path d=\"M296 214q2-8 10-10\" stroke=\"white\" stroke-width=\"4\" stroke-linecap=\"round\"/>",
    "  <use href=\"#spark\" transform=\"translate(61 54)\"/><use href=\"#spark\" transform=\"translate(393 196) scale(.8)\"/><use href=\"#spark\" transform=\"translate(38 91) scale(.5)\"/>",
    " </svg>",
    " <p class=\"kicker\">MonChéri Pétanque</p>",
    " <h1>Vereins&shy;kollektion</h1>",
    " <p class=\"deadline\"><svg width=\"20\" height=\"20\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" aria-hidden=\"true\"><rect x=\"3\" y=\"5\" width=\"18\" height=\"16\" rx=\"3\"/><path d=\"M7 2v6m10-6v6M3 11h18\"/></svg><span>Bestellung bis <strong><time id=\"deadline\" datetime=\"2026-12-31\">31.12.2026</time></strong><br>Zahlung bis <strong><time id=\"payment-deadline\" datetime=\"2027-01-30\">30.01.2027</time></strong></span></p>",
    "</div>",
    "<div id=\"notice\" role=\"status\">Bestellrunde wird geladen …</div>",
    "<p id=\"fallback\" hidden><a id=\"direct\" target=\"_blank\" rel=\"noreferrer\">Bestellformular direkt öffnen</a> – dort wählst du deine Artikel noch einmal aus.</p>",
    "<div id=\"shop\" hidden>",
    " <section aria-label=\"Modelle\">",
    "  <div class=\"toolbar row\">",
    "   <div class=\"filters\" role=\"group\" aria-label=\"Veredelung\">",
    "    <button aria-pressed=\"true\" data-filter=\"\">Alle Modelle</button>",
    "    <button aria-pressed=\"false\" data-filter=\"Druck\">Druck</button>",
    "    <button aria-pressed=\"false\" data-filter=\"Stick\">Stick</button>",
    "   </div>",
    "   <button id=\"help\">Preise &amp; Selbstabgabe ↓</button>",
    "  </div>",
    "  <div id=\"catalog\"></div>",
    " </section>",
    " <div id=\"info\">",
    "  <details><summary>Was ist im Preis enthalten?</summary><p>Die Preise enthalten das Kleidungsstück und die Veredelung. Für T-Shirts rechnen wir mit 10 € pro Druck, für Polos, Jacken und Westen mit 15 € pro Stick. Beim Trainingsanzug kosten beide Stickereien zusammen 30 €. Die Kosten für Druck und Stick sind vorläufig, bis Flo sie bestätigt. Was übrig bleibt, fließt in die Vereinskasse.</p></details>",
    "  <details><summary>Kann ich eigene Kleidung abgeben?</summary><p>Wenn du privat oder über deine Firma bestellst, wähle beim Modell „Nur Veredelung“. Du zahlst dann nur für Druck oder Stick. Kennzeichne jedes Kleidungsstück mit deinem vollständigen Namen und leg es rechtzeitig in die Kiste im Container.</p></details>",
    " </div>",
    " <dialog id=\"picker\" aria-labelledby=\"model\">",
    "  <button class=\"close\" aria-label=\"Schließen\">×</button>",
    "  <div class=\"sheet\">",
    "   <figure id=\"preview\"><img id=\"preview-photo\" referrerpolicy=\"no-referrer\" alt=\"\"><figcaption id=\"preview-caption\"></figcaption></figure>",
    "   <div class=\"options\"><h2 id=\"model\"></h2><div id=\"fields\"></div></div>",
    "  </div>",
    " </dialog>",
    " <section class=\"cart\" tabindex=\"-1\"><div>",
    "<h2>Deine Bestellung</h2><p id=\"empty\" class=\"empty\">Hier siehst du deine Artikel und die Kosten für Druck oder Stick.</p><ul id=\"lines\"></ul><div id=\"subtotals\" class=\"subtotals\" hidden><div><span>Artikelkosten</span><span id=\"base-total\"></span></div><div><span>Veredelungskosten</span><span id=\"stitch-total\"></span></div></div><div class=\"total\"><span id=\"total-label\">Gesamt</span><strong id=\"total\">0,00 €</strong></div></div><div><section class=\"payment-options\"><h3>Zahlungsarten</h3><p class=\"preserve\" id=\"payment-methods\"></p></section><form id=\"order\"><label>Vollständiger Name<input id=\"who\" required maxlength=\"60\" autocomplete=\"name\" placeholder=\"Trag hier deinen Namen ein.\"></label><button id=\"send\" type=\"submit\" disabled>Bestellung abgeben</button></form><div id=\"status\" class=\"status\" role=\"status\"></div><details class=\"details\"><summary>Wer sieht meine Angaben?</summary><p>Philip sieht deinen Namen und deine Bestellung, damit er deine Zahlung zuordnen kann. Flo bekommt eine Stückliste.</p></details></div></section></div>",
    "<section id=\"receipt\" class=\"box receipt\" tabindex=\"-1\" hidden><h2 id=\"receipt-title\">Bestellung eingegangen</h2><p>Voraussichtlicher Gesamtbetrag<br><b id=\"receipt-total\"></b></p><p>Verwendungszweck für Überweisung oder PayPal<br><strong id=\"ref\"></strong></p><p id=\"payment\" class=\"preserve\"></p><p id=\"receipt-note\"></p></section>",
    "<button id=\"toast\" hidden></button>",
    "<div class=\"sr\" aria-live=\"polite\" id=\"announcer\"></div></main>",
    "<footer><span>MonChéri · Abteilung Pétanque</span><a href=\"https://www.moncheri-petanque.de/impressum\" target=\"_blank\" rel=\"noreferrer\">Impressum des Vereins</a><a href=\"https://www.moncheri-petanque.de/datenschutz\" target=\"_blank\" rel=\"noreferrer\">Datenschutz des Vereins</a></footer></div>",
    "<script>",
    "'use strict';",
    "const $=id=>document.getElementById(id);",
    "const money=cents=>new Intl.NumberFormat('de-DE',{style:'currency',currency:'EUR'}).format(cents/100);",
    "const hosted=typeof google!=='undefined' && !!google.script?.run;",
    "let token='',cart=[],demo=false,ready=false,busy=false,attempt=null,storageKey='';",
    "function el(tag,txt,cls){const n=document.createElement(tag);if(txt!==undefined)n.textContent=txt;if(cls)n.className=cls;return n;}",
    "function select(values){const n=el('select');values.forEach(v=>n.append(el('option',v)));return n;}",
    "function label(txt,control){const n=el('label',txt);n.append(control);return n;}",
    "function stash(v){if(!storageKey)return;try{if(v)sessionStorage.setItem(storageKey,JSON.stringify(v));else sessionStorage.removeItem(storageKey)}catch{}}",
    "function cached(){try{return JSON.parse(sessionStorage.getItem(storageKey)||'null')}catch{return null}}",
    "function googleRpc(method,...args){return new Promise((resolve,reject)=>{google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[method](...args);});}",
    "let memberRpc;",
    "function rpc(method,...args){",
    " return hosted ? googleRpc(method,...args) : memberRpc(method,...args);",
    "}",
    "function groupedProducts(products) {",
    " const groups = new Map();",
    " for (const product of products) {",
    "  const key = product.model || product.name;",
    "  if (!groups.has(key)) groups.set(key, []);",
    "  groups.get(key).push(product);",
    " }",
    " return [...groups.values()];",
    "}",
    "const https=value=>typeof value==='string' && value.startsWith('https://') ? value : '';",
    "const shortName=name=>name.replace(' Cotton Stretch','');",
    "function setPhoto(image,item){",
    " const photo=https(item.photo), backup=https(item.fallbackPhoto);",
    " image.hidden=!photo; image.alt=shortName(item.name)+' in '+item.colors[0];",
    " image.onerror=()=>{if(backup && image.src!==backup) image.src=backup;else image.hidden=true;};",
    " if(photo && image.src!==photo) image.src=photo;",
    "}",
    "function preview(item){",
    " $('preview').hidden=!item || !https(item.photo);",
    " if($('preview').hidden)return;",
    " setPhoto($('preview-photo'),item);",
    " $('preview-caption').textContent=shortName(item.name);",
    "}",
    "function finishLabel(name) {",
    " const last=name.split(' · ').pop();",
    " if(last==='Druck') return 'Druck';",
    " if(last==='Stick' || last==='Stick auf Jacke und Hose') return 'Stick';",
    " return 'Veredelung';",
    "}",
    "const dropOffNote='Kennzeichne jedes Kleidungsstück mit deinem vollständigen Namen und leg es rechtzeitig in die Kiste im Container.';",
    "const picker=$('picker'),basket=$('basket'),order=document.querySelector('.cart');",
    "basket.onclick=()=>{order.focus({preventScroll:true});order.scrollIntoView()};",
    "picker.querySelector('.close').onclick=()=>picker.close();",
    "$('help').onclick=()=>{",
    " document.querySelectorAll('#info details').forEach(d=>d.open=true);",
    " $('info').scrollIntoView();",
    " $('info').querySelector('summary').focus({preventScroll:true});",
    "};",
    "const filters=[...document.querySelectorAll('[data-filter]')];",
    "function filterBy(button){",
    " for(const b of filters)b.setAttribute('aria-pressed',String(b===button));",
    " for(const card of $('catalog').children)card.hidden=!!button.dataset.filter && card.dataset.finish!==button.dataset.filter;",
    "}",
    "filters.forEach(button=>button.onclick=()=>filterBy(button));",
    "",
    "function product(variants) {",
    " const d=el('button',undefined,'product'), head=el('span',undefined,'media');",
    " d.setAttribute('aria-haspopup','dialog');",
    " const image=el('img',undefined,'product-photo'), price=el('span',undefined,'price');",
    " image.loading=\"eager\"; image.referrerPolicy='no-referrer';",
    " const plus=el('span','+','plus'); plus.setAttribute('aria-hidden','true');",
    " const title=el('strong',variants[0].model||variants[0].name),finish=el('small',undefined,'finish');",
    " d.dataset.finish=finishLabel(variants[0].name);",
    " head.append(image,finish,plus);",
    " d.append(head,title,price);",
    " const f=el('form',undefined,'controls');",
    " const editions=new Map();",
    " for(const variant of variants){",
    "  const [edition,cut='']=(variant.fit||'Standard').split(' · ');",
    "  if(!editions.has(edition)) editions.set(edition,new Map());",
    "  editions.get(edition).set(cut,variant);",
    " }",
    " const edition=select([...editions.keys()]),cut=el('select');",
    " const cutLabel=label('Passform',cut);",
    " const tracksuit=variants[0].id.startsWith('jako-power-');",
    " const size=el('select'),color=el('select'),qty=el('input');",
    " qty.type='number'; qty.min=1; qty.max=99; qty.step=1; qty.value=1; qty.required=true;",
    " const mode=el('select');",
    " for (const [value,title] of [['bundle','Artikel + Veredelung'],['own','Nur Veredelung']]) {",
    "  const option=el('option',title);option.value=value;mode.append(option);",
    " }",
    " const method=label('Bestellart',mode);method.className='full';",
    " const pickup=el('p',dropOffNote,'self-supply full');",
    " const note=el('input');note.maxLength=30;",
    " const noteLabel=label('Wunschtext (optional)',note);noteLabel.className='full';",
    " const productLink=el('a','Produkt beim Anbieter ansehen');productLink.target='_blank';productLink.rel='noreferrer';",
    " const amounts=el('p',undefined,'breakdown full');",
    " const add=el('button','Zur Bestellung hinzufügen','secondary full');add.type='submit';",
    " if(variants[0].id.startsWith('stretch-')){",
    "  f.append(el('p','Das Modell „Cotton Stretch“ gibt es für Herren in Normal und Slim Fit. Das Damenmodell ist leicht tailliert.','fit-note full'));",
    " }",
    " if(editions.size>1) f.append(label('Ausführung',edition));",
    " f.append(cutLabel);",
    " f.append(label(tracksuit?'Größe für Jacke und Hose':'Größe',size),label('Farbe',color),label('Menge',qty),method,pickup,noteLabel,amounts,productLink,add);",
    "",
    " let selected=variants[0];",
    " function quote() {",
    "  const own=mode.value==='own' && Number.isInteger(selected.stitchCents);",
    "  return {mode:own?'own':'bundle', cents:own?selected.stitchCents:selected.cents,",
    "   ...(Number.isInteger(selected.stitchCents)?{baseCents:own?0:selected.baseCents,stitchCents:selected.stitchCents}:{})};",
    " }",
    " function showPrice() {",
    "  const cost=quote();",
    "  const technique=finishLabel(selected.name);",
    "  finish.textContent=technique;",
    "  price.textContent=money(selected.cents)+' inkl. '+technique;",
    "  add.textContent='Hinzufügen · '+money(cost.cents*(Number(qty.value)||1));",
    "  amounts.textContent=money(cost.cents)+' je Stück';",
    "  if(Number.isInteger(cost.stitchCents)){",
    "   amounts.textContent=cost.mode==='own' ? 'Nur '+technique+' '+money(cost.cents)",
    "    : 'Artikel '+money(cost.baseCents)+' + '+technique+' '+money(cost.stitchCents)+' = '+money(cost.cents);",
    "  }",
    "  if(tracksuit) amounts.textContent+=' (Stick auf Jacke und Hose)';",
    "  pickup.hidden=cost.mode!=='own';",
    " }",
    " function fillSelect(field,values) {",
    "  const keep=field.value;",
    "  field.replaceChildren(...values.map(v=>el('option',v)));",
    "  field.value=values.includes(keep)?keep:values[0];",
    " }",
    " function showVariant() {",
    "  const cuts=editions.get(edition.value);",
    "  fillSelect(cut,[...cuts.keys()]);",
    "  cutLabel.hidden=!cut.value;",
    "  selected=cuts.get(cut.value);",
    "  fillSelect(size,selected.sizes);fillSelect(color,selected.colors);",
    "  method.hidden=!Number.isInteger(selected.stitchCents);",
    "  if(method.hidden) mode.value='bundle';",
    "  noteLabel.hidden=!selected.custom;",
    "  if(!selected.custom) note.value='';",
    "  setPhoto(image,selected);",
    "  image.classList.toggle('studio',/decathlon|intersport/.test(selected.photo));",
    "  const url=https(selected.productUrl);",
    "  productLink.hidden=!url;",
    "  if(url) productLink.href=url;",
    "  showPrice();",
    " }",
    " d.onclick=()=>{",
    "  $('model').textContent=variants[0].model||selected.name;",
    "  $('fields').replaceChildren(f);",
    "  preview(selected);",
    "  picker.showModal();",
    "  picker.scrollTop=0;",
    " };",
    " edition.onchange=cut.onchange=()=>{showVariant();preview(selected);};",
    " mode.onchange=qty.oninput=showPrice;",
    " const error=el('p','','full');error.setAttribute('role','alert');error.hidden=true;",
    " f.insertBefore(error,add);",
    " showVariant();",
    " f.onsubmit=e=>{",
    "  e.preventDefault();if(busy||attempt){error.hidden=false;error.textContent='Bitte rufe zuerst deine Bestellbestätigung ab.';return;}",
    "  const item={id:selected.id,name:selected.name,...quote(),size:size.value,color:color.value,qty:Number(qty.value),text:note.value.trim()};",
    "  const prev=cart.find(x=>x.id===item.id&&x.mode===item.mode&&x.size===item.size&&x.color===item.color&&x.text===item.text);",
    "  if(prev && prev.qty+item.qty>99){error.hidden=false;error.textContent='Pro Variante sind höchstens 99 Stück möglich.';return;}",
    "  if(!prev&&cart.length>=40){error.hidden=false;error.textContent='Eine Bestellung kann bis zu 40 Positionen enthalten.';return;}",
    "  if(prev)prev.qty+=item.qty;else cart.push(item);",
    "  $('status').textContent='';$('announcer').textContent=shortName(selected.name)+' hinzugefügt.';error.hidden=true;picker.close();drawCart();",
    "  $('toast').hidden=false;",
    "  $('toast').textContent='Zur Bestellung · '+$('total').textContent+' →';",
    "  clearTimeout(toastTimer);",
    "  toastTimer=setTimeout(()=>$('toast').hidden=true,4000);",
    " };return d;",
    "}",
    "let toastTimer;",
    "$('toast').onclick=()=>{$('toast').hidden=true;basket.click()};",
    "function drawCart(){",
    " $('count').textContent=cart.reduce((sum,x)=>sum+x.qty,0);",
    " $('empty').hidden=!!cart.length;",
    " basket.hidden=$('shop').hidden;",
    " $('toast').hidden=true;",
    " const list=$('lines');list.replaceChildren();cart.forEach((x,i)=>{",
    "  const li=el('li',undefined,'line'),info=el('div');info.append(el('strong',x.qty+' × '+shortName(x.name)),el('small',[x.color,x.size,x.mode==='own'?'Nur Veredelung · Abgabe im Container':'Artikel + Veredelung',x.text].filter(Boolean).join(' · ')));",
    "  const remove=el('button','Entfernen','remove');remove.type='button';remove.setAttribute('aria-label',shortName(x.name)+' '+x.size+' entfernen');remove.disabled=busy||!!attempt;",
    "  remove.onclick=()=>{cart.splice(i,1);drawCart()};li.append(info,el('span',money(x.qty*x.cents)),remove);list.append(li);",
    " });",
    " const split=cart.length>0 && cart.every(x=>Number.isInteger(x.stitchCents));",
    " $('subtotals').hidden=!split;",
    " if(split){",
    "  $('base-total').textContent=money(cart.reduce((sum,x)=>sum+x.baseCents*x.qty,0));",
    "  $('stitch-total').textContent=money(cart.reduce((sum,x)=>sum+x.stitchCents*x.qty,0));",
    " }",
    " $('total').textContent=money(cart.reduce((n,x)=>n+x.qty*x.cents,0));",
    " $('who').disabled=busy||!!attempt;$('send').disabled=!ready||!cart.length||busy;",
    " $('send').textContent=busy?'Wird übermittelt …':attempt?'Bestellbestätigung abrufen':demo?'Testbestellung abschließen':'Bestellung abgeben';",
    "}",
    "function pastDeadline(){",
    " const today=new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Berlin'}).format(new Date());",
    " return today>$('deadline').dateTime;",
    "}",
    "function paymentDetails(value){",
    " const lines=String(value||'').trim().split(/\\r?\\n/);",
    " const testNotice=lines[0].startsWith('Das ist ein Probelauf.')?lines.shift():'';",
    " const methods=lines.join('\\n').trim()||'Überweisung – Kontoinhaber und IBAN folgen.\\nPayPal – Die Empfängeradresse folgt.\\n\\nGib bei der Überweisung als Verwendungszweck oder bei PayPal als Nachricht deinen vollständigen Namen aus der Bestellung an.';",
    " return {testNotice,methods};",
    "}",
    "function showCatalog(data){",
    " if(data.deadline){",
    "  $('deadline').dateTime=data.deadline;",
    "  $('deadline').textContent=data.deadline.split('-').reverse().join('.');",
    " }",
    " ready=data.open && (demo || !!attempt || !pastDeadline());",
    " $('notice').textContent=demo?'Vorschau · Hier kannst du alles ausprobieren. Zum Bestellen öffne deinen Mitgliederlink.':!ready?'Die Bestellrunde ist geschlossen. Du kannst dir die Modelle weiterhin ansehen.':'';",
    " if(picker.open)picker.close();",
    " const payment=paymentDetails(data.payment);",
    " $('payment-methods').textContent=payment.methods;",
    " if(!demo && ready && payment.testNotice) $('notice').textContent=payment.testNotice;",
    " $('total-label').textContent=demo?'Voraussichtliche Summe':'Gesamtbetrag';",
    " $('catalog').replaceChildren(...groupedProducts(data.products).map(product));",
    " filterBy(filters[0]);",
    " filters.forEach(b=>b.hidden=!!b.dataset.filter && !data.products.some(p=>finishLabel(p.name)===b.dataset.filter));",
    " if(!data.products.length)$('catalog').append(el('p','Zurzeit sind keine Modelle verfügbar.'));",
    " $('shop').hidden=false;drawCart();",
    "}",
    "function receipt(r){",
    " basket.hidden=$('toast').hidden=true; $('shop').hidden=true;$('notice').textContent='';$('receipt-title').textContent=demo?'Vorschau abgeschlossen':'Danke, deine Bestellung ist eingegangen!';$('receipt-total').textContent=money(r.total);$('ref').textContent=r.paymentName||'Dein vollständiger Name aus der Bestellung';",
    " const payment=paymentDetails(r.payment);",
    " const note=demo?'Das war eine Testbestellung in der Vorschau. Bitte zahle dafür nichts.':payment.testNotice;",
    " $('payment').textContent=[note,payment.methods].filter(Boolean).join('\\n\\n');",
    " $('receipt-note').textContent=demo?'Du kannst die Seite neu laden und eine weitere Auswahl testen.':'Speichere dir die Bestätigung, zum Beispiel als Screenshot.';",
    " if(r.selfSupply)$('receipt-note').textContent+=' '+dropOffNote;",
    " $('receipt').hidden=false;$('receipt').focus();",
    "}",
    "$('order').onsubmit=async e=>{",
    " e.preventDefault();if(busy||!cart.length||(!ready&&!attempt))return;",
    " if(!demo && !attempt && pastDeadline()){",
    "  ready=false;drawCart();$('notice').textContent='Der Bestellschluss ist vorbei. Die Bestellrunde ist geschlossen.';return;",
    " }",
    " const name=$('who').value.trim();",
    " if(!name){$('status').textContent='Bitte trag deinen vollständigen Namen ein.';return;}",
    " if(demo){receipt({paymentName:name,selfSupply:cart.some(x=>x.mode==='own'),total:cart.reduce((n,x)=>n+x.qty*x.cents,0)});return;}",
    " if(!attempt)attempt={key:crypto.randomUUID(),name,items:cart.map(x=>({...x}))};",
    " stash({pending:attempt});busy=true;$('status').textContent='';drawCart();",
    " try{",
    "  const result=await rpc('submitOrder',token,attempt);",
    "  const confirmed={...result,paymentName:attempt.name,selfSupply:attempt.items.some(x=>x.mode==='own')};",
    "  stash({receipt:confirmed});receipt(confirmed);",
    " }",
    " catch(err){const msg=String(err.message||err);",
    " if(/Sortiment oder ein Preis|Runde ist geschlossen|Bestellrunde ist geschlossen|Texteingabe|kein Sticktext|kein Wunschtext|Menge muss|Positionen|erneut|vollständigen Namen|Spitznamen/.test(msg)){attempt=null;stash(null);}",
    " $('status').textContent=msg.replace(/^(ScriptError: |Exception: |Error: )+/,'')+(attempt?' Du kannst dieselbe Anfrage erneut senden.':'');}",
    " finally{busy=false;drawCart();}",
    "};",
    "async function loadPreview(){",
    " const response=await fetch('./katalog.json',{cache:'no-cache'});",
    " if(!response.ok)throw new Error('Der Katalog konnte nicht geladen werden.');",
    " return (await response.json()).map(p=>({...p,cents:p.baseCents+p.stitchCents}));",
    "}",
    "async function loadMember(){",
    " const data=await rpc('getCatalog',token),saved=cached();",
    " if(saved?.receipt){receipt(saved.receipt);return;}",
    " if(saved?.pending){attempt=saved.pending;cart=attempt.items;$('who').value=attempt.name;data.open=true;$('status').textContent='Deine letzte Übermittlung wurde unterbrochen. Rufe die Bestätigung erneut ab.';}",
    " showCatalog(data);",
    "}",
    "async function connectMember(){",
    " const response=await fetch('./konfiguration.json',{cache:'no-store'});",
    " if(!response.ok)throw new Error('Die Bestellverwaltung ist gerade nicht erreichbar.');",
    " const cfg=await response.json(), url=new URL(cfg.webApp);",
    " if(url.origin!=='https://script.google.com'||!/^\\/macros\\/s\\/[A-Za-z0-9_-]+\\/exec$/.test(url.pathname))throw new Error('Die Verbindung zur Bestellverwaltung fehlt.');",
    " const frame=$('frame'),channel=crypto.randomUUID();",
    " url.searchParams.set('bridge',channel);",
    " const connected=new Promise((resolve,reject)=>{",
    "  const timer=setTimeout(()=>{window.removeEventListener('message',handshake);reject(new Error('Die Bestellverwaltung ist gerade nicht erreichbar. Lade die Seite neu oder öffne das Bestellformular direkt.'));},13000);",
    "  function handshake(event){",
    "   if(event.data?.channel!==channel || event.data.type!=='moncheri-ready' || !/^https:\\/\\/[a-z0-9-]+-script\\.googleusercontent\\.com$/.test(event.origin))return;",
    "   let ancestor=event.source;",
    "   while(ancestor && ancestor!==frame.contentWindow && ancestor!==ancestor.parent)ancestor=ancestor.parent;",
    "   if(ancestor!==frame.contentWindow)return;",
    "   clearTimeout(timer);window.removeEventListener('message',handshake);",
    "   const target=event.source,origin=event.origin;",
    "   memberRpc=(method,...args)=>new Promise((done,fail)=>{",
    "    const port=new MessageChannel();",
    "    const timeout=setTimeout(()=>{port.port1.close();fail(new Error('Die Bestellverwaltung antwortet gerade nicht.'));},45000);",
    "    port.port1.onmessage=e=>{",
    "     clearTimeout(timeout);port.port1.close();",
    "     if(e.data.error)fail(new Error(e.data.error));else done(e.data.value);",
    "    };",
    "    target.postMessage({type:'moncheri-request',channel,method,args},origin,[port.port2]);",
    "   });",
    "   resolve();",
    "  }",
    "  window.addEventListener('message',handshake);",
    " });",
    " frame.src=url.href;",
    " try{await connected;}catch(err){",
    "  $('direct').href=cfg.webApp+'#k='+token;$('fallback').hidden=false;throw err;",
    " }",
    " await loadMember();",
    "}",
    "async function start(){",
    " try{",
    "  if(hosted){",
    "   google.script.url.getLocation(async loc=>{",
    "    token=new URLSearchParams(loc.hash||'').get('k')||'';storageKey='mc-v1-'+token;",
    "    try{await loadMember();}catch(err){$('notice').textContent=String(err.message||err);}",
    "   });",
    "   return;",
    "  }",
    "  const hash=new URLSearchParams(location.hash.slice(1));",
    "  demo=!hash.has('k');",
    "  if(!demo){",
    "   token=hash.get('k')||'';",
    "   if(!/^[0-9a-f]{64}$/.test(token))throw new Error('Dein Link ist unvollständig. Öffne bitte den Mitgliederlink aus der Vereinsgruppe.');",
    "   storageKey='mc-v1-'+token;",
    "  }",
    "  if(demo){showCatalog({open:true,products:await loadPreview()});return;}",
    "  showCatalog({open:false,products:await loadPreview()});",
    "  $('notice').textContent='Wir laden die Bestellrunde. Du kannst deine Artikel schon auswählen.';",
    "  await connectMember();",
    " }catch(err){$('notice').textContent=String(err.message||err);}",
    "}",
    "const crest=$('logo');",
    "crest.onerror=function(){",
    " const backup='https://assets.zyrosite.com/cdn-cgi/image/format=auto,w=169,h=171,fit=crop/A3QEqxZZ8VSnn6x7/mc_trans_2-AGBreN7o7vT2NWy0.png';",
    " if(crest.src!==backup){crest.src=backup;}else{crest.hidden=true;}",
    "};",
    "start();",
    "</script></body></html>"
  ].join('\n');
}
