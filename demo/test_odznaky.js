// Spustí spocitej() z Kod.gs na demo datech (bez Googlu). node test_odznaky.js
const fs=require('fs'),vm=require('vm'),path=require('path');
const D=JSON.parse(fs.readFileSync(path.join(__dirname,'demo.json')));
const rev=v=>Array.isArray(v)?v.map(rev):(v&&typeof v==='object'&&v.__d?new Date(v.__d):(v===null?'':v));
const ctx={console,Logger:{log:console.log},Utilities:{formatDate:(d,tz,p)=>{
  const o=new Intl.DateTimeFormat('en-GB',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',hour12:false}).formatToParts(d).reduce((a,x)=>(a[x.type]=x.value,a),{});
  return p.replace(/yyyy|MM|dd|H|d/g,m=>m==='yyyy'?o.year:m==='MM'?o.month:m==='dd'?o.day:m==='H'?String(+o.hour%24):String(+o.day))}}};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname,'..','odznaky','Kod.gs'),'utf8'),ctx);
const prav=rev(D.pravidla).map(r=>r.concat(['','','','']).slice(0,4));
const tab=h=>vm.runInContext('tabulka_',ctx)(prav,h);
const hod={};prav.forEach(r=>{if(String(r[0]).trim())hod[String(r[0]).trim()]=r[1]});
const v={cfg:hod,pasmaTest:tab('Test: úspěšnost od'),pasmaSmeny:tab('Směny: počet od'),pasmaRecenze:tab('Recenze: osloveno od'),
 levely:tab('Level: body od'),akce:tab('Typ akce'),lide:rev(D.lide),dochazka:rev(D.dochazka),body:rev(D.body),testy:[rev(D.testy)],
 recenze:rev(D.recenze),prohlidky:rev(D.prohlidky),sinchLevely:[],dnes:new Date('2026-12-15T10:00:00+01:00'),
 mesic:d=>Number(ctx.Utilities.formatDate(d,'Europe/Prague','yyyyMM'))};
const r=ctx.spocitej(v);
const s=x=>x instanceof Date?x.toISOString().slice(0,10):x;
fs.writeFileSync(path.join(__dirname,'vysledek.json'),JSON.stringify({log:r.log.map(x=>x.map(s)),neznami:r.neznami.map(x=>x.map(s)),prehled:r.prehled,zmeny:r.zmeny},null,1));
console.log('log',r.log.length,'neznámí',r.neznami.length,'změny',r.zmeny.length);
console.table(r.prehled.slice(1).map(x=>({jmeno:x[0],Zn:x[4]+'/L'+x[1],Akt:x[5]+'/L'+x[2],Rec:x[6]+'/L'+x[3],id:x[10]})));
console.log(r.neznami.map(x=>x.map(s).join(' | ')).join('\n'));
const zdroje={};r.log.forEach(x=>zdroje[x[4]]=(zdroje[x[4]]||0)+1);console.log(zdroje);
