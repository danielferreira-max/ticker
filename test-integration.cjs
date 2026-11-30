/** Teste local do bridge sem aceder à Internet nem usar credenciais. */
const fs=require('node:fs');
const vm=require('node:vm');
const assert=require('node:assert/strict');
const source=fs.readFileSync(__dirname+'/apps-script/ticker.gs','utf8');
const urls=[
'https://pplware.sapo.pt/',
'https://www.google.pt/search?q=launch%2Bversion%2Bnew%2Bfeatures%2Bintegrated%2Bleading%2Bincluding%2Bable%2Bcertified%2Bspeed%2Befficiency&tbs=qdr%3Aw',
'https://www.google.pt/search?q=been%2Bworking%2Bnew%2Bsystem%2Bprevented%2Banonymous%2Ballow%2Bsolution%2Bbenefits%2Badded&tbs=qdr%3Aw',
'https://www.google.com/search?q=most%2Bprofitable%2Bcompanies%2Bby%2Bmargin&tbs=qdr%3Aw',
'https://www.google.com/search?q=company+insiders+own+earnings+revenue+growth+second+largest+shareholder+insiders+heavily+invested&tbs=qdr%3Aw',
'https://www.google.com/search?q=agreement+greater+china+license+agreement+million&tbs=qdr%3Aw'];
const srcIds=['Pplware','Google 1','Google 2','Google 3','Google 4','Google 5'];
const now=new Date().toISOString();
const sample={schemaVersion:1,generatedAt:now,allowedSourcesOnly:true,
 sources:srcIds.map((id,i)=>({id,url:urls[i],status:'consultada',linksFound:i===1?1:0,articlesVerified:i===1?1:0,errors:[]})),
 articles:[{sourceId:'Google 1',sourceUrl:urls[1],articleUrl:'https://example.com/stock-news',title:'Microsoft anuncia recurso',publishedAt:now,excerpt:'A Microsoft anunciou um recurso recente que demonstra novos desenvolvimentos. '.repeat(5)}]};
let calls=[];
const sandbox={console,Date,JSON,PropertiesService:{getScriptProperties(){return {getProperty(key){return key==='TV_BROWSER_JSON_URL'?'https://raw.githubusercontent.com/user/repo/main/data/latest.json':null}}}},
 UrlFetchApp:{fetch(url){calls.push(url);return {getResponseCode(){return 200},getContentText(){return JSON.stringify(sample)}}}}};
vm.createContext(sandbox); vm.runInContext(source,sandbox);
const q=vm.runInContext('TV.origens.map(x=>x[1])',sandbox);
assert.equal(q.length,6);
for(let i=0;i<6;i++)assert.equal(q[i],urls[i]);
const s={apisUsadas:[],erros:[],origensEstado:{},pistasRSS:{},empresas:{},dados:{}};
sandbox.s=s;
const result=vm.runInContext('tvPistasPesquisa("Google 1",TV.origens[1][1],s)',sandbox);
assert.equal(result.length,1);
sandbox.result=result;
vm.runInContext('tvGuardarPistasRSS("s" in globalThis ? s : {}, "Google 1", TV.origens[1][1], result)',sandbox);
assert(Object.values(s.pistasRSS).some(x=>x.listing==='XNAS:MSFT'));
assert.equal(calls.length,1);
console.log('Teste de integração OK: seis fontes exatas, ficheiro Browser carregado, artigo validado e menção guardada.');
