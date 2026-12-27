// 앱에 넣을 그림 뽑기: node export_app.js && python3 export_app.py
// 글자 · 칸을 감추고 배경만 찍는다 → out/bg_01.png … , 색표는 out/themes.json
const {chromium}=require('playwright');const fs=require('fs');
const g=require('./gen.js'),h=require('./gen12.js');
const old={4:'2_petal_pond',8:'3_cloud_island',9:'1_moon_mountain'};
(async()=>{fs.mkdirSync('out',{recursive:true});const b=await chromium.launch(),T={};
const todo=[...Array(12)].map((_,i)=>i+1);const one=async m=>{const t=old[m]?g.themes[old[m]]:h.M[m];const {art,...rest}=t;T[m]=rest;
 const html=(old[m]?g.page(t):h.page(m)).replace('</style>','.main,.side>*:not(.pn){display:none!important}.side>.pn{border:none!important}</style>');
 const f='out/bg_'+String(m).padStart(2,'0');fs.writeFileSync(f+'.html',html);
 const p=await b.newPage({viewport:{width:1180,height:760},deviceScaleFactor:2});p.on('pageerror',e=>console.log(m,e.message));
 await p.goto('file://'+__dirname+'/'+f+'.html',{timeout:90000});if(!old[m])await p.waitForFunction("document.title=='ok'",null,{timeout:90000});await p.waitForTimeout(500);await p.screenshot({path:f+'.png'});await p.close()};
await Promise.all([1,2,3,4].map(async()=>{while(todo.length)await one(todo.shift())}));  // 네 장씩

await b.close();fs.writeFileSync('out/themes.json',JSON.stringify(T))})();
