const {chromium}=require('playwright');const fs=require('fs');const F=require('path').resolve(__dirname,'../../../assets/font')+'/';process.chdir(__dirname);
const T={2:[['학급 비품 신청','done']],4:[['수행평가 채점','done']],9:[['동아리 결산 보고','done']],11:[['지필평가 원안 제출','done']],15:[['생활기록부 점검','done'],['방과후 조사','done']],18:[['교과협의회 회의록','done']],22:[['성적 이의신청','done']],24:[['안전교육 이수','over']],27:[['수학 탐구 자료','star'],['종업식 준비물','soon']],29:[['생활기록부 마감','star'],['교실 정리','soon']],30:[['예산 정산서','soon']],31:[['겨울방학식','norm']]};
const themes={
'1_moon_mountain':{ink:'#3A3654',mu:'#746F90',acc:'#6C63A8',line:'#A9A2CC',wk:'#EDEAF8',sun:'#A5304F',sat:'#2F5794',side:'rgba(245,243,253,.55)',btn:'#EDE9FA',
 today:'#FFF6D6',tl:'#D9B65C',tn:'#FFE9A6',tnc:'#5A4300',card:'#fff',
 chip:{norm:['#E3E0F3','#3A3654','#8C84BC'],soon:['#FBE3D6','#7A3D1E','#E59468'],over:['#F8D9E0','#8C2743','#D8607F'],star:['#FBF0C9','#5F4700','#DDB243'],done:['transparent','#8A86A0','#C3BFD6']},
 art:()=>{grad([[0,'#A9A3DA',.62],[.3,'#C9C3EC',.42],[.6,'#F0D9E8',.38],[1,'#DCE7F6',.4]]);
  wash(150,60,260,90,'#8F8BCB',{a:.013});wash(560,30,300,70,'#8FA5DA',{a:.02});wash(1050,150,220,150,'#8C82C6',{a:.022});wash(360,420,340,180,'#F3C9DC',{a:.014});
  c.save();c.filter='blur(16px)';dot(1010,470,98,'#FFF3C4',.9);c.restore();paint(el(1010,470,74),'#F3DC94',{a:.38,under:'#FFFBEA',w:16});wash(990,452,18,12,'#D9BE78',{n:12,a:.02});wash(1030,490,24,15,'#D9BE78',{n:12,a:.02});
  _s=99;ridge(560,70,.12,'#8E8BC4',.42,210);ridge(630,80,.14,'#6E74AE',.5,190);ridge(700,60,.13,'#4F5588',.5,150);_s=1234;ridge(655,95,.16,'#4D4F86',.62,150,869,1180);
  for(let i=0;i<5;i++)wash(120+i*260,640+R()*60,180,16,'#FFFFFF',{n:18,a:.06});
  pigment();rabbit(1000,614,1.15);
  // 소나무
  [[1102,628,1],[1130,640,.75],[902,650,.7]].forEach(([x,y,s])=>{line(`M0 0V-14`,'#4A4568',3.4*s,.9,[x,y,s]);[[-10,21],[-25,17],[-39,12]].forEach(q=>paint(`M${-q[1]} 0Q${-q[1]*.35} -8 0 -24Q${q[1]*.35} -8 ${q[1]} 0Q0 7 ${-q[1]} 0Z`,'#4F7288',{t:[x,y+q[0]*s],s,a:.68,w:8}))});
  cloud(930,520,.55,'#A79FD6');cloud(1090,560,.45,'#A79FD6');cloud(215,64,.42,'#9D97D0');cloud(560,72,.3,'#9D97D0');
  [[905,350,7],[960,372,4],[1120,352,8],[1070,390,4.5],[1150,420,4],[892,430,4],[330,22,5],[590,20,4],[60,84,4],[20,20,5]].forEach(q=>star(q[0],q[1],q[2],'#E9C65E'));splat(1060,380,'#7E78B8',10,46);splat(300,30,'#7E78B8',10,70)}},
'2_petal_pond':{ink:'#2F4A4C',mu:'#5E7B7A',acc:'#3E8C86',line:'#9CCBC3',wk:'#EAF6F1',sun:'#A92B4C',sat:'#3F78A6',side:'rgba(240,250,247,.5)',btn:'#E2F3EE',
 today:'#FFEFF3',tl:'#E79AB0',tn:'#F7BFCD',tnc:'#6E1F38',card:'#fff',
 chip:{norm:['#DDF0EA','#2F4A4C','#79B5AA'],soon:['#FCE6D5','#7C4018','#EB9C62'],over:['#FBD9E1','#8E2342','#DE6283'],star:['#FBF1CB','#5F4900','#DDB646'],done:['transparent','#7F9492','#BFD2CF']},
 art:()=>{grad([[0,'#F7CFDB',.6],[.28,'#F6E4E6',.45],[.55,'#CFEBE4',.5],[1,'#8FCFCB',.6]]);
  wash(180,40,280,80,'#F09DB5',{a:.016});wash(700,30,260,70,'#F4B6A8',{a:.014});wash(1040,520,240,210,'#5DB4B4',{a:.017});wash(420,650,420,110,'#6FC0C0',{a:.018});wash(980,720,260,80,'#3F93A0',{a:.02});
  pigment();
  // 물결
  [[1000,470,60],[1085,600,44],[935,640,36]].forEach(([x,y,r])=>{for(let k=1;k<4;k++)line(el(x,y,r*k*.55,r*k*.2),'#FFFFFF',1.6,.75-.15*k)});
  const leaf=(x,y,r)=>{const a=-.5;paint(`M${x} ${y}L${x+r*Math.cos(a)} ${y+r*.5*Math.sin(a)}A${r} ${r*.5} 0 1 1 ${x+r*Math.cos(a-.55)} ${y+r*.5*Math.sin(a-.55)}Z`,'#5FAE88',{a:.62,edge:'#3D8A6C',w:12});for(let i=0;i<7;i++){const t=.2+i*.75;line(`M${x} ${y}L${x+r*.8*Math.cos(t)} ${y+r*.4*Math.sin(t)}`,'#3D8A6C',.8,.45)}};
  leaf(925,556,44);leaf(1118,662,50);leaf(1008,704,38);leaf(1140,500,28);leaf(905,712,24);
  const lotus=(x,y,s)=>{[[-1.05,24],[1.05,24],[-.62,29],[.62,29],[0,31]].forEach(([r,l])=>paint(`M0 0C${-11} ${-l*.35} ${-9} ${-l*.8} 0 ${-l}C9 ${-l*.8} 11 ${-l*.35} 0 0Z`,'#EE8FAC',{t:[x,y],s,r,a:.5,w:7}));dot(x,y-5*s,3.4*s,'#F2CC61',.9)};
  lotus(925,552,1.35);lotus(1120,656,1.5);lotus(1008,701,1);
  const koi=(x,y,s,r,m)=>{const o={t:[x,y],s,r};paint('M-26 0C-40 -13 -50 -13 -54 -8C-48 -3 -48 3 -54 8C-50 13 -40 13 -26 0Z',m,{...o,a:.45});paint('M4 -10C-2 -22 -10 -22 -13 -18L-6 -8Z',m,{...o,a:.4});paint('M4 10C-2 22 -10 22 -13 18L-6 8Z',m,{...o,a:.4});paint('M34 0C32 -12 14 -15 0 -12C-14 -9 -24 -4 -30 0C-24 4 -14 9 0 12C14 15 32 12 34 0Z',m,{...o,a:.14,edge:m});
   c.save();c.translate(x,y);c.rotate(r);c.scale(s,s);c.filter='blur(1px)';[[16,-3,8,7],[-3,3,9,6],[-18,-1,5,3]].forEach(q=>{c.fillStyle=rgba(m,.72);c.beginPath();c.ellipse(...q,0,0,7);c.fill()});c.filter='none';dot(26,-6,1.8,'#2F3B44');dot(26,6,1.8,'#2F3B44');dot(22,-9,2.4,'#F6A9B8',.6);dot(22,9,2.4,'#F6A9B8',.6);c.restore()};
  koi(1050,560,1.15,-.45,'#EE7F55');koi(965,632,.95,2.7,'#E7617E');
  // 벚가지와 꽃잎
  line('M1180 318Q1120 330 1075 322Q1030 316 995 338','#6B5560',4,.6);line('M1110 326Q1090 346 1066 352','#6B5560',2.4,.6);
  const fl=(x,y,s)=>{for(let i=0;i<5;i++)paint('M0 0C-7 -5 -6 -13 0 -12C6 -13 7 -5 0 0Z','#F3A3B8',{t:[x,y],s,r:i*1.2566,a:.5,w:4});dot(x,y,1.8*s,'#E0A93F')};
  [[1150,318,1],[1122,334,.8],[1088,318,1.05],[1064,354,.8],[1035,324,.85],[998,338,1],[1168,336,.75]].forEach(q=>fl(...q));
  [[322,26,.7],[590,18,.8],[214,72,.55]].forEach(q=>fl(...q));
  for(let i=0;i<34;i++){const x=R()*W,y=R()*H,big=x>870;paint('M0 0C-4 -3 -4 -8 0 -9C4 -8 4 -3 0 0Z','#F19AB2',{t:[x,big?330+R()*400:R()*95],s:.6+R()*.5,r:R()*6,a:.5,w:3})}}},
'3_cloud_island':{ink:'#43405E',mu:'#77708F',acc:'#7A6BB5',line:'#C3B5DE',wk:'#F6EEF9',sun:'#AE2C48',sat:'#2C5C99',side:'rgba(253,247,252,.5)',btn:'#F3EAFA',
 today:'#FFF3E4',tl:'#F0A67C',tn:'#FFC9A3',tnc:'#6B2F0C',card:'#fff',
 chip:{norm:['#EAE3F6','#43405E','#A493CE'],soon:['#FFE5D3','#7E3D17','#EF9A63'],over:['#FBDAE2','#8F2744','#DD6585'],star:['#FCF1C8','#5F4800','#E0B644'],done:['transparent','#8C86A0','#CBC3DB']},
 art:()=>{grad([[0,'#9CC7EE',.66],[.3,'#C5C3F0',.5],[.6,'#F3C6DF',.5],[1,'#FFDDBF',.6]]);
  wash(120,80,260,110,'#8FBDEC',{a:.013});wash(640,20,280,80,'#9DA6EA',{a:.018});wash(1060,260,200,150,'#A79AE6',{a:.018});wash(300,560,340,160,'#F3AECB',{a:.016});wash(1000,720,280,90,'#FBB98C',{a:.02});
  pigment();
  // 무지개
  ['#F09AA8','#F7C08A','#F5DE8E','#A6D8B0','#9CC4EC','#B9A8E4'].forEach((h,i)=>{c.save();c.filter='blur(1.4px)';c.strokeStyle=rgba(h,.5);c.lineWidth=8;c.beginPath();c.arc(1030,585,140-i*7.5,3.3,6.1);c.stroke();c.restore()});
  const isle=(x,y,s,house)=>{const o={t:[x,y],s};paint('M-72 0C-60 26 -38 34 -28 56C-20 74 -8 86 2 92C10 78 24 70 30 50C40 36 62 24 74 0Z','#9A88B4',{...o,a:.62,edge:'#6E5E8E',w:16});line('M-30 24Q-18 34 -14 56M8 22Q12 40 4 66M36 16Q30 32 22 40','#6E5E8E',1.4,.45,[x,y,s]);
   paint('M-80 0C-78 -14 -50 -18 -30 -16C-6 -24 30 -22 48 -15C68 -16 82 -10 82 0C70 12 52 6 38 11C20 18 2 8 -16 13C-38 18 -72 14 -80 0Z','#7CC08E',{...o,a:.66,edge:'#4E9A6E',w:12});
   const tree=(a,b,k,h)=>{line('M0 0V-18','#7B6078',3*k*s,.8,[x+a*s,y+b*s,k*s]);paint(el(0,-28,13,13),h,{t:[x+a*s,y+b*s],s:k*s,a:.62,w:8})};
   tree(-52,-8,1,'#6DB58A');tree(-34,-12,.8,'#F2A5B9');
   if(house){paint('M-14 0V-24H22V0Z','#F6D9B5',{t:[x+14*s,y-10*s],s,a:.55});paint('M-21 -22L4 -46L29 -22Z','#E8806F',{t:[x+14*s,y-10*s],s,a:.7});paint('M0 0V-13Q4 -17 8 -13V0Z','#9A7288',{t:[x+14*s,y-10*s],s,a:.7});paint('M13 -9H19V-16H13Z','#F7D36E',{t:[x+14*s,y-10*s],s,a:.8,w:3});tree(62,-8,.7,'#6DB58A')}
   else{line('M0 0V-34','#7B6078',2.2,.8,[x+26*s,y-12*s,s]);paint('M0 -34L22 -27L0 -20Z','#EE8B7B',{t:[x+26*s,y-12*s],s,a:.7})}};
  isle(1000,590,1.05,1);isle(1112,475,.55,0);
  // 고래
  paint('M-46 4C-44 -20 -12 -28 14 -22C36 -17 46 -6 58 -10C62 -22 72 -26 80 -22C76 -16 78 -10 84 -4C76 0 68 0 62 -2C54 14 30 24 4 24C-26 24 -47 18 -46 4Z','#6FA3DC',{t:[950,445],s:.9,a:.6,edge:'#4577B4',w:14});paint('M-42 10C-26 26 14 28 34 14C16 14 -20 14 -42 10Z','#FFFFFF',{t:[950,445],s:.9,a:.25,edge:'#8DB4DE'});dot(926,444,2.2,'#2F3D57');dot(919,451,3.6,'#F5A6B6',.65);line('M-14 -28Q-16 -40 -24 -42M-14 -28Q-12 -42 -4 -43','#6FA3DC',2.2,.8,[950,445,.9]);
  // 열기구
  paint('M0 26C-26 6 -24 -28 0 -28C24 -28 26 6 0 26Z','#F2A0B4',{t:[1130,372],s:.85,a:.6});paint('M0 26C-9 6 -9 -28 0 -28C9 -28 9 6 0 26Z','#F8D98C',{t:[1130,372],s:.85,a:.7,w:4});line('M-7 20L-4 34M7 20L4 34','#7B6078',1,.8,[1130,372,.85]);paint('M-6 34H6V43H-6Z','#B98A6A',{t:[1130,372],s:.85,a:.75,w:3});
  cloud(905,655,.75,'#B7A6E0');cloud(1080,680,.8,'#F0A9C6');cloud(1105,520,.42,'#B7A6E0');cloud(890,372,.4,'#A7B6EA');cloud(220,66,.42,'#8FB4E6');cloud(566,74,.32,'#A7A6EA');cloud(30,14,.4,'#8FB4E6');
  [[1040,392,5],[905,520,5],[1160,580,5],[330,24,5],[598,22,4.5],[1064,350,4]].forEach(q=>star(q[0],q[1],q[2],'#EFC255'))}}};
const chip=(t,[n,k],w)=>{const [b,f,d]=t.chip[k];return `<div class="chip ${k}" style="color:${f}"><i class=bg style="background:${b}"></i><i class="${k=='star'?'dm':'dt'}" style="background:${d}"></i><span>${n}</span></div>`};
function page(t){let cells='';for(let i=0;i<35;i++){const n=i-1,off=n<1||n>31,x=n<1?29+i:n>31?n-31:n,w=i%7,cl=off?'off':(n==27?'today':(w==0||w==6?'wk':''));
 cells+=`<div class="cell ${cl}"><i class=bg></i><b class="num" style="${off?'':w==0?`color:${t.sun}`:w==6?`color:${t.sat}`:''}">${n==27?`<i class=tn></i>`:''}<span>${x}</span></b>${off?'':(T[n]||[]).map(q=>chip(t,q)).join('')}</div>`}
 const row=(n,s)=>`<div class=row><i class=bg></i><span class=st style="color:${s?'#DDAF35':t.line}">${s?'★':'☆'}</span><div><b>${n}</b><small>16:30</small></div><span class=sp></span><span class=dd>D-day</span></div>`;
 return `<!doctype html><meta charset=utf8><style>
@font-face{font-family:Jua;src:url(file://${F}Jua-Regular.ttf)}@font-face{font-family:Pre;src:url(file://${F}Pretendard-Regular.ttf)}@font-face{font-family:Pre;font-weight:700;src:url(file://${F}Pretendard-Bold.ttf)}
*{box-sizing:border-box;margin:0}i{font-style:normal}body{width:1180px;height:760px;overflow:hidden;font-family:Pre;color:${t.ink};position:relative}canvas{position:absolute;inset:0;width:1180px;height:760px}
.main{position:absolute;left:0;top:0;width:868px;height:760px;padding:18px 22px 18px 26px}.hd{height:46px;display:flex;align-items:center;position:relative}.sp{flex:1}
.y{font:26px Jua;margin-right:10px;padding-top:4px}.inf{font-size:13.5px;font-weight:700;color:${t.ink}}.inf b{color:${t.chip.over[1]}}.mid{position:absolute;left:50%;transform:translateX(-50%);display:flex;align-items:center;gap:16px}.mid b{font:400 34px Jua;padding-top:5px}
.bt{position:relative;height:34px;padding:3px 15px 0;border-radius:17px;display:inline-flex;align-items:center;font:15px Jua;margin-left:8px;z-index:0}.bt.c{width:35px;padding:0;justify-content:center;margin:0}.bg{position:absolute;inset:0;border-radius:inherit;z-index:-1;filter:url(#wob)}
.bt .bg{background:rgba(255,255,255,.86);box-shadow:inset 0 0 7px ${t.line},0 2.5px 0 ${t.line}}.bt.on .bg{background:${t.tn};box-shadow:inset 0 0 7px ${t.tl},0 2.5px 0 ${t.tl}}.bt.on{color:${t.tnc}}
.dow{display:grid;grid-template-columns:repeat(7,1fr);gap:6px;height:32px;align-items:center;font:15px Jua;margin-top:4px}.dow span{padding-left:11px}.grid{display:grid;grid-template-columns:repeat(7,1fr);grid-template-rows:repeat(5,1fr);gap:7px;height:638px}
.cell{position:relative;z-index:0;padding:8px 7px;border-radius:15px;min-width:0}.cell>.bg{background:rgba(255,255,255,.8);box-shadow:inset 0 0 9px ${t.line},0 2.5px 0 ${t.line}aa}.cell.wk>.bg{background:${t.wk}cc}.cell.off>.bg{display:none}.cell.off .num{color:${t.ink};opacity:.5}
.cell.today>.bg{background:${t.today};box-shadow:inset 0 0 14px ${t.tl},0 0 0 2px ${t.tl},0 0 16px 3px ${t.tn}}.num{position:relative;z-index:0;display:inline-block;font:17px Jua;min-width:26px;padding:3px 4px 0;margin-bottom:3px}.today .num{text-align:center;color:${t.tnc}!important}.tn{position:absolute;left:-2px;top:-2px;width:29px;height:28px;border-radius:50%;background:${t.tn};box-shadow:inset 0 0 6px ${t.tl};z-index:-1;filter:url(#wob)}
.chip{position:relative;z-index:0;height:24px;border-radius:9px;margin-bottom:4px;padding:0 7px;display:flex;align-items:center;gap:6px;font-size:13px;font-weight:700}.chip span{overflow:hidden;white-space:nowrap;text-overflow:ellipsis}.chip .bg{box-shadow:inset 0 0 6px rgba(120,90,140,.16)}.done .bg{display:none}.done{font-weight:400;text-decoration:line-through}.dt{flex:none;width:7px;height:7px;border-radius:7px}.dm{flex:none;width:8px;height:8px;transform:rotate(45deg)}
.side{position:absolute;right:0;top:0;width:312px;height:760px;padding:18px 18px;}.side>.pn{position:absolute;inset:0;background:linear-gradient(${t.side},${t.side} 40%,transparent 62%);border-left:1.5px solid ${t.line}99}.side>div{position:relative}
.x{text-align:right;height:30px;font-size:16px;padding-right:8px}.td{font:15px Jua;color:${t.tnc}}.dt2{font:26px Jua;margin:3px 0 4px}.cnt{font-size:13px;color:${t.ink};margin-bottom:10px}
.row{z-index:0;height:58px;border-radius:15px;padding:0 12px;display:flex;align-items:center;gap:10px;margin-bottom:9px}.row .bg{background:rgba(255,255,255,.9);box-shadow:inset 0 0 8px ${t.line},0 3px 0 ${t.line}}.row b{font-size:15px;display:block}.row small{font-size:12.5px;color:${t.mu}}.st{font-size:20px}.dd{background:#E2703A;color:#fff;font:13px Jua;border-radius:10px;padding:4px 10px 2px}
.add{height:42px;border-radius:15px;border:2px dashed ${t.acc}88;display:flex;align-items:center;padding:3px 14px 0;font:15px Jua;color:${t.ink};background:rgba(255,255,255,.45)}
</style><svg width=0 height=0 style="position:absolute"><filter id=wob x="-10%" y="-10%" width="120%" height="120%"><feTurbulence type=fractalNoise baseFrequency=".035" numOctaves=2 seed=4 /><feDisplacementMap in=SourceGraphic scale=5 xChannelSelector=R yChannelSelector=G /></filter></svg>
<canvas id=cv width=2360 height=1520></canvas>
<div class=main><div class=hd><span class=y>2026</span><span class=inf>업무 15 · <b>지남 1</b></span><div class=mid><span class="bt c"><i class=bg></i>‹</span><b>12월</b><span class="bt c"><i class=bg></i>›</span></div><span class=sp></span><span class="bt on"><i class=bg></i>오늘</span><span class=bt><i class=bg></i>고정 ▾</span><span class="bt c" style="margin-left:8px"><i class=bg></i>Aa</span></div>
<div class=dow>${[...'일월화수목금토'].map((d,i)=>`<span style="${i==0?`color:${t.sun}`:i==6?`color:${t.sat}`:''}">${d}</span>`).join('')}</div><div class=grid>${cells}</div></div>
<div class=side><i class=pn></i><div class=x>✕</div><div class=td>오늘</div><div class=dt2>12월 27일 (일)</div><div class=cnt>할 일 2개</div>${row('수학 탐구 자료 인쇄',1)}${row('종업식 준비물 정리',0)}<div class=add>＋ 이 날에 업무 추가</div></div>
<script>${fs.readFileSync('paint.js','utf8')};start('cv');(${t.art.toString()})();</script>`}
if(require.main===module)(async()=>{fs.mkdirSync('out',{recursive:true});const b=await chromium.launch();await Promise.all(Object.entries(themes).map(async([k,t])=>{fs.writeFileSync('out/'+k+'.html',page(t));const p=await b.newPage({viewport:{width:1180,height:760},deviceScaleFactor:2});p.on('pageerror',e=>console.log(k,e.message));await p.goto('file://'+process.cwd()+'/out/'+k+'.html');await p.waitForTimeout(600);await p.screenshot({path:'out/'+k+'.png'});console.log(k)}));await b.close()})();
module.exports={page,themes};
