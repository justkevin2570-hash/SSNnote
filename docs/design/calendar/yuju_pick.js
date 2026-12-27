// 유자를 따는 유주: 원본(assets/yuju/hello.png)의 몸 · 얼굴 · 헬멧은 그대로, 오른팔만 들어 올리고 왼손에 바구니
// node yuju_pick.js → out/yuju_pick.png (이어서 python3 yuju_wash.py pick)
const {chromium}=require('playwright');const fs=require('fs');
const img='data:image/png;base64,'+fs.readFileSync(__dirname+'/../../../assets/yuju/hello.png').toString('base64');
const L='#4A2208',S=`stroke="${L}" stroke-width="3.8" stroke-linejoin="round" stroke-linecap="round"`;
const yz=(x,y,r)=>`<circle cx="${x}" cy="${y}" r="${r}" fill="url(#yz)" ${S}/><circle cx="${x-r*.35}" cy="${y-r*.4}" r="${r*.17}" fill="#FFF3C0"/>`;
const svg=`<svg xmlns="http://www.w3.org/2000/svg" width="467" height="420" style="position:absolute;left:0;top:0">
<defs><radialGradient id="yz" cx=".4" cy=".35" r=".75"><stop offset="0" stop-color="#FFD35A"/><stop offset="1" stop-color="#F2A52A"/></radialGradient>
<linearGradient id="arm" x1="0" y1="0" x2=".75" y2=".8"><stop offset=".45" stop-color="#FBEEE7"/><stop offset="1" stop-color="#E3CDBF"/></linearGradient>
<mask id="cut"><rect width="467" height="420" fill="#fff"/><path d="M293 238.5C299 250 301 266 299.5 285Q304 304 304 330H352V236Z" fill="#000"/></mask></defs>
<path d="M60 350C60 296 124 296 124 350" fill="none" stroke="${L}" stroke-width="9"/><path d="M60 350C60 296 124 296 124 350" fill="none" stroke="#C98F54" stroke-width="3.6"/>
${yz(74,344,12)}${yz(110,344,12)}${yz(92,338,13)}
<path d="M52 350H132L123 397Q92 404 61 397Z" fill="#D6A066" ${S}/><path d="M55 365H129M58 381H126M76 352L80 399M92 352V401M108 352L104 399" stroke="#9A6A3A" stroke-width="2" fill="none"/>
<image href="${img}" width="467" height="420" mask="url(#cut)"/>
<path d="M291.5 239Q299.5 256 298 285Q303 306 303 330" fill="none" ${S}/>
<path d="M376 116Q377 104 384 94" stroke="${L}" stroke-width="8" fill="none" stroke-linecap="round"/><path d="M376 116Q377 104 384 94" stroke="#7E9A45" stroke-width="3.4" fill="none" stroke-linecap="round"/>
<path d="M380 108C388 96 408 94 418 104C410 116 392 118 380 108Z" fill="#6FA546" ${S}/><path d="M384 107Q398 102 411 104" stroke="#4E7F33" stroke-width="2" fill="none"/>
${yz(375,136,22)}
<path d="M292 239C309 231 327 213 337 190L365 205C354 239 330 270 299 284C300.500 267 299 252 292 239Z" fill="url(#arm)" ${S}/>
<path d="M341 181C336 169 344 156 357 153C371 150 388 154 390 169C391 184 380 194 369 197Q354 194 341 181Z" fill="url(#arm)" ${S}/>
<path d="M345 170C335 158 338 141 347 139C356 138 360 148 358 159" fill="#FBEEE7" ${S}/><path d="M346.500 168L357 158L356 172Z" fill="#FBEEE7"/>
<path d="M334.500 192Q347 204 364 208.500L369.500 197Q354 193 341 181Z" fill="#FBB23C" ${S}/>
</svg>`;
(async()=>{fs.mkdirSync(__dirname+'/out',{recursive:true});const b=await chromium.launch(),p=await b.newPage({viewport:{width:467,height:420}});
await p.setContent(`<body style="margin:0;background:transparent">${svg}</body>`);await p.waitForTimeout(400);await p.screenshot({path:__dirname+'/out/yuju_pick.png',omitBackground:true});await b.close()})();
