// 유자밭에 앉은 유주: 머리 · 몸통 · 배지는 원본, 팔 · 다리 · 목도리 · 벗어 둔 헬멧은 같은 그림체로
// python3 yuju_parts.py && node yuju_sit.js && python3 yuju_wash.py sit
const {chromium}=require('playwright');const fs=require('fs');
const u=p=>'data:image/png;base64,'+fs.readFileSync(p).toString('base64');
const body=u(__dirname+'/../../../assets/yuju/hello.png'),head=u(__dirname+'/out/yuju_head.png');
const L='#4A2208',S=`stroke="${L}" stroke-width="3.8" stroke-linejoin="round" stroke-linecap="round"`;
const arm=`<path d="M292 239C328 256 348 296 334 330C325 347 304 356 280 356L275 329C291 327 299 312 299.500 288C301 268 299 252 292 239Z" fill="url(#arm)" ${S}/>
<path d="M265 330C253 323 237 329 236 342C236 354 249 362 268 359Z" fill="#FBEEE7" ${S}/><path d="M263 331C259 318 246 317 245 327C245 334 250 338 255 339" fill="#FBEEE7" ${S}/><path d="M250 334L262 334L262 342L252 340Z" fill="#FBEEE7"/>
<path d="M281 357.500Q284 342 276 327.500L264 329Q271 344 268 360Z" fill="#FBB23C" ${S}/>`;
const leg=`<g transform="translate(284 384) rotate(14)"><path d="M-46 -26C-30 -40 6 -40 22 -30L22 28C4 36 -28 32 -44 20Z" fill="url(#arm)" ${S}/><path d="M-6 -36.500Q4 -36 13 -34Q3 0 12 32Q2 33.500 -8 32.500Q-17 0 -6 -36.500Z" fill="#FBB23C" ${S}/><ellipse cx="28" cy="0" rx="28" ry="33" fill="#FBEEE7" ${S}/><ellipse cx="30" cy="1" rx="17" ry="21" fill="#F2D9CB"/></g>`;
const mir=s=>`<g transform="matrix(-1 0 0 1 443 0)">${s}</g>`;
const svg=`<svg xmlns="http://www.w3.org/2000/svg" width="500" height="440" viewBox="-100 0 500 440" style="position:absolute;left:0;top:0">
<defs><radialGradient id="yz" cx=".4" cy=".35" r=".75"><stop offset="0" stop-color="#FFD35A"/><stop offset="1" stop-color="#F2A52A"/></radialGradient>
<radialGradient id="gl" cx=".45" cy=".4" r=".62"><stop offset=".35" stop-color="#EAF3FB" stop-opacity=".55"/><stop offset="1" stop-color="#B4CCE6" stop-opacity=".95"/></radialGradient>
<linearGradient id="arm" x1="0" y1="0" x2=".6" y2="1"><stop offset=".4" stop-color="#FBEEE7"/><stop offset="1" stop-color="#E6D1C4"/></linearGradient>
<mask id="cut"><rect x="-100" width="500" height="440" fill="#fff"/><rect x="60" width="330" height="232"/><rect x="60" y="338" width="330" height="102"/>
<path id="k" d="M293 238.5C299 250 301 266 299.5 285Q304 304 304 340H380V200H293Z"/><use href="#k" transform="matrix(-1 0 0 1 443 0)"/></mask></defs>
<!-- 벗어 둔 헬멧 -->
<g transform="translate(29 34) scale(.915)">
<ellipse cx="-3" cy="322" rx="88" ry="84" fill="url(#gl)" ${S}/><path d="M-66 300Q-58 266 -26 254" stroke="#fff" stroke-width="13" stroke-linecap="round" fill="none"/><circle cx="-70" cy="322" r="6" fill="#fff"/><path d="M56 372Q68 356 72 336" stroke="#fff" stroke-width="6" stroke-linecap="round" fill="none"/>
<path d="M-64 382Q-3 402 58 382L62 404Q-3 426 -68 404Z" fill="#FF9A4A" ${S}/><path d="M-40 401Q-10 408 14 407" stroke="${L}" stroke-width="2.4" fill="none" stroke-linecap="round"/>
</g>
<!-- 몸통 -->
<path d="M139 325C136 372 150 408 221.500 410C293 408 307 372 304 325Z" fill="url(#arm)" ${S}/>
<image href="${body}" width="467" height="420" mask="url(#cut)"/>
<path d="M291.5 239Q299.500 256 298 285Q303 306 303.500 342M151.500 239Q143.500 256 145 285Q140 306 139.500 342" fill="none" ${S}/>
${leg}${mir(leg)}
<!-- 안은 유자 -->
<circle cx="221.500" cy="348" r="27" fill="url(#yz)" ${S}/><circle cx="212" cy="338" r="4.500" fill="#FFF3C0"/>
<path d="M222 323C228 311 246 308 257 316C250 328 234 331 222 323Z" fill="#6FA546" ${S}/>
${arm}${mir(arm)}
<image href="${head}" width="467" height="420"/>
<!-- 목도리 -->
<path d="M302 244L338 292Q328 306 312 308L284 262Z" fill="#EC7F5C" ${S}/><path d="M307 288L324 275M314 299L331 286" stroke="#FFF1DC" stroke-width="4" stroke-linecap="round"/>
<path d="M143 222Q221.500 254 300 222Q310 236 305 246Q221.500 279 138 246Q133 234 143 222Z" fill="#EC7F5C" ${S}/><path d="M166 244Q196 253 226 254M250 241Q270 238 284 233" stroke="#C4573A" stroke-width="2.400" fill="none" stroke-linecap="round"/>
</svg>`;
(async()=>{const b=await chromium.launch(),p=await b.newPage({viewport:{width:500,height:440}});
await p.setContent(`<body style="margin:0;background:transparent">${svg}</body>`);await p.waitForTimeout(400);await p.screenshot({path:__dirname+'/out/yuju_sit.png',omitBackground:true});await b.close()})();
