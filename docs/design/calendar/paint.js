// 수채화 붓: 여러 겹의 비뚤어진 도형을 겹쳐 번짐을, 마지막에 물감 농도 얼룩을 만든다
let _s=7;const R=()=>{_s=(_s*16807)%2147483647;return _s/2147483647},G=()=>Math.sqrt(-2*Math.log(R()+1e-9))*Math.cos(6.283*R());
const W=1180,H=760,D=2;let c;
function rgba(h,a){const n=parseInt(h.slice(1),16);return `rgba(${n>>16},${n>>8&255},${n&255},${a})`}
function deform(p,k,v){for(;k--;){const q=[];for(let i=0;i<p.length;i++){const a=p[i],b=p[(i+1)%p.length],l=Math.hypot(a[0]-b[0],a[1]-b[1]);q.push(a,[(a[0]+b[0])/2+G()*l*v,(a[1]+b[1])/2+G()*l*v])}p=q}return p}
function poly(p){c.beginPath();p.forEach((q,i)=>i?c.lineTo(...q):c.moveTo(...q));c.closePath()}
function wash(x,y,rx,ry,col,o={}){const n=o.n||26,a=o.a||.035,v=o.v||.22;let b=[];for(let i=0;i<10;i++){const t=i/10*6.283;b.push([x+rx*Math.cos(t),y+ry*Math.sin(t)])}b=deform(b,2,v);
 c.fillStyle=rgba(col,a);for(let i=0;i<n;i++){poly(deform(b,3,v*.9));c.fill()}}
function grad(stops,x0=0,y0=0,x1=0,y1=H){const g=c.createLinearGradient(x0,y0,x1,y1);stops.forEach(([p,h,a])=>g.addColorStop(p,rgba(h,a)));c.fillStyle=g;c.fillRect(0,0,W,H)}
function ridge(y,amp,rough,col,a,depth,x0=0,x1=W){const n=9;let p=[];for(let i=0;i<=n;i++)p.push([x0+(x1-x0)*i/n,y-amp*R()]);for(let k=0;k<5;k++){const q=[];for(let i=0;i<p.length-1;i++){const l=p[i+1][0]-p[i][0];q.push(p[i],[(p[i][0]+p[i+1][0])/2,(p[i][1]+p[i+1][1])/2+G()*l*rough])}q.push(p[p.length-1]);p=q}
 c.save();c.beginPath();p.forEach((q,i)=>i?c.lineTo(...q):c.moveTo(...q));c.lineTo(x1,H+50);c.lineTo(x0,H+50);c.closePath();c.clip();
 const g=c.createLinearGradient(0,y-amp,0,y+depth);g.addColorStop(0,rgba(col,a));g.addColorStop(.45,rgba(col,a*.45));g.addColorStop(1,rgba(col,0));c.fillStyle=g;c.fillRect(x0,0,x1-x0,H);
 c.beginPath();p.forEach((q,i)=>i?c.lineTo(...q):c.moveTo(...q));c.strokeStyle=rgba(col,a*.8);c.lineWidth=5;c.filter='blur(2px)';c.stroke();c.restore();return p}
function paint(d,col,o={}){const P=new Path2D(d),a=o.a||.6;c.save();if(o.t)c.translate(o.t[0],o.t[1]);if(o.s)c.scale(o.sx||o.s,o.s);if(o.r)c.rotate(o.r);
 if(o.under!==0){c.fillStyle=rgba(o.under||'#FFFFFF',.97);c.fill(P)}c.save();c.clip(P);c.fillStyle=rgba(col,a*.62);c.fill(P);
 c.strokeStyle=rgba(o.edge||col,a);c.lineWidth=o.w||9;c.filter='blur(4px)';c.stroke(P);c.filter='none';c.restore();
 c.strokeStyle=rgba(o.edge||col,Math.min(1,a+.15));c.lineWidth=o.l||.9;c.stroke(P);c.restore()}
const el=(x,y,rx,ry=rx)=>`M${x-rx} ${y}a${rx} ${ry} 0 1 0 ${2*rx} 0a${rx} ${ry} 0 1 0 ${-2*rx} 0Z`;
function dot(x,y,r,col,a=1){c.fillStyle=rgba(col,a);c.beginPath();c.arc(x,y,r,0,7);c.fill()}
function line(d,col,w=1.4,a=.8,t){c.save();if(t){c.translate(t[0],t[1]);if(t[2])c.scale(t[2],Math.abs(t[2]))}c.strokeStyle=rgba(col,a);c.lineWidth=w;c.lineCap='round';c.stroke(new Path2D(d));c.restore()}
function star(x,y,r,col,a=.9){const k=.42;let d='';for(let i=0;i<10;i++){const t=i*Math.PI/5-Math.PI/2,q=i%2?r*k:r;d+=(i?'L':'M')+(x+q*Math.cos(t))+' '+(y+q*Math.sin(t))}paint(d+'Z',col,{a,w:3,under:0})}
function splat(x,y,col,n=12,s=40){for(let i=0;i<n;i++)dot(x+G()*s,y+G()*s,.6+R()*R()*4,col,.12+R()*.25)}
function cloud(x,y,s,col,a=.35){c.save();c.filter=`blur(${1.2*s}px)`;c.fillStyle='rgba(255,255,255,.93)';[[0,0,30],[26,-12,26],[52,-4,28],[-24,6,18],[76,6,18]].forEach(q=>{c.beginPath();c.arc(x+q[0]*s,y+q[1]*s,q[2]*s,0,7);c.fill()});c.fillRect(x-24*s,y,100*s,23*s);c.restore();
 wash(x+26*s,y+17*s,46*s,8*s,col,{n:14,a:a/14})}
// 물감 농도 얼룩 + 종이 결
function pigment(){const cv=c.canvas,w=cv.width,h=cv.height,im=c.getImageData(0,0,w,h),d=im.data;const N=256,g=new Float32Array(N*N).map(()=>R());
 const sm=t=>t*t*(3-2*t),ns=(x,y)=>{const i=x|0,j=y|0,u=sm(x-i),v=sm(y-j),f=(a,b)=>g[(b&255)*N+(a&255)];return (f(i,j)*(1-u)+f(i+1,j)*u)*(1-v)+(f(i,j+1)*(1-u)+f(i+1,j+1)*u)*v};
 for(let y=0,k=0;y<h;y++)for(let x=0;x<w;x++,k+=4){const lo=.62*ns(x/210,y/210)+.29*ns(x/80,y/80)+.09*ns(x/30,y/30),f=.9*lo+.1*ns(x/3,y/3);
  // 얼룩 가장자리를 진하게(물 자국)
  const e=Math.exp(-Math.pow((lo-.55)/.008,2))*.2;const m=.62+.76*f+e;for(let q=0;q<3;q++)d[k+q]=Math.max(0,255-(255-d[k+q])*m)}c.putImageData(im,0,0)}
function start(id){c=document.getElementById(id).getContext('2d',{willReadFrequently:true});c.scale(D,D);c.fillStyle='#fffefb';c.fillRect(0,0,W,H)}
function rabbit(x,y,s,col='#8E86B5',f=1){const t={t:[x,y],s,sx:s*f};
 paint('M-7 -32C-15 -50 -13 -64 -7 -64C-1 -64 0 -48 -1 -33Z',col,{...t,a:.22,edge:col});paint('M3 -33C4 -50 11 -62 16 -59C21 -56 15 -42 9 -31Z',col,{...t,a:.22});
 paint(el(3,-2,20,18),col,{...t,a:.25});paint(el(22,2,6,6),col,{...t,a:.2});paint(el(0,-24,16,13.5),col,{...t,a:.2});
 c.save();c.translate(x,y);c.scale(s*f,s);dot(-6,-25,1.9,'#3C3753');dot(6,-25,1.9,'#3C3753');dot(-10,-20,3,'#F2A7B5',.6);dot(10,-20,3,'#F2A7B5',.6);c.restore();line('M-1.5 -21Q0 -19.5 1.5 -21',"#3C3753",1.2,.9,[x,y,s*f])}
