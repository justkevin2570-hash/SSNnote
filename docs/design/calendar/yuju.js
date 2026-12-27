// 수채화풍 유주. 발밑이 (0,0), 키 약 150. at(x,y,s,()=>yuju2())
const Yk='#4A3A33';
function yjEye(x,y,r=3.5){c.fillStyle=Yk;c.beginPath();c.ellipse(x,y,r*.92,r*1.08,0,0,7);c.fill();dot(x-r*.3,y-r*.38,r*.34,'#FFFFFF',.95)}
function yjLeaf(x,y,s,r){at(x,y,s,()=>{paint('M0 0C6 -15 30 -20 47 -4C55 6 57 18 54 28C38 27 10 22 0 0Z','#86B25F',{a:.62,edge:'#5E8C46',w:9});line('M3 0Q30 2 51 24M18 3Q20 -4 26 -9M30 9Q35 3 41 1','#5E8C46',1.2,.5)},1,r)}
function yjHead(y,o={}){ // 유자 얼굴: 가운데 (0,y)
 const Y=q=>y+q;
 paint(`M0 ${Y(-39)}C27 ${Y(-42)} 48 ${Y(-22)} 47 ${Y(2)}C46 ${Y(27)} 24 ${Y(38)} 0 ${Y(37)}C-24 ${Y(38)} -46 ${Y(27)} -47 ${Y(2)}C-48 ${Y(-22)} -27 ${Y(-42)} 0 ${Y(-39)}Z`,'#F6C341',{a:.84,edge:'#E59A2B',w:16,under:'#FFF9E6'});
 c.save();c.filter='blur(5px)';dot(-22,Y(-20),11,'#FFFBE2',.75);c.fillStyle='rgba(232,146,52,.20)';c.beginPath();c.ellipse(10,Y(27),32,9,0,0,7);c.fill();c.restore();
 [[-31,-9,1.5],[-26,-15,1.2],[-34,-2,1.1],[32,17,1.4],[27,23,1.2],[36,9,1.1],[-27,24,1.2],[-21,29,1],[6,-30,1],[36,-8,1.1]].forEach(q=>dot(q[0],Y(q[1]),q[2],'#DE9430',.5));
 if(!o.noleaf){yjLeaf(1,Y(-36),.92,.1);line(`M0 ${Y(-34)}Q-2 ${Y(-42)} 2 ${Y(-48)}`,'#7E9A52',5,.9)}
 c.save();c.filter='blur(1.6px)';c.fillStyle='rgba(240,128,122,.55)';[-27,27].forEach(x=>{c.beginPath();c.ellipse(x,Y(11),8,5,0,0,7);c.fill()});c.restore();
 if(o.happy){line(`M-21 ${Y(3)}Q-16.5 ${Y(-3)} -12 ${Y(3)}M12 ${Y(3)}Q16.5 ${Y(-3)} 21 ${Y(3)}`,Yk,2.3,.92)}else{yjEye(-16,Y(1));yjEye(16,Y(1))}
 c.fillStyle=rgba(Yk,.9);c.beginPath();c.ellipse(0,Y(5.5),2.2,1.5,0,0,7);c.fill();
 paint(`M-8 ${Y(10)}Q0 ${Y(13)} 8 ${Y(10)}C7 ${Y(20)} -7 ${Y(20)} -8 ${Y(10)}Z`,'#D9665C',{a:.75,edge:'#8E4438',w:3});line(`M-9 ${Y(9.5)}Q-4.5 ${Y(13)} 0 ${Y(9.5)}Q4.5 ${Y(13)} 9 ${Y(9.5)}`,Yk,1.5,.85)}
const SUIT='#C9A98F',SK={a:.2,edge:'#B08C74',w:10};
function yjBadge(y){paint(el(-10,y,10.5),'#8DBFDD',{a:.5,edge:'#DDA63C',w:4,l:1.6});c.save();c.fillStyle=Yk;c.globalAlpha=.85;c.font='700 6.6px Jua';c.textAlign='center';c.fillText('YUJU',-10,y+2.6);c.restore();
 paint(el(13,y-2,7.5),'#5A78B8',{a:.78,edge:'#40598F',w:3});at(13,y-2,1,()=>{paint('M0 -5C3 -2 3 2 1.6 4H-1.6C-3 2 -3 -2 0 -5Z','#FFFFFF',{a:.1,w:1,l:.3});dot(0,-1,.9,'#5A78B8');line('M0 4.6V6','#F0A04B',1.5,.95)},1,.6)}
// 2번: 우주복 유주를 붓으로 새로
function yuju2(){
 paint('M-27 -52C-42 -46 -49 -33 -47 -23C-43 -16 -35 -18 -33 -25L-24 -38Z',SUIT,SK);paint('M27 -52C42 -46 49 -33 47 -23C43 -16 35 -18 33 -25L24 -38Z',SUIT,SK);
 line('M-46 -31Q-39 -27 -33 -29M46 -31Q39 -27 33 -29','#EFA63F',4.5,.8);
 paint('M-24 -14H-3V-3Q-3 1 -13 1Q-25 1 -24 -5Z',SUIT,SK);paint('M24 -14H3V-3Q3 1 13 1Q25 1 24 -5Z',SUIT,SK);
 paint('M-25 -58C-34 -40 -34 -20 -26 -12Q-13 -8 0 -13Q13 -8 26 -12C34 -20 34 -40 25 -58Z',SUIT,{...SK,w:14});
 line('M-24 -10Q-13 -6 -3 -10M24 -10Q13 -6 3 -10','#EFA63F',4.5,.8);yjBadge(-31);
 yjHead(-97);
 // 유리 헬멧: 옅은 물빛 고리와 반사
 const O=el(2,-102,56,51);c.save();c.clip(new Path2D(O));c.strokeStyle=rgba('#8FB9DC',.55);c.lineWidth=17;c.filter='blur(5px)';c.stroke(new Path2D(O));c.restore();line(O,'#7FA6CC',1.4,.65);
 line('M-42 -119Q-37 -133 -24 -142','#FFFFFF',5,.95);dot(-45,-110,2.7,'#FFFFFF',.95);line('M50 -84Q47 -75 41 -69','#FFFFFF',3,.8);
 paint('M-31 -61Q0 -48 31 -61L33 -53Q0 -39 -33 -53Z','#EE9349',{a:.68,edge:'#CF6F2B',w:5})}
// 3번: 헬멧을 벗고 유자밭에 앉은 유주 (목도리 · 품에 안은 유자)
function yuju3(){
 // 옆에 벗어 둔 헬멧
 at(-64,-9,1,()=>{const O='M-20 -5C-25 -40 25 -40 20 -5Z';paint(O,'#9CC3E2',{a:.32,edge:'#7FA6CC',w:8});line('M-12 -17Q-10 -25 -3 -28','#FFFFFF',3.5,.95);paint('M-23 -7Q0 1 23 -7L22 0Q0 7 -22 0Z','#EE9349',{a:.68,edge:'#CF6F2B',w:4})});
 paint('M-27 -54C-39 -34 -38 -12 -28 -3Q0 4 28 -3C38 -12 39 -34 27 -54Z',SUIT,{...SK,w:14});
 at(-23,-3,1,()=>{paint(el(0,0,16,11),SUIT,SK);paint(el(-2,0,8.5,6.5),'#E9C3A4',{a:.35,w:4,l:.4})},1,-.2);at(23,-3,1,()=>{paint(el(0,0,16,11),SUIT,SK);paint(el(2,0,8.5,6.5),'#E9C3A4',{a:.35,w:4,l:.4})},1,.2);
 // 품에 안은 유자
 paint(el(0,-23,13,12),'#F4B92F',{a:.78,edge:'#DE8F1E',w:6});dot(-4.5,-28,2.4,'#FFF4C4',.9);paint('M1 -34C5 -41 13 -41 17 -38C14 -32 7 -31 1 -34Z','#7FA653',{a:.7,w:4});
 paint('M-32 -44C-41 -28 -26 -15 -11 -19C-7 -22 -10 -28 -15 -28C-20 -29 -22 -34 -22 -40Z',SUIT,SK);paint('M32 -44C41 -28 26 -15 11 -19C7 -22 10 -28 15 -28C20 -29 22 -34 22 -40Z',SUIT,SK);
 line('M-19 -28Q-20 -22 -17 -18M19 -28Q20 -22 17 -18','#EFA63F',4,.8);
 yjHead(-90,{happy:1});
 // 목도리
 paint('M-33 -62Q0 -44 33 -62L36 -51Q0 -33 -36 -51Z','#E98A5B',{a:.7,edge:'#C9643A',w:6});paint('M17 -48L31 -20L20 -16L9 -44Z','#E98A5B',{a:.72,edge:'#C9643A',w:5});line('M20 -30L27 -33M22 -24L30 -27','#FFF1DC',1.8,.75)}
