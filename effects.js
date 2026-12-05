/* Мягкие эффекты: нежные лепестки (кнопка ✿ в шапке включает и выключает) и лёгкая волна на кнопках.
   По умолчанию лепестки выключены. Настройка запоминается. */
(()=>{
const reduce=matchMedia('(prefers-reduced-motion:reduce)').matches;
try{if(localStorage.getItem('sky')!=='1')document.body.classList.add('nosky')}catch(e){document.body.classList.add('nosky')}
const cv=document.createElement('canvas');cv.id='fx';cv.setAttribute('aria-hidden','true');document.body.appendChild(cv);
const c=cv.getContext('2d'),D=Math.min(devicePixelRatio||1,2);let W,H;
const rs=()=>{W=innerWidth;H=innerHeight;cv.width=W*D;cv.height=H*D;c.setTransform(D,0,0,D,0,0)};rs();addEventListener('resize',rs);
const dark=()=>{const t=document.documentElement.dataset.theme;return t?t==='dark':matchMedia('(prefers-color-scheme:dark)').matches};
const COL={l:['#F6C7D3','#FAD9E1','#F1B3C4'],d:['#D9A6B3','#E8C3CC','#C28A98']};
const P=[];
const mk=top=>({x:Math.random()*W,y:top?-20:Math.random()*H,s:5+Math.random()*6,r:Math.random()*6.28,vr:(Math.random()-.5)*.02,vy:.25+Math.random()*.45,ph:Math.random()*6.28,sw:.25+Math.random()*.5,c:Math.random()*3|0});
for(let i=0;i<16;i++)P.push(mk(false));
const petal=(p,col)=>{c.save();c.translate(p.x,p.y);c.rotate(p.r);c.scale(1,.7+.3*Math.sin(p.ph*2));c.fillStyle=col;c.globalAlpha=.55;c.beginPath();c.moveTo(0,0);c.bezierCurveTo(p.s*.6,-p.s*.7,p.s*1.1,p.s*.2,0,p.s);c.bezierCurveTo(-p.s*1.1,p.s*.2,-p.s*.6,-p.s*.7,0,0);c.fill();c.restore()};
let last=0;
const tick=t=>{requestAnimationFrame(tick);if(document.hidden)return;c.clearRect(0,0,W,H);if(reduce||document.body.classList.contains('nosky'))return;
 const dt=Math.min(2,(t-last)/16.7||1);last=t;const C=COL[dark()?'d':'l'];
 for(const p of P){p.ph+=.012*dt;p.x+=(Math.sin(p.ph)*p.sw+.15)*dt;p.y+=p.vy*dt;p.r+=p.vr*dt;if(p.y>H+20||p.x>W+30||p.x<-40)Object.assign(p,mk(true));petal(p,C[p.c])}};
requestAnimationFrame(tick);
addEventListener('pointerdown',e=>{
 const b=e.target.closest&&e.target.closest('.bt,.tabs button');
 if(b&&!reduce){const r=b.getBoundingClientRect(),d=Math.max(r.width,r.height)*2,w=document.createElement('span');w.className='rp';w.style.cssText=`width:${d}px;height:${d}px;left:${e.clientX-r.left-d/2}px;top:${e.clientY-r.top-d/2}px`;b.appendChild(w);setTimeout(()=>w.remove(),650)}});
})();
