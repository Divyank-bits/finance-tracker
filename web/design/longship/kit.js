// made-up money, the menu and the panels, shared by the three designs
const Q=new URLSearchParams(location.search),OVER=Q.get('mode')=='over',WIDE=Q.get('size')=='computer',d=Q.get('d')||'C';
const D=OVER?{left:-4200,spent:74200,days:3,food:0,inn:85000,saved:10800,acc:[['HDFC',33100],['ICICI Card',20300],['SBI',14000],['UPI Lite',6800]]}:{left:49000,spent:21000,days:18,food:7,inn:85000,saved:64000,acc:[['HDFC',9400],['ICICI Card',5600],['SBI',4200],['UPI Lite',1800]]};
const rs=n=>'₹'+Math.abs(n).toLocaleString('en-IN');
const LATEST=[['Groceries','HDFC',-1240],['Metro card','UPI Lite',-500],['Salary','HDFC',85000],['Electricity bill','SBI',-2150]];
const latest=`<section class="latest"><h2>Latest entries</h2>${LATEST.map(([a,b,n])=>`<div><span>${a} <small>${b}</small></span><b class="${n>0?'in':''}">${n>0?'+':'−'}${rs(n)}</b></div>`).join('')}</section>`;
const panel=`<section class="panel"><h1>${OVER?'Over budget':'Left to spend'}</h1><div class="amt">${OVER?'−':''}${rs(D.left)}</div><p class="sp">Spent ${rs(D.spent)} of ₹70,000</p><p class="fd"><span>Food left <b>${D.food*10}%</b></span>${d=='B'?`<i>${'<u></u>'.repeat(10-D.food)}${'<u class="on"></u>'.repeat(D.food)}</i>`:''}<span>${D.days} days to go</span></p>${d=='C'&&WIDE?`<p class="fd"><span>Money in</span><b class="in">+${rs(D.inn)}</b></p>`:''}</section>`;
const accs=`<section class="accs">${[...D.acc,...(WIDE&&d!='C'?[['Money in',D.inn,'in'],['Saved',D.saved,'sv']]:[])].map(([a,n,c])=>`<div class="ac ${c||''}"><span>${a}</span><b>${rs(n)}</b></div>`).join('')}</section>`;
const ICON={Home:'M3 15.500c3 1.600 15 1.600 18 0-.6 3-2.600 5-5 5H8c-2.400 0-4.400-2-5-5zM12 15.500V3M6.500 5h11c-1 2.500-1 5 0 7.500h-11c1-2.500 1-5 0-7.500z',History:'M4 6l5-2 6 2 5-2v14l-5 2-6-2-5 2zM8 14c1-4 3 1 4-3s3-1 4-3',Add:'M12 5v14M5 12h14',Charts:'M4 20V4M4 20h16M8 16v-4M12 16V7M16 16v-6',Settings:'M12 8.500a3.500 3.500 0 1 0 0 7 3.500 3.500 0 0 0 0-7zM12 3v5.500M12 15.500V21M3 12h5.500M15.500 12H21M5.600 5.600l3.900 3.900M14.500 14.500l3.900 3.900M5.600 18.400l3.900-3.900M14.500 9.500l3.900-3.900'};
const nav=`<nav>${WIDE?'<em>Longship</em>':''}${Object.entries(ICON).map(([n,p])=>`<a class="${n=='Home'?'on':''} ${n=='Add'?'add':''}"><svg width="27" height="27" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.800" stroke-linejoin="round" stroke-linecap="round"><path d="${p}"/></svg><span>${n}</span></a>`).join('')}</nav>`;
const st=document.getElementById('stage'),m=st.querySelector('main');st.className=`d${d} ${WIDE?'wide':'phone'} ${OVER?'over':''}`;
if(!window.SCREENS){
m.innerHTML=`<img src="scene/${d}-${WIDE?'wide':'phone'}-${OVER?'over':'now'}.jpg">`+(d=='B'?`<div class="cloth">${panel}${accs}${WIDE?latest:''}</div>`:panel+accs+(d=='C'?`<div class="gold">Saved <b>${rs(D.saved)}</b></div>`:'')+(WIDE?latest:''));
st.insertAdjacentHTML(WIDE?'afterbegin':'beforeend',(WIDE?'':'<div class="peek">More below</div>')+nav);
// the sailcloth of design B: a hand-cut top edge
if(d=='B'){let s=7,r=()=>(s=s*16807%2147483647)/2147483647,w=WIDE?1080:390,p='',y=4;for(let x=0;x<=w;x+=WIDE?9:6){y+=(r()-.5)*2.6;y=Math.min(8,Math.max(1,y));p+=`${x}px ${y.toFixed(1)}px,`}m.querySelector('.cloth').style.clipPath=`polygon(${p}${w}px 100%,0 100%)`}
}
if(Q.get('check'))document.head.append(Object.assign(document.createElement('script'),{src:'check.js'}));
