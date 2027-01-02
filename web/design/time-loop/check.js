// contrast of every visible text against the nearest solid colour behind it; also text that is cut, covered or wider than the screen
setTimeout(()=>{const px=c=>(c.match(/[\d.]+/g)||[0,0,0,0]).map(Number),L=([r,g,b])=>{const f=v=>(v/=255)<=.04045?v/12.92:((v+.055)/1.055)**2.4;return .2126*f(r)+.7152*f(g)+.0722*f(b)},out=[],bad=[];
 const main=document.querySelector('main'),M=main.getBoundingClientRect(),w=document.createTreeWalker(document.querySelector('#stage'),4);
 while(w.nextNode()){const t=w.currentNode,e=t.parentElement;if(!t.data.trim()||e.closest('style,script,svg')||getComputedStyle(e).visibility=='hidden'||getComputedStyle(e).display=='none')continue;const s=t.data.trim().slice(0,22);
  const r=document.createRange();r.selectNodeContents(t);const B=r.getBoundingClientRect(),inM=main.contains(e);if(!B.width)continue;
  const chip=e.closest('.chips');if(inM&&B.top<M.bottom-2&&!chip&&(B.right>M.right+.5||B.left<M.left-.5))bad.push('OUTSIDE '+s);
  const p=e.closest('.entry span,.field,.chip,.btn,button,.tag,.badge,.title,.enamel,.hint,.sheet,.panel,.toast,td,th');if(p&&!chip){const q=p.getBoundingClientRect();if(B.right>q.right+.6||B.left<q.left-.6||B.top<q.top-3||B.bottom>q.bottom+4)bad.push('SPILLS '+s)}
  const X=(B.left+B.right)/2,Y=(B.top+B.bottom)/2;if(X>0&&X<innerWidth&&Y>0&&Y<Math.min(innerHeight,inM?M.bottom:9e9)-1){const h=document.elementFromPoint(X,Y);if(h&&h!=e&&!e.contains(h)&&!h.contains(e))bad.push('COVERED '+s+' by '+(h.className||h.tagName))}
  if(e.closest('.gear'))continue;let b=e,bg;while(b){const c=px(getComputedStyle(b).backgroundColor);if(c.length<4||c[3]>.9){bg=c;break}b=b.parentElement}
  const a=L(px(getComputedStyle(e).color)),d=L(bg||[0,0,0]);out.push([+((Math.max(a,d)+.05)/(Math.min(a,d)+.05)).toFixed(1),parseFloat(getComputedStyle(e).fontSize),s])}
 out.sort((a,b)=>a[0]-b[0]);const over=main.scrollWidth>main.clientWidth+1,sm=out.reduce((a,b)=>b[1]<a[1]?b:a);
 const low=[...document.querySelectorAll('main .btn, main p, main .toast')].map(e=>e.getBoundingClientRect().bottom).reduce((a,b)=>Math.max(a,b),0);
 document.body.innerHTML='<pre id=r>'+out.length+' texts, lowest '+out.slice(0,3).map(o=>o[0]+' '+o[2]).join(', ')+' | smallest '+sm[1]+'px '+sm[2]+' | ends at '+Math.round(low)+(over?' WIDER THAN SCREEN '+main.scrollWidth:'')+' | '+(bad.join('; ')||'ok')+'</pre>'},1500);
