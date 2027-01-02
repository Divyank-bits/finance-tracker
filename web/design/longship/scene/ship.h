// Our own longship: hull lines, clinker planks, curled posts, sail, shields, oars. x forward, y port, z up; water at z=0.
static float shSailYaw=0,shBelly=1.9f,shTorn=0,shOarPhase=0;static int shOars=1,shSail=1,shMast=1,shShields=1,shDeckOnly=0,shNN=12,shTwin=0,shStay=1;static float shThick=1;
static V bez(V a,V b,V c,V d,float t){float s=1-t;return add(add(mul(a,s*s*s),mul(b,3*s*s*t)),add(mul(c,3*s*t*t),mul(d,t*t*t)));}
#define NK 400
static V kp[NK+1];static float stemEndA; // half a keel line, by arc length
static void keelInit(void){V q[2001];float L[2001];for(int i=0;i<=2000;i++){float t=i/1000.f;q[i]=t<1?bez(v(0,0,-.95),v(4.2,0,-.95),v(6.6,0,-.90),v(8.3,0,-.58),t):bez(v(8.3,0,-.58),v(10.3,0,-.20),v(11.25,0,1.15),v(11.75,0,3.05),t-1);L[i]=i?L[i-1]+len(sub(q[i],q[i-1])):0;}int k=0;for(int i=0;i<=NK;i++){float w=L[2000]*i/NK;while(k<1999&&L[k+1]<w)k++;kp[i]=mix(q[k],q[k+1],cl((w-L[k])/(L[k+1]-L[k]+1e-9f),0,1));}stemEndA=atan2f(3.05f-1.15f,.5f);}
I V keel(float u){float a=fabsf(u)*NK;int i=cl(a,0,NK-1);V p=mix(kp[i],kp[i+1],a-i);if(u<0)p.x=-p.x;return p;}
I V sheer(float u){float a=fabsf(u);V p=v(u*11.75f,2.62f*powf(1-powf(a,2.35f),1.06f),1.02f+2.03f*powf(a,2.9f));return p;}
// the skin: u -1..1 along, t 0..1 keel to rail (port side)
static V skin(float u,float t){V k=keel(u),s=sheer(u);float a=fabsf(u),e=ss(.35,1.0,a);float y=mx(powf(t,.74f),powf(t,1.0f),e),z=mx(powf(t,1.95f),powf(t,1.05f),e);return v(mx(k.x,s.x,mx(t,powf(t,.8f),e)),s.y*y,mx(k.z,s.z,z));}
static V skinN(float u,float t){V a=sub(skin(cl(u+.004f,-1,1),t),skin(cl(u-.004f,-1,1),t)),b=sub(skin(u,cl(t+.01f,0,1)),skin(u,cl(t-.01f,0,1)));V n=nrm(cross(b,a));if(n.y<0)n=mul(n,-1);return n;}
static float skinT(float u,float z){float a=0,b=1;for(int i=0;i<22;i++){float m=(a+b)/2;if(skin(u,m).z<z)a=m;else b=m;}return a;}
static float stemRad(float x){return 1.0f-.52f*ss(.25,1.0,x);}
static V sailP(float a,float b){ // a -1..1 across, b 0..1 from the yard down
 float hw=mx(5.15f,5.55f,b),z=mx(10.55f,2.75f,b);float f=powf(fmaxf(0,1-a*a),.62f);float g=sinf(PI*powf(b,.80f)*.90f)*1.0f+.10f*b;float x=shBelly*f*g;
 float along=(1-powf(fabsf(a),2.0f));z+=.55f*b*b*b*along; // the foot arches up
 float seams=a*5;x+=.055f*fabsf(sinf(seams*PI))*(.4f+.6f*b)*f; // cloth between its seams
 x+=.13f*expf(-b*5.5f)*(cosf(a*PI*10)-.6f); // gathers under the yard
 float c0=atan2f((1-b)*7.8f,(1-a)*5.2f),c1=atan2f((1-b)*7.8f,(1+a)*5.2f),r0=hypotf((1-b)*7.8f,(1-a)*5.2f),r1=hypotf((1-b)*7.8f,(1+a)*5.2f); // pull lines from the two lower corners
 x+=.085f*(sinf(c0*19)*expf(-r0*.34f)*cl(r0,0,1)+sinf(c1*17+1)*expf(-r1*.34f)*cl(r1,0,1));
 x+=.16f*(fbm(a*2.2f+b*1.3f+5,b*1.1f-a*.6f,301,3)-.5f)*f;
 return v(x,a*hw*(1-.035f*shBelly*g*.5f),z);}
static void lash(V a,float r){(void)a;(void)r;}
static void shield(V c,V n,float r,float id){V up=v(0,0,1),s=nrm(cross(up,n)),d=cross(n,s);V sa=gA,sb=gB,sc=gC,so=gO;V A=gd(s),B=gd(d),C=gd(n),O=gp(c);gA=A;gB=B;gC=C;gO=O;
 float pf[][2]={{r,-.02},{r,.02},{r*.985f,.035},{r*.93f,.035},{r*.92f,.022},{r*.8f,.05},{r*.6f,.075},{r*.4f,.092},{r*.26f,.10}};lathe(pf,9,40,SHIELD,id);float bo[][2]={{r*.29f,.10},{r*.27f,.115},{r*.20f,.12},{r*.19f,.15},{r*.15f,.185},{r*.08f,.205},{0.001,.21}};lathe(bo,7,24,IRON,id);gA=sa;gB=sb;gC=sc;gO=so;}
static void blob(V o,float a,float b,float c,float yaw,float pw,int m,float id,float lump);
static void ship(void){keelInit();int n=shNN,NU=220;
 // clinker planks, both sides, each laps over the one below
 for(int sd=-1;sd<2;sd+=2)for(int i=0;i<n;i++){V*P=malloc((NU+1)*8*sizeof(V));float*U=malloc((NU+1)*8*4),*W=malloc((NU+1)*8*4);for(int a=0;a<=NU;a++){float u=-1+2.f*a/NU;u=u<0?-powf(-u,.9f):powf(u,.9f);for(int j=0;j<8;j++){float f=j<2?0:(j-1)/6.f,t=(i+f*1.0f)/n;V p=skin(u,t),q=skinN(u,cl(t,.02f,1));float taper=1-.75f*ss(.8,1,fabsf(u));float off=(j==0?0:.062f*(1-f)+.004f)*taper;p=add(p,mul(q,off));p.y*=sd;P[a*8+j]=p;U[a*8+j]=u*13+i*3.7f+(sd>0?40:0);W[a*8+j]=j==0?-.02f:f;}}sheet(P,NU,7,HULL,i+(sd>0?.5f:0),U,W,0);free(P);free(U);free(W);}
 // rail
 for(int sd=-1;sd<2;sd+=2){V p[161];for(int i=0;i<161;i++){float u=-.992f+1.984f*i/160;p[i]=sheer(u);p[i].y*=sd;p[i].z+=.02f;}sweep(p,161,v(0,0,1),0,.085,.06,4,12,STEM,7+sd);}
 // the two posts: keel line, then a neck that bends and curls like a fern
 for(int e=-1;e<2;e+=2){V p[700];int m=0;for(int i=110;i<NK;i+=2)p[m++]=v(kp[i].x+.05f,0,kp[i].z-.06f);V c=v(kp[NK].x+.05f,0,kp[NK].z-.04f);float A=stemEndA,ds=.028f;
  float La=2.15f,Lc=5.0f;if(shTwin){La=1.75f;Lc=0;}int N=(La+Lc)/ds;for(int i=0;i<N;i++){p[m++]=c;float s=i*ds;float k; if(shTwin)k=(PI/2-stemEndA)/La;else if(s<La)k=mx(.02f,.34f,ss(0,1,s/La)); else{float q=(s-La)/Lc;k=-mx(-.34f,6.2f,powf(q,1.25f))*ss(-.05f,.22f,q)+.34f*(1-ss(0,.22f,q));}A+=k*ds;c.x+=cosf(A)*ds;c.z+=sinf(A)*ds;}
  for(int i=0;i<m;i++)p[i].x*=e;if(shTwin){float pr(float x){return 1-.18f*ss(.3,1,x);}sweep(p,m,v(0,1,0),pr,.20,.17,5,20,STEM,20+e);
   // seen from the deck: the post opens into two fern curls
   V top=p[m-1];for(int sd=-1;sd<2;sd+=2){V q[240];V c=add(top,v(0,sd*.05f,-.25f));float A=PI/2-.02f;float Lq=5.0f;for(int i=0;i<240;i++){q[i]=c;float t=i/239.f;float k=mx(.06f,5.9f,powf(t,1.35f));A-=k*Lq/239;c.y+=sd*cosf(A)*Lq/239;c.z+=sinf(A)*Lq/239;}float fr_(float x){return 1-.60f*ss(0,1,x);}sweep(q,240,v(1,0,0),fr_,.15,.17,4,18,STEM,60+sd);blob(q[239],.10,.085,.085,0,1,BRONZE,1,0);}
  }else sweep(p,m,v(0,1,0),stemRad,.20,.115,5,20,STEM,20+e);V*q=&p[m-1];V cc=*q;put(add(gO,gd(cc)),0,0,0);float bs[][2]={{.15,-.13},{.15,-.1},{.11,-.13},{.11,.13},{.15,.1},{.15,.13},{.001,.14}};(void)bs;unput();
 }
 // keel
 {V p[81];for(int i=0;i<81;i++){float u=-.8f+1.6f*i/80;p[i]=keel(u);p[i].z-=.10f;}sweep(p,81,v(0,1,0),0,.13,.09,6,12,STEM,3);}
 // deck and ribs
 {float zd=.02f;int nb=100;V*P=malloc(sizeof(V)*(nb+1)*25);float*U=malloc((nb+1)*100),*W=malloc((nb+1)*100);for(int i=0;i<=nb;i++){float u=-.84f+1.68f*i/nb;float t=skinT(u,zd+.35f*powf(fabsf(u)/.84f,5));V s=skin(u,t);for(int j=0;j<25;j++){float y=-1+j/12.f;P[i*25+j]=v(s.x,y*(s.y-.02f),s.z);U[i*25+j]=s.x;W[i*25+j]=y*(s.y);}}sheet(P,nb,24,DECK,0,U,W,0);free(P);free(U);free(W);
  for(int sd=-1;sd<2;sd+=2)for(int i=0;i<21;i++){float u=-.80f+1.6f*i/20;V p[14];float t0=skinT(u,zd-.05f);for(int j=0;j<14;j++){float t=mx(t0,.985f,j/13.f);V q=skinN(u,t);p[j]=add(skin(u,t),mul(q,-.06f));p[j].y*=sd;}sweep(p,14,v(1,0,0),0,.055,.065,4,10,STEM,30+i);}
 }
 if(shShields)for(int sd=-1;sd<2;sd+=2)for(int i=0;i<16;i++){float u=-.60f+1.2f*i/15;V p=sheer(u),q=skinN(u,.97);q.z*=.35f;q=nrm(q);p=add(p,mul(q,.10f));p.z-=.16f;p.y*=sd;q.y*=sd;q=nrm(add(q,v(.09,0,0)));shield(p,q,.53f,(i*7+(sd>0)*3)%11+4*((i*5+(sd>0))%3));}
 if(shOars)for(int sd=-1;sd<2;sd+=2)for(int i=0;i<13;i++){float u=-.53f+1.06f*i/12;V p=skin(u,skinT(u,.52f));p.y*=sd;float rk=-.24f+.05f*(h3(i,sd,5)-.5f)+shOarPhase;V b=v(p.x+rk*3.8f,p.y+sd*3.75f,-.18f+.05f*h3(i,sd,6));V a=add(p,mul(sub(p,b),.24f));rod(a,mix(p,b,.80f),.042,.036,10,OARM,i+sd*20);V d=sub(b,p);V q[12];for(int j=0;j<12;j++)q[j]=mix(mix(p,b,.78f),add(b,mul(d,.05f)),j/11.f);float bl(float x){return .30f+.7f*ss(0,.45,x)*(1-.25f*ss(.85,1,x));}sweep(q,12,v(0,0,1),bl,.115,.022,3,12,OARM,i+sd*20+.3f);}
 // steering oar
 {V a=v(-8.9,-1.72,2.35),b=v(-9.5,-1.95,-.9);rod(a,b,.065,.06,12,OARM,77);V q[10];for(int j=0;j<10;j++)q[j]=mix(mix(a,b,.55f),mix(a,b,1.05f),j/9.f);float bl(float x){return .2f+.8f*ss(0,.6,x);}sweep(q,10,v(0,1,0),bl,.03,.30,3,14,OARM,78);}
 if(shMast){rod(v(.3,0,-.2),v(.3,0,11.7),.17,.09,18,SPAR,1);{V p[5]={{1.5,0,.08},{.9,0,.17},{.3,0,.24},{-.4,0,.17},{-1.1,0,.08}};sweep(p,5,v(0,0,1),0,.30,.16,3,14,STEM,55);}
  float cy=cosf(shSailYaw),sy=sinf(shSailYaw);V mo=v(.3,0,0);
  #define SY(p) v(mo.x+(p).x*cy-(p).y*sy,(p).x*sy+(p).y*cy,(p).z)
  V ya=SY(v(.18,-5.5,10.72)),yb=SY(v(.18,5.5,10.72)),ym=SY(v(.18,0,10.80));{V p[21];for(int i=0;i<21;i++){float t=i/20.f;p[i]=mix(ya,yb,t);p[i].z+=.16f*4*t*(1-t)-.05f;}float yr(float x){return .55f+.45f*sinf(PI*x);}sweep(p,21,v(0,0,1),yr,.115,.115,2,14,SPAR,2);}(void)ym;
  if(shSail){int na=240,nb=170;V*P=malloc(sizeof(V)*(na+1)*(nb+1));for(int i=0;i<=na;i++)for(int j=0;j<=nb;j++){V p=sailP(-1+2.f*i/na,(float)j/nb);p.x+=.18f;P[i*(nb+1)+j]=SY(p);}int n0=nt;sheet(P,na,nb,SAIL,0,0,0,0);if(shTorn>0){int k=n0;for(int i=n0;i<nt;i++){float u=ts[i].u[0],w=ts[i].w[0];float e=fbm(u*26,w*3.2f,811,4),g=fbm(u*6+3,w*5,815,3);int cut=(1-w)<shTorn*(.02f+.42f*powf(e,2.2f))||g+.10f*w>1.02f-.27f*shTorn;if(!cut)ts[k++]=ts[i];}nt=k;}
   // edge rope, lashings
   V e[101];for(int k=0;k<3;k++){for(int i=0;i<101;i++){float t=i/100.f;V p=k==0?sailP(-1,t):k==1?sailP(1,t):sailP(-1+2*t,1);p.x+=.19f;e[i]=SY(p);}if(!(shTorn>0&&k==2))sweep(e,101,v(.3,.9,.2),0,.035,.035,2,6,ROPE,0);}
   for(int i=0;i<21;i++){float a=-1+i*.1f;V p=sailP(a,0);p.x+=.18f;V q=SY(p);V r=mix(ya,yb,i/20.f);r.z+=.16f*4*(i/20.f)*(1-i/20.f)-.05f;V c[9];for(int j=0;j<9;j++){float w=2*PI*j/8;c[j]=add(r,v(.135f*cosf(w)*cy,.135f*cosf(w)*sy,.02f+.16f*sinf(w)-.02f));}sweep(c,9,SY(v(0,1,0)),0,.016,.016,2,5,ROPE,0);(void)q;}free(P);
   V c0=sailP(-1,1),c1=sailP(1,1);c0.x+=.18f;c1.x+=.18f;rope(SY(c0),v(-4.6,-sheer(-.39).y,1.2),.15,.022);rope(SY(c1),v(-4.6,sheer(-.39).y,1.2),.15,.022);}
  if(shStay){rope(ya,v(-7.6,-1.5,1.9),.35,.016);rope(yb,v(-7.6,1.5,1.9),.35,.016);
  rope(v(.35,0,11.4),v(10.6,0,2.7),.12,.022);rope(v(.25,0,11.4),v(-10.4,0,2.6),.15,.022);
  for(int sd=-1;sd<2;sd+=2)for(int i=0;i<4;i++){float u=-.14f-.055f*i;V s=sheer(u);s.y*=sd;rope(v(.25,0,11.1-.12f*i),s,.03,.018);}}
  // streamer
  {int na=60;V P[61*5];for(int i=0;i<=na;i++)for(int j=0;j<5;j++){float t=(float)i/na;float w=.34f*(1-.82f*t);float x=t*3.6f;V p=v(.3f+x*cosf(.25f),.0f+x*sinf(.25f)+.22f*t*sinf(t*9),11.62f-.25f*t*t+.13f*sinf(t*8+1)*t-(j/4.f)*w);P[i*5+j]=p;}sheet(P,na,4,PENN,0,0,0,0);}
 }
}
// things on deck
static void barrel(V o,float r,float h,int kind,float id){put(o,id*2.1f,0,0);float pf[14][2];for(int i=0;i<12;i++){float t=i/11.f;pf[i][0]=r*(.80f+.20f*sinf(PI*(.08f+.84f*t))*1.0f);pf[i][1]=h*t;}pf[12][0]=pf[11][0]-.035f;pf[12][1]=h;pf[13][0]=pf[12][0];pf[13][1]=h-(kind?.05f:h*.9f);lathe(pf,14,48,BARREL,id);float hp[]={.05f,.20f,.74f,.93f};for(int i=0;i<4;i++){float t=hp[i],R0=r*(.80f+.20f*sinf(PI*(.08f+.84f*t)))+.008f;float q[4][2]={{R0-.01f,h*t-.028f},{R0+.006f,h*t-.026f},{R0+.006f,h*t+.026f},{R0-.01f,h*t+.028f}};lathe(q,4,48,IRON,id);}
 if(kind){float c[][2]={{pf[13][0],h-.05f},{pf[13][0]*.5f,h-.048f},{.001,h-.047f}};if(kind==2)for(int i=0;i<3;i++)c[i][1]+=i*.03f;lathe(c,3,40,kind>=2?GRAIN:LID,id);}else{float c[][2]={{pf[13][0],h*.1f},{.001,h*.1f}};lathe(c,2,40,LID,id);}unput();V ob=o;if(kind==3||kind==4){float R1=pf[13][0]-.02f;int q=0;float br=kind==3?.068f:.105f;for(int ly=0;ly<2;ly++)for(float ry=-R1;ry<=R1;ry+=br*1.75f)for(float rx=-R1;rx<=R1;rx+=br*1.95f){float X=rx+(h3(q,ly,id)-.5f)*br*.6f+ly*br,Y=ry+(h3(q,ly+5,id)-.5f)*br*.5f;q++;if(hypotf(X,Y)>R1-br*.75f-ly*.07f)continue;float z=h-.055f+ly*br*1.05f+.02f*h3(q,3,id);if(kind==3)blob(add(ob,v(X,Y,z)),br,br,br*.92f,q,.96,APPLE,q+h3(q,9,id),.10);else blob(add(ob,v(X,Y,z)),br*1.15f,br*.95f,br*.62f,q*1.3f,.92,BREAD,q,.22);}}}
static void blob(V o,float a,float b,float c,float yaw,float pw,int m,float id,float lump){put(o,yaw,0,0);int nu=36,nv=48;V*P=malloc(sizeof(V)*(nu+1)*(nv+1));for(int i=0;i<=nu;i++)for(int j=0;j<=nv;j++){float t=PI*(i/(float)nu-.5f),q=2*PI*(j%nv)/nv;float ct=powf(fabsf(cosf(t)),pw),st=copysignf(powf(fabsf(sinf(t)),pw),sinf(t));float cq=copysignf(powf(fabsf(cosf(q)),pw),cosf(q)),sq=copysignf(powf(fabsf(sinf(q)),pw),sinf(q));float k=1+lump*(fbm(cosf(q)*1.5f+id*3+st,sinf(q)*1.5f+st*1.7f,61,3)-.5f);P[i*(nv+1)+j]=v(a*ct*cq*k,b*ct*sq*k,c*st*k);}sheet(P,nu,nv,m,id,0,0,1);free(P);unput();}
static void sackUp(V o,float s,float yaw,float id){blob(add(o,v(0,0,.36f*s)),.33f*s,.29f*s,.38f*s,yaw,.72,SACK,id,.28);put(add(o,v(0,0,.70f*s)),yaw,.12f,.1f);float q[][2]={{.11f*s,-.03f},{.065f*s,.05f*s},{.07f*s,.08f*s},{.12f*s,.15f*s},{.13f*s,.20f*s},{.09f*s,.21f*s},{.001,.16f*s}};lathe(q,7,24,SACK,id);float k[][2]={{.05f*s,.045f*s},{.088f*s,.05f*s},{.088f*s,.08f*s},{.05f*s,.085f*s}};lathe(k,4,20,ROPE,id);unput();}
static void sackDown(V o,float s,float yaw,float id){blob(add(o,v(0,0,.17f*s)),.48f*s,.30f*s,.185f*s,yaw,.62,SACK,id,.25);}
static void chest(V o,float a,float b,float h,float yaw,float id,int open){ // a half-width (y side faces -x), b half-depth
 put(add(o,v(0,0,h*.5f)),yaw,0,0);box(b,a,h*.5f,CHEST,id);unput();
 int n=16,k=12;for(int pass=0;pass<4;pass++){put(add(o,v(0,0,h)),yaw,0,0);float y0=pass?(pass==1?-a*.72f:pass==2?a*.72f-.07f:-.035f)-.0f:-a-.02f,y1=pass?y0+.07f:a+.02f,g=pass?.014f:0;V P[17*13];for(int i=0;i<=n;i++)for(int j=0;j<=k;j++){float q=PI*i/n;float R0=b+.02f+g;P[i*13+j]=v(-cosf(q)*R0,mx(y0,y1,j/(float)k),sinf(q)*R0*.62f);}if(!(open&&0))sheet(P,n,k,pass?IRON:CHEST,id+.6f,0,0,0);
  if(!pass){for(int e=0;e<2;e++){float y=e?y1:y0;for(int i=0;i<n;i++){float q=PI*i/n,w=PI*(i+1)/n,R0=b+.02f;V c=v(0,y,0),m=v(0,e?1:-1,0);T*t=tri(c,v(-cosf(q)*R0,y,sinf(q)*R0*.62f),v(-cosf(w)*R0,y,sinf(w)*R0*.62f),m,m,m,CHEST,id+.7f);for(int l=0;l<3;l++)t->u[l]=t->w[l]=.3f*l;}}}
  else{unput();put(add(o,v(0,0,0)),yaw,0,0);float y=y0;quad(v(-b-.014f,y,0),v(-b-.014f,y+.07f,0),v(-b-.014f,y+.07f,h),v(-b-.014f,y,h),IRON,id,.07,h);}unput();}
 put(add(o,v(0,0,h*.80f)),yaw,0,0);V c=v(-b-.03f,0,0);(void)c;gO=add(gO,gd(v(-b-.02f,0,0)));box(.022,.085,.10,BRONZE,id);unput();
 put(add(o,v(0,0,h*.80f)),yaw,0,0);V g=gO;V kk=gd(v(-b-.044f,0,0));unput();blob(add(g,add(kk,v(0,0,.025f))),.006f,.022f,.022f,0,1,FISH,0,0);put(add(g,add(kk,v(0,0,-.02f))),yaw,0,0);box(.005f,.010f,.042f,FISH,id);unput();for(int i=0;i<4;i++)blob(add(g,add(kk,v(0,(i&1?1:-1)*.068f,(i&2?1:-1)*.080f))),.010f,.013f,.013f,0,1,IRON,i,0);}

// ---- the treasure: an open chest, and coins
static void coin(V o,float r,float yaw,float pitch,float roll,float id){put(o,yaw,pitch,roll);float t=r*.13f;float p[][2]={{.001,-t},{r,-t},{r,t},{r*.86f,t},{r*.80f,t*.45f},{r*.36f,t*.45f},{r*.30f,t*.95f},{.001,t*.95f}};lathe(p,8,22,COIN,id);unput();}
static V inC(V o,float yaw,V p){float c=cosf(yaw),s=sinf(yaw);return add(o,v(p.x*c-p.y*s,p.x*s+p.y*c,p.z));}
static float heap(float X,float Y,float a,float b,float h,float fill){float e=powf(fmaxf(0,1-powf(fabsf(X)/b,2.4f)),.55f)*powf(fmaxf(0,1-powf(fabsf(Y)/a,2.6f)),.55f);float lo=h*(.10f+.72f*cl(fill*1.25f,0,1));return lo+(fill*.30f*h+.03f)*e+.035f*h*(fbm(X*9,Y*9,520,3)-.5f);}
static void openChest(V o,float a,float b,float h,float yaw,float id,float fill,float op){float w=.035f*h/.42f*1.2f;
 // the box: floor and four walls
 #define BX(x,y,z,A,B,C_,m,i) put(inC(o,yaw,v(x,y,z)),yaw,0,0),box(A,B,C_,m,i),unput()
 BX(0,0,.02f,b,a,.02f,CHEST,id);BX(-b+w*.5f,0,h*.5f,w*.5f,a,h*.5f,CHEST,id);BX(b-w*.5f,0,h*.5f,w*.5f,a,h*.5f,CHEST,id+1);BX(0,-a+w*.5f,h*.5f,b-w,w*.5f,h*.5f,CHEST,id+2);BX(0,a-w*.5f,h*.5f,b-w,w*.5f,h*.5f,CHEST,id+3);
 // iron: two straps, corners, a rim and the lock
 for(int i=-1;i<2;i+=2){BX(-b-.006f,i*a*.62f,h*.5f,.008f,.040f*a/.43f,h*.5f+.004f,IRON,id);BX(-b-.006f,i*(a-.03f),h*.5f,.008f,.032f*a/.43f,h*.5f+.004f,IRON,id);BX(0,i*(a+.006f),h*.5f,b*.9f,.008f,.04f,IRON,id);for(int k=0;k<4;k++){blob(inC(o,yaw,v(-b-.016f,i*a*.62f,h*(.14f+.24f*k))),.012f,.016f,.016f,0,1,BRONZE,k,0);}}
 BX(-b+w*.5f,0,h+.004f,w*.5f+.01f,a+.008f,.008f,IRON,id);BX(-b-.014f,0,h*.74f,.014f,.085f*a/.43f,.10f*h/.42f,BRONZE,id);BX(-b-.030f,0,h*.70f,.004f,.010f*h/.42f,.040f*h/.42f,FISH,id);blob(inC(o,yaw,v(-b-.030f,0,h*.77f)),.006f,.022f*h/.42f,.022f*h/.42f,0,1,FISH,0,0);for(int i=0;i<4;i++)blob(inC(o,yaw,v(-b-.030f,(i&1?1:-1)*.068f*a/.43f,h*.74f+(i&2?1:-1)*.080f*h/.42f)),.010f,.013f,.013f,0,1,IRON,i,0);
 // the lid stands open behind: a rounded shell, inside and out, with its straps
 V hg=inC(o,yaw,v(b,0,h));int n=18,k=10;for(int pass=0;pass<5;pass++){put(hg,yaw,-op,0);float g=pass==0?.02f:pass==1?-.014f:.034f;float y0=pass<2?-a-.012f:(pass-3)*a*.62f-.045f*a/.43f,y1=pass<2?a+.012f:y0+.09f*a/.43f;V P[19*11];for(int i=0;i<=n;i++)for(int j=0;j<=k;j++){float q=PI*i/n,R0=b+g;P[i*11+j]=v(-cosf(q)*R0-b,mx(y0,y1,j/(float)k),sinf(q)*R0*.60f);}if(pass!=3)sheet(P,n,k,pass<2?CHEST:IRON,id+.6f,0,0,0);
  if(!pass)for(int e=0;e<2;e++){float y=e?y1:y0;for(int i=0;i<n;i++){float q=PI*i/n,ww=PI*(i+1)/n,R0=b+.02f;V c=v(-b,y,0),m=v(0,e?1:-1,0);T*t=tri(c,v(-cosf(q)*R0-b,y,sinf(q)*R0*.6f),v(-cosf(ww)*R0-b,y,sinf(ww)*R0*.6f),m,m,m,CHEST,id+.7f);for(int l=0;l<3;l++)t->u[l]=t->w[l]=.3f*l;}}unput();}
 put(hg,yaw,-op,0);gO=add(gO,gd(v(-2*b,0,0)));box(.030f,a+.012f,.014f,IRON,id);unput();
 // the heap
 if(fill>0){float A=a-w-.004f,B=b-w-.004f;int na=60,nb=40;V*P=malloc(sizeof(V)*(na+1)*(nb+1));for(int i=0;i<=nb;i++)for(int j=0;j<=na;j++){float X=(i/(float)nb*2-1)*B,Y=(j/(float)na*2-1)*A;P[i*(na+1)+j]=v(X,Y,heap(X,Y,A,B,h,fill)-.012f);}put(o,yaw,0,0);sheet(P,nb,na,COIN,1,0,0,0);unput();free(P);
  float r=.047f*(h/.42f>1.3f?1.15f:1);int N=620*(a*b)/(.55f*.36f);for(int i=0;i<N;i++){float X=(h3(i,1,91)*2-1)*(B-r*.7f),Y=(h3(i,2,91)*2-1)*(A-r*.7f),e=.03f,z=heap(X,Y,A,B,h,fill);float sx=(heap(X+e,Y,A,B,h,fill)-z)/e,sy=(heap(X,Y+e,A,B,h,fill)-z)/e;float j1=(h3(i,3,91)-.5f),j2=(h3(i,4,91)-.5f);int up=h3(i,5,91)>.93f;coin(inC(o,yaw,v(X,Y,z+.010f*h3(i,6,91))),r,yaw,atanf(sx)*.8f+j1*(up?2.2f:.75f),atanf(sy)*.8f+j2*(up?2.2f:.75f),i);}
  if(fill>.92f)for(int i=0;i<26;i++){float y=(h3(i,7,92)*2-1)*a*1.15f,x=-b-.06f-.34f*powf(h3(i,8,92),1.4f);coin(inC(o,yaw,v(x,y,.012f+.006f*(i%3))),r,i,h3(i,9,92)*.22f,0,i);}}}
