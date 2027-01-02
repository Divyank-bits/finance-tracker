// scene 0: the ship alone, to check its lines. 1/2: the painting (calm, storm). 3/4: from the deck (night, storm)
static V skyTest(V d){return mix(v(.75,.74,.70),v(.35,.45,.55),powf(cl(d.z,0,1),.5f));}
static float fjord(float x,float y){float c=90*sinf(x/420)+40,hw=x<900?mx(430,190,cl(x/900,0,1)):190+ (x-900)*.10f;float n=90*(fbm(x/170,y/170,900,3)-.5f);float L=(y-c)-hw+n,Rr=-(y-c)-hw*.82f+n;float m=fmaxf(L,Rr)/520;float s=1-hypotf((x-620)/46,(y-118)/34);float s2=1-hypotf((x-760)/30,(y+55)/22);m=fmaxf(m,s*.17f);m=fmaxf(m,s2*.14f);if(x<140)m-=(140-x)*.006f;return cl(m,0,1);}
static float beam(float x,float z){int k=0;float b=0;for(float u=-.95f;u<.95f;u+=.004f){V p=skin(u,skinT(u,z));if(fabsf(p.x-x)<.06f)b=fmaxf(b,p.y);}return b;}
static void tipped(float x,float y,float r,float h,float yaw,float id){int n0=nt;barrel(v(0,0,0),r,h,0,id);put(v(x,y,.02f+r),yaw,PI/2,0);for(int i=n0;i<nt;i++){T*t=ts+i;t->a=gp(t->a);t->e1=gd(t->e1);t->e2=gd(t->e2);for(int k=0;k<3;k++)t->n[k]=gd(t->n[k]);}unput();}
static void brazier(float x,float y,float h,int out){float p[][2]={{.07,h-.34f},{.20,h-.27f},{.285,h-.10f},{.30,h},{.32,h},{.32,h-.03f},{.30,h-.03f}};put(v(x,y,.02),0,0,0);lathe(p,7,28,IRON,3);for(int i=0;i<3;i++){float a=i*2.094f+.4f;rod(v(.30f*cosf(a),.30f*sinf(a),0),v(.11f*cosf(a+.2f),.11f*sinf(a+.2f),h-.25f),.022,.022,8,IRON,2);}for(int i=0;i<12;i++){float a=i*2.4f;rod(v(.2f*cosf(a),.2f*sinf(a),h-.10f),v(-.16f*cosf(a+.5f),-.16f*sinf(a+.5f),h+.05f+.012f*i),.030,.026,8,SPAR,i);}unput();if(!out)flame(v(x,y,h+.34f),v(15,6.1f,1.6f),.13,.40,1.05,3);else flame(v(x,y,h+.10f),v(1.6,.42,.07),.08,.22,.22,5);}
static void deck(void){int st=scene==4;
 // ten barrels of food along the two sides: the full ones stand, the eaten ones lie on their sides
 for(int i=0;i<10;i++){int sd=i%2?1:-1,row=i/2;float x=.16f+row*1.54f,b=beam(x,.45f);float y=sd*(b-.62f);int full=i<lit;if(full){barrel(v(x,y,.02),.43,.98,2+(row+(i&1)*2)%3,i);}else{float yw=sd*(1.2f+.5f*h3(i,1,3))+(row&1?.5f:0);if(st&&(i==3||i==6))continue;tipped(x+(st?.4f*(h3(i,2,9)-.5f):.1f),sd*(b-.80f)*(st?.90f:.97f),.40,.92,row==0?.12f*sd:yw,i);}
  if(full&&row<4){float sx=x+.80f;float sb=beam(sx,.4f);if(i%3==0)sackUp(v(sx,sd*(sb-.52f),.02),.80,i,i);else if(i%3==1)sackDown(v(sx,sd*(sb-.55f),.02),.80,1.2f+i,i);}}
 // the four chests: one for each account
 for(int i=0;i<4;i++){float y=(1.5f-i)*1.02f;chest(v(-.78f+.04f*(i&1),y,.02),.43,.28,.42,(h3(i,4,4)-.5f)*.10f,i,0);}
 {float f=en("GOLD",st?.22f:.72f);openChest(v(en("GX",.72f),0,.02),.72f,.42f,.50f,.03f,9,f,1.98f);flame(v(-.9f,.15f,2.5f),st?v(1.1f,.72f,.38f):v(4.6f,2.5f,.95f),.12f,0,0,1);}
 brazier(en("BX",2.75f),0,.95,st);
 flame(v(-3.1f,-.5f,2.3f),st?v(1.5f,1.0f,.60f):v(3.4f,1.55f,.50f),.16f,0,0,1); // the lantern in your own hand, out of view: it lights the chests
 // a coil of rope, spare oars, a folded sail down the middle
 for(int k=0;k<4;k++){V c[25];for(int i=0;i<25;i++){float a=2*PI*(i%24)/24;c[i]=v(4.1f+(.34f-.012f*k)*cosf(a),.12f+(.34f-.012f*k)*sinf(a),.05f+k*.055f);}sweep(c,25,v(0,0,1),0,.032,.032,2,8,ROPE,0);}
 for(int i=0;i<3;i++)rod(v(2.3f+i*.1f,-.34f+i*.13f,.09),v(8.0f,-.24f+i*.12f,.11f),.042,.036,10,OARM,i);
 // two torches at the bow
 if(1)for(int sd=-1;sd<2;sd+=2){float x=7.6f;V s=sheer(.645f);rod(v(x,sd*(s.y-.02f),s.z-.5f),v(x+.1f,sd*(s.y+.05f),s.z+.75f),.034,.045,10,SPAR,4);float p[][2]={{.05,0},{.11,.10},{.125,.2},{.10,.2},{.02,.12}};put(v(x+.1f,sd*(s.y+.05f),s.z+.68f),0,0,0);lathe(p,5,16,IRON,2);unput();if(!st)flame(v(x+.1f,sd*(s.y+.05f),s.z+1.06f),v(5.2f,2.1f,.55f),.07,.19,.55,sd+8);}
}
static V skyHold(V d){return mul(v(.010,.017,.024),.4f+.6f*fmaxf(d.x,0));}
static V skyRoom(V d){return mul(v(.030,.040,.052),.5f+.8f*fmaxf(d.z,0));}
static V skyWhite(V d){return d.z<-.02f||d.x<-.9f?v(0,0,0):v(.75,.80,.86);}
static void setup(void){
 if(scene==0){skyF=skyTest;sunD=nrm(v(.5,-.7,.55));sunC=v(3.2,2.9,2.4);fogK=0;fogC=v(1,1,1);sea(.5,14,2,7);ship();int k=en("VIEW",0);if(k==0)look(v(1,-60,3),v(0,0,4.6),8);if(k==1)look(v(28,-20,5),v(0,0,3.6),14);if(k==2)look(v(-3,-.01,40),v(-2.9,0,0),18);if(k==3)look(v(18,-6,3.2),v(8,0,2.6),16);}
 if(scene==1||scene==2){int st=scene==2;scene=1;stormy=st;
  tCx=1000;tMask=fjord;terrain(300,st?40:40);
  sunD=st?nrm(v(-.45,-.75,.42)):nrm(v(.97,.12,.155f));skyF=st?skyStorm:skyDawn;sunC=st?v(1.55,1.50,1.38):v(5.2,3.3,1.9);sunSoft=st?.12f:.03f;fogC=st?v(.8,.85,.9):v(.80,.88,.97);fogK=en("FK",st?.0016f:.00135f);fogH=en("FH",st?140:52);snow=.8;
  if(st){lit=0;shTorn=1.5;shBelly=2.7;seaA=1;chop=1.35;windA=.9;sea(4.2,46,4,11);shOars=0;bigA=10.5;bigX=36;bigY=4;bigD=PI-.15f;bigW=9;deepC=v(.010,.026,.030);}else{seaA=1;windA=.2;sea(.85,17,3,7);shBelly=2.0;}if(en("SAILS",1)<1){shSail=0;}
  ship();if(st)move(0,0,0,seaH(0,0)*.5f+1.0f,.18f,.20f,-.24f);
  V e=v(en("EX",wide?-44:st?-38:-40),en("EY",wide?-20:st?-13:-11.5),en("EZ",wide?3.2:4.6)),t=v(en("TX",2),en("TY",.5),en("TZ",5.2));look(e,t,en("FOV",wide?12.7f:20));cSx=en("SX",st?-.045f:wide?-.012f:0);cSy=en("SY",wide?-.047f:-.085);}

 if(scene==3||scene==4){int st=scene==4;stormy=st;if(st)lit=0;tCx=1000;tMask=fjord;terrain(300,40);snow=.7;
  skyF=st?skyStormN:skyNight;sunD=st?nrm(v(.55,.55,.62)):nrm(v(.35,.80,.55));sunC=st?v(1.9,2.15,2.5):v(.10,.15,.20);sunSoft=.05;fogC=mul(v(.9,1,1.05),st?1:.62f);wet=st?1:.3f;fogK=st?.0030f:.0012f;fogH=60;deepC=v(.006,.020,.026);
  if(st){chop=1.35;windA=PI;sea(3.0,40,4,15);bigA=9.5;bigX=31;bigY=2;bigD=PI;bigW=8;}else{windA=.6;sea(.8,15,3,9);}
  shMast=0;shTwin=1;ship();deck();V e=v(en("EX",-6.3),en("EY",0),en("EZ",5.0)),t=v(en("TX",5),en("TY",0),en("TZ",1.15));
  if(st){float pi=.17f,ro=-.10f,z=1.0f;move(0,0,0,z,0,pi,ro);put(v(0,0,z),0,pi,ro);e=gp(e);t=gp(t);V up=gC;unput();look(e,t,en("FOV",wide?30.5f:38));V f=cF;cR=nrm(cross(f,nrm(add(up,v(0,0,1.0f)))));cU=cross(cR,f);}else look(e,t,en("FOV",wide?28:38));
  cSx=en("SX",0);cSy=en("SY",wide?-.012f:.235f);}

 // ---- the other screens
 static const V noSky={.004,.006,.009};(void)noSky;
 if(scene==5){ // the hold: three chests under a striped awning, one of them open (OPEN=0,1,2)
  seaOn=0;skyF=skyHold;sunC=v(0,0,0);fogC=v(0,0,0);fogK=.0;wet=.1f;shMast=0;shTwin=1;shOars=0;shShields=0;ship();int op=en("OPEN",0);
  for(int i=0;i<3;i++){float y=(1-i)*1.22f;V o=v(.30f,y,.02f);if(i==op)openChest(o,.50f,.33f,.44f,.0f,i*2+1,.70f,1.75f);else chest(o,.50f,.33f,.44f,(h3(i,4,7)-.5f)*.08f,i*2+1,0);}
  barrel(v(1.75f,1.25f,.02),.42,.95,3,2);barrel(v(1.70f,-1.35f,.02),.42,.95,1,3);barrel(v(2.75f,.72f,.02),.42,.95,2,5);sackUp(v(1.55f,.35f,.02),.95f,.6f,1);sackUp(v(1.60f,-.45f,.02),.9f,1.6f,2);sackDown(v(1.50f,-.05f,.02),.7f,1.2f,3);barrel(v(2.8f,-.5f,.02),.42,.95,4,6);
  // the awning hangs from a ridge pole down to both rails
  {int na=60,nb=24;for(int sd=-1;sd<2;sd+=2){V*P=malloc(sizeof(V)*(na+1)*(nb+1));for(int i=0;i<=na;i++)for(int j=0;j<=nb;j++){float a=i/(float)na,b=j/(float)nb,x=-4+10*a;P[i*(nb+1)+j]=v(x,sd*2.75f*b,2.62f-1.45f*b-.16f*sinf(PI*b)+.05f*sinf(x*5+b*3)*b);}sheet(P,na,nb,SAIL,0,0,0,0);free(P);}rod(v(-4,0,2.66),v(6,0,2.66),.06,.06,14,SPAR,2);}
  V l=v(-.25f,.05f,1.86f);rod(v(l.x,l.y,2.6f),v(l.x,l.y,l.z+.30f),.012f,.012f,8,ROPE,0);{float p[][2]={{.15,-.20},{.16,-.19},{.16,-.15},{.14,-.14}};put(l,0,0,0);lathe(p,4,24,IRON,2);float q[][2]={{.15,.20},{.13,.25},{.03,.31}};lathe(q,3,24,IRON,3);for(int i=0;i<6;i++){float a=i*1.047f+.5f;rod(v(.145f*cosf(a),.145f*sinf(a),-.16f),v(.145f*cosf(a),.145f*sinf(a),.21f),.008,.008,6,IRON,2);}unput();}
  flame(v(l.x,l.y,l.z-.03f),v(5.0f,2.35f,.75f),.07f,.085f,.26f,3);flame(v(-3.2f,-.9f,1.9f),v(1.5f,.75f,.26f),.2f,0,0,1);flame(v(4.2f,0,1.3f),v(.5f,.75f,.9f),.3f,0,0,1);
  look(v(en("EX",-3.15f),en("EY",0),en("EZ",1.72f)),v(.5f,en("TY",0),en("TZ",.72f)),en("FOV",25));}
 if(scene==6){ // the treasure close up; coins fall when DROP=1
  tCx=1000;tMask=fjord;terrain(300,40);snow=.7;skyF=skyNight;sunD=nrm(v(.35,.80,.55));sunC=v(.10,.15,.20);sunSoft=.05;fogC=mul(v(.9,1,1.05),.62f);wet=.3f;fogK=.0012f;fogH=60;deepC=v(.006,.020,.026);windA=.6;sea(.8,15,3,9);
  shMast=0;shTwin=1;ship();openChest(v(0,0,.02),.66f,.43f,.52f,.10f,9,en("GOLD",.85f),1.85f);
  barrel(v(1.75f,1.55f,.02),.43,.98,3,1);barrel(v(1.85f,-1.60f,.02),.43,.98,4,2);barrel(v(3.3f,1.55f,.02),.43,.98,2,3);barrel(v(3.3f,-1.5f,.02),.43,.98,3,4);sackUp(v(1.1f,1.75f,.02),.8,1,1);
  brazier(3.1f,0,.95,0);flame(v(-1.9f,-1.1f,2.1f),v(5.6f,2.9f,1.05f),.16f,0,0,1);
  for(int sd=-1;sd<2;sd+=2){float x=7.6f;V s=sheer(.645f);rod(v(x,sd*(s.y-.02f),s.z-.5f),v(x+.1f,sd*(s.y+.05f),s.z+.75f),.034,.045,10,SPAR,4);flame(v(x+.1f,sd*(s.y+.05f),s.z+1.06f),v(5.2f,2.1f,.55f),.07,.19,.55,sd+8);}
  if(en("DROP",1)>0)for(int i=0;i<13;i++){float t=i/12.f;coin(v(-.10f+.30f*(h3(i,1,5)-.5f),-.02f+.42f*(h3(i,2,5)-.5f)*(.5f+t),.74f+1.15f*t*t+.28f*t),.060f,h3(i,3,5)*6,h3(i,4,5)*2.6f-1.3f,h3(i,5,5)*2.6f-1.3f,i);}
  look(v(en("EX",-2.9f),en("EY",-.35f),en("EZ",2.05f)),v(.35f,en("TY",0),en("TZ",.72f)),en("FOV",24));cSy=en("SY",0);}
 if(scene==7){ // a carved board seen from straight above, lit by a low lamp from the left. BOARD=file W (metres)
  seaOn=0;skyF=skyRoom;skyK=en("AMB",1);fogK=0;fogC=v(0,0,0);bdRead(getenv("BOARD"));bdW=en("BW",1);bdH=bdW*bdh/bdw;bdV=en("UPR",0);bdP=en("PL",.22f);bdId=en("ID",3);int nu=en("NU",900),nv=nu*bdH/bdW;float dp=en("DP",.014f);
  V*P=malloc(sizeof(V)*(nu+1)*(nv+1));for(int i=0;i<=nu;i++)for(int j=0;j<=nv;j++){float a=i/(float)nu,b=j/(float)nv;V q=bdAt(a,b);float X=a*bdW,Y=b*bdH,k=bdV?X/bdP:Y/bdP,f=fabsf(fr(k+.5f)-.5f)*bdP;float z=-dp*q.x+(bdNo?0:-.006f*expf(-f*f*9e4f))+.0018f*(fbm(bdV?X*40:X*5,bdV?Y*5:Y*40,530,4)-.5f);P[i*(nv+1)+j]=v(X-bdW/2,-(Y-bdH/2),z);}
  sheet(P,nu,nv,BOARD,0,0,0,0);for(int i=0;i<nt;i++)for(int l=0;l<3;l++){ts[i].u[l]*=bdW;ts[i].w[l]*=bdH;}free(P);
  sunD=nrm(v(en("LX",-.80f),en("LY",.45f),en("LZ",.42f)));sunC=mul(v(3.9f,2.05f,.86f),en("LK",1));sunSoft=.05f;
  if(en("LAMP",0)>0)flame(v(-bdW*.38f,bdH*.10f,.34f),mul(v(1,.50f,.17f),en("LAMP",0)),.03f,0,0,1);
  cE=v(0,0,20);cF=v(0,0,-1);cR=v(1,0,0);cU=v(0,1,0);cFov=bdH/2/20;}
 if(scene==8){ // a letter unrolled on a sea chest
  seaOn=0;skyF=skyRoom;skyK=.8f;fogK=0;fogC=v(0,0,0);sunC=v(0,0,0);
  for(int i=-9;i<12;i++){put(v(0,i*.27f,-.03f),0,0,0);box(4,.132f,.03f,DECK,i+9);unput();}for(int i=0;i<nt;i++)for(int l=0;l<3;l++){V p=l==0?ts[i].a:l==1?add(ts[i].a,ts[i].e1):add(ts[i].a,ts[i].e2);ts[i].u[l]=p.x;ts[i].w[l]=p.y+.135f;}
  float yw=-.16f;{int nu=150,nv=24;V*P=malloc(sizeof(V)*(nu+1)*(nv+1));float*U=malloc((nu+1)*(nv+1)*4),*W=malloc((nu+1)*(nv+1)*4);float L=.98f,r=.055f;for(int i=0;i<=nu;i++)for(int j=0;j<=nv;j++){float a=i/(float)nu,b=j/(float)nv;float s=(a*1.5f-.25f);float x,z;if(s<0){float q=-s*L/r;float R=r*(1-.10f*q/6.28f);x=-R*sinf(q);z=r-R*cosf(q);}else if(s>1){float q=(s-1)*L/r;float R=r*(1-.10f*q/6.28f);x=L+R*sinf(q);z=r-R*cosf(q);}else{x=s*L;z=.016f*(1+sinf(s*9+b*2))*sinf(PI*s)+.006f;}float e=.006f*(ns(a*60,j>12,551)-.5f)*(j==0||j==nv);P[i*(nv+1)+j]=v(x-L/2,(b-.5f)*.68f+e,z+.004f);U[i*(nv+1)+j]=cl(s,-.2f,1.2f);W[i*(nv+1)+j]=1-b;}put(v(.02f,0,0),PI*.5f*-1+yw,0,0);sheet(P,nu,nv,PAPER,1,U,W,0);unput();}
  for(int i=0;i<9;i++)coin(v(-.62f+.10f*h3(i,1,8),-.34f+.26f*h3(i,2,8),.008f+.011f*(i%4)),.055f,i,.06f*(i%3),0,i);
  {put(v(.60f,.33f,0),0,0,0);float p[][2]={{.10,0},{.105,.02},{.085,.10},{.055,.13},{.05,.15},{.04,.15},{.04,.12}};lathe(p,7,30,IRON,2);unput();rod(v(.60f,.33f,.10f),v(.74f,.50f,.42f),.006f,.014f,8,SACK,1);}
  flame(v(-.95f,.75f,.95f),v(2.9f,1.45f,.50f),.05f,0,0,1);flame(v(1.2f,-1.1f,1.5f),v(.26f,.34f,.42f),.2f,0,0,1);
  look(v(en("EX",.10f),-1.55f,2.15f),v(.02f,-.02f,0),en("FOV",12.5f));}
 if(scene==9){ // small things, one for each kind of spending
  seaOn=0;skyF=skyRoom;skyK=.55f;fogK=0;fogC=v(0,0,0);sunC=v(0,0,0);int k=en("THING",0);
  for(int i=-9;i<12;i++){put(v(0,i*.27f,-.03f),0,0,0);box(4,.132f,.03f,DECK,i+9);unput();}for(int i=0;i<nt;i++)for(int l=0;l<3;l++){V p=l==0?ts[i].a:l==1?add(ts[i].a,ts[i].e1):add(ts[i].a,ts[i].e2);ts[i].u[l]=p.x;ts[i].w[l]=p.y+.135f;}
  flame(v(-1.5f,1.5f,1.9f),v(5.6f,2.7f,.9f),.12f,0,0,1);flame(v(-1.5f,-2.0f,1.2f),v(.5f,.62f,.75f),.3f,0,0,1);
  if(k==0)barrel(v(0,0,0),.46,.95,3,1);
  if(k==1){for(int i=0;i<5;i++)blob(v(.10f*(i%2)-.1f+(i>2)*.06f,(i%3-1)*.42f+(i>2)*.2f,.13f+(i>2)*.24f),.20f,.26f,.15f,i,.92,BREAD,i,.2);put(v(0,0,.0),0,0,0);box(.40f,.72f,.018f,CHEST,2);unput();}
  if(k==2){float p[][2]={{.02,0},{.22,0},{.26,.04},{.46,.30},{.48,.36},{.44,.36},{.40,.27}};put(v(0,0,0),0,0,0);lathe(p,7,44,LID,2);float q[][2]={{.42,.29},{.2,.31},{.001,.32}};lathe(q,3,30,GRAIN,1);unput();for(int i=0;i<7;i++)blob(v(.2f*cosf(i*2.4f),.2f*sinf(i*2.4f),.33f),.07f,.07f,.06f,i,1,i&1?APPLE:BREAD,i,.1);rod(v(.05f,-.1f,.33f),v(.34f,-.72f,.74f),.03f,.022f,10,OARM,1);}
  if(k==3){int na=30,nb=16;for(int sd=-1;sd<2;sd+=2){V*P=malloc(sizeof(V)*31*17);for(int i=0;i<=na;i++)for(int j=0;j<=nb;j++){float a=i/30.f,b=j/16.f;P[i*17+j]=v(-.5f+1.5f*a,sd*.72f*b,1.12f*(1-b)-.05f*sinf(PI*b)+.02f);}sheet(P,na,nb,SAIL,0,0,0,0);free(P);for(int e=0;e<2;e++)rod(v(-.48f+e*1.4f,sd*.80f,0),v(-.48f+e*1.4f,-sd*.10f,1.28f),.032f,.028f,10,SPAR,2);}rod(v(-.62f,0,1.14f),v(1.1f,0,1.14f),.035f,.035f,10,SPAR,3);flame(v(.3f,0,.35f),v(1.1f,.5f,.15f),.08f,0,0,2);}
  if(k==4){brazier(0,0,.50f,0);fl[nf-1].w*=.62f;fl[nf-1].h*=.62f;fl[nf-1].p.z-=.10f;fl[nf-1].c=mul(fl[nf-1].c,.28f);}
  if(k==5){for(int q=0;q<4;q++){V c[25];for(int i=0;i<25;i++){float a=2*PI*(i%24)/24;c[i]=v((.44f-.02f*q)*cosf(a)-.05f,(.44f-.02f*q)*sinf(a),.06f+q*.085f);}sweep(c,25,v(0,0,1),0,.048,.048,2,10,ROPE,0);}for(int i=0;i<2;i++){V a=v(.55f,-.85f+i*.25f,.02f+.1f*i),b=v(.25f,.75f-.35f*i,1.15f);rod(a,b,.03f,.03f,10,OARM,i);V q[10];for(int j=0;j<10;j++)q[j]=mix(mix(a,b,.62f),b,j/9.f);float bl(float x){return .3f+.7f*ss(0,.5,x);}sweep(q,10,v(1,0,.2f),bl,.12,.02,3,12,OARM,i+.3f);}}
  look(v(-3.3f,-.9f,2.7f),v(0,en("TY",0),en("TZ",.42f)),en("FOV",10.8f));}
 if(scene==10){ // the sail alone, white, for the chart: the page dyes the stripes
  seaOn=0;skyF=skyWhite;skyK=.55f;fogK=0;fogC=v(0,0,0);sunD=nrm(v(.62,.70,.42));sunC=v(3.0f,2.7f,2.25f);sunSoft=.05f;shStay=0;shOars=0;shShields=0;shBelly=1.7f;lit=0;ship();{int k=0;for(int i=0;i<nt;i++)if(ts[i].m==SAIL||ts[i].m==SPAR||(ts[i].m==ROPE&&ts[i].a.z>2.2f&&fabsf(ts[i].a.x)<3.2f))ts[k++]=ts[i];nt=k;}
  look(v(40,0,6.75f),v(0,0,6.75f),en("FOV",6.62f));}
}
