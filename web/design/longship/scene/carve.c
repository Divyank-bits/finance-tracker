// carve phone|wide now|over SCALE SAMPLES out.ppm   One oak board, cut in low relief, old paint, torch light from the side.
// Every shape is a height in pixels; the light then travels over those heights.
#include "base.h"
#include "ship.h"
#include "world.h"
static int W,Hh,over,wide,SPP,lit;static float K;static float*Z;static V*Al;static float*Gl;
typedef struct{float x,y,w,h;}Bx;static Bx bx[12];static int nb;
I float rbox(float x,float y,Bx b,float r){float dx=fabsf(x-b.x-b.w/2)-b.w/2+r,dy=fabsf(y-b.y-b.h/2)-b.h/2+r;return hypotf(fmaxf(dx,0),fmaxf(dy,0))+fminf(fmaxf(dx,dy),0)-r;}
// the cord border: three strands, over and under
static float plait(float x,float y,float w,float*hh){float h=0;for(int i=0;i<3;i++){float p=x/(w*1.02f)*PI+i*2.0944f,c=.60f*w*sinf(p),d=fabsf(y-c)/(w*.30f*sqrtf(1+.45f*cosf(p)*cosf(p)));if(d<1){float o=.55f+.45f*sinf(2*p+1.05f);float q=sqrtf(1-d*d)*.55f+o*.75f-.10f*(d>.42f&&d<.58f);if(q>h)h=q;}}*hh=h;return h;}
static float shpY,wl,fishY,panB;static float seaTop(float x,int i,float*curl,float*t_);
// a rolling wave: long back, steep face, the head rolled up like a fern
typedef struct{float y,a,l,ph,z;}Wv;static Wv wv[12];static int nw;
static int waveAt(const Wv*w,float x,float y,float*h,float*tone){float q=x/w->l+w->ph;int k0=floorf(q);float best=-1;for(int k=k0-1;k<=k0+1;k++){float am=w->a*(.86f+.28f*h3(k,(int)w->y,71)),cx=(k+.70f-w->ph)*w->l,cy=w->y-am*.56f,R=am*.44f;float dx=x-cx,dy=y-cy,r=hypotf(dx,dy);
   if(r<R){float an=atan2f(dy,dx);float s=r/R*2.15f+an/(2*PI);float g=fr(s);float rid=sinf(PI*g);rid=powf(rid,.55f);float e=w->z+4.2f*rid+3.2f*sqrtf(fmaxf(0,1-r*r/(R*R)));if(e>best){best=e;*tone=.75f+.25f*rid;}}
   float u=(x-cx)/w->l; // the back of the wave sweeps up into the head
   if(u<=.02f&&u>-1.02f){float t=1+u;float top=w->y-am*ss(0,1,powf(cl(t*.985f,0,1),1.75f))+2;float d=y-top;if(d>0){float p=5.2f+am*.045f;float g=fr(d/p);float rid=powf(sinf(PI*g),.6f);float fade=1-ss(am*.9f,am*2.0f,d);float e=w->z+2.9f*rid*fade-.03f*fminf(d,40)+4.5f*t*fade;if(e>best){best=e;*tone=.55f+.45f*rid;}}}
   float fw=.40f+.10f*sinf((y-w->y)*.09f+k);if(u>-.02f&&u<fw){float t=u/.30f;float top=w->y-am*.16f*(1-cl(t,0,1))+2,fx=cl((u)/.24f,0,1);top=mx(cy+R*.7f,top,fx*fx*(3-2*fx));float d=y-top;if(d>0){float g=fr((d+(cy+R*.7f)-(w->y-am+2))/(5.2f+am*.045f));float rid=powf(sinf(PI*g),.6f);float e=w->z+2.6f*rid*(1-ss(am*.9f,am*2,d))+4.5f*(1-powf(u/fw,1.5f))*(1-ss(am*.9f,am*2,d));if(e>best){best=e;*tone=.55f+.45f*rid;}}}}
 if(best<0){if(y>w->y+2){*h=w->z;*tone=.6f;return 1;}return 0;}*h=best;return 1;}
// a fish, nose to the right, length L: gives the distance to its edge (inside negative), and the relief inside
static float fish(float x,float y,float L,float bend,float*rel,int*part){y-=bend*(x/L)*(x/L)*L;float t=x/L+.5f;float hw=t>0&&t<1?L*.168f*powf(sinf(PI*powf(t,.80f)*1.0f),.80f)*(.55f+.45f*ss(0,.35f,t)):0;if(t<.16f)hw=fmaxf(hw,L*.030f);float d=1e9f;if(t>=.06f&&t<=1)d=fabsf(y)-hw;else d=hypotf(t>1?(t-1)*L:(.06f-t)*L,fmaxf(0,fabsf(y)-L*.02f));*part=0;float dome=t>0&&t<1?sqrtf(fmaxf(0,1-y*y/(hw*hw+1e-4f))):0;*rel=dome;
 float tt=(.17f-t)/.25f;if(tt>0&&tt<1.0f){float o=L*(.018f+.165f*tt),in=L*.120f*ss(.30f,1,tt);float e=fmaxf(fabsf(y)-o,in-fabsf(y));e=fmaxf(e,(tt-1)*L*.3f);if(e<d){d=e;*part=1;*rel=.45f+.20f*sinf(fabsf(y)*2.2f/K*K+tt*3);}}
 float ft=(t-.40f)/.26f;if(ft>0&&ft<1){float top=-hw-L*.085f*sinf(PI*powf(ft,.6f))*(1);float e=fmaxf(top-y,y+hw*.6f);if(e<d&&y<-hw*.6f){if(fabsf(y)>hw){d=e;*part=1;*rel=.42f+.18f*sinf((x+y*.7f)*1.7f);}}}
 float bt=(t-.50f)/.17f;if(bt>0&&bt<1){float bot=hw+L*.055f*sinf(PI*powf(bt,.55f));float e=fmaxf(y-bot,hw*.6f-y);if(e<d&&y>hw){d=e;*part=1;*rel=.42f+.18f*sinf((x-y*.7f)*1.7f);}}
 if(*part==0&&d<0){float gill=x-L*.27f-y*y/(L*.30f);if(fabsf(gill)<L*.011f)*rel-=.32f;if(gill>0){float e=hypotf(x-L*.375f,y+L*.030f);if(e<L*.026f)*rel+=.25f*(e<L*.014f?-1.6f:1);if(t>.93f&&fabsf(y-L*.012f)<L*.008f)*rel-=.3f;}else if(t>.15f){float sz=L*.047f;float X=x/sz,Y=y/sz;int r=floorf(Y*1.6f);float fx=fr(X+(r&1)*.5f)-.5f,fy=fr(Y*1.6f);float q=hypotf(fx,fy*.62f);*rel+=.13f*ss(.50f,.38f,q)-.06f;if(fabsf(y+L*.006f)<L*.006f)*rel-=.15f;}}return d;}
typedef struct{float x,y,r;}Vt;static Vt vt[8];static int nv;
static int base(float x,float y,float*h,V*c,float*gl){ // the board without the ship (x,y in design points)
 V oak=v(.205,.115,.055);*c=oak;*gl=.25f;
 // wind: cut along lines that flow and roll up
 float f=y+9*sinf(x*.018f+.6f)+5*sinf(x*.041f+y*.012f);for(int i=0;i<nv;i++){float dx=x-vt[i].x,dy=y-vt[i].y,q=(dx*dx+dy*dy*1.25f)/(vt[i].r*vt[i].r);f+=vt[i].r*1.35f*expf(-q*.9f)*((i&1)?-1:1);}float p=over?7.5f:9.0f;float g=fr(f/p);float cut=powf(sinf(PI*g),.5f);float bite=.75f+.5f*fbm(x*.05f,y*.05f,40,3);*h=2.3f*cut*bite+1.6f*fbm(x*.03f,y*.045f,44,3);
 *c=mix(oak,v(.085,.115,.130),.72f*ss(.35,.9,cut)*ss(.28f,.50f,fbm(x*.045f,y*.03f,47,4)));
 return 0;}
static void over_(float x,float y,float*h,V*c,float*gl,float shipH){ // sea, fish, border, frames; go over the ship
 V blue=v(.060,.115,.145),deep=v(.030,.062,.082),bone=v(.62,.555,.43),tor=v(.60,.150,.028),tar=v(.016,.014,.012);
 int sea=0;for(int i=0;i<nw;i++){float e,t;if(waveAt(wv+i,x,y,&e,&t)){*h=e;sea=i+1;V k=mix(deep,blue,t);if(i>=0&&t>.90f)k=mix(k,bone,.50f*ss(.90,1,t));*c=k;*gl=.3f;}}
 if(sea&&y>wv[nw-1].y+wv[nw-1].a*.3f){ // calm deep water with the fish in it
  float yy=y-(wv[nw-1].y+wv[nw-1].a*.3f);float w=ss(0,16,yy);if(w>0){float f=y+4.5f*sinf(x*.035f)+2.5f*sinf(x*.083f+y*.03f);float g=fr(f/7.5f);float rid=powf(sinf(PI*g),.5f);float e=wv[nw-1].z-7+2.4f*rid;*h=mx(*h,e,w);*c=mix(*c,mix(mul(deep,.75f),mul(blue,.8f),rid),w);}
  int n=10,cols=wide?10:5;for(int i=0;i<n;i++){int r=i/cols,q=i%cols;float cw=wide?1:1;float x0=wide?64:40,x1=wide?1016:350;float px=mx(x0,x1,(q+.5f)/cols),py=fishY+r*52+ (q&1?5:-4);float L=wide?78:57;float a=((q*7+r*3)%5-2)*.055f+(over?.10f:0);float dx=x-px,dy=y-py;if(fabsf(dx)>L*.7f||fabsf(dy)>L*.4f)continue;float X=dx*cosf(a)+dy*sinf(a),Y=-dx*sinf(a)+dy*cosf(a);float rel;int part;float d=fish(X,Y,L,((i*5)%3-1)*.10f,&rel,&part);(void)cw;
   float z0=wv[nw-1].z-7;if(i<lit){if(d<0){*h=z0+2.5f+8.5f*rel*fminf(1,-d/1.2f+.35f);*c=part?tor:mix(bone,v(.34,.36,.35),ss(.0,-.10f*L,Y)*.75f);*gl=.55f;}else if(d<2.6f){*h=fminf(*h,z0-.5f);*c=mul(deep,.6f);}}
   else{float ln=fabsf(d+.5f);if(d<3){*h=mx(*h,z0+1.0f,ss(3,0,d));*c=mix(*c,v(.115,.070,.038),ss(2.5f,0,d));}if(ln<1.25f){*h=z0-2.6f*(1-ln/1.25f)+.6f;*c=v(.035,.022,.014);}else if(d<0){float gx=fabsf(X-L*.27f-Y*Y/(L*.30f));if(gx<.8f&&part==0){*h-=1.3f;*c=v(.045,.028,.018);}}}}}
 // side posts with the plaited cord
 float pw=wide?22:13;float ed=fminf(x,(wide?1080:390)-x);if(ed<pw+1.2f){float q;plait(y+(x<100?0:20),ed-pw*.5f,pw*.5f,&q);*h=ed>pw?4:7+6.5f*q;*c=mix(v(.050,.030,.018),v(.33,.185,.085),ss(.15f,.75f,q));*gl=.5f;if(ed>pw-1.5f){*h=13;*c=v(.16,.088,.042);}}
 for(int i=0;i<nb;i++){float d=rbox(x,y,bx[i],3);float fw=i==0||(wide&&i==1)?7:3.5f;if(d<fw+1.5f){if(d<0){*h=12;*c=tar;*gl=.4f;}else if(d<fw){float t=d/fw;float e=sinf(PI*t);*h=14+5*powf(e,.5f);*c=v(.175,.096,.045);if(fw>5){float q=fr((x+y)/9.f);if(t>.25f&&t<.75f){*h-=2.0f*powf(sinf(PI*q),.7f);*c=q>.15f&&q<.85f?v(.34,.085,.018):*c;}}*gl=.5f;}else *h=fminf(*h,6);}}
}
static float*sh,*shc_;static u8*sm;static V*scol;
static void castShip(float cx,float cy,float ppm,float yaw,float el){ // flat-on picture of the ship: how near each point is
 int SS=2;int w=W*SS,h=Hh*SS;float*D=malloc((size_t)w*h*4);scol=calloc(W*Hh,sizeof(V));sm=calloc(W*Hh,1);V f=v(-sinf(yaw)*cosf(el),cosf(yaw)*cosf(el),-sinf(el)),r=v(cosf(yaw),sinf(yaw),0),u=cross(r,f);for(int y=0;y<h;y++)for(int x=0;x<w;x++){float X=((x+.5f)/SS/K-cx)/ppm,Y=(cy-(y+.5f)/SS/K)/ppm;V o=add(add(mul(r,X),mul(u,Y)),mul(f,-60));H hh;D[y*w+x]=-99;if(hit(o,f,200,&hh,0)){T*t=ts+hh.i;D[y*w+x]=60-hh.t;if(!(x%SS)&&!(y%SS)){int i=y/SS*W+x/SS;sm[i]=t->m;float a=hh.a,b=hh.b,c=1-a-b,U=t->u[0]*c+t->u[1]*a+t->u[2]*b,Q=t->w[0]*c+t->w[1]*a+t->w[2]*b;V k=v(.15,.08,.04);switch(t->m){case HULL:{int s=(int)(t->id);k=s==11?v(.52,.125,.024):s==10?v(.50,.44,.34):s==9?v(.055,.105,.130):v(.120,.064,.032);break;}case SAIL:{float x1=U*6.0f,y1=Q*4.6f;float p=fr(x1+y1)-.5f,q=fr(x1-y1)-.5f;float l=fminf(fabsf(p),fabsf(q));k=v(.66,.59,.46);if(l<.055f)k=v(.43,.105,.022);if(U<.035f||U>.965f||Q<.045f||Q>.955f)k=v(.43,.105,.022);break;}case SHIELD:{int z=(int)t->id%3;float an=Q*2*PI,sw=fr(an/(2*PI)*3+U*.5f);V A=v(.60,.54,.42),B=z==0?v(.56,.135,.025):z==1?v(.060,.120,.150):v(.05,.035,.025);k=U<.42f?v(.20,.11,.05):(sw<.5f?A:B);break;}case IRON:k=v(.55,.50,.40);break;case PENN:k=v(.58,.14,.025);break;case ROPE:k=v(.30,.19,.10);break;case STEM:k=t->id>18&&t->id<22?v(.27,.145,.062):v(.17,.09,.042);break;case OARM:k=v(.34,.20,.10);break;case DECK:k=v(.06,.035,.02);break;default:break;}scol[i]=k;}}}
 // local depth detail is made stronger than the overall depth, as a carver does
 float*g=malloc(W*Hh*4);sh=malloc(W*Hh*4);shc_=malloc(W*Hh*4);for(int y=0;y<Hh;y++)for(int x=0;x<W;x++){float s=0,n=0;for(int j=0;j<SS;j++)for(int i=0;i<SS;i++){float d=D[(y*SS+j)*w+x*SS+i];if(d>-90){s+=d;n++;}}sh[y*W+x]=n?s/n:-99;shc_[y*W+x]=n/(SS*SS);}
 int R=4*K;for(int y=0;y<Hh;y++)for(int x=0;x<W;x++){g[y*W+x]=0;if(sh[y*W+x]<-90)continue;float s=0,n=0;for(int j=-R;j<=R;j+=1)for(int i=-R;i<=R;i+=1){int X=x+i,Y=y+j;if(X<0||Y<0||X>=W||Y>=Hh)continue;float d=sh[Y*W+X];if(d<-90||fabsf(d-sh[y*W+x])>1.2f)continue;s+=d;n++;}g[y*W+x]=sh[y*W+x]-s/n;}
 for(int i=0;i<W*Hh;i++)if(sh[i]>-90){float d=sh[i];float e=cl(g[i]*(sm[i]==HULL?30:sm[i]==SAIL?15:12),-2.6f,2.6f);float l=0;if(sm[i]==SAIL){V k=scol[i];if(k.y<.3f)l=1.3f;}sh[i]=15+.95f*d+e+l+(sm[i]==ROPE?1.2f:0);}free(D);free(g);}
static int nextY;static pthread_mutex_t mu=PTHREAD_MUTEX_INITIALIZER;static V*Out;
I float zz(float x,float y){int X=x,Y=y;if(X<0||Y<0||X>=W-1||Y>=Hh-1)return 0;float u=x-X,w=y-Y;float*q=Z+Y*W+X;return mx(mx(q[0],q[1],u),mx(q[W],q[W+1],u),w);}
typedef struct{V p,c;float r;}Lg;static Lg lg[4];static int nl;static V ambU,ambF;static float zTop;
static int blocked(float x,float y,float z,V d,float mxd){float hl=hypotf(d.x,d.y);if(hl<1e-5f)return 0;V s=mul(d,1/hl);float t=.7f;while(t<mxd){float Zr=z+s.z*t;if(Zr>zTop)return 0;float X=x+s.x*t,Y=y+s.y*t;if(X<0||Y<0||X>=W||Y>=Hh)return 0;if(zz(X,Y)>Zr+.06f)return 1;t+=t<12?.8f:t<60?1.5f:3;}return 0;}
static void*wk(void*a){for(;;){pthread_mutex_lock(&mu);int y=nextY++;pthread_mutex_unlock(&mu);if(y>=Hh)return a;for(int x=0;x<W;x++){int i=y*W+x;R r={(u32)i*2654435761u+77u};rf(&r);rf(&r);float z=Z[i];float dx=(Z[y*W+(x<W-1?x+1:x)]-Z[y*W+(x?x-1:0)])*.5f,dy=(Z[(y<Hh-1?y+1:y)*W+x]-Z[(y?y-1:0)*W+x])*.5f;V n=nrm(v(-dx,-dy,1));V L=v(0,0,0),S=v(0,0,0);V P=v(x,y,z+.15f);
  for(int s=0;s<SPP;s++){for(int k=0;k<nl;k++){float q=2*PI*rf(&r),e=rf(&r)*2-1,w=sqrtf(1-e*e);V lp=add(lg[k].p,mul(v(w*cosf(q),w*sinf(q),e),lg[k].r));V d=sub(lp,P);float d2=dot(d,d)/(K*K*10000.f);d=nrm(d);float c=dot(n,d);if(c<=0)continue;if(blocked(x+.01f,y+.01f,z+.15f,d,900*K))continue;V E=mul(lg[k].c,1/(d2+.25f));L=add(L,mul(E,c));V hh=nrm(add(d,v(0,0,1)));float sp=powf(fmaxf(dot(n,hh),0),34);S=add(S,mul(E,sp*.5f));}
   float q=2*PI*rf(&r),e=rf(&r),w=sqrtf(e);V t=v(w*cosf(q),w*sinf(q),sqrtf(1-e));V b=nrm(add(n,mul(v(cosf(q)*w,sinf(q)*w,sqrtf(1-e)*.9f-.1f),1)));(void)t;if(b.z<.02f)b.z=.02f;if(!blocked(x+.01f,y+.01f,z+.15f,b,46*K)){float up=.5f-.5f*b.y;L=add(L,mix(ambF,ambU,up));}else L=add(L,mul(lg[0].c,.012f));}
  float k=1.f/SPP;Out[i]=add(had(Al[i],mul(L,k)),mul(S,k*.05f*Gl[i]));}}}
I float aces(float x){return cl((x*(2.51f*x+.03f))/(x*(2.43f*x+.59f)+.14f),0,1);}
int main(int c,char**a){wide=!strcmp(a[1],"wide");over=!strcmp(a[2],"over");K=atof(a[3]);SPP=atoi(a[4]);lit=over?0:7;float dw=wide?1080:390,dh=wide?800:746;W=dw*K;Hh=dh*K;
 // where things sit, in design points (the page uses the same numbers)
 if(wide){bx[nb++]=(Bx){44,32,362,172};bx[nb++]=(Bx){754,32,282,172};for(int i=0;i<6;i++)bx[nb++]=(Bx){44+i*168.f,710,152,66};}else{bx[nb++]=(Bx){28,18,334,150};for(int i=0;i<4;i++)bx[nb++]=(Bx){24+i*87.f,674,81,58};}
 fishY=wide?655:584;float q=over?1.55f:1;
 if(wide){wv[nw++]=(Wv){522,24*q,118,.15f,10};wv[nw++]=(Wv){552,34*q,140,.60f,20};wv[nw++]=(Wv){586,40*q,128,.05f,29};}
 else{wv[nw++]=(Wv){480,19*q,74,.15f,10};wv[nw++]=(Wv){503,27*q,88,.62f,20};wv[nw++]=(Wv){532,29*q,80,.10f,29};}
 if(wide){vt[nv++]=(Vt){150,330,46};vt[nv++]=(Vt){955,300,52};vt[nv++]=(Vt){900,430,34};vt[nv++]=(Vt){70,455,30};}else{vt[nv++]=(Vt){60,226,26};vt[nv++]=(Vt){340,246,28};vt[nv++]=(Vt){330,372,20};vt[nv++]=(Vt){44,380,20};}
 shOars=1;shSailYaw=-.62f;shThick=wide?2.4f:3.0f;shBelly=2.3;if(over){shTorn=1.3f;shOars=0;}ship();
 {float pit=over?.16f:0,hel=over?-.05f:-.03f;put(v(0,0,0),0,pit,hel);for(int i=0;i<nt;i++){T*t=ts+i;t->a=gp(t->a);t->e1=gd(t->e1);t->e2=gd(t->e2);}unput();}bvh();
 float ppm=wide?30.5f:18.6f;castShip(wide?572:over?201:193,wide?(over?488:497):(over?446:452),ppm,.76f,.13f);
 Z=malloc(W*Hh*4);Al=malloc(W*Hh*sizeof(V));Gl=malloc(W*Hh*4);Out=malloc(W*Hh*sizeof(V));
 for(int y=0;y<Hh;y++)for(int x=0;x<W;x++){int i=y*W+x;float X=(x+.5f)/K,Y=(y+.5f)/K,h,g;V k;base(X,Y,&h,&k,&g);if(sh[i]>-90){float cv=shc_[i];h=mx(h,sh[i],cv);k=sm[i]?scol[i]:k;g=.35f;}else{ // a dark moat round the ship, so it stands clear
   float m=0;int R=3*K;for(int j=-R;j<=R&&m<1;j+=2)for(int l=-R;l<=R;l+=2){int U=x+l,Q=y+j;if(U<0||Q<0||U>=W||Q>=Hh)continue;if(sh[Q*W+U]>-90&&sm[Q*W+U]!=ROPE){float e=1-hypotf(l,j)/(R+1);if(e>m)m=e;}}h-=3.5f*m;k=mul(k,1-.35f*m);}
   // lightning cut into the sky
   if(over&&sh[i]<-90&&Y<wv[0].y){for(int b=0;b<5;b++){ // one trunk and its branches, on each side
     static const float P[5][5]={{0,1,0,0,1},{0,.52f,0,1,.5f},{0,.70f,0,-1,.45f},{1,1,0,0,.8f},{1,.55f,0,1,.4f}};int sd=P[b][0];float bxx=wide?(sd?905:250):(sd?60:322),y0=wide?-2:172,y1=sd?(wide?330:330):(wide?455:425);float fk=P[b][3],ys=fk?y0+(y1-y0)*(P[b][1]-.18f):y0,ye=fk?ys+(y1-y0)*.34f:y1;if(Y<ys||Y>ye)continue;float st=15,s=(Y-y0)/st;int n=floorf(s);
     #define JX(m) (bxx+(h3(m,sd,5)-.5f)*(h3(m,sd,6)>.5f?30:13)-(m)*(sd?-.8f:1.3f))
     float u=s-n,ax=JX(n),bb=JX(n+1);if(fk){ax+=fk*(n-(ys-y0)/st)*9.5f+(h3(n,b,8)-.5f)*12;bb+=fk*(n+1-(ys-y0)/st)*9.5f+(h3(n+1,b,8)-.5f)*12;if(n*st+y0<ys)continue;}
     float sl=(bb-ax)/st,d=fabsf(X-mx(ax,bb,u))/sqrtf(1+sl*sl),wd=5.2f*P[b][4]*(1-.75f*(Y-ys)/(ye-ys));if(d<wd){h=mx(h,13,1-.55f*d/wd);k=v(.70,.64,.50);g=.5f;}}}
   over_(X,Y,&h,&k,&g,0);
   // small cuts of the gouge everywhere
   h+=.55f*(fbm(X*.22f,Y*.34f,301,2)-.5f);Z[i]=h;Al[i]=k;Gl[i]=g;}
 // wood inside the paint: year rings of one tree cut by the relief; paint rubbed off the high edges
 float*Bq=malloc(W*Hh*4);int Rb=2*K;for(int y=0;y<Hh;y++)for(int x=0;x<W;x++){float s=0;int n=0;for(int j=-Rb;j<=Rb;j+=2)for(int l=-Rb;l<=Rb;l+=2){int U=cl(x+l,0,W-1),Q=cl(y+j,0,Hh-1);s+=Z[Q*W+U];n++;}Bq[y*W+x]=Z[y*W+x]-s/n;}
 for(int y=0;y<Hh;y++)for(int x=0;x<W;x++){int i=y*W+x;float X=(x+.5f)/K,Y=(y+.5f)/K;float yy=Y+10*(fbm(X*.006f,Y*.02f,310,3)-.5f)*3;float r=hypotf(yy-dh*.62f,Z[i]*2.2f+60)+6*fbm(X*.012f,Y*.05f,312,3);float rg=fr(r/8.5f);float ring=.72f+.42f*ss(0,.75f,rg)*(1-ss(.86f,1,rg));float gr=ns(X*.10f,Y*3.1f,314)*.5f+ns(X*.035f,Y*1.3f,315)*.5f;float pore=ns(X*.16f,Y*5.5f,316)>.80f?.72f:1;float wd=ring*(.72f+.5f*gr)*pore;V raw=mul(v(.235,.130,.060),wd);V k=Al[i];float wear=ss(.5f,1.9f,Bq[i]+1.6f*(fbm(X*.11f,Y*.16f,320,4)-.52f));if(k.x<.02f)wear*=.2f;k=mul(k,.62f+.38f*wd+.10f);k=mix(k,mul(raw,1.25f),wear*.62f);float dirt=ss(.2f,-1.6f,Bq[i]);k=mul(k,1-.55f*dirt);
   float crack=0;for(int j=0;j<3;j++){float cy=dh*(.27f+.245f*j)+5*sinf(X*.011f+j*2)+2*fbm(X*.05f,j,330,3);float d=fabsf(Y-cy);if(d<1.1f&&0)crack=1-d/1.1f;}if(crack>0&&k.x>.018f){Z[i]-=2.2f*crack;k=mul(k,1-.7f*crack);}Al[i]=k;zTop=fmaxf(zTop,Z[i]);}
 for(int i=0;i<W*Hh;i++)Z[i]*=K;zTop*=K;
 if(over){lg[nl++]=(Lg){v(-.20f*W,wide?.20f*Hh:.34f*Hh,(wide?190:120)*K),wide?v(20,20.5,21.5):v(7.6,8.4,9.6),14*K};lg[nl++]=(Lg){v(1.06f*W,.80f*Hh,70*K),wide?v(14,3.2,.6):v(3.0,.75,.15),16*K};ambU=v(.20,.25,.31);ambF=v(.08,.09,.10);}
 else{lg[nl++]=(Lg){v(-.20f*W,wide?.33f*Hh:.42f*Hh,(wide?185:125)*K),wide?v(56,27,9.5):v(17.5,8.5,3.1),13*K};lg[nl++]=(Lg){v(1.10f*W,wide?.62f*Hh:.70f*Hh,(wide?150:95)*K),wide?v(21,8.4,2.5):v(5.2,2.1,.65),15*K};ambU=v(.22,.27,.33);ambF=v(.15,.11,.08);}
 pthread_t t[4];for(int i=0;i<4;i++)pthread_create(t+i,0,wk,0);for(int i=0;i<4;i++)pthread_join(t[i],0);
 FILE*f=fopen(a[5],"wb");fprintf(f,"P6 %d %d 255\n",W,Hh);R rr={5};for(int i=0;i<W*Hh;i++){V q=mul(Out[i],1.36f);float gr=1+(rf(&rr)-.5f)*.03f;u8 o[3];for(int k=0;k<3;k++)o[k]=cl(powf(aces((&q.x)[k]),1/2.2f)*gr*255+.5f,0,255);fwrite(o,1,3,f);}fclose(f);return 0;}
