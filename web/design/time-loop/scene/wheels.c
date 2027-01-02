// the picked mix, drawn close: wheels in moss for Add, Charts, cards, budget and import.
// wheels top|gauge|saved|cards|import|floor W H samples seed threads texfolder out.bin   |   wheels gear|hand|bead|shroom ... N
#include "rt.h"
#include "parts.h"
static int over=0,nw;static struct{float x,y,r;int open;}wh[6];static int spr,strip;
static float gap(float x,float y){float d=9;for(int i=0;i<nw;i++)d=fminf(d,hypotf(x-wh[i].x,y-wh[i].y)-wh[i].r*1.05f);if(strip){float u=x*.616f-y*.788f,p=fabsf(x*.788f+y*.616f);d=fminf(d,fmaxf(p-.43f,fmaxf(.3f-u,u-2.28f)));}return d;}
static float wob(float x,float y){return fb3(v(x*1.1f+3,y*1.1f+8,1),3);}
static float ground(float x,float y){float d=gap(x,y),bump=(wob(x,y)-.40f)*.75f+.10f*ns3(v(x*3.2f,y*3.2f,4)),e=ss(-.10f,.55f,d);return -.235f+.06f*ns3(v(x*4,y*4,2))+e*(.05f+bump);}
static V env(V d){if(spr&&d.z<-.2f)return v(0,0,0);float up=d.z,az=atan2f(d.x,d.y);V lo=v(.010,.016,.012),sky=v(.50,.64,.68);float cn=fb3(v(d.x*3.1f+4,d.y*3.1f,d.z*3.1f),5);float k=ss(.30f,.78f,up+(cn-.5f)*.55f);float tr=ss(.50f,.60f,ns3(v(az*7.5f+20,up*1.2f,3)));k*=mx(1,.10f+.90f*tr,ss(.98f,.60f,up));float br=ss(.42f,.56f,fb3(v(d.x*8+2,d.y*8,d.z*8+5),4));k*=.05f+1.35f*br*br;V c=mv(lo,sky,k);{V s_=nrm(v(2.6,6.2,4.1));float g=dot(d,s_);c=add(c,mul(v(9.0,11.2,11.6),ss(.9905f,.9945f,g)));c=add(c,mul(v(1.1,1.4,1.5),ss(.86f,.98f,g)));}c=add(c,mul(sky,4.2f*ss(.045f,.0f,fabsf(up-.66f-.05f*sinf(az*5)))*ss(.9f,.3f,fabsf(az))));float wr=expf(-powf((az+1.15f)/.34f,2)-powf((up-.34f)/.13f,2));c=add(c,mul(v(3.0,1.75,.62),wr*(over?.25f:1.f)));if(spr){/* single things: a warm lamp on one side, the cold sky on the other */float s_=ss(-.55f,.55f,d.x*.7f-d.y*.7f);c=mul(had(c,mv(v(1.55f,1.12f,.66f),v(.62f,.66f,.66f),s_)),.35f+1.0f*(1-s_));c=add(c,mul(v(1.9f,1.25f,.55f),ss(.90f,.99f,dot(d,nrm(v(-.30f,.34f,1))))));}return c;}
static R r={99};static int mp[9],mb[5],mMoss,mWat;
static void moss(float X0,float Y0,float X1,float Y1){
 for(int i=0;i<9;i++){Cm=mMoss;int f=i>=6;mp[i]=mossP(i+3,f?60:34,f?.20f:.24f,f?.10f:.17f,f?.040f:.082f);}for(int i=0;i<5;i++){Cm=mMoss;mb[i]=mossP(i+40,i==4?330:150,.46f,i==4?.11f:.17f,i==4?.042f:.084f);}
 #define GN(x,y) nrm(v(ground(x-.12f,y)-ground(x+.12f,y),ground(x,y-.12f)-ground(x,y+.12f),.24f))
 for(int big=0;big<2;big++){float st=big?.36f:.165f;for(float y=Y0;y<Y1;y+=st)for(float x=X0;x<X1;x+=st){float px=x+(rf(&r)-.5f)*st*.9f,py=y+(rf(&r)-.5f)*st*.9f,d=gap(px,py);if(big?d<.50f:d>.45f)continue;int in=0;for(int i=0;i<nw;i++)if(wh[i].open&&hypotf(px-wh[i].x,py-wh[i].y)<wh[i].r)in=1;if(d<-.17f&&!in)continue;float z=ground(px,py),s=.85f+.5f*rf(&r);int fine=ns3(v(px*1.7f+40,py*1.7f,2))>.60f;if(in)s*=.78f;else if(d<.10f)s*=.9f;V g=GN(px,py),t=nrm(cross(v(0,1,0),g));X T={t,cross(g,t),g,v(px,py,z)};int m=big?(fine?mb[4]:mb[(int)(rf(&r)*3.99f)]):fine?mp[6+(int)(rf(&r)*2.99f)]:mp[(int)(rf(&r)*5.99f)];put(m,mX(T,mX(rz(rf(&r)*360),mX(rx((rf(&r)-.5f)*(big?8:26)),sc(s,s,s)))));}}}
// moss that has grown over the edge of a wheel
static void creep(int w,float a0,float a1,int n,float z){for(int i=0;i<n;i++){float t=mx(a0,a1,rf(&r))*PI/180,q=wh[w].r*(.97f+.16f*rf(&r)),s=.45f+.45f*rf(&r);put(mp[(i%3)?i%6:6+i%3],mX(at(wh[w].x+cosf(t)*q,wh[w].y+sinf(t)*q,z),mX(rz(rf(&r)*360),sc(s,s,s*.9f))));}}
static void shroom(float x,float y,float z,float H_,float q,int mS,int mC,int s){begin();Cm=mS;V b=v(0,0,0),m=v(.02f,.01f,H_*.6f),t=v(0,-.015f,H_+.05f);stick(b,m,q*.17f,q*.13f);stick(m,t,q*.13f,q*.10f);Cm=mC;C=mX(at(0,-.015f,H_+.05f),rx(-7+s*3));float p[12][2];for(int j=0;j<12;j++){float u=j/11.f;p[j][0]=q*cosf(PI*.5f*u);p[j][1]=q*(.80f*sinf(PI*.5f*u)-.15f);}p[11][0]=0;lathe(p,12,64);X S_=C;for(int j=0;j<40;j++){C=mX(S_,rz(j*9));tri(v(q*.96f,0,-q*.15f),v(0,0,q*.25f),v(0,0,-q*.02f));}int mm=end();put(mm,mX(at(x,y,z),rz(s*70)));}
static int dropm(void){begin();Cm=mWat;float q[14][2];for(int i=0;i<14;i++){float t=PI*.5f*i/13;q[i][0]=cosf(t);q[i][1]=powf(sinf(t),.85f)*.60f;}q[13][0]=0;lathe(q,14,36);return end();}
int main(int c,char**a){char*k=a[1];WW=atoi(a[2]);HH=atoi(a[3]);int spp=atoi(a[4]),seed=atoi(a[5]),th=atoi(a[6]);int N=c>9?atoi(a[9]):0;
 #define IS(s) !strcmp(k,s)
 int top=IS("top"),gauge=IS("gauge"),saved=IS("saved"),cards=IS("cards"),imp=IS("import"),flo=IS("floor");strip=imp;spr=!(top||gauge||saved||cards||imp||flo);r.s=99+spr*N*13;
 char f[500];sprintf(f,"%s/%s.ppm",a[7],gauge||saved?"plain":"enamel");ppm(1,f);sprintf(f,"%s/hub.ppm",a[7]);ppm(2,f);sprintf(f,"%s/paper.ppm",a[7]);ppm(3,f);
 mat(DIFF,v(0,0,0),1,0);
 int mEarth=mat(DIFF,v(.030,.022,.013),.5,.02);ma[mEarth].fx=7;mMoss=mat(LEAF,v(1,1,1),.35,.035);ma[mMoss].fx=5;int mStem=mat(DIFF,v(.07,.03,.012),.5,.03);
 int mBrass=mat(METAL,v(.66,.42,.16),.16,0);ma[mBrass].fx=1;int mBr2=mat(METAL,v(.82,.53,.20),.10,0);ma[mBr2].fx=2;int mPl=mat(METAL,v(.52,.38,.20),.12,0);ma[mPl].fx=4;int mBg=mat(METAL,v(.46,.41,.33),.14,0);ma[mBg].fx=3;
 int mIron=mat(METAL,v(.085,.090,.092),.30,0);ma[mIron].fx=1;int mOld=mat(METAL,v(.36,.33,.20),.24,0);ma[mOld].fx=1;int mSteel=mat(METAL,v(.60,.61,.62),.07,0);int mBlue=mat(METAL,v(.050,.085,.20),.10,0);int mRuby=mat(DIFF,v(.42,.008,.03),.05,.14);ma[mRuby].e=v(.05,.001,.004);
 int mEn=mat(TEX,v(.86,.80,.68),.03,.055);ma[mEn].tex=1;ma[mEn].fx=6;ma[mEn].ts=.875f;int mEs=mat(TEX,v(.62,.58,.48),.10,.04);ma[mEs].tex=2;ma[mEs].fx=6;ma[mEs].ts=.30f;
 int mAmb=mat(GLOW,v(.55,.22,.03),.05,.07);ma[mAmb].e=v(1.75,.70,.115);int mAm2=mat(GLOW,v(.40,.16,.03),.08,.06);ma[mAm2].e=v(.60,.23,.035);int mRust=mat(GLOW,v(.35,.06,.02),.1,.06);ma[mRust].e=v(1.9,.24,.04);
 int mGl=mat(GLASS,v(.90,.97,.96),1.47,0);ma[mGl].e=v(.022,.060,.064);mWat=mat(GLASS,v(.40,.56,.57),1.33,0);ma[mWat].e=v(.014,.021,.023);int mBr=mat(DIFF,v(.16,.070,.022),.4,.04),mBr3=mat(DIFF,v(.085,.040,.016),.4,.05);
 int mCap=mat(LEAF,v(.60,.36,.17),.3,.04),mSt2=mat(DIFF,v(.36,.24,.13),.4,.03);
 int mPap=mat(TEX,v(.86,.80,.68),.5,.01);ma[mPap].tex=3;ma[mPap].ts=1;
 int lit=70;
if(top||gauge||saved||imp){float s1=360.f/70;begin();Cm=mBr2;{float q[24][2]={{.958f,-.02f},{.960f,.070f},{.957f,.080f},{.950f,.086f},{.944f,.082f},{.940f,.074f},{.936f,.074f}};int k=7;for(int i=0;i<=10;i++){float t=PI*i/10;q[k][0]=.920f+.0155f*cosf(t);q[k++][1]=.076f+.0165f*sinf(t);}q[k][0]=.902f;q[k++][1]=.074f;q[k][0]=.895f;q[k++][1]=.092f;q[k][0]=.888f;q[k++][1]=.104f;q[k][0]=.885f;q[k++][1]=.104f;q[k][0]=.885f;q[k++][1]=0;lathe(q,k,420);}{X s=C;for(int i=0;i<30;i++){C=mX(s,mX(cw(i*12),at(0,.920f,.088f)));Cm=mSteel;ball(v(0,0,0),i%5?.0085f:.0145f);}C=s;Cm=mBr2;}Cm=mBrass;ringP(.862f,.886f,-.02f,.118f,.008f,360);Cm=mBr2;ringP(.512f,.545f,-.02f,.112f,.008f,240);{X s=C;for(int i=0;i<70;i++){int spent=i<70-lit;Cm=spent?(over&&i>=66?mRust:mIron):mAmb;C=mX(s,cw((i+.5f)*s1));tooth(.955f,1.046f,.0275f,.0f,spent?.078f:.088f,.007f);}C=s;}int w1=end();
 begin();Cm=mEn;{float p[12][2];for(int i=0;i<12;i++){float t=i/11.f;p[11-i][0]=mx(.545f,.862f,t);p[11-i][1]=.095f+.020f*sinf(PI*t);}lathe(p,12,256);}int dl=end();
 // the works inside
 begin();Cm=mPl;disc(.515f,-.06f,-.015f,.003f,128);
 struct{float x,y,r;int n,s;float z,a;int m;}g[]={{-.20f,.17f,.215f,48,5,.005f,7,0},{.19f,.20f,.165f,38,5,.022f,3,0},{.235f,-.115f,.150f,34,4,.006f,20,0},{0,0,.10f,20,0,.045f,0,1},{-.02f,.315f,.085f,18,0,.040f,10,1}};
 for(int i=0;i<5;i++){C=mX(at(g[i].x,g[i].y,g[i].z),rz(g[i].a));Cm=g[i].m?mSteel:mBr2;wheel(g[i].r,g[i].n,0,.018f,g[i].s?g[i].s:6,g[i].r*.2f,96);Cm=mSteel;disc(.014f,.0f,.06f,.004f,24);Cm=mRuby;C=mX(C,at(0,0,.030f));if(i<3){float q[6][2]={{.030f,-.02f},{.030f,.006f},{.024f,.012f},{.012f,.010f},{.006f,.004f},{0,.004f}};lathe(q,6,32);}C=at(0,0,0);}
 {C=at(-.175f,-.185f,.03f);Cm=mBr2;torus(.195f,.0135f,.02f,128,14);for(int i=0;i<2;i++){X s=C;C=mX(s,rz(25+i*90));float p[4][2]={{.012f,-.19f},{.012f,.19f},{-.012f,.19f},{-.012f,-.19f}};plate(p,4,0,0,.012f,.026f,.003f);C=s;}for(int i=0;i<14;i++){float t=i/14.f*2*PI;C=at(-.175f+cosf(t)*.214f,-.185f+sinf(t)*.214f,.05f);Cm=mBrass;ball(v(0,0,0),.0095f);}C=at(-.175f,-.185f,.065f);Cm=mBlue;V pv=v(0,0,0);for(int i=0;i<=420;i++){float t=i/420.f*5.5f*2*PI,q=.018f+.085f*i/420;V n=v(cosf(t)*q,sinf(t)*q,0);if(i)stick(pv,n,.0016f,.0016f);pv=n;}
  Cm=mBg;C=at(-.175f,-.185f,.085f);float p[8][2]={{.040f,-.03f},{.040f,.03f},{.0f,.055f},{-.16f,.060f},{-.26f,.040f},{-.27f,-.035f},{-.16f,-.045f},{0,-.050f}};plate(p,8,-.1f,0,0,.022f,.006f);Cm=mRuby;disc(.022f,.02f,.032f,.006f,32);C=at(0,0,0);Cm=mBlue;screwH(-.175f-.215f,-.185f,.108f,.022f,0);}
 {C=at(.10f,.29f,.055f);Cm=mBg;float p[10][2]={{.34f,-.10f},{.22f,.02f},{.10f,.10f},{-.06f,.13f},{-.16f,.10f},{-.17f,.045f},{-.08f,.03f},{.04f,-.015f},{.14f,-.09f},{.24f,-.18f}};plate(p,10,.06f,.045f,0,.024f,.006f);C=at(0,0,0);Cm=mBlue;screwH(-.01f,.375f,.08f,.020f,0);screwH(.33f,.17f,.08f,.020f,0);}
 C=at(0,0,0);Cm=mBr2;disc(.05f,0,.13f,.006f,48);int mv_=end();
 if(!saved||1){put(w1,at(0,0,0));put(dl,at(0,0,0));put(mv_,at(0,0,0));}wh[nw].r=1;wh[nw++].open=0;}

 // where things lie in each picture
 static V P4[1];float ca=144*PI/180;V day12=v(.920f*sinf(ca),.920f*cosf(ca),.088f);(void)P4;
 if(cards){float R_=.95f,h=2*PI*R_/48;for(int i=0;i<3;i++){V o=v((i-1)*2*R_,0,0);begin();X ro=cw(i==1?0:3.75f);C=ro;Cm=mBr2;ringP(R_*.80f,R_-h*.36f,-.02f,.10f,.010f,300);Cm=mBrass;ringP(R_*.775f,R_*.80f,-.02f,.118f,.006f,300);for(int t=0;t<48;t++){C=mX(ro,cw((t+.5f)*7.5f));Cm=mAmb;tooth(R_-h*.38f,R_+h*.36f,h*.27f,0,.092f,.008f);}X s=C=ro;for(int t=0;t<24;t++){C=mX(s,mX(cw(t*15),at(0,R_*.872f,.098f)));Cm=mSteel;ball(v(0,0,0),.011f);}
   int sp=5+i;for(int t=0;t<sp;t++){C=mX(s,cw(t*360.f/sp+11));Cm=mBr2;float p[8][2]={{.062f,.34f},{.036f,.48f},{.030f,.60f},{.052f,R_*.80f},{-.052f,R_*.80f},{-.030f,.60f},{-.036f,.48f},{-.062f,.34f}};plate(p,8,0,.55f,.02f,.072f,.008f);}C=at(0,0,0);Cm=mBrass;ringP(.335f,.385f,0,.125f,.010f,160);Cm=mPl;disc(.338f,0,.06f,.004f,96);int q=end();put(q,at(o.x,o.y,0));
   begin();Cm=mEs;ma[mEs].ts=.335f;{float p[6][2]={{.334f,.088f},{.28f,.104f},{.2f,.114f},{.12f,.119f},{.05f,.121f},{0,.121f}};lathe(p,6,160);}int e=end();put(e,at(o.x,o.y,0));begin();Cm=mBlue;hand(.285f,.140f,1.25f);Cm=mBr2;disc(.030f,.11f,.158f,.005f,40);int e2=end();put(e2,mX(at(o.x,o.y,0),cw(216-i*96)));wh[nw].x=o.x;wh[nw].y=o.y;wh[nw].r=R_;wh[nw++].open=1;}}
 if(saved){begin();Cm=mBlue;hand(.80f,.170f,1.25f);int h=end();put(h,cw(144));begin();Cm=mBrass;disc(.058f,.12f,.205f,.012f,64);Cm=mRuby;disc(.022f,.2f,.216f,.007f,32);h=end();put(h,at(0,0,0));
  int mNew=mat(GLOW,v(.6,.25,.04),.03,.10);ma[mNew].e=v(3.1,1.25,.17);int mOldB=mat(GLOW,v(.34,.12,.02),.05,.12);ma[mOldB].e=v(.34,.115,.012);begin();Cm=mBrass;C=at(day12.x,day12.y,day12.z);torus(.036f,.0085f,.004f,48,12);Cm=mNew;ball(v(0,0,.026f),.033f);h=end();put(h,at(0,0,0));int ds[]={1,3,4,6,7,9,10,11};for(int i=0;i<8;i++){float t=ds[i]*12*PI/180;begin();C=at(.92f*sinf(t),.92f*cosf(t),.088f);Cm=mBrass;torus(.029f,.007f,.003f,40,10);Cm=mOldB;ball(v(0,0,.020f),.026f);h=end();put(h,at(0,0,0));}}
 if(imp){// a statement goes in under the wheel
  begin();Cm=mPap;int A=14,B=60;
  #define PP(i,j) ({float u_=(i)/(float)A-.5f,t_=(j)/(float)B;float y_=.95f-1.9f*t_;v(u_*.80f,y_,-.045f+.10f*ss(.18f,.55f,t_)+.035f*sinf(t_*7.5f)*ss(.2f,.5f,t_)+.34f*powf(ss(.72f,1.06f,t_),2)+.012f*sinf(u_*5+t_*6));})
  for(int j=0;j<B;j++)for(int i=0;i<A;i++){V p=PP(i,j),q=PP(i+1,j),s=PP(i+1,j+1),t=PP(i,j+1);tri(p,s,q);tri(p,t,s);}int h=end();put(h,mX(cw(-38),at(0,-1.30f,0)));}
 if(!spr){float X0=-3.6f,X1=3.6f,Y0=-2.4f,Y1=3.4f;if(top||gauge)X0=Y0=-1.75f,X1=Y1=1.75f;if(flo)X0=-1.7f,X1=1.7f,Y0=-2.3f,Y1=2.3f;if(saved)X0=-2.8f,X1=2.4f,Y0=-2.4f,Y1=3.2f;
  begin();Cm=mEarth;{int n=170;float S=5;for(int j=0;j<n;j++)for(int i=0;i<n;i++){
   #define GP(i,j) ({float x_=((i)/(float)n-.5f)*2*S,y_=((j)/(float)n-.48f)*2*S;v(x_,y_,ground(x_,y_));})
   V p=GP(i,j),q=GP(i+1,j),s=GP(i+1,j+1),t=GP(i,j+1);tri(p,q,s);tri(p,s,t);}}int gr=end();put(gr,at(0,0,0));
  moss(X0,Y0,X1,Y1);if(top||gauge){creep(0,172,205,9,-.02f);creep(0,-62,-48,4,-.03f);}if(cards){creep(0,175,262,14,-.01f);creep(2,-80,-20,12,-.01f);creep(1,232,292,8,-.03f);}
  begin();int nn_=flo?260:420;for(int i=0;i<nn_;i++){float x=mx(X0,X1,rf(&r)),y=mx(Y0,Y1,rf(&r)),d=gap(x,y),t=rf(&r)*6.28f,l=.11f+.09f*rf(&r);if(d<.06f)continue;Cm=rf(&r)<.5f?mBr:mBr3;V e=v(cosf(t)*l,sinf(t)*l,(rf(&r)-.5f)*.10f),o=v(x,y,ground(x,y)+.15f+.05f*rf(&r));needle(sub(o,e),add(o,e),.0068f);}int ne=end();put(ne,at(0,0,0));
  int dm=dropm();for(int i=0;i<(nw?nw*210:0);i++){int w=i%nw;float t=rf(&r)*6.2832f,q,z;if(cards){q=rf(&r)<.5f?.33f*sqrtf(rf(&r)):.95f*(.81f+.11f*rf(&r));z=q<.34f?.119f-.28f*q*q:.099f;}else{q=sqrtf(mx(.56f*.56f,.94f*.94f,rf(&r)));if(q>.84f&&q<.90f)continue;z=q<.862f?.095f+.020f*sinf(PI*cl((q-.545f)/.317f,0,1)):.085f;}float s=.007f+.036f*powf(rf(&r),3.f);if(cards)s*=.8f;put(dm,mX(at(wh[w].x+cosf(t)*q,wh[w].y+sinf(t)*q,z-.001f),sc(s,s*(.85f+.3f*rf(&r)),s)));}
  begin();Cm=mWat;for(int i=0;i<420;i++){float x=mx(X0,X1,rf(&r)),y=mx(Y0,Y1,rf(&r));if(gap(x,y)<.05f)continue;ball(v(x,y,ground(x,y)+.16f+.07f*rf(&r)),.009f+.014f*rf(&r)*rf(&r));}int db=end();put(db,at(0,0,0));
  if(top||gauge){float q[][4]={{1.20f,-1.04f,.10f,.085f},{1.36f,-.90f,.06f,.06f},{1.12f,-1.22f,.05f,.05f}};for(int i=0;i<3;i++)shroom(q[i][0],q[i][1],ground(q[i][0],q[i][1])+.10f,q[i][2],q[i][3],mSt2,mCap,i);}
  if(imp)shroom(-1.02f,-.92f,ground(-1.02f,-.92f)+.06f,.26f,.08f,mSt2,mCap,1),shroom(-1.16f,-.80f,ground(-1.16f,-.80f)+.06f,.18f,.06f,mSt2,mCap,2);}
 // single things on nothing, for the app to place
 if(IS("gear")||IS("lamp")){float R_=N/56.f,h=2*PI/56;begin();X s=C;Cm=mBr2;ringP(R_-.155f,R_-h*.36f,-.02f,.10f,.010f,300);Cm=mBrass;ringP(R_-.175f,R_-.155f,-.02f,.116f,.006f,300);for(int t=0;t<N;t++){C=mX(s,cw((t+.5f)*360/N));Cm=k[0]=='l'?mAmb:mBr2;tooth(R_-h*.38f,R_+h*.36f,h*.27f,-.01f,.092f,.008f);}C=s;int sp=N<18?0:N<30?4:N<42?5:6;float hb=fmaxf(.150f,R_*.36f);if(!sp){Cm=mBr2;disc(R_-.15f,0,.05f,.004f,120);}for(int t=0;t<sp;t++){C=mX(s,cw(t*360.f/sp+N*7));Cm=mBr2;float a=hb*.8f,e=R_-.15f,w=.030f+R_*.030f;float p[4][2]={{w,a},{w*.72f,e},{-w*.72f,e},{-w,a}};plate(p,4,0,(a+e)/2,.01f,.070f,.008f);}C=s;Cm=mBrass;ringP(hb,hb+.030f,0,.125f,.009f,160);int q=end();put(q,at(0,0,0));begin();Cm=mEs;ma[mEs].ts=40;{float p[6][2]={{hb,.088f},{hb*.84f,.104f},{hb*.6f,.114f},{hb*.36f,.119f},{hb*.15f,.121f},{0,.121f}};lathe(p,6,160);}int e=end();put(e,at(0,0,0));}
 if(IS("hand")){begin();Cm=mBlue;hand(1,0,1.35f);int h=end();put(h,at(0,0,0));}
 if(IS("cap")){begin();Cm=mBr2;disc(.9f,-.3f,.25f,.10f,96);Cm=mRuby;disc(.34f,.2f,.36f,.06f,48);int h=end();put(h,at(0,0,0));}
 if(IS("bead")){int m=mat(GLOW,v(.6,.25,.04),.03,.10);ma[m].e=v(.95f,.29f,.030f);begin();Cm=m;ball(v(0,0,0),.95f);int h=end();put(h,at(0,0,0));}
 if(IS("loop")){int a_=mat(GLOW,v(.5,.22,.04),.2,.05),b_=mat(GLOW,v(.6,.25,.04),.03,.10);ma[a_].e=v(.22f,.070f,.007f);ma[b_].e=v(1.15f,.36f,.035f);begin();Cm=a_;for(int s_=0;s_<3;s_++){V pv=v(0,0,0);for(int i=0;i<=720;i++){float t=i/720.f*2*PI,w=t*26+s_*2*PI/3,q=.70f+.030f*cosf(w);V n=v(sinf(t)*q,cosf(t)*q,.030f*sinf(w));if(i)stick(pv,n,.031f,.031f);pv=n;}}Cm=b_;ball(v(0,.70f,.05f),.125f);int h=end();put(h,at(0,0,0));}
 if(IS("shroom")){shroom(0,0,0,.62f,.36f,mSt2,mCap,0);shroom(-.34f,.1f,0,.34f,.22f,mSt2,mCap,1);shroom(.30f,-.05f,0,.24f,.17f,mSt2,mCap,2);Cm=mMoss;int p=mossP(3,40,.5f,.13f,.07f);put(p,at(0,0,0));}
 finish();envf=env;sund=nrm(v(2.6,6.2,4.1));
 light(v(2.6,6.2,4.1),v(0,0,0),1.1,.9,v(44,56,58),0);light(v(-2.5,-1.5,8.0),v(0,-.3,0),1.8,1.8,v(1.9,2.6,2.8),0);light(v(-5.2,1.6,1.9),v(0,0,.1),.35,.5,v(46,25,8.5),1);if(spr)light(v(-3,-6,7),v(0,0,0),2,2,v(3,3.4,3.3),0);
 amb[0]=v(.036,.054,.058);amb[1]=v(.010,.006,.003);amb[2]=v(.006,.003,.001);
 #define HALF(w,d) (2*atanf((w)/(d))*180/PI)
 if(top||gauge){look(v(0,0,15.1f),v(0,0,.1f),HALF(1.30f,15.f),v(0,1,0));lensR=.06f;}
 if(flo){look(v(0,0,12),v(0,0,0),HALF(1.9f,12.f),v(0,1,0));lensR=.1f;}
 if(cards){look(v(0,-5.2,7.9),v(0,-.10f,0),20.6,v(0,0,1));lensR=.06f;}
 if(saved){look(v(1.50f,-2.62f,1.80f),v(.40f,-.62f,.06f),25.0f,v(0,0,1));lensR=.040f;focD=dot(sub(day12,cE),cF);}
 if(imp){look(v(1.35f,-5.0f,6.2f),v(.60f,-.84f,0),17.2f,v(0,0,1));lensR=.05f;}
 if(spr){float h=1,cy=0;if(IS("gear")||IS("lamp"))h=N/56.f+.085f;if(IS("hand")){h=.665f;cy=.355f;}if(IS("shroom")){look(v(0,-22,4),v(0,0,.42f),HALF(.56f,22.3f),v(0,0,1));}else look(v(0,cy,30),v(0,cy,0),HALF(h,29.9f),v(0,1,0));lensR=0;}
 proj(v(0,0,.1),"centre");proj(day12,"day 12");proj(v(0,1,.1),"top");proj(v(-1.9f,-.95f,.1f),"card1 low");proj(v(-.95f,0,.1f),"between");
 render(a[8],spp,seed,th);return 0;}
