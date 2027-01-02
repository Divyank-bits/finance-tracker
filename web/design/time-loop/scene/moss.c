// Design C: three toothed wheels lying in wet moss. moss phone|wide now|over W H samples seed threads texfolder out.bin
#include "rt.h"
#include "parts.h"
static V cA,cB;static float rA=.5f;static int over,wide;
static float wob(float x,float y){return fb3(v(x*1.1f+3,y*1.1f+8,1),3);}
static float gap(float x,float y){float a=sqrtf(x*x+y*y)-1.05f,b=hypotf(x-cA.x,y-cA.y)-rA*1.06f,c=hypotf(x-cB.x,y-cB.y)-rA*1.06f;return fminf(a,fminf(b,c));}
static float ground(float x,float y){float d=gap(x,y),a=hypotf(x-cA.x,y-cA.y)-rA*1.06f,bump=(wob(x,y)-.40f)*.75f+.10f*ns3(v(x*3.2f,y*3.2f,4));float e=ss(-.10f,.55f,d);float h=-.235f+.06f*ns3(v(x*4,y*4,2))+e*(.05f+bump);if(a<0)h+=.03f;h+=.16f*ss(1.2f,4.2f,y);return h;}
static V env(V d){float up=d.z,az=atan2f(d.x,d.y);V lo=v(.010,.016,.012),sky=v(.50,.64,.68);float cn=fb3(v(d.x*3.1f+4,d.y*3.1f,d.z*3.1f),5);float k=ss(.30f,.78f,up+(cn-.5f)*.55f);float tr=ss(.50f,.60f,ns3(v(az*7.5f+20,up*1.2f,3)));k*=mx(1,.10f+.90f*tr,ss(.98f,.60f,up));float br=ss(.42f,.56f,fb3(v(d.x*8+2,d.y*8,d.z*8+5),4));k*=.05f+1.35f*br*br;V c=mv(lo,sky,k);{V s_=nrm(v(2.6,6.2,4.1));float g=dot(d,s_);c=add(c,mul(v(9.0,11.2,11.6),ss(.9905f,.9945f,g)));c=add(c,mul(v(1.1,1.4,1.5),ss(.86f,.98f,g)));}c=add(c,mul(sky,4.2f*ss(.045f,.0f,fabsf(up-.66f-.05f*sinf(az*5)))*ss(.9f,.3f,fabsf(az))));float wr=expf(-powf((az+1.15f)/.34f,2)-powf((up-.34f)/.13f,2));return add(c,mul(v(3.0,1.75,.62),wr*(over?.25f:1.f)));}
int main(int c,char**a){(void)c;wide=a[1][0]=='w';over=a[2][0]=='o';WW=atoi(a[3]);HH=atoi(a[4]);int spp=atoi(a[5]),seed=atoi(a[6]),th=atoi(a[7]);char f[500];sprintf(f,"%s/enamel.ppm",a[8]);ppm(1,f);sprintf(f,"%s/small.ppm",a[8]);ppm(2,f);R r={99};
 mat(DIFF,v(0,0,0),1,0);
 int mEarth=mat(DIFF,v(.030,.022,.013),.5,.02);ma[mEarth].fx=7;int mMoss=mat(LEAF,v(1,1,1),.35,.035);ma[mMoss].fx=5;int mStem=mat(DIFF,v(.07,.03,.012),.5,.03);
 int mBrass=mat(METAL,v(.66,.42,.16),.16,0);ma[mBrass].fx=1;int mBr2=mat(METAL,v(.82,.53,.20),.10,0);ma[mBr2].fx=2;int mPl=mat(METAL,v(.52,.38,.20),.12,0);ma[mPl].fx=4;int mBg=mat(METAL,v(.46,.41,.33),.14,0);ma[mBg].fx=3;
 int mIron=mat(METAL,v(.085,.090,.092),.30,0);ma[mIron].fx=1;int mOld=mat(METAL,v(.36,.33,.20),.24,0);ma[mOld].fx=1;int mSteel=mat(METAL,v(.60,.61,.62),.07,0);int mBlue=mat(METAL,v(.050,.085,.20),.10,0);int mRuby=mat(DIFF,v(.42,.008,.03),.05,.14);ma[mRuby].e=v(.05,.001,.004);
 int mEn=mat(TEX,v(.86,.80,.68),.03,.055);ma[mEn].tex=1;ma[mEn].fx=6;ma[mEn].ts=.875f;int mEs=mat(TEX,v(.62,.58,.48),.10,.04);ma[mEs].tex=2;ma[mEs].fx=6;ma[mEs].ts=.30f;
 int mAmb=mat(GLOW,v(.55,.22,.03),.05,.07);ma[mAmb].e=v(1.75,.70,.115);int mAm2=mat(GLOW,v(.40,.16,.03),.08,.06);ma[mAm2].e=v(.60,.23,.035);int mRust=mat(GLOW,v(.35,.06,.02),.1,.06);ma[mRust].e=v(1.9,.24,.04);
 int mGl=mat(GLASS,v(.90,.97,.96),1.47,0);ma[mGl].e=v(.022,.060,.064);int mWat=mat(GLASS,v(.40,.56,.57),1.33,0);ma[mWat].e=v(.014,.021,.023);int mBr=mat(DIFF,v(.16,.070,.022),.4,.04),mBr3=mat(DIFF,v(.085,.040,.016),.4,.05);
 int mGh[6];for(int i=0;i<6;i++){mGh[i]=mat(GHOST,v(.030,.075,.090),.4,.05);ma[mGh[i]].a=.60f-.085f*i;}
 int mCap=mat(LEAF,v(.60,.36,.17),.3,.04),mSt2=mat(DIFF,v(.36,.24,.13),.4,.03);
 float ang=wide?66:32;float D=1+rA;cA=v(-sinf(ang*PI/180)*D,-cosf(ang*PI/180)*D,0);cB=v(sinf((ang+(wide?6:2))*PI/180)*D,-cosf((ang+(wide?6:2))*PI/180)*D,0);
 int lit=over?0:49;
 // the great wheel: 70 teeth, each one ₹1,000
 float s1=360.f/70;begin();Cm=mBr2;{float q[24][2]={{.958f,-.02f},{.960f,.070f},{.957f,.080f},{.950f,.086f},{.944f,.082f},{.940f,.074f},{.936f,.074f}};int k=7;for(int i=0;i<=10;i++){float t=PI*i/10;q[k][0]=.920f+.0155f*cosf(t);q[k++][1]=.076f+.0165f*sinf(t);}q[k][0]=.902f;q[k++][1]=.074f;q[k][0]=.895f;q[k++][1]=.092f;q[k][0]=.888f;q[k++][1]=.104f;q[k][0]=.885f;q[k++][1]=.104f;q[k][0]=.885f;q[k++][1]=0;lathe(q,k,420);}{X s=C;for(int i=0;i<30;i++){C=mX(s,mX(cw(i*12),at(0,.920f,.088f)));Cm=mSteel;ball(v(0,0,0),i%5?.0085f:.0145f);}C=s;Cm=mBr2;}Cm=mBrass;ringP(.862f,.886f,-.02f,.118f,.008f,360);Cm=mBr2;ringP(.512f,.545f,-.02f,.112f,.008f,240);{X s=C;for(int i=0;i<70;i++){int spent=i<70-lit;Cm=spent?(over&&i>=66?mRust:mIron):mAmb;C=mX(s,cw((i+.5f)*s1));tooth(.955f,1.046f,.0275f,.0f,spent?.078f:.088f,.007f);}C=s;}int w1=end();
 begin();Cm=mEn;{float p[12][2];for(int i=0;i<12;i++){float t=i/11.f;p[11-i][0]=mx(.545f,.862f,t);p[11-i][1]=.095f+.020f*sinf(PI*t);}lathe(p,12,256);}int dl=end();
 // the works inside
 begin();Cm=mPl;disc(.515f,-.06f,-.015f,.003f,128);
 struct{float x,y,r;int n,s;float z,a;int m;}g[]={{-.20f,.17f,.215f,48,5,.005f,7,0},{.19f,.20f,.165f,38,5,.022f,3,0},{.235f,-.115f,.150f,34,4,.006f,20,0},{0,0,.10f,20,0,.045f,0,1},{-.02f,.315f,.085f,18,0,.040f,10,1}};
 for(int i=0;i<5;i++){C=mX(at(g[i].x,g[i].y,g[i].z),rz(g[i].a));Cm=g[i].m?mSteel:mBr2;wheel(g[i].r,g[i].n,0,.018f,g[i].s?g[i].s:6,g[i].r*.2f,96);Cm=mSteel;disc(.014f,.0f,.06f,.004f,24);Cm=mRuby;C=mX(C,at(0,0,.030f));if(i<3){float q[6][2]={{.030f,-.02f},{.030f,.006f},{.024f,.012f},{.012f,.010f},{.006f,.004f},{0,.004f}};lathe(q,6,32);}C=at(0,0,0);}
 {C=at(-.175f,-.185f,.03f);Cm=mBr2;torus(.195f,.0135f,.02f,128,14);for(int i=0;i<2;i++){X s=C;C=mX(s,rz(25+i*90));float p[4][2]={{.012f,-.19f},{.012f,.19f},{-.012f,.19f},{-.012f,-.19f}};plate(p,4,0,0,.012f,.026f,.003f);C=s;}for(int i=0;i<14;i++){float t=i/14.f*2*PI;C=at(-.175f+cosf(t)*.214f,-.185f+sinf(t)*.214f,.05f);Cm=mBrass;ball(v(0,0,0),.0095f);}C=at(-.175f,-.185f,.065f);Cm=mBlue;V pv=v(0,0,0);for(int i=0;i<=420;i++){float t=i/420.f*5.5f*2*PI,q=.018f+.085f*i/420;V n=v(cosf(t)*q,sinf(t)*q,0);if(i)stick(pv,n,.0016f,.0016f);pv=n;}
  Cm=mBg;C=at(-.175f,-.185f,.085f);float p[8][2]={{.040f,-.03f},{.040f,.03f},{.0f,.055f},{-.16f,.060f},{-.26f,.040f},{-.27f,-.035f},{-.16f,-.045f},{0,-.050f}};plate(p,8,-.1f,0,0,.022f,.006f);Cm=mRuby;disc(.022f,.02f,.032f,.006f,32);C=at(0,0,0);Cm=mBlue;screwH(-.175f-.215f,-.185f,.108f,.022f,0);}
 {C=at(.10f,.29f,.055f);Cm=mBg;float p[10][2]={{.34f,-.10f},{.22f,.02f},{.10f,.10f},{-.06f,.13f},{-.16f,.10f},{-.17f,.045f},{-.08f,.03f},{.04f,-.015f},{.14f,-.09f},{.24f,-.18f}};plate(p,10,.06f,.045f,0,.024f,.006f);C=at(0,0,0);Cm=mBlue;screwH(-.01f,.375f,.08f,.020f,0);screwH(.33f,.17f,.08f,.020f,0);}
 C=at(0,0,0);Cm=mBr2;disc(.05f,0,.13f,.006f,48);int mv_=end();
 // hand
 float day=over?27:12;begin();Cm=mBlue;hand(.80f,.185f,1.25f);int hd=end();begin();Cm=mBrass;disc(.058f,.12f,.205f,.012f,64);Cm=mRuby;disc(.022f,.2f,.216f,.007f,32);int cap=end();
 put(w1,at(0,0,0));put(dl,at(0,0,0));put(mv_,at(0,0,0));put(hd,cw(day*12));put(cap,at(0,0,0));
 if(over)for(int i=0;i<6;i++){begin();Cm=mGh[i];hand(.80f,.150f-.0045f*i,1.25f);int g_=end();put(g_,cw(day*12+(i+1)*(11.5f+i*.8f)));}
 // last month's wheel: old, dim, four last teeth still warm. next month's wheel: only glass
 float s2=360.f/35;for(int k=0;k<2;k++){V o=k?cB:cA;float al=atan2f(o.x,o.y)*180/PI;if(al<0)al+=360;float u=al/s1-.5f,rho=al+180-s2*(1-(u-floorf(u)));begin();int m=k?mGl:mOld;Cm=m;float h=2*PI*rA/35;X ro=cw(rho);C=ro;float zt=k?.082f:.075f;ringP(rA*.80f,rA-h*.36f,0,zt,.008f,220);
  for(int i=0;i<35;i++){C=mX(ro,cw((i+.5f)*s2));float ca=fmodf((i+.5f)*s2+rho+720,360);int on=ca>360-(k?6:4)*s2;Cm=k?mGl:(on?mAm2:mOld);tooth(rA-h*.38f,rA+h*.34f,h*.27f,0,zt,.006f);}
  for(int i=0;i<5;i++){C=mX(ro,cw(i*72+20));Cm=k?mGl:mBrass;float p[8][2]={{.030f,.16f},{.018f,.24f},{.020f,.32f},{.036f,rA*.815f},{-.036f,rA*.815f},{-.020f,.32f},{-.018f,.24f},{-.030f,.16f}};plate(p,8,0,.28f,.008f,zt-.010f,.006f);}C=at(0,0,0);
  if(k){Cm=mGl;disc(.17f,0,zt+.012f,.014f,96);}else{Cm=mBrass;ringP(.298f*.66f,.235f,0,.098f,.008f,128);disc(.20f,0,.08f,.004f,96);}int q=end();put(q,at(o.x,o.y,0));
  if(!k){begin();Cm=mEs;ma[mEs].ts=.205f;{float p[5][2]={{.198f,.084f},{.15f,.092f},{.1f,.096f},{.05f,.098f},{0,.098f}};lathe(p,5,128);}int e=end();put(e,at(o.x,o.y,0));begin();Cm=mBlue;hand(.165f,.118f,2.1f);Cm=mBrass;disc(.02f,.09f,.132f,.004f,32);int e2=end();put(e2,at(o.x,o.y,0));}}
 // forest floor
 begin();Cm=mEarth;{int N=170;float S=wide?7.5f:5;for(int j=0;j<N;j++)for(int i=0;i<N;i++){
   #define GP(i,j) ({float x_=((i)/(float)N-.5f)*2*S,y_=((j)/(float)N-.42f)*2*S;v(x_,y_,ground(x_,y_));})
   V p=GP(i,j),q=GP(i+1,j),s=GP(i+1,j+1),t=GP(i,j+1);tri(p,q,s);tri(p,s,t);}}int gr=end();put(gr,at(0,0,0));
 int mp[9],mb[5];for(int i=0;i<9;i++){Cm=mMoss;int fine=i>=6;mp[i]=mossP(i+3,fine?60:34,fine?.20f:.24f,fine?.10f:.17f,fine?.040f:.082f);}for(int i=0;i<5;i++){Cm=mMoss;mb[i]=mossP(i+40,i==4?330:150,.46f,i==4?.11f:.17f,i==4?.042f:.084f);}
 float X0=wide?4.6f:2.6f,Y0=-3.0f,Y1=wide?6.2f:5.2f;
 #define GN(x,y) nrm(v(ground(x-.12f,y)-ground(x+.12f,y),ground(x,y-.12f)-ground(x,y+.12f),.24f))
 for(int big=0;big<2;big++){float st=big?.36f:.165f;for(float y=Y0;y<Y1;y+=st)for(float x=-X0-(y+3)*.25f;x<X0+(y+3)*.25f;x+=st){float px=x+(rf(&r)-.5f)*st*.9f,py=y+(rf(&r)-.5f)*st*.9f,d=gap(px,py),dA=hypotf(px-cA.x,py-cA.y);if(big?d<.62f:d>.55f)continue;int inB=hypotf(px-cB.x,py-cB.y)<rA,inA=dA<rA;if(d<-.17f&&!inB&&!inA)continue;if(inA&&dA<.24f)continue;float z=ground(px,py),s=.85f+.5f*rf(&r);int fine=ns3(v(px*1.7f+40,py*1.7f,2))>.60f;if(inA||inB)s*=.80f;else if(d<.10f)s*=.9f;V g=GN(px,py),t=nrm(cross(v(0,1,0),g));X T={t,cross(g,t),g,v(px,py,z)};int m=big?(fine?mb[4]:mb[(int)(rf(&r)*3.99f)]):fine?mp[6+(int)(rf(&r)*2.99f)]:mp[(int)(rf(&r)*5.99f)];put(m,mX(T,mX(rz(rf(&r)*360),mX(rx((rf(&r)-.5f)*(big?8:26)),sc(s,s,s)))));}}
 // moss that climbs over last month's wheel
 for(int i=0;i<26;i++){float t=(205+rf(&r)*120)*PI/180,q=rA*(.90f+.22f*rf(&r)),s=.5f+.45f*rf(&r);put(mp[(i%3)?i%6:6+i%3],mX(at(cA.x+cosf(t)*q,cA.y+sinf(t)*q,.02f),mX(rz(rf(&r)*360),sc(s,s,s*.9f))));}
 // fallen needles and small twigs
 begin();Cm=mBr;for(int i=0;i<(wide?900:560);i++){float x=(rf(&r)-.5f)*2*X0,y=mx(-2.6f,wide?4:3.5f,rf(&r)),d=gap(x,y),t=rf(&r)*6.28f,l=.11f+.09f*rf(&r);if(d<.0f&&rf(&r)<.93f)continue;float z=d<0?.125f:ground(x,y)+.15f+.05f*rf(&r);if(hypotf(x,y)<.56f)continue;if(d<0&&hypotf(x,y)>1)continue;Cm=rf(&r)<.5f?mBr:mBr3;V e=v(cosf(t)*l,sinf(t)*l,d<0?0:(rf(&r)-.5f)*.10f);needle(sub(v(x,y,z),e),add(v(x,y,z),e),.0068f);}int ne=end();put(ne,at(0,0,0));
 // rain: beads on enamel, brass, glass and leaf tips
 begin();int dm;C=at(0,0,0);Cm=mWat;np=mesh0;dm=({begin();Cm=mWat;float q[14][2];for(int i=0;i<14;i++){float t=PI*.5f*i/13;q[i][0]=cosf(t);q[i][1]=powf(sinf(t),.85f)*.60f;}q[13][0]=0;lathe(q,14,36);end();});
 for(int i=0;i<250;i++){float t=rf(&r)*6.2832f,q=sqrtf(mx(.56f*.56f,.94f*.94f,rf(&r))),s=.008f+.050f*powf(rf(&r),2.6f);if(q>.84f&&q<.90f)continue;float z=q<.862f?.095f+.020f*sinf(PI*cl((q-.545f)/.317f,0,1)):.085f;put(dm,mX(at(cosf(t)*q,sinf(t)*q,z-.001f),sc(s,s*(.85f+.3f*rf(&r)),s)));}
 for(int k=0;k<2;k++)for(int i=0;i<60;i++){V o=k?cB:cA;float t=rf(&r)*6.2832f,q=rf(&r)<.3f?.17f*sqrtf(rf(&r)):rA*(.82f+.12f*rf(&r)),s=.005f+.018f*powf(rf(&r),2.5f);put(dm,mX(at(o.x+cosf(t)*q,o.y+sinf(t)*q,q<.2f?.096f:(k?.082f:.075f)),sc(s,s,s)));}
 begin();Cm=mWat;for(int i=0;i<(wide?700:420);i++){float x=(rf(&r)-.5f)*2*X0,y=mx(-2.5f,wide?3.6f:3.f,rf(&r));if(gap(x,y)<.05f)continue;ball(v(x,y,ground(x,y)+.16f+.07f*rf(&r)),.010f+.016f*rf(&r)*rf(&r));}int db=end();put(db,at(0,0,0));
 // little mushrooms
 {float mpz[][4]={{-1.02f,1.02f,.34f,.085f},{-1.20f,.93f,.26f,.065f},{-1.13f,1.22f,.42f,.10f},{1.32f,.62f,.24f,.06f},{1.45f,.74f,.33f,.08f}};for(int i=0;i<5;i++){float x=mpz[i][0]*(wide?1.12f:1),y=mpz[i][1],H_=mpz[i][2],q=mpz[i][3],z=ground(x,y);begin();Cm=mSt2;V b=v(0,0,0),m=v(.02f,.01f,H_*.6f),t=v(.0f,-.015f,H_+.05f);stick(b,m,.0105f,.009f);stick(m,t,.009f,.0075f);Cm=mCap;C=mX(at(0,-.015f,H_+.05f),rx(-7+i*3));float p[12][2];for(int j=0;j<12;j++){float u=j/11.f;p[j][0]=q*cosf(PI*.5f*u);p[j][1]=q*(.80f*sinf(PI*.5f*u)-.15f);}p[11][0]=0;lathe(p,12,48);X s=C;for(int j=0;j<22;j++){C=mX(s,rz(j*360.f/22));tri(v(q*.95f,0,-q*.15f),v(0,0,q*.25f),v(0,0,-q*.02f));}int mm=end();put(mm,mX(at(x,y,z+.05f),rz(i*70)));}}
 // old roots at the back
 static V rtp[400],rta[400];static float rtr[400];int nrt=0;
 {int rb=({begin();Cm=mEarth;V pts[3][7]={{{-3.6,1.5,-.1},{-2.5,2.05,.32},{-1.3,2.35,.38},{-.2,2.75,.30},{.9,3.25,.34},{2.0,3.9,.6},{3.2,4.6,1.2}},{{3.9,1.35,-.1},{2.7,2.0,.22},{1.9,2.75,.34},{1.2,3.3,.42},{.9,3.9,.7},{.7,4.6,1.2},{.5,5.4,2.}},{{-2.9,3.7,.2},{-1.8,3.6,.4},{-.7,3.75,.5},{.2,4.1,.8},{.5,4.6,1.2},{.6,5,1.6},{.6,5.6,2.2}}};float rr[3]={.25f,.20f,.24f};for(int k=0;k<3;k++)for(int i=0;i<6;i++)for(int s=0;s<8;s++){float t0=s/8.f,t1=(s+1)/8.f;V A=pts[k][i],B=pts[k][i+1],P0=i?pts[k][i-1]:A,P3=i<5?pts[k][i+2]:B;
    #define CR(t) ({float a_=t;V r_;for(int z_=0;z_<3;z_++){float p0=(&P0.x)[z_],p1=(&A.x)[z_],p2=(&B.x)[z_],p3=(&P3.x)[z_];(&r_.x)[z_]=.5f*(2*p1+(p2-p0)*a_+(2*p0-5*p1+4*p2-p3)*a_*a_+(3*p1-p0-3*p2+p3)*a_*a_*a_);}r_;})
    V u=CR(t0),w=CR(t1);float q0=rr[k]*(.65f+.55f*(i+t0)/6+.25f*ns3(v(i+t0,k*9,1))),q1=rr[k]*(.65f+.55f*(i+t1)/6+.25f*ns3(v(i+t1,k*9,1)));stick(u,w,q0*.82f,q1*.82f);V ax=nrm(sub(w,u)),sd=nrm(cross(ax,v(0,0,1))),uu=cross(sd,ax);for(int j=0;j<9;j++){float a0=j*.698f+(i+t0)*.35f+ns3(v(j*5,i+t0,k))*1.1f,a1=j*.698f+(i+t1)*.35f+ns3(v(j*5,i+t1,k))*1.1f;float e0=q0*(.30f+.12f*ns3(v(j*3,(i+t0)*2,2))),e1=q1*(.30f+.12f*ns3(v(j*3,(i+t1)*2,2)));stick(add(u,add(mul(sd,cosf(a0)*q0*.80f),mul(uu,sinf(a0)*q0*.80f))),add(w,add(mul(sd,cosf(a1)*q1*.80f),mul(uu,sinf(a1)*q1*.80f))),e0,e1);}if(nrt<400){rtp[nrt]=u;rtr[nrt]=q0;rta[nrt++]=ax;}}end();});put(rb,at(0,0,-.05f));for(int i=0;i<nrt;i++)for(int j=0;j<2;j++){if(ns3(v(i*.35f,j*7,3))<.34f)continue;float e=(rf(&r)-.5f)*1.5f;V sd=nrm(cross(rta[i],v(0,0,1))),uu=nrm(add(v(0,0,cosf(e)),mul(sd,sinf(e)))),t=nrm(cross(v(0,1,0),uu));float s=.5f+.4f*rf(&r);X T={t,cross(uu,t),uu,add(rtp[i],mul(uu,rtr[i]*.96f-.08f))};put(mp[6+(int)(rf(&r)*2.99f)],mX(T,mX(rz(rf(&r)*360),sc(s,s,s*.8f))));}}
 finish();envf=env;sund=nrm(v(2.6,6.2,4.1));
 // light: a cold opening in the trees behind, soft sky above, a last warm gleam from the left
 light(v(2.6,6.2,4.1),v(0,0,0),1.1,.9,mul(v(44,56,58),over?.8f:1),0);light(v(-2.5,-1.5,8.0),v(0,-.3,0),1.8,1.8,v(1.9,2.6,2.8),0);light(v(-5.2,1.6,1.9),v(0,0,.1),.35,.5,v(46,25,8.5),1);
 amb[0]=v(.036,.054,.058);amb[1]=v(.010,.006,.003);amb[2]=v(.006,.003,.001);
 if(!wide){look(v(0,-5.6,8.6),v(0,-.32f,.05),27.0,v(0,0,1));shy=-.012f;}else{look(v(0,-7.4,7.6),v(0,-.30f,.05),18.6,v(0,0,1));}
 lensR=.085f;focD=len(sub(v(0,-.45f,.1f),cE))*1.0f;{V e=sub(v(0,-.35f,.1f),cE);focD=dot(e,cF);}
 proj(v(0,0,.1),"great");proj(v(0,1.05,.1),"top");proj(v(0,-1.05,.1),"bottom");proj(v(1.05,0,.1),"right");proj(cA,"last");proj(cB,"next");proj(add(cA,v(0,-rA,0)),"last low");proj(add(cB,v(0,-rA,0)),"next low");
 render(a[9],spp,seed,th);return 0;}
