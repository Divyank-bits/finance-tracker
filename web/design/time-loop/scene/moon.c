// Design A: the clock that hangs in the forest, seen from the front and lit from inside. moon big|last|next|over size samples threads texfolder out.bin [lit] [bare]
#include "rt.h"
#include "parts.h"
static V env(V d){float up=d.z,az=atan2f(d.x,-d.y);float k=ss(-.25f,.9f,up);V c=mv(v(.012,.020,.022),v(.34,.48,.50),k*k);float br=ss(.42f,.58f,fb3(v(d.x*5+2,d.y*5,d.z*5+5),4));c=mul(c,.3f+1.5f*br);c=add(c,mul(v(1.3,1.8,1.9),expf(-powf((az+1.0f)/.16f,2))*ss(-.5f,.6f,up)));c=add(c,mul(v(.5,.7,.72),expf(-powf((az-1.35f)/.10f,2))));return c;}
int main(int c,char**a){(void)c;char k=a[1][0];WW=HH=atoi(a[2]);int spp=atoi(a[3]),th=atoi(a[4]);char f[500];sprintf(f,"%s/moon.ppm",a[5]);ppm(1,f);
 int over=k=='o',lit=c>7?atoi(a[7]):over?0:k=='l'?8:k=='n'?12:49,bare=c>8;/* lit: how many panes glow; a last word leaves the hand out */float day=over?27:k=='l'?30:12;mat(DIFF,v(0,0,0),1,0);
 int mBr=mat(METAL,v(.58,.38,.15),.15,0);ma[mBr].fx=1;int mBr2=mat(METAL,v(.70,.47,.20),.09,0);ma[mBr2].fx=2;int mDk=mat(METAL,v(.11,.115,.11),.28,0);ma[mDk].fx=1;int mBl=mat(METAL,v(.020,.030,.055),.12,0);
 int mD=mat(TEX,v(.80,.77,.68),.05,.045);ma[mD].tex=1;ma[mD].fx=8;ma[mD].ts=.862f;float g=over?.16f:k=='l'?.30f:1;ma[mD].e=mul(over?v(.55,.86,.90):v(1.0,.90,.66),g*1.15f);
 int mA=mat(GLOW,v(.5,.22,.04),.06,.06);ma[mA].e=mul(v(2.7,1.16,.20),k=='l'?.6f:1);int mOff=mat(GLOW,v(.030,.050,.052),.06,.07);ma[mOff].e=v(.006,.011,.012);int mRu=mat(GLOW,v(.35,.06,.02),.1,.06);ma[mRu].e=v(2.6,.42,.07);
 int gh[9];for(int i=0;i<9;i++){gh[i]=mat(GHOST,v(.01,.015,.02),.5,0);ma[gh[i]].a=.52f-.05f*i;}
 // body: a deep turned frame
 begin();Cm=mBr2;{float q[][2]={{1.16,-.30},{1.18,-.10},{1.165,-.02},{1.13,.03},{1.115,.04},{1.11,.075},{1.085,.115},{1.05,.125},{1.03,.105},{1.022,.06},{1.0,.055},{.998,.0}};lathe(q,12,512);}Cm=mBr;torus(1.145f,.020f,.035f,512,14);Cm=mBr2;ringP(.862f,.882f,-.05f,.052f,.008f,400);
 Cm=mDk;{float q[][2]={{1.0,-.02},{.88,-.02}};lathe(q,2,256);}
 for(int i=0;i<30;i++){C=mX(cw(i*12),at(0,1.085f,.112f));Cm=i%5?mBr:mBr2;ball(v(0,0,0),i%5?.0105f:.019f);}C=at(0,0,0);
 // ring: 70 panes of glass, ₹1,000 each
 for(int i=0;i<70;i++){int sp=i<70-lit,ru=over&&(c>7?lit>0:i>=66);Cm=ru?mRu:sp?mOff:mA;float h=360.f/70*.41f*PI/180;C=cw((i+.5f)*360/70);float r0=.892f,r1=.990f,p[6][2]={{r0*sinf(h),r0*cosf(h)},{r1*sinf(h),r1*cosf(h)},{0,r1},{-r1*sinf(h),r1*cosf(h)},{-r0*sinf(h),r0*cosf(h)},{0,r0}};plate(p,6,0,.94f,-.01f,.034f,.011f);}C=at(0,0,0);
 Cm=mD;{float p[10][2];for(int i=0;i<10;i++){float t=i/9.f;p[i][0]=.864f*(1-t);p[i][1]=.015f+.05f*sinf(PI*.5f*t);}lathe(p,10,256);}int bd=end();put(bd,at(0,0,0));
 if(k!='n'&&!bare){begin();Cm=mBl;hand(.80f,.115f,1.5f);int h=end();put(h,cw(day*12));begin();Cm=mBr2;disc(.062f,.05f,.15f,.014f,64);Cm=mBl;disc(.022f,.14f,.165f,.007f,32);int cp_=end();put(cp_,at(0,0,0));}
 if(over&&!bare)for(int i=0;i<9;i++){begin();Cm=gh[i];hand(.80f,.108f-.003f*i,1.45f);int h=end();put(h,cw(day*12+(i+1)*(6.5f+i*.8f)));}
 finish();envf=env;amb[0]=v(.030,.044,.048);amb[1]=v(.004,.002,.001);amb[2]=v(.003,.0015,.0005);light(v(-5,4.5,5),v(0,0,0),.9,.9,v(26,35,37),0);light(v(3.5,-5,4),v(0,0,0),1.2,.5,v(5,3.6,1.7),1);
 // the picture looks straight at the face, a little from below
 look(v(0,-3.2,21),v(0,0,0),2*atanf(1.25f/21.24f)*180/PI,v(0,1,0));lensR=0;render(a[6],spp,1,th);return 0;}
