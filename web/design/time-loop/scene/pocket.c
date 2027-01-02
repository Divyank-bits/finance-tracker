// Design B: one pocket watch, lit for the engraver (only light and shape are used). pocket now|last|over size samples threads texfolder out.bin
#include "rt.h"
#include "parts.h"
static V env(V d){float up=d.y*.8f+d.z*.3f,az=d.x;float k=ss(-.5f,.9f,up-.35f*az);V c=mv(v(.03,.03,.03),v(1.05,1.05,1.05),k);c=mul(c,.5f+.9f*ss(.35f,.65f,ns3(v(d.x*4+3,d.y*4,d.z*4))));c=add(c,mul(v(1.6,1.6,1.6),expf(-powf((az+.45f)/.12f,2))*ss(-.3f,.4f,d.y)));return c;}
int main(int c,char**a){(void)c;fine=1;char k=a[1][0];WW=HH=atoi(a[2]);int spp=atoi(a[3]),th=atoi(a[4]);char f[500];sprintf(f,"%s/moon.ppm",a[5]);ppm(1,f);int over=k=='o',lit=over?0:k=='l'?8:49;float day=over?27:k=='l'?30:12;mat(DIFF,v(0,0,0),1,0);
 int mD=mat(TEX,v(.86,.86,.86),.1,.02);ma[mD].tex=1;ma[mD].ts=.862f; /*1*/int mB=mat(METAL,v(.80,.80,.80),.10,0);/*2*/int mA=mat(DIFF,v(.9,.9,.9),.2,.04);/*3*/int mS=mat(DIFF,v(.10,.10,.10),.2,.04);/*4*/int mH=mat(DIFF,v(.01,.01,.01),.2,.05);/*5*/int mP=mat(METAL,v(.78,.78,.78),.14,0);/*6*/int mR=mat(DIFF,v(.5,.5,.5),.2,.04);/*7*/
 begin();Cm=mB;{float q[][2]={{1.02,-.42},{1.14,-.36},{1.20,-.22},{1.215,-.08},{1.20,.0},{1.165,.03},{1.16,.05},{1.15,.085},{1.11,.125},{1.055,.135},{1.02,.11},{1.008,.06},{1.0,.05},{.998,.0}};lathe(q,14,512);}ringP(.862f,.884f,-.05f,.052f,.008f,400);{float q[][2]={{1.0,-.02},{.88,-.02}};Cm=mS;lathe(q,2,256);}
 for(int i=0;i<70;i++){int sp=i<70-lit,ru=over&&i>=66;Cm=ru?mR:sp?mS:mA;float h=360.f/70*.42f*PI/180;C=cw((i+.5f)*360/70);float r0=.892f,r1=.990f,p[6][2]={{r0*sinf(h),r0*cosf(h)},{r1*sinf(h),r1*cosf(h)},{0,r1},{-r1*sinf(h),r1*cosf(h)},{-r0*sinf(h),r0*cosf(h)},{0,r0}};plate(p,6,0,.94f,-.01f,.034f,.011f);}C=at(0,0,0);
 Cm=mD;{float p[10][2];for(int i=0;i<10;i++){float t=i/9.f;p[i][0]=.864f*(1-t);p[i][1]=.015f+.05f*sinf(PI*.5f*t);}lathe(p,10,256);}
 // neck, winding crown and ring to hang it by
 Cm=mP;C=mX(at(0,1.19f,-.16f),rx(-90));{float q[][2]={{.150,-.03},{.145,.02},{.105,.05},{.095,.10},{.110,.13},{.118,.15},{.09,.165}};lathe(q,7,96);}C=mX(at(0,1.35f,-.16f),rx(-90));{float q[][2]={{.10,0},{.155,.02},{.165,.05},{.165,.14},{.150,.175},{.09,.20},{0,.21}};lathe(q,7,96);for(int i=0;i<30;i++){float t=i*2*PI/30;stick(v(cosf(t)*.166f,sinf(t)*.166f,.035f),v(cosf(t)*.166f,sinf(t)*.166f,.15f),.0105f,.0105f);}}
 C=mX(at(0,1.53f,-.16f),sc(1,1.02f,1));torus(.27f,.034f,0,200,20);C=at(0,0,0);ball(v(.20f,1.33f,-.16f),.050f);ball(v(-.20f,1.33f,-.16f),.050f);
 int bd=end();put(bd,at(0,0,0));begin();Cm=mH;hand(.80f,.115f,1.7f);Cm=mB;disc(.066f,.05f,.15f,.014f,64);int h=end();put(h,cw(day*12));finish();envf=env;amb[0]=v(.16,.16,.16);amb[1]=amb[2]=v(0,0,0);light(v(-5,6,6),v(0,0,0),.6,.6,v(95,95,95),0);light(v(6,-3,6),v(0,0,0),1.5,1.5,v(2,2,2),0);
 look(v(0,.28f,26),v(0,.28f,0),2*atanf(1.62f/25.9f)*180/PI,v(0,1,0));render(a[6],spp,1,th);return 0;}
