// Our own small path tracer: triangles, balls and sticks, copies of meshes, real lights. Nothing is downloaded.
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include <pthread.h>
typedef struct{float x,y,z;}V;typedef unsigned u32;typedef unsigned char u8;
#define PI 3.14159265f
#define G 3
static inline V v(float x,float y,float z){V a={x,y,z};return a;}
static inline V add(V a,V b){return v(a.x+b.x,a.y+b.y,a.z+b.z);}static inline V sub(V a,V b){return v(a.x-b.x,a.y-b.y,a.z-b.z);}
static inline V mul(V a,float k){return v(a.x*k,a.y*k,a.z*k);}static inline V had(V a,V b){return v(a.x*b.x,a.y*b.y,a.z*b.z);}
static inline float dot(V a,V b){return a.x*b.x+a.y*b.y+a.z*b.z;}static inline V cross(V a,V b){return v(a.y*b.z-a.z*b.y,a.z*b.x-a.x*b.z,a.x*b.y-a.y*b.x);}
static inline float len(V a){return sqrtf(dot(a,a));}static inline V nrm(V a){return mul(a,1/sqrtf(dot(a,a)+1e-30f));}
static inline float cl(float a,float l,float h){return a<l?l:a>h?h:a;}static inline float mx(float a,float b,float t){return a+(b-a)*t;}static inline V mv(V a,V b,float t){return add(mul(a,1-t),mul(b,t));}
static inline float ss(float a,float b,float x){x=cl((x-a)/(b-a),0,1);return x*x*(3-2*x);}static inline float lum(V a){return .3f*a.x+.55f*a.y+.15f*a.z;}
typedef struct{u32 s;}R;static inline float rf(R*r){r->s^=r->s<<13;r->s^=r->s>>17;r->s^=r->s<<5;return (r->s>>8)*(1.f/16777216.f);}
static inline float h3(int x,int y,int z){u32 h=x*374761393u+y*668265263u+z*974634777u;h=(h^(h>>13))*1274126177u;h^=h>>16;h*=2654435761u;return ((h^(h>>15))>>8)/16777216.f;}
static float ns3(V p){int X=floorf(p.x),Y=floorf(p.y),Z=floorf(p.z);float u=p.x-X,w=p.y-Y,t=p.z-Z;u=u*u*(3-2*u);w=w*w*(3-2*w);t=t*t*(3-2*t);
 #define HH_(a,b,c) h3(X+a+(Z+c)*57,Y+b,Z+c)
 return mx(mx(mx(HH_(0,0,0),HH_(1,0,0),u),mx(HH_(0,1,0),HH_(1,1,0),u),w),mx(mx(HH_(0,0,1),HH_(1,0,1),u),mx(HH_(0,1,1),HH_(1,1,1),u),w),t);}
static float fb3(V p,int o){float a=0,k=.5f,s=0;for(int i=0;i<o;i++){a+=k*ns3(p);s+=k;p=v(p.x*2.03f+3.1f,p.y*2.03f+1.7f,p.z*2.03f+5.3f);k*=.5f;}return a/s;}
static inline V hx(u32 h){V c=v((h>>16&255)/255.f,(h>>8&255)/255.f,(h&255)/255.f);return v(powf(c.x,2.2f),powf(c.y,2.2f),powf(c.z,2.2f));}
// where a thing stands: three axes (with size) and a point
typedef struct{V a,b,c,o;}X;
static inline V xd(const X*m,V p){return add(mul(m->a,p.x),add(mul(m->b,p.y),mul(m->c,p.z)));}static inline V xp(const X*m,V p){return add(xd(m,p),m->o);}
static X mX(X m,X n){X r;r.a=xd(&m,n.a);r.b=xd(&m,n.b);r.c=xd(&m,n.c);r.o=xp(&m,n.o);return r;}
static X at(float x,float y,float z){X m={{1,0,0},{0,1,0},{0,0,1},{x,y,z}};return m;}
static X rz(float d){float a=d*PI/180,c=cosf(a),s=sinf(a);X n={{c,s,0},{-s,c,0},{0,0,1},{0,0,0}};return n;}
static X rx(float d){float a=d*PI/180,c=cosf(a),s=sinf(a);X n={{1,0,0},{0,c,s},{0,-s,c},{0,0,0}};return n;}
static X ry(float d){float a=d*PI/180,c=cosf(a),s=sinf(a);X n={{c,0,-s},{0,1,0},{s,0,c},{0,0,0}};return n;}
static X sc(float x,float y,float z){X n={{x,0,0},{0,y,0},{0,0,z},{0,0,0}};return n;}
static X inv(X m){V r0=cross(m.b,m.c),r1=cross(m.c,m.a),r2=cross(m.a,m.b);float d=1/dot(m.a,r0);r0=mul(r0,d);r1=mul(r1,d);r2=mul(r2,d);X n;n.a=v(r0.x,r1.x,r2.x);n.b=v(r0.y,r1.y,r2.y);n.c=v(r0.z,r1.z,r2.z);n.o=v(-dot(r0,m.o),-dot(r1,m.o),-dot(r2,m.o));return n;}
// materials
enum{DIFF,LEAF,METAL,GLASS,TEX,GLOW,GHOST,BARK,EARTH};
typedef struct{int t,tex,fx;V c,e;float ro,coat,a,ts;}M;static M ma[96];static int nm;
static int mat(int t,V c,float ro,float coat){M*m=&ma[nm];memset(m,0,sizeof*m);m->t=t;m->c=c;m->ro=ro;m->coat=coat;m->a=1;m->ts=1;return nm++;}
typedef struct{int w,h;u8*d;}Im;static Im tx[8];
static void ppm(int i,const char*f){FILE*p=fopen(f,"rb");if(!p){fprintf(stderr,"no %s\n",f);exit(1);}int q;if(fscanf(p,"P6 %d %d %d",&tx[i].w,&tx[i].h,&q)!=3)exit(1);fgetc(p);size_t n=(size_t)tx[i].w*tx[i].h*3;tx[i].d=malloc(n);if(fread(tx[i].d,1,n,p)!=n)exit(1);fclose(p);}
// shapes
typedef struct{V a,b,c,na,nb,nc;float r,r2;short k,m;}P;static P*ps;static int np,cp;
static P*pn(void){if(np==cp){cp=cp?cp*2:4096;ps=realloc(ps,cp*sizeof(P));}P*p=&ps[np++];memset(p,0,sizeof*p);return p;}
static X C={{1,0,0},{0,1,0},{0,0,1},{0,0,0}};static int Cm;
static void tri(V a,V b,V c){P*p=pn();p->a=xp(&C,a);p->b=xp(&C,b);p->c=xp(&C,c);p->na=p->nb=p->nc=nrm(cross(sub(p->b,p->a),sub(p->c,p->a)));p->m=Cm;}
static void trn(V a,V b,V c,V x,V y,V z){tri(a,b,c);P*p=&ps[np-1];p->na=nrm(xd(&C,x));p->nb=nrm(xd(&C,y));p->nc=nrm(xd(&C,z));}
static void ball(V o,float r){P*p=pn();p->k=1;p->a=xp(&C,o);p->r=r*len(C.a);p->m=Cm;}
static void stick(V a,V b,float r,float r2){P*p=pn();p->k=2;p->a=xp(&C,a);p->b=xp(&C,b);p->r=r*len(C.a);p->r2=r2*len(C.a);p->m=Cm;}
typedef struct{V lo;int l;V hi;int n;}N_;
typedef struct{int p0,p1,root;V lo,hi;}Mesh;static Mesh ms[256];static int nms;
typedef struct{X f,i;int m,seed;V lo,hi;}In;static In*is;static int ni,ci;
static N_*nd;static int nn,cn,*ix,cix;
typedef struct{V lo,hi;}B_;static B_*bb;
static inline V vmin(V a,V b){return v(fminf(a.x,b.x),fminf(a.y,b.y),fminf(a.z,b.z));}static inline V vmax(V a,V b){return v(fmaxf(a.x,b.x),fmaxf(a.y,b.y),fmaxf(a.z,b.z));}
static inline float ar(V l,V h){V e=sub(h,l);return e.x*e.y+e.y*e.z+e.z*e.x;}
static int build(int a,int n,int leaf){if(nn==cn){cn=cn?cn*2:8192;nd=realloc(nd,cn*sizeof(N_));}int me=nn++;V lo=v(1e9,1e9,1e9),hi=mul(lo,-1),cl_=lo,ch=hi;for(int i=0;i<n;i++){B_*b=&bb[ix[a+i]];lo=vmin(lo,b->lo);hi=vmax(hi,b->hi);V c=add(b->lo,b->hi);cl_=vmin(cl_,c);ch=vmax(ch,c);}
 nd[me].lo=lo;nd[me].hi=hi;nd[me].l=a;nd[me].n=n;if(n<=leaf)return me;V e=sub(ch,cl_);int ax=e.x>e.y?(e.x>e.z?0:2):(e.y>e.z?1:2);float E=(&e.x)[ax],L=(&cl_.x)[ax];int k=n/2;
 if(E>1e-9f){enum{BN=16};V bl[BN],bh[BN];int bc[BN]={0};for(int i=0;i<BN;i++){bl[i]=v(1e9,1e9,1e9);bh[i]=v(-1e9,-1e9,-1e9);}
  #define BIN(q) ({B_*b_=&bb[q];int z_=(((&b_->lo.x)[ax]+(&b_->hi.x)[ax])-L)/E*BN;z_>BN-1?BN-1:z_<0?0:z_;})
  for(int i=0;i<n;i++){int q=ix[a+i],z=BIN(q);bc[z]++;bl[z]=vmin(bl[z],bb[q].lo);bh[z]=vmax(bh[z],bb[q].hi);}float ra[BN];V l=v(1e9,1e9,1e9),h=mul(l,-1);int c=0;for(int i=BN-1;i>0;i--){l=vmin(l,bl[i]);h=vmax(h,bh[i]);c+=bc[i];ra[i]=c?c*ar(l,h):0;}
  l=v(1e9,1e9,1e9);h=mul(l,-1);c=0;float best=1e30;int bi=-1;for(int i=0;i<BN-1;i++){l=vmin(l,bl[i]);h=vmax(h,bh[i]);c+=bc[i];if(!c||c==n)continue;float s=c*ar(l,h)+ra[i+1];if(s<best){best=s;bi=i;}}
  if(bi>=0){int i=a,j=a+n-1;while(i<=j){if(BIN(ix[i])<=bi)i++;else{int t=ix[i];ix[i]=ix[j];ix[j]=t;j--;}}k=i-a;}}
 if(k<=0||k>=n)k=n/2;int l=build(a,k,leaf),r=build(a+k,n-k,leaf);nd[me].l=l;nd[me].n=-r;return me;}
static int mesh0;
static void begin(void){mesh0=np;C=at(0,0,0);}
static int end(void){Mesh*m=&ms[nms];m->p0=mesh0;m->p1=np;int n=np-mesh0;bb=realloc(bb,np*sizeof(B_));V L=v(1e9,1e9,1e9),H=mul(L,-1);if(nn==0)nn=0;ix=realloc(ix,(cix+n)*4);for(int i=mesh0;i<np;i++){P*p=&ps[i];V l,h;if(p->k==0){l=vmin(p->a,vmin(p->b,p->c));h=vmax(p->a,vmax(p->b,p->c));}else if(p->k==1){l=sub(p->a,v(p->r,p->r,p->r));h=add(p->a,v(p->r,p->r,p->r));}else{float r=fmaxf(p->r,p->r2);l=sub(vmin(p->a,p->b),v(r,r,r));h=add(vmax(p->a,p->b),v(r,r,r));}V k=v(1e-5,1e-5,1e-5);bb[i].lo=sub(l,k);bb[i].hi=add(h,k);L=vmin(L,l);H=vmax(H,h);ix[cix+i-mesh0]=i;}int a=cix;cix+=n;m->root=build(a,n,3);m->lo=L;m->hi=H;C=at(0,0,0);return nms++;}
static int put(int m,X f){if(ni==ci){ci=ci?ci*2:1024;is=realloc(is,ci*sizeof(In));}In*q=&is[ni];q->f=f;q->i=inv(f);q->m=m;q->seed=ni*7+13;q->lo=v(1e9,1e9,1e9);q->hi=mul(q->lo,-1);for(int i=0;i<8;i++){V p=xp(&f,v(i&1?ms[m].hi.x:ms[m].lo.x,i&2?ms[m].hi.y:ms[m].lo.y,i&4?ms[m].hi.z:ms[m].lo.z));q->lo=vmin(q->lo,p);q->hi=vmax(q->hi,p);}return ni++;}
static int top,cit;static void finish(void){bb=realloc(bb,ni*sizeof(B_));ix=realloc(ix,(cix+ni)*4);for(int i=0;i<ni;i++){bb[i].lo=is[i].lo;bb[i].hi=is[i].hi;ix[cix+i]=i;}top=build(cix,ni,2);fprintf(stderr,"%d shapes, %d copies, %d nodes\n",np,ni,nn);}
typedef struct{float t,u,w;int p,in;V n,q;}Hit;
static inline int pi_(const P*p,V o,V d,float tm,Hit*h){if(p->k==0){V e1=sub(p->b,p->a),e2=sub(p->c,p->a),q=cross(d,e2);float D=dot(e1,q);if(fabsf(D)<1e-14f)return 0;D=1/D;V s=sub(o,p->a);float u=dot(s,q)*D;if(u<0||u>1)return 0;V r=cross(s,e1);float w=dot(d,r)*D;if(w<0||u+w>1)return 0;float t=dot(e2,r)*D;if(t<1e-4f||t>=tm)return 0;h->t=t;h->u=u;h->w=w;return 1;}
 float a=dot(d,d);if(p->k==1){V s=sub(o,p->a);float b=dot(s,d),c=dot(s,s)-p->r*p->r,q=b*b-a*c;if(q<0)return 0;q=sqrtf(q);float t=(-b-q)/a;if(t<1e-4f)t=(-b+q)/a;if(t<1e-4f||t>=tm)return 0;h->t=t;return 1;}
 // round cone (stick with two sizes), after simple geometry
 V ba=sub(p->b,p->a),oa=sub(o,p->a),ob=sub(o,p->b);float il=1/sqrtf(a);V rd=mul(d,il);float ra=p->r,rb=p->r2,rr=ra-rb;float m0=dot(ba,ba),m1=dot(ba,oa),m2=dot(ba,rd),m3=dot(rd,oa),m5=dot(oa,oa),m6=dot(ob,rd),m7=dot(ob,ob);float d2=m0-rr*rr,k2=d2-m2*m2,k1=d2*m3-m1*m2+m2*rr*ra,k0=d2*m5-m1*m1+m1*rr*ra*2-m0*ra*ra;float hh=k1*k1-k0*k2;if(hh>=0&&fabsf(k2)>1e-12f){float t=(-sqrtf(hh)-k1)/k2,y=m1-ra*rr+t*m2;if(y>0&&y<d2){t*=il;if(t<1e-4f||t>=tm)return 0;h->t=t;return 1;}}
 float h1=m3*m3-m5+ra*ra,h2=m6*m6-m7+rb*rb,t=1e9;if(h1>0){float z=-m3-sqrtf(h1);if(z>1e-4f)t=z;}if(h2>0){float z=-m6-sqrtf(h2);if(z>1e-4f&&z<t)t=z;}t*=il;if(t>=tm||t>1e8f)return 0;h->t=t;return 1;}
static inline float bx(const N_*n,V o,V iv,float tm){float a0=(n->lo.x-o.x)*iv.x,a1=(n->hi.x-o.x)*iv.x,b0=(n->lo.y-o.y)*iv.y,b1=(n->hi.y-o.y)*iv.y,c0=(n->lo.z-o.z)*iv.z,c1=(n->hi.z-o.z)*iv.z;float a=fmaxf(fmaxf(fminf(a0,a1),fminf(b0,b1)),fmaxf(fminf(c0,c1),0)),b=fminf(fminf(fmaxf(a0,a1),fmaxf(b0,b1)),fminf(fmaxf(c0,c1),tm));return a>b?1e30f:a;}
static inline V iv_(V d){return v(1/(fabsf(d.x)<1e-12f?1e-12f:d.x),1/(fabsf(d.y)<1e-12f?1e-12f:d.y),1/(fabsf(d.z)<1e-12f?1e-12f:d.z));}
static int thru(int m){int t=ma[m].t;return t==GLASS||t==GLOW||t==GHOST;}
static int trace(V o,V d,float tm,Hit*h,int any){int st[64],sp=0;h->t=tm;h->p=-1;V iv=iv_(d);int c=top;if(bx(&nd[c],o,iv,tm)>1e29f)return 0;for(;;){N_*n=&nd[c];if(n->n>0){for(int i=0;i<n->n;i++){int I=ix[n->l+i];In*q=&is[I];N_ z;z.lo=q->lo;z.hi=q->hi;if(bx(&z,o,iv,h->t)>1e29f)continue;V O=xp(&q->i,o),D=xd(&q->i,d),iw=iv_(D);int s2[64],s=0,e=ms[q->m].root;if(bx(&nd[e],O,iw,h->t)>1e29f)continue;for(;;){N_*w=&nd[e];if(w->n>0){for(int j=0;j<w->n;j++){int p=ix[w->l+j];if(any&&thru(ps[p].m)){if(ma[ps[p].m].t!=GLASS)continue;if(pi_(&ps[p],O,D,h->t,h)){u32 b;memcpy(&b,&h->t,4);b*=2654435761u;h->t=tm;if((b>>20&255)<62)return 1;}continue;}if(pi_(&ps[p],O,D,h->t,h)){if(any)return 1;h->p=p;h->in=I;}}}else{int l=w->l,r=-w->n;float a=bx(&nd[l],O,iw,h->t),b=bx(&nd[r],O,iw,h->t);if(a>b){float t=a;a=b;b=t;int k=l;l=r;r=k;}if(a<1e29f){if(b<1e29f)s2[s++]=r;e=l;continue;}}if(!s)break;e=s2[--s];}}}
  else{int l=n->l,r=-n->n;float a=bx(&nd[l],o,iv,h->t),b=bx(&nd[r],o,iv,h->t);if(a>b){float t=a;a=b;b=t;int k=l;l=r;r=k;}if(a<1e29f){if(b<1e29f)st[sp++]=r;c=l;continue;}}if(!sp)break;c=st[--sp];}
 if(h->p<0)return 0;if(any)return 0;In*q=&is[h->in];P*p=&ps[h->p];V O=xp(&q->i,o),D=xd(&q->i,d);h->q=add(O,mul(D,h->t));V n;if(p->k==0)n=add(mul(p->na,1-h->u-h->w),add(mul(p->nb,h->u),mul(p->nc,h->w)));else if(p->k==1)n=sub(h->q,p->a);else{V ba=sub(p->b,p->a);float t=cl(dot(sub(h->q,p->a),ba)/dot(ba,ba),0,1);n=sub(h->q,add(p->a,mul(ba,t)));}
 X*i=&q->i;h->n=nrm(v(i->a.x*n.x+i->a.y*n.y+i->a.z*n.z,i->b.x*n.x+i->b.y*n.y+i->b.z*n.z,i->c.x*n.x+i->c.y*n.y+i->c.z*n.z));return 1;}
// lights
typedef struct{V o,a,b,n,L;float A;int g;}Lt;static Lt li[32];static int nl;
static void light(V p,V t,float w,float h,V L,int g){V z=nrm(sub(t,p)),u=fabsf(z.z)>.95f?v(0,1,0):v(0,0,1),x=nrm(cross(u,z)),y=cross(z,x);Lt*l=&li[nl++];l->o=p;l->a=mul(x,w);l->b=mul(y,h);l->n=z;l->L=L;l->A=4*w*h;l->g=g;}
static V amb[G];static V(*envf)(V d);
static V cdir(V n,R*r){float a=2*PI*rf(r),z=rf(r),q=sqrtf(z);V t=fabsf(n.x)>.5f?v(0,1,0):v(1,0,0),b=nrm(cross(n,t));t=cross(b,n);return nrm(add(add(mul(t,cosf(a)*q),mul(b,sinf(a)*q)),mul(n,sqrtf(1-z))));}
static V gau(R*r,float s){float a=2*PI*rf(r),q=s*sqrtf(-2*logf(1-rf(r)*.9999f)),z=s*(rf(r)+rf(r)+rf(r)-1.5f)*1.4f;return v(cosf(a)*q,sinf(a)*q,z);}
static V texel(Im*i,float u,float w){float fx=cl(u*i->w-.5f,0,i->w-1.01f),fy=cl(w*i->h-.5f,0,i->h-1.01f);int X=fx,Y=fy;float a=fx-X,b=fy-Y;V s={0,0,0};for(int j=0;j<2;j++)for(int k=0;k<2;k++){u8*D=i->d+3*((size_t)(Y+j)*i->w+X+k);s=add(s,mul(v(D[0],D[1],D[2]),(k?a:1-a)*(j?b:1-b)/255));}return v(powf(s.x,2.2f),powf(s.y,2.2f),powf(s.z,2.2f));}
// skin of each material: colour, roughness, small bumps. fx: 1 tarnish 2 brushed rings 3 stripes 4 pearl plate 5 moss 6 enamel with fine cracks
static void skin(M*m,const Hit*h,V x,V*n,V*c,float*ro,float*coat){V q=h->q;int s=is[h->in].seed;*c=m->c;*ro=m->ro;*coat=m->coat;switch(m->fx){
 case 1:{float a=fb3(v(x.x*3+9,x.y*3,x.z*3+2),5),b=fb3(v(x.x*17,x.y*17,x.z*17+7),3);float k=ss(.40f,.68f,a*.7f+b*.35f);*c=mv(*c,had(*c,v(.20,.26,.24)),k*.85f);*c=mul(*c,.75f+.4f*b);*ro=mx(*ro,.42f,k);float e=.0f;V g=v(ns3(mul(x,60))-.5f,ns3(add(mul(x,60),v(9,3,1)))-.5f,ns3(add(mul(x,60),v(2,8,5)))-.5f);*n=nrm(add(*n,mul(g,.06f+.16f*k+e)));break;}
 case 2:{float r=sqrtf(q.x*q.x+q.y*q.y);float k=ns3(v(r*190,atan2f(q.y,q.x)*1.2f,3));V rad=nrm(v(q.x,q.y,0));V w=xd(&is[h->in].f,rad);*n=nrm(add(*n,mul(nrm(w),(k-.5f)*.16f)));float b=fb3(v(x.x*4,x.y*4,x.z*4+4),4);*c=mul(*c,.70f+.5f*b);*ro=*ro*(.7f+.8f*b);break;}
 case 3:{float u=q.x*.8f+q.y*.6f,k=u*15;k-=floorf(k);V w=xd(&is[h->in].f,v(.8,.6,0));*n=nrm(add(*n,mul(nrm(w),(k-.5f)*.30f)));*c=mul(*c,.85f+.25f*ns3(mul(x,8)));break;}
 case 4:{float g=.062f;int A=floorf(q.x/g),B=floorf(q.y/g);float best=9;V bd=v(0,0,0);for(int i=-1;i<2;i++)for(int j=-1;j<2;j++){V d=v(q.x-(A+i+.5f)*g,q.y-(B+j+.5f)*g,0);float l=sqrtf(d.x*d.x+d.y*d.y);float z=l+((A+i)*3+(B+j))%7*.0004f;if(z<best){best=z;bd=d;}}float l=len(bd)+1e-6f,k=sinf(l*900);V w=xd(&is[h->in].f,mul(bd,1/l));*n=nrm(add(*n,mul(w,k*.10f+l*2.2f)));*c=mul(*c,.8f+.3f*ns3(mul(x,6)));break;}
 case 5:{float t=h3(s,1,1),u=ns3(v(x.x*1.3f,x.y*1.3f,5)),z=cl((q.z+.02f)/.26f,0,1);V a=mv(v(.045,.105,.020),v(.235,.340,.045),ss(.2f,.8f,u*.75f+t*.35f));V dry=v(.24,.16,.045);a=mv(a,dry,ss(.72f,.95f,ns3(v(x.x*2.1f+7,x.y*2.1f,t*3))*.8f+t*.25f)*.7f);a=mul(a,.10f+1.25f*z*z);*c=mul(a,.75f+.5f*ns3(mul(x,30)));break;}
 case 6:{float e=1;V p=v(x.x*7+31,x.y*7+x.z*7,1);float a=fabsf(fb3(p,4)-.5f);e=ss(0,.006f,a);*c=mul(*c,.62f+.38f*e);float b=fb3(v(x.x*2.2f,x.y*2.2f+x.z*2,8),4);*c=had(*c,mv(v(1,1,1),v(.86,.78,.62),ss(.50f,.80f,b)*.5f));break;}
 case 8:{V p=v(q.x*1.5f+4.2f,q.y*1.5f+1.3f,2);float a=fb3(add(p,mul(v(ns3(mul(p,1.7f)),ns3(add(mul(p,1.7f),v(5,2,0))),0),.9f)),6);float sea=ss(.47f,.60f,a);*c=mv(v(1,1,1),v(.40,.46,.46),sea*.9f);*c=mul(*c,.84f+.28f*fb3(mul(q,9),4));for(int i=0;i<26;i++){float X_=h3(i,3,9)*2-1,Y=h3(i,4,9)*2-1,R_=.018f+.07f*h3(i,5,9)*h3(i,6,9),d=hypotf(q.x-X_,q.y-Y)/R_;if(d<1.5f){float e=expf(-powf((d-1)/.16f,2))*(.5f+.5f*((q.x-X_)*.7f+(q.y-Y)*.7f)/R_/fmaxf(d,.3f));*c=mul(*c,1+.16f*e-(d<1?.07f:0));}}float cr=fabsf(fb3(v(q.x*6+31,q.y*6,1),4)-.5f);*c=mul(*c,.80f+.20f*ss(0,.005f,cr));break;}
 case 7:{float a=fb3(v(x.x*9,x.y*9,x.z*2.2f),5);*c=mul(*c,.3f+1.4f*a);V g=v(ns3(v(x.x*26,x.y*26,x.z*6))-.5f,ns3(v(x.x*26+5,x.y*26,x.z*6))-.5f,ns3(v(x.x*26,x.y*26+9,x.z*6))-.5f);*n=nrm(add(*n,mul(g,.9f)));float mo=ss(.45f,.62f,fb3(v(x.x*2+4,x.y*2,x.z*1.5f),4))*ss(-.2f,.7f,n->z+.3f);*c=mv(*c,v(.045,.075,.014),mo);break;}
 }}
static float emi=1;static V sund;
static inline void pc(float*o,int g,V c,float lim){float m=fmaxf(c.x,fmaxf(c.y,c.z));if(!(m<1e6f))return;if(m>lim)c=mul(c,lim/m);o+=g*3;o[0]+=c.x;o[1]+=c.y;o[2]+=c.z;}
static float fogd=0;static int maxd=8;
static void path(V o,V d,float*ou,R*r){V th=v(1,1,1);int spec=1,diff=0,skip=0;float seen=0;for(int dep=0;dep<maxd;dep++){Hit h;float lim=dep?5:30;if(!trace(o,d,1e9f,&h,0)){if(spec)pc(ou,0,had(th,envf(d)),lim);else for(int g=0;g<G;g++)pc(ou,g,had(th,amb[g]),lim);return;}
  P*p=&ps[h.p];M*m=&ma[p->m];V x=add(o,mul(d,h.t)),n=h.n;seen+=h.t;
  if(m->t==GHOST){if(rf(r)>m->a){o=add(x,mul(d,1e-3f));if(++skip>60)return;dep--;continue;}}
  if(m->t==GLASS){int in=dot(n,d)>0;if(!in&&spec&&sund.z>0){V q=sub(d,mul(n,2*dot(d,n)));pc(ou,0,had(th,mul(v(4.6f,5.6f,5.8f),ss(.965f,.990f,dot(q,sund))*(m->ro>1.4f?.15f:1))),lim);}if(m->e.y>0&&!in&&spec)pc(ou,0,had(th,mul(m->e,.5f+1.6f*powf(1-fabsf(dot(n,d)),2))),lim);V N=in?mul(n,-1):n;float eta=in?m->ro:1/m->ro,ci=-dot(N,d),k=1-eta*eta*(1-ci*ci),F=1;if(k>0){float ct=sqrtf(k),a=(ci-eta*ct)/(ci+eta*ct),b=(eta*ci-ct)/(eta*ci+ct);F=(a*a+b*b)/2;}if(in)th=had(th,v(powf(m->c.x,h.t*8),powf(m->c.y,h.t*8),powf(m->c.z,h.t*8)));
   if(rf(r)<F){d=nrm(add(d,mul(N,2*ci)));o=add(x,mul(N,1e-4f));}else{d=nrm(add(mul(d,eta),mul(N,eta*ci-sqrtf(k))));o=add(x,mul(N,-1e-4f));}if(++skip>24)return;if(skip<10)dep--;continue;}
  V gn=n;if(dot(n,d)>0)n=gn=mul(n,-1);V c;float ro,coat;skin(m,&h,x,&n,&c,&ro,&coat);if(dot(n,d)>-.02f)n=nrm(add(gn,mul(d,-.05f)));
  if(m->t==TEX||m->tex){V q=h.q;c=had(c,texel(&tx[m->tex],q.x/m->ts*.5f+.5f,.5f-q.y/m->ts*.5f));}
  if(m->e.x+m->e.y>0&&(dep==0||spec||diff)){V e=m->e;if(m->t==GLOW){float f=fabsf(dot(gn,d));float k=ns3(mul(x,26));e=mul(e,(.35f+.95f*f*f)*(.65f+.7f*k));}if(m->tex)e=had(e,c);pc(ou,2,mul(had(th,e),emi),dep?4:30);}
  float cs=fabsf(dot(n,d)),fr=powf(1-cs,5);
  if(m->t==METAL||(coat>0&&rf(r)<coat+(1-coat)*fr*(1-ro*.9f))){V w=n;if(ro>.01f)w=nrm(add(n,gau(r,ro*.55f)));V e=sub(d,mul(w,2*dot(d,w)));if(dot(e,gn)<=0)e=sub(e,mul(gn,2*dot(e,gn)));if(m->t==METAL)th=had(th,add(c,mul(sub(v(1,1,1),c),fr*.7f)));o=add(x,mul(gn,1e-3f));d=nrm(e);spec=1;
   // broad shine also meets the lamps
   if(m->t==METAL&&ro>.03f)for(int i=0;i<nl;i++){} if(dep>3){float k=fmaxf(th.x,fmaxf(th.y,th.z));if(rf(r)>k)return;th=mul(th,1/k);}continue;}
  int tl=m->t==LEAF;V so=add(x,mul(gn,1e-3f));th=had(th,c);
  {float ws=0,bw=0;int bi=-1;V bp={0},bc={0};for(int i=0;i<nl;i++){Lt*l=&li[i];V Q=add(l->o,add(mul(l->a,rf(r)*2-1),mul(l->b,rf(r)*2-1))),e=sub(Q,x);float d2=dot(e,e);V w=mul(e,1/sqrtf(d2));float c1=dot(n,w),c2=-dot(l->n,w);if(c2<=0)continue;V tint=v(1,1,1);if(c1<=0){if(!tl)continue;c1=-c1*.75f;tint=v(1.25,1.05,.45);}else if(tl)c1*=.8f;V L=mul(had(l->L,tint),c1*c2*l->A/d2/PI);float W=lum(L);ws+=W;if(rf(r)*ws<W){bi=i;bp=Q;bc=L;bw=W;}}
   if(bi>=0){V e=sub(bp,x);float D=len(e);e=mul(e,1/D);V s0=dot(e,gn)>0?so:add(x,mul(gn,-1e-3f));Hit s;if(!trace(s0,e,D-.004f,&s,1))pc(ou,li[bi].g,had(th,mul(bc,ws/bw)),lim);}}
  if(++diff>2)return;if(tl&&rf(r)<.4f){gn=mul(gn,-1);so=add(x,mul(gn,1e-3f));th=had(th,v(1.2,1.05,.5));o=so;d=cdir(gn,r);}else{o=so;d=cdir(n,r);if(dot(d,gn)<0)d=sub(d,mul(gn,2*dot(d,gn)));}spec=0;if(dep>2){float k=cl(fmaxf(th.x,fmaxf(th.y,th.z))*2.f,.05f,1);if(rf(r)>k)return;th=mul(th,1/k);}}}
// camera
static V cE,cR,cU,cF;static float cFov,lensR,focD,ortho;static int WW,HH,S0,SPP,nextY;static float*buf,*aov;static pthread_mutex_t mu=PTHREAD_MUTEX_INITIALIZER;
static float shx,shy;
static void look(V e,V t,float fov,V up){cE=e;cF=nrm(sub(t,e));cFov=tanf(fov*PI/360);cR=nrm(cross(cF,up));cU=cross(cR,cF);focD=len(sub(t,e));}
static V camd(float x,float y){float px=(x/WW*2-1)*cFov*WW/HH+shx,py=(1-y/HH*2)*cFov+shy;return add(cF,add(mul(cR,px),mul(cU,py)));}
static void proj(V p,const char*n){V e=sub(p,cE);float z=dot(e,cF);fprintf(stderr,"%s at %.1f%% %.1f%%\n",n,((dot(e,cR)/z-shx)/(cFov*WW/HH)*.5f+.5f)*100,(.5f-(dot(e,cU)/z-shy)/cFov*.5f)*100);}
static int fine;
#define AV 12 /* normal3 colour3 depth point3 material copy */
static void*work(void*a){(void)a;for(;;){pthread_mutex_lock(&mu);int y=nextY++;pthread_mutex_unlock(&mu);if(y>=HH)return 0;for(int x=0;x<WW;x++){R r={(u32)(y*WW+x)*2654435761u+977u+S0*7919u};if(!r.s)r.s=1;rf(&r);rf(&r);float o[G*3]={0};for(int s=0;s<SPP;s++){V d=camd(x+rf(&r),y+rf(&r)),fp=add(cE,mul(d,focD));float an=2*PI*rf(&r),q=lensR*sqrtf(rf(&r));V e=add(cE,add(mul(cR,cosf(an)*q),mul(cU,sinf(an)*q)));path(e,nrm(sub(fp,e)),o,&r);}float*b=buf+(size_t)(y*WW+x)*G*3;for(int i=0;i<G*3;i++)b[i]=o[i]/SPP;
  float*zz=aov+(size_t)(y*WW+x)*AV;for(int sb=0;sb<5;sb++){float z[AV]={0};V e=cE,d=nrm(camd(x+(sb?((sb-1)&1)*.5f+.25f:.5f),y+(sb?((sb-1)>>1)*.5f+.25f:.5f)));float D=0;z[10]=-1;z[6]=1e3;for(int k=0;k<12;k++){Hit h;if(!trace(e,d,1e9f,&h,0))break;D+=h.t;int t=ma[ps[h.p].m].t;if(t==GHOST){e=add(e,mul(d,h.t+1e-3f));continue;}V xx=add(e,mul(d,h.t)),n=h.n,c;float ro,co;if(dot(n,d)>0)n=mul(n,-1);skin(&ma[ps[h.p].m],&h,xx,&n,&c,&ro,&co);M*m=&ma[ps[h.p].m];if(m->tex)c=had(c,texel(&tx[m->tex],h.q.x/m->ts*.5f+.5f,.5f-h.q.y/m->ts*.5f));z[0]=n.x;z[1]=n.y;z[2]=n.z;z[3]=c.x;z[4]=c.y;z[5]=c.z;z[6]=D;z[7]=h.q.x;z[8]=h.q.y;z[9]=h.q.z;z[10]=ps[h.p].m;z[11]=h.in;break;}if(!sb)memcpy(zz,z,sizeof z);else if(!fine){for(int i=0;i<7;i++)zz[i]=sb==1?z[i]*.25f:zz[i]+z[i]*.25f;}else break;}}}}
static void render(const char*out,int spp,int seed,int th){SPP=spp;S0=seed;buf=malloc((size_t)WW*HH*G*12);aov=malloc((size_t)WW*HH*AV*4);pthread_t t[16];for(int i=0;i<th;i++)pthread_create(&t[i],0,work,0);for(int i=0;i<th;i++)pthread_join(t[i],0);FILE*f=fopen(out,"wb");int d[3]={WW,HH,spp};fwrite(d,4,3,f);fwrite(buf,12*G,(size_t)WW*HH,f);fwrite(aov,4*AV,(size_t)WW*HH,f);fclose(f);}
