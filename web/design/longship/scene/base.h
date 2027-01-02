// small maths, noise and a triangle store, shared by all the Longship renderers
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include <pthread.h>
#include <stdint.h>
typedef struct{float x,y,z;}V;typedef uint32_t u32;typedef uint8_t u8;
#define PI 3.14159265f
#define I static inline
I V v(float x,float y,float z){return(V){x,y,z};}
I V add(V a,V b){return v(a.x+b.x,a.y+b.y,a.z+b.z);}
I V sub(V a,V b){return v(a.x-b.x,a.y-b.y,a.z-b.z);}
I V mul(V a,float k){return v(a.x*k,a.y*k,a.z*k);}
I V had(V a,V b){return v(a.x*b.x,a.y*b.y,a.z*b.z);}
I float dot(V a,V b){return a.x*b.x+a.y*b.y+a.z*b.z;}
I V cross(V a,V b){return v(a.y*b.z-a.z*b.y,a.z*b.x-a.x*b.z,a.x*b.y-a.y*b.x);}
I float len(V a){return sqrtf(dot(a,a));}
I V nrm(V a){float l=len(a);return l>1e-12f?mul(a,1/l):v(0,0,1);}
I float cl(float a,float l,float h){return a<l?l:a>h?h:a;}
I float mx(float a,float b,float t){return a+(b-a)*t;}
I V mix(V a,V b,float t){return add(mul(a,1-t),mul(b,t));}
I float ss(float a,float b,float x){float t=cl((x-a)/(b-a),0,1);return t*t*(3-2*t);}
I float lum(V a){return .25f*a.x+.62f*a.y+.13f*a.z;}
I float fr(float x){return x-floorf(x);}
typedef struct{u32 s;}R;
I float rf(R*r){r->s^=r->s<<13;r->s^=r->s>>17;r->s^=r->s<<5;return(r->s>>8)*(1.f/16777216.f);}
I float h3(int x,int y,int z){u32 h=x*374761393u+y*668265263u+z*974634777u;h=(h^(h>>13))*1274126177u;h^=h>>16;h*=2654435761u;return((h^(h>>15))>>8)/16777216.f;}
I float ns(float x,float y,int s){int X=floorf(x),Y=floorf(y);float u=x-X,w=y-Y;u=u*u*(3-2*u);w=w*w*(3-2*w);return mx(mx(h3(X,Y,s),h3(X+1,Y,s),u),mx(h3(X,Y+1,s),h3(X+1,Y+1,s),u),w);}
I float fbm(float x,float y,int s,int n){float a=0,k=.5f,t=0;for(int i=0;i<n;i++){a+=k*ns(x,y,s+i);t+=k;float X=x*1.6f+y*1.2f+3.1f;y=-x*1.2f+y*1.6f+1.7f;x=X;k*=.5f;}return a/t;}
I V hx(u32 h){return v(powf((h>>16&255)/255.f,2.2f),powf((h>>8&255)/255.f,2.2f),powf((h&255)/255.f,2.2f));}
enum{HULL=1,DECK,SAIL,ROPE,IRON,SHIELD,STEM,SPAR,BARREL,SACK,CHEST,PENN,OARM,BRONZE,LID,FISH,GRAIN,BLANKET,COIN,BEACON,APPLE,BREAD,PAPER,BOARD,NMAT};
// a triangle: corner, two edges, three normals, uv, material, a number of its own
typedef struct{V a,e1,e2,n[3];float u[3],w[3],id;int m;}T;
static T*ts;static int nt,ct;
static V gA={1,0,0},gB={0,1,0},gC={0,0,1},gO={0,0,0}; // where new things are put
I V gd(V p){return add(mul(gA,p.x),add(mul(gB,p.y),mul(gC,p.z)));}
I V gp(V p){return add(gd(p),gO);}
static void put(V o,float yaw,float pitch,float roll){float a=yaw,c=cosf(a),s=sinf(a);V A=v(c,s,0),B=v(-s,c,0),C=v(0,0,1);c=cosf(pitch);s=sinf(pitch);V A2=add(mul(A,c),mul(C,s)),C2=sub(mul(C,c),mul(A,s));c=cosf(roll);s=sinf(roll);gA=A2;gB=add(mul(B,c),mul(C2,s));gC=sub(mul(C2,c),mul(B,s));gO=o;}
static void unput(void){gA=v(1,0,0);gB=v(0,1,0);gC=v(0,0,1);gO=v(0,0,0);}
static T*tri(V a,V b,V c,V na,V nb,V nc,int m,float id){if(nt==ct){ct=ct?ct*2:65536;ts=realloc(ts,ct*sizeof(T));}T*t=&ts[nt++];a=gp(a);b=gp(b);c=gp(c);t->a=a;t->e1=sub(b,a);t->e2=sub(c,a);t->n[0]=gd(na);t->n[1]=gd(nb);t->n[2]=gd(nc);t->m=m;t->id=id;return t;}
// a sheet of points: P[i*(nv+1)+j]; smooth normals; uv in metres from U,W arrays (may be 0)
static void sheet(V*P,int nu,int nv,int m,float id,float*U,float*Wv,int closeV){int S=nv+1;V*N=malloc((nu+1)*S*sizeof(V));
 for(int i=0;i<=nu;i++)for(int j=0;j<=nv;j++){int i0=i?i-1:i,i1=i<nu?i+1:i,j0=j?j-1:(closeV?nv-1:j),j1=j<nv?j+1:(closeV?1:j);N[i*S+j]=nrm(cross(sub(P[i1*S+j],P[i0*S+j]),sub(P[i*S+j1],P[i*S+j0])));}
 for(int i=0;i<nu;i++)for(int j=0;j<nv;j++){int q[4]={i*S+j,(i+1)*S+j,(i+1)*S+j+1,i*S+j+1};for(int k=0;k<2;k++){int a=q[0],b=q[1+k],c=q[2+k];if(len(cross(sub(P[b],P[a]),sub(P[c],P[a])))<1e-10f)continue;T*t=tri(P[a],P[b],P[c],N[a],N[b],N[c],m,id);int z[3]={a,b,c};for(int l=0;l<3;l++){t->u[l]=U?U[z[l]]:(float)(z[l]/S)/nu;t->w[l]=Wv?Wv[z[l]]:(float)(z[l]%S)/nv;}}}free(N);}
// sweep a rounded box (a wide, b deep) along points; up = which way is "deep"
static void sweep(V*p,int n,V up,float(*rad)(float),float a,float b,float pw,int k,int m,float id){V*P=malloc(n*(k+1)*sizeof(V));float*U=malloc(n*(k+1)*4),*W=malloc(n*(k+1)*4);float L=0;for(int i=0;i<n;i++){V t=nrm(sub(p[i<n-1?i+1:i],p[i?i-1:i]));V s=nrm(cross(t,up)),d=nrm(cross(s,t));if(i)L+=len(sub(p[i],p[i-1]));float r=rad?rad((float)i/(n-1)):1;for(int j=0;j<=k;j++){float q=2*PI*(j%k)/k,c=cosf(q),z=sinf(q);float g=powf(powf(fabsf(c),pw)+powf(fabsf(z),pw),-1/pw);P[i*(k+1)+j]=add(p[i],add(mul(s,c*g*a*r),mul(d,z*g*b*r)));U[i*(k+1)+j]=L;W[i*(k+1)+j]=(float)j/k;}}sheet(P,n-1,k,m,id,U,W,1);
 for(int e=0;e<2;e++){int i=e?n-1:0;V c=p[i],q=nrm(sub(p[e?n-1:0],p[e?n-2:1]));for(int j=0;j<k;j++){T*t=tri(c,P[i*(k+1)+j],P[i*(k+1)+j+1],q,q,q,m,id);for(int l=0;l<3;l++){t->u[l]=e?L:0;t->w[l]=l?(.5f):0;}}}free(P);free(U);free(W);}
static void rod(V a,V b,float r0,float r1,int k,int m,float id){V p[7];for(int i=0;i<7;i++)p[i]=mix(a,b,i/6.f);V t=nrm(sub(b,a));V up=fabsf(t.z)>.9f?v(1,0,0):v(0,0,1);static float A,B;A=r0;B=r1;float f(float x){return A+(B-A)*x;}sweep(p,7,up,f,1,1,2,k,m,id);}
static float shThick;static void rope(V a,V b,float sag,float r){V p[17];for(int i=0;i<17;i++){float t=i/16.f;p[i]=mix(a,b,t);p[i].z-=sag*4*t*(1-t);}V t=nrm(sub(b,a));r*=shThick;sweep(p,17,fabsf(t.z)>.9f?v(1,0,0):v(0,0,1),0,r,r,2,6,ROPE,0);}
// turn a profile (radius, height) round the z axis
static void lathe(const float(*pf)[2],int n,int k,int m,float id){V*P=malloc(n*(k+1)*sizeof(V));float*U=malloc(n*(k+1)*4),*W=malloc(n*(k+1)*4);for(int i=0;i<n;i++)for(int j=0;j<=k;j++){float q=2*PI*(j%k)/k;P[i*(k+1)+j]=v(pf[i][0]*cosf(q),pf[i][0]*sinf(q),pf[i][1]);U[i*(k+1)+j]=m==SHIELD?(float)i/(n-1):pf[i][1];W[i*(k+1)+j]=(float)j/k;}sheet(P,n-1,k,m,id,U,W,1);free(P);free(U);free(W);}
static void quad(V a,V b,V c,V d,int m,float id,float su,float sw){V n=nrm(cross(sub(b,a),sub(d,a)));T*t=tri(a,b,c,n,n,n,m,id);t->u[0]=0;t->u[1]=su;t->u[2]=su;t->w[0]=0;t->w[1]=0;t->w[2]=sw;t=tri(a,c,d,n,n,n,m,id);t->u[0]=0;t->u[1]=su;t->u[2]=0;t->w[0]=0;t->w[1]=sw;t->w[2]=sw;}
static void box(float a,float b,float c,int m,float id){V q[8];for(int i=0;i<8;i++)q[i]=v(i&1?a:-a,i&2?b:-b,i&4?c:-c);
 quad(q[0],q[2],q[3],q[1],m,id,2*b,2*a);quad(q[4],q[5],q[7],q[6],m,id+.1f,2*a,2*b);quad(q[0],q[1],q[5],q[4],m,id+.2f,2*a,2*c);quad(q[3],q[2],q[6],q[7],m,id+.3f,2*a,2*c);quad(q[1],q[3],q[7],q[5],m,id+.4f,2*b,2*c);quad(q[2],q[0],q[4],q[6],m,id+.5f,2*b,2*c);}
