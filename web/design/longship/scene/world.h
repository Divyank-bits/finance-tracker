// ray tests, a real wave sea (sum of a million small waves), fjord walls, sky
typedef struct{V lo,hi;int l,r,n;}N_;static N_*nd;static int nn;static T*tb;
I V vmin(V a,V b){return v(fminf(a.x,b.x),fminf(a.y,b.y),fminf(a.z,b.z));}I V vmax(V a,V b){return v(fmaxf(a.x,b.x),fmaxf(a.y,b.y),fmaxf(a.z,b.z));}
static V tlo(T*t){return vmin(t->a,vmin(add(t->a,t->e1),add(t->a,t->e2)));}static V thi(T*t){return vmax(t->a,vmax(add(t->a,t->e1),add(t->a,t->e2)));}
I V cen(T*t){return add(t->a,mul(add(t->e1,t->e2),1/3.f));}
static int bld(int a,int n){int me=nn++;V lo=v(1e9,1e9,1e9),hi=v(-1e9,-1e9,-1e9),cl_=lo,ch=hi;for(int i=a;i<a+n;i++){lo=vmin(lo,tlo(ts+i));hi=vmax(hi,thi(ts+i));V c=cen(ts+i);cl_=vmin(cl_,c);ch=vmax(ch,c);}nd[me].lo=lo;nd[me].hi=hi;if(n<=3){nd[me].l=a;nd[me].n=n;return me;}
 float best=1e30,bp=0;int bx=-1;for(int ax=0;ax<3;ax++){float A=(&cl_.x)[ax],B=(&ch.x)[ax];if(B-A<1e-6f)continue;V bl[16],bh[16];int bn[16]={0};for(int i=0;i<16;i++){bl[i]=v(1e9,1e9,1e9);bh[i]=v(-1e9,-1e9,-1e9);}for(int i=a;i<a+n;i++){V c=cen(ts+i);int k=cl(((&c.x)[ax]-A)/(B-A)*16,0,15);bn[k]++;bl[k]=vmin(bl[k],tlo(ts+i));bh[k]=vmax(bh[k],thi(ts+i));}
  for(int s=1;s<16;s++){V l1=v(1e9,1e9,1e9),h1=v(-1e9,-1e9,-1e9),l2=l1,h2=h1;int n1=0,n2=0;for(int i=0;i<16;i++)if(i<s){n1+=bn[i];l1=vmin(l1,bl[i]);h1=vmax(h1,bh[i]);}else{n2+=bn[i];l2=vmin(l2,bl[i]);h2=vmax(h2,bh[i]);}if(!n1||!n2)continue;V e=sub(h1,l1),f=sub(h2,l2);float c=n1*(e.x*e.y+e.y*e.z+e.z*e.x)+n2*(f.x*f.y+f.y*f.z+f.z*f.x);if(c<best){best=c;bx=ax;bp=s;}}}
 int i=a,j=a+n-1;if(bx>=0){float A=(&cl_.x)[bx],B=(&ch.x)[bx];while(i<=j){V c=cen(ts+i);int k=cl(((&c.x)[bx]-A)/(B-A)*16,0,15);if(k<bp)i++;else{T t=ts[i];ts[i]=ts[j];ts[j]=t;j--;}}}int m=i-a;if(m<=0||m>=n)m=n/2;int l=bld(a,m),r=bld(a+m,n-m);nd[me].l=l;nd[me].r=r;nd[me].n=0;return me;}
static void bvh(void){nd=realloc(nd,sizeof(N_)*(2*nt+2));nn=0;bld(0,nt);}
typedef struct{float t,a,b;int i;}H;
static int hit(V o,V d,float tm,H*h,int any){if(!nt)return 0;int st[64],sp=0;st[sp++]=0;h->t=tm;h->i=-1;V iv=v(1/(fabsf(d.x)<1e-9f?1e-9f:d.x),1/(fabsf(d.y)<1e-9f?1e-9f:d.y),1/(fabsf(d.z)<1e-9f?1e-9f:d.z));
 while(sp){N_*n=&nd[st[--sp]];float a0=(n->lo.x-o.x)*iv.x,a1=(n->hi.x-o.x)*iv.x,b0=(n->lo.y-o.y)*iv.y,b1=(n->hi.y-o.y)*iv.y,c0=(n->lo.z-o.z)*iv.z,c1=(n->hi.z-o.z)*iv.z;float a=fmaxf(fmaxf(fminf(a0,a1),fminf(b0,b1)),fmaxf(fminf(c0,c1),0)),b=fminf(fminf(fmaxf(a0,a1),fmaxf(b0,b1)),fminf(fmaxf(c0,c1),h->t));if(a>b)continue;
  if(n->n){for(int i=n->l;i<n->l+n->n;i++){T*t=ts+i;V p=cross(d,t->e2);float q=dot(t->e1,p);if(fabsf(q)<1e-12f)continue;q=1/q;V s=sub(o,t->a);float u=dot(s,p)*q;if(u<0||u>1)continue;V k=cross(s,t->e1);float w=dot(d,k)*q;if(w<0||u+w>1)continue;float z=dot(t->e2,k)*q;if(z<1e-3f||z>=h->t)continue;h->t=z;h->a=u;h->b=w;h->i=i;if(any)return 1;}}
  else{N_*L=&nd[n->l];V c=mul(add(L->lo,L->hi),.5f),e=mul(add(nd[n->r].lo,nd[n->r].hi),.5f);if(dot(sub(e,c),d)>0){st[sp++]=n->r;st[sp++]=n->l;}else{st[sp++]=n->l;st[sp++]=n->r;}}}return h->i>=0;}
// --- sea
#define ON 1024
static float oL=96,*oH,*oX,*oY,*oF;static float seaA=1,seaMax=1.5,chop=1.1f,windA=.5f;static int seaOn=1;
typedef struct{float r,i;}C;
static void fft1(C*a,int n,int st,C*tmp){for(int i=0;i<n;i++)tmp[i]=a[i*st];for(int i=1,j=0;i<n;i++){int b=n>>1;for(;j&b;b>>=1)j^=b;j^=b;if(i<j){C t=tmp[i];tmp[i]=tmp[j];tmp[j]=t;}}for(int l=2;l<=n;l<<=1){float g=2*PI/l;for(int k=0;k<l/2;k++){float c=cosf(g*k),s=sinf(g*k);for(int i=k;i<n;i+=l){C u=tmp[i],w=tmp[i+l/2];C q={w.r*c-w.i*s,w.r*s+w.i*c};tmp[i]=(C){u.r+q.r,u.i+q.i};tmp[i+l/2]=(C){u.r-q.r,u.i-q.i};}}}for(int i=0;i<n;i++)a[i*st]=tmp[i];}
static void fft2(C*a){C*t=malloc(ON*sizeof(C));for(int y=0;y<ON;y++)fft1(a+y*ON,ON,1,t);for(int x=0;x<ON;x++)fft1(a+x,ON,ON,t);free(t);}
static void sea(float height,float peak,float spread,u32 seed){ // height: about the size of the waves; peak: length of the main wave
 R r={seed};for(int i=0;i<9;i++)rf(&r);C*h=calloc(ON*ON,sizeof(C)),*dx=calloc(ON*ON,sizeof(C)),*dy=calloc(ON*ON,sizeof(C));float kp_=2*PI/peak;double e=0;
 for(int y=0;y<ON;y++)for(int x=0;x<ON;x++){float kx=2*PI*(x<ON/2?x:x-ON)/oL,ky=2*PI*(y<ON/2?y:y-ON)/oL,k=hypotf(kx,ky);float a=sqrtf(-2*logf(1-rf(&r)*.99999f)),b=2*PI*rf(&r);if(k<1e-5f||k>PI*ON/oL*.8f)continue;float c=(kx*cosf(windA)+ky*sinf(windA))/k;float P=expf(-1.25f*powf(kp_/k,2))/powf(k,4.0f)*(powf(fmaxf(c,0),spread)+.045f);float s=sqrtf(P)*expf(-k*k*.0012f);h[y*ON+x]=(C){a*cosf(b)*s,a*sinf(b)*s};e+=(double)a*a*P;}
 // keep it real: use only the real part
 float g=height/4/sqrt(e/2);for(int i=0;i<ON*ON;i++){h[i].r*=g;h[i].i*=g;int x=i%ON,y=i/ON;float kx=2*PI*(x<ON/2?x:x-ON)/oL,ky=2*PI*(y<ON/2?y:y-ON)/oL,k=hypotf(kx,ky)+1e-9f;dx[i]=(C){h[i].i*kx/k,-h[i].r*kx/k};dy[i]=(C){h[i].i*ky/k,-h[i].r*ky/k};}
 fft2(h);fft2(dx);fft2(dy);float*A=malloc(ON*ON*4),*B=malloc(ON*ON*4),*D=malloc(ON*ON*4);for(int i=0;i<ON*ON;i++){A[i]=h[i].r;B[i]=-chop*dx[i].r;D[i]=-chop*dy[i].r;}free(h);free(dx);free(dy);
 #define M(q) ((q)&(ON-1))
 oH=malloc(ON*ON*4);oF=malloc(ON*ON*4);float cs=oL/ON;
 // move the water sideways too: sharp crests
 float*J=malloc(ON*ON*4);for(int y=0;y<ON;y++)for(int x=0;x<ON;x++){int i=y*ON+x;float xx=(B[y*ON+M(x+1)]-B[y*ON+M(x-1)])/(2*cs),yy=(D[M(y+1)*ON+x]-D[M(y-1)*ON+x])/(2*cs),xy=(B[M(y+1)*ON+x]-B[M(y-1)*ON+x])/(2*cs);J[i]=(1+xx)*(1+yy)-xy*xy;}
 seaMax=0;for(int y=0;y<ON;y++)for(int x=0;x<ON;x++){float px=x,py=y;for(int k=0;k<8;k++){int X=floorf(px),Y=floorf(py);float u=px-X,w=py-Y;
   #define S(G) mx(mx(G[M(Y)*ON+M(X)],G[M(Y)*ON+M(X+1)],u),mx(G[M(Y+1)*ON+M(X)],G[M(Y+1)*ON+M(X+1)],u),w)
   float tx=x-S(B)/cs,ty=y-S(D)/cs;px=mx(px,tx,.6f);py=mx(py,ty,.6f);}int X=floorf(px),Y=floorf(py);float u=px-X,w=py-Y;oH[y*ON+x]=S(A);oF[y*ON+x]=S(J);seaMax=fmaxf(seaMax,oH[y*ON+x]);}
 free(A);free(B);free(D);free(J);}
I float oS(const float*G,float x,float y){x*=ON/oL;y*=ON/oL;int X=floorf(x),Y=floorf(y);float u=x-X,w=y-Y;return mx(mx(G[M(Y)*ON+M(X)],G[M(Y)*ON+M(X+1)],u),mx(G[M(Y+1)*ON+M(X)],G[M(Y+1)*ON+M(X+1)],u),w);}
static float shx=0,shy=0,shc=1,shs=0,shSpeed=1; // where the ship is, for its own waves
I void toShip(float x,float y,float*a,float*b){x-=shx;y-=shy;*a=x*shc+y*shs;*b=-x*shs+y*shc;}
static float calmR=0;
static float wlT[241];static float wlB(float a){a=(a+12)*10;if(a<0||a>239)return 0;int i=a;return mx(wlT[i],wlT[i+1],a-i);}
static float wake_(float x,float y,float*foam){*foam=0;if(shSpeed<=0)return 0;float a,b;toShip(x,y,&a,&b);b=fabsf(b);if(a>16||a<-70||b>26)return 0;float w=wlB(a);float d=b-w;float h=0;if(d<-.02f&&w>.1f)return -1.2f*ss(-.02f,-.2f,d);
 float t=10.9f-a; // distance behind the stem
 if(t>-1.2f){float arm=.35f+.34f*fmaxf(t,0);float q=(b-arm);float amp=.44f*expf(-fmaxf(t,0)*.055f)*ss(-1.2f,1.0f,t);h+=amp*expf(-q*q*(q>0?3.2f:.9f)/(1+.12f*fmaxf(t,0)));float n=fbm(a*1.6f,b*2.3f+3,501,4);*foam=fmaxf(*foam,expf(-q*q*(q>0?5:1.1f)/(1+.10f*t))*ss(-.8f,.3f,t)*expf(-fmaxf(t,0)*.045f)*(.35f+1.3f*n));}
 if(a>-11.5f&&a<11.3f){float n=fbm(a*1.1f,b*4,505,4);*foam=fmaxf(*foam,expf(-fmaxf(d,0)*(2.6f-.9f*ss(2,-10,a)))*(.25f+1.1f*n));h+=.13f*expf(-fmaxf(d,0)*2)*sinf(a*1.1f);}
 if(a<-9){float s=-9-a;float hw=.8f+s*.075f;float n=fbm(a*.7f,b*2.1f,509,5);*foam=fmaxf(*foam,(1-ss(hw*.5f,hw*1.3f,b))*expf(-s*.035f)*(.12f+1.25f*n));}
 float fine=fbm(a*3.1f,b*6.5f,513,4),hole=fabsf(2*fbm(a*1.9f,b*2.6f,517,4)-1);*foam*=shSpeed*(.55f+.8f*fine)*(.7f+1.0f*hole);return h*shSpeed;}
// the ship's own waves are worked out once, then read from a table
#define KX 1500
#define KY 900
static float*kH,*kF;static void bakeWake(void){if(kp[NK].x==0)return;for(int i=0;i<241;i++)wlT[i]=0;for(int i=-400;i<=400;i++){float u=i/400.f;if(keel(u).z>0)continue;V p=skin(u,skinT(u,.0f));int k=(p.x+12)*10;if(k>=0&&k<241)wlT[k]=p.y+.04f;}kH=calloc(KX*KY,4);kF=calloc(KX*KY,4);float a=shx,b=shy,c=shc,s=shs;shx=shy=shs=0;shc=1;for(int j=0;j<KY;j++)for(int i=0;i<KX;i++)kH[j*KX+i]=wake_(-72+i*.06f,-27+j*.06f,&kF[j*KX+i]);shx=a;shy=b;shc=c;shs=s;}
static inline float wake(float x,float y,float*f){*f=0;if(!kH)return 0;float a,b;toShip(x,y,&a,&b);a=(a+72)/.06f;b=(b+27)/.06f;if(a<0||b<0||a>=KX-1||b>=KY-1)return 0;int X=a,Y=b;float u=a-X,w=b-Y;int k=Y*KX+X;*f=mx(mx(kF[k],kF[k+1],u),mx(kF[k+KX],kF[k+KX+1],u),w);return mx(mx(kH[k],kH[k+1],u),mx(kH[k+KX],kH[k+KX+1],u),w);}
static float bigA=0,bigX=0,bigY=0,bigD=0,bigW=8; // one huge wave, for storms
I float big(float x,float y){if(bigA==0)return 0;float c=cosf(bigD),s=sinf(bigD),a=(x-bigX)*c+(y-bigY)*s,b=-(x-bigX)*s+(y-bigY)*c;a+=b*b*.006f+1.5f*sinf(b*.13f+1);float q=a/bigW;float h=q>0?expf(-q*q*3.2f):expf(-q*q*.55f);return bigA*h*(.72f+.28f*cosf(b*.07f))*expf(-b*b*.0003f);}
static float seaH(float x,float y){float k=1;float f;float a,b;if(calmR>0){toShip(x,y,&a,&b);float r=hypotf(a*.55f,b);k=mx(.45f,1,ss(calmR*.5f,calmR,r));}return oS(oH,x,y)*seaA*k+wake(x,y,&f)+big(x,y)-.02f;}
static int seaHit(V o,V d,float tm,float*t){float top=seaMax*seaA+.7f+bigA;if(o.z>top&&d.z>=0)return 0;float a=1e-3f;if(o.z>top)a=(o.z-top)/-d.z;if(a>tm||a>3500)return 0;float pd=0,pt=a;for(int i=0;i<700;i++){V p=add(o,mul(d,a));if(p.z>top+.01f&&d.z>0)return 0;float h=p.z-seaH(p.x,p.y);if(h<0){if(i==0)return 0;float lo=pt,hi=a;for(int k=0;k<9;k++){float m=(lo+hi)/2;V q=add(o,mul(d,m));if(q.z-seaH(q.x,q.y)<0)hi=m;else lo=m;}*t=hi;return hi<tm;}pd=h;pt=a;a+=fmaxf(.02f+a*.0009f,h*.55f);if(a>tm||a>3500)break;}(void)pd;if(d.z<-1e-5f){float q=-o.z/d.z;if(q<tm&&q>a){*t=q;return 1;}}return 0;}
static V seaN(V p,float dist){float e=.045f+dist*.0016f;float hx_=seaH(p.x+e,p.y)-seaH(p.x-e,p.y),hy=seaH(p.x,p.y+e)-seaH(p.x,p.y-e);float s=6.3f,q=.9f*(1/(1+dist*.012f))*fminf(seaA*.9f,1);float X=(p.x*.8f+p.y*.6f)*s,Y=(-p.x*.6f+p.y*.8f)*s;float dx=(oS(oH,X+.3f,Y)-oS(oH,X-.3f,Y))/.6f*q,dy=(oS(oH,X,Y+.3f)-oS(oH,X,Y-.3f))/.6f*q;float gx=hx_/(2*e)+.8f*dx-.6f*dy,gy=hy/(2*e)+.6f*dx+.8f*dy;float att=1/(1+dist*.0022f);return nrm(v(-gx*att,-gy*att,1));}
// --- fjord walls: one height map, worn by water
#define TN 1400
static float*tH,tS=2600,tCx=0,tCy=0,tMax=0;static int tOn=0;static float(*tMask)(float,float);
static float ridged(float x,float y,int s){float a=0,k=.5f,w=1;for(int i=0;i<8;i++){float n=1-fabsf(2*ns(x,y,s+i)-1);n=n*n*w;w=cl(n*1.8f,0,1);a+=n*k;float X=x*1.62f+y*1.22f+5.3f;y=-x*1.22f+y*1.62f+2.9f;x=X;k*=.5f;}return a;}
static void terrain(float sc,int seed){tH=malloc(TN*TN*4);tMax=0;for(int j=0;j<TN;j++)for(int i=0;i<TN;i++){float x=tCx+((float)i/TN-.5f)*tS,y=tCy+((float)j/TN-.5f)*tS;float m=tMask(x,y);float h=-9;if(m>0){float wx=x+70*(fbm(x/210,y/210,seed+90,3)-.5f),wy=y+70*(fbm(x/210+7,y/210,seed+91,3)-.5f);float r=ridged(wx/(sc*1.9f),wy/(sc*1.9f),seed),b=fbm(x/sc*.8f,y/sc*.8f,seed+50,3);float cliff=ss(0,.10f,m);h=-6+cliff*(.34f+.66f*ss(.05f,.9f,m))*(.42f+.62f*r+.42f*b)*powf(fmaxf(m,.05f),.72f)*tS*.165f;float z=h/34.f+fbm(x/70,y/70,seed+70,3)*2.2f;h=mx(h,h+(ss(.3,.7,fr(z))-fr(z))*34.f*.5f,.55f);h-=10*ridged(wx/46,wy/46,seed+60)*cliff;h+=5.5f*(fbm(x/11,y/11,seed+80,4)-.5f)*cliff;}tH[j*TN+i]=h;tMax=fmaxf(tMax,h);}tOn=1;}
I float tAt(float x,float y){x=((x-tCx)/tS+.5f)*TN;y=((y-tCy)/tS+.5f)*TN;if(x<1||y<1||x>=TN-2||y>=TN-2)return -20;int X=x,Y=y;float u=x-X,w=y-Y;return mx(mx(tH[Y*TN+X],tH[Y*TN+X+1],u),mx(tH[(Y+1)*TN+X],tH[(Y+1)*TN+X+1],u),w);}
static int tHit(V o,V d,float tm,float*t){if(!tOn)return 0;float a=60,pa=a;if(d.z>.9f)return 0;for(int i=0;i<700&&a<tm&&a<tS*1.6f;i++){V p=add(o,mul(d,a));if(p.z>tMax&&d.z>=0)return 0;float h=p.z-tAt(p.x,p.y);if(h<0){float lo=pa,hi=a;for(int k=0;k<8;k++){float m=(lo+hi)/2;V q=add(o,mul(d,m));if(q.z<tAt(q.x,q.y))hi=m;else lo=m;}*t=hi;return 1;}pa=a;a+=fmaxf(a*.0018f+.4f,h*.28f);}return 0;}
static V tNorm(V p,float e){return nrm(v(tAt(p.x-e,p.y)-tAt(p.x+e,p.y),tAt(p.x,p.y-e)-tAt(p.x,p.y+e),2*e));}
