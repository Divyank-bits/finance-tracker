// clock parts: turned rings, toothed wheels, hands, jewels, and forest floor: moss, needles, drops, mushrooms
static void lathe(const float(*p)[2],int n,int seg){ // p: radius, height. Soft where the line bends softly, sharp where it bends sharply
 V sn[64];for(int i=0;i<n-1;i++){float a=p[i+1][0]-p[i][0],b=p[i+1][1]-p[i][1];float l=sqrtf(a*a+b*b)+1e-9f;sn[i]=v(b/l,-a/l,0);}
 for(int i=0;i<n-1;i++){V a=sn[i],b=sn[i];if(i>0&&dot(sn[i-1],sn[i])>.72f)a=nrm(add(sn[i-1],sn[i]));if(i<n-2&&dot(sn[i+1],sn[i])>.72f)b=nrm(add(sn[i+1],sn[i]));
  for(int k=0;k<seg;k++){float t0=2*PI*k/seg,t1=2*PI*(k+1)/seg,c0=cosf(t0),s0=sinf(t0),c1=cosf(t1),s1=sinf(t1);
   #define PT(q,c,s) v(p[q][0]*c,p[q][0]*s,p[q][1])
   #define NN(m,c,s) v(m.x*c,m.x*s,m.y)
   if(p[i][0]>1e-6f)trn(PT(i,c0,s0),PT(i,c1,s1),PT(i+1,c1,s1),NN(a,c0,s0),NN(a,c1,s1),NN(b,c1,s1));if(p[i+1][0]>1e-6f)trn(PT(i,c0,s0),PT(i+1,c1,s1),PT(i+1,c0,s0),NN(a,c0,s0),NN(b,c1,s1),NN(b,c0,s0));}}}
static void ringP(float r0,float r1,float z0,float z1,float b,int seg){float p[9][2]={{r0,z0},{r0,z1-b},{r0+b*.3f,z1-b*.3f},{r0+b,z1},{r1-b,z1},{r1-b*.3f,z1-b*.3f},{r1,z1-b},{r1,z0},{r0,z0}};float q[9][2];for(int i=0;i<9;i++){q[8-i][0]=p[i][0];q[8-i][1]=p[i][1];}lathe(q,9,seg);}
static void disc(float r,float z0,float z1,float b,int seg){float q[6][2]={{r,z0},{r,z1-b},{r-b*.3f,z1-b*.3f},{r-b,z1},{r*.5f,z1},{0,z1}};lathe(q,6,seg);}
static void torus(float R_,float r,float z,int seg,int s2){float q[40][2];for(int i=0;i<=s2;i++){float a=2*PI*i/s2;q[i][0]=R_+r*cosf(a);q[i][1]=z+r*sinf(a);}lathe(q,s2+1,seg);}
// flat shape with cut edge; outline goes anticlockwise, star-shaped around (cx,cy)
static void plate(const float(*p)[2],int n,float cx,float cy,float z0,float z1,float b){for(int i=0;i<n;i++){int j=(i+1)%n,h=(i+n-1)%n,k=(j+1)%n;
  #define IN(o,a,b_,c_) V o;{float ax=p[b_][0]-p[a][0],ay=p[b_][1]-p[a][1],bx_=p[c_][0]-p[b_][0],by_=p[c_][1]-p[b_][1];float la=sqrtf(ax*ax+ay*ay)+1e-9f,lb=sqrtf(bx_*bx_+by_*by_)+1e-9f;float nx=-(ay/la+by_/lb),ny=ax/la+bx_/lb;float l=sqrtf(nx*nx+ny*ny)+1e-9f;o=v(p[b_][0]+nx/l*b,p[b_][1]+ny/l*b,z1);}
  IN(A,h,i,j)IN(B,i,j,k)V a=v(p[i][0],p[i][1],z1-b),c=v(p[j][0],p[j][1],z1-b),a0=v(a.x,a.y,z0),c0=v(c.x,c.y,z0);tri(v(cx,cy,z1),A,B);tri(a,c,B);tri(a,B,A);tri(a0,c0,c);tri(a0,c,a);tri(v(cx,cy,z0),c0,a0);}}
// one tooth, pointing along +y at radius r0..r1
static void tooth(float r0,float r1,float w,float z0,float z1,float b){float p[8][2]={{w,r0},{w*.92f,r0+(r1-r0)*.45f},{w*.62f,r0+(r1-r0)*.86f},{w*.28f,r1},{-w*.28f,r1},{-w*.62f,r0+(r1-r0)*.86f},{-w*.92f,r0+(r1-r0)*.45f},{-w,r0}};plate(p,8,0,(r0+r1)/2,z0,z1,b);}
static X cw(float deg){return rz(-deg);} // clockwise from the top
// a whole small wheel in one metal
static void wheel(float R_,int n,float z0,float z1,int spokes,float hub,int seg){float h=2*PI*R_/n,rt=R_-h*.38f,tp=R_+h*.34f;ringP(R_*.80f,rt+.002f,z0,z1,h*.10f,seg);X s=C;for(int i=0;i<n;i++){C=mX(s,cw((i+.5f)*360/n));tooth(rt,tp,h*.27f,z0,z1,h*.08f);}
 for(int i=0;i<spokes;i++){C=mX(s,cw(i*360.f/spokes));float a=hub*.8f,w0=R_*.075f,w1=R_*.05f,e=R_*.82f;float p[4][2]={{w0,a},{w1,e},{-w1,e},{-w0,a}};plate(p,4,0,(a+e)/2,z0+.004f,z1-.006f,h*.08f);}C=s;disc(hub,z0,z1+.01f,h*.1f,48);}
static void screwH(float x,float y,float z,float r,float a){X s=C;C=mX(s,at(x,y,z));float q[5][2]={{r,-r},{r,r*.25f},{r*.8f,r*.5f},{r*.4f,r*.55f},{0,r*.55f}};lathe(q,5,28);C=s;(void)a;}
// old blued hand: a ridge along the top, a pierced ring near the point (our own drawing)
static void hand(float L,float z,float w){float st[][2]={{-.24f,.030f},{-.20f,.040f},{-.12f,.022f},{0,.030f},{.10f,.024f},{.40f,.017f},{.655f,.011f}};int n=7;float h=w*.030f;
 #define RIDGE(y0,w0,y1,w1) {V a=v(-w0,y0,z),b=v(w0,y0,z),c=v(w1,y1,z),d=v(-w1,y1,z),e=v(0,y0,z+h),f=v(0,y1,z+h);tri(b,c,f);tri(b,f,e);tri(a,e,f);tri(a,f,d);tri(v(a.x,y0,z-h*.5f),v(d.x,y1,z-h*.5f),d);tri(v(a.x,y0,z-h*.5f),d,a);tri(v(c.x,y1,z-h*.5f),v(b.x,y0,z-h*.5f),b);tri(v(c.x,y1,z-h*.5f),b,c);}
 for(int i=0;i<n-1;i++)RIDGE(st[i][0]*L,st[i][1]*L*w,st[i+1][0]*L,st[i+1][1]*L*w);
 X s=C;C=mX(s,at(0,.705f*L,z));{float ro=.056f*L,ri=.030f*L;float q[7][2]={{ro,-h*.5f},{ro,0},{(ro+ri)/2,h},{ri,0},{ri,-h*.5f},{ro,-h*.5f}};lathe(q,6,48);}C=mX(s,at(0,-.245f*L,z));{float ro=.050f*L,ri=.026f*L;float q[7][2]={{ro,-h*.5f},{ro,0},{(ro+ri)/2,h},{ri,0},{ri,-h*.5f},{ro,-h*.5f}};lathe(q,6,48);}C=s;
 RIDGE(.755f*L,.020f*L*w,.80f*L,.026f*L*w);RIDGE(.80f*L,.026f*L*w,1.0f*L,.0015f*L);}
// star moss from the side and above: a stem and pointed leaves that open at the top
static void shoot(float x,float y,float H_,float R_,int s,R*r){float lx=(rf(r)-.5f)*.5f,ly=(rf(r)-.5f)*.5f;V b=v(x,y,0),t=v(x+lx*H_,y+ly*H_,H_);int n=s?30:18;stick(b,t,R_*.045f,R_*.03f);for(int i=0;i<n;i++){float k=(i+.5f)/n,a=i*2.39996f+rf(r)*.5f;V o=mv(b,t,.28f+.72f*k);float el=mx(.05f,1.15f,k*k)+(rf(r)-.5f)*.3f,l=R_*(.72f+.5f*rf(r))*(1-.35f*k*k);V d=v(cosf(a)*cosf(el),sinf(a)*cosf(el),sinf(el)),w=v(-sinf(a),cosf(a),0);V m=add(o,mul(d,l*.5f)),e=add(add(o,mul(d,l)),v(0,0,-l*.16f*(1-k)));float ww=l*.085f;V u=mul(cross(w,d),-ww*.5f);V m1=add(m,mul(w,ww)),m2=sub(m,mul(w,ww));V mm=add(m,u);(void)mm;tri(o,m1,m2);tri(m1,e,m2);}}
static int mossP(int seed,int n,float rad,float hh,float rr){R r={seed*7919u+17};begin();for(int i=0;i<n;i++){float a=i*2.39996f,q=sqrtf((i+.5f)/n)*rad;shoot(cosf(a)*q+(rf(&r)-.5f)*rad*.16f,sinf(a)*q+(rf(&r)-.5f)*rad*.16f,hh*(.7f+.5f*rf(&r)),rr*(.8f+.45f*rf(&r)),1,&r);}return end();}
static int dropM(void){begin();float q[14][2];for(int i=0;i<14;i++){float a=PI*.5f*i/13;q[i][0]=cosf(a)*(1-.06f*sinf(2*a));q[i][1]=powf(sinf(a),.85f)*.62f;}q[13][0]=0;lathe(q,14,36);{float z[2][2]={{0,0},{1,0}};lathe(z,2,36);}return end();}
static void needle(V a,V b,float r){V m=add(mul(add(a,b),.5f),v(0,0,len(sub(a,b))*.05f));stick(a,m,r*.8f,r);stick(m,b,r,r*.45f);}
