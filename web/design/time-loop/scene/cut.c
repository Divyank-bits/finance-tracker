// cut: a drawn thing on nothing becomes a see-through picture. cut drawn.ppm drawn.bin out.pam (twice the needed size, halved here)
#include <stdio.h>
#include <stdlib.h>
int main(int c,char**a){(void)c;FILE*f=fopen(a[1],"rb"),*b=fopen(a[2],"rb");int w,h,q,d[3];if(!f||!b||fscanf(f,"P6 %d %d %d",&w,&h,&q)!=3)return 1;fgetc(f);size_t n=(size_t)w*h;unsigned char*p=malloc(n*3);if(fread(p,3,n,f)!=n||fread(d,4,3,b)!=3||d[0]!=w)return 1;fseek(b,n*36,SEEK_CUR);float*z=malloc(n*48);if(fread(z,48,n,b)!=n)return 1;
 f=fopen(a[3],"wb");fprintf(f,"P7\nWIDTH %d\nHEIGHT %d\nDEPTH 4\nMAXVAL 255\nTUPLTYPE RGB_ALPHA\nENDHDR\n",w/2,h/2);for(int y=0;y<h/2;y++)for(int x=0;x<w/2;x++){float s[3]={0},A=0;for(int k=0;k<4;k++){size_t i=(size_t)(y*2+(k>>1))*w+x*2+(k&1);float e=(1000-z[i*12+6])/960;e=e<0?0:e>1?1:e;A+=e;for(int j=0;j<3;j++)s[j]+=e*p[i*3+j];}for(int j=0;j<3;j++)fputc(A>0?(int)(s[j]/A+.5f):0,f);fputc((int)(A*63.75f+.5f),f);}fclose(f);return 0;}
