import{readdirSync,readFileSync,writeFileSync,mkdirSync}from'node:fs';
const{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env;
process.umask(0);
const Q={e:'#DIV/0!'},V={e:'#VALUE!'},R={e:'#REF!'},N={e:'#NAME?'},A={e:'#N/A'},U={e:'#NUM!'},C={e:'#CIRC!'},E=v=>v&&v.e,FI=x=>isFinite(x)?x:U;
const TN=v=>typeof v=='number'?v:v==null?0:E(v)?v:typeof v=='boolean'?v?1:0:(s=>{s=s.trim();let p=s.endsWith('%');if(p)s=s.slice(0,-1);return s==''||isNaN(+s)?V:+s/(p?100:1)})(v);
const TT=v=>typeof v=='string'?v:v==null?'':E(v)?v:typeof v=='boolean'?v?'TRUE':'FALSE':''+ +v.toPrecision(15);
const TB=v=>typeof v=='boolean'?v:E(v)?v:v==null?!1:typeof v=='number'?v!=0:({TRUE:!0,FALSE:!1})[v]??V;
const BL=v=>typeof v=='number'?0:typeof v=='string'?'':!1;
const OR=(a,b)=>{if(a==null)a=BL(b);if(b==null)b=BL(a);let x=typeof a,y=typeof b;if(x!=y)return'nsb'.indexOf(x[0])-'nsb'.indexOf(y[0]);if(x=='string')a=a.toLowerCase(),b=b.toLowerCase();return a<b?-1:a>b?1:0};
const TR=/\s*(?:(\d+\.?\d*)|("[^"]*")|(\$?[A-Z]\$?\d\d?(?::\$?[A-Z]\$?\d\d?)?)|([A-Za-z]+)|(<>|<=|>=|[-+*/^&=<>%(),]))/y;
const TK=s=>{let o=[];TR.lastIndex=0;while(TR.lastIndex<s.length){let m=TR.exec(s);if(!m)break;o.push(m[1]?+m[1]:m[2]?m[2]:m[3]?'r'+m[3].replaceAll('$',''):m[4]||m[5])}return o};
const PA=s=>{let t=TK(s),i=0,D=[],is=v=>t[i]==v,xp=v=>{if(!is(v))throw 0;i++};
const LV=['<>=<=','&','+-','*/','^',[]];
const ex=l=>{let a=l>3?pr():ex(l+1);while(LV[l].includes(t[i])){let o=t[i++];a=[7,o,a,ex(l+1)]}return a};
const pr=()=>{let x=t[i++],a;if(x==null)throw 0;if(x=='-'||x=='+')a=[4,x,pr()];else if(typeof x=='number')a=[0,x];else if(x[0]=='"')a=[0,x.slice(1,-1)];else if(x[0]=='r'){let p=x.slice(1).split(':'),c=p[0].charCodeAt(0)-64,r=+p[0].slice(1);if(!p[1])D.push(a=[1,c,r]);else{let d=p[1].charCodeAt(0)-64,e=+p[1].slice(1);D.push(a=[2,c,r,d,e])}}else if(x=='('){a=ex(0);xp(')')}else if(is('(')){i++;let b=[];while(!is(')')){b.push(ex(0));if(is(','))i++;else break}xp(')');a=[6,x,b]}else a=x=='TRUE'?[0,!0]:x=='FALSE'?[0,!1]:[3,x];while(is('%')){i++;a=[5,a]}return a};
let r=ex(0);if(i<t.length)throw 0;return[r,D]};
const CO=s=>s[0]=="'"?s.slice(1):s=='TRUE'?!0:s=='FALSE'?!1:s==+s?+s:s;
const FM=v=>E(v)?v.e:typeof v=='boolean'?v?'TRUE':'FALSE':typeof v=='string'?'"'+v+'"':''+v;
for(const id of readdirSync(I)){
let p=I+'/'+id,q=O+'/'+id,at={};
for(const l of readFileSync(p+'/workbook.txt','utf8').trim().split('\n')){let[k,s]=l.split('\t'),c=k.charCodeAt(0)-64,r=+k.slice(1),g=s[0]=='=',w=g?PA(s.slice(1)):[CO(s),0];at[r*32+c]={k,c,r,f:g,a:w[0],d:w[1]}}
let F=Object.values(at).filter(x=>x.f);
for(const x of F){x.e=[];for(const d of x.d){if(d[0]==1){let g=at[d[2]*32+d[1]];g?.f&&x.e.push(g)}else for(const g of F)g.c>=d[1]&&g.c<=d[3]&&g.r>=d[2]&&g.r<=d[4]&&x.e.push(g)}}
for(const x of F){let s=[x],R=y=>{for(const z of y.e)if(z==x)x.i=1;else if(!s.includes(z))s.push(z),R(z)};R(x)}
const CV=(c,r)=>{let x=at[r*32+c];if(!x||!x.f)return x&&x.a;if(x.i)return C;return x.v??(x.v=EV(x.a)??0)};
const RC=n=>n[0]==1?[n[1],n[2],n[1],n[2]]:n[0]==2?n.slice(1):null;
const CL=([a,b,c,d])=>{let o=[];for(let r=b;r<=d;r++)for(let x=a;x<=c;x++)o.push(CV(x,r));return o};
const LK=(v,q,t)=>{let f=-1;for(let k=0;k<=q[3]-q[1];k++){let x=CV(q[0],q[1]+k);if(x==null||E(x))continue;let o=OR(x,v);if(!t){if(!o)return k}else if(t==1?o<=0:o>=0)f=k;else break}return f};
const WH=v=>E(v)?v:v|0,WT=x=>WH(TN(EV(x)));
const VH=a=>{let v=EV(a[0]);return E(v)?v:v==null?A:(q=>q?[v,q]:V)(RC(a[1]))};
const SM=(m,a)=>{let x=[],s=0;for(const n of a)for(const v of RC(n)?CL(RC(n)):[TN(EV(n))]){if(E(v))return v;if(typeof v=='number'){x.push(v);s+=v}}if(m<2)return m?x.length?FI(s/x.length):Q:FI(s);return x.length?(m==2?Math.min(...x):Math.max(...x)):0};
const SD=(a,l)=>{let t=TT(EV(a[0]));if(E(t))return t;let n=a[1]?WT(a[1]):1;if(E(n))return n;return l?t.slice(0,n):t.slice(t.length-n)};
const PT=(a,k)=>{let n=TN(EV(a[0]));if(E(n))return n;n|=0;if(!(n>=61&&n<=2958465))return U;let d=new Date((n-25569)*864e5);return[d.getUTCFullYear(),d.getUTCMonth()+1,d.getUTCDate()][k]};
const FN={
SUM:a=>SM(0,a),AVERAGE:a=>SM(1,a),MIN:a=>SM(2,a),MAX:a=>SM(3,a),
COUNT:a=>{let n=0;for(const x of a){let q=RC(x);if(q){for(const v of CL(q))typeof v=='number'&&n++;continue}let v=EV(x);v!=null&&!E(v)&&!E(TN(v))&&n++}return n},
IF:a=>{let c=TB(EV(a[0]));if(E(c))return c;return EV(a[c?1:2])},
VLOOKUP:a=>{let h=VH(a);if(E(h))return h;let[v,q]=h,c=WT(a[2]);if(E(c))return c;let p=a[3]?TB(EV(a[3])):!0;if(E(p))return p;if(c<1)return V;if(c>q[2]-q[0]+1)return R;let k=LK(v,q,p?1:0);if(k<0)return A;return CV(q[0]+c-1,q[1]+k)},
INDEX:a=>{let q=RC(a[0]);if(!q)return V;let r=WT(a[1]);if(E(r))return r;let c=a[2]?WT(a[2]):1;if(E(c))return c;if(r<1||c<1)return V;if(r>q[3]-q[1]+1||c>q[2]-q[0]+1)return R;return CV(q[0]+c-1,q[1]+r-1)},
MATCH:a=>{let h=VH(a);if(E(h))return h;let[v,q]=h,t=a[2]?WT(a[2]):1;if(E(t))return t;let k=LK(v,q,t);return k<0?A:k+1},
CONCAT:a=>{let s='';for(const x of a){let q=RC(x);for(const v of q?CL(q):[EV(x)]){let t=TT(v);if(E(t))return t;s+=t}}return s},
LEFT:a=>SD(a,1),RIGHT:a=>SD(a,0),
LEN:a=>{let t=TT(EV(a[0]));return E(t)?t:t.length},
DATE:a=>{let p=a.map(WT);for(const v of p)if(E(v))return v;if(p[0]<1900)return U;let M=p[0]*12+p[1]-1,y=M/12|0,t=new Date(0);t.setUTCFullYear(y,M%12,1);let s=t/864e5+p[2]-1+25569;if(!(s>=61&&s<=2958465))return U;return s},
YEAR:a=>PT(a,0),MONTH:a=>PT(a,1),DAY:a=>PT(a,2)};
const BN=(o,a,b)=>{if(o=='&'){let s=TT(a),t=TT(b);return E(s)?s:E(t)?t:s+t}if(o>'/'&&o!='^'){if(E(a))return a;if(E(b))return b;let k=OR(a,b);return o[1]?o=='<>'?k!=0:o=='<='?k<=0:k>=0:o=='='?k==0:o=='<'?k<0:k>0}let x=TN(a),y=TN(b);if(E(x))return x;if(E(y))return y;return o=='/'?y==0?Q:FI(x/y):o=='^'?x==0?y==0?U:y<0?Q:0:isNaN(x**y)?U:FI(x**y):FI(o=='+'?x+y:o=='-'?x-y:x*y)};
const EV=n=>{switch(n[0]){case 0:return n[1];case 1:return CV(n[1],n[2]);case 2:return V;case 3:return N;case 4:{let v=EV(n[2]),x=TN(v);return n[1]=='+'?v:E(x)?x:-x}case 5:{let x=TN(EV(n[1]));return E(x)?x:x/100}case 6:{let f=FN[n[1]];return f?f(n[2]):N}case 7:return BN(n[1],EV(n[2]),EV(n[3]))}};
mkdirSync(q,{recursive:!0});writeFileSync(q+'/values.txt',F.map(x=>x.k+'\t'+FM(CV(x.c,x.r))+'\n').join(''),{mode:0o644})}
