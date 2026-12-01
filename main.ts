import{mkdirSync as m,readdirSync as r,readFileSync as f,writeFileSync as w}from'node:fs';
const I=process.env.MAKEFUN_INPUT_DIR||'/input',O=process.env.MAKEFUN_OUTPUT_DIR||'/output';
const X=v=>v&&typeof v=='object',K=v=>typeof v=='number'?0:typeof v=='string'?1:2;
const vE={e:'#VALUE!'},nA={e:'#N/A'},rF={e:'#REF!'},nM={e:'#NUM!'},dZ={e:'#DIV/0!'},nQ={e:'#NAME?'},cC={e:'#CIRC!'};
const F0=x=>!isFinite(x)?nM:x===0?0:x,D0=Date.UTC(1899,11,30);
const W=(g,f)=>{for(let r=g[2];r<=g[3];r++)for(let c=g[0];c<=g[1];c++){let z=f(c,r);if(z)return z}};
function N(v){if(v===undefined)return 0;if(typeof v=='number')return v;if(typeof v=='boolean')return v?1:0;if(X(v))return v;let m=/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?(%)?$/.exec(v.trim());if(!m)return vE;let x=+m[1];if(m[3])x/=100;return x}
function T(v){if(v===undefined)return'';if(typeof v=='string')return v;if(typeof v=='boolean')return v?'TRUE':'FALSE';if(X(v))return v;return String(+v.toPrecision(15))}
function B(v){if(typeof v=='boolean')return v;if(typeof v=='number')return v!==0;if(v===undefined)return false;if(X(v))return v;return{true:true,false:false}[v.toLowerCase()]??vE}
function C(a,b){if(X(a))return a;if(X(b))return b;if(a===undefined)a=K(b)==0?0:K(b)==1?'':false;if(b===undefined)b=K(a)==0?0:K(a)==1?'':false;let x=K(a),y=K(b);if(x!=y)return x-y;if(typeof a=='string')a=a.toLowerCase(),b=b.toLowerCase();return a<b?-1:+(a>b)}
function Y(s){let t=[],i=0;while(i<s.length){let h=s[i],u=s.slice(i);if(h<=' '){i++;continue}let m=/^\d+(\.\d+)?/.exec(u);if(m){t.push(['n',+m[0]]);i+=m[0].length;continue}if(h=='"'){m=/^"((?:[^"]|"")*)"/.exec(u);t.push(['s',m[1].replace(/""/g,'"')]);i+=m[0].length;continue}m=/^[A-Za-z$][A-Za-z0-9$]*/.exec(u);if(m){t.push(['w',m[0]]);i+=m[0].length;continue}if((h=='<'||h=='>')&&(s[i+1]=='='||h=='<'&&s[i+1]=='>')){t.push(['o',s.slice(i,i+2)]);i+=2;continue}t.push(['o',h]);i++}return t}
const R=w=>{let m=/^\$?([A-Z])\$?(\d+)$/i.exec(w);return m?[4,m[1].toUpperCase().charCodeAt(0)-65,+m[2]]:0};
function P(s){let t=Y(s),p=0,rf=[];const k=()=>t[p],q=()=>t[p++],O2=v=>{let z=k();return z&&z[0]=='o'&&z[1]==v};
function A(){let e=k();q();
if(e[0]=='n'||e[0]=='s')return[e[0]=='n'?0:1,e[1]];
if(e[0]=='o'&&e[1]=='('){let x=F();q();return x}
if(e[0]=='w'){let w=e[1];
if(O2('(')){q();let a=[];while(!O2(')')){a.push(F());if(O2(','))q()}q();return[6,w.toUpperCase(),a]}
let g=R(w);if(g){if(O2(':')){q();let e2=k();q();let g2=e2&&e2[0]=='w'?R(e2[1]):0;if(g2){let z=[5,g,g2];rf.push(z);return z}}rf.push(g);return g}
let u=w.toUpperCase();return u=='TRUE'?[2,true]:u=='FALSE'?[2,false]:[3]}
return[3]}
function S(){let v=O2('-')?'-':O2('+')?'+':0;if(v){q();let x=S();return v=='-'?[8,x]:x}return A()}
function G(){let e=S();while(O2('%')){q();e=[9,e]}return e}
const H=(z,o)=>()=>{let e=z();for(;;){let t2=k();if(!t2||t2[0]!='o'||!o.includes(t2[1]))break;q();e=[7,t2[1],e,z()]}return e};
let F=G;for(let o of[['^'],['*','/'],['+','-'],['&'],['=','<>','<','>','<=','>=']])F=H(F,o);
return[F(),rf]}
const S2=(a,b)=>[Math.min(a,b),Math.max(a,b)];
const V=n=>n[0]==4?[n[1],n[1],n[2],n[2]]:n[0]==5?[...S2(n[1][1],n[2][1]),...S2(n[1][2],n[2][2])]:0;
const AC={SUM:19,AVERAGE:19,MIN:19,MAX:19,COUNT:19,CONCAT:19,IF:23,VLOOKUP:34,INDEX:23,MATCH:23,LEFT:12,RIGHT:12,LEN:11,DATE:33,YEAR:11,MONTH:11,DAY:11};
const YM={SUM:0,AVERAGE:1,MIN:2,MAX:3},YD={YEAR:0,MONTH:1,DAY:2};
function Z(g){let M={},O=[];
for(let ln of f(g+'/workbook.txt','utf8').split('\n')){if(!ln)continue;let y=ln.split('\t'),s=y[1],g2=R(y[0]),h={c:g2[1],r:g2[2],f:y[0]};
if(s[0]=='='){let z=P(s.slice(1));h.a=z[0];h.rf=z[1]}else h.v=s[0]=="'"?s.slice(1):s=='TRUE'?true:s=='FALSE'?false:/^-?\d+(\.\d+)?$/.test(s)?+s:s;
M[h.c+','+h.r]=h;O.push(h)}
let F=O.filter(h=>h.a),S=new Set(F.map(h=>h.c+','+h.r));
for(let h of F){h.e=[];for(let n of h.rf)W(V(n),(c,r)=>{let k=c+','+r;if(S.has(k))h.e.push(k)})}
let G={};
for(let h of F){let k=h.c+','+h.r,z=new Set([k]),q=[...h.e];while(q.length){let x=q.pop();if(x==k){G[k]=1;break}if(!z.has(x)){z.add(x);let y=M[x];if(y&&y.e)q.push(...y.e)}}}
let J={};
function $(a,b){let k=a+','+b;if(k in J)return J[k];let h=M[k],v=!h?undefined:!h.a?h.v:G[k]?cC:e(h.a);J[k]=v;return v}
function l(v,s,t){let o=-1;for(let i=0;i<s.length;i++){let u=s[i];if(u===undefined||X(u)||K(u)!=K(v))continue;let d=C(u,v);if(t==0){if(d==0)return i}else{if(t==1?d>0:d<0)break;o=i}}return t==0?-1:o}
function q(n){let m=N(e(n));if(X(m))return m;return Math.trunc(m)}
function y(t,a){let s=0,n=0,A=Infinity,B=-Infinity;
const U2=v=>{if(X(v))return v;if(typeof v=='number'){s+=v;n++;if(v<A)A=v;if(v>B)B=v}return 0};
for(let x of a){let g=V(x),z;if(g){z=W(g,(c,r)=>U2($(c,r)));if(z)return z}else{z=U2(N(e(x)));if(z)return z}}
if(t==0)return F0(s);
if(t==1){if(!n)return dZ;return F0(s/n)}
return n==0?0:t==2?A:B}
function j(n){let h=n[1],a=n[2],L=AC[h];if(!L)return nQ;if(a.length<(L/10|0)||a.length>L%10)return vE;
if(h in YM)return y(YM[h],a);
if(h=='COUNT'){let z=0;for(let x of a){let g=V(x);if(g)W(g,(c,r)=>{if(typeof $(c,r)=='number')z++});else{let v=e(x);if(X(v))continue;if(typeof v=='number'||typeof v=='boolean')z++;else if(typeof v=='string'&&!X(N(v)))z++}}return z}
if(h=='CONCAT'){let o='';for(let x of a){let g=V(x);if(g){let z=W(g,(c,r)=>{let v=$(c,r);if(X(v))return v;o+=T(v)});if(z)return z}else{let v=e(x);if(X(v))return v;o+=T(v)}}return o}
if(h=='IF'){let c=B(e(a[0]));if(X(c))return c;return c?e(a[1]):a[2]?e(a[2]):false}
if(h=='VLOOKUP'){let v=e(a[0]);if(X(v))return v;if(v===undefined)return nA;let g=V(a[1]);if(!g)return vE;let d=q(a[2]);if(X(d))return d;let p=true;if(a[3]){let t=B(e(a[3]));if(X(t))return t;p=t}if(d<1)return vE;if(d>g[1]-g[0]+1)return rF;let s=[];W([g[0],g[0],g[2],g[3]],(c,r)=>{s.push($(c,r))});let i=l(v,s,p?1:0);if(i<0)return nA;return $(g[0]+d-1,g[2]+i)}
if(h=='INDEX'){let g=V(a[0]);if(!g)return vE;let d,u;if(a.length==2){d=q(a[1]);if(X(d))return d;if(g[2]==g[3]&&g[1]>g[0]){u=d;d=1}else u=1}else{d=q(a[1]);if(X(d))return d;u=q(a[2]);if(X(u))return u}if(d<1||u<1)return vE;if(d>g[3]-g[2]+1||u>g[1]-g[0]+1)return rF;return $(g[0]+u-1,g[2]+d-1)}
if(h=='MATCH'){let v=e(a[0]);if(X(v))return v;if(v===undefined)return nA;let g=V(a[1]);if(!g)return vE;let t=1;if(a[2]){let z=q(a[2]);if(X(z))return z;t=z>0?1:z<0?-1:0}if(g[3]>g[2]&&g[1]>g[0])return nA;let s=[];W(g,(c,r)=>{s.push($(c,r))});let i=l(v,s,t);return i<0?nA:i+1}
if(h=='LEFT'||h=='RIGHT'){let v=e(a[0]);if(X(v))return v;let s=T(v),m=1;if(a[1]){m=q(a[1]);if(X(m))return m}if(m<0)return vE;return h=='LEFT'?s.slice(0,m):m>=s.length?s:s.slice(s.length-m)}
if(h=='LEN'){let v=e(a[0]);if(X(v))return v;return T(v).length}
if(h=='DATE'){let z=a.map(q);for(let t of z)if(X(t))return t;let y1=z[0],m1=z[1],d1=z[2];if(y1<1900||y1>9999)return nM;let s=(Date.UTC(y1,m1-1,d1)-D0)/864e5;if(s<61||s>2958465)return nM;return s}
if(h in YD){let v=e(a[0]);if(X(v))return v;let n=N(v);if(X(n))return n;let s=Math.floor(n);if(s<61||s>2958465)return nM;let d=new Date(D0+s*864e5);return[d.getUTCFullYear(),d.getUTCMonth()+1,d.getUTCDate()][YD[h]]}
return nQ}
function e(n){let k=n[0];
if(k<4)return k<3?n[1]:nQ;
if(k==4)return $(n[1],n[2]);
if(k==5)return vE;
if(k==8){let v=N(e(n[1]));if(X(v))return v;return -v}
if(k==9){let v=N(e(n[1]));if(X(v))return v;return F0(v/100)}
if(k==6)return j(n);
let o=n[1];
if(o=='&'){let a=e(n[2]);if(X(a))return a;let b=e(n[3]);if(X(b))return b;return T(a)+T(b)}
if(o[0]=='='||o[0]=='<'||o[0]=='>'){let d=C(e(n[2]),e(n[3]));if(X(d))return d;return{'=':d==0,'<>':d!=0,'<':d<0,'>':d>0,'<=':d<=0,'>=':d>=0}[o]}
let a=N(e(n[2]));if(X(a))return a;let b=N(e(n[3]));if(X(b))return b;let x;
if(o=='/'){if(b===0)return dZ;x=a/b}else if(o=='^'){if(a===0&&b===0)return nM;if(a===0&&b<0)return dZ;x=Math.pow(a,b);if(isNaN(x))return nM}else x={'+':a+b,'-':a-b,'*':a*b}[o];
return F0(x)}
let Q=v=>v===undefined?'0':typeof v=='number'?String(v):typeof v=='string'?JSON.stringify(v):typeof v=='boolean'?(v?'TRUE':'FALSE'):v.e;
return F.map(h=>h.f+'\t'+Q($(h.c,h.r))+'\n').join('')}
for(let id of r(I).sort()){let d=O+'/'+id;m(d,{recursive:true});w(d+'/values.txt',Z(I+'/'+id))}
