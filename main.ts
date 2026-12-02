import fs from'node:fs';
const{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env;
const er=c=>({e:c}),VE='#VALUE!',NM='#NAME?',NA='#N/A',DV='#DIV/0!',NU='#NUM!',RF='#REF!',CI='#CIRC!';
const iE=v=>v?.e!==undefined,iR=v=>v?.t=='g',iN=v=>v===+v,iS=v=>v?.split;
const AR='SUM199AVERAGE199MIN199MAX199COUNT199CONCAT199IF203VLOOKUP304INDEX203MATCH203LEFT102RIGHT102LEN101DATE303YEAR101MONTH101DAY101';
function cx(v,m){if(iR(v))throw er(VE);if(v==null)return m==1?'':m==2?false:0;if(iN(v))return m==1?+v.toPrecision(15)+'':m==2?v!==0:v;if(typeof v=='boolean')return m==1?v?'TRUE':'FALSE':+v;if(m==1)return v;if(m==2){const s=v.toLowerCase();if(s!='true'&&s!='false')throw er(VE);return s=='true'}const p=/^([+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?)(%?)$/.exec(v.trim());if(!p)throw er(VE);const x=+p[1];return p[2]?x/100:x}
const ti=v=>Math.trunc(cx(v,0));
function cp(a,b){const n=(x,y)=>x==null?(iN(y)?0:iS(y)?'':false):x;let x=n(a,b),y=n(b,a);const k=v=>iN(v)?0:iS(v)?1:2,X=k(x),Y=k(y);if(X!=Y)return X-Y;if(iN(x))return x-y;if(iS(x)){const p=x.toLowerCase(),q=y.toLowerCase();return(p>q)-(p<q)}return(x?1:0)-(y?1:0)}
function lk(v,vs,ty){let l=-1;for(let i=0;i<vs.length;i++){const x=vs[i];if(x===null||iE(x)||typeof x!=typeof v)continue;const c=cp(x,v);if(!ty){if(!c)return i}else{if(ty*c>0)break;l=i}}return l}
const RR=/^\$?([A-Z])\$?(\d+)$/i;
function ps(s){const R=/"(?:""|[^"])*"|\d+(?:\.\d+)?|[\w$]+|<>|<=|>=|\S/g,T=s.match(R)||[];let i=0;
const pk=()=>T[i]||'',nx=()=>T[i++]||'',o=v=>pk()==v,e=v=>o(v)&&nx();
function r(w){const m=RR.exec(w);return m?{r:+m[2],c:m[1].charCodeAt(0)&31}:null}
function a(){const t=nx();if(!t)return{t:'x'};if(t[0]=='"')return{t:'s',v:t.slice(1,-1).replace(/""/g,'"')};if(+t==t)return{t:'n',v:+t};if(t=='('){const x=g(0);if(!e(')'))throw 0;return{t:'p',a:x}}if(t[0]=='$'||t[0]>='A'){if(o('(')){nx();const q=[];if(!e(')')){for(;q.push(g(0)),e(','););if(!e(')'))throw 0}return{t:'f',n:t.toUpperCase(),a:q}}const u=t.toUpperCase();if(u=='TRUE'||u=='FALSE')return{t:'b',v:u=='TRUE'};const z=r(t);if(z){if(e(':')){const z2=r(nx());if(!z2)throw 0;return{t:'g',a:z,b:z2}}return{t:'r',r:z.r,c:z.c}}return{t:'x'}}}
function u(){if('-+'.includes(pk())){const s=nx();return{t:'u'+s,a:u()}}let x=a();while(e('%'))x={t:'%',a:x};return x}
const O={'=':0,'<>':0,'<':0,'>':0,'<=':0,'>=':0,'&':1,'+':2,'-':2,'*':3,'/':3,'^':4};
function g(m){let x=u();for(;;){const q=O[pk()];if(!(q>=m))break;x={t:nx(),l:x,r:g(q+1)}}return x}
return g(0)}
function rc(n){if(!'rg'.includes(n.t))return null;const g=n.t=='r'?[n.r,n.r,n.c,n.c]:[Math.min(n.a.r,n.b.r),Math.max(n.a.r,n.b.r),Math.min(n.a.c,n.b.c),Math.max(n.a.c,n.b.c)],o=[];for(let r=g[0];r<=g[1];r++)for(let c=g[2];c<=g[3];c++)o.push([r,c]);return o}
for(const id of fs.readdirSync(I)){
const L=fs.readFileSync(I+'/'+id+'/workbook.txt','utf8').split('\n').filter(Boolean);
const cl=new Map(),fm=[];
for(const ln of L){const[rf,ct]=ln.split('\t'),r=+rf.slice(1),c=rf.charCodeAt(0)-64,k=r+','+c;
if(ct[0]=='='){let ast={t:'x'};try{ast=ps(ct.slice(1))}catch{}cl.set(k,{f:1,ast});fm.push([rf,r,c,k]);continue}
const v=ct[0]=="'"?ct.slice(1):ct=='TRUE'?true:ct=='FALSE'?false:/^-?\d+(\.\d+)?$/.test(ct)?+ct:ct;cl.set(k,{v})}
function dp(k){const s=new Set(),st=[cl.get(k).ast];while(st.length){const x=st.pop();if(typeof x!='object')continue;if(Array.isArray(x)){st.push(...x);continue}const cs='rg'.includes(x.t)&&rc(x);if(cs)for(const q of cs){const w=q[0]+','+q[1];if(cl.get(w)?.f)s.add(w)}st.push(x.l,x.r,x.a)}return s}
for(const z of fm){const sn=new Set(),st=[...dp(z[3])];while(st.length){const n=st.pop();if(n==z[3]){cl.get(z[3]).circ=true;break}if(sn.has(n))continue;sn.add(n);st.push(...dp(n))}}
function va(r,c){const z=cl.get(r+','+c);if(!z)return null;if(!z.f||z.v!==undefined)return z.v;if(z.circ)return er(CI);try{z.v=ev(z.ast)}catch(e){z.v=e?.e?e:er(VE)}return z.v}
function vr(r,c){const v=va(r,c);if(iE(v))throw v;return v}
function ev(n){const t=n.t;if('nsb'.includes(t))return n.v;if(t=='x')throw er(NM);if(t=='p')return ev(n.a);if(t=='r')return vr(n.r,n.c);if(t=='g')return n;if(t=='f')return fn(n);if(t[0]=='u'||t=='%'){const v=ev(n.a);if(t=='u+'){if(iR(v))throw er(VE);return v}const x=cx(v,0);return t=='%'?x/100:-x}return bn(n)}
function bn(n){const l=ev(n.l),r=ev(n.r);
if(n.t=='&')return cx(l,1)+cx(r,1);
if(/[<=>]/.test(n.t)){const c=cp(l,r);return eval('c'+(n.t=='='?'==':n.t=='<>'?'!=':n.t)+'0')}
const a=cx(l,0),b=cx(r,0);
if(n.t=='^'){if(!a&&!b)throw er(NU);if(!a&&b<0)throw er(DV);const x=a**b;if(x!=x||!isFinite(x))throw er(NU);return x}
if(n.t=='/'&&b===0)throw er(DV);
const x=eval(a+n.t+'('+b+')');
if(!isFinite(x))throw er(NU);return x}
function it(A,f,s){for(const a of A){const cs=rc(a);if(cs)for(const w of cs)f(va(w[0],w[1]),1);else{let v;try{v=ev(a)}catch(e){if(s)continue;throw e}f(v)}}}
function tb(A){const v=ev(A[0]);if(v==null)throw er(NA);if(!'rg'.includes(A[1].t))throw er(VE);const g=rc(A[1]);return[v,g,g.at(-1)[1]-g[0][1]+1]}
function fn(n){const A=n.a,F=n.n,i=AR.indexOf(F);if(i<0)throw er(NM);const L=i+F.length,a=+AR.slice(L,L+3);if(A.length<(a/100|0)||A.length>a%100)throw er(VE);
switch(F){
case'SUM':case'AVERAGE':case'MIN':case'MAX':{const ns=[];it(A,(v,c)=>{if(iE(v))throw v;if(c){if(iN(v))ns.push(v);return}ns.push(cx(v,0))});if(F[0]=='M')return ns.length?Math[F[1]=='I'?'min':'max'](...ns):0;let s=0;for(const x of ns)if(!isFinite(s+=x))throw er(NU);if(F=='SUM')return s;if(!ns.length)throw er(DV);return s/ns.length}
case'COUNT':{let k=0;it(A,(v,c)=>{if(c){if(iN(v))k++;return}if(typeof v!='object'){try{cx(v,0);k++}catch{}}},1);return k}
case'IF':{const d=cx(ev(A[0]),2);if(d)return ev(A[1]);return A.length>2?ev(A[2]):false}
case'VLOOKUP':{const[v,g,w]=tb(A);const col=ti(ev(A[2]));const ap=A.length>3?cx(ev(A[3]),2):true,r1=g[0][0],c1=g[0][1];if(col<1)throw er(VE);if(col>w)throw er(RF);const vs=g.filter((_,i)=>i%w==0).map(z=>va(z[0],c1));const ix=lk(v,vs,ap?1:0);if(ix<0)throw er(NA);return vr(r1+ix,c1+col-1)}
case'INDEX':{if(!'rg'.includes(A[0].t))throw er(VE);const g=rc(A[0]),r1=g[0][0],c1=g[0][1],w=g.at(-1)[1]-c1+1,h=g.length/w;let row=ti(ev(A[1])),col=A.length>2?ti(ev(A[2])):1;if(h==1&&w>1&&A.length<3){col=row;row=1}if(row<1)throw er(VE);if(row>h||col>w)throw er(RF);if(col<1)throw er(VE);return vr(r1+row-1,c1+col-1)}
case'MATCH':{const[v,g,w]=tb(A);let ty=A.length>2?Math.sign(ti(ev(A[2]))):1;const h=g.length/w;if(h>1&&w>1)throw er(NA);const ix=lk(v,g.map(u=>va(u[0],u[1])),ty);if(ix<0)throw er(NA);return ix+1}
case'CONCAT':{let s='';it(A,v=>{const t=cx(v,1);if(iE(t))throw t;s+=t});return s}
case'LEFT':case'RIGHT':{const s=cx(ev(A[0]),1);const nn=A.length>1?ti(ev(A[1])):1;if(nn<0)throw er(VE);return F[0]=='L'?s.slice(0,nn):nn?s.slice(-nn):''}
case'LEN':{const s=cx(ev(A[0]),1);return s.length}
case'DATE':{const[y,m,d]=A.map(x=>ti(ev(x)));if(y<1900||y>9999)throw er(NU);const s=Date.UTC(y,m-1,d)/864e5+25569;if(!(s>=61&&s<=2958465))throw er(NU);return s}
case'YEAR':case'MONTH':case'DAY':{const s=Math.floor(cx(ev(A[0]),0));if(s<61||s>2958465)throw er(NU);const dt=new Date((s-25569)*864e5);return F[0]=='Y'?dt.getUTCFullYear():F[0]=='M'?dt.getUTCMonth()+1:dt.getUTCDate()}
}}
let o='';
for(const z of fm){const v=va(z[1],z[2]);o+=z[0]+'\t'+(v===null?'0':iE(v)?v.e:iN(v)?v:iS(v)?JSON.stringify(v):v?'TRUE':'FALSE')+'\n'}
fs.mkdirSync(O+'/'+id,{recursive:true});
fs.writeFileSync(O+'/'+id+'/values.txt',o)}
