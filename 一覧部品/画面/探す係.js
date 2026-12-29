/* 後ろで動く係。ファイルの字を覚え、言葉を探し、抜き書きを作り、AI に渡す所を選ぶ。覚えているのは窓が開いている間だけ */
'use strict';
importScripts('読む部品.js'+self.location.search);
const T=new Map();   // 番号 → { n:名前, k:種類, t:字, pg:ページの頭, ls:行の頭, rn:行番号, sh:シートの頭 }
const post=(m,x)=>self.postMessage(m,x||[]), mc=new MessageChannel(); let wake=null; mc.port1.onmessage=()=>{const w=wake; wake=null; w?.();}; const Q=[]; mc.port1.onmessage=()=>Q.shift()?.(); const tick=()=>new Promise(r=>{Q.push(r); mc.port2.postMessage(0);});
const upper=(a,x)=>{let l=0,h=a.length; while(l<h){const m=(l+h)>>1; if(a[m]<=x)l=m+1; else h=m;} return l;};

function where(f,a){
  if(f.pg)return upper(f.pg,a)+(f.k===4?' ページ':' 枚目');
  if(f.rn&&f.rn.length){ const r=Math.max(0,upper(f.ls,a)-1), s=Math.max(0,upper(f.sh.map(x=>x[0]),a)-1); let c=1; for(let p=f.t.indexOf('\t',f.ls[r]);p>=0&&p<a;p=f.t.indexOf('\t',p+1))c++; return f.sh[s][1]+' の '+YM.colNm(c)+f.rn[r]; }
  return '';
}
async function read(n,b){
  const k=YM.kind(n), f={n,k,t:'',ok:true};
  if(!b.byteLength)return f;
  if(k===0){ const s=YM.decode(b); if(s===null)f.ok=false; else f.t=s; return f; }
  if(b[0]===0xD0&&b[1]===0xCF){f.ok=false; f.why='パスワード'; return f;}
  const z=YM.zip(b.buffer.slice(b.byteOffset,b.byteOffset+b.byteLength));
  if(k===1)f.t=await YM.docx(z);
  else if(k===3){ f.pg=[]; let t=''; for(const s of await YM.pptx(z)){f.pg.push(t.length); t+=[...s.t,...s.m].join('\n')+'\n';} f.t=t; }
  else if(k===2){ const p=[], ls=[], rn=[], sh=[]; let L=0; await YM.xlsx(z,s=>{ sh.push([L,s.name]); if(s.big)f.big=true; for(const [no,c] of s.rows){ let l='', q=1; for(const [cn,o] of c){ if(cn>q)l+='\t'.repeat(cn-q); q=cn; l+=o.indexOf('\n')<0&&o.indexOf('\t')<0?o:o.replace(/[\r\n\t]+/g,' '); } ls.push(L); rn.push(no); l+='\n'; p.push(l); L+=l.length; } }); f.t=p.join(''); f.ls=Int32Array.from(ls); f.rn=Int32Array.from(rn); f.sh=sh; }
  return f;
}

let gen=0;
const op={
  async bundle(m){ const done=[]; let p=0; for(const [i,n,len] of m.list){ const b=new Uint8Array(m.buf,p,len); p+=len; let f; try{ f=await read(n,b); }catch(e){ f={n,k:YM.kind(n),t:'',ok:false}; } T.set(i,f); done.push([i,f.t.length,f.ok?1:0]); } post({op:'done',b:m.b,list:done}); },
  pages(m){ const f={n:m.n,k:4,t:'',pg:[],ok:true}; let t=''; for(const s of m.pages){f.pg.push(t.length); t+=s+'\n';} f.t=t; T.set(m.i,f); post({op:'done',b:-1,list:[[m.i,t.length,t.trim()?1:2]]}); },
  async find(m){
    const my=gen=m.g, G=m.q.groups.map(s=>new RegExp(s,'u')), X=m.q.ex.map(s=>new RegExp(s,'u')), A=YM.rx(m.q.all); let out=[], t=performance.now();
    for(const i of m.ids){ const f=T.get(i); if(!f)continue; const n=m.where===1?'':f.n, b=m.where===2?'':f.t;
      if(G.every(r=>r.test(n)||r.test(b))&&!X.some(r=>r.test(n)||r.test(b))){ let c=0; if(A&&b){A.lastIndex=0; while(c<1000&&A.exec(b))c++;} out.push(i,c); }
      if(performance.now()-t>15){ if(out.length)post({op:'hits',g:my,res:out}); out=[]; await tick(); if(gen!==my)return; t=performance.now(); } }
    post({op:'hits',g:my,res:out,end:true});
  },
  /* 抜き書き。言葉の組ごとに 1 行ずつ、余れば続きの当たりから */
  snip(m){
    const A=YM.rx(m.q.all), G=m.q.groups.map(s=>new RegExp(s,'u')), res=[];
    for(const i of m.ids){ const f=T.get(i), o=[]; res.push([i,o]); if(!f||!A||!f.t)continue; const b=f.t, L=[], need=new Set(G.keys()); let k=-1; A.lastIndex=0;
      for(let h;(h=A.exec(b))&&++k<1500;){ const a=h.index, ls=b.lastIndexOf('\n',a-1)+1; let l=L[L.length-1]; if(!l||l.ls!==ls){ if(L.length>=m.max&&!need.size)break; l={ls,a,k,h:[],g:0}; L.push(l); } l.h.push([a,h[0].length]); for(const j of need)if(G[j].test(h[0])){need.delete(j); l.g=1;} }
      const pick=[...L.filter(l=>l.g),...L.filter(l=>!l.g)].slice(0,m.max).sort((x,y)=>x.a-y.a);
      for(const l of pick){ let e=b.indexOf('\n',l.a); if(e<0)e=b.length; let s=Math.max(l.ls,l.a-(m.wide?30:14)); e=Math.min(e,s+(m.wide?170:110)); while(s<l.a&&/\s/.test(b[s]))s++; o.push({a:l.a,k:l.k,w:where(f,l.a),s:(s>l.ls?'…':'')+b.slice(s,e).replace(/\t/g,' '),h:l.h.filter(x=>x[0]+x[1]<=e).map(x=>[x[0]-s+(s>l.ls?1:0),x[1]])}); } }
    post({op:'snip',r:m.r,res});
  },
  /* 言葉ごとに、どのファイルに何回出るか */
  text(m){ const f=T.get(m.i); post({op:'re',r:m.r,res:(f?.t||'').slice(m.a,m.e)}); },
  /* 似ているかは、漢字・カタカナの 2 字続きと英語の語の出方で見る（まず全部で何本に出る語か→珍しい語ほど重く） */
  async df(m){ const d=new Uint32Array(B); let t=performance.now(); for(const i of m.ids){ const f=T.get(i); if(!f)continue; const c=count(f); for(let k=0;k<c[0].length;k++)d[c[0][k]]++; if(performance.now()-t>20){await tick(); t=performance.now();} } post({op:'re',r:m.r,res:d}); },
  async vec(m){ const out=[]; let t=performance.now(); for(const i of m.ids){ const f=T.get(i); if(!f)continue; const [H,N]=count(f), a=[]; for(let k=0;k<H.length;k++){ const h=H[k]; if(m.d[h]<2)continue; const w=(1+Math.log(N[k]))*Math.log(m.n/m.d[h]); if(a.length>=48&&w<=a[47][1])continue; let p=a.length; while(p&&a[p-1][1]<w)p--; a.splice(p,0,[h,w]); if(a.length>48)a.length=48; } f.fc=null; const z=Math.sqrt(a.reduce((s,x)=>s+x[1]*x[1],0))||1; out.push([i,Uint16Array.from(a,x=>x[0]),Float32Array.from(a,x=>x[1]/z)]); if(performance.now()-t>20){await tick(); t=performance.now();} } post({op:'re',r:m.r,res:out}); },
  drop(m){ for(const i of m.ids)T.delete(i); }
};
const B=65536, cnt=new Uint16Array(B), used=new Uint16Array(B); let un=0;
function count(f){
  if(f.fc)return f.fc; const s=f.n+'\n'+(f.t.length>40000?f.t.slice(0,28000)+'\n'+f.t.slice(-12000):f.t); let pr=0, h=0, n=0, x; for(let k=0;k<un;k++)cnt[used[k]]=0; un=0;
  for(let p=0;p<s.length;p++){ const c=s.charCodeAt(p), l=c|32;
    if(l>=97&&l<=122&&c<128){h=(Math.imul(h,33)+l)|0; n++; pr=0; continue;} if(n){ if(n>2&&n<22){x=(h^(h>>>16))&0xFFFF; if(cnt[x]++===0)used[un++]=x;} h=0; n=0; }
    if((c>=0x4E00&&c<=0x9FFF)||(c>=0x30A1&&c<=0x30FC)){ if(pr){x=((Math.imul(pr,40503)^Math.imul(c,2654435))>>>3)&0xFFFF; if(cnt[x]++===0)used[un++]=x;} pr=c; } else pr=0; }
  const H=used.slice(0,un), N=new Uint16Array(un); for(let k=0;k<un;k++)N[k]=cnt[H[k]]; return f.fc=[H,N];
}
self.onmessage=e=>{ const m=e.data; try{ const r=op[m.op](m); r?.catch?.(x=>post({op:'bad',m:m.op,e:String(x)})); }catch(x){ post({op:'bad',m:m.op,e:String(x),r:m.r}); } };
