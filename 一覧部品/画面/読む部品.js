/* 窓（一覧窓.html）と、後ろで探す係（探す係.js）の両方が使う部品。言葉の探し方と、ファイルから字を取り出す所 */
(function(g){
'use strict';
/* 言葉 → 全角半角・ひらがなカタカナ・大文字小文字を区別しない探し方。表は Windows の文字の写し（LCMapStringEx）から取った */
const ONE=["00０","11１","22２","33３","44４","55５","66６","77７","88８","99９","  　","!!！","\"\"“”＂","##＃","$$＄","%%％","&&＆","''‘’＇","((（","))）","**＊","++＋",",,，","--－","..．","//／","::：",";;；","<<＜","==＝",">>＞","??？","@@＠","aAaＡａ","bBbＢｂ","cCcＣｃ","dDdＤｄ","eEeＥｅ","fFfＦｆ","gGgＧｇ","hHhＨｈ","iIiＩｉ","jJjＪｊ","kKkＫｋ","lLlＬｌ","mMmＭｍ","nNnＮｎ","oOoＯｏ","pPpＰｐ","qQqＱｑ","rRrＲｒ","sSsＳｓ","tTtＴｔ","uUuＵｕ","vVvＶｖ","wWwＷｗ","xXxＸｘ","yYyＹｙ","zZzＺｚ","[[［","]]］","^^＾","__＿","``｀","{{｛","||｜","}}｝","~~～","¢¢￠","££￡","¥¥￥","¦¦￤","¬¬￢","¯¯￣","₩₩￦","､、､","｡。｡","｢「｢","｣」｣","ｧぁァｧ","ｱあアｱ","ｨぃィｨ","ｲいイｲ","ｩぅゥｩ","ｳうウｳ","ｪぇェｪ","ｴえエｴ","ｫぉォｫ","ｵおオｵ","ｶかカｶ","ｷきキｷ","ｸくクｸ","ｹけケｹ","ｺこコｺ","ｻさサｻ","ｼしシｼ","ｽすスｽ","ｾせセｾ","ｿそソｿ","ﾀたタﾀ","ﾁちチﾁ","ｯっッｯ","ﾂつツﾂ","ﾃてテﾃ","ﾄとトﾄ","ﾅなナﾅ","ﾆにニﾆ","ﾇぬヌﾇ","ﾈねネﾈ","ﾉのノﾉ","ﾊはハﾊ","ﾋひヒﾋ","ﾌふフﾌ","ﾍへヘﾍ","ﾎほホﾎ","ﾏまマﾏ","ﾐみミﾐ","ﾑむムﾑ","ﾒめメﾒ","ﾓもモﾓ","ｬゃャｬ","ﾔやヤﾔ","ｭゅュｭ","ﾕゆユﾕ","ｮょョｮ","ﾖよヨﾖ","ﾗらラﾗ","ﾘりリﾘ","ﾙるルﾙ","ﾚれレﾚ","ﾛろロﾛ","ヮゎヮ","ﾜわワﾜ","ヰゐヰ","ヱゑヱ","ｦをヲｦ","ﾝんンﾝ","ヵゕヵ","ヶゖヶ","ﾞ゙゛ﾞ","ﾟ゚゜ﾟ","ヽゝヽ","･・･","ｰーｰ","ﾡㄱﾡ","ﾢㄲﾢ","ﾣㄳﾣ","ﾤㄴﾤ","ﾥㄵﾥ","ﾦㄶﾦ","ﾧㄷﾧ","ﾨㄸﾨ","ﾩㄹﾩ","ﾪㄺﾪ","ﾫㄻﾫ","ﾬㄼﾬ","ﾭㄽﾭ","ﾮㄾﾮ","ﾯㄿﾯ","ﾰㅀﾰ","ﾱㅁﾱ","ﾲㅂﾲ","ﾳㅃﾳ","ﾴㅄﾴ","ﾵㅅﾵ","ﾶㅆﾶ","ﾷㅇﾷ","ﾸㅈﾸ","ﾹㅉﾹ","ﾺㅊﾺ","ﾻㅋﾻ","ﾼㅌﾼ","ﾽㅍﾽ","ﾾㅎﾾ","ￂㅏￂ","ￃㅐￃ","ￄㅑￄ","ￅㅒￅ","ￆㅓￆ","ￇㅔￇ","ￊㅕￊ","ￋㅖￋ","ￌㅗￌ","ￍㅘￍ","ￎㅙￎ","ￏㅚￏ","ￒㅛￒ","ￓㅜￓ","ￔㅝￔ","ￕㅞￕ","ￖㅟￖ","ￗㅠￗ","ￚㅡￚ","ￛㅢￛ","ￜㅣￜ","ﾠㅤﾠ"], TWO=["ｶﾞがガ","ｷﾞぎギ","ｸﾞぐグ","ｹﾞげゲ","ｺﾞごゴ","ｻﾞざザ","ｼﾞじジ","ｽﾞずズ","ｾﾞぜゼ","ｿﾞぞゾ","ﾀﾞだダ","ﾁﾞぢヂ","ﾂﾞづヅ","ﾃﾞでデ","ﾄﾞどド","ﾊﾞばバ","ﾊﾟぱパ","ﾋﾞびビ","ﾋﾟぴピ","ﾌﾞぶブ","ﾌﾟぷプ","ﾍﾞべベ","ﾍﾟぺペ","ﾎﾞぼボ","ﾎﾟぽポ","ｳﾞゔヴ","ヽﾞゞヾ","ﾜﾞヷ","ヰﾞヸ","ヱﾞヹ","ｦﾞヺ"], S1={}, S2={}, FO={};
for(const l of ONE){const k=l[0]; S1[k]=[...new Set(l)].join(''); for(const c of l)FO[c]=k;}
for(const l of TWO){const k=l.slice(0,2); S2[k]=l.slice(2); for(const c of l.slice(2))FO[c]=k;}
const fold=s=>{let o=''; for(const c of s)o+=FO[c]??c.toLowerCase(); return o;};
const cls=s=>[...s].length===1?s.replace(/[\\^$.*+?()[\]{}|\/]/g,'\\$&'):'['+s.replace(/[\\\]\[^-]/g,'\\$&')+']';
function word(w,sp){
  const f=[...fold(w)], o=[];
  for(let i=0;i<f.length;i++){ const c=f[i], n=f[i+1], u=c.toUpperCase(), one=cls(S1[c]||(u!==c&&[...u].length===1?c+u:c)), two=n&&S2[c+n];
    if(two){o.push('(?:'+cls(two)+'|'+one+cls(S1[n])+')'); i++;} else o.push(one); }
  return o.join(sp||'');
}
/* 空白で区切ると全部が入っている物・a|b はどちらか・-x は含まない・「…」は続きの文（間の空白や改行は無視） */
function parse(all,any,not){
  const G=[], X=[], W=[];
  const tok=s=>[...(s||'').replace(/\u3000/g,' ').matchAll(/(-?)(?:「([^」]+)」?|"([^"]+)"?|(\S+))/g)].map(m=>({no:m[1]==='-',w:m[2]??m[3]??m[4],ph:m[4]===undefined}));
  const src=(w,ph)=>ph?word(w.replace(/\s+/g,''),'\\s*'):word(w), alts=t=>t.ph?[t.w]:t.w.split(/[|｜]/).filter(Boolean);
  const add=(ts,to)=>{ const a=ts.flatMap(t=>alts(t).map(w=>[w,src(w,t.ph)])).filter(x=>x[1]); if(!a.length)return; to.push(a.map(x=>x[1]).join('|')); if(to===G)W.push(...a); };
  for(const t of tok(all))add([t],t.no?X:G); const an=tok(any); if(an.length)add(an,G); for(const t of tok(not))add([t],X);
  W.sort((a,b)=>b[0].length-a[0].length);
  return {groups:G,ex:X,all:W.map(x=>x[1]).join('|'),words:W.map(x=>x[0])};
}
const rx=(s,f)=>s?new RegExp(s,f||'gu'):null;

const ext=n=>(n.match(/\.([^.\\]+)$/)||['',''])[1].toLowerCase();
const KIND={}; for(const x of 'md txt bas frm cls vba py js ts json jsonl csv tsv srt html htm css xml yml yaml ini log ps1 vbs bat cmd sql gs toml cfg conf'.split(' '))KIND[x]=0;
for(const [k,s] of [[1,'docx docm dotx'],[2,'xlsx xlsm xltx xltm'],[3,'pptx pptm ppsx'],[4,'pdf']])for(const x of s.split(' '))KIND[x]=k;
const kind=n=>KIND[ext(n)]??5;

const un=s=>s.indexOf('&')<0?s:s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(lt|gt|amp|quot|apos));/gi,(m,h,d,n)=>n?{lt:'<',gt:'>',amp:'&',quot:'"',apos:"'"}[n.toLowerCase()]:String.fromCodePoint(h?parseInt(h,16):+d));
const attr=(s,n)=>{const m=s.match(new RegExp('(?:^|\\s)'+n+'="([^"]*)"')); return m?un(m[1]):'';};

/* 文章（UTF-8・UTF-16・Shift_JIS）。文章でなければ null */
function decode(b){
  const u16=b[0]===0xFF&&b[1]===0xFE?'utf-16le':b[0]===0xFE&&b[1]===0xFF?'utf-16be':''; let s;
  if(!u16&&b.subarray(0,8000).includes(0))return null;
  if(u16)s=new TextDecoder(u16).decode(b); else try{s=new TextDecoder('utf-8',{fatal:true}).decode(b);}catch(e){ s=new TextDecoder('shift_jis').decode(b); const bad=(s.match(/\uFFFD/g)||[]).length; if(bad>3){const t=new TextDecoder().decode(b); if((t.match(/\uFFFD/g)||[]).length<bad)s=t;} }
  return s.indexOf('\r')<0?s:s.replace(/\r\n?/g,'\n');
}

/* 新しい形式の Office（中は zip）を、部品ごとに字にして取り出す */
function zip(buf){
  const v=new DataView(buf), n=buf.byteLength, m=new Map(), td=new TextDecoder(); let e=n-22; while(e>=0&&e>n-66000&&v.getUint32(e,true)!==0x06054b50)e--;
  if(e<0||v.getUint32(e,true)!==0x06054b50)throw new Error('ファイルが壊れているようです。');
  let p=v.getUint32(e+16,true); for(let c=v.getUint16(e+10,true);c>0&&p+46<=n&&v.getUint32(p,true)===0x02014b50;c--){ const nl=v.getUint16(p+28,true); m.set(td.decode(new Uint8Array(buf,p+46,nl)),[v.getUint16(p+10,true),v.getUint32(p+20,true),v.getUint32(p+42,true),v.getUint32(p+24,true)]); p+=46+nl+v.getUint16(p+30,true)+v.getUint16(p+32,true); }
  return {has:k=>m.has(k),size:k=>m.get(k)?.[3]||0,async text(k){ const h=m.get(k); if(!h)return ''; const s=h[2]+30+v.getUint16(h[2]+26,true)+v.getUint16(h[2]+28,true), b=new Uint8Array(buf,s,h[1]); return h[0]===0?td.decode(b):new Response(new Blob([b]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text(); }};
}
async function rels(z,p){ const o={}; for(const m of (await z.text(p)).matchAll(/<Relationship\b([^>]*)>/g))o[attr(m[1],'Id')]=[attr(m[1],'Target'),attr(m[1],'Type')]; return o; }
const at=(base,t)=>{ if(t[0]==='/')return t.slice(1); const a=base.split('/'); for(const x of t.split('/'))if(x==='..')a.pop(); else if(x!=='.')a.push(x); return a.join('/'); };
const plain=s=>un(s.replace(/<[^>]*>/g,''));

async function docx(z){ return plain((await z.text('word/document.xml')).replace(/<w:(delText|instrText)\b[^>]*>[^<]*<\/w:\1>/g,'').replace(/<w:tab\/>/g,'\t').replace(/<w:br\b[^>]*>/g,'\n').replace(/<\/w:p>/g,'\n')); }
/* 1 枚ずつ { t: 字の段落, m: メモの段落 } */
async function pptx(z){
  const p=await z.text('ppt/presentation.xml'), rel=await rels(z,'ppt/_rels/presentation.xml.rels'), out=[];
  const para=s=>[...s.matchAll(/<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g)].map(a=>un([...a[1].matchAll(/<a:t>([\s\S]*?)<\/a:t>|<a:br\b/g)].map(q=>q[1]??' ').join(''))).filter(t=>t.trim());
  for(const m of p.matchAll(/<p:sldId\b([^>]*)>/g)){ const t=rel[attr(m[1],'r:id')]?.[0]; if(!t)continue; const f=at('ppt',t), r=await rels(z,f.replace(/([^\/]+)$/,'_rels/$1.rels')), n=Object.values(r).find(x=>/notesSlide$/.test(x[1]));
    out.push({t:para(await z.text(f)),m:n?para((await z.text(at(f.replace(/\/[^\/]+$/,''),n[0]))).replace(/<a:fld\b[\s\S]*?<\/a:fld>/g,'')):[]}); }
  return out;
}

/* Excel：値だけを、行ごとに。日付や桁区切りは、見えている形に近づける */
const colNo=r=>{let n=0; for(let i=0;i<r.length;i++){const k=r.charCodeAt(i)-64; if(k<1||k>26)break; n=n*26+k;} return n;}, colNm=n=>{let s=''; for(;n>0;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s; return s;};
const two=n=>String(n).padStart(2,'0');
function fmt(v,f,d1904){
  const n=Number(v); if(!isFinite(n)||v==='')return v; const g=f.replace(/"[^"]*"|\\.|\[[^\]]*\]|_./g,'').split(';')[0];
  if(/[ymdhs]/i.test(g)&&!/General/i.test(g)&&!/[#0]/.test(g.replace(/s+\.0+/gi,''))){ let t=Math.round((n+(d1904?1462:0))*86400); if(n<1&&n>=0&&!/[yd]/i.test(g))return Math.floor(t/3600)+':'+two(Math.floor(t/60)%60)+(/s/i.test(g)?':'+two(t%60):''); const d=new Date(Date.UTC(1899,11,30)+t*1000), day=/[yd]/i.test(g)||/m/i.test(g)&&!/h/i.test(g); return (day?d.getUTCFullYear()+'/'+(d.getUTCMonth()+1)+'/'+d.getUTCDate():'')+(/h/i.test(g)?(day?' ':'')+d.getUTCHours()+':'+two(d.getUTCMinutes()):''); }
  const dec=(g.match(/\.(0+)/)||['',''])[1].length;
  if(g.includes('%'))return (n*100).toFixed(dec)+'%'; if(/[#0],[#0]/.test(g))return n.toLocaleString('ja-JP',{minimumFractionDigits:dec,maximumFractionDigits:dec}); if(dec)return n.toFixed(dec);
  if(/^0{2,}$/.test(g.trim()))return String(Math.round(n)).padStart(g.trim().length,'0'); if(/^[#0]+$/.test(g.trim()))return String(Math.round(n)); return String(parseFloat(n.toPrecision(15)));
}
const BUILT={1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',5:'#,##0',6:'#,##0',7:'#,##0.00',8:'#,##0.00',9:'0%',10:'0.00%',18:'h:mm',19:'h:mm:ss',20:'h:mm',21:'h:mm:ss',22:'y/m/d h:mm',32:'h:mm',33:'h:mm:ss',37:'#,##0',38:'#,##0',39:'#,##0.00',40:'#,##0.00',45:'m:ss',46:'h:mm:ss',47:'m:ss'};
for(const i of [14,15,16,17,27,28,29,30,31,34,35,36,50,51,52,53,54,55,56,57,58])BUILT[i]='y/m/d';
const COLS=120, BIG=80e6;
/* シートごとに { name, off, big, rows:[[行番号,[[列番号,字,数か],…]],…] } を順に渡す */
async function xlsx(z,on){
  const [wbx,rel,ssx,stx]=await Promise.all([z.text('xl/workbook.xml'),rels(z,'xl/_rels/workbook.xml.rels'),z.text('xl/sharedStrings.xml'),z.text('xl/styles.xml')]);
  const tx=s=>{let o=''; if(s.indexOf('<rPh')>=0)s=s.replace(/<rPh\b[\s\S]*?<\/rPh>/g,''); for(const m of s.matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g))o+=m[1]||''; return un(o).replace(/_x000D_/g,'');};
  const ss=[]; for(const m of ssx.matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g))ss.push(tx(m[1]||''));
  const nf={...BUILT}; for(const m of stx.matchAll(/<numFmt\b([^>]*)>/g))nf[attr(m[1],'numFmtId')]=attr(m[1],'formatCode');
  const xf=[...((stx.match(/<cellXfs\b[\s\S]*?<\/cellXfs>/)||[''])[0]).matchAll(/<xf\b([^>]*)>/g)].map(m=>nf[attr(m[1],'numFmtId')]||''), d1904=/date1904="(?:1|true)"/.test(wbx);
  for(const m of wbx.matchAll(/<sheet\b([^>]*)>/g)){
    const t=rel[attr(m[1],'r:id')]?.[0]||''; if(!/worksheets\//.test(t))continue; const f=at('xl',t), sh={name:attr(m[1],'name'),off:/hidden/i.test(attr(m[1],'state')),big:z.size(f)>BIG,rows:[]};
    if(!sh.big){ const x=await z.text(f), RW=/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, CE=/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let no=0;
      for(let r;(r=RW.exec(x));){ no=+(r[1].match(/\br="(\d+)"/)||[0,0])[1]||no+1; if(!r[2])continue; const c=[]; let cn=0; CE.lastIndex=0;
        for(let q;(q=CE.exec(r[2]));){ const a=q[1], ref=a.match(/\br="([A-Z]+)/); cn=ref?colNo(ref[1]):cn+1; if(!q[2]||cn>COLS)continue; const ty=(a.match(/\bt="(\w+)"/)||[0,''])[1]; let o, num=false;
          if(ty==='inlineStr')o=tx(q[2]); else{ const p=q[2].indexOf('<v'), s=p<0?-1:q[2].indexOf('>',p)+1, v=p<0?'':q[2].slice(s,q[2].indexOf('</v>',s)); if(ty==='s')o=ss[+v]||''; else if(ty==='b')o=v==='1'?'TRUE':'FALSE'; else if(ty==='str'||ty==='e')o=un(v).replace(/_x000D_/g,''); else{num=v!==''; o=fmt(v,xf[+(a.match(/\bs="(\d+)"/)||[0,0])[1]]||'',d1904);} }
          if(o!=='')c.push([cn,o,num]); }
        if(c.length)sh.rows.push([no,c]); } }
    if(await on(sh)===false)return;
  }
}
g.YM={fold,word,parse,rx,ext,kind,un,attr,decode,zip,rels,docx,pptx,xlsx,colNm};
})(self);
