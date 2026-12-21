const fs=require('fs'),path=require('path');
function walk(d,out=[]){for(const e of fs.readdirSync(d,{withFileTypes:true})){const p=path.join(d,e.name);if(e.isDirectory())walk(p,out);else if(e.name.endsWith('.ts'))out.push(p);}return out;}
const jp=/[\u3040-\u30ff\u4e00-\u9fff]/;
const strRe=/'(?:[^'\\]|\\.)*'|"(?:[^"\\]|\\.)*"|`(?:[^`\\]|\\.)*`/g;
for(const f of walk('src')){
  const lines=fs.readFileSync(f,'utf8').split('\n');
  lines.forEach((l,idx)=>{
    const t=l.trim();
    if(!jp.test(l)) return;
    if(t.startsWith('//')||t.startsWith('/*')||t.startsWith('*')) return;
    let m, hit=[];
    strRe.lastIndex=0;
    while((m=strRe.exec(l))){ if(jp.test(m[0])) hit.push(m[0]); }
    if(!hit.length) console.log('UNQUOTED '+f+':'+(idx+1)+': '+l.trim());
  });
}
