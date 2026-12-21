const fs=require('fs'),path=require('path');
function walk(d,out=[]){for(const e of fs.readdirSync(d,{withFileTypes:true})){const p=path.join(d,e.name);if(e.isDirectory())walk(p,out);else if(e.name.endsWith('.ts'))out.push(p);}return out;}
const re=/[\u3040-\u30ff\u4e00-\u9fff]/;
for(const f of walk('src')){
  const src=fs.readFileSync(f,'utf8');
  // strip comments while respecting strings
  let out='',i=0,n=src.length;
  while(i<n){
    const c=src[i];
    if(c==='"'||c==="'"||c==='`'){
      const q=c; out+=c; i++;
      while(i<n){ const d=src[i]; if(d==='\\'){out+=src.slice(i,i+2);i+=2;continue;} out+=d; i++; if(d===q)break; }
      continue;
    }
    if(c==='/'&&src[i+1]==='/'){ while(i<n&&src[i]!=='\n')i++; continue; }
    if(c==='/'&&src[i+1]==='*'){ i+=2; while(i<n&&!(src[i]==='*'&&src[i+1]==='/'))i++; i+=2; continue; }
    out+=c;i++;
  }
  const lines=out.split('\n');
  lines.forEach((l,idx)=>{ if(re.test(l)) console.log(f+':'+(idx+1)+':'+l.trim()); });
}
