// Translation keys always retain the English context. Never apply BOM substitutions to a spec.
const CpqCatalog = (() => {
  const clean = x => String(x ?? "").trim().replace(/\s+/g," ");
  const key = a => JSON.stringify(a.slice(0,4).map(clean));
  const standard = code => /^S(?:[A-Z0-9]{3})?\d{5}$/.test(clean(code)) ? "S"+clean(code).slice(-5) : "";
  function read(sb){
    const rows=[];
    let group="",name="";
    for(const [id,label] of (sb?.optionRows||[]).map(r=>[clean(r?.[0]),clean(r?.[1])])){
      if(/^ZG\d+$/.test(id)){group=label;name=""}
      else if(/^Z\d+$/.test(id))name=label;
      else if(/^S\w+$/.test(id))rows.push([group,name,label,id,0]);
    }
    return rows;
  }
  function index(rows){
    const map=new Map();
    for(const a of rows)map.set(a[3],map.has(a[3])?null:a);
    return map;
  }
  function compare(oldRows,rows){
    const old=index(oldRows),now=index(rows),changes=new Map(),removed=[];
    if(oldRows.length){
      for(const [id,a] of now){
        if(!old.has(id))changes.set(id,"新增");
        else if(!a||!old.get(id)||key(a)!==key(old.get(id)))changes.set(id,"变更");
      }
      for(const [id,a] of old)if(!now.has(id)&&a)removed.push(a);
    }
    return {changes,removed,old};
  }
  function resolve(a,map){
    const code=standard(a[3]),base=map.get(code);
    if(!clean(a[3]))return {a,flag:"缺代码"};
    if(!code)return {a,flag:"非标准或多选"};
    if(!map.has(code))return {a,flag:"未收录"};
    if(!base||base.slice(0,3).some(v=>!v))return {a,flag:"代码冲突"};
    const normalized=[...a.slice(0,3),code];
    return key(normalized)===key(base)?{a:base,flag:""}:{a,flag:"描述差异"};
  }
  function build(base,actual,previous){
    const map=index(base),delta=compare(previous,base),items=new Map(),sources=new Map(),flags=new Map();
    function add(a,flag,count,source){
      const k=key(a);
      if(!items.has(k)){items.set(k,[...a.slice(0,4),0]);sources.set(k,new Set());flags.set(k,new Set())}
      items.get(k)[4]+=Number(count)||0;
      if(source)sources.get(k).add(source);
      if(flag)flags.get(k).add(flag);
    }
    for(const a of base){
      add(a,resolve(a,map).flag);
      add(a,delta.changes.get(a[3]));
    }
    for(const raw of actual){
      const {a,flag}=resolve(raw,map);
      add(a,flag,raw[4],raw[3]);
    }
    const rows=[...items.values()];
    const variants=new Map();
    for(const a of rows){
      if(!a[3])continue;
      if(!variants.has(a[3]))variants.set(a[3],new Set());
      variants.get(a[3]).add(clean(a[2]));
    }
    for(const a of rows)if(variants.get(a[3])?.size>1)flags.get(key(a)).add("同码多描述");
    return {rows,delta,map,flags,sources,variants};
  }
  return {key,read,index,resolve,compare,build,standard};
})();
if(typeof module!=="undefined" && module.exports)module.exports=CpqCatalog;
