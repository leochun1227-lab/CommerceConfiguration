(() => {
  const names = {
    "Colour and Pack Selection":"颜色及套装选择","Chassis Options":"底盘配置",
    "Exterior Colour":"车身颜色","Checker Plate Colour":"花纹板颜色","Exterior Fitting Colour":"外部配件颜色",
    "Decals Colour":"拉花颜色","Interior Colour Theme":"内饰主题","Interior Colour Pack":"内饰配色包",
    "Dealer Pack":"经销商配置包","Leather Upholstery Charge":"真皮内饰附加费","OffGrid Pack":"离网配置包","48V Pack":"48V 套装",
    Deck:"底盘主梁","Raiser to Chassis":"底盘加高","A-Frame":"牵引架","A-Frame Tray":"牵引架托盘",Hitch:"牵引器",
    "Bumper Bar":"后保险杠","Spare Wheels":"备胎","NO Raiser":"不加高","DO35 - Bottom Hitch":"DO35 下置式牵引器",
    "A-Frame Tray Extended 300mm":"牵引架托盘加长 300 mm","NO Leather Upholstery Charge":"无真皮内饰附加费",
    "NO OffGrid Pack":"未选装离网配置包","NO 48V Pack":"未选装 48V 套装","AU Dealer Pack":"澳洲经销商配置包",
    "NZ Dealer Pack":"新西兰经销商配置包","Chrome Colour Pack":"镀铬配色包","Brass Colour Pack":"黄铜色配色包",
    "Black Colour Pack":"黑色配色包","1 x Spare Wheel mounted on Bumper Bar":"后保险杠安装 1 个备胎",
    "Pole Box with Platform Bumper Bar":"带平台及杆件收纳箱的后保险杠",
    '6" (50x150) Drop & Extended 300mm A-Frame':'6 英寸（50×150）下沉式牵引架，加长 300 mm',
    '6" (50x150) Raptor Coating Black Deck':'6 英寸（50×150）黑色底盘主梁，Raptor 涂层',
    "Snowy Colour Theme 18 Leather (Crystal Onyx)":"Snowy 18 号真皮内饰主题（Crystal Onyx）"
  };
  for (const [color,cn] of Object.entries({Black:"黑色",White:"白色",Blue:"蓝色",Silver:"银色",Teal:"蓝绿色",Red:"红色",Yellow:"黄色",Mocha:"摩卡色","Army Green":"军绿色","Desert Orange":"沙漠橙","Bassalt Grey":"玄武岩灰","Basalt Grey":"玄武岩灰"}))
    for (const [part,label] of Object.entries({"Exterior Colour":"车身","Decals Colour":"拉花","Checker Plate Colour":"花纹板","Exterior Fitting Colour":"外部配件"}))
      names[color+" "+part]=cn+label;
  const hint = s => Object.hasOwn(names,s) ? names[s] : "";
  const storage="commerce.cpq.zh.v1."+SRC;
  const C=CpqCatalog, key=C.key, historyKey=storage+".previous";
  const current=()=>BOM.superBom || lsGet(LS_SUPER)?.superBom;
  const counts=d=>["新增","变更"].map(f=>f+" "+[...d.changes.values()].filter(x=>x===f).length).join(" · ")+" · 移除 "+d.removed.length;
  window.cpqVersion=(old,oldName,sb,name)=>{
    const previous=C.read(old),rows=C.read(sb),diff=C.compare(previous,rows);
    if(!previous.length||(!diff.changes.size&&!diff.removed.length))return;
    const saved=lsSet(historyKey,{previous,oldName,name});
    alert("SuperBOM 翻译对比 · "+counts(diff)+"。未变更译文自动沿用，移除项保留历史。"+(saved?"":"浏览器存储不足，未保存对比记录。"));
  };
  const dialog=document.createElement("dialog");
  dialog.id="zhSheet";
  document.body.append(dialog);
  document.head.insertAdjacentHTML("beforeend",`<style>
  #zhSheet{width:min(1180px,96vw);max-height:90vh;padding:22px;border:none;border-radius:14px;color:#18334b}
  #zhSheet::backdrop{background:#12273d70}
  #zhSheet header{display:flex;align-items:center;gap:9px;flex-wrap:wrap;margin-bottom:12px}
  #zhSheet strong{font-size:18px;margin-right:auto}
  #zhSheet td,#zhSheet th{white-space:normal;overflow-wrap:anywhere;text-align:left;padding:9px;line-height:1.45}
  #zhSheet input:not([type=checkbox]),#zhSheet select{padding:7px;border:1px solid #cdd9e4;border-radius:6px;max-width:100%}
  #zhSheet small{display:block;color:#637489}
  #zhSheet .warn{color:#985300}
  #zhSheet h3{font-size:14px;background:#eef5fa;padding:8px;margin:12px 0 0}
  #zhSheet tr{break-inside:avoid}
  @media print{body:has(#zhSheet[open]) > :not(#zhSheet){display:none!important}
  body:has(#zhSheet[open]),html:has(#zhSheet[open]),#zhSheet[open]{display:block;position:static;overflow:visible;height:auto;max-height:none;width:auto;max-width:none;margin:0;padding:0}
  #zhSheet::backdrop,#zhSheet button{display:none}
  #zhSheet table{width:100%;min-width:0;font-size:10pt}
  #zhSheet h3{break-after:avoid}#zhSheet td{padding:4px}
  }</style>`);
  const el = id => dialog.querySelector("#z"+id);
  const safe = fn => async (...a)=>{try{await fn(...a)}catch(e){alert("操作失败："+e.message)}};
  const btn=(id,label)=>'<button class="btn" id="z'+id+'">'+label+'</button>';
  function show(title,actions,body){
    dialog.innerHTML='<header><strong>'+esc(title)+'</strong>'+actions+btn("close","关闭")+'</header>'+body;
    el("close").onclick=()=>dialog.close();
    if(!dialog.open)dialog.showModal();
    dialog.scrollTop=0;
  }
  let shared;
  async function dictionary(){
    if(!shared){
      const resp=await fetch("cpq-approved.json",{cache:"no-store"});
      if(!resp.ok)throw Error("共享词库读取失败");
      shared=await resp.json();
    }
    return {...shared,...JSON.parse(localStorage.getItem(storage)||"{}")};
  }
  function entry(a,dict){
    const option=CpqDrafts.options[a[1]?.trim()],text=String(a[2]??"").trim();
    const draft={group:CpqDrafts.groups[a[0]]||hint(a[0]),name:option?.name||hint(a[1]),value:option?.values?.[text]||hint(text),approved:false,hide:false};
    const d=dict[key(a)];
    if(!d||d.approved)return d||draft;
    return {...d,group:d.group||draft.group,name:d.name||draft.name,value:d.value||draft.value};
  }
  async function excel(title,header,rows,widths){
    const X=await loadXlsx(), wb=X.utils.book_new();
    X.utils.book_append_sheet(wb,sheetFrom(X,header,rows,widths,[],[]),"CPQ");
    X.writeFile(wb,title+".xlsx");
  }
  const columns=["英文分组","配置名称","英文选项","选项代码","出现次数","中文分组","中文名称","中文选项","审核","显示","提示","更新时间"];
  function legacy(dict){
    const savedRows=Object.entries(dict).map(([k,d])=>[JSON.parse(k),d]);
    const candidates=new Map();
    for(const [raw,d] of savedRows){
      const normalized=[...raw.slice(0,3),C.standard(raw[3])];
      if(!d.approved||!normalized[3])continue;
      const k=key(normalized),old=candidates.get(k);
      if(old===null||old&&["name","group","value","hide"].some(f=>old[f]!==d[f]))candidates.set(k,null);
      else candidates.set(k,d);
    }
    return candidates;
  }
  async function manage(){
    show("CPQ 翻译管理","","正在读取同步快照…");
    const [snapshot,dict]=await Promise.all([get("translationCatalog").catch(()=>null),dictionary()]);
    if(!dialog.open)return;
    const base=C.read(current()),history=lsGet(historyKey)||{};
    const catalog=snapshot||{rows:[],vehicles:0,total:0};
    if(!base.length&&!catalog.rows?.length){show("CPQ 翻译管理","","请在 SO BOM 页面载入 SuperBOM，或等待 Commerce 同步。");return}
    const {rows,delta,flags,sources,variants}=C.build(base,catalog.rows||[],history.previous||[]);
    const flag=a=>[...flags.get(key(a))].join(" · ");
    const related=a=>[...sources.get(key(a))].join("; ");
    const previous=a=>delta.old.get(a[3]);
    const sourceFile=BOM.superInfo?.fileName||lsGet(LS_SUPER)?.fileName||"未载入";
    const candidates=legacy(dict);
    const status=d=>d.approved?"已确认":d.name&&d.value&&d.group?"待审核":"待翻译";
    const data=rows.map(a=>{
      const exact=dict[key(a)]||candidates.get(key(a));
      if(flags.get(key(a)).has("代码冲突"))return {...(exact||entry(a,dict)),approved:false,hide:false};
      if(exact)return entry(a,{[key(a)]:exact});
      const old=previous(a),prior=old&&dict[key(old)];
      return prior?{...prior,approved:false,hide:false}:entry(a,dict);
    });
    show("CPQ 翻译管理",btn("out","导出全部 Excel")+btn("in","导入 Excel")+btn("publish","导出已审核词库"),
      `<input hidden type=file id=zf accept=".xlsx"><p id=zstats></p>
      <small>${esc(sourceFile)} · ${base.length} 个标准选项 · ${snapshot?"已对照 CPQ 快照":"CPQ 快照不可用，仅显示 SuperBOM"}<br>
      ${history.oldName?esc(history.oldName)+" → "+esc(history.name)+" · "+counts(delta):"首次载入基线"}
      ${delta.removed.length?"<details><summary>查看移除项（保留历史译文）</summary>"+delta.removed.map(a=>esc(a[3]+" · "+a[1]+" · "+a[2]+" · "+(dict[key(a)]?.value||""))).join("<br>")+"</details>":""}<br> 编辑保存在本浏览器。共享发布需将审核文件更新到网站。未确认项保留英文，隐藏仅对已确认项生效。</small>
      <header style="margin-top:16px"><input id=zq placeholder="搜索代码、名称或译文"><select id=zfilter>${["全部","待翻译","待审核","已确认","新增","变更","未收录","描述差异","代码冲突","非标准或多选","同码多描述","缺代码"].map(x=>"<option>"+x+"</option>").join("")}</select>
      ${btn("prev","上一页")}<span id=zpage></span>${btn("next","下一页")}</header>
      <div style="overflow:auto;max-height:53vh"><table style="min-width:940px"><thead><tr><th>代码 / 频次</th><th>英文分组 / 名称 / 选项</th><th>中文分组 / 名称</th><th>中文选项</th><th>审核 / 显示</th></tr></thead><tbody id=zlist></tbody></table></div>`);
    let page=0;
    function stats(){
      const n=data.filter(d=>d.approved).length;
      el("stats").textContent= catalog.vehicles+" / "+catalog.total+" 台有配置 · "+rows.reduce((s,a)=>s+a[4],0)+" 条记录 · "+variantsInRows.size+" 个代码 · "+rows.length+" 条词条 · "+[...variantsInRows].filter(c=>variants.get(c).size>1).length+" 个同码多描述 · 已确认 "+n+" ("+(100*n/rows.length).toFixed(1)+"%)";
    }
    const variantsInRows=new Set(rows.map(a=>a[3]).filter(Boolean));
    function render(){
      stats();
      const q=el("q").value.trim().toLowerCase(),f=el("filter").value;
      const ids=rows.map((_,i)=>i).filter(i=>(f==="全部"||status(data[i])===f||flags.get(key(rows[i])).has(f))&&[...rows[i],related(rows[i]),...Object.values(data[i])].join(" ").toLowerCase().includes(q));
      const end=Math.max(0,Math.ceil(ids.length/40)-1);
      page=Math.min(end,Math.max(0,page));el("page").textContent=ids.length+" 条 · "+(page+1)+" / "+(end+1);
      el("prev").disabled=!page;el("next").disabled=page===end;
      el("list").innerHTML=ids.slice(page*40,page*40+40).map(i=>{
        const a=rows[i],d=data[i];
        const field=(k,p)=>'<input data-k="'+k+'" placeholder="'+p+'" value="'+esc(d[k])+'">';
        return `<tr data-i="${i}"><td>${esc(a[3])}<small>${esc(related(a))}</small><small>× ${a[4]}</small><small class=warn>${flag(a)}</small></td>
        <td><small>${esc(a[0])} / ${esc(a[1])}</small>${esc(a[2])}${flags.get(key(a)).has("变更")&&previous(a)?'<small class="warn">旧版：'+esc(previous(a).slice(0,3).join(" / "))+'</small>':""}</td><td>${field("group","分组")}<br>${field("name","名称")}</td><td>${field("value","选项译文")}</td>
        <td><label><input type=checkbox data-k=approved ${d.approved?"checked":""}>确认</label><br><label><input type=checkbox data-k=hide ${d.hide?"checked":""}>隐藏</label><small>${status(d)}</small></td></tr>`;
      }).join("");
    }
    function save(batch){
      const local=JSON.parse(localStorage.getItem(storage)||"{}");
      for(const [i,d] of batch){
        if(d.approved&&flags.get(key(rows[i])).has("代码冲突"))throw Error("标准代码重复或字段缺失，请先核对 SuperBOM");
        if(d.approved&&!(d.group&&d.name&&d.value))throw Error("确认前请补全三项中文");
        local[key(rows[i])]={...d,updated:new Date().toISOString()};
      }
      localStorage.setItem(storage,JSON.stringify(local));
      for(const [i] of batch)data[i]=local[key(rows[i])];
    }
    el("list").onchange=e=>{
      const t=e.target,tr=t.closest("tr"),i=+tr.dataset.i,k=t.dataset.k;
      const d={...data[i],[k]:t.type==="checkbox"?t.checked:t.value.trim()};
      if(k!=="approved")d.approved=false;
      try{save([[i,d]]);tr.querySelector("[data-k=approved]").checked=d.approved;tr.lastElementChild.lastElementChild.textContent=status(d);stats()}
      catch(err){alert(err.message);render()}
    };
    el("prev").onclick=()=>{page--;render()};el("next").onclick=()=>{page++;render()};
    el("q").oninput=el("filter").onchange=()=>{page=0;render()};
    el("out").onclick=safe(()=>excel("CPQ-翻译库",[...columns,"CPQ 原码","上版英文","对照版本"],rows.map((a,i)=>{
      const d=data[i];return [...a,d.group,d.name,d.value,status(d),d.hide?"否":"是",flag(a),d.updated||"",related(a),previous(a)?.slice(0,3).join(" / ")||"",sourceFile]
    }),[25,30,56,22,10,22,26,48,12,10,18,26,42,60,34]));
    el("publish").onclick=()=>{
      const approved={...shared,...JSON.parse(localStorage.getItem(storage)||"{}")};for(const k in approved)if(!approved[k].approved)delete approved[k];
      rows.forEach((a,i)=>{if(data[i].approved)approved[key(a)]=data[i];else delete approved[key(a)]});
      const link=document.createElement("a");link.download="cpq-approved.json";
      link.href=URL.createObjectURL(new Blob([JSON.stringify(approved,null,2)],{type:"application/json"}));
      link.click();setTimeout(()=>URL.revokeObjectURL(link.href),10000);
    };
    el("in").onclick=()=>el("f").click();
    el("f").onchange=safe(async e=>{
      const file=e.target.files[0];if(!file)return;e.target.value="";
      const X=await loadXlsx(),book=X.read(await file.arrayBuffer());
      const [head,...items]=X.utils.sheet_to_json(book.Sheets[book.SheetNames[0]],{header:1,defval:"",raw:false});
      const template=["分组代码","英文分组","中文分组","配置代码","英文配置","中文配置","SuperBOM 代码","英文选项","中文选项","审核状态"].every((c,i)=>head[i]===c);
      if(!template&&columns.some((c,i)=>head[i]!==c))throw Error("请使用导出的模板");
      const live=await dictionary();
      const lookup=new Map(rows.map((a,i)=>[key(a),i])),batch=new Map();
      let skipped=0;
      for(const row of items){
        const a=template?[row[1],row[4],row[7],row[6],0,row[2],row[5],row[8],row[9],"是"]:row;
        const i=lookup.get(key(a));
        if(i==null||(!a[7].trim()&&data[i].value)||((live[key(a)]||data[i]).approved&&a[8]!=="已确认")){skipped++;continue}
        if(template)a[9]=data[i].hide?"否":"是";
        if(i==null||batch.has(i)||!["是","否"].includes(a[9])||!["已确认","待审核","待翻译"].includes(a[8]))throw Error("未知、重复或格式错误的词条："+a[1]+" "+a[3]);
        batch.set(i,{group:a[5].trim(),name:a[6].trim(),value:a[7].trim(),approved:a[8]==="已确认",hide:a[9]==="否"});
      }
      if(!batch.size){alert("没有可更新的词条，已跳过 "+skipped+" 条");return}
      if(confirm("更新本机 "+batch.size+" 条翻译及审核状态？跳过 "+skipped+" 条（已改版、未收录或保护已有译文）。")){save(batch);render()}
    });
    render();
  }
  $("#zhBomManage").onclick=$("#zhManage").onclick=safe(manage);
  window.cpqSheet=safe(async (v,groups,bilingual)=>{
    const dict=await dictionary(),rows=[],parts=[],map=C.index(C.read(current())),candidates=legacy(dict);
    let pending=0,hidden=0;
    for(const [g,items] of groups){
      let body="",heading="";
      for(const [n,value,code] of items){
        const a=[g,n,value,code||""],match=C.resolve(a,map);
        const canonical=[g,n,value,C.standard(code)];
        const allowShared=!map.size&&canonical[3]&&dict[key(canonical)];
        const saved=dict[key(match.a)]||(!match.flag&&candidates.get(key(match.a)))||allowShared||dict[key(a)];
        const d=entry(a,saved&&match.flag!=="代码冲突"?{[key(a)]:saved}:{});
        if(d.approved&&d.hide){hidden++;continue}
        if(!d.approved)pending++;
        const pair=(zh,en)=>zh?zh+(bilingual?" / "+en:""):"待翻译 · "+en;
        const nextHeading=pair(d.group,g);
        if(body&&heading!==nextHeading){parts.push("<h3>"+esc(heading)+"</h3><table><tbody>"+body+"</tbody></table>");body=""}
        heading=nextHeading;
        const state=d.approved?"已确认":"待复核";
        rows.push([v.chassis,v.model,v.so,...a,d.group,d.name,d.value,state]);
        body+='<tr><td style="width:30%">'+esc(pair(d.name,n))+'</td><td>'+esc(pair(d.value,value))+'</td><td style="width:19%"><small>'+esc(code||"缺代码")+'</small>'+(!d.approved?'<small class=warn>待复核</small>':"")+'</td></tr>';
      }
      if(body)parts.push("<h3>"+esc(heading)+"</h3><table><tbody>"+body+"</tbody></table>");
    }
    if(!rows.length)throw Error("没有可显示的配置");
    show(v.chassis+(bilingual?" · 中英对照配置单":" · 中文配置单"),btn("original","按 Commerce 原版导出")+btn("choose","选择原版文件")+btn("xls","导出 CPQ 明细")+btn("print","打印预览"),
      '<input id="zfile" type="file" accept=".xlsx" hidden><p id="zsource" role="status">原版导出保留 Commerce 格式和非标标色。无法直接读取时，请选择下载的原始 Excel，文件仅在本机处理。</p><p>'+esc(v.model)+"　销售单 "+esc(v.so)+"　更新 "+esc(fmtDT(v.updated))+"　"+rows.length+" 项 · 已隐藏 "+hidden+' 项</p><p class=warn>CPQ 配置快照 · 非 Commerce 原件'+(pending?" · 草稿，"+pending+" 项待复核，请以英文为准":"")+'</p>'+parts.join(""));
    el("print").onclick=()=>window.print();
    const download=(data,label)=>{
      const link=document.createElement("a");
      link.download=v.chassis+"-"+label+(bilingual?"-中英":"-中文")+(pending?"-草稿":"")+".xlsx";
      link.href=URL.createObjectURL(new Blob([data],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));
      link.click();setTimeout(()=>URL.revokeObjectURL(link.href),10000);
    };
    el("xls").onclick=safe(()=>download(cpqWorkbook(rows,bilingual,hidden),"CPQ"));
    const status=el("source"),picker=el("file"),primary=el("original");
    const report=msg=>{if(status.isConnected)status.textContent=msg};
    const convert=async load=>{
      primary.disabled=true;picker.disabled=true;
      report("正在核对原版车架号和配置…");
      try{
        const result=await commerceSpec(await load(),rows,bilingual);
        if(!status.isConnected||!dialog.open)return;
        download(result.bytes,"Commerce-Spec");
        report("已按 Commerce 原版导出 "+result.matched+" 项。"+(result.pending?result.pending+" 项缺译，保留英文。":""));
      }catch(e){
        report(e.message+" 可选择本车原始 Excel 重试。");
      }finally{primary.disabled=false;picker.disabled=false}
    };
    const choose=()=>{picker.value="";picker.click()};
    el("choose").onclick=choose;
    picker.onchange=()=>{
      const file=picker.files[0];
      if(file)convert(()=>file.arrayBuffer());
    };
    primary.onclick=()=>{
      if(!v.specSheet)return choose();
      convert(async()=>{
        try{
          const url=new URL(v.specSheet,location.href);
          if(url.protocol!=="https:")throw Error();
          const response=await fetch(url,{credentials:"same-origin",signal:AbortSignal.timeout(15000)});
          if(!response.ok)throw Error();
          const data=await response.arrayBuffer();
          if(new Uint8Array(data)[0]!==80)throw Error();
          return data;
        }catch{throw Error("浏览器无法直接读取原件。请通过 Spec sheet ↗ 下载该车 Excel。")}
      });
    };
  });
})();
// Preserve Commerce drawings, highlights, print settings and metadata. Only translate
// cells for which the order, option code and original English value agree.
async function commerceSpec(bytes,rows,bilingual){
  const fail=msg=>{throw Error(msg)};
  const invalid="请选择该车从 Commerce 下载的原始双表 .xlsx 文件";
  const view=new DataView(bytes),u16=i=>view.getUint16(i,true),u32=i=>view.getUint32(i,true);
  const decode=b=>new TextDecoder().decode(b);
  if(bytes.byteLength>16*1024*1024||bytes.byteLength<22)fail(invalid);
  let end=bytes.byteLength-22;
  while(end>0&&u32(end)!==0x06054b50)end--;
  if(!end||u16(end+10)>256)fail(invalid);
  let pos=u32(end+16),total=0;
  const files=new Map();
  for(let i=0;i<u16(end+10);i++){
    if(u32(pos)!==0x02014b50)fail(invalid);
    const offset=u32(pos+42),len=u16(pos+28),method=u16(pos+10),size=u32(pos+24);
    const name=decode(new Uint8Array(bytes,pos+46,len));
    if(/(\.\.\/|^\/|\\|vbaProject|externalLinks|embeddings|activeX)/i.test(name)||files.has(name)||u32(offset)!==0x04034b50)fail(invalid);
    total+=size;
    if(total>40*1024*1024||![0,8].includes(method))fail(invalid);
    const start=offset+30+u16(offset+26)+u16(offset+28);
    let data=new Uint8Array(bytes,start,u32(pos+20));
    if(method===8){
      const stream=new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
      const reader=stream.getReader(),flat=new Uint8Array(size);
      let n=0;
      for(;;){
        const {done,value}=await reader.read();
        if(done)break;
        if(n+value.length>size){await reader.cancel();fail(invalid)}
        flat.set(value,n);n+=value.length;
      }
      if(n!==size)fail(invalid);
      data=flat;
    }
    if(data.length!==size)fail(invalid);
    files.set(name,data);pos+=46+len+u16(pos+30)+u16(pos+32);
  }
  const read=name=>files.has(name)?decode(files.get(name)):fail(invalid);
  const sheets=[1,2].map(i=>"xl/worksheets/sheet"+i+".xml");
  const xml=sheets.map(read);
  if(xml.some(x=>/<f[ >]/.test(x)))fail(invalid);
  const unescape=s=>s.replace(/&(amp|lt|gt|quot|apos|#\d+);/g,(_,x)=>x[0]==="#"?String.fromCodePoint(+x.slice(1)):({amp:"&",lt:"<",gt:">",quot:'"',apos:"'"})[x]);
  const escape=s=>String(s).replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;");
  const text=s=>[...s.matchAll(/<t(?: [^>]*)?>([^<]*)<\/t>/g)].map(m=>unescape(m[1])).join("");
  const strings=[...read("xl/sharedStrings.xml").matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m=>text(m[1]));
  const cells=/<c\b([^>]*?\br="([A-Z]+)(\d+)"[^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  const norm=s=>String(s??"").trim().replace(/\s+/g," ");
  const tables=xml.map(sheet=>{
    const map=new Map();
    for(const [,attrs,col,row,body] of sheet.matchAll(cells)){
      if(!body)continue;
      const v=body.match(/<v>([^<]*)<\/v>/)?.[1];
      map.set(col+row,/ t="s"/.test(attrs)?strings[+v]:text(body)||v);
    }
    return map;
  });
  const [codes,names]=tables,vin=rows[0][0];
  const head={CHASSIS:"底盘",COLOURS:"内饰配色",ELECTRICAL:"电气",INTERNAL:"车内配置",EXTERNAL:"车外配置",APPLIANCES:"电器",PLUMBING:"给排水及燃气"};
  const labels={"Range / Model":"系列 / 车型",Dealer:"经销商",Customer:"客户",Delivery:"交付地点",Date:"日期",Chassis:"车架号",Version:"版本","Spec Sheet":"配置单 · 初译待复核","RED HIGHLIGHTING DENOTES NON-STANDARD ITEM":"红色标识为非标项"};
  const replacements=[new Map(),new Map()];
  const pair=(cn,en)=>cn?cn+(bilingual?"\n"+en:""):en;
  for(const [i,map] of tables.entries()){
    if(![...map].some(([ref,value])=>/^G\d+$/.test(ref)&&value==="Chassis"&&norm(map.get("H"+ref.slice(1)))===norm(vin)))fail("原件车架号不匹配，请核对 "+vin);
    for(const [ref,v] of map){
      if(Object.hasOwn(head,v))replacements[i].set(ref,head[v]+" / "+v);
      if(Object.hasOwn(labels,v)&&/^[ACG]\d+$/.test(ref))replacements[i].set(ref,pair(labels[v],v));
    }
  }
  let matched=0,pending=0;
  for(const [ref,code] of codes){
    if(!/^[ACEG]\d+$/.test(ref)||!/^S[A-Z0-9]+\d{5}$/.test(norm(code)))continue;
    const right=String.fromCharCode(ref.charCodeAt(0)+1)+ref.slice(1),value=norm(codes.get(right));
    const hits=rows.filter(r=>norm(r[6])===norm(code)&&norm(r[5])===value);
    if(hits.length!==1||norm(names.get(right))!==value||norm(names.get(ref))!==norm(hits[0][4]))fail("原版与当前 CPQ 不一致，请核对 "+code+" 的版本及配置。");
    const r=hits[0];
    if(!r[8]||!r[9])pending++;
    for(const m of replacements)m.set(right,pair(r[9],codes.get(right)));
    replacements[1].set(ref,pair(r[8],names.get(ref)));
    matched++;
  }
  if(!matched||!replacements.every(m=>[...m.values()].some(x=>x.startsWith("配置单 ·"))))fail(invalid);
  // Clone affected styles to permit wrapping without changing the original fills.
  let styles=read("xl/styles.xml");
  const block=styles.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/);
  if(!block)fail(invalid);
  const xfs=block[1].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g),cache=new Map();
  function wrap(id){
    if(cache.has(id))return cache.get(id);
    let x=xfs[id].replace(/<xf([^>]*?)\/>$/,"<xf$1></xf>").replace(/ applyAlignment="[^"]*"/,"").replace("<xf ",'<xf applyAlignment="1" ');
    if(x.includes("<alignment"))x=x.replace(/ wrapText="[^"]*"/,"").replace("<alignment",'<alignment wrapText="1"');
    else x=x.replace(/(<xf[^>]*>)/,'$1<alignment wrapText="1" vertical="center"/>');
    cache.set(id,xfs.length);xfs.push(x);return cache.get(id);
  }
  for(const [i,sheet] of xml.entries()){
    const map=replacements[i],heights=new Map();
    let content=sheet.replace(cells,(all,attrs,col,num)=>{
      const ref=col+num;if(!map.has(ref))return all;
      const val=map.get(ref);map.delete(ref);
      const width=/^[ACEG]$/.test(col)&&!val.includes(" / ")?13:43;
      const lines=val.split("\n").reduce((n,line)=>n+Math.max(1,Math.ceil(line.replace(/[^ -~]/g,"xx").length/width)),0);
      heights.set(num,Math.max(heights.get(num)||0,lines*16+3));
      const id=Number(attrs.match(/ s="(\d+)"/)?.[1]||0);
      return '<c'+attrs.replace(/ (?:s|t)="[^"]*"/g,"")+' s="'+wrap(id)+'" t="inlineStr"><is><t xml:space="preserve">'+escape(val)+'</t></is></c>';
    });
    if(map.size)fail(invalid);
    content=content.replace(/<row\b([^>]*?\br="(\d+)"[^>]*?)>/g,(all,attrs,num)=>{
      if(!heights.has(num))return all;
      const h=Math.max(heights.get(num),Number(attrs.match(/ ht="([^"]+)"/)?.[1]||0));
      return '<row'+attrs.replace(/ (?:ht|customHeight)="[^"]*"/g,"")+' ht="'+h+'" customHeight="1">';
    });
    files.set(sheets[i],content);
  }
  files.set("xl/styles.xml",styles.replace(block[0],()=>'<cellXfs count="'+xfs.length+'">'+xfs.join("")+'</cellXfs>'));
  return {bytes:SoBom.buildZip([...files].map(([name,data])=>({name,data}))),matched,pending};
}
