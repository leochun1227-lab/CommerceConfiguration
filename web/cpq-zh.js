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
  const key = a => JSON.stringify(a.slice(0,4));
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
    return dict[key(a)] || {group:hint(a[0]),name:hint(a[1]),value:hint(a[2]),approved:false,hide:false};
  }
  async function excel(title,header,rows,widths){
    const X=await loadXlsx(), wb=X.utils.book_new();
    X.utils.book_append_sheet(wb,sheetFrom(X,header,rows,widths,[],[]),"CPQ");
    X.writeFile(wb,title+".xlsx");
  }
  const columns=["英文分组","配置名称","英文选项","选项代码","出现次数","中文分组","中文名称","中文选项","审核","显示","提示","更新时间"];
  async function manage(){
    show("CPQ 翻译管理","","正在读取同步快照…");
    const [catalog,dict]=await Promise.all([get("translationCatalog"),dictionary()]);
    if(!dialog.open)return;
    if(!catalog?.rows?.length){show("CPQ 翻译管理","","尚无配置汇总，请等待新版 Commerce 同步完成。");return}
    const rows=catalog.rows, variants=new Map();
    for(const a of [...rows,...Object.keys(dict).map(k=>JSON.parse(k))]){
      if(!a[3])continue;
      if(!variants.has(a[3]))variants.set(a[3],new Set());
      variants.get(a[3]).add(a[2]);
    }
    const flag=a=>!a[3]?"缺代码":variants.get(a[3]).size>1?"同码多描述":"";
    const status=d=>d.approved?"已确认":d.name&&d.value&&d.group?"待审核":"待翻译";
    const data=rows.map(a=>entry(a,dict));
    show("CPQ 翻译管理",btn("out","导出全部 Excel")+btn("in","导入 Excel")+btn("publish","导出已审核词库"),
      `<input hidden type=file id=zf accept=".xlsx"><p id=zstats></p>
      <small>当前同步快照 · 编辑保存在本浏览器。共享发布需将审核文件更新到网站。未确认项保留英文，隐藏仅对已确认项生效。</small>
      <header style="margin-top:16px"><input id=zq placeholder="搜索代码、名称或译文"><select id=zfilter>${["全部","待翻译","待审核","已确认","同码多描述","缺代码"].map(x=>"<option>"+x+"</option>").join("")}</select>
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
      const ids=rows.map((_,i)=>i).filter(i=>(f==="全部"||status(data[i])===f||flag(rows[i])===f)&&[...rows[i],...Object.values(data[i])].join(" ").toLowerCase().includes(q));
      const end=Math.max(0,Math.ceil(ids.length/40)-1);
      page=Math.min(end,Math.max(0,page));el("page").textContent=ids.length+" 条 · "+(page+1)+" / "+(end+1);
      el("prev").disabled=!page;el("next").disabled=page===end;
      el("list").innerHTML=ids.slice(page*40,page*40+40).map(i=>{
        const a=rows[i],d=data[i];
        const field=(k,p)=>'<input data-k="'+k+'" placeholder="'+p+'" value="'+esc(d[k])+'">';
        return `<tr data-i="${i}"><td>${esc(a[3])}<small>× ${a[4]}</small><small class=warn>${flag(a)}</small></td>
        <td><small>${esc(a[0])} / ${esc(a[1])}</small>${esc(a[2])}</td><td>${field("group","分组")}<br>${field("name","名称")}</td><td>${field("value","选项译文")}</td>
        <td><label><input type=checkbox data-k=approved ${d.approved?"checked":""}>确认</label><br><label><input type=checkbox data-k=hide ${d.hide?"checked":""}>隐藏</label><small>${status(d)}</small></td></tr>`;
      }).join("");
    }
    function save(batch){
      const local=JSON.parse(localStorage.getItem(storage)||"{}");
      for(const [i,d] of batch){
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
    el("out").onclick=safe(()=>excel("CPQ-翻译库",columns,rows.map((a,i)=>{
      const d=data[i];return [...a,d.group,d.name,d.value,status(d),d.hide?"否":"是",flag(a),d.updated||""]
    }),[25,30,56,22,10,22,26,48,12,10,18,26]));
    el("publish").onclick=()=>{
      const approved={...shared};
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
      if(columns.some((c,i)=>head[i]!==c))throw Error("请使用导出的模板");
      const lookup=new Map(rows.map((a,i)=>[key(a),i])),batch=new Map();
      for(const a of items){
        const i=lookup.get(key(a));
        if(i==null||batch.has(i)||!["是","否"].includes(a[9])||!["已确认","待审核","待翻译"].includes(a[8]))throw Error("未知、重复或格式错误的词条："+a[1]+" "+a[3]);
        batch.set(i,{group:a[5].trim(),name:a[6].trim(),value:a[7].trim(),approved:a[8]==="已确认",hide:a[9]==="否"});
      }
      if(confirm("覆盖本机 "+batch.size+" 条翻译及审核状态？")){save(batch);render()}
    });
    render();
  }
  $("#zhManage").onclick=safe(manage);
  window.cpqSheet=safe(async (v,groups,bilingual)=>{
    const dict=await dictionary(),rows=[],parts=[];
    let pending=0,hidden=0;
    for(const [g,items] of groups){
      let body="",heading="";
      for(const [n,value,code] of items){
        const a=[g,n,value,code||""],d=entry(a,dict);
        if(d.approved&&d.hide){hidden++;continue}
        if(!d.approved)pending++;
        const pair=(zh,en)=>zh?zh+((bilingual||!d.approved)?" / "+en:""):en;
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
    show(v.chassis+(bilingual?" · 中英对照配置单":" · 中文配置单"),btn("xls","导出 Excel")+btn("print","打印 / 存为 PDF"),
      '<p>'+esc(v.model)+"　销售单 "+esc(v.so)+"　更新 "+esc(fmtDT(v.updated))+"　"+rows.length+" 项 · 已隐藏 "+hidden+' 项</p><p class=warn>CPQ 配置快照 · 非 Commerce 原件'+(pending?" · 草稿，"+pending+" 项待复核，请以英文为准":"")+'</p>'+parts.join(""));
    el("print").onclick=()=>window.print();
    el("xls").onclick=safe(()=>excel(v.chassis+"-CPQ"+(pending?"-草稿":""),["车架号","车型","销售单",...columns.slice(0,4),...columns.slice(5,9)],rows,[16,20,16,26,30,50,20,20,26,50,14]));
  });
})();
