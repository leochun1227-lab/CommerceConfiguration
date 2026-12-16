// Export using the same offline ZIP writer as the SO BOM workbook.
function cpqWorkbook(rows,bilingual,hidden=0){
  const xml=x=>String(x??"").replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,"").replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;");
  const ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main",rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const files=[],put=(name,data)=>files.push({name,data:'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+data});
  const refs=items=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+items.map(([type,path],i)=>`<Relationship Id="rId${i+1}" Type="${rel}/${type}" Target="${path}"/>`).join("")+'</Relationships>';
  put("_rels/.rels",refs([["officeDocument","xl/workbook.xml"]]));
  put("xl/_rels/workbook.xml.rels",refs([["worksheet","worksheets/sheet1.xml"],["worksheet","worksheets/sheet2.xml"],["styles","styles.xml"]]));
  put("[Content_Types].xml",'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+["workbook","styles","worksheets/sheet1","worksheets/sheet2"].map((p,i)=>`<Override PartName="/xl/${p}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${["sheet.main","styles","worksheet","worksheet"][i]}+xml"/>`).join("")+'</Types>');
  put("xl/workbook.xml",`<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="车辆配置单" sheetId="1" r:id="rId1"/><sheet name="中英核对明细" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">'车辆配置单'!$1:$4</definedName></definedNames></workbook>`);
  const fonts=["203B51","FFFFFF","FFFFFF","165469","94520A"].map((c,i)=>`<font>${i?"<b/>":""}<sz val="${i===1?16:10}"/><color rgb="FF${c}"/><name val="Microsoft YaHei"/></font>`).join("");
  const fills=["16344D","126B76","E5F2F4","FFF3D9","F2F7FA"].map(c=>`<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/><bgColor indexed="64"/></patternFill></fill>`).join("");
  const styles=[[0,0],[1,2],[2,3],[3,4],[4,5],[0,6],[3,0],[3,6]].map(([f,b])=>`<xf numFmtId="0" fontId="${f}" fillId="${b}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" horizontal="left" indent="1" wrapText="1"/></xf>`).join("");
  put("xl/styles.xml",`<styleSheet xmlns="${ns}"><fonts count="5">${fonts}</fonts><fills count="7"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fills}</fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="8">${styles}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  const [vin,model,so]=rows[0],pending=rows.filter(a=>a[10]!=="已确认").length;
  for(const detail of [false,true]){
    const widths=detail?[17,19,15,28,32,54,24,22,26,52,14]:[33,72];
    let body="",n=0,group="",g=0;
    const merges=[];
    function add(values,style,height=0){
      n++;
      const lines=values.map((v,i)=>String(v??"").split("\n").reduce((count,t)=>count+Math.max(1,Math.ceil(t.replace(/[^\x00-\x7F]/g,"xx").length/(widths[i]*0.82-3))),0));
      const h=height||Math.min(400,Math.max(...lines)*16+7);
      if(values.length===1)merges.push('<mergeCell ref="A'+n+':B'+n+'"/>');
      body+=`<row r="${n}" ht="${h}" customHeight="1">`+values.map((v,i)=>`<c r="${String.fromCharCode(65+i)+n}" t="inlineStr" s="${Array.isArray(style)?style[i]:style}"><is><t xml:space="preserve">${xml(v)}</t></is></c>`).join("")+"</row>";
    }
    if(detail)add(["车架号","车型","销售单","英文分组","配置名称","英文选项","选项代码","中文分组","中文名称","中文选项","审核"],2,26);
    else{
      add(["车辆配置单    /    SPEC SHEET                  "+vin],1,37);
      add(["车型   "+model,"销售单   "+so+"       ·       CPQ "+rows.length+" 项"+(hidden?"，已隐藏 "+hidden+" 项":"")],3,26);
      add([pending?"中文初译   ·   "+pending+" 项待复核，生产前请核对英文原文。":"中文译文已确认   ·   根据 CPQ 配置生成"],pending?4:3,24);
      add(["配置项目","配置内容"+(bilingual?"    /    English":"")],2,23);
    }
    rows.forEach((r,i)=>{
      if(detail){add(r,i%2?5:0);return}
      if(group!==r[3]||!g){
        group=r[3];add([String(++g).padStart(2,"0")+"     "+(r[7]||group)+(r[7]?"    /    "+group:"")],3,26);
      }
      const pair=(zh,en)=>zh?zh+(bilingual?"\n"+en:""):"待翻译 · "+en;
      add([pair(r[8],r[4]),pair(r[9],r[5])],i%2?[7,5]:[6,0]);
    });
    const split=detail?1:4;
    put("xl/worksheets/sheet"+(detail?2:1)+".xml",`<worksheet xmlns="${ns}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane ySplit="${split}" topLeftCell="A${split+1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${widths.map((w,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>').join("")}</cols><sheetData>${body}</sheetData>${detail?'<autoFilter ref="A1:K'+n+'"/>':'<mergeCells count="'+merges.length+'">'+merges.join("")+'</mergeCells>'}<pageMargins left="0.35" right="0.35" top="0.45" bottom="0.55" header="0.2" footer="0.25"/><pageSetup paperSize="9" orientation="${detail?"landscape":"portrait"}" fitToWidth="1" fitToHeight="0"/><headerFooter><oddFooter>&amp;L${xml(vin)}   CPQ &amp;R&amp;P / &amp;N</oddFooter></headerFooter></worksheet>`);
  }
  return SoBom.buildZip(files);
}
