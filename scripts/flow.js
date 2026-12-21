// Consolidação independente: Paripassu -> fluxo logístico -> SKU -> postura máxima.
"use strict";
window.SomaFluxo=(()=>{
  const U=SkuWorkbook,{NS,RNS,kids,child,elements,txt,norm,headerKey,parse,serialize,node,col,entry,letter,context,posture}=U;
  const RELNS="http://schemas.openxmlformats.org/package/2006/relationships",CTNS="http://schemas.openxmlformats.org/package/2006/content-types",VTNS="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
  const marker="Soma por Fluxo – gerado pelo Soma SKU",baseName="Soma por Fluxo";
  function sumRefs(refs){let level=refs;while(level.length>255){const next=[];for(let i=0;i<level.length;i+=255)next.push("SUM("+level.slice(i,i+255).join(",")+")");level=next;}const f="SUM("+level.join(",")+")";if(f.length>8191)throw Error("Quantidade de grupos excede o limite de fórmula do Excel.");return f;}
  const esc=s=>String(s??"").replace(/[&<>"']/g,x=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&apos;"})[x]);
  const safeSum=(a,b)=>{const n=a+b;if(!Number.isSafeInteger(n))throw Error("Total excede o limite de precisão.");return n;};
  async function stylesFor(zip,c){
    const rel=c.relList.find(r=>r.getAttribute("Type").endsWith("/styles"));if(!rel)throw Error("Estilos do Excel ausentes.");
    const path=c.pathFor(rel),doc=parse(await zip.get(path)),root=doc.documentElement,fonts=child(root,"fonts"),fills=child(root,"fills"),borders=child(root,"borders"),xfs=child(root,"cellXfs");
    if(!fonts||!fills||!borders||!xfs)throw Error("Estilos XLSX inválidos.");
    let changed=false;function add(parent,e,tag){const idx=kids(parent,tag).length;parent.append(e);parent.setAttribute("count",idx+1);changed=true;return idx;}
    function font(color){const i=kids(fonts,"font").findIndex(f=>child(f,"b")&&child(f,"color")?.getAttribute("rgb")===color);if(i>=0)return i;const f=kids(fonts,"font")[0].cloneNode(true);for(const k of ["b","color","scheme"])kids(f,k).forEach(x=>x.remove());f.prepend(node(doc,"b"));f.append(node(doc,"color",{rgb:color}));return add(fonts,f,"font");}
    function fill(color){const i=kids(fills,"fill").findIndex(f=>elements(f,"fgColor").some(x=>x.getAttribute("rgb")===color));if(i>=0)return i;const f=node(doc,"fill"),pat=node(doc,"patternFill",{patternType:"solid"});pat.append(node(doc,"fgColor",{rgb:color}),node(doc,"bgColor",{indexed:64}));f.append(pat);return add(fills,f,"fill");}
    const sides=["left","right","top","bottom"];
    let border=kids(borders,"border").findIndex(b=>sides.every(k=>child(b,k)?.getAttribute("style")==="thin"&&child(child(b,k),"color")?.getAttribute("rgb")==="FF000000"));
    if(border<0){const b=node(doc,"border");for(const k of sides){const side=node(doc,k,{style:"thin"});side.append(node(doc,"color",{rgb:"FF000000"}));b.append(side);}b.append(node(doc,"diagonal"));border=add(borders,b,"border");}
    function xf(fnt,fl,num){const i=kids(xfs,"xf").findIndex(x=>Number(x.getAttribute("fontId"))===fnt&&Number(x.getAttribute("fillId"))===fl&&Number(x.getAttribute("numFmtId"))===num&&Number(x.getAttribute("borderId"))===border);if(i>=0)return i;return add(xfs,node(doc,"xf",{numFmtId:num,fontId:fnt,fillId:fl,borderId:border,xfId:0,applyFont:1,applyFill:1,applyBorder:1,applyNumberFormat:1}),"xf");}
    const white=font("FFFFFFFF"),black=font("FF000000"),navy=fill("FF285674"),blue=fill("FFE4F1F7"),gray=fill("FFD9D9D9");
    const st={detail:xf(0,0,0),title:xf(white,navy,0),flow:xf(black,blue,0),flowNum:xf(black,blue,1),sku:xf(black,gray,0),skuNum:xf(black,gray,1),grand:xf(white,navy,0),grandNum:xf(white,navy,1)};
    const xml=serialize(doc);if(changed)zip.set(path,xml);return {st,xml};
  }
  const movementLabel=dates=>[...new Map(dates.map(d=>[d.label,d])).values()].sort((a,b)=>(a.order-b.order)||a.label.localeCompare(b.label,"pt-BR")).map(d=>d.label).join(", ")||"Data de movimentação não informada";
  function worksheet(flows,total,st,single=false){
    const rows=[],merges=["A1:E1"];let rn=0;
    function cell(i,value,style,f){
      const r=letter(i)+rn,s=style===undefined?"":' s="'+style+'"';
      if(f)return '<c r="'+r+'"'+s+'><f>'+esc(f)+'</f><v>'+value+'</v></c>';
      if(typeof value==="number")return '<c r="'+r+'"'+s+'><v>'+value+'</v></c>';
      if(value===""||value==null)return '<c r="'+r+'"'+s+'/>';
      return '<c r="'+r+'"'+s+' t="inlineStr"><is><t xml:space="preserve">'+esc(value)+'</t></is></c>';
    }
    function row(values,style,numStyle,formula,blankStyle=style){rn++;rows.push('<row r="'+rn+'" spans="1:5">'+values.map((v,i)=>cell(i+1,v,i===4?blankStyle:i===3&&numStyle!==undefined?numStyle:style,i===3?formula:null)).join("")+'</row>');}
    const title=single?"Fluxo Logístico - "+flows[0].name+" - "+movementLabel(flows[0].movementDates):marker+" - "+movementLabel(flows.flatMap(f=>f.movementDates));
    row([title,"","","",""],st.title);
    row(["Cód.Item","Item","Postura Máxima","Qtd. Cxs",""],st.title);
    const flowRefs=[];
    for(const flow of flows){
      const flowRow=rn+1,skuRefs=[];let next=flowRow+1;
      for(const sku of flow.skus){skuRefs.push("D"+next);next+=sku.posturas.length+1;}
      flowRefs.push("D"+flowRow);
      if(single)row(["","","TOTAL DO FLUXO",flow.total,""],st.flow,st.flowNum,sumRefs(skuRefs),st.detail);
      else{row(["Fluxo Logístico - "+flow.name+" - "+movementLabel(flow.movementDates),"","",flow.total,""],st.flow,st.flowNum,sumRefs(skuRefs),st.detail);merges.push("A"+flowRow+":C"+flowRow);}
      for(const sku of flow.skus){
        const start=rn+2,end=start+sku.posturas.length-1;
        row([sku.code,sku.item,"",sku.total,""],st.sku,st.skuNum,"SUM(D"+start+":D"+end+")",st.detail);
        for(const p of sku.posturas)row([sku.code,sku.item,p.label,p.total,""],st.detail);
      }
    }
    row(["","","TOTAL",total,""],st.grand,st.grandNum,sumRefs(flowRefs),st.detail);
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="'+NS+'"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:E'+rn+'"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="20"/><cols><col min="1" max="1" width="13" customWidth="1"/><col min="2" max="2" width="65" customWidth="1"/><col min="3" max="3" width="24" customWidth="1"/><col min="4" max="4" width="14" customWidth="1"/><col min="5" max="5" width="13" customWidth="1"/></cols><sheetData>'+rows.join("")+'</sheetData><mergeCells count="'+merges.length+'">'+merges.map(r=>'<mergeCell ref="'+r+'"/>').join("")+'</mergeCells><pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>';
  }
  // Consolidação de todos os fluxos, sem desdobramento por postura ou movimento.
  function totalExpedicao(flows,total){
    const bySku=new Map();
    for(const flow of flows)for(const s of flow.skus){
      const key=norm(s.code);let sku=bySku.get(key);
      if(!sku){sku={code:s.code,item:s.item,total:0};bySku.set(key,sku);}
      else if(!norm(sku.item)&&norm(s.item))sku.item=s.item;
      sku.total=safeSum(sku.total,s.total);
    }
    const skus=[...bySku.values()].sort((a,b)=>String(a.code).localeCompare(String(b.code),"pt-BR",{numeric:true}));
    if(skus.reduce((n,s)=>safeSum(n,s.total),0)!==total)throw Error("A conferência do Total Expedição não passou.");
    return {skus,total,movementDates:flows.flatMap(f=>f.movementDates)};
  }
  function worksheetExpedicao(exp,st){
    const rows=[];let rn=0;
    function cell(i,value,style,formula){
      const r=letter(i)+rn,s=' s="'+style+'"';
      if(formula)return '<c r="'+r+'"'+s+'><f>'+esc(formula)+'</f><v>'+value+'</v></c>';
      if(typeof value==="number")return '<c r="'+r+'"'+s+'><v>'+value+'</v></c>';
      if(value===""||value==null)return '<c r="'+r+'"'+s+'/>';
      return '<c r="'+r+'"'+s+' t="inlineStr"><is><t xml:space="preserve">'+esc(value)+'</t></is></c>';
    }
    function row(values,style,numStyle,formula,blankStyle=style){
      rn++;rows.push('<row r="'+rn+'" spans="1:4">'+values.map((v,i)=>cell(i+1,v,i===3?blankStyle:i===2&&numStyle!==undefined?numStyle:style,i===2?formula:null)).join("")+'</row>');
    }
    row(["Total Expedição - "+movementLabel(exp.movementDates),"","",""],st.title);
    row(["Cód.Item","Item","Qtd. Cxs",""],st.title);
    for(const sku of exp.skus)row([sku.code,sku.item,sku.total,""],st.sku,st.skuNum,null,st.detail);
    row(["","TOTAL GERAL",exp.total,""],st.grand,st.grandNum,"SUM(C3:C"+(rn)+")",st.detail);
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="'+NS+'"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:D'+rn+'"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="20"/><cols><col min="1" max="1" width="13" customWidth="1"/><col min="2" max="2" width="65" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/><col min="4" max="4" width="13" customWidth="1"/></cols><sheetData>'+rows.join("")+'</sheetData><mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells><pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>';
  }
  // Um arquivo independente por fluxo: somente sua consolidação, sem dados de outros fluxos.
  function individual(flow,st,styles,expedition=false){
    const zip=XlsxZip.create(),declaration='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    zip.add("[Content_Types].xml",declaration+'<Types xmlns="'+CTNS+'"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
    zip.add("_rels/.rels",declaration+'<Relationships xmlns="'+RELNS+'"><Relationship Id="rId1" Type="'+RNS+'/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    zip.add("xl/workbook.xml",declaration+'<workbook xmlns="'+NS+'" xmlns:r="'+RNS+'"><bookViews><workbookView/></bookViews><sheets><sheet name="'+(expedition?"Total Expedição":"Soma por Fluxo")+'" sheetId="1" r:id="rId1"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>');
    zip.add("xl/_rels/workbook.xml.rels",declaration+'<Relationships xmlns="'+RELNS+'"><Relationship Id="rId1" Type="'+RNS+'/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="'+RNS+'/styles" Target="styles.xml"/></Relationships>');
    zip.add("xl/styles.xml",styles);
    zip.add("xl/worksheets/sheet1.xml",expedition?worksheetExpedicao(flow,st):worksheet([flow],flow.total,st,true));
    return zip.finish();
  }
  async function writeSheet(zip,c,content){
    let name=baseName,old=null;
    // Reaproveita somente uma aba reconhecida como gerada pelo próprio sistema.
    for(let i=1;;i++){
      name=i===1?baseName:baseName+" ("+i+")";const s=c.sheets.find(x=>x.getAttribute("name")===name);if(!s)break;
      const prior=parse(await zip.get(c.sheetPath(s))),first=elements(prior,"row").find(r=>r.getAttribute("r")==="1");
      if(first){const title=c.value(entry(first,1));if(title===marker||String(title).startsWith(marker+" - ")){old=s;break;}}
    }
    if(old){zip.set(c.sheetPath(old),content);return {name,replaced:true};}
    const sheetId=Math.max(0,...c.sheets.map(s=>Number(s.getAttribute("sheetId"))||0))+1;
    let ridIndex=1;while(c.relList.some(r=>r.getAttribute("Id")==="rId"+ridIndex))ridIndex++;
    const rid="rId"+ridIndex;let index=1;while(zip.has("xl/worksheets/sheet"+index+".xml"))index++;
    const relative="worksheets/sheet"+index+".xml",path="xl/"+relative;
    const sheet=node(c.wb,"sheet",{name,sheetId});sheet.setAttributeNS(RNS,"r:id",rid);child(c.wb.documentElement,"sheets").append(sheet);
    const rel=node(c.rels,"Relationship",{Id:rid,Type:RNS+"/worksheet",Target:relative},undefined,RELNS);c.rels.documentElement.append(rel);
    const ct=parse(await zip.get("[Content_Types].xml")),override=node(ct,"Override",{PartName:"/"+path,ContentType:"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"},undefined,CTNS);ct.documentElement.append(override);
    zip.set("xl/workbook.xml",serialize(c.wb));zip.set("xl/_rels/workbook.xml.rels",serialize(c.rels));zip.set("[Content_Types].xml",serialize(ct));zip.add(path,content);
    // Atualiza a lista de títulos quando os metadados são simplesmente uma lista das abas originais.
    if(zip.has("docProps/app.xml")){
      const app=parse(await zip.get("docProps/app.xml")),titles=elements(app,"TitlesOfParts")[0],vec=titles&&elements(titles,"vector")[0],hp=elements(app,"HeadingPairs")[0],count=hp&&elements(hp,"i4")[0];
      if(vec&&kids(vec,"lpstr").length===c.sheets.length&&Number(vec.getAttribute("size"))===c.sheets.length&&count&&Number(txt(count))===c.sheets.length){
        vec.append(node(app,"vt:lpstr",{},name,VTNS));vec.setAttribute("size",c.sheets.length+1);count.textContent=String(c.sheets.length+1);zip.set("docProps/app.xml",serialize(app));
      }
    }
    return {name,replaced:false};
  }
  async function process(buffer){
    const zip=await XlsxZip.open(buffer),ctx=await context(zip),source=ctx.sheets.find(s=>headerKey(s.getAttribute("name"))==="paripassu");if(!source)throw Error("Aba Paripassu não encontrada.");
    const doc=parse(await zip.get(ctx.sheetPath(source))),data=child(doc.documentElement,"sheetData");if(!data)throw Error("Aba Paripassu sem dados.");
    const rows=kids(data,"row"),required=["fluxologistico","coditem","nometipoproduto","posturamaxima","qtdcxs"],header=rows.find(r=>required.every(h=>kids(r,"c").some(c=>headerKey(ctx.value(c))===h)));
    if(!header)throw Error("Cabeçalhos da aba Paripassu não encontrados: Fluxo Logístico, Cód.Item, nomeTipoProduto, Postura - Máxima e Qtd. Cxs.");
    const cols=Object.fromEntries(required.map(h=>[h,col(kids(header,"c").find(c=>headerKey(ctx.value(c))===h))]));
    const movementCell=kids(header,"c").find(c=>headerKey(ctx.value(c))==="datamovimentacao"),movementCol=movementCell?col(movementCell):null;
    const val=(r,key)=>ctx.value(entry(r,cols[key])),flows=new Map(),allCodes=new Set();let total=0,details=0;
    const date1904=["1","true"].includes(child(ctx.wb.documentElement,"workbookPr")?.getAttribute("date1904"));
    for(const r of rows){
      if(Number(r.getAttribute("r"))<=Number(header.getAttribute("r")))continue;
      const code=val(r,"coditem"),key=norm(code),qty=val(r,"qtdcxs"),flowName=norm(val(r,"fluxologistico")),rawPost=val(r,"posturamaxima"),item=val(r,"nometipoproduto");
      if(!key&&!flowName&&norm(qty)===""&&norm(item)===""&&norm(rawPost)==="")continue;
      if(!key)throw Error("Código de item ausente na linha "+r.getAttribute("r")+" da aba Paripassu.");
      if(typeof qty!=="number"||!Number.isSafeInteger(qty)||qty<0)throw Error("Qtd. Cxs inválida na linha "+r.getAttribute("r")+" da aba Paripassu.");
      const flowKey=/^CD\s+SP\b/i.test(flowName)?"CD SP":flowName||"Sem fluxo informado";let flow=flows.get(flowKey);if(!flow){flow={name:flowKey,total:0,details:0,skus:new Map(),movementDates:new Map()};flows.set(flowKey,flow);}
      const movementRaw=movementCol===null?"":ctx.value(entry(r,movementCol)),movement=norm(movementRaw)===""?{label:"Data de movimentação não informada",order:Infinity}:posture(movementRaw,date1904);flow.movementDates.set(movement.label,movement);
      let sku=flow.skus.get(key);if(!sku){sku={code,item,total:0,posturas:new Map()};flow.skus.set(key,sku);}else if(!norm(sku.item)&&norm(item))sku.item=item;
      const p=posture(rawPost,date1904);let day=sku.posturas.get(p.label);if(!day){day={...p,total:0};sku.posturas.set(p.label,day);}
      day.total=safeSum(day.total,qty);sku.total=safeSum(sku.total,qty);flow.total=safeSum(flow.total,qty);total=safeSum(total,qty);flow.details++;details++;allCodes.add(key);
    }
    if(!details)throw Error("Nenhuma linha de dados encontrada na aba Paripassu.");
    const result=[...flows.values()].map(f=>({...f,movementDates:[...f.movementDates.values()],skus:[...f.skus.values()].sort((a,b)=>String(a.code).localeCompare(String(b.code),"pt-BR",{numeric:true})).map(s=>({...s,posturas:[...s.posturas.values()].sort((a,b)=>(a.order-b.order)||a.label.localeCompare(b.label,"pt-BR")).map(({label,total})=>({label,total}))}))}));
    if(result.some(f=>f.skus.reduce((n,s)=>n+s.total,0)!==f.total||f.skus.some(s=>s.posturas.reduce((n,p)=>n+p.total,0)!==s.total))||result.reduce((n,f)=>n+f.total,0)!==total)throw Error("A conferência dos subtotais por fluxo não passou.");
    const expedicao=totalExpedicao(result,total),{st,xml}=await stylesFor(zip,ctx),out=await writeSheet(zip,ctx,worksheet(result,total,st));await U.strip(zip);
    return {blob:zip.finish(),flows:result,total,details,expedicao,exportExpedicao:()=>individual(expedicao,st,xml,true),skus:allCodes.size,combos:result.reduce((n,f)=>n+f.skus.length,0),sheetName:out.name,replaced:out.replaced,exportFlow:index=>{const flow=result[index];if(!flow)throw Error("Fluxo não encontrado.");return individual(flow,st,xml);}};
  }
  return {process};
})();
