// Adaptação da rotina oficial Office.js para GitHub Pages (OOXML no navegador).
"use strict";
window.SomaSKU = (() => {
  const CFG={sheetName:"Resumo",codeHeader:"Cód.Item",itemHeader:"Item",labelHeader:"Postura Máxima",qtyHeader:"Qtd. Cxs",grandLabel:"TOTAL",fill:"FFD9D9D9"};
  const NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const RNS="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const kids=(el,n)=>[...el.children].filter(e=>e.localName===n);
  const child=(el,n)=>kids(el,n)[0];
  const elements=(el,n)=>[...el.getElementsByTagNameNS("*",n)];
  function parse(txt){const d=new DOMParser().parseFromString(txt,"application/xml");if(d.getElementsByTagName("parsererror").length)throw Error("XML inválido na planilha.");return d;}
  const serialize=d=>new XMLSerializer().serializeToString(d);
  function el(doc,n,attrs={},text){const e=doc.createElementNS(NS,n);Object.entries(attrs).forEach(([k,v])=>e.setAttribute(k,String(v)));if(text!==undefined)e.textContent=String(text);return e;}
  const text=e=>e?.textContent??"";
  const normalize=s=>String(s??"").trim();
  const colIndex=s=>[...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
  const letter=n=>{let s="";while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26);}return s;};
  const col=c=>colIndex(c.getAttribute("r").match(/^[A-Z]+/)[0]);
  const entry=(row,i)=>kids(row,"c").find(c=>col(c)===i);
  const formula=c=>c?text(child(c,"f")):"";
  const sumFormula=f=>/^SUM\(/i.test(f);
  const absTarget=t=>{const p=[];for(const x of (t.startsWith("/")?t.slice(1):"xl/"+t).split("/")){if(x==="..")p.pop();else if(x!==".")p.push(x);}return p.join("/");};
  function sumRefs(refs){
    let level=refs;while(level.length>255){let next=[];for(let i=0;i<level.length;i+=255)next.push("SUM("+level.slice(i,i+255).join(",")+")");level=next;}
    const f="SUM("+level.join(",")+")";if(f.length>8191)throw Error("Quantidade de SKUs excede o limite de fórmula do Excel.");return f;
  }
  async function process(buffer){
    const zip=await XlsxZip.open(buffer),wb=parse(await zip.get("xl/workbook.xml")),rels=parse(await zip.get("xl/_rels/workbook.xml.rels"));
    const wbSheet=elements(wb,"sheet").find(s=>s.getAttribute("name")===CFG.sheetName);
    if(!wbSheet)throw Error("Aba não encontrada: "+CFG.sheetName);
    const relList=elements(rels,"Relationship"),relFor=id=>relList.find(r=>r.getAttribute("Id")===id);
    const pathFor=r=>absTarget(r.getAttribute("Target"));
    const sheetPath=pathFor(relFor(wbSheet.getAttributeNS(RNS,"id")||wbSheet.getAttribute("r:id")));
    const stylesRel=relList.find(r=>r.getAttribute("Type").endsWith("/styles"));
    if(!stylesRel)throw Error("Estilos do Excel ausentes.");
    const stylesPath=pathFor(stylesRel),styles=parse(await zip.get(stylesPath)),root=styles.documentElement;
    const sstRel=relList.find(r=>r.getAttribute("Type").endsWith("/sharedStrings"));
    const strings=sstRel?elements(parse(await zip.get(pathFor(sstRel))),"si").map(si=>elements(si,"t").map(text).join("")):[];
    const ws=parse(await zip.get(sheetPath)),sr=ws.documentElement,data=child(sr,"sheetData");
    if(!data)throw Error("Aba Resumo sem dados.");
    const value=c=>{if(!c)return "";const t=c.getAttribute("t"),v=text(child(c,"v"));if(t==="s")return strings[Number(v)]??"";if(t==="inlineStr")return elements(c,"t").map(text).join("");if(t==="b")return v==="1";if(!t||t==="n"){return v===""?"":Number(v);}return v;};
    const rows=kids(data,"row").sort((a,b)=>Number(a.getAttribute("r"))-Number(b.getAttribute("r")));
    const nr=r=>Number(r.getAttribute("r"));
    const header=rows.find(r=>kids(r,"c").some(c=>normalize(value(c))===CFG.codeHeader));
    if(!header)throw Error("Cabeçalho não encontrado: "+CFG.codeHeader);
    const findCol=h=>{const c=kids(header,"c").find(c=>normalize(value(c))===h);if(!c)throw Error("Cabeçalho não encontrado: "+h);return col(c);};
    const cc=findCol(CFG.codeHeader),ci=findCol(CFG.itemHeader),cl=findCol(CFG.labelHeader),cq=findCol(CFG.qtyHeader),q=letter(cq);
    const endCol=Math.max(...rows.flatMap(r=>kids(r,"c").map(col)));
    const firstCol=Math.min(...kids(header,"c").map(col));
    if(endCol>256)throw Error("Aba Resumo tem colunas demais para o modelo.");
    // Evita deslocar estruturas que o modelo não contém e que exigiriam uma edição Excel completa.
    const unsupported=["tableParts","mergeCells","drawing","legacyDrawing","conditionalFormatting","dataValidations","hyperlinks","autoFilter","rowBreaks","colBreaks"];
    const present=unsupported.find(n=>child(sr,n));if(present)throw Error("A aba Resumo contém uma estrutura não suportada: "+present+". Use uma planilha no layout do modelo.");
    const fonts=child(root,"fonts"),fills=child(root,"fills"),xfs=child(root,"cellXfs");
    if(!fonts||!fills||!xfs)throw Error("Estilos XLSX inválidos.");
    const getXf=c=>kids(xfs,"xf")[Number(c?.getAttribute("s")||0)];
    const gray=c=>{const xf=getXf(c);const f=kids(fills,"fill")[Number(xf?.getAttribute("fillId")||0)];return !!f&&elements(f,"fgColor").some(a=>a.getAttribute("rgb")?.slice(-6).toUpperCase()==="D9D9D9");};
    const after=rows.filter(r=>nr(r)>nr(header));
    const lastContent=after.filter(r=>kids(r,"c").some(c=>normalize(value(c))!==""||formula(c))).at(-1);
    const isGrand=r=>r&&normalize(value(entry(r,cc)))===""&&(normalize(value(entry(r,cl))).toUpperCase()===CFG.grandLabel||sumFormula(formula(entry(r,cq))));
    const grand=isGrand(lastContent)?lastContent:null;
    const subtotal=r=>normalize(value(entry(r,cc)))!==""&&sumFormula(formula(entry(r,cq)))&&gray(entry(r,cq));
    const sumRows=after.filter(subtotal),already=sumRows.length>0;
    const groups=[],seen=new Set();
    let current=null, pending=null;
    for(const r of after){
      if(r===grand)continue;
      const code=value(entry(r,cc)),key=normalize(code),qtyCell=entry(r,cq);
      if(subtotal(r)){if(pending)throw Error("Subtotal duplicado ou sem detalhes.");pending=r;current=null;continue;}
      for(const c of kids(r,"c"))if(formula(c))throw Error("Fórmula de detalhe não suportada na linha "+nr(r)+". Use a planilha de dados do modelo.");
      if(!key){if(normalize(value(qtyCell))!=="")throw Error("Quantidade sem código na linha "+nr(r)+".");current=null;continue;}
      const quantity=value(qtyCell);
      if(typeof quantity!=="number"||!Number.isSafeInteger(quantity)||quantity<0)throw Error("Qtd. Cxs inválida na linha "+nr(r)+". Informe uma quantidade inteira não negativa.");
      if(current&&current.key===key&&nr(r)===nr(current.details.at(-1))+1){current.details.push(r);current.total+=quantity;}
      else{
        if(seen.has(key))throw Error("O SKU "+key+" aparece em grupos separados. Agrupe as linhas por Cód.Item antes de processar.");
        if(already&&(!pending||normalize(value(entry(pending,cc)))!==key||nr(pending)+1!==nr(r)))throw Error("Subtotais existentes incompletos ou fora de posição para o SKU "+key+".");
        current={key,code,item:value(entry(r,ci)),details:[r],total:quantity,sub:pending};pending=null;groups.push(current);seen.add(key);
      }
    }
    if(pending||!groups.length||already&&sumRows.length!==groups.length)throw Error("Nenhuma linha válida ou subtotais existentes inconsistentes.");
    if(!already&&elements(wb,"definedName").some(n=>text(n).includes("Resumo")))throw Error("A planilha contém intervalos nomeados que dependem de Resumo.");
    // As outras abas permanecem byte a byte intactas. Dependências externas impedem inserções inseguras.
    if(!already)for(const s of elements(wb,"sheet"))if(s!==wbSheet){
      const r=relFor(s.getAttributeNS(RNS,"id")||s.getAttribute("r:id"));if(!r)continue;
      const other=parse(await zip.get(pathFor(r)));
      if(elements(other,"f").some(f=>/Resumo\s*['!]/i.test(text(f))))throw Error("Outra aba contém fórmulas dependentes de Resumo; não é seguro inserir linhas automaticamente.");
    }
    let styleChanged=false;
    function add(parent,node,tag){const id=kids(parent,tag).length;parent.append(node);parent.setAttribute("count",id+1);styleChanged=true;return id;}
    function makeStyles(){
      const base=kids(fonts,"font")[0].cloneNode(true);for(const n of ["b","color","scheme"])kids(base,n).forEach(e=>e.remove());
      base.prepend(el(styles,"b"));base.append(el(styles,"color",{rgb:"FF000000"}));
      const fontId=add(fonts,base,"font"),fill=el(styles,"fill"),pat=el(styles,"patternFill",{patternType:"solid"});pat.append(el(styles,"fgColor",{rgb:CFG.fill}),el(styles,"bgColor",{indexed:"64"}));fill.append(pat);
      const fillId=add(fills,fill,"fill");
      function xf(fill,number){const e=el(styles,"xf",{numFmtId:number?1:0,fontId,fillId:fill,borderId:0,xfId:0,applyFont:1,applyFill:1,applyNumberFormat:1,...(number?{applyAlignment:1}:{})});if(number)e.append(el(styles,"alignment",{horizontal:"right"}));return add(xfs,e,"xf");}
      return {gray:xf(fillId,false),grayQty:xf(fillId,true),grand:xf(0,false),grandQty:xf(0,true)};
    }
    let styleIds;const getStyles=()=>styleIds??=makeStyles();
    function setCell(row,index,val,style,f){
      let c=entry(row,index);
      if(!c){c=el(ws,"c",{r:letter(index)+nr(row)});const ref=kids(row,"c").find(x=>col(x)>index);row.insertBefore(c,ref||null);}
      if(style!==undefined)c.setAttribute("s",style);
      for(const n of ["v","f","is"])kids(c,n).forEach(x=>x.remove());
      c.removeAttribute("t");
      if(f){c.append(el(ws,"f",{},f),el(ws,"v",{},val));}
      else if(typeof val==="number"){c.append(el(ws,"v",{},val));}
      else if(val!==""){c.setAttribute("t","inlineStr");const is=el(ws,"is"),t=el(ws,"t",{},String(val));t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");is.append(t);c.append(is);}
      return c;
    }
    const originalLast=Math.max(...rows.map(nr)),insertAt=new Map(groups.map(g=>[g.details[0],g]));let shift=0;
    function moveRow(r,to){r.setAttribute("r",to);for(const c of kids(r,"c"))c.setAttribute("r",letter(col(c))+to);}
    if(!already){
      for(const r of rows){
        const old=nr(r),g=insertAt.get(r);
        if(g){const sub=el(ws,"row",{r:old+shift,spans:firstCol+":"+endCol});data.insertBefore(sub,r);g.sub=sub;shift++;}
        moveRow(r,old+shift);
      }
      const st=getStyles();
      for(const g of groups){
        for(let i=firstCol;i<=endCol;i++)setCell(g.sub,i,"",i===cq?st.grayQty:st.gray);
        setCell(g.sub,cc,g.code,st.gray);setCell(g.sub,ci,g.item,st.gray);
      }
    }
    for(const g of groups){
      const f="SUM("+q+nr(g.details[0])+":"+q+nr(g.details.at(-1))+")";
      const c=entry(g.sub,cq);setCell(g.sub,cq,g.total,already?Number(c.getAttribute("s")||0):getStyles().grayQty,f);
    }
    const total=groups.reduce((s,g)=>s+g.total,0);if(!Number.isSafeInteger(total))throw Error("Total excede o limite de precisão.");
    const refs=groups.map(g=>q+nr(g.sub)),gf=sumRefs(refs);
    let gr=grand;
    // Reaproveita o rodapé existente, ou cria uma linha depois de todos os dados.
    if(!gr){gr=el(ws,"row",{r:originalLast+shift+1,spans:firstCol+":"+endCol});data.append(gr);}
    const grandStyle=(index,qty)=>{const c=entry(gr,index),xf=getXf(c),font=kids(fonts,"font")[Number(xf?.getAttribute("fontId")||0)];const ok=c&&xf&&font&&child(font,"b")&&Number(xf.getAttribute("fillId")||0)===0&&(!qty||Number(xf.getAttribute("numFmtId")||0)===1&&child(xf,"alignment")?.getAttribute("horizontal")==="right");return ok?Number(c.getAttribute("s")||0):(qty?getStyles().grandQty:getStyles().grand);};
    setCell(gr,cl,CFG.grandLabel,grandStyle(cl,false));setCell(gr,cq,total,grandStyle(cq,true),gf);
    // Corrige a área utilizada e a área do aviso de números armazenados como texto.
    const last=Math.max(...kids(data,"row").map(nr));
    const dim=child(sr,"dimension");if(dim)dim.setAttribute("ref",letter(firstCol)+Math.min(...rows.map(nr))+":"+letter(endCol)+last);
    for(const e of elements(sr,"ignoredError")){const ref=e.getAttribute("sqref");if(ref===letter(firstCol)+"1:"+letter(endCol)+originalLast)e.setAttribute("sqref",letter(firstCol)+"1:"+letter(endCol)+last);}
    // Ajuste somente das colunas escritas, preservando larguras existentes maiores.
    let cols=child(sr,"cols");
    if(!cols){cols=el(ws,"cols");sr.insertBefore(cols,data);}
    const widths=new Map([[cc,Math.max(12,...groups.map(g=>String(g.code).length+2))],[ci,Math.min(80,Math.max(18,...groups.map(g=>String(g.item).length+2)))],[cl,Math.max(22,CFG.labelHeader.length+3)],[cq,14]]);
    for(const [index,width] of widths){
      const old=kids(cols,"col").find(c=>Number(c.getAttribute("min"))<=index&&Number(c.getAttribute("max"))>=index);
      if(old){
        const min=Number(old.getAttribute("min")),max=Number(old.getAttribute("max"));
        if(Number(old.getAttribute("width"))>=width)continue;
        const make=(a,b,w)=>{const c=old.cloneNode(true);c.setAttribute("min",a);c.setAttribute("max",b);c.setAttribute("width",w);c.setAttribute("customWidth","1");cols.insertBefore(c,old);};
        if(min<index)make(min,index-1,old.getAttribute("width")||8.43);make(index,index,width);if(max>index)make(index+1,max,old.getAttribute("width")||8.43);old.remove();
      }else{const newCol=el(ws,"col",{min:index,max:index,width,customWidth:1});const next=kids(cols,"col").find(c=>Number(c.getAttribute("min"))>index);cols.insertBefore(newCol,next||null);}
    }
    // Confere que as linhas de subtotal estão acima dos detalhes e que o total referencia somente elas.
    if(groups.length!==seen.size||groups.some(g=>nr(g.sub)+1!==nr(g.details[0])||!sumFormula(formula(entry(g.sub,cq))))||formula(entry(gr,cq))!==gf||value(entry(gr,cq))!==total)throw Error("Verificação de subtotais não passou.");
    zip.set(sheetPath,serialize(ws));if(styleChanged)zip.set(stylesPath,serialize(styles));
    const calc=child(wb.documentElement,"calcPr");if(calc){calc.setAttribute("calcMode","auto");calc.setAttribute("fullCalcOnLoad","1");calc.setAttribute("forceFullCalc","1");zip.set("xl/workbook.xml",serialize(wb));}
    // Resumo de consulta: usa apenas as linhas de detalhe já validadas, sem modificar o Excel.
    const date1904=["1","true"].includes(child(wb.documentElement,"workbookPr")?.getAttribute("date1904"));
    const dateLabel=(year,month,day)=>[String(day).padStart(2,"0"),String(month).padStart(2,"0"),String(year).padStart(4,"0")].join("/");
    function posture(raw){
      if(raw===""||raw==null)return {label:"Sem postura informada",order:Infinity};
      if(typeof raw==="number"&&Number.isFinite(raw)&&raw>=0&&raw<2958466){
        const serial=Math.floor(raw),base=date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,serial<60?31:30);
        if(!date1904&&serial===60)return {label:"29/02/1900",order:19000229};
        const d=new Date(base+serial*86400000),y=d.getUTCFullYear(),m=d.getUTCMonth()+1,day=d.getUTCDate();
        if(y<=9999)return {label:dateLabel(y,m,day),order:y*10000+m*100+day};
      }
      const label=normalize(raw);
      if(!label)return {label:"Sem postura informada",order:Infinity};
      const br=label.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s|$)/),iso=label.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]|$)/);
      if(br||iso){
        const [y,m,d]=(br?[br[3],br[2],br[1]]:[iso[1],iso[2],iso[3]]).map(Number);
        if(m>=1&&m<=12&&d>=1&&d<=31)return {label:dateLabel(y,m,d),order:y*10000+m*100+d};
      }
      return {label,order:Infinity};
    }
    function postureTotals(g){
      const sums=new Map();
      for(const r of g.details){
        const p=posture(value(entry(r,cl))),quantity=value(entry(r,cq));
        const old=sums.get(p.label);if(old)old.total+=quantity;else sums.set(p.label,{...p,total:quantity});
      }
      return [...sums.values()].sort((a,b)=>(a.order-b.order)||a.label.localeCompare(b.label,"pt-BR")).map(({label,total})=>({label,total}));
    }
    await SkuWorkbook.strip(zip);
    return {blob:zip.finish(),groups:groups.map(g=>({code:g.code,item:g.item,total:g.total,posturas:postureTotals(g)})),total,already,details:groups.reduce((n,g)=>n+g.details.length,0)};
  }
  return {process};
})();
