// Utilitários de leitura XLSX e exclusão apenas das informações solicitadas nos arquivos gerados.
"use strict";
window.SkuWorkbook=(()=>{
  const NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main",RNS="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const kids=(el,n)=>[...el.children].filter(e=>e.localName===n),child=(el,n)=>kids(el,n)[0],elements=(el,n)=>[...el.getElementsByTagNameNS("*",n)];
  const txt=e=>e?.textContent??"",norm=s=>String(s??"").trim(),headerKey=s=>norm(s).normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase().replace(/[^a-z0-9]/g,"");
  const parse=s=>{const d=new DOMParser().parseFromString(s,"application/xml");if(d.getElementsByTagName("parsererror").length)throw Error("XML inválido na planilha.");return d;};
  const serialize=d=>new XMLSerializer().serializeToString(d);
  function node(doc,name,attrs={},text,ns=NS){const e=doc.createElementNS(ns,name);Object.entries(attrs).forEach(([k,v])=>e.setAttribute(k,String(v)));if(text!==undefined)e.textContent=String(text);return e;}
  const colIndex=s=>[...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0),letter=n=>{let s="";while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26);}return s;};
  const col=c=>colIndex(c.getAttribute("r").match(/^[A-Z]+/)[0]),entry=(r,i)=>kids(r,"c").find(c=>col(c)===i);
  const absTarget=t=>{const p=[];for(const x of (t.startsWith("/")?t.slice(1):"xl/"+t).split("/")){if(x==="..")p.pop();else if(x!==".")p.push(x);}return p.join("/");};
  async function context(zip){
    const wb=parse(await zip.get("xl/workbook.xml")),rels=parse(await zip.get("xl/_rels/workbook.xml.rels")),relList=elements(rels,"Relationship"),sheets=elements(wb,"sheet");
    const pathFor=r=>absTarget(r.getAttribute("Target")),sheetPath=s=>{const r=relList.find(x=>x.getAttribute("Id")===(s.getAttributeNS(RNS,"id")||s.getAttribute("r:id")));if(!r)throw Error("Aba sem relacionamento XLSX.");return pathFor(r);};
    const shared=relList.find(r=>r.getAttribute("Type").endsWith("/sharedStrings")),strings=shared?elements(parse(await zip.get(pathFor(shared))),"si").map(si=>elements(si,"t").map(txt).join("")):[];
    const value=c=>{if(!c)return "";const t=c.getAttribute("t"),v=txt(child(c,"v"));if(t==="s")return strings[Number(v)]??"";if(t==="inlineStr")return elements(c,"t").map(txt).join("");if(t==="b")return v==="1";if(!t||t==="n")return v===""?"":Number(v);return v;};
    return {wb,rels,relList,sheets,pathFor,sheetPath,value};
  }
  function posture(raw,date1904){
    const fmt=(y,m,d)=>[String(d).padStart(2,"0"),String(m).padStart(2,"0"),String(y).padStart(4,"0")].join("/");
    const date=(y,m,d)=>({label:fmt(y,m,d),order:y*10000+m*100+d});
    if(raw===""||raw==null)return {label:"Sem postura informada",order:Infinity};
    if(typeof raw==="number"&&Number.isFinite(raw)&&raw>=0&&raw<2958466){
      const serial=Math.floor(raw),base=date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,serial<60?31:30);
      if(!date1904&&serial===60)return date(1900,2,29);
      const d=new Date(base+serial*86400000),y=d.getUTCFullYear();if(y<=9999)return date(y,d.getUTCMonth()+1,d.getUTCDate());
    }
    const label=norm(raw);if(!label)return {label:"Sem postura informada",order:Infinity};
    const br=label.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s|$)/),iso=label.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]|$)/);
    if(br||iso){const [y,m,d]=(br?[br[3],br[2],br[1]]:[iso[1],iso[2],iso[3]]).map(Number);if(m>=1&&m<=12&&d>=1&&d<=31)return date(y,m,d);}
    return {label,order:Infinity};
  }
  // Exclui as células, inclusive os cabeçalhos, sem deslocar as demais colunas e suas referências.
  async function strip(zip){
    const c=await context(zip),removed=[];
    for(const s of c.sheets){
      // Somente as abas de produção conhecidas são tratadas. As outras abas são preservadas.
      if(!["resumo","paripassu"].includes(headerKey(s.getAttribute("name"))))continue;
      const path=c.sheetPath(s),doc=parse(await zip.get(path)),root=doc.documentElement,data=child(root,"sheetData");
      if(!data)continue;
      const rows=kids(data,"row"),header=rows.find(r=>kids(r,"c").some(x=>headerKey(c.value(x))==="coditem")&&kids(r,"c").some(x=>headerKey(c.value(x))==="qtdcxs"));
      if(!header)continue;
      const drop=new Set(kids(header,"c").filter(x=>["qtdtotal","pesobruto","pesobrutokg"].includes(headerKey(c.value(x)))).map(col));
      if(!drop.size)continue;
      if(["tableParts","mergeCells","drawing","legacyDrawing","conditionalFormatting","dataValidations","hyperlinks","autoFilter"].some(n=>child(root,n)))throw Error("Não é seguro remover as colunas de "+s.getAttribute("name")+" porque existem estruturas vinculadas. Use o modelo original.");
      for(const row of rows){
        for(const cell of kids(row,"c"))if(drop.has(col(cell)))cell.remove();
        const cells=kids(row,"c");if(row.getAttribute("spans")!==null){if(cells.length)row.setAttribute("spans",Math.min(...cells.map(col))+":"+Math.max(...cells.map(col)));else row.removeAttribute("spans");}
      }
      const cols=child(root,"cols");
      if(cols)for(const old of kids(cols,"col")){
        const a=Number(old.getAttribute("min")),b=Number(old.getAttribute("max"));if(![...drop].some(i=>i>=a&&i<=b))continue;
        let start=null;for(let i=a;i<=b+1;i++){if(i<=b&&!drop.has(i)){if(start===null)start=i;}else if(start!==null){const copy=old.cloneNode(true);copy.setAttribute("min",start);copy.setAttribute("max",i-1);cols.insertBefore(copy,old);start=null;}}old.remove();
      }
      if(cols&&!kids(cols,"col").length)cols.remove();
      const cells=rows.flatMap(r=>kids(r,"c")),dim=child(root,"dimension");
      if(dim&&cells.length){const first=Math.min(...cells.map(col)),last=Math.max(...cells.map(col)),rs=cells.map(x=>Number(x.getAttribute("r").match(/\d+$/)[0]));dim.setAttribute("ref",letter(first)+Math.min(...rs)+":"+letter(last)+Math.max(...rs));}
      // Mantém os intervalos de aviso somente nas colunas restantes.
      function cleanRefs(ref){const out=[];for(const token of (ref||"").split(/\s+/).filter(Boolean)){const m=token.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);if(!m){out.push(token);continue;}const a=colIndex(m[1]),b=colIndex(m[3]||m[1]);let start=null;for(let i=a;i<=b+1;i++){if(i<=b&&!drop.has(i)){if(start===null)start=i;}else if(start!==null){const left=letter(start)+m[2],right=letter(i-1)+(m[4]||m[2]);out.push(left===right?left:left+":"+right);start=null;}}}return out.join(" ");}
      for(const e of elements(root,"ignoredError")){const ref=cleanRefs(e.getAttribute("sqref"));if(ref)e.setAttribute("sqref",ref);else e.remove();}
      zip.set(path,serialize(doc));removed.push(s.getAttribute("name"));
    }
    return removed;
  }
  return {NS,RNS,kids,child,elements,txt,norm,headerKey,parse,serialize,node,col,entry,letter,context,posture,strip};
})();
