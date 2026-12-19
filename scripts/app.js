"use strict";
const $=id=>document.getElementById(id),file=$("arquivo"),processBtn=$("processar"),status=$("status"),result=$("resultado"),download=$("download"),clear=$("limpar");
let url=null;
function reset(){if(url)URL.revokeObjectURL(url);url=null;download.removeAttribute("href");download.setAttribute("aria-disabled","true");download.tabIndex=-1;result.hidden=true;}
file.addEventListener("change",()=>{reset();const f=file.files[0];$("nome").textContent=f?f.name:"Nenhum arquivo selecionado.";processBtn.disabled=!f;status.textContent=f?"Planilha selecionada. Clique em gerar.":"Selecione a planilha para começar.";status.className="";});
processBtn.addEventListener("click",async()=>{
  const f=file.files[0];if(!f)return;
  reset();processBtn.disabled=true;file.disabled=true;clear.disabled=true;status.className="";status.textContent="Processando planilha...";
  try{
    if(!/\.xlsx$/i.test(f.name))throw Error("Selecione um arquivo .xlsx.");
    if(f.size>60*1024*1024)throw Error("Arquivo acima de 60 MB.");
    const r=await SomaSKU.process(await f.arrayBuffer());
    $("skus").textContent=r.groups.length.toLocaleString("pt-BR");$("total").textContent=r.total.toLocaleString("pt-BR");$("detalhes").textContent=r.details.toLocaleString("pt-BR");
    $("linhas").replaceChildren(...r.groups.flatMap((g,i)=>{
      const tr=document.createElement("tr"),detail=document.createElement("tr"),code=document.createElement("td"),toggle=document.createElement("button");
      tr.className="sku-row";detail.className="sku-detail";detail.id="sku-posturas-"+i;detail.hidden=true;
      toggle.type="button";toggle.className="sku-toggle";toggle.setAttribute("aria-expanded","false");toggle.setAttribute("aria-controls",detail.id);toggle.setAttribute("aria-label","Ver posturas máximas do SKU "+g.code);
      const arrow=document.createElement("span");arrow.className="sku-arrow";arrow.setAttribute("aria-hidden","true");arrow.textContent="▸";
      toggle.append(arrow,document.createTextNode(String(g.code)));code.append(toggle);tr.append(code);
      for(const v of [g.item,g.total.toLocaleString("pt-BR")]){const td=document.createElement("td");td.textContent=v;tr.append(td);}
      const cell=document.createElement("td");cell.colSpan=3;
      const box=document.createElement("div");box.className="postura-box";
      const table=document.createElement("table"),head=document.createElement("thead"),header=document.createElement("tr"),body=document.createElement("tbody");table.className="postura-table";
      table.setAttribute("aria-label","Volumes por postura máxima do SKU "+g.code);
      for(const title of ["Postura máxima","Qtd. Cxs"]){const th=document.createElement("th");th.scope="col";th.textContent=title;header.append(th);}head.append(header);table.append(head,body);
      for(const p of g.posturas){const row=document.createElement("tr");for(const v of [p.label,p.total.toLocaleString("pt-BR")]){const td=document.createElement("td");td.textContent=v;row.append(td);}body.append(row);}
      box.append(table);cell.append(box);detail.append(cell);
      toggle.addEventListener("click",()=>{detail.hidden=!detail.hidden;toggle.setAttribute("aria-expanded",String(!detail.hidden));arrow.textContent=detail.hidden?"▸":"▾";toggle.setAttribute("aria-label",(detail.hidden?"Ver":"Recolher")+" posturas máximas do SKU "+g.code);tr.classList.toggle("expanded",!detail.hidden);});
      tr.addEventListener("click",e=>{if(!toggle.contains(e.target))toggle.click();});
      return [tr,detail];
    }));
    url=URL.createObjectURL(r.blob);download.href=url;download.setAttribute("aria-disabled","false");download.tabIndex=0;download.download=f.name.replace(/\.xlsx$/i,"").replace(/_soma_sku$/i,"")+"_soma_sku.xlsx";
    result.hidden=false;status.textContent=r.already?"Subtotais existentes conferidos. Total geral atualizado.":"Planilha processada com sucesso. Baixe o Excel.";
  }catch(e){status.className="error";status.textContent=e.message||"Não foi possível processar a planilha.";console.error(e);}
  finally{file.disabled=false;clear.disabled=false;processBtn.disabled=false;}
});

clear.addEventListener("click",()=>{reset();file.value="";$("nome").textContent="Nenhum arquivo selecionado.";processBtn.disabled=true;status.className="";status.textContent="Selecione a planilha para começar.";});
