"use strict";
(()=>{
  const $=id=>document.getElementById(id),file=$("arquivoFluxo"),processBtn=$("processarFluxo"),status=$("statusFluxo"),result=$("resultadoFluxo"),download=$("downloadFluxo"),clear=$("limparFluxo");
  let url=null,expUrl=null;const flowUrls=new Map(),expDownload=$("downloadExpedicao"),expResult=$("resultadoExpedicao");
  function tab(mode){const isFlow=mode==="fluxo";for(const [id,active] of [["tabFluxo",isFlow],["tabExpedicao",!isFlow]]){const b=$(id);b.classList.toggle("active",active);b.setAttribute("aria-selected",String(active));} $("paneFluxo").hidden=!isFlow;$("paneExpedicao").hidden=isFlow;download.hidden=!isFlow;expDownload.hidden=isFlow;}
  $("tabFluxo").addEventListener("click",()=>tab("fluxo"));$("tabExpedicao").addEventListener("click",()=>tab("expedicao"));
  const fmt=n=>n.toLocaleString("pt-BR");
  function reset(){for(const u of flowUrls.values())URL.revokeObjectURL(u);flowUrls.clear();if(url)URL.revokeObjectURL(url);url=null;download.removeAttribute("href");download.setAttribute("aria-disabled","true");download.tabIndex=-1;result.hidden=true;$("listaFluxos").replaceChildren();if(expUrl)URL.revokeObjectURL(expUrl);expUrl=null;expDownload.removeAttribute("href");expDownload.setAttribute("aria-disabled","true");expDownload.tabIndex=-1;expResult.hidden=true;$("linhasExpedicao").replaceChildren();}
  function el(tag,className,text){const e=document.createElement(tag);if(className)e.className=className;if(text!==undefined)e.textContent=text;return e;}
  function tableHeader(table,labels){const head=el("thead"),row=el("tr");for(const label of labels){const th=el("th","",label);th.scope="col";row.append(th);}head.append(row);const body=el("tbody");table.append(head,body);return body;}
  function skuRows(g,flowIndex,i){
    const tr=el("tr","sku-row"),detail=el("tr","sku-detail");detail.id="fluxo-"+flowIndex+"-sku-"+i;detail.hidden=true;
    const td=el("td"),toggle=el("button","sku-toggle");toggle.type="button";toggle.setAttribute("aria-expanded","false");toggle.setAttribute("aria-controls",detail.id);toggle.setAttribute("aria-label","Ver posturas máximas do SKU "+g.code);
    const arrow=el("span","sku-arrow","▸");arrow.setAttribute("aria-hidden","true");toggle.append(arrow,document.createTextNode(String(g.code)));td.append(toggle);tr.append(td,el("td","",String(g.item)),el("td","",fmt(g.total)));
    const cell=el("td");cell.colSpan=3;const box=el("div","postura-box"),table=el("table","postura-table");table.setAttribute("aria-label","Volumes por postura máxima do SKU "+g.code);const body=tableHeader(table,["Postura máxima","Qtd. Cxs"]);
    for(const p of g.posturas){const row=el("tr");row.append(el("td","",p.label),el("td","",fmt(p.total)));body.append(row);}box.append(table);cell.append(box);detail.append(cell);
    toggle.addEventListener("click",()=>{detail.hidden=!detail.hidden;toggle.setAttribute("aria-expanded",String(!detail.hidden));toggle.setAttribute("aria-label",(detail.hidden?"Ver":"Recolher")+" posturas máximas do SKU "+g.code);arrow.textContent=detail.hidden?"▸":"▾";tr.classList.toggle("expanded",!detail.hidden);});tr.addEventListener("click",e=>{if(!toggle.contains(e.target))toggle.click();});
    return [tr,detail];
  }
  function flowCard(f,index,exportFlow,base){const card=el("details","tablecard flow-card"),head=el("summary"),arrow=el("span","flow-arrow","▸");arrow.setAttribute("aria-hidden","true");head.append(arrow,el("span","flow-title",f.name),el("span","flow-count",fmt(f.skus.length)+" SKUs"),el("span","flow-total",fmt(f.total)+" caixas"));const save=el("a","flow-download","Baixar Excel");save.href="#";save.setAttribute("aria-label","Baixar Excel de "+f.name);const safe=f.name.replace(/[<>:"/\\|?*\x00-\x1f]/g,"-").replace(/[. ]+$/g,"").slice(0,100)||"fluxo";
    save.download=base+"_fluxo_"+String(index+1).padStart(2,"0")+"_"+safe+".xlsx";
    save.addEventListener("click",e=>{e.stopPropagation();try{if(!flowUrls.has(index))flowUrls.set(index,URL.createObjectURL(exportFlow(index)));save.href=flowUrls.get(index);}catch(err){e.preventDefault();status.className="error";status.textContent=err.message||"Falha ao gerar o Excel do fluxo.";}});head.append(save);card.append(head);
    const scroll=el("div","scroll"),table=el("table");table.setAttribute("aria-label","SKUs do fluxo "+f.name);const body=tableHeader(table,["Cód.Item","Item","Qtd. Cxs"]);for(let i=0;i<f.skus.length;i++)body.append(...skuRows(f.skus[i],index,i));scroll.append(table);card.append(scroll);return card;
  }
  file.addEventListener("change",()=>{reset();const f=file.files[0];$("nomeFluxo").textContent=f?f.name:"Nenhum arquivo selecionado.";processBtn.disabled=!f;status.textContent=f?"Planilha selecionada. Clique em gerar.":"Selecione a planilha para começar.";status.className="";});
  processBtn.addEventListener("click",async()=>{
    const f=file.files[0];if(!f)return;
    reset();processBtn.disabled=true;file.disabled=true;clear.disabled=true;status.className="";status.textContent="Processando aba Paripassu...";
    try{
      if(!/\.xlsx$/i.test(f.name))throw Error("Selecione um arquivo .xlsx.");if(f.size>60*1024*1024)throw Error("Arquivo acima de 60 MB.");
      const r=await SomaFluxo.process(await f.arrayBuffer());$("qtdFluxos").textContent=fmt(r.flows.length);$("skusFluxo").textContent=fmt(r.skus);$("totalFluxo").textContent=fmt(r.total);$("detalhesFluxo").textContent=fmt(r.details);$("listaFluxos").replaceChildren(...r.flows.map((flow,i)=>flowCard(flow,i,r.exportFlow,f.name.replace(/\.xlsx$/i,"").replace(/_soma_por_fluxo$/i,""))));
      url=URL.createObjectURL(r.blob);download.href=url;download.setAttribute("aria-disabled","false");download.tabIndex=0;download.download=f.name.replace(/\.xlsx$/i,"").replace(/_soma_por_fluxo$/i,"")+"_soma_por_fluxo.xlsx";
      const e=r.expedicao;$("skusExpedicao").textContent=fmt(e.skus.length);$("totalExpedicao").textContent=fmt(e.total);$("rodapeExpedicao").textContent=fmt(e.total);
      $("linhasExpedicao").replaceChildren(...e.skus.map(s=>{const tr=el("tr");tr.append(el("td","",String(s.code)),el("td","",String(s.item)),el("td","",fmt(s.total)));return tr;}));
      expUrl=URL.createObjectURL(r.exportExpedicao());expDownload.href=expUrl;expDownload.setAttribute("aria-disabled","false");expDownload.tabIndex=0;expDownload.download=f.name.replace(/\.xlsx$/i,"").replace(/_soma_por_fluxo$/i,"")+"_total_expedicao.xlsx";
      expResult.hidden=false;result.hidden=false;status.textContent="Planilha processada. Soma por fluxo e Total Expedição disponíveis.";
    }catch(e){status.className="error";status.textContent=e.message||"Não foi possível processar a aba Paripassu.";console.error(e);}finally{file.disabled=false;clear.disabled=false;processBtn.disabled=false;}
  });
  clear.addEventListener("click",()=>{reset();file.value="";$("nomeFluxo").textContent="Nenhum arquivo selecionado.";processBtn.disabled=true;status.className="";status.textContent="Selecione a planilha para começar.";});
})();
