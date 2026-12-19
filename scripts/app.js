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
    $("linhas").replaceChildren(...r.groups.map(g=>{const tr=document.createElement("tr");for(const value of [g.code,g.item,g.total.toLocaleString("pt-BR")]){const td=document.createElement("td");td.textContent=value;tr.append(td);}return tr;}));
    url=URL.createObjectURL(r.blob);download.href=url;download.setAttribute("aria-disabled","false");download.tabIndex=0;download.download=f.name.replace(/\.xlsx$/i,"").replace(/_soma_sku$/i,"")+"_soma_sku.xlsx";
    result.hidden=false;status.textContent=r.already?"Subtotais existentes conferidos. Total geral atualizado.":"Planilha processada com sucesso. Baixe o Excel.";
  }catch(e){status.className="error";status.textContent=e.message||"Não foi possível processar a planilha.";console.error(e);}
  finally{file.disabled=false;clear.disabled=false;processBtn.disabled=false;}
});

clear.addEventListener("click",()=>{reset();file.value="";$("nome").textContent="Nenhum arquivo selecionado.";processBtn.disabled=true;status.className="";status.textContent="Selecione a planilha para começar.";});
