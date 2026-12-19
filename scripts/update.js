"use strict";
(() => {
  if(location.protocol==="file:")return;
  const current=document.querySelector('meta[name="app-version"]')?.content;
  const notice=document.getElementById("avisoAtualizacao"),button=document.getElementById("atualizarAgora");
  const parseVersion=v=>typeof v==="string"&&/^v?\d+\.\d+\.\d+$/.test(v)?v.replace(/^v/,"").split(".").map(Number):null;
  const isNewer=(next,old)=>{const a=parseVersion(next),b=parseVersion(old);if(!a||!b)return false;for(let i=0;i<3;i++)if(a[i]!==b[i])return a[i]>b[i];return false;};
  let latest=null,checking=false,lastCheck=0;
  async function check(){
    if(checking||document.hidden||Date.now()-lastCheck<60000)return;
    lastCheck=Date.now();checking=true;
    try{
      const path=new URL("version.json",document.baseURI);path.searchParams.set("_",String(lastCheck));
      const response=await fetch(path,{cache:"no-store"});if(!response.ok)return;
      const info=await response.json();
      if(isNewer(info.version,current)){latest=info.version;notice.hidden=false;}
    }catch{/* A consulta de versão nunca impede o uso da aplicação. */}
    finally{checking=false;}
  }
  button.addEventListener("click",()=>{
    if(!latest)return;
    if((document.getElementById("arquivo").files.length||document.getElementById("arquivoFluxo")?.files.length)&&!confirm("A atualização recarregará a página. Baixe o Excel antes, caso ainda não tenha salvo. Atualizar agora?"))return;
    button.disabled=true;
    const target=new URL(location.href);target.searchParams.set("v",latest.replace(/^v/,""));target.searchParams.set("_",String(Date.now()));location.replace(target.href);
  });
  window.addEventListener("focus",check);document.addEventListener("visibilitychange",check);setInterval(check,300000);check();
})();
