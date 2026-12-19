// Leitura e reempacotamento de ZIP padrão com APIs nativas do navegador.
// Partes não editadas mantêm seus bytes comprimidos originais.
"use strict";
window.XlsxZip = (() => {
  const enc = new TextEncoder(), dec = new TextDecoder(), sig = {end:0x06054b50,central:0x02014b50,local:0x04034b50};
  const view = b => new DataView(b.buffer,b.byteOffset,b.byteLength);
  const u16 = (v,p)=>v.getUint16(p,true), u32=(v,p)=>v.getUint32(p,true);
  const w16 = (v,p,n)=>v.setUint16(p,n,true), w32=(v,p,n)=>v.setUint32(p,n,true);
  const crcTable=Uint32Array.from({length:256},(_,i)=>{let c=i;for(let j=0;j<8;j++)c=(c&1)?0xedb88320^(c>>>1):c>>>1;return c;});
  function crc(b){let c=0xffffffff;for(const x of b)c=crcTable[(c^x)&255]^(c>>>8);return (c^0xffffffff)>>>0;}
  function fail(){throw Error("Arquivo XLSX inválido, protegido ou formato ZIP não compatível.");}
  async function open(buffer){
    const b=new Uint8Array(buffer),v=view(b);let end=-1;
    for(let p=b.length-22;p>=Math.max(0,b.length-65557);p--)if(u32(v,p)===sig.end&&p+22+u16(v,p+20)===b.length){end=p;break;}
    if(end<0||u16(v,end+4)||u16(v,end+6)||u16(v,end+8)!==u16(v,end+10))fail();
    const count=u16(v,end+10);let p=u32(v,end+16);if(count===65535||p===0xffffffff)fail();
    const entries=new Map();let total=0;
    for(let i=0;i<count;i++){
      if(p+46>b.length||u32(v,p)!==sig.central)fail();
      const flags=u16(v,p+8),method=u16(v,p+10),time=u16(v,p+12),date=u16(v,p+14),sum=u32(v,p+16),size=u32(v,p+20),raw=u32(v,p+24),n=u16(v,p+28),x=u16(v,p+30),c=u16(v,p+32),offset=u32(v,p+42);
      if(flags&1||![0,8].includes(method)||offset+30>b.length||u32(v,offset)!==sig.local||raw===0xffffffff||size===0xffffffff)fail();
      const name=dec.decode(b.subarray(p+46,p+46+n)),start=offset+30+u16(v,offset+26)+u16(v,offset+28);
      if(start+size>b.length||entries.has(name))fail();
      total+=raw;if(total>300*1024*1024)throw Error("Arquivo grande demais (limite descompactado de 300 MB).");
      entries.set(name,{name,method,time,date,sum,raw,data:b.subarray(start,start+size),attrs:u32(v,p+38)});
      p+=46+n+x+c;
    }
    return archive(entries);
  }
  function archive(entries){
    async function get(name){
      const e=entries.get(name);if(!e)throw Error("Parte ausente na planilha: "+name);
      let bytes=e.data;
      if(e.method===8){if(!window.DecompressionStream)throw Error("Use uma versão recente do Chrome, Edge ou Firefox.");bytes=new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).arrayBuffer());}
      if(bytes.length!==e.raw||crc(bytes)!==e.sum)fail();
      return dec.decode(bytes);
    }
    function set(name,text){const data=enc.encode(text),e=entries.get(name);if(!e)throw Error("Parte inexistente: "+name);Object.assign(e,{method:0,data,raw:data.length,sum:crc(data)});}
    function add(name,text){if(entries.has(name)||entries.size>=65534)throw Error("Não é possível adicionar a parte: "+name);const data=enc.encode(text);entries.set(name,{name,method:0,time:0,date:33,sum:crc(data),raw:data.length,data,attrs:0});}
    function finish(){
      let pos=0,centralSize=0;const parts=[],centrals=[];
      for(const e of entries.values()){
        const n=enc.encode(e.name),h=new Uint8Array(30+n.length),hv=view(h),c=new Uint8Array(46+n.length),cv=view(c);
        w32(hv,0,sig.local);w16(hv,4,20);w16(hv,6,0x800);w16(hv,8,e.method);w16(hv,10,e.time);w16(hv,12,e.date);w32(hv,14,e.sum);w32(hv,18,e.data.length);w32(hv,22,e.raw);w16(hv,26,n.length);h.set(n,30);
        w32(cv,0,sig.central);w16(cv,4,20);w16(cv,6,20);w16(cv,8,0x800);w16(cv,10,e.method);w16(cv,12,e.time);w16(cv,14,e.date);w32(cv,16,e.sum);w32(cv,20,e.data.length);w32(cv,24,e.raw);w16(cv,28,n.length);w32(cv,38,e.attrs);w32(cv,42,pos);c.set(n,46);
        parts.push(h,e.data);centrals.push(c);pos+=h.length+e.data.length;centralSize+=c.length;
      }
      const tail=new Uint8Array(22),tv=view(tail);w32(tv,0,sig.end);w16(tv,8,entries.size);w16(tv,10,entries.size);w32(tv,12,centralSize);w32(tv,16,pos);
      return new Blob([...parts,...centrals,tail],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
    }
    return {get,set,add,finish,has:n=>entries.has(n)};
  }
  return {open,create:()=>archive(new Map())};
})();
