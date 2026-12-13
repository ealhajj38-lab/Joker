/* Joker offline XLSX reader - local, no network dependency. Supports .xlsx files. */
(function(g){
  'use strict';
  const decoder=new TextDecoder('utf-8');
  function u16(v,p){return v.getUint16(p,true)}
  function u32(v,p){return v.getUint32(p,true)}
  async function inflateRaw(bytes){
    if(typeof DecompressionStream==='undefined') throw new Error('هذا المتصفح لا يدعم فك ضغط Excel. حدّث Chrome ثم حاول مجدداً.');
    const stream=new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  async function unzip(buffer){
    const bytes=new Uint8Array(buffer), view=new DataView(buffer); let eocd=-1;
    for(let p=Math.max(0,bytes.length-65557);p<=bytes.length-22;p++) if(u32(view,p)===0x06054b50)eocd=p;
    if(eocd<0)throw new Error('ملف Excel غير صالح أو تالف.');
    const count=u16(view,eocd+10), cdSize=u32(view,eocd+12); let p=u32(view,eocd+16); const files=new Map();
    const end=p+cdSize;
    while(p<end&&p+46<=bytes.length){
      if(u32(view,p)!==0x02014b50)break;
      const method=u16(view,p+10),csize=u32(view,p+20),nlen=u16(view,p+28),elen=u16(view,p+30),clen=u16(view,p+32),lo=u32(view,p+42);
      const name=decoder.decode(bytes.slice(p+46,p+46+nlen));
      if(u32(view,lo)!==0x04034b50)throw new Error('تعذر قراءة أحد أجزاء ملف Excel.');
      const lnl=u16(view,lo+26),lel=u16(view,lo+28),start=lo+30+lnl+lel,compressed=bytes.slice(start,start+csize);
      let content;if(method===0)content=compressed;else if(method===8)content=await inflateRaw(compressed);else throw new Error('نوع ضغط Excel غير مدعوم.');
      files.set(name,content);p+=46+nlen+elen+clen;
    }
    return files;
  }
  function xml(files,path){const b=files.get(path);if(!b) return null;return new DOMParser().parseFromString(decoder.decode(b),'application/xml');}
  function textOf(node){return Array.from(node.getElementsByTagName('t')).map(x=>x.textContent||'').join('');}
  function colIndex(ref){const m=/^([A-Z]+)/i.exec(ref||'');if(!m)return 0;let n=0;for(const c of m[1].toUpperCase())n=n*26+c.charCodeAt(0)-64;return n-1;}
  async function read(input){
    const buffer=input instanceof ArrayBuffer?input:input.buffer.slice(input.byteOffset,input.byteOffset+input.byteLength);
    const files=await unzip(buffer);const wb=xml(files,'xl/workbook.xml');if(!wb)throw new Error('لم يتم العثور على بيانات المصنف.');
    const sheetNode=wb.getElementsByTagName('sheet')[0];if(!sheetNode)throw new Error('ملف Excel لا يحتوي على ورقة عمل.');
    const relId=sheetNode.getAttribute('r:id');const rels=xml(files,'xl/_rels/workbook.xml.rels');let target='worksheets/sheet1.xml';
    if(rels){for(const r of Array.from(rels.getElementsByTagName('Relationship'))){if(r.getAttribute('Id')===relId){target=r.getAttribute('Target');break;}}}
    target=target.replace(/^\//,'');if(!target.startsWith('xl/'))target='xl/'+target;
    const sheet=xml(files,target);if(!sheet)throw new Error('تعذر فتح ورقة العمل الأولى.');
    const ssDoc=xml(files,'xl/sharedStrings.xml');const shared=ssDoc?Array.from(ssDoc.getElementsByTagName('si')).map(textOf):[];
    const rows=[];
    for(const rowNode of Array.from(sheet.getElementsByTagName('row'))){const row=[];for(const cell of Array.from(rowNode.getElementsByTagName('c'))){const idx=colIndex(cell.getAttribute('r'));const type=cell.getAttribute('t');const v=cell.getElementsByTagName('v')[0];let value='';
      if(type==='inlineStr'){const is=cell.getElementsByTagName('is')[0];value=is?textOf(is):'';}
      else if(v){const raw=v.textContent||'';if(type==='s')value=shared[Number(raw)]??'';else if(type==='b')value=raw==='1';else value=raw;}
      row[idx]=value;
    }rows.push(row.map(x=>x===undefined?'':x));}
    return {SheetNames:[sheetNode.getAttribute('name')||'Sheet1'],Sheets:{[sheetNode.getAttribute('name')||'Sheet1']:{__rows:rows}}};
  }
  g.XLSX={version:'joker-xlsx-lite-1.0',read,utils:{sheet_to_json(sheet,opts){const rows=sheet.__rows||[];if(opts&&opts.header===1)return rows;return rows;}}};
})(window);
