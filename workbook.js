"use strict";

const Workbook = (() => {
  const enc=new TextEncoder(), dec=new TextDecoder();
  const xml=s=>String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g,"").replace(/[&<>"']/g,ch=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&apos;"})[ch]);
  const main="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const pkg="http://schemas.openxmlformats.org/package/2006/relationships";
  const decl='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const uid=()=>globalThis.crypto?.randomUUID?.()??Date.now().toString(36)+Math.random().toString(36).slice(2);
  const sheet=(name="Лист 1")=>({id:uid(),name,cells:{},rows:100,cols:26});
  function uniqueName(value,sheets) {
    const clean=String(value).replace(/[\\/\[\]*?:\x00-\x1f]/g," ").trim().replace(/^'+|'+$/g,"").trim()||"Лист";
    let name=clean.slice(0,31), n=2;
    while(sheets.some(s=>s.name.toLowerCase()===name.toLowerCase())) {
      const suffix=" ("+n++ +")";
      name=clean.slice(0,31-suffix.length)+suffix;
    }
    return name;
  }
  function blank(name="Новая книга") { const first=sheet();return {id:uid(),name,sheets:[first],active:first.id}; }
  function zip(files) {
    const parts=[], central=[]; let offset=0, size=0;
    for(const [path,value] of Object.entries(files)) {
      const name=enc.encode(path), bytes=enc.encode(decl+value);
      let crc=0xffffffff;
      for(const byte of bytes) {crc^=byte;for(let i=0;i<8;i++)crc=(crc>>>1)^((crc&1)?0xedb88320:0);}
      crc^=0xffffffff;
      const local=new Uint8Array(30+name.length), l=new DataView(local.buffer);
      l.setUint32(0,0x04034b50,true);l.setUint16(4,20,true);l.setUint32(14,crc,true);l.setUint32(18,bytes.length,true);l.setUint32(22,bytes.length,true);l.setUint16(26,name.length,true);local.set(name,30);
      const entry=new Uint8Array(46+name.length), e=new DataView(entry.buffer);
      e.setUint32(0,0x02014b50,true);e.setUint16(4,20,true);e.setUint16(6,20,true);e.setUint32(16,crc,true);e.setUint32(20,bytes.length,true);e.setUint32(24,bytes.length,true);e.setUint16(28,name.length,true);e.setUint32(42,offset,true);entry.set(name,46);
      parts.push(local,bytes);central.push(entry);offset+=local.length+bytes.length;size+=entry.length;
    }
    const end=new Uint8Array(22), v=new DataView(end.buffer);
    v.setUint32(0,0x06054b50,true);v.setUint16(8,central.length,true);v.setUint16(10,central.length,true);v.setUint32(12,size,true);v.setUint32(16,offset,true);
    return new Blob([...parts,...central,end],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  }
  async function unzip(file) {
    if(file.size>25000000)throw Error("Файл больше 25 МБ.");
    const buffer=await file.arrayBuffer(), v=new DataView(buffer);
    let end=v.byteLength-22;
    const floor=Math.max(0,end-65535);
    while(end>=floor && (v.getUint32(end,true)!==0x06054b50 || end+22+v.getUint16(end+20,true)!==v.byteLength))end--;
    if(end<floor)throw Error("Некорректный файл XLSX.");
    const count=v.getUint16(end+10,true), registry=new Map();
    let at=v.getUint32(end+16,true);
    for(let i=0;i<count;i++) {
      if(v.getUint32(at,true)!==0x02014b50)throw Error("Повреждён архив XLSX.");
      const len=v.getUint16(at+28,true), name=dec.decode(new Uint8Array(buffer,at+46,len));
      registry.set(name,{compression:v.getUint16(at+10,true),len:v.getUint32(at+20,true),size:v.getUint32(at+24,true),offset:v.getUint32(at+42,true)});
      at+=46+len+v.getUint16(at+30,true)+v.getUint16(at+32,true);
    }
    let total=0;
    return async path=>{
      const item=registry.get(path);
      if(!item)return null;
      const {compression,len,size,offset}=item;
      if(size>25000000 || (total+=size)>60000000)throw Error("Слишком большой объём данных в книге.");
      if(v.getUint32(offset,true)!==0x04034b50)throw Error("Повреждён архив XLSX.");
      const bytes=new Uint8Array(buffer,offset+30+v.getUint16(offset+26,true)+v.getUint16(offset+28,true),len);
      if(!compression)return dec.decode(bytes);
      if(compression!==8 || !globalThis.DecompressionStream)throw Error("Этот формат сжатия не поддерживается браузером.");
      const reader=new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
      let output="", received=0;
      const decoder=new TextDecoder();
      try {
        for(;;) {
          const {value,done}=await reader.read();
          if(done)break;
          if((received+=value.length)>size)throw Error("Некорректный размер данных XLSX.");
          output+=decoder.decode(value,{stream:true});
        }
      } finally {await reader.cancel();}
      return output+decoder.decode();
    };
  }
  function xlsx(book) {
    const formats={number:2,percent:10,money:164}, styleMap=new Map(), styleList=[];
    const color=s=>/^#[\da-f]{6}$/i.test(s??"")?"FF"+s.slice(1).toUpperCase():null;
    function style(cell) {
      const f=cell.f;
      if(!f || !Object.values(f).some(Boolean))return 0;
      const encoded=JSON.stringify(f);
      if(!styleMap.has(encoded)){styleList.push(f);styleMap.set(encoded,styleList.length);}
      return styleMap.get(encoded);
    }
    const files={}, get=Engine.evaluator(book);
    const localFunctions={СУММ:"SUM",СРЗНАЧ:"AVERAGE",МИН:"MIN",МАКС:"MAX",СЧЁТ:"COUNT",СЧЕТ:"COUNT",СЧЁТЗ:"COUNTA",СЧЕТЗ:"COUNTA",ЕСЛИ:"IF",ОКРУГЛ:"ROUND",СЕГОДНЯ:"TODAY",И:"AND",ИЛИ:"OR",НЕ:"NOT",ИСТИНА:"TRUE",ЛОЖЬ:"FALSE"};
    function serializeCell(address,o,s) {
      const raw=o.v??"", value=get(s,address), styleId=style(o), props=' r="'+address+'"'+(styleId?' s="'+styleId+'"':"");
      if(raw.startsWith("=")){
        const expr=raw.slice(1).replace(/"(?:""|[^"])*"|'(?:''|[^'])*'|;|[А-ЯЁ]+(?![\p{L}\d_.!])/giu,x=>x===";"?",":localFunctions[x.toUpperCase()]??x);
        const type=typeof value==="boolean"?' t="b"':typeof value==="string"?' t="str"':"";
        return '<c'+props+type+'><f>'+xml(expr)+'</f><v>'+xml(typeof value==="boolean"?Number(value):value)+'</v></c>';
      }
      if(raw==="" && !styleId)return "";
      if(typeof value==="number"&&Number.isFinite(value))return '<c'+props+'><v>'+value+'</v></c>';
      if(typeof value==="boolean")return '<c'+props+' t="b"><v>'+Number(value)+'</v></c>';
      return '<c'+props+' t="inlineStr"><is><t xml:space="preserve">'+xml(value)+'</t></is></c>';
    }
    book.sheets.forEach((s,i)=>{
      const rows=new Map();
      for(const [address,o] of Object.entries(s.cells)){
        const pos=Engine.position(address);
        const fragment=pos && serializeCell(address,o,s);
        if(!fragment)continue;
        if(!rows.has(pos[0]))rows.set(pos[0],[]);
        rows.get(pos[0]).push([pos[1],fragment]);
      }
      const content=[...rows].sort((a,b)=>a[0]-b[0]).map(([r,list])=>'<row r="'+(r+1)+'">'+list.sort((a,b)=>a[0]-b[0]).map(x=>x[1]).join("")+'</row>').join("");
      files['xl/worksheets/sheet'+(i+1)+'.xml']='<worksheet xmlns="'+main+'"><sheetData>'+content+'</sheetData></worksheet>';
    });
    const fonts=styleList.map(f=>'<font>'+(f.bold?'<b/>':'')+(f.italic?'<i/>':'')+(f.underline?'<u/>':'')+'<sz val="'+(Number(f.size)||13)+'"/>'+(color(f.ink)?'<color rgb="'+color(f.ink)+'"/>':'')+'<name val="Calibri"/></font>');
    const fills=styleList.map(f=>color(f.fill)?'<fill><patternFill patternType="solid"><fgColor rgb="'+color(f.fill)+'"/><bgColor indexed="64"/></patternFill></fill>':'<fill><patternFill patternType="none"/></fill>');
    const xfs=styleList.map((f,i)=>'<xf numFmtId="'+(formats[f.num]||0)+'" fontId="'+(i+1)+'" fillId="'+(color(f.fill)?i+2:0)+'" borderId="0" xfId="0" applyFont="1" applyFill="1" applyNumberFormat="1"'+(["left","center","right"].includes(f.align)?' applyAlignment="1"><alignment horizontal="'+f.align+'"/></xf>':'/>'));
    const baseXf='<xf numFmtId="0" fontId="0" fillId="0" borderId="0"';
    files['xl/styles.xml']='<styleSheet xmlns="'+main+'"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00 &quot;₽&quot;"/></numFmts><fonts count="'+(fonts.length+1)+'"><font><sz val="13"/><name val="Calibri"/></font>'+fonts.join("")+'</fonts><fills count="'+(fills.length+2)+'"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'+fills.join("")+'</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1">'+baseXf+'/></cellStyleXfs><cellXfs count="'+(xfs.length+1)+'">'+baseXf+' xfId="0"/>'+xfs.join("")+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    const views='<bookViews><workbookView activeTab="'+Math.max(0,book.sheets.findIndex(s=>s.id===book.active))+'"/></bookViews>';
    files['xl/workbook.xml']='<workbook xmlns="'+main+'" xmlns:r="'+rel+'">'+views+'<sheets>'+book.sheets.map((s,i)=>'<sheet name="'+xml(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join("")+'</sheets><calcPr calcMode="auto" fullCalcOnLoad="1"/></workbook>';
    files['xl/_rels/workbook.xml.rels']='<Relationships xmlns="'+pkg+'">'+book.sheets.map((_,i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+rel+'/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join("")+'<Relationship Id="rIdStyles" Type="'+rel+'/styles" Target="styles.xml"/></Relationships>';
    files['_rels/.rels']='<Relationships xmlns="'+pkg+'"><Relationship Id="rId1" Type="'+rel+'/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    const ct='application/vnd.openxmlformats-officedocument.spreadsheetml.';
    files['[Content_Types].xml']='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="'+ct+'sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="'+ct+'styles+xml"/>'+book.sheets.map((_,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="'+ct+'worksheet+xml"/>').join("")+'</Types>';
    return zip(files);
  }
  const parse=text=>{
    if(!text)return null;
    const document=new DOMParser().parseFromString(text,"application/xml");
    if(document.querySelector("parsererror"))throw Error("Не удалось прочитать структуру XLSX.");
    return document;
  };
  const tags=(doc,tag)=>doc ? [...doc.getElementsByTagNameNS("*",tag)] : [];
  const child=(node,tag)=>node ? [...node.children].find(n=>n.localName===tag) : undefined;
  const text=(node,tag)=>tags(node,tag).map(n=>n.textContent).join("");
  async function fromXlsx(file) {
    const read=await unzip(file), doc=parse(await read("xl/workbook.xml")), links=parse(await read("xl/_rels/workbook.xml.rels"));
    const paths=new Map(tags(links,"Relationship").map(n=>[n.getAttribute("Id"),n.getAttribute("Target")]));
    const shared=tags(parse(await read("xl/sharedStrings.xml")),"si").map(n=>text(n,"t"));
    const styles=parse(await read("xl/styles.xml"));
    const fonts=tags(child(styles?.documentElement,"fonts"),"font");
    const fills=tags(child(styles?.documentElement,"fills"),"fill");
    const custom=new Map(tags(styles,"numFmt").map(n=>[Number(n.getAttribute("numFmtId")),n.getAttribute("formatCode")]));
    const styleList=tags(child(styles?.documentElement,"cellXfs"),"xf").map((n)=>{
      const f={}, num=Number(n.getAttribute("numFmtId"));
      const font=fonts[Number(n.getAttribute("fontId"))], fill=fills[Number(n.getAttribute("fillId"))];
      const rgba=(node,tag)=> {const c=tags(node,tag)[0]?.getAttribute("rgb");return /^[\da-f]{8}$/i.test(c??"")?"#"+c.slice(2):null;};
      for(const [property,tag] of Object.entries({bold:"b",italic:"i",underline:"u"}))if(child(font,tag)&&child(font,tag).getAttribute("val")!=="0")f[property]=true;
      const size=Number(child(font,"sz")?.getAttribute("val"));
      if(size>=8 && size<=72)f.size=size;
      const ink=rgba(font,"color"), background=rgba(fill,"fgColor"), align=child(n,"alignment")?.getAttribute("horizontal");
      if(ink)f.ink=ink;
      if(background)f.fill=background;
      if(["left","center","right"].includes(align))f.align=align;
      if([9,10].includes(num)||custom.get(num)?.includes("%"))f.num="percent";
      else if(custom.get(num)?.includes("₽"))f.num="money";
      else if([1,2,3,4].includes(num))f.num="number";
      return f;
    });
    const book=blank(file.name.replace(/\.xls[xm]$/i,""));
    book.sheets=[];
    const sourceSheets=tags(doc,"sheet");
    if(sourceSheets.length>50)throw Error("Поддерживается до 50 листов в книге.");
    for(const n of sourceSheets) {
      const path=paths.get(n.getAttributeNS(rel,"id")??n.getAttribute("r:id"));
      if(!path)continue;
      const source=parse(await read(new URL(path,"https://workbook.invalid/xl/").pathname.slice(1)));
      if(!source)continue;
      const s=sheet(uniqueName(n.getAttribute("name")??"Лист",book.sheets));
      const sharedFormulas=new Map();
      const sourceCells=tags(source,"c");
      for(const node of sourceCells){
        const address=node.getAttribute("r"), f=child(node,"f");
        if(f?.getAttribute("t")==="shared"&&f.textContent&&Engine.position(address??""))sharedFormulas.set(f.getAttribute("si"),[address,f.textContent]);
      }
      for(const node of sourceCells) {
        const address=node.getAttribute("r")?.toUpperCase(), pos=Engine.position(address??"");
        if(!pos)continue;
        if(pos[0]>=1000||pos[1]>=100)throw Error("Поддерживается до 1 000 строк и 100 столбцов на лист.");
        const f=child(node,"f"), value=text(node,"v"), type=node.getAttribute("t");
        let v=value;
        if(f?.textContent)v="="+f.textContent;
        else if(f?.getAttribute("t")==="shared"&&sharedFormulas.has(f.getAttribute("si"))){
          const [original,expr]=sharedFormulas.get(f.getAttribute("si")), [r,c]=Engine.position(original);
          v=Engine.shiftFormula("="+expr,pos[0]-r,pos[1]-c);
        } else if(type==="s"||type==="inlineStr"||type==="str") {
          v=type==="s"?shared[Number(value)]??"":type==="inlineStr"?text(node,"t"):value;
          if(v&&(typeof Engine.literal(v)!=="string"||/^['=]/.test(v)))v="'"+v;
        } else if(type==="b")v=value==="1"?"TRUE":"FALSE";
        const selectedStyle=Number(node.getAttribute("s")), format=selectedStyle?styleList[selectedStyle]:null;
        if(v||format)s.cells[address]={v,...(format?{f:format}:{})};
        s.rows=Math.max(s.rows,pos[0]+1);s.cols=Math.max(s.cols,pos[1]+1);
      }
      book.sheets.push(s);
    }
    if(!book.sheets.length)throw Error("В книге нет доступных листов.");
    book.active=(book.sheets[Number(tags(doc,"workbookView")[0]?.getAttribute("activeTab"))]??book.sheets[0]).id;
    return book;
  }
  return {uid,sheet,blank,uniqueName,xlsx,fromXlsx};
})();
