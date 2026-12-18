"use strict";

const $=id=>document.getElementById(id);
const {key,position,range,cells}=Engine;
const grid=$("grid"), table=$("table"), popup=$("popup"), modal=$("modal");
const storageKey="beyond-core-sheets-v1", rowLimit=1000, colLimit=100;
let library, book, active={r:0,c:0}, anchor={r:0,c:0}, history=[], future=[], viewRows=0, viewCols=0;
let computed, editor, drag, toastTimer, lastPaste, filter="";
let rendered=new Map(), headers=[], rowHeaders=[];
const touchLayout=matchMedia("(max-width:760px), (pointer:coarse) and (max-width:950px)");
let touchPointer=false, touchRange=false, installPrompt, formulaTarget="formula";
function setTouchRange(enabled){
  touchRange=enabled;
  $("mobileRange").setAttribute("aria-pressed",String(enabled));
}

try {library=JSON.parse(localStorage.getItem(storageKey));} catch {}
if(!Array.isArray(library?.books)) {
  const first=Workbook.blank();
  library={books:[first],active:first.id,theme:"light"};
}
book=library.books.find(b=>b.id===library.active)??library.books[0]??Workbook.blank();
function sheet(){return book.sheets.find(s=>s.id===book.active)??book.sheets[0];}
function save() {
  try {
    localStorage.setItem(storageKey,JSON.stringify(library));
    $("saveState").textContent="Сохранено в браузере";
    return true;
  } catch {
    $("saveState").textContent="Сохранение недоступно";
    return false;
  }
}
function message(text) {
  $("toast").textContent=text;$("toast").hidden=false;
  clearTimeout(toastTimer);toastTimer=setTimeout(()=>$("toast").hidden=true,3300);
}
function removePopup(){
  popup.hidden=true;
  $("mobileMenu").setAttribute("aria-expanded","false");
}
function snapshot(){return JSON.stringify(book);}
function change(task,{rebuild=false}={}) {
  const before=snapshot(); task();
  if(before!==snapshot()){
    history.push(before);if(history.length>40)history.shift();future=[];
    book.updatedAt=Date.now();save(); refresh(rebuild);
  }
}
function restore(stack,other) {
  if(!stack.length)return;
  other.push(snapshot());
  const restored=JSON.parse(stack.pop());
  library.books[library.books.findIndex(b=>b.id===book.id)]=restored;
  book=restored;book.updatedAt=Date.now();
  $("title").value=book.name;
  selectSafe(); save();refresh(true);
}
function selectSafe(){
  active={r:Math.min(active.r,sheet().rows-1),c:Math.min(active.c,sheet().cols-1)};
  anchor={...active};
}
function openBook(next,{navigate=true}={}) {
  closeEditor(true);setTouchRange(false);book=next;
  showEditor();
  if(navigate){routeTo(book.id);book.openedAt=Date.now();}
  library.active=book.id;history=[];future=[];filter="";active={r:0,c:0};anchor={...active};
  $("title").value=book.name;grid.scrollTo(0,0);if(navigate)save();else renderAccountStatus();refresh(true);
}
function setSheet(id){
  closeEditor(true);
  if(book.active!==id){
    setTouchRange(false);book.active=id;filter="";active={r:0,c:0};anchor={...active};grid.scrollTo(0,0);save();refresh(true);
  }
}
function box(){return [Math.min(anchor.r,active.r),Math.min(anchor.c,active.c),Math.max(anchor.r,active.r),Math.max(anchor.c,active.c)];}
function label(){
  const [r,c,b,d]=box();
  return key(r,c)+(r===b&&c===d?"":":"+key(b,d));
}
function choose(r,c,{extend=false,scroll=false,focus=false}={}){
  active={r:Math.max(0,Math.min(sheet().rows-1,r)),c:Math.max(0,Math.min(sheet().cols-1,c))};
  if(!extend)anchor={...active};
  selection();
  if(scroll)showCell(rendered.get(key(active.r,active.c)));
  if(focus)grid.focus({preventScroll:true});
}
function showCell(td) {
  if(!td)return;
  const rect=td.getBoundingClientRect(), wrap=grid.getBoundingClientRect(), h=headers[0]?.offsetHeight??29, w=rowHeaders[0]?.offsetWidth??44;
  if(rect.left<wrap.left+w)grid.scrollLeft-=wrap.left+w-rect.left;
  else if(rect.right>wrap.left+grid.clientWidth)grid.scrollLeft+=rect.right-wrap.left-grid.clientWidth;
  if(rect.top<wrap.top+h)grid.scrollTop-=wrap.top+h-rect.top;
  else if(rect.bottom>wrap.top+grid.clientHeight)grid.scrollTop+=rect.bottom-wrap.top-grid.clientHeight;
}
function build(){
  rendered=new Map(); headers=[];rowHeaders=[];
  const s=sheet();viewRows=s.rows;viewCols=s.cols;
  const head=document.createElement("thead"), hr=head.insertRow(), corner=document.createElement("th");
  corner.className="corner";corner.dataset.all="";corner.setAttribute("aria-label","Выбрать весь лист");hr.append(corner);
  for(let c=0;c<s.cols;c++){
    const th=document.createElement("th");
    th.className="col";th.scope="col";th.textContent=Engine.col(c);th.dataset.col=c;
    if(s.widths?.[c])th.style.setProperty("--col",s.widths[c]+"px");
    hr.append(th);headers.push(th);
  }
  const body=document.createElement("tbody"), haystack=filter.toLowerCase();
  for(let r=0;r<s.rows;r++){
    const tr=body.insertRow(), th=document.createElement("th");
    th.className="num";th.scope="row";th.textContent=r+1;th.dataset.row=r;tr.append(th);rowHeaders.push(th);
    let matches=!haystack||r===0;
    for(let c=0;c<s.cols;c++){
      const address=key(r,c),td=tr.insertCell();td.dataset.address=address;rendered.set(address,td);
      if(s.widths?.[c])td.style.setProperty("--col",s.widths[c]+"px");
      if(!matches&&String(computed(s,address)).toLowerCase().includes(haystack))matches=true;
    }
    tr.hidden=!matches;
  }
  table.replaceChildren(head,body);
}
const standard=new Intl.NumberFormat("ru-RU",{maximumSignificantDigits:13});
const numbers=new Intl.NumberFormat("ru-RU",{maximumFractionDigits:2,minimumFractionDigits:2});
const percent=new Intl.NumberFormat("ru-RU",{style:"percent",maximumFractionDigits:2});
const money=new Intl.NumberFormat("ru-RU",{style:"currency",currency:"RUB",maximumFractionDigits:2,minimumFractionDigits:0});
function display(value,format){
  if(typeof value==="number")return ({number:numbers,money,percent})[format]?.format(value)??standard.format(value);
  if(typeof value==="boolean")return value?"ИСТИНА":"ЛОЖЬ";
  return String(value??"");
}
function refresh(rebuild=false){
  const s=sheet();computed=Engine.evaluator(book);
  if(rebuild||filter||viewRows!==s.rows||viewCols!==s.cols)build();
  for(const [address,td] of rendered){
    if(editor?.td===td)continue;
    const item=s.cells[address], f=item?.f??{}, value=item?.v?computed(s,address):"";
    td.textContent=display(value,f.num||((item?.v??"").endsWith("%")&&!item.v.startsWith("=")?"percent":""));
    if(item?.v)td.title=td.textContent;else td.removeAttribute("title");
    td.classList.toggle("numeric",typeof value==="number");
    td.classList.toggle("error",item?.v?.startsWith("=")&&typeof value==="string"&&value.startsWith("#")||false);
    Object.assign(td.style,{fontWeight:f.bold?"700":"",fontStyle:f.italic?"italic":"",textDecoration:f.underline?"underline":"",fontSize:f.size?f.size+"px":"",backgroundColor:f.fill||"",color:f.ink||"",textAlign:f.align||""});
  }
  $("tabs").replaceChildren(...book.sheets.map(s=>{
    const button=document.createElement("button");
    button.className="tab"+(s.id===sheet().id?" active-tab":"");button.textContent=s.name;button.title="Открыть лист · двойное нажатие для переименования";
    button.onclick=()=>setSheet(s.id);button.ondblclick=()=>renameSheet(s);
    button.oncontextmenu=e=>{e.preventDefault();menu(e.clientX,e.clientY,sheetOptions(s));};
    return button;
  }));
  document.querySelector('[data-act="undo"]').disabled=!history.length;
  $("mobileUndo").disabled=!history.length;
  $("mobileSheetName").textContent=s.name;
  document.querySelector('[data-act="redo"]').disabled=!future.length;
  selection();
}
let marked=[];
function selection(){
  for(const node of marked)node.classList.remove("selected","active","highlight");
  marked=[];
  const [r,c,b,d]=box(), s=sheet(), address=key(active.r,active.c), item=s.cells[address];
  for(let col=c;col<=d;col++){headers[col]?.classList.add("highlight");if(headers[col])marked.push(headers[col]);}
  for(let row=r;row<=b;row++){rowHeaders[row]?.classList.add("highlight");if(rowHeaders[row])marked.push(rowHeaders[row]);}
  const nums=[];let count=0;
  for(const addr of cells([r,c,b,d])){
    const td=rendered.get(addr);
    if(td){td.classList.add("selected");if(addr===address)td.classList.add("active");marked.push(td);}
    if(s.cells[addr]?.v){count++;const value=computed(s,addr);if(typeof value==="number")nums.push(value);}
  }
  $("address").value=label();$("formula").value=item?.v??"";
  const f=item?.f??{};
  $("numberFormat").value=f.num??"";$("size").value=String(f.size??13);
  $("align").value=f.align??"";
  $("ink").value=/^#[\da-f]{6}$/i.test(f.ink??"")?f.ink:"#462990";
  $("fill").value=/^#[\da-f]{6}$/i.test(f.fill??"")?f.fill:"#eee5ff";
  for(const property of ["bold","italic","underline"])document.querySelector('[data-act="'+property+'"]').setAttribute("aria-pressed",String(Boolean(f[property])));
  $("stats").textContent=count>1?(nums.length?"Сумма "+standard.format(nums.reduce((a,b)=>a+b,0))+" · ":"")+"Заполнено "+count:filter?"Фильтр включён":"";
}
function write(s,address,v){
  if(v===""&&!s.cells[address]?.f){delete s.cells[address];return;}
  s.cells[address]={...s.cells[address],v:String(v)};
}
function closeEditor(commit){
  if(!editor)return;
  const current=editor;editor=null;
  current.input.remove();current.td.classList.remove("editing");
  if(commit)change(()=>write(current.sheet,current.address,current.input.value));
}
function startEditor(value,fromTap=false){
  if(editor)return;
  const address=key(active.r,active.c), td=rendered.get(address);
  if(!td)return;
  if(fromTap && touchLayout.matches){$("formula").focus();return;}
  const input=document.createElement("input");input.className="cell-editor";input.setAttribute("aria-label","Изменить "+address);
  input.value=value??sheet().cells[address]?.v??"";
  td.append(input);td.classList.add("editing");editor={input,td,address,sheet:sheet()};
  input.focus();input.setSelectionRange(input.value.length,input.value.length);
  input.onblur=()=>closeEditor(true);
  input.onkeydown=e=>{
    if(e.key==="Escape"){e.preventDefault();closeEditor(false);grid.focus({preventScroll:true});}
    if(e.key==="Enter"||e.key==="Tab"){
      e.preventDefault();closeEditor(true);
      choose(active.r+(e.key==="Enter"?(e.shiftKey?-1:1):0),active.c+(e.key==="Tab"?(e.shiftKey?-1:1):0),{scroll:true,focus:true});
    }
  };
}
function go(address){
  const match=address.trim().split(":");
  const a=position(match[0]??""),b=position(match[1]??match[0]??"");
  if(match.length>2||!a||!b||[a,b].some(([r,c])=>r>=rowLimit||c>=colLimit)){message("Введите адрес, например B3 или A1:D8.");return;}
  const s=sheet(), rows=Math.max(s.rows,a[0]+1,b[0]+1), cols=Math.max(s.cols,a[1]+1,b[1]+1);
  if(rows!==s.rows||cols!==s.cols)change(()=>{s.rows=rows;s.cols=cols;});
  choose(...a);choose(...b,{extend:true,scroll:true,focus:true});
}
$("title").onchange=()=>{
  const name=$("title").value.trim()||"Новая книга";
  change(()=>{book.name=name;});$("title").value=name;
};
$("title").onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();$("title").blur();grid.focus();}};
$("formulaBar").onsubmit=e=>{
  e.preventDefault();
  if(formulaTarget==="address"){go($("address").value);return;}
  const value=$("formula").value;
  change(()=>write(sheet(),key(active.r,active.c),value));grid.focus({preventScroll:true});
};
$("address").onfocus=()=>{formulaTarget="address";$("address").select();};
$("formula").onfocus=()=>{formulaTarget="formula";};
$("formula").onkeydown=e=>{if(e.key==="Escape"){e.preventDefault();selection();grid.focus({preventScroll:true});}};
grid.onpointerdown=e=>{
  if(e.target.closest("input")||e.button!==0)return;
  const target=e.target.closest("td,th");if(!target)return;
  touchPointer=e.pointerType==="touch";
  if(touchPointer)return;
  selectGridTarget(target,e.shiftKey);
  if(target.dataset.address){e.preventDefault();drag=true;}
};
grid.onclick=e=>{
  if(!touchPointer||e.target.closest("input"))return;
  touchPointer=false;
  const target=e.target.closest("td,th");
  if(target)selectGridTarget(target,false);
};
function selectGridTarget(target,extend){
  closeEditor(true);grid.focus({preventScroll:true});formulaTarget="formula";
  if(target.dataset.address){
    choose(...position(target.dataset.address),{extend:extend||touchRange});
    if(touchRange)setTouchRange(false);
  } else if(target.dataset.col!==undefined){choose(0,Number(target.dataset.col));choose(sheet().rows-1,Number(target.dataset.col),{extend:true});}
  else if(target.dataset.row!==undefined){choose(Number(target.dataset.row),0);choose(Number(target.dataset.row),sheet().cols-1,{extend:true});}
  else if(target.dataset.all!==undefined){choose(0,0);choose(sheet().rows-1,sheet().cols-1,{extend:true});}
};
grid.onpointermove=e=>{const target=e.target.closest("td");if(drag&&target?.dataset.address)choose(...position(target.dataset.address),{extend:true});};
window.addEventListener("pointerup",()=>drag=false);
window.addEventListener("pointercancel",()=>drag=false);
grid.ondblclick=e=>{if(e.target.closest("td"))startEditor(undefined,true);};
grid.oncontextmenu=e=>{
  if(!e.target.closest("td"))return;
  e.preventDefault();
  if(!e.target.closest("td").classList.contains("selected"))choose(...position(e.target.closest("td").dataset.address));
  menu(e.clientX,e.clientY,[["Редактировать","editCell"],["Копировать","copy"],["Вырезать","cut"],["Очистить значения","clear"],["Диаграмма по выделению","chart"]]);
};
function move(r,c){choose(r,c,{scroll:true,focus:true});}
grid.onkeydown=e=>{
  if(e.target!==grid)return;
  const cmd=e.ctrlKey||e.metaKey,k=e.key.toLowerCase();
  if(cmd) {
    const command={z:e.shiftKey?"redo":"undo",y:"redo",b:"bold",i:"italic",u:"underline",f:"search",d:"fillDown",r:"fillRight"}[k];
    if(command){e.preventDefault();act(command);return;}
    if(k==="a"){e.preventDefault();choose(0,0);choose(sheet().rows-1,sheet().cols-1,{extend:true});}
    return;
  }
  const directions={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]};
  if(directions[e.key]){
    const [dr,dc]=directions[e.key];e.preventDefault();
    let r=active.r+dr,c=active.c+dc;
    while(filter&&dr&&rowHeaders[r]?.parentElement.hidden)r+=dr;
    if(r>=0&&r<sheet().rows)choose(r,c,{extend:e.shiftKey,scroll:true});
  } else if(e.key==="Enter"||e.key==="Tab"){
    e.preventDefault();move(active.r+(e.key==="Enter"?(e.shiftKey?-1:1):0),active.c+(e.key==="Tab"?(e.shiftKey?-1:1):0));
  } else if(e.key==="Delete"||e.key==="Backspace"){e.preventDefault();act("clear");}
  else if(e.key==="F2"){e.preventDefault();startEditor();}
  else if(e.key.length===1&&!e.altKey&&!e.isComposing){e.preventDefault();startEditor(e.key);}
};
function quote(value,sep){const s=String(value??"");return s.includes(sep)||/["\r\n]/.test(s)?'"'+s.replaceAll('"','""')+'"':s;}
function clip(){
  const [r,c,b,d]=box(),rows=[],s=sheet();
  for(let i=r;i<=b;i++){
    const row=[];
    for(let j=c;j<=d;j++)row.push(s.cells[key(i,j)]??{v:""});
    rows.push(row);
  }
  return {r,c,rows:structuredClone(rows),text:rows.map(row=>row.map(o=>quote(o.v,"\t")).join("\t")).join("\n")};
}
function paste(matrix,copied){
  const s=sheet(),r=active.r,c=active.c;
  if(r+matrix.length>rowLimit||matrix.some(row=>c+row.length>colLimit)){message("Вставка выходит за пределы листа.");return;}
  change(()=>{
    matrix.forEach((row,i)=>row.forEach((item,j)=>{
      const address=key(r+i,c+j);
      if(copied){
        if(!item.v&&!item.f)delete s.cells[address];
        else s.cells[address]={...item,v:copied.cut?item.v:Engine.shiftFormula(item.v,r-copied.r,c-copied.c)};
      }else write(s,address,item);
    }));
    s.rows=Math.max(s.rows,r+matrix.length);s.cols=Math.max(s.cols,...matrix.map(row=>c+row.length));
  });
}
grid.addEventListener("copy",e=>{
  if(e.target!==grid||!e.clipboardData)return;
  lastPaste=clip();e.clipboardData.setData("text/plain",lastPaste.text);e.preventDefault();
});
grid.addEventListener("cut",e=>{
  if(e.target!==grid||!e.clipboardData)return;
  lastPaste={...clip(),cut:true};e.clipboardData.setData("text/plain",lastPaste.text);e.preventDefault();act("clearAll");
});
grid.addEventListener("paste",e=>{
  if(e.target!==grid||!e.clipboardData)return;
  e.preventDefault();const text=e.clipboardData.getData("text/plain");
  if(text===lastPaste?.text){paste(lastPaste.rows,lastPaste);if(lastPaste.cut)lastPaste=null;}
  else paste(Engine.parseDelimited(text,"\t"));
});
async function clipboard(action){
  try{
    if(action==="paste"){const text=await navigator.clipboard.readText(); if(text===lastPaste?.text){paste(lastPaste.rows,lastPaste);if(lastPaste.cut)lastPaste=null;}else paste(Engine.parseDelimited(text,"\t"));return;}
    const current={...clip(),cut:action==="cut"};
    await navigator.clipboard.writeText(current.text);lastPaste=current;
    if(current.cut)act("clearAll");message(current.cut?"Вырезано":"Скопировано");
  }catch{message("Используйте системное меню вставки или Ctrl/⌘ + C, X, V.");}
}
function setFormat(prop,value){
  const s=sheet();
  change(()=>{for(const address of cells(box())){
    const item=s.cells[address]??{v:""};
    const f={...item.f};
    if(value)f[prop]=value;else delete f[prop];
    if(!item.v&&!Object.keys(f).length)delete s.cells[address];
    else s.cells[address]={v:item.v,f};
  }});
}
for(const [id,prop] of Object.entries({numberFormat:"num",size:"size",align:"align",ink:"ink",fill:"fill"})){
  $(id).onchange=e=>setFormat(prop,id==="size"?Number(e.target.value):e.target.value);
}
function fillDirection(down){
  const [r,c,b,d]=box(), s=sheet();
  change(()=>{for(let i=r;i<=b;i++)for(let j=c;j<=d;j++){
    if(down?i===r:j===c)continue;
    const source=s.cells[key(down?r:i,down?j:c)], target=key(i,j);
    if(source)s.cells[target]={...structuredClone(source),v:Engine.shiftFormula(source.v,down?i-r:0,down?0:j-c)};
    else delete s.cells[target];
  }});
}
function readdressFormula(raw,mapper,sourceSheet,targetSheet) {
  if(!raw?.startsWith("="))return raw;
  const regex=/"(?:""|[^"])*"|(?<![\p{L}\d_])(?:(('(?:''|[^'])*'|[\p{L}_][\p{L}\d_.]*)!))?(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)(?![\p{L}\d_.]|\s*[!(])/gu;
  return raw.replace(regex,(match,prefix,qualifier,absC,col,absR,row)=>{
    if(!col)return match;
    const name=qualifier?.startsWith("'")?qualifier.slice(1,-1).replaceAll("''","'"):qualifier;
    if((name??sourceSheet).toLowerCase()!==targetSheet.toLowerCase())return match;
    const pos=position(col+row), next=pos&&mapper(...pos);
    return next?(prefix??"")+absC+Engine.col(next[1])+absR+(next[0]+1):"#REF!";
  });
}
function structural(axis,deleting){
  const s=sheet(), row=axis==="row", dimension=row?"rows":"cols", max=row?rowLimit:colLimit, index=row?active.r:active.c;
  if(!deleting&&s[dimension]>=max){message("Достигнут предел размера листа.");return;}
  if(deleting&&s[dimension]<=1){message("В листе должна остаться хотя бы одна строка и один столбец.");return;}
  const mapper=(r,c)=>{
    const at=row?r:c;
    if(deleting&&at===index)return null;
    const next=at>=index?at+(deleting?-1:1):at;
    return row?[next,c]:[r,next];
  };
  change(()=>{
    const next={};
    for(const [address,item] of Object.entries(s.cells)){const mapped=mapper(...position(address));if(mapped)next[key(...mapped)]=item;}
    s.cells=next;s[dimension]+=deleting?-1:1;
    if(!row&&s.widths){
      const widths={};
      for(const [column,width] of Object.entries(s.widths)){
        const mapped=mapper(0,Number(column));
        if(mapped)widths[mapped[1]]=width;
      }
      s.widths=widths;
    }
    for(const tab of book.sheets)for(const item of Object.values(tab.cells))item.v=readdressFormula(item.v,mapper,tab.name,s.name);
    selectSafe();
  },{rebuild:true});
}
function sort(descending){
  const [r,c,b,d]=box(),s=sheet();
  let endRow=b,endCol=d;
  if(r===b && c===d){
    const populated=Object.keys(s.cells).filter(a=>s.cells[a].v).map(position);
    endRow=Math.max(r,...populated.map(p=>p[0]));endCol=Math.max(c,...populated.map(p=>p[1]));
  }
  if(endRow<=r){message("Выделите несколько строк для сортировки.");return;}
  const collator=new Intl.Collator("ru",{numeric:true,sensitivity:"base"}), rows=[];
  for(let i=r;i<=endRow;i++){
    const items=[];
    for(let j=c;j<=endCol;j++)items.push(s.cells[key(i,j)]);
    rows.push({row:i,items,value:computed(s,key(i,c))});
  }
  rows.sort((a,b)=>{
    if(a.value===""||b.value==="")return Number(a.value==="")-Number(b.value==="");
    const cmp=typeof a.value==="number"&&typeof b.value==="number"?a.value-b.value:collator.compare(String(a.value),String(b.value));
    return descending?-cmp:cmp;
  });
  change(()=>rows.forEach(({row,items},i)=>items.forEach((item,j)=>{
    const address=key(r+i,c+j);
    if(item)s.cells[address]={...item,v:Engine.shiftFormula(item.v,r+i-row,0)};
    else delete s.cells[address];
  })));
}
function renameSheet(s){
  const old=s.name;
  ask("Переименовать лист",old,name=>{
    if(name===old)return;
    const final=Workbook.uniqueName(name,book.sheets.filter(x=>x.id!==s.id));
    change(()=>{
      const quoted="'"+final.replaceAll("'","''")+"'!";
      const regex=/"(?:""|[^"])*"|('(?:''|[^'])*'|[\p{L}_][\p{L}\d_.]*)!/gu;
      for(const tab of book.sheets)for(const item of Object.values(tab.cells))if(item.v.startsWith("=")){
        item.v=item.v.replace(regex,(match,name)=>{
          const label=name?.startsWith("'")?name.slice(1,-1).replaceAll("''","'"):name;
          return label?.toLowerCase()===old.toLowerCase()?quoted:match;
        });
      }
      s.name=final;
    });
  });
}
function sheetOptions(s=sheet()){
  return [
    ["Переименовать лист",()=>renameSheet(s)],
    ["Дублировать лист",()=>{
      if(book.sheets.length>=50){message("Достигнут предел количества листов.");return;}
      change(()=>{const copy=structuredClone(s);copy.id=Workbook.uid();copy.name=Workbook.uniqueName(s.name,book.sheets);book.sheets.push(copy);book.active=copy.id;},{rebuild:true});
    }],
    ["Удалить лист",()=>{
      if(book.sheets.length===1){message("В книге должен остаться хотя бы один лист.");return;}
      confirmAction("Удалить лист?",s.name,()=>{
        change(()=>{
          book.sheets=book.sheets.filter(t=>t.id!==s.id);
          for(const tab of book.sheets)for(const item of Object.values(tab.cells))item.v=readdressFormula(item.v,()=>null,tab.name,s.name);
          if(book.active===s.id){book.active=book.sheets[0].id;selectSafe();}
        },{rebuild:true});
      });
    }]
  ];
}
function addSheet(){
  if(book.sheets.length>=50){message("Достигнут предел количества листов.");return;}
  change(()=>{
    const next=Workbook.sheet(Workbook.uniqueName("Лист "+(book.sheets.length+1),book.sheets));
    setTouchRange(false);
    book.sheets.push(next);book.active=next.id;filter="";active={r:0,c:0};anchor={...active};grid.scrollTo(0,0);
  },{rebuild:true});
}
function el(tag,content,className){
  const node=document.createElement(tag);if(content!==undefined)node.textContent=content;if(className)node.className=className;
  return node;
}
function showModal(title,node){
  removePopup();$("modalTitle").textContent=title;$("modalBody").replaceChildren(node);
  if(!modal.open)modal.showModal();
}
$("closeModal").onclick=()=>modal.close();
function actions(label,fn){
  const wrap=el("div",undefined,"modal-actions"), cancel=el("button","Отмена","action"), submit=el("button",label,"primary");
  cancel.type="button";cancel.onclick=()=>modal.close();
  if(fn){submit.type="button";submit.onclick=fn;}
  else submit.type="submit";
  wrap.append(cancel,submit);return wrap;
}
function ask(title,value,callback){
  const form=el("form"), input=el("input",undefined,"modal-input");
  input.value=value;input.placeholder=title;input.setAttribute("aria-label",title);input.maxLength=100;
  form.append(input,actions("Применить"));form.onsubmit=e=>{e.preventDefault();modal.close();callback(input.value.trim());};
  showModal(title,form);input.focus();input.select();
}
function confirmAction(title,details,callback){
  const node=el("div");node.append(el("p",details,"hint"),actions("Удалить",()=>{modal.close();callback();}));showModal(title,node);
}
function newBook(){const next=Workbook.blank();next.updatedAt=Date.now();library.books.push(next);openBook(next);$("title").focus();$("title").select();}
function download(blob,extension,baseName=book.name) {
  const name=baseName.trim().replace(/[\\/:*?"<>|\x00-\x1f]/g,"-")||"Таблица";
  const url=URL.createObjectURL(blob), a=el("a");a.href=url;a.download=name+"."+extension;document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),2000);
}
function csv(){
  const s=sheet(), nonempty=Object.keys(s.cells).filter(a=>s.cells[a].v).map(position);
  const maxR=nonempty.reduce((n,[r])=>Math.max(n,r),0),maxC=nonempty.reduce((n,[,c])=>Math.max(n,c),0),rows=[];
  for(let r=0;r<=maxR;r++){
    const parts=[];
    for(let c=0;c<=maxC;c++){
      const v=computed(s,key(r,c));
      parts.push(quote(typeof v==="string"&&/^[=+@\-\t\r]/.test(v)?"'"+v:v,";"));
    }
    rows.push(parts.join(";"));
  }
  download(new Blob(["\uFEFF"+rows.join("\r\n")],{type:"text/csv;charset=utf-8"}),"csv");
}
function fromJson(data){
  if(!Array.isArray(data?.sheets)||!data.sheets.length||data.sheets.length>50)throw Error("Некорректный файл резервной копии.");
  const result=Workbook.blank(String(data.name??"").trim().slice(0,100)||"Импорт книги");
  result.sheets=[];
  for(const entry of data.sheets){
    if(!entry||!entry.cells||typeof entry.cells!=="object")throw Error("Некорректный лист.");
    const s=Workbook.sheet(Workbook.uniqueName(entry.name??"Лист",result.sheets));
    for(const [address,value] of Object.entries(entry.cells)){
      const p=position(address), f={};
      if(!p||p[0]>=rowLimit||p[1]>=colLimit||!value||typeof value.v!=="string")throw Error("Некорректная ячейка в резервной копии.");
      for(const prop of ["bold","italic","underline"])if(value.f?.[prop]===true)f[prop]=true;
      for(const prop of ["ink","fill"])if(/^#[\da-f]{6}$/i.test(value.f?.[prop]??""))f[prop]=value.f[prop];
      if(["number","money","percent"].includes(value.f?.num))f.num=value.f.num;
      if(["left","center","right"].includes(value.f?.align))f.align=value.f.align;
      if(Number.isFinite(value.f?.size)&&value.f.size>=8&&value.f.size<=72)f.size=value.f.size;
      s.cells[key(...p)]={v:value.v,...(Object.keys(f).length?{f}:{})};s.rows=Math.max(s.rows,p[0]+1);s.cols=Math.max(s.cols,p[1]+1);
    }
    if(entry.widths&&typeof entry.widths==="object"){
      s.widths={};
      for(const [c,width] of Object.entries(entry.widths))if(/^\d+$/.test(c)&&Number(c)<colLimit&&Number.isInteger(width)&&width>=48&&width<=640)s.widths[c]=width;
    }
    if(Number.isInteger(entry.rows))s.rows=Math.min(rowLimit,Math.max(entry.rows,s.rows));
    if(Number.isInteger(entry.cols))s.cols=Math.min(colLimit,Math.max(entry.cols,s.cols));
    result.sheets.push(s);
    if(entry.id===data.active)result.active=s.id;
  }
  if(!result.sheets.some(s=>s.id===result.active))result.active=result.sheets[0].id;
  return result;
}
function backupAllBooks(){
  const data={format:"bc-sheets-backup",version:1,books:library.books};
  download(new Blob([JSON.stringify(data)],{type:"application/json"}),"json","BEYOND-CORE-Sheets-Backup");
}
function fromBackup(data){
  if(data?.format!=="bc-sheets-backup")return [fromJson(data)];
  if(data.version!==1||!Array.isArray(data.books))throw Error("Этот формат резервной копии не поддерживается.");
  return data.books.map(entry=>{
    const result=fromJson(entry);
    for(const field of ["updatedAt","openedAt"]){
      if(Number.isFinite(entry[field])&&entry[field]>0)result[field]=entry[field];
    }
    if(entry.starred===true)result.starred=true;
    if(["xlsx","xlsm","csv","tsv"].includes(entry.kind))result.kind=entry.kind;
    return result;
  });
}
async function importBooks(file){
  if(file.size>25000000)throw Error("Файл больше 25 МБ.");
  const ext=file.name.split(".").pop().toLowerCase();
  if(ext==="json")return fromBackup(JSON.parse(await file.text()));
  let result;
  if(ext==="xlsx"||ext==="xlsm")result=await Workbook.fromXlsx(file);
  else if(ext==="csv"||ext==="tsv"){
    const rows=Engine.parseDelimited(await file.text(),ext==="tsv"?"\t":undefined);
    if(rows.length>rowLimit||rows.some(row=>row.length>colLimit))throw Error("Поддерживается до 1 000 строк и 100 столбцов.");
    result=Workbook.blank(file.name.replace(/\.[^.]+$/,""));
    const s=result.sheets[0];
    s.rows=Math.max(s.rows,rows.length);s.cols=Math.max(s.cols,...rows.map(row=>row.length));
    rows.forEach((row,r)=>row.forEach((v,c)=>{if(v)write(s,key(r,c),v);}));
  }else throw Error("Выберите XLSX, XLSM, CSV, TSV или JSON.");
  result.kind=ext;result.updatedAt=Date.now();
  return [result];
}
$("upload").onchange=async e=>{
  const files=Array.from(e.target.files);e.target.value="";
  if(!files.length)return;
  message("Импорт книг…");
  const imported=[], failures=[];
  for(const file of files){
    try{imported.push(...await importBooks(file));}
    catch(error){failures.push(file.name+" — "+error.message);}
  }
  if(imported.length){
    const previous=library.books;
    library.books=previous.concat(imported);
    if(!save()){library.books=previous;failures.unshift("В браузере нет места для сохранения новых книг.");}
    else{
      if(files.length===1&&imported.length===1&&!failures.length)openBook(imported[0]);
      else showHome();
      message("Импортировано книг: "+imported.length);
    }
  }else if(!failures.length)message("Резервная копия пуста.");
  if(failures.length){
    const list=el("ul");
    for(const failure of failures)list.append(el("li",failure));
    showModal("Некоторые файлы не импортированы",list);
  }
};
function search(){
  ask("Найти на листе","",query=>{
    if(!query)return;
    const s=sheet(), entries=Object.keys(s.cells).filter(address=>s.cells[address].v&&[s.cells[address].v,String(computed(s,address))].some(v=>v.toLowerCase().includes(query.toLowerCase()))).map(position).sort((a,b)=>a[0]-b[0]||a[1]-b[1]);
    if(!entries.length){message("Совпадений нет");return;}
    const current=entries.findIndex(([r,c])=>r>active.r||r===active.r&&c>active.c);
    const i=current<0?0:current;
    if(filter){filter="";refresh(true);}
    choose(...entries[i],{scroll:true,focus:true});message("Совпадение "+(i+1)+" из "+entries.length);
  });
}
function chart(){
  const [r,c,b,d]=box(),s=sheet(),values=[];
  for(let i=r;i<=b;i++){
    for(let j=d;j>=c;j--){
      const v=computed(s,key(i,j));
      if(typeof v!=="number")continue;
      const label=j===c?key(i,j):String(computed(s,key(i,c))||key(i,j));
      values.push({v,label});break;
    }
  }
  if(!values.length){message("Выделите диапазон с числами.");return;}
  const list=el("div",undefined,"chart"), visible=values.slice(0,75), max=Math.max(1,...visible.map(x=>Math.abs(x.v)));
  for(const {v,label} of visible){
    const row=el("div",undefined,"bar-row"), tag=el("span",label), track=el("div"), bar=el("div",undefined,"bar"+(v<0?" neg":""));
    tag.title=label;bar.style.width=(Math.abs(v)/max*100)+"%";track.append(bar);row.append(tag,track,el("span",standard.format(v)));list.append(row);
  }
  list.style.maxHeight="55vh";list.style.overflow="auto";
  if(values.length>75)list.append(el("p","Показаны первые 75 строк выделения.","hint"));
  showModal("Диаграмма по выделению",list);
}
const fileMenu=[["Новая книга","newBook"],["Мои книги","books"],["Импорт XLSX / CSV / TSV / JSON","import"],["Скачать книгу XLSX","xlsx"],["Скачать лист CSV","csv"],["Скачать резервную копию JSON","json"],["Установить на устройство","install"]];
const menus={
  file:fileMenu,
  edit:[["Отменить","undo"],["Повторить","redo"],["Вырезать","cut"],["Копировать","copy"],["Вставить","paste"],["Очистить значения","clear"],["Найти","search"]],
  view:[["Переключить тему","theme"],["Размер листа","size"],["Ширина столбца","width"],["Перейти к ячейке","goto"]],
  insert:[["Добавить лист","sheet"],["Строка выше","insertRow"],["Столбец слева","insertCol"],["Сумма","sum"],["Диаграмма по выделению","chart"]],
  format:[["Полужирный","bold"],["Курсив","italic"],["Подчёркнутый","underline"],["Заполнить вниз","fillDown"],["Заполнить вправо","fillRight"],["Очистить форматирование","unformat"]],
  data:[["Сортировать по возрастанию","ascending"],["Сортировать по убыванию","descending"],["Фильтр по тексту","filter"],["Сбросить фильтр","unfilter"],["Удалить строку","deleteRow"],["Удалить столбец","deleteCol"]],
  help:[["Формулы и сочетания клавиш","help"],["Управление листом",()=>menu(12,75,sheetOptions())]]
};
function menu(x,y,options){
  popup.replaceChildren(...options.map(([caption,command])=>{
    const button=el("button",caption);
    button.onclick=()=>{removePopup();if(typeof command==="function")command();else act(command);};
    return button;
  }));
  popup.hidden=false;
  popup.style.left=Math.max(4,Math.min(x,innerWidth-popup.offsetWidth-5))+"px";
  popup.style.top=Math.max(4,Math.min(y,innerHeight-popup.offsetHeight-5))+"px";
}
function near(button,items){
  const rect=button.getBoundingClientRect();menu(rect.left,rect.bottom+3,items);
}
function showHelp(){
  const text=el("div",undefined,"hint");
  for(const line of [
    "Начните формулу со знака =. Для дробных чисел внутри формул используйте точку.",
    "Примеры: =СУММ(B2:B10), =СРЗНАЧ(C2:C10), =ЕСЛИ(A1>0;1;0), ='Лист 2'!B4.",
    "Доступны SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, ROUND, ABS, AND, OR, NOT и TODAY. У ряда функций есть русские названия.",
    "Дважды нажмите ячейку или используйте строку формул. F2 редактирует ячейку. Shift со стрелками расширяет выделение.",
    "Ctrl/⌘ + C, X и V работают с буфером обмена. Ctrl/⌘ + Z отменяет действие.",
    "На листе до 1 000 строк и 100 столбцов. Книги сохраняются в этом браузере."
  ])text.append(el("p",line));
  showModal("Работа с таблицами",text);
}
function act(name){
  const s=sheet();
  switch(name){
    case "undo":restore(history,future);break;
    case "redo":restore(future,history);break;
    case "bold":case "italic":case "underline":setFormat(name,!s.cells[key(active.r,active.c)]?.f?.[name]);break;
    case "clear":case "clearAll":case "unformat":change(()=>{
      for(const a of cells(box())){
        if(name==="clearAll")delete s.cells[a];
        else if(name==="clear")write(s,a,"");
        else if(s.cells[a]?.v)s.cells[a]={v:s.cells[a].v};
        else delete s.cells[a];
      }
    });break;
    case "copy":case "cut":case "paste":clipboard(name);break;
    case "fillDown":case "fillRight":fillDirection(name==="fillDown");break;
    case "editCell":startEditor();break;
    case "insertRow":case "deleteRow":structural("row",name==="deleteRow");break;
    case "insertCol":case "deleteCol":structural("col",name==="deleteCol");break;
    case "ascending":case "descending":sort(name==="descending");break;
    case "filter":ask("Фильтр по тексту",filter,v=>{filter=v;refresh(true);});break;
    case "unfilter":filter="";refresh(true);break;
    case "search":search();break;
    case "chart":chart();break;
    case "goto":ask("Перейти к ячейке или диапазону",label(),go);break;
    case "width":{
      const column=active.c;
      ask("Ширина столбца " + Engine.col(column) + " (48–640 пикселей)",String(s.widths?.[column]??113),value=>{
        const width=Number(value);
        if(!Number.isInteger(width)||width<48||width>640){message("Введите целое число от 48 до 640.");return;}
        change(()=>{s.widths={...s.widths,[column]:width};},{rebuild:true});
      });
      break;
    }
    case "size":{
      const node=el("div",undefined,"hint");
      node.append(el("p",s.rows+" строк · "+s.cols+" столбцов"),el("p","Введите адрес в поле слева от строки формул, чтобы перейти к ячейке и расширить лист. Например, AA150."));
      showModal("Размер листа",node);break;
    }
    case "sum":{
      const [r,c,b,d]=box();
      if(r===b&&c===d){
        if(!r){startEditor("=SUM(");break;}
        const starts=[];
        for(let i=r-1;i>=0&&s.cells[key(i,c)]?.v;i--)starts.push(i);
        startEditor(starts.length?"=SUM("+key(starts.at(-1),c)+":"+key(r-1,c)+")":"=SUM(");
      }else if(b+1<rowLimit){
        const address=key(b+1,c), source=label();
        if(s.cells[address]?.v){message("Ячейка под выделением занята.");break;}
        change(()=>{s.rows=Math.max(s.rows,b+2);write(s,address,"=SUM("+source+")");});
        choose(b+1,c,{scroll:true,focus:true});
      }
      break;
    }
    case "sheet":addSheet();break;
    case "newBook":newBook();break;
    case "books":showHome();break;
    case "import":$("upload").click();break;
    case "xlsx":try{download(Workbook.xlsx(book),"xlsx");}catch{message("Не удалось создать файл Excel.");}break;
    case "csv":csv();break;
    case "json":download(new Blob([JSON.stringify(book,null,2)],{type:"application/json"}),"json");break;
    case "theme":library.theme=library.theme==="dark"?"light":"dark";document.documentElement.dataset.theme=library.theme;save();break;
    case "help":showHelp();break;
    case "install":installApp();break;
  }
}
function mobileSheetList(){
  const list=el("div");
  for(const entry of book.sheets){
    const row=el("div",undefined,"book-row"), open=el("button",entry.name), rename=el("button","Имя");
    open.setAttribute("aria-current",String(entry.id===sheet().id));
    rename.setAttribute("aria-label","Переименовать лист "+entry.name);
    open.onclick=()=>{modal.close();setSheet(entry.id);};
    rename.onclick=()=>renameSheet(entry);
    row.append(open,rename);list.append(row);
  }
  const add=el("button","Добавить лист","primary"), wrap=el("div",undefined,"modal-actions");
  add.onclick=()=>{modal.close();addSheet();};
  wrap.append(add);list.append(wrap);showModal("Листы книги",list);
}
window.addEventListener("beforeinstallprompt",event=>{
  event.preventDefault();
  installPrompt=event;
});
async function installApp(){
  if(matchMedia("(display-mode:standalone)").matches||navigator.standalone){
    message("Таблицы уже открыты как приложение.");
    return;
  }
  if(installPrompt){
    const prompt=installPrompt;
    installPrompt=null;
    try{await prompt.prompt();return;}catch{}
  }
  const instructions=el("div",undefined,"hint");
  instructions.append(
    el("p","iPhone и iPad. Откройте таблицы в Safari. Нажмите «Поделиться», затем «На экран Домой» и «Добавить»."),
    el("p","Android. Откройте меню Chrome и выберите «Добавить на главный экран» или «Установить приложение»."),
    el("p","Компьютер. В Chrome или Edge откройте меню браузера и выберите установку этой страницы как приложения. В Safari на Mac используйте «Файл» → «Добавить в Dock».")
  );
  showModal("Иконка на рабочем столе",instructions);
}
function fitTouchKeyboard(){
  const viewport=window.visualViewport;
  const editing=document.activeElement?.matches("input:not([type=color]):not([type=file])");
  const keyboard=touchLayout.matches&&editing&&viewport&&innerHeight-viewport.height>115&&viewport.scale===1;
  document.body.classList.toggle("touch-keyboard",Boolean(keyboard));
  if(keyboard)document.body.style.setProperty("--touch-height",Math.floor(viewport.height)+"px");
  else document.body.style.removeProperty("--touch-height");
}
window.visualViewport?.addEventListener("resize",fitTouchKeyboard);
document.addEventListener("focusin",fitTouchKeyboard);
document.addEventListener("focusout",()=>requestAnimationFrame(fitTouchKeyboard));
$("mobileMenu").onclick=e=>{
  const button=e.currentTarget;
  if(button.getAttribute("aria-expanded")==="true"){removePopup();return;}
  near(button,[
    ["Импорт файла","import"],
    ["Экспорт",()=>near(button,fileMenu.slice(3,6))],
    ["Правка",()=>near(button,menus.edit)],
    ["Вид",()=>near(button,menus.view)],
    ["Вставка",()=>near(button,menus.insert)],
    ["Данные",()=>near(button,menus.data)],
    ["Формулы и сочетания клавиш","help"],
    ["Установить на устройство","install"]
  ]);
  button.setAttribute("aria-expanded","true");
};
$("mobileEdit").onclick=()=>{$("formula").focus({preventScroll:true});};
$("mobileRange").onclick=()=>{
  setTouchRange(!touchRange);
  if(touchRange){anchor={...active};selection();message("Коснитесь последней ячейки диапазона.");}
};
$("mobileFormat").onclick=()=>{
  const expanded=$("tools").classList.toggle("touch-open");
  $("mobileFormat").setAttribute("aria-expanded",String(expanded));
};
$("mobileUndo").onclick=()=>act("undo");
$("mobileSheets").onclick=mobileSheetList;
$("mobileAddSheet").onclick=addSheet;

document.querySelectorAll("[data-menu]").forEach(b=>b.onclick=()=>near(b,menus[b.dataset.menu]));
document.querySelectorAll("[data-act]").forEach(b=>b.onclick=()=>act(b.dataset.act));
$("books").onclick=()=>showHome();
$("export").onclick=e=>near(e.currentTarget,fileMenu.slice(3,6));
$("theme").onclick=()=>act("theme");
$("addSheet").onclick=addSheet;
$("zoom").onchange=e=>{
  const ratio=parseInt(e.target.value,10)/100;
  table.style.zoom=ratio;
};
document.addEventListener("pointerdown",e=>{if(!e.target.closest("#popup,[data-menu],#export,#mobileMenu"))removePopup();});
document.addEventListener("keydown",e=>{if(e.key==="Escape")removePopup();});
document.documentElement.dataset.theme=library.theme;
initHome();
