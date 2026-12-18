"use strict";

const hub={filter:"all",tiles:false,sort:"recent"};
const homeDate=new Intl.DateTimeFormat("ru-RU",{day:"numeric",month:"short",year:"numeric"});
function isHome(){return document.body.classList.contains("home-view");}
function routeTo(id){
  const hash=id?"#book="+id:"";
  if(location.hash!==hash)window.history.pushState(null,"",location.pathname+location.search+hash);
}
function renderRoute(){
  const target=location.hash.startsWith("#book=")&&library.books.find(b=>b.id===location.hash.slice(6));
  if(target)openBook(target,{navigate:false});
  else showHome({navigate:false});
}
function showHome({navigate=true}={}){
  closeEditor(true);removePopup();setTouchRange(false);
  if(navigate)routeTo(null);
  document.body.classList.add("home-view");
  for(const node of document.querySelectorAll(".editor-only"))node.hidden=true;
  $("home").hidden=false;
  renderHome();
}
function showEditor(){
  removePopup();document.body.classList.remove("home-view");$("home").hidden=true;
  for(const node of document.querySelectorAll(".editor-only"))node.hidden=false;
}
function workspacePayload(){return {books:library.books,active:library.active};}
function fileMeta(entry){
  const timestamp=Number(entry.updatedAt||entry.openedAt);
  const date=Number.isFinite(timestamp)&&timestamp>0?homeDate.format(timestamp)+" · ":"";
  const count=entry.sheets.length;
  return (entry.starred?"★  ":"")+date+count+" "+(count===1?"лист":count>=2&&count<=4?"листа":"листов");
}
function updateLibrary(){save();renderHome();}
function fileActions(entry){
  return [
    ["Открыть",()=>openBook(entry)],
    ["Переименовать",()=>ask("Переименовать файл",entry.name,name=>{
      if(!name)return;
      entry.name=name.slice(0,100);entry.updatedAt=Date.now();updateLibrary();
    })],
    [entry.starred?"Убрать из избранного":"В избранное",()=>{entry.starred=!entry.starred;updateLibrary();}],
    ["Создать копию",()=>{
      const copy=structuredClone(entry);
      copy.id=Workbook.uid();copy.name=entry.name.slice(0,91)+" · копия";copy.starred=false;
      copy.updatedAt=Date.now();copy.openedAt=copy.updatedAt;
      library.books.push(copy);updateLibrary();message("Копия создана");
    }],
    ["Скачать XLSX",()=>{try{download(Workbook.xlsx(entry),"xlsx",entry.name);}catch{message("Не удалось создать файл Excel.");}}],
    ["Удалить",()=>confirmAction("Удалить файл?",entry.name,()=>{
      library.books=library.books.filter(b=>b.id!==entry.id);
      if(library.active===entry.id){book=library.books[0]??Workbook.blank();library.active=library.books[0]?.id??null;}
      updateLibrary();
    })]
  ];
}
function renderHome(){
  if(!isHome())return;
  const list=$("fileList"), query=$("homeSearch").value.trim().toLocaleLowerCase("ru");
  const entries=library.books.filter(b=>(hub.filter!=="starred"||b.starred)&&b.name.toLocaleLowerCase("ru").includes(query));
  const order={recent:"openedAt",modified:"updatedAt"}[hub.sort];
  entries.sort((a,b)=>(order?(Number(b[order])||0)-(Number(a[order])||0):0)||a.name.localeCompare(b.name,"ru",{numeric:true}));
  list.classList.toggle("tiles",hub.tiles);
  list.replaceChildren(...entries.map(entry=>{
    const row=el("li",undefined,"file-row"), open=el("button",undefined,"file-open"), more=el("button","⋯","file-more");
    const type=["xlsx","xlsm"].includes(entry.kind)?"excel":["csv","tsv"].includes(entry.kind)?"csv":"native";
    const icon=el("span",type==="native"?"BC":entry.kind.toUpperCase(),"file-icon "+type);
    const info=el("span",undefined,"file-info");
    icon.setAttribute("aria-hidden","true");more.setAttribute("aria-label","Действия с файлом "+entry.name);
    info.append(el("strong",entry.name),el("small",fileMeta(entry)));
    open.append(icon,info);row.append(open,more);
    open.onclick=()=>openBook(entry);
    more.onclick=()=>near(more,fileActions(entry));
    return row;
  }));
  if(!entries.length)list.append(el("li",query?"Файлы по этому запросу не найдены":hub.filter==="starred"?"В избранном пока нет файлов":"В этой библиотеке пока нет файлов","file-empty"));
  renderAccountStatus();
}
function renderAccountStatus(){
  $("libraryStatus").textContent="Файлы хранятся в этом браузере";
  $("saveState").textContent="Файлы этого браузера";
}
function initHome(){
  try{hub.tiles=localStorage.getItem("bc-sheets-layout")==="tiles";}catch{}
  function updateLayout(){
    const layout=$("homeLayout"), label=hub.tiles?"Показать списком":"Показать плиткой";
    layout.setAttribute("aria-pressed",String(hub.tiles));layout.setAttribute("aria-label",label);layout.title=label;layout.textContent=hub.tiles?"☰":"▦";
    renderHome();
  }
  $("homeLayout").onclick=()=>{hub.tiles=!hub.tiles;try{localStorage.setItem("bc-sheets-layout",hub.tiles?"tiles":"list");}catch{} updateLayout();};
  $("homeSearch").oninput=renderHome;
  $("homeSort").onchange=e=>{hub.sort=e.target.value;renderHome();};
  for(const b of document.querySelectorAll("[data-home-filter]"))b.onclick=()=>{
    hub.filter=b.dataset.homeFilter;
    for(const node of document.querySelectorAll("[data-home-filter]"))node.setAttribute("aria-pressed",String(hub.filter===node.dataset.homeFilter));
    renderHome();
  };
  $("homeInstall").onclick=installApp;$("homeNew").onclick=newBook;$("homeImport").onclick=()=>$("upload").click();
  window.addEventListener("popstate",renderRoute);
  $("homeBackup").onclick=backupAllBooks;
  updateLayout();renderRoute();
}
