// ── Защита от потери незаполненной формы ──────────────────
// Журнальная запись, карточка справочника, задача, карточка лаборатории
// и методика сохраняются только по кнопке. Уйти из них можно тремя
// способами — закрыть вкладку, нажать F5 и просто выбрать другой раздел
// в меню, — и во всех трёх введённое пропадало молча.
// Признак «в форме есть несохранённое» ставится по первому же вводу в
// поле. Клики по кнопкам не считаются: они либо сохраняют сами, либо
// перерисовывают свой блок, не теряя полей. Выбор файла в «Обмене» —
// тоже change, но импорт там происходит сразу, поэтому раздел в список
// не входит: иначе после каждого импорта выскакивал бы ложный вопрос.
const ВИДЫ_С_ФОРМОЙ=["edit","regedit","taskedit","noteedit","reqedit","lab","metod","planedit","partsedit","vibroizm","pgedit","prot","weekedit"];
let _несохранено=false;
function формаСохранена(){ _несохранено=false; }
function уходСФормы(){
  if(!_несохранено) return true;
  if(!confirm("В форме есть несохранённые изменения.\n\n"+
              "Уйти и потерять их? Чтобы сохранить — останьтесь и нажмите «Сохранить».")) return false;
  _несохранено=false; return true;
}
["input","change"].forEach(тип=>
  document.getElementById("main").addEventListener(тип, (e)=>{
    // блок со своими кнопками внутри формы (вход и права в «Лаборатории»)
    if(e.target && e.target.closest && e.target.closest(".неформа")) return;
    if(ВИДЫ_С_ФОРМОЙ.indexOf(curView)>=0) _несохранено=true;
  }));
// Закрытие вкладки и перезагрузка: текст предупреждения задаёт сам
// браузер, своё показать нельзя — достаточно того, что он спросит.
window.addEventListener("beforeunload", e=>{
  if(!_несохранено) return;
  e.preventDefault(); e.returnValue="";
});
// ── Кнопки формы на виду (3.87) ───────────────────────────────
// Полоса «Сохранить / Назад / Удалить» в конце формы (класс «закреп»)
// прилипает к низу окна, пока форма длиннее окна: прокручивается сам
// раздел (.main), поэтому хватает CSS position:sticky (стили.css). Слева
// в полосе — пометка «есть несохранённые изменения»: она рисуется
// ::before по классу «грязно», а класс ставится здесь. Флаг _несохранено
// выставляют напрямую больше десятка мест (добавление строки, подстановка
// часов в плане…) — поэтому, кроме ввода, состояние сверяется раз в
// 300 мс: дёшево (один поиск по #main) и не требует трогать каждое место.
// «← Назад» называет, куда ведёт: возврат в проверку (паспорт, карточку
// лаборатории) делает switchView сам, подпись говорит о нём же.
const НАЗАД_КУДА={journal:"к журналу",objects:"к объектам",si:"к приборам",people:"к специалистам",
  podr:"к подразделениям",contacts:"к контактам",absence:"к отсутствиям",nd:"к норм. документам",premises:"к помещениям",tasks:"к задачам",plan:"к ППР",
  pg:"к планам-графикам",metod:"к методикам",vibro:"к карточкам вибрации",vibrocard:"к карточке вибрации",
  vibronorm:"к нормам вибрации",smk:"к документам СМ",ideas:"к предложениям",check:"в проверку данных",
  passport:"в паспорт",lab:"в карточку лаборатории",requests:"к заявкам",docs:"к актам",dash:"на пульт",edit:"к записи",
  calendar:"в календарь",prep:"в подготовку работ",week:"к плану на неделю",weekedit:"к плану на неделю"};
function подписьНазад(вид, своё){
  if(_возвратВПроверку && !своё) вид=typeof _возвратВПроверку==="string"?_возвратВПроверку:"check";
  return "← "+(НАЗАД_КУДА[вид]||"назад");
}
// своё — кнопка ведёт своей функцией, а не switchView (бланк протокола):
// возврат в проверку её не касается.
// Без своего действия кнопка ведёт по истории (22б): на страницу, с которой
// форму открыли, в то же место; подпись уточняется после открытия формы.
// Истории нет (первый запуск) — в свой раздел, как раньше.
function кнопкаНазад(вид, действие, своё){
  if(действие) return `<button class="btn назад" type="button" onclick="${действие}">${esc(подписьНазад(вид, своё))}</button>`;
  return `<button class="btn назад" type="button" data-нав="1" onclick="навНазад('${вид}')">${esc(подписьНазад(вид, своё))}</button>`;
}
// ── Вкладки разделов (3.92, этап 5 проработки, п. 6–7) ─────────
// Длинный раздел делится на вкладки — переключатель под заголовком, как у
// годов; под таблицей больше ничего не висит. Вкладка — либо часть того же
// раздела (показывается без перерисовки, введённое в полях цело), либо
// отдельный раздел (своё обработчик, напр. switchView).
// список — [[ключ, подпись, onclick?]], обработчик — имя функции(ключ).
function вкладкиHTML(список, активная, обработчик){
  return `<div class="вкладки noprint" role="tablist">${список.map(([к,т,свой])=>
    `<button type="button" role="tab" class="вкл${к===активная?" on":""}" data-вкл="${esc(к)}" onclick="${свой||`${обработчик}('${к}')`}">${esc(т)}</button>`).join("")}</div>`;
}
// Подразделы, у которых нет своего пункта меню, подсвечивают родителя.
// 3.93: вкладки длинных разделов. Раздел рисует всё, как раньше, но
// части в обёртках data-вклр="ключ" — видна одна; переключение только
// прячет (не перерисовывает), поэтому поиск, отбор и прокрутка списка не
// сбрасываются. Вкладка может вести и в отдельный вид (бирки, нормы
// вибрации, отчёт по задачам) — третьим элементом: true — switchView(ключ),
// строка — своё действие. Выбранная вкладка помнится до перезагрузки.
const ВКЛ_РАЗДЕЛА={};
function вкладкиРаздела(вид, список){
  const акт=список.some(в=>в[2] && в[0]===curView) ? curView : (ВКЛ_РАЗДЕЛА[вид]||список[0][0]);
  return вкладкиHTML(список.map(([к,т,др])=>{
    if(!др) return [к,т,`вклРаздела('${вид}','${к}')`];
    const д=typeof др==="string"?др:`switchView('${к}')`;
    return [к,т,`вклОтдельно('${вид}','${к}',${esc(JSON.stringify(д))})`];
  }), акт);
}
// Вкладка, которая открывает свой вид («Файлы по папкам», «Бирки», «Нормы
// вибрации»…), тоже запоминается (4.0): раньше запоминались только
// вкладки внутри одной страницы, и пункт меню открывал раздел на них, а не
// на последней. Запоминается действие, которым вкладка открывается;
// забывается, как только раздел открыли на его собственной странице
// (switchView(раздел)) — тогда в меню снова то, что видели последним.
const ВКЛ_ДЕЙСТВИЕ={};
function вклОтдельно(вид,к,д){
  if(к!==вид) ВКЛ_ДЕЙСТВИЕ[вид]={к, д};
  try{ new Function(д)(); }catch(e){ console.error(e); switchView(вид); }
  if(к!==вид) ВКЛ_ДЕЙСТВИЕ[вид]={к, д};      // переход внутри мог его снять
}
function вклПеренаправить(v){
  const п=ВКЛ_ДЕЙСТВИЕ[v];
  if(!п) return false;
  try{ new Function(п.д)(); ВКЛ_ДЕЙСТВИЕ[v]=п; return true; }catch(e){ return false; }
}
function вклРаздела(вид,к){
  ВКЛ_РАЗДЕЛА[вид]=к;
  if(curView===вид) показатьВкладкиРаздела(вид); else switchView(вид);
}
function показатьВкладкиРаздела(вид){
  const блоки=[...document.querySelectorAll("#main [data-вклр]")];
  if(!блоки.length) return;
  const ключи=блоки.map(б=>б.dataset.вклр);
  const акт=ключи.indexOf(ВКЛ_РАЗДЕЛА[вид])>=0?ВКЛ_РАЗДЕЛА[вид]:ключи[0];
  блоки.forEach(б=>{ б.hidden=б.dataset.вклр!==акт; });
  document.querySelectorAll("#main .вкладки .вкл").forEach(x=>{ if(ключи.indexOf(x.dataset.вкл)>=0) x.classList.toggle("on",x.dataset.вкл===акт); });
}
const МЕНЮ_РОДИТЕЛЬ={docs:"journal", akt:"journal", prot:"journal", passport:"lab", premises:"lab", smk:"lab", calendar:"dash", siissue:"si", labels:"si",
  certsheet:"people", vibronorm:"vibro", vibrocard:"vibro", vibroprint:"vibro", filesort:"exchange"};
function подсветитьМеню(вид){
  const в=МЕНЮ_РОДИТЕЛЬ[вид]||вид;
  if(!document.querySelector('#side .nav[data-view="'+в+'"]')) return;
  document.querySelectorAll("#side .nav").forEach(n=>n.classList.toggle("on",n.dataset.view===в));
}
function пометкаФормы(){
  const п=_несохранено && ВИДЫ_С_ФОРМОЙ.indexOf(curView)>=0;
  document.querySelectorAll("#main .formbtns.закреп").forEach(b=>{ if(b.classList.contains("грязно")!==п) b.classList.toggle("грязно",п); });
}
["input","change"].forEach(тип=>document.getElementById("main").addEventListener(тип, ()=>пометкаФормы()));
setInterval(пометкаФормы, 300);
// 3.92: таблица без своей прокрутки. Раньше у каждого списка (.tblwrap)
// была своя высота — страница с прокруткой внутри страницы. Теперь список
// растёт на всю длину, листается вся страница, шапка таблицы прилипает к
// верху окна. Прокрутка вбок остаётся только у таблицы, которая не влезает
// по ширине (иначе она вылезла бы за карточку). Ширину проверяю после
// каждой отрисовки и при смене размера окна.
function проверитьВлезание(){
  document.querySelectorAll("#main .tblwrap").forEach(о=>{
    const т=о.querySelector("table"); if(!т) return;
    const вл=т.scrollWidth<=о.clientWidth+1;
    if(о.classList.contains("влезает")!==вл) о.classList.toggle("влезает",вл);
  });
}
let _влезаниеЖдёт=false;
function проверитьВлезаниеПотом(){ if(_влезаниеЖдёт) return; _влезаниеЖдёт=true;
  requestAnimationFrame(()=>{ _влезаниеЖдёт=false; проверитьВлезание(); }); }
// 3.96: справочные пояснения — значком «i». Пояснение (элемент с классом
// «справ»: div.note, span.полеподсказ, draftnote) прячется, а рядом с
// заголовком блока или подписью поля встаёт значок; наведение или фокус
// показывают текст, щелчок закрепляет (Esc или щелчок мимо — убрать).
// Сам текст остаётся в странице (скрытым) — один источник, не копия.
// Необходимое (предупреждения, состояния, пустые списки) не помечается и
// видно как раньше.
const ИНФО_ЗАГ=".grp,.sect,h2,h3,h4,summary,.head h2";
let _инфоН=0, _инфоЗакреп=null, _инфоПоказан=null;
function справВИконки(){
  document.querySelectorAll(".справ:not([data-сп])").forEach(n=>{
    n.dataset.сп="1";
    if(!n.id) n.id="справ"+(++_инфоН);
    const ик=document.createElement("span");
    ик.className="инфо noprint"; ик.tabIndex=0; ик.setAttribute("role","button");
    ик.setAttribute("aria-label","Пояснение"); ик.dataset.к=n.id; ик.textContent="i";
    // 0) явно указанное место (data-куда — селектор в пределах раздела)
    if(n.dataset.куда){ const обл=n.closest("#пультКал,#main")||document; const ц=обл.querySelector(n.dataset.куда);
      if(ц){ ц.appendChild(ик); return; } }
    // 1) внутри подписи поля — сразу за текстом подписи
    const лб=n.parentElement&&n.parentElement.tagName==="LABEL"?n.parentElement:null;
    if(лб){
      let т=[...лб.childNodes].find(x=>(x.nodeType===3&&x.textContent.trim())||(x.nodeType===1&&x.matches("span:not(.справ):not(.файлобёртка),b")));
      if(т&&т.nodeType===3){ const об=document.createElement("span"); об.className="подп"; лб.insertBefore(об,т); об.appendChild(т); т=об; }
      if(т){ т.appendChild(ик); return; }
    }
    // 2) сразу за кнопками — рядом с кнопками (пояснение к ним)
    const пред=n.previousElementSibling;
    if(пред&&пред.matches(".formbtns")){ пред.appendChild(ик); return; }
    // 3) заголовок блока выше на том же уровне
    let цель=null, x=n.previousElementSibling;
    for(let k=0;x&&k<8&&!цель;k++,x=x.previousElementSibling){
      if(x.matches(ИНФО_ЗАГ)) цель=x;
      else if(x.matches(".head")) цель=x.querySelector("h2,h3");
    }
    // 3) заголовок своей карточки или панели
    if(!цель){ const к=n.closest(".card,.panel,section,details,.sheet");
      if(к) цель=к.querySelector(":scope>.head h2,:scope>.head h3,:scope>h3,:scope>h2,:scope>summary,:scope>.grp,:scope>.sect"); }
    if(цель){ цель.appendChild(ик); return; }
    // 4) нет заголовка — строкой на месте пояснения
    const стр=document.createElement("div"); стр.className="справстр noprint";
    стр.appendChild(ик); стр.appendChild(document.createTextNode(" пояснение"));
    n.parentNode.insertBefore(стр,n);
  });
}
function инфоОкно(){ let о=document.getElementById("инфоокно");
  if(!о){ о=document.createElement("div"); о.id="инфоокно"; о.setAttribute("role","tooltip"); document.body.appendChild(о); }
  return о; }
function инфоПоказать(ик){
  const н=document.getElementById(ик.dataset.к); if(!н) return;
  const о=инфоОкно(); о.innerHTML=н.innerHTML; о.style.display="block"; _инфоПоказан=ик;
  const р=ик.getBoundingClientRect(), ш=Math.min(420,window.innerWidth-24);
  о.style.maxWidth=ш+"px";
  const w=о.offsetWidth, h=о.offsetHeight;
  let left=Math.min(Math.max(12,р.left-12), window.innerWidth-w-12);
  let top=р.bottom+6; if(top+h>window.innerHeight-8) top=Math.max(8,р.top-h-6);
  о.style.left=left+"px"; о.style.top=top+"px";
}
function инфоСкрыть(){ const о=document.getElementById("инфоокно"); if(о) о.style.display="none"; }
document.addEventListener("mouseover",e=>{ const ик=e.target.closest&&e.target.closest(".инфо"); if(ик&&!_инфоЗакреп) инфоПоказать(ик); });
document.addEventListener("mouseout",e=>{ const ик=e.target.closest&&e.target.closest(".инфо"); if(ик&&!_инфоЗакреп) инфоСкрыть(); });
document.addEventListener("focusin",e=>{ if(e.target.classList&&e.target.classList.contains("инфо")&&!_инфоЗакреп) инфоПоказать(e.target); });
document.addEventListener("focusout",e=>{ if(e.target.classList&&e.target.classList.contains("инфо")&&!_инфоЗакреп) инфоСкрыть(); });
document.addEventListener("click",e=>{
  const ик=e.target.closest&&e.target.closest(".инфо");
  if(ик){ e.preventDefault(); e.stopPropagation();
    if(_инфоЗакреп===ик){ _инфоЗакреп=null; инфоСкрыть(); } else { _инфоЗакреп=ик; инфоПоказать(ик); } return; }
  if(_инфоЗакреп && !(e.target.closest&&e.target.closest("#инфоокно"))){ _инфоЗакреп=null; инфоСкрыть(); }
},true);
document.addEventListener("keydown",e=>{
  if(e.key==="Escape"&&document.getElementById("инфоокно")&&document.getElementById("инфоокно").style.display==="block"){ _инфоЗакреп=null; инфоСкрыть(); }
  if((e.key==="Enter"||e.key===" ")&&e.target.classList&&e.target.classList.contains("инфо")){ e.preventDefault(); e.target.click(); }
});
window.addEventListener("scroll",()=>{ if(!_инфоЗакреп) инфоСкрыть(); else инфоПоказать(_инфоЗакреп); },true);
new MutationObserver(()=>{ справВИконки(); if(_инфоПоказан&&!document.body.contains(_инфоПоказан)){ _инфоЗакреп=null; _инфоПоказан=null; инфоСкрыть(); } })
  .observe(document.body,{childList:true,subtree:true});
// 3.94: списки флажков (области СДАНК, приборы и НД методик и записи
// журнала) — без своей прокрутки. Показываются отмеченные пункты; «показать
// все» раскрывает весь список, поле «Найти» ищет по всему списку. Если не
// отмечено ничего — список сразу открыт целиком. Работает на любом
// .сд-список: строка с полем и кнопкой ставится сама, вызовы не менялись.
const ФЛ_СТРОКИ="label.сд-верх, label.сд-под, label.мет-стр";
function флИнициализировать(){
  document.querySelectorAll("#main .сд-список:not([data-фл])").forEach((сп,н)=>{
    if(!сп.id) сп.id="флсп"+Date.now().toString(36)+н;
    сп.dataset.фл="1";
    сп.dataset.все=сп.querySelector("input[type=checkbox]:checked")?"0":"1";
    const п=document.createElement("div"); п.className="флпанель неформа noprint";
    п.innerHTML=`<input type="search" placeholder="Найти в списке…" oninput="флОбновить('${сп.id}')">
      <button type="button" class="btn small" onclick="флВсе('${сп.id}')"></button><span class="fnote"></span>`;
    сп.parentNode.insertBefore(п, сп);
    const inp=п.querySelector("input");
    const x=document.createElement("button"); x.type="button"; x.className="x"; x.textContent="×";
    x.style.position="absolute"; x.style.right="4px"; x.style.top="50%"; x.style.transform="translateY(-50%)";
    x.style.background="transparent"; x.style.border="0"; x.style.color="var(--faint)"; x.style.fontSize="15px";
    x.style.cursor="pointer"; x.style.padding="2px 4px"; x.style.lineHeight="1"; x.style.opacity="0";
    x.addEventListener("click",()=>{ inp.value=""; inp.dispatchEvent(new Event("input",{bubbles:true})); inp.focus(); });
    inp.addEventListener("input",()=>{ x.style.display=inp.value?"":"none"; x.style.opacity=inp.value?"1":"0"; });
    п.style.position="relative"; п.appendChild(x); x.style.display="none";
    флОбновить(сп.id);
  });
}
function флВсе(id){ const сп=document.getElementById(id); if(!сп) return; сп.dataset.все=сп.dataset.все==="1"?"0":"1"; флОбновить(id); }
function флОбновить(id){
  const сп=document.getElementById(id); if(!сп) return;
  const п=сп.previousElementSibling&&сп.previousElementSibling.classList.contains("флпанель")?сп.previousElementSibling:null;
  const q=п?п.querySelector("input").value.trim().toLowerCase():"";
  const все=сп.dataset.все==="1";
  const стр=[...сп.querySelectorAll(ФЛ_СТРОКИ)];
  let отм=0, видно=0;
  стр.forEach(l=>{ const ч=l.querySelector("input[type=checkbox]"); const ок=ч&&ч.checked; if(ок) отм++;
    const показ= q ? l.textContent.toLowerCase().includes(q) : (все||ок);
    l.style.display=показ?"":"none"; if(показ) видно++; });
  сп.querySelectorAll(".сд-группа").forEach(г=>{
    const есть=[...г.querySelectorAll(ФЛ_СТРОКИ)].some(l=>l.style.display!=="none");
    г.style.display=есть?"":"none"; });
  let пусто=сп.querySelector(":scope > .флпусто");
  if(!видно){ if(!пусто){ пусто=document.createElement("div"); пусто.className="флпусто muted"; сп.appendChild(пусто); }
    пусто.textContent=q?"Ничего не найдено.":"Ничего не отмечено."; } else if(пусто) пусто.remove();
  if(п){ п.querySelector("button").textContent=все?"только отмеченные":"показать все ("+стр.length+")";
    п.querySelector("button").hidden=!!q;
    п.querySelector(".fnote").textContent="отмечено: "+отм+" из "+стр.length; }
}
document.getElementById("main").addEventListener("change",e=>{
  const сп=e.target.closest&&e.target.closest(".сд-список[data-фл]"); if(сп) флОбновить(сп.id); });
new MutationObserver(()=>{ флИнициализировать(); инициализироватьКрестикиПоиска(); }).observe(document.getElementById("main"),{childList:true,subtree:true});
new MutationObserver(проверитьВлезаниеПотом).observe(document.getElementById("main"),{childList:true,subtree:true});
window.addEventListener("resize", проверитьВлезаниеПотом);
// ── Крестик очистки поисковых полей ────────────────────────────
// Появляется справа от поля, когда в нём есть текст; кликом очищает.
function инициализироватьКрестикиПоиска(){
  document.querySelectorAll("#main .search input").forEach(inp=>{
    if(inp.dataset.крестик) return; inp.dataset.крестик="1";
    const род=inp.parentElement; if(!род||род.classList.contains("search-упр")) return;
    // На странице «Поиск по базе» уже есть свой крестик и кнопка недавних.
    if(род.querySelector(".searchX")) return;
    род.classList.add("search-упр");
    const x=document.createElement("button"); x.type="button"; x.className="x"; x.textContent="×";
    x.addEventListener("click",()=>{ inp.value=""; inp.dispatchEvent(new Event("input",{bubbles:true})); inp.focus(); });
    inp.addEventListener("input",()=>{ x.disabled=inp.value.length===0; x.style.display=inp.value?"":"none"; });
    род.appendChild(x); x.disabled=true; x.style.display="none";
  });
}
// ── Верхнее поисковое поле ──────────────────────────────────────
// Показывается в шапке рядом с кнопкой «Назад» на страницах с поиском.
// Синхронизируется с локальным поиском страницы: ввод в верхнем поле
// обновляет query и перерисовывает страницу; ввод в локальном — тоже.
const ТОП_ПОИСК_ВИДЫ=["journal","objects","si","people","check","find","tasks","vibro","nd","premises","metod","pg","podr","contacts","ideas","requests","abs","week"];
let _топПоиск="";
function топПоискВвод(v){
  _топПоиск=v;
  // Синхронизируем: если мы на странице с поиском — обновляем query и перерисовываем.
  if(curView==="journal"){ query=v; renderJournal(); }
  else if(curView==="objects"){ query=v; renderObjects(); }
  else if(curView==="si"){ query=v; renderSi(); }
  else if(curView==="tasks"){ query=v; renderTasks(); }
  else if(curView==="vibro"){ query=v; renderВибрация(); }
  else if(curView==="nd"){ query=v; renderNd(); }
  else if(curView==="premises"){ query=v; renderPremises(); }
  else if(curView==="pg"){ пгСост.поиск=v; renderПГ(); }
  else if(curView==="podr"){ query=v; renderPodr(); }
  else if(curView==="contacts"){ query=v; renderКонтакты(); }
  else if(curView==="ideas"){ query=v; renderПредложения(); }
  else if(curView==="requests"){ query=v; renderЗаявки(); }
  else if(curView==="week"){ query=v; renderПланНедели(); }
  else if(curView==="check"){ query=v; renderCheck(); }
  else if(curView==="abs"){ query=v; renderОтсутствия(); }
}
function показатьТопПоиск(вид,placeholder){
  const с=document.getElementById("topSearch"); if(!с) return;
  с.style.display="flex"; с.dataset.вид=вид;
  const inp=document.getElementById("topSearchQ"); if(inp){
    inp.placeholder=placeholder||"Поиск…"; inp.value=_топПоиск; }
}
function скрытьТопПоиск(){
  const с=document.getElementById("topSearch"); if(!с) return;
  с.style.display="none";
}
// ── Единый поиск по всей базе ─────────────────────────────────────────
// Поиск в программе был в каждом разделе свой (одна переменная query на
// всех, но искала она только внутри открытого списка). Чтобы найти, где
// встречается заводской номер или фамилия, приходилось обходить восемь
// разделов подряд. Здесь одно поле на всё: ищет по журналу, объектам,
// приборам, специалистам, подразделениям, норм. документам, помещениям и
// задачам; строка результата открывает саму карточку.
// Удалённые записи не показываются (live) — их место в «Что изменилось».
const ПОИСК_РАЗДЕЛЫ=[
  {н:"Журнал", arr:()=>live(J), вид:"journal",
   поля:z=>[z.объект,z.наименование,z.зав,z.рег,z.акт,z.заключение,z.примечание,z.подразделение,
            ...Object.keys(z.методы||{}).map(м=>м+" "+((z.методы[м]||{}).н||"")+" "+((z.методы[м]||{}).исп||""))],
   п:z=>[z.дата?ru(z.дата):"", z.объект||z.наименование||"", z.акт?("акт "+z.акт):""].filter(Boolean).join(" · "),
   открыть:z=>"editJournal('"+esc(String(z.id))+"')"},
  {н:"Объекты", arr:()=>live(O), вид:"objects", kind:"obj",
   поля:x=>[x.наименование,x.зав,x.рег,x.инв,x.учет,расположениеОб(x),x.тип,x.изготовитель,x.примечание],
   п:x=>строкаОбъектаСпр(x)},
  {н:"Приборы (СИ)", arr:()=>live(S), вид:"si", kind:"si",
   поля:x=>[x.наименование,x.тип,x.зав,x.инв,x.карточка,x.свидетельство,x.изготовитель,
            x.характеристики,x.назначение,x.комплектность],
   п:x=>[x.наименование, x.тип?("«"+x.тип+"»"):"", x.зав?("зав. № "+x.зав):""].filter(Boolean).join(" ")},
  {н:"Специалисты", arr:()=>live(P), вид:"people", kind:"ppl",
   поля:x=>[x.фио,x.вдок,x.должность,x.должность_полно,x.функции,
            ...(x.аттестации||[]).map(а=>[а.метод,а.уровень,а.номер].filter(Boolean).join(" "))],
   п:x=>[x.вдок||x.фио, x.должность].filter(Boolean).join(" · ")},
  {н:"Подразделения", arr:()=>live(ПОДР), вид:"podr", kind:"podr",
   поля:x=>[x.наименование,x.предложная,x.эксп_организация,x.эксп_фио,
            ...контрактыКарточки(x).map(к=>[к.год,к.номер].filter(Boolean).join(" "))],
   п:x=>x.наименование||""},
  {н:"Норм. документы", arr:()=>live(НД), вид:"nd", kind:"nd",
   поля:x=>[x.наименование,x.обозначение,x.издатель,x.место_год,x.метод,x.категория],
   п:x=>[x.обозначение, x.наименование].filter(Boolean).join(" — ")},
  {н:"Помещения", arr:()=>live(ПОМ), вид:"premises", kind:"pom",
   поля:x=>[x.идентификация,x.назначение,x.площадь,x.параметры,x.сети,x.основание],
   п:x=>[x.идентификация, x.назначение].filter(Boolean).join(" · ")},
  {н:"Карточки учёта вибрации", arr:()=>live(ВИБК), вид:"vibro",
   поля:x=>[x.номер,x.группа,x.вид,x.наименование,x.зав,x.двигатель,x.двигатель_зав,x.место_установки,x.примечание],
   п:x=>"№ "+(x.номер||"")+" "+заголовокКарты(x), открыть:x=>"открытьКартуВибрации('"+esc(String(x.id))+"')"},
  {н:"Планы-графики", arr:()=>live(ПГП).filter(п=>графикПозиции(п)), вид:"pg",
   поля:x=>[x.наименование,x.методы,x.примечание,подрПГ(x)],
   п:x=>краткоПГ(графикПозиции(x))+" · № "+(x.нп||"")+" "+имяПозицииПГ(x), открыть:x=>"editПГП('"+esc(String(x.id))+"')"},
  {н:"Задачи", arr:()=>live(ЗАД), вид:"tasks", открыть:x=>"editTask('"+esc(String(x.id))+"')",
   поля:x=>[x.что,x.подробно,x.исполнитель,x.объект,x.заметки&&x.заметки.map?x.заметки.map(з=>з.текст).join(" "):"",x.источник],
   п:x=>[x.срок?ru(x.срок):"", x.что, x.исполнитель].filter(Boolean).join(" · ")}
];
ДОП_РЕЕСТРЫ.forEach(р=>{ if(р.поиск) ПОИСК_РАЗДЕЛЫ.push(Object.assign({н:р.н, arr:()=>live(р.arr()), вид:р.вид, kind:р.kind}, р.поиск)); });
let _поиск="";
function найтиПоВсем(q){
  // Слова — в любом порядке и в любых полях записи (4.19), «ё» как «е».
  // Ищется и по подписи строки результата: что видно, то и находится.
  // Записи, где слова стоят подряд, как набраны, — первыми.
  const норм=v=>String(v==null?"":v).toLowerCase().replace(/ё/g,"е").replace(/\s+/g," ");
  const н=норм(q).trim(), слова=н.split(" ");
  if(н.length<2) return [];
  const из=[];
  ПОИСК_РАЗДЕЛЫ.forEach(р=>{
    const подряд=[], вразброс=[];
    (р.arr()||[]).forEach(x=>{
      const т=(р.поля(x)||[]).concat(р.п?[р.п(x)]:[]).map(норм).join("\n");
      if(т.includes(н)) подряд.push(x); else if(слова.every(с=>т.includes(с))) вразброс.push(x);
    });
    const найдено=подряд.concat(вразброс);
    if(найдено.length) из.push({раздел:р, записи:найдено});
  });
  return из;
}
function поискВвод(v){ _поиск=v; renderНайти(true); }
// Недавние запросы. Поиск идёт на каждую букву, поэтому запоминать каждое
// состояние поля нельзя — в списке оказались бы «12», «129», «1297»…
// Запрос запоминается, когда он себя оправдал: по нему открыли найденное
// или нажали Enter. Хранится на этом месте (lnk_find_recent), в обмен и
// копию не идёт — это привычки места, не данные. Последние 10, без
// повторов (без учёта регистра), свежий — первым.
const ПОИСК_НЕДАВНИХ=10, REG_ПОИСК_НЕДАВНИЕ="lnk_find_recent";
function недавниеПоиски(){
  try{ const a=JSON.parse(ХР.getItem(REG_ПОИСК_НЕДАВНИЕ)||"[]"); return Array.isArray(a)?a.filter(x=>typeof x==="string"):[]; }
  catch(e){ return []; }
}
function запомнитьПоиск(q){
  q=String(q||"").trim(); if(q.length<2) return;
  const н=q.toLowerCase();
  const сп=[q].concat(недавниеПоиски().filter(x=>x.toLowerCase()!==н)).slice(0,ПОИСК_НЕДАВНИХ);
  try{ ХР.setItem(REG_ПОИСК_НЕДАВНИЕ, JSON.stringify(сп)); }catch(e){}
}
function повторитьПоиск(i){
  const q=недавниеПоиски()[i]; if(q==null) return;
  _поиск=q; renderНайти();
}
function забытьПоиски(){
  try{ ХР.removeItem(REG_ПОИСК_НЕДАВНИЕ); }catch(e){}
  renderНайти();
}
function блокНедавнихПоисков(){
  const сп=недавниеПоиски().slice(0,5); if(!сп.length) return "";
  return `<div class="недавние"><span class="muted" style="font-size:12px">Недавние:</span>
    ${сп.map((q,i)=>`<button class="btn small" onclick="повторитьПоиск(${i})" title="Повторить поиск">${esc(q)}</button>`).join("")}
    <button class="btn small" style="opacity:.7" onclick="забытьПоиски()" title="Очистить список недавних запросов">✕ очистить</button></div>`;
}
function открытьИзПоиска(вид, kind, ид){
  if(kind) editReg(kind, ид); else if(вид==="journal") editJournal(ид); else switchView(вид);
}

// ── Календарь сроков ──────────────────────────────────────
// Все сроки на одном экране: свои задачи, работы ППР, окончание поверки,
// аттестации по методам и сроки специалистов, сроки лаборатории. Своего
// списка нет — это тот же расчёт, что у производных задач
// (производныеЗадачи), плюс свои задачи и окончание аттестаций по методам
// (их в задачах нет: там это «Прогноз аттестации»).
// Виды — день, неделя, месяц, квартал, год (просьба заказчика). Дела на
// одну дату — в порядке, указанном заказчиком: сначала работы по
// планам-графикам, затем задачи (по приоритету), затем прочие сроки, в
// конце обслуживание оборудования по ППР (ПОРЯДОК_ИСТОЧНИКОВ).
// Щелчок по дню — список дел этого дня, по делу — его карточка.
// Два состояния (3.91): раздел «Календарь сроков» (по умолчанию месяц) и
// календарь на пульте (по умолчанию неделя). Все функции календаря
// работают с «кал» — renderКалендарь переключает его по открытому виду.
// Отбор (типы, «только моё») — общий: помнится одной настройкой места.
const калКаленд={база:"", день:"", источник:"", вид:"месяц", типы:null, моё:false, ранее:false};
const калПульт={база:"", день:"", источник:"", вид:"неделя", типы:null, моё:false, ранее:false};
let кал=калКаленд;
const КАЛ_ВИДЫ=[["день","День"],["неделя","Неделя"],["месяц","Месяц"],["квартал","Квартал"],["год","Год"]];
// «Список» (повестка): дела недели по дням, без сетки — удобно на неделю и
// для печати листом. Период у него — неделя.
const КАЛ_ВИДЫ_КАЛ=КАЛ_ВИДЫ.concat([["список","Список"]]);
function периодВида(в){ return в==="список"?"неделя":(в||"месяц"); }
// Чем меньше — тем выше в списке дел одной даты. «План-график» — работы
// планов-графиков ВД, ТК, НК; неизвестный источник — между задачами и ППР.
const ПОРЯДОК_ИСТОЧНИКОВ={"Дни рождения":-1, "Отсутствия":-0.5, "План-график":0, "Внеплановые работы":0.5, "Задачи":1, "ППР":9};
function весДела(x){ const в=ПОРЯДОК_ИСТОЧНИКОВ[x.источник]; return в==null?5:в; }
function порядокДел(a,b){
  return String(a.срок).localeCompare(String(b.срок)) || весДела(a)-весДела(b) ||
    (a.приоритет==null?1:a.приоритет)-(b.приоритет==null?1:b.приоритет) ||
    String(a.что).localeCompare(String(b.что),"ru");
}
// Типы дел (3.90, п. 2 проработки, решено с заказчиком): шесть групп, по
// которым смотрят календарь. Внутри типа остаются подробные источники —
// по ним работают переход к карточке и порядок дел на дату. У каждого типа
// свой цвет (метка у дела и в легенде), отбор — флажками, несколько сразу.
const ТИПЫ_ДЕЛ=[["заметки","Заметки"],["мои","Мои задачи"],["общие","Общие задачи"],
  ["план","Работы по плану"],["внеплан","Внеплановые работы"],["сроки","Сроки"],["др","Дни рождения"],["отс","Отсутствия"]];
function типДела(x){
  switch(x.источник){
    case "Заметки": return "заметки";
    case "Задачи": return x.моя?"мои":"общие";
    case "План-график": case "ППР": case "Представление на поверку": return "план";
    case "Внеплановые работы": return "внеплан";
    case "Дни рождения": return "др";            // 3.99, 12г_дни_рождения.js
    case "Отсутствия": return "отс";             // 4.0, 14б_отсутствия.js
    default: return "сроки";     // поверка (окончание), аттестация, ПБ, допуски, лаборатория
  }
}
// диап — [с, по] вместо периода: так считается «просрочено ранее».
function календарьДела(база, вид, диап){
  вид=вид||"месяц";
  const [с,по]=диап||границыПериода(вид, база);
  const из=производныеЗадачи(вид, база, [с,по]).map(x=>Object.assign({}, x));
  // работа плана-графика «моя» — если назначена вошедшему специалисту
  из.forEach(x=>{ if(x.источник==="План-график") x.моя=входВкл() && !!x.исп && яИсполнитель({исполнитель:x.исп}); });
  ЗАД.filter(з=>живаяЗадача(з) && з.срок && з.срок>=с && з.срок<=по).forEach(з=>из.push({
    ид:"ЗД|"+з.id, источник:"Задачи", что:з.что+(з.исполнитель?(" — "+з.исполнитель):""),
    срок:з.срок, сделано:з.статус==="выполнена"||з.статус==="закрыта", куда:"tasks",
    приоритет:весПриоритета(з), приоритетТ:приоритетЗадачи(з),
    моя:мояЗадача(з), статус:з.статус, нов:новыхКомментариев(з.id), постановщик:яПостановщик(з)}));
  // Заявки подразделений (3.89) — тип «Внеплановые работы», по сроку
  делаЗаявок(с,по).forEach(з=>из.push({ид:"ЗВ|"+з.id, источник:"Внеплановые работы",
    что:"Заявка "+(з.номер||"")+": "+заявкаКратко(з)+((з.методы||[]).length?" ("+з.методы.join(", ")+")":"")+(исполнительЗаявки(з)?" — "+исполнительЗаявки(з):""),
    срок:срокЗаявки(з), сделано:з.статус==="выполнена", куда:"requests", исп:исполнительЗаявки(з),
    моя:входВкл() && яИсполнитель({исполнитель:исполнительЗаявки(з)}), нов:новыхКомментариев(з.id)}));
  // Заметки со сроком (3.88) — те, что видны этому человеку (месту)
  видимыеЗаметки().filter(з=>з.срок && з.срок>=с && з.срок<=по).forEach(з=>из.push({
    ид:"ЗМ|"+з.id, источник:"Заметки", что:String(з.текст||"").split("\n")[0].slice(0,120)+(з.видимость==="всем"?"":" 🔒"),
    срок:з.срок, сделано:!!з.сделано, когда:з.сделано||"", куда:"tasks", моя:своёЗаписи(з)}));
  live(P).forEach(c=>аттестации(c).forEach(а=>{
    if(!а.до || а.до<с || а.до>по) return;
    из.push({ид:"АТТ|"+c.id+"|"+а.метод+"|"+а.до, источник:"Аттестация",
      что:"Истекает аттестация "+[а.метод,а.уровень].filter(Boolean).join(" ")+": "+(c.вдок||c.фио),
      срок:а.до, сделано:false, куда:"people"});
  }));
  // Представление на поверку (3.90) — работа по плану: месяц представления
  // (тот же, что в заявке и плане-графике поверки: расчёт от даты окончания
  // или вписанный руками), срок — последний день месяца. Сделано — когда в
  // карточке дата поверки не раньше этого месяца (прибор поверен заново).
  const гС=Math.max(+с.slice(0,4), new Date().getFullYear()-3), гП=+по.slice(0,4);
  приборыДляЗаявки().forEach(п=>{
    for(let г=гС; г<=гП; г++){
      const мi=МЕСЯЦЫ.indexOf(месяцПрибора(п,г)); if(мi<0) continue;
      const ym=г+"-"+String(мi+1).padStart(2,"0"), срок=ymПосл(ym);
      if(срок<с || срок>по) continue;
      const сд=!!п.поверка_дата && п.поверка_дата>=ym+"-01";
      из.push({ид:"ПРЕДСТ|"+п.id+"|"+ym, источник:"Представление на поверку",
        что:"Представить на поверку: "+имяПрибораДок(п)+(п.зав?(", зав. № "+п.зав):""),
        срок, сделано:сд, когда:сд?п.поверка_дата:"", куда:"si"});
    }
  });
  // Дни рождения (3.99) — сотрудники ЛНК и контакты подразделений
  днейРожденияВПериоде(с,по).forEach(x=>из.push(x));
  // Отсутствия сотрудников (4.0) — дело в первый день отсутствия
  делаОтсутствий(с,по).forEach(x=>из.push(x));
  из.forEach(x=>{ x.тип=типДела(x); });
  return из.sort(порядокДел);
}
function открытьДелоКалендаря(ид){
  const ч=String(ид).split("|");
  if(!уходСФормы()) return;
  if(ч[0]==="ЗД"){ editTask(ч.slice(1).join("|")); return; }
  if(ч[0]==="ЗМ"){ editЗаметка(ч.slice(1).join("|")); return; }
  if(ч[0]==="ЗВ"){ открытьЗаявку(ч.slice(1).join("|")); return; }
  if(ч[0]==="СИ" && найтиПоИд(live(S),ч[1])){ editReg("si",ч[1]); return; }
  if(ч[0]==="ПРЕДСТ" && найтиПоИд(live(S),ч[1])){ окноПрибора(ч[1]); return; }
  if(["ИНСТР","ОГРПР","ЭЛБЕЗ","ПОЖБЕЗ","ПБ","КЛАСС","АТТ","А1","ОБУЧ"].includes(ч[0]) && найтиПоИд(live(P),ч[1])){ editReg("ppl",ч[1]); return; }
  if(ч[0]==="ППР"){ const п=найтиПоИд(live(ППР_ПОЗ),ч[1]); if(п) план.год=+ч[2]; switchView("plan"); return; }
  if(ч[0]==="ЛАБ"){ switchView("lab"); return; }
  if(ч[0]==="ДР" && открытьДеньРождения(ч[1], ч[2])) return;
  if((ч[0]==="ОТС"||ч[0]==="ОТП") && найтиПоИд(live(ОТС),ч[1])){ editReg("abs", ч[1]); return; }
  if(ч[0]==="ПГ"){ const п=найтиПоИд(live(ПГП),ч[1]); if(п){ пгСост.граф=п.пг; пгСост.подр=""; } switchView("pg"); return; }
  toast("Карточка не найдена");
}
const калISO=d=>new Date(Date.UTC(d.getFullYear(),d.getMonth(),d.getDate())).toISOString().slice(0,10);
function калБаза(){ return кал.база||сегодняМестн(); }
function калСдвиг(шаг){
  const d=new Date(калБаза()+"T00:00:00"), в=периодВида(кал.вид);
  if(в==="день") d.setDate(d.getDate()+шаг);
  else if(в==="неделя") d.setDate(d.getDate()+7*шаг);
  else { d.setDate(1); d.setMonth(d.getMonth()+шаг*({месяц:1,квартал:3,год:12}[в]||1)); }
  кал.база=калISO(d); кал.день="";
  renderКалендарь();
}
function калСегодня(){ кал.база=""; кал.день=""; renderКалендарь(); }
function калДень(д){ кал.день=кал.день===д?"":д; renderКалендарь(); }
function калИсточник(v){ кал.источник=v; renderКалендарь(); }
function калВид(v){ кал.вид=v; кал.день=""; renderКалендарь(); }
// Из квартала и года — в месяц или в день одним щелчком.
function калВМесяц(iso){ кал.вид="месяц"; кал.база=iso; кал.день=""; renderКалендарь(); }
function калВДень(iso){ кал.вид="день"; кал.база=iso; кал.день=""; renderКалендарь(); }
// Дела календаря списком в Excel — за период, открытый на экране (или
// за явно названный вид). Источник берётся тот же, что выбран на экране.
// Состояние — на день выгрузки: сделано / просрочено / предстоит. Своего
// расчёта нет: те же календарьДела(), что и на экране.
function exportКалендарь(вид){
  вид=периодВида(вид||кал.вид);
  const сегодня=сегодняМестн();
  const база=калБаза();
  const дела=отборДел(календарьДела(база, вид));
  const имя=имяПериода(вид, база);
  if(!дела.length){ toast("Дел нет ("+имя+") — выгружать нечего"); return; }
  const сост=x=>x.событие?(x.тип==="отс"?"отсутствие":"день рождения"):(x.сделано?"сделано":(x.срок<сегодня?"просрочено":"предстоит"));
  const типТ=к=>(ТИПЫ_ДЕЛ.find(т=>т[0]===к)||["",""])[1];
  const отбор=кал.типы||кал.моё?" — отбор":"";
  xlsxФайл("Календарь сроков "+имя+отбор+".xlsx",[{имя:"Календарь",
    колонки:[{з:"№",ш:6,тип:"число"},{з:"Срок",ш:12,тип:"дата"},{з:"Что",ш:70},{з:"Тип",ш:20},{з:"Источник",ш:16},
      {з:"Приоритет",ш:11},{з:"Состояние на "+ru(сегодня),ш:18},{з:"Выполнено",ш:12,тип:"дата"}],
    строки:дела.map((x,i)=>[i+1, x.срок, x.что, типТ(x.тип), x.источник,
      x.приоритетТ?(ПРИОРИТЕТЫ.find(п=>п[0]===x.приоритетТ)||["",""])[1]:"",
      сост(x), x.сделано&&x.когда?x.когда:""])}]);
  toast("Выгружено дел: "+дела.length+" ("+имя+")");
}
// Клетка дня: для месяца — три первых дела, для недели — все. Дело — с
// меткой цвета типа; заметку и задачу можно перетащить на другой день.
function калКлетка(iso, сп, чужая, все){
  const сегодня=сегодняМестн();
  const кл=x=>x.сделано?"сдел":(x.срок<сегодня?"прос":"");
  const пок=все?сп:сп.slice(0,3);
  return `<div class="дн${чужая?" чуж":""}${iso===сегодня?" сег":""}${iso===кал.день?" выб":""}${все?" нед":""}"
    onclick="калДень('${iso}')" ondragover="калНад(event,this)" ondragleave="калУшёл(this)" ondrop="калБросить(event,'${iso}')"
    title="${esc(сп.map(x=>x.что).join("\n"))}" data-день="${iso}">
    <div class="чис"><span>${+iso.slice(8,10)}${все?" "+МЕСЯЦЫ_РОД[+iso.slice(5,7)-1]:""}</span>${сп.length?`<span class="muted">${сп.length}</span>`:""}</div>
    ${пок.map(x=>`<div class="сб т-${x.тип} ${кл(x)}${x.приоритетТ==="высокий"?" выс":""}"${переносимоДело(x)?` draggable="true" ondragstart="калТащить(event,'${esc(x.ид)}')" title="Перетащите на другой день, чтобы перенести"`:""} data-ид="${esc(x.ид)}">${x.нов?"💬 ":""}${esc(x.что)}</div>`).join("")}
    ${сп.length>пок.length?`<div class="muted" style="font-size:11px">ещё ${сп.length-пок.length}</div>`:""}
  </div>`;
}
// Маленький месяц для квартала и года: числа, у которых есть дела, —
// с точкой (красной, если там что-то просрочено).
function калМини(с0, поДню){
  const сегодня=сегодняМестн();
  const d0=new Date(с0+"T00:00:00"), сдвиг=(d0.getDay()+6)%7;
  const [,по]=границыПериода("месяц", с0);
  const дел=Object.keys(поДню).filter(д=>д>=с0&&д<=по).reduce((n,д)=>n+поДню[д].length,0);
  const прос=Object.keys(поДню).filter(д=>д>=с0&&д<=по).reduce((n,д)=>n+поДню[д].filter(x=>!x.сделано&&x.срок<сегодня).length,0);
  const кл=[];
  for(let i=0;i<сдвиг;i++) кл.push(`<span></span>`);
  for(let d=new Date(d0); калISO(d)<=по; d.setDate(d.getDate()+1)){
    const iso=калISO(d), сп=поДню[iso]||[];
    const пр=сп.some(x=>!x.сделано&&x.срок<сегодня);
    кл.push(`<span class="мд${сп.length?(пр?" есть прос":" есть"):""}${iso===сегодня?" сег":""}${iso===кал.день?" выб":""}"
      ${сп.length?`onclick="event.stopPropagation();калДень('${iso}')" title="${esc(сп.map(x=>x.что).join("\n"))}"`:""}>${d.getDate()}</span>`);
  }
  return `<div class="мини">
    <div class="минишап" onclick="калВМесяц('${с0}')" title="Открыть месяц">${МЕСЯЦЫ[d0.getMonth()]} ${d0.getFullYear()}
      <span class="muted">${дел?("дел: "+дел):""}${прос?` · <b style="color:var(--danger)">просрочено: ${прос}</b>`:""}</span></div>
    <div class="минисетка">${["пн","вт","ср","чт","пт","сб","вс"].map(x=>`<span class="шап">${x}</span>`).join("")}${кл.join("")}</div>
  </div>`;
}
function строкаДелаКал(x, сегодня){
  return `<div class="pr калдело т-${x.тип}" onclick="открытьДелоКалендаря('${esc(x.ид)}')" data-ид="${esc(x.ид)}">
      <span class="калметка" title="${esc((ТИПЫ_ДЕЛ.find(т=>т[0]===x.тип)||["",""])[1])}"></span>
      <span style="min-width:84px">${ru(x.срок)}</span>
      ${x.событие?`<span class="st new">${x.срок===сегодня?"сегодня":(x.тип==="отс"?"отсутствие":"день рождения")}</span>`
        :`<span class="st ${x.сделано?"ok":(x.срок<сегодня?"bad":"new")}">${x.сделано?"сделано":(x.срок<сегодня?"просрочено":esc(x.источник))}</span>`}
      <span style="flex:1">${esc(x.что)}${x.приоритетТ==="высокий"?` <span class="st bad">▲ высокий</span>`:(x.приоритетТ==="низкий"?` <span class="st new">▽ низкий</span>`:"")}${x.нов?` <span class="st warn">💬 ${x.нов}</span>`:""}</span>
      ${действияДела(x)}
      <span class="muted">${esc(x.источник)}</span></div>`;
}
function renderКалендарь(){
  const наПульте=curView==="dash";
  кал=наПульте?калПульт:калКаленд;
  const цель=наПульте?document.getElementById("пультКал"):document.getElementById("main");
  if(!цель) return;
  if(!наПульте) _возвратВПроверку=false;
  const сегодня=сегодняМестн();
  const вид=кал.вид||"месяц", пв=периодВида(вид);
  const база=калБаза();
  const [с,по]=границыПериода(пв, база);
  const всеДела=календарьДела(база, пв);
  const счёт={}; всеДела.forEach(x=>{ if(!кал.моё || x.моя) счёт[x.тип]=(счёт[x.тип]||0)+1; });
  const дела=отборДел(всеДела);
  const ранее=просроченоРанее(с);
  const поДню={}; дела.forEach(x=>(поДню[x.срок]=поДню[x.срок]||[]).push(x));
  const шапкаНедели=["пн","вт","ср","чт","пт","сб","вс"].map(x=>`<div class="шап">${x}</div>`).join("");
  let сетка="";
  if(вид==="месяц"){
    const d0=new Date(с+"T00:00:00"); const сдвиг=(d0.getDay()+6)%7;
    const клетки=[];
    for(let i=0;i<42;i++){
      const d=new Date(d0); d.setDate(1-сдвиг+i);
      const iso=калISO(d);
      if(i>=35 && iso>по) break;
      клетки.push(калКлетка(iso, поДню[iso]||[], iso<с||iso>по, false));
    }
    сетка=`<div class="кал">${шапкаНедели}${клетки.join("")}</div>`;
  } else if(вид==="неделя"){
    const клетки=[];
    for(let d=new Date(с+"T00:00:00"); калISO(d)<=по; d.setDate(d.getDate()+1)){
      const iso=калISO(d); клетки.push(калКлетка(iso, поДню[iso]||[], false, true)); }
    сетка=`<div class="кал">${шапкаНедели}${клетки.join("")}</div>`;
  } else if(вид==="квартал"||вид==="год"){
    const мес=[];
    for(let d=new Date(с+"T00:00:00"); калISO(d)<=по; d.setMonth(d.getMonth()+1)) мес.push(калISO(d));
    сетка=`<div class="минимесяцы${вид==="год"?" год":""}">${мес.map(м=>калМини(м,поДню)).join("")}</div>`;
  }
  const список=кал.день?(поДню[кал.день]||[]):дела;
  const просрочено=дела.filter(x=>!x.сделано && x.срок<сегодня).length;
  const период=вид==="день"?("на "+ru(с)+", "+["воскресенье","понедельник","вторник","среда","четверг","пятница","суббота"][new Date(с+"T00:00:00").getDay()])
    :имяПериода(пв, база);
  let пред="";
  const строки=список.map(x=>{
    const дата=(вид!=="день" && !кал.день && x.срок!==пред)?`<div class="калдата" onclick="калВДень('${esc(x.срок)}')" title="Открыть день">${ru(x.срок)}</div>`:"";
    пред=x.срок;
    return дата+строкаДелаКал(x, сегодня); }).join("");
  // Выбранный день: добавить на эту дату и нагрузка дня (работы по плану и
  // заявкам — сколько из них без исполнителя; у ППР исполнителя нет вовсе).
  const деньВыбран=кал.день||(вид==="день"?с:"");
  const работыДня=деньВыбран?(поДню[деньВыбран]||[]).filter(x=>!x.сделано&&(x.источник==="План-график"||x.источник==="Внеплановые работы")):[];
  const безИсп=работыДня.filter(x=>!x.исп).length;
  const все=!кал.типы;
  const легенда=`<div class="калтипы noprint">
      ${ТИПЫ_ДЕЛ.map(([к,т])=>`<label class="калтип т-${к}" title="Показывать: ${esc(т)}"><input type="checkbox" ${все||кал.типы.indexOf(к)>=0?"checked":""} onchange="калТип('${к}')">
        <span class="калметка"></span>${esc(т)} <span class="muted">${счёт[к]||0}</span></label>`).join("")}
      <label class="калтип калмоё" title="${входВкл()?"Мои задачи, мои заметки, работы и заявки, где исполнитель — вы":"Задачи этого места и свои заметки (вход в программу выключен)"}"><input type="checkbox" ${кал.моё?"checked":""} onchange="калМоё()"> только моё</label>
      ${!все?`<button class="btn small" onclick="калВсеТипы()">все типы</button>`:""}
    </div>`;
  const кнВидов=КАЛ_ВИДЫ_КАЛ.map(([v,т])=>`<button class="btn${вид===v?" on":""}" onclick="калВид('${v}')">${т}</button>`).join("");
  const кнСдвиг=`<button class="btn" onclick="калСдвиг(-1)" title="Предыдущий период">‹</button>
        <button class="btn" onclick="калСегодня()">Сегодня</button>
        <button class="btn" onclick="калСдвиг(1)" title="Следующий период">›</button>`;
  const шапка=наПульте?`<div class="калпанель"><h3>▦ Календарь</h3>
      <span class="sub">${esc(период)} · дел: <b>${дела.length}</b>${просрочено?` · просрочено: <b style="color:var(--danger)">${просрочено}</b>`:""}</span>
      <span class="spring"></span>
      <div class="seg">${кнВидов}</div><div class="seg">${кнСдвиг}</div>
      <button class="btn" onclick="калКаленд.вид=калПульт.вид;калКаленд.база=калПульт.база;калКаленд.день=калПульт.день;switchView('calendar')" title="Открыть этот же период в разделе «Календарь сроков»">⤢</button></div>`
    :`${printHead("Календарь сроков", период+" · дел: "+дела.length)}
    <div class="head"><h2>Календарь сроков</h2>
      <span class="sub">${esc(период)} · дел: <b>${дела.length}</b>${просрочено?` · просрочено: <b style="color:var(--danger)">${просрочено}</b>`:""}</span>
      <div class="seg" style="margin-left:auto">${кнВидов}</div>
      <div class="seg">${кнСдвиг}</div>
      <button class="btn" onclick="exportКалендарь()" title="Дела открытого периода списком в Excel — с учётом отбора">▤ Excel</button>
      <button class="btn" onclick="window.print()" title="Дела открытого периода листом — удобнее в виде «Список»">⎙ Печать</button>
      <button class="btn" onclick="подготовкаИзКалендаря()" title="Что понадобится для работ этого периода: приборы, документы, кто может провести">☑ Подготовка</button>
    </div>`;
  цель.innerHTML=`
    ${шапка}
    ${легенда}
    ${ранее.length?`<div class="калранее noprint" onclick="калРанее()" title="Несделанное со сроком до начала открытого периода">
      ⚠ Просрочено ранее: <b>${ранее.length}</b> — ${кал.ранее?"скрыть":"показать"}
      <span class="muted">${просроченоПоВидам(ранее).map(x=>x.т+" "+x.n).join(" · ")}</span></div>
      ${кал.ранее?`<div class="card" style="padding:10px 18px"><div class="plist">${ранее.map(x=>строкаДелаКал(x, сегодня)).join("")}</div></div>`:""}`:""}
    ${сетка?`<div class="card" style="padding:14px">${сетка}
      <div class="note справ калпоясн" data-куда=".калтипы" style="margin:8px 0 0">Метка слева — тип дела; красный текст — срок прошёл, а дело не сделано; бледное — сделано.
        Заметку и задачу можно перетащить на другой день — это перенос срока (у задачи — с причиной). У работ ППР срок —
        последний день месяца (точной даты в плане нет).</div></div>`:""}
    <div class="card" style="padding:14px 18px">
      <div class="калденьшап"><div class="grp" style="padding-left:0">${кал.день?("Дела на "+ru(кал.день)):("Все дела — "+esc(период))} — ${список.length}</div>
        ${деньВыбран?`<span class="spring"></span>
          <button class="btn small" onclick="калДобавить('заметка')">＋ Заметка на ${esc(ru(деньВыбран))}</button>
          <button class="btn small" onclick="калДобавить('задача')">${яНачальник()?"＋ Задача":"＋ Проект задачи"} на ${esc(ru(деньВыбран))}</button>`:""}</div>
      ${деньВыбран&&работыДня.length?`<div class="note" style="margin:0 0 8px">Работ на день: <b>${работыДня.length}</b>${безИсп?`, без исполнителя: <b style="color:var(--danger)">${безИсп}</b>`:", у всех назначен исполнитель"}.</div>`:""}
      <div class="note справ калпоясн" data-куда=".калденьшап .grp" style="margin:0 0 8px">Порядок дел на одну дату: работы по планам-графикам, внеплановые работы, задачи
        (по приоритету), прочие сроки, в конце — обслуживание оборудования по ППР. Отметить можно прямо здесь:
        заметку, задачу, работу ППР и плана-графика${деньВыбран?"":"; выберите день, чтобы добавить на него заметку или задачу"}.</div>
      <div class="plist">${строки||`<div class="note">Дел нет.</div>`}</div>
    </div>`;
}
// Отбор (флажки типов и «только моё») — привычка места: помнится между
// запусками (lnk_cal, настройка места, едет при переезде).
const REG_КАЛ="lnk_cal";
(function(){ try{ const o=JSON.parse(ХР.getItem(REG_КАЛ)||"null");
  if(o){ const т=Array.isArray(o.типы)?o.типы.filter(к=>ТИПЫ_ДЕЛ.some(т=>т[0]===к)):null;
    [калКаленд,калПульт].forEach(к=>{ к.типы=т; к.моё=!!o.моё; }); } }catch(e){} })();
function калЗапомнить(){
  [калКаленд,калПульт].forEach(к=>{ к.типы=кал.типы; к.моё=кал.моё; });
  try{ ХР.setItem(REG_КАЛ, JSON.stringify({типы:кал.типы||null, моё:!!кал.моё})); }catch(e){} }
function отборДел(сп){
  return сп.filter(x=>(!кал.типы || кал.типы.indexOf(x.тип)>=0) && (!кал.моё || x.моя));
}
function калТип(к){
  const все=ТИПЫ_ДЕЛ.map(т=>т[0]);
  const н=new Set(кал.типы||все);
  if(н.has(к)) н.delete(к); else н.add(к);
  кал.типы=н.size===все.length?null:все.filter(x=>н.has(x));
  калЗапомнить(); renderКалендарь();
}
function калВсеТипы(){ кал.типы=null; калЗапомнить(); renderКалендарь(); }
function калМоё(){ кал.моё=!кал.моё; калЗапомнить(); renderКалендарь(); }
function калРанее(){ кал.ранее=!кал.ранее; renderКалендарь(); }
// Просроченное из прошлых периодов: несделанное со сроком до начала
// открытого периода (и до сегодня) — в сетке его не видно, а сделать надо.
function просроченоРанее(с){
  const сег=сегодняМестн(), гр=с<сег?с:сег;
  const d=new Date(гр+"T00:00:00"); d.setDate(d.getDate()-1);
  return безПовторовПрибора(отборДел(календарьДела(null, null, ["2000-01-01", калISO(d)])).filter(x=>!x.сделано));
}
// ── Отметка прямо в календаре ──────────────────────────────
// Те же действия, что в своих разделах, теми же функциями: заметка —
// «сделано»; задача — принять, выполнить, принять работу (как в задаче);
// работа ППР и плана-графика — отметка о выполнении сегодняшней датой
// (как в плане), только за прошедший и текущий месяц.
function текущийYM(){ return сегодняМестн().slice(0,7); }
function действияДела(x){
  const b=(т,что,т2)=>`<button class="btn small калдейст" type="button" title="${esc(т2||"")}" onclick="event.stopPropagation();калОтметить('${esc(x.ид)}','${что}')">${т}</button>`;
  const ч=String(x.ид).split("|");
  if(ч[0]==="ЗМ" && x.моя) return x.сделано?b("↺","снять","Снять отметку «сделано»"):b("✓ сделано","сделано");
  if(ч[0]==="ЗД"){
    if(x.статус==="назначена") return b("Принять","принята","Принять задачу в работу");
    if(x.статус==="принята"||x.статус==="доработка") return b("✓ Выполнено","выполнена","Отметить выполненной");
    if(x.статус==="выполнена" && x.постановщик) return b("Принять работу","закрыта");
    return "";
  }
  if(ч[0]==="ППР"){
    const ym=x.год+"-"+String(x.мес).padStart(2,"0");
    if(x.сделано) return b("↺","снять","Снять отметку о выполнении");
    return ym<=текущийYM()?b("✓ выполнено","отметить","Отметить выполненной сегодняшней датой — как в плане ППР"):"";
  }
  if(ч[0]==="ПГ"){
    if(x.сделано) return x.замером?"":b("↺","снять","Снять отметку о выполнении");
    return x.ym<=текущийYM()?b("✓ выполнено","отметить","Отметить выполненной сегодняшней датой — как в плане-графике"):"";
  }
  return "";
}
function калОтметить(ид, что){
  const ч=String(ид).split("|"), id=ч.slice(1).join("|");
  if(ч[0]==="ЗМ"){
    const з=найтиПоИд(ЗАМ,id); if(!з || !своёЗаписи(з)) return;
    з.сделано=что==="сделано"?сегодняМестн():""; з.изменено=new Date().toISOString(); з.место=getWS().код;
    saveReg(REG_ЗАМ,ЗАМ);
  } else if(ч[0]==="ЗД"){
    if(["принята","выполнена","закрыта"].indexOf(что)<0) return;
    ходЗадачи(id, что, true);
  } else if(ч[0]==="ППР"){
    const п=найтиПоИд(live(ППР_ПОЗ),ч[1]); if(!п) return;
    const есть=!!отметка(п,+ч[2],+ч[3]);
    if((что==="отметить")===есть) return;        // уже в нужном состоянии
    отметить(ч[1], +ч[2], +ч[3], "", true);
  } else if(ч[0]==="ПГ"){
    const п=найтиПоИд(live(ПГП),ч[1]); if(!п) return;
    if(что==="снять") снятьОтметкуПГ(ч[1], ч[2], true);
    else if(!отметкаПГ(п,ч[2])) отметитьПГ(ч[1], ч[2], сегодняМестн(), true);
  } else return;
  renderКалендарь();
}
// ── Перенос перетаскиванием (месяц и неделя) ──────────────
// Заметка (своя) — сразу. Задача — с причиной: перенос обязан сохранять
// первый срок и причину (перенести()), иначе отчёт «в срок» врал бы.
function переносимоДело(x){
  if(x.сделано) return false;
  const т=String(x.ид).split("|")[0];
  return (т==="ЗМ" && x.моя) || т==="ЗД";
}
function калПеренести(ид, iso){
  const ч=String(ид).split("|"), id=ч.slice(1).join("|");
  if(!/^\d{4}-\d{2}-\d{2}$/.test(iso||"")) return false;
  if(ч[0]==="ЗМ"){
    const з=найтиПоИд(ЗАМ,id); if(!з || !своёЗаписи(з) || з.срок===iso) return false;
    з.срок=iso; з.изменено=new Date().toISOString(); з.место=getWS().код;
    saveReg(REG_ЗАМ,ЗАМ); renderКалендарь(); toast("Заметка перенесена на "+ru(iso)); return true;
  }
  if(ч[0]==="ЗД"){
    const з=ЗАД.find(x=>x.id===id); if(!з || з.срок===iso) return false;
    const п=prompt("Перенести «"+(з.что||"")+"» с "+ru(з.срок)+" на "+ru(iso)+".\n\nПричина переноса (можно пропустить):","");
    if(п===null) return false;
    перенести(id, iso, п); renderКалендарь(); toast("Срок перенесён на "+ru(iso)); return true;
  }
  return false;
}
let _калТащу=null;
function калТащить(e, ид){ _калТащу=ид; try{ e.dataTransfer.setData("text/plain",ид); e.dataTransfer.effectAllowed="move"; }catch(x){} e.stopPropagation(); }
function калНад(e, эл){ if(!_калТащу) return; e.preventDefault(); эл.classList.add("бросить"); }
function калУшёл(эл){ эл.classList.remove("бросить"); }
function калБросить(e, iso){
  e.preventDefault(); e.stopPropagation();
  const ид=_калТащу||(e.dataTransfer&&e.dataTransfer.getData("text/plain")); _калТащу=null;
  if(ид) калПеренести(ид, iso); else renderКалендарь();
}
// ── Добавить из календаря на выбранный день ───────────────
// После сохранения — обратно в календарь (возврат как из проверки).
function калДобавить(что){
  const д=кал.день||калБаза();
  if(!уходСФормы()) return;
  _возвратВПроверку=curView==="dash"?"dash":"calendar";
  if(что==="заметка") editЗаметка("", д); else editTask("", {срок:д});
}
function renderНайти(толькоРезультат){
  curView="find";
  document.querySelectorAll(".nav").forEach(n=>n.classList.toggle("on",n.dataset.view==="find"));
  const гр=найтиПоВсем(_поиск);
  const всего=гр.reduce((n,г)=>n+г.записи.length,0);
  const тело=(_поиск.trim().length<2)
    ? `${блокНедавнихПоисков()}<div class="note">Введите хотя бы два знака. Ищу по журналу, объектам, приборам,
        специалистам, подразделениям, норм. документам, помещениям и задачам — сразу по всем.
        Запрос попадает в недавние, когда по нему открыли найденное или нажали Enter.</div>`
    : (всего
      ? гр.map(г=>`<div style="margin-top:10px">
          <div class="grp" style="padding-left:0">${esc(г.раздел.н)} — ${г.записи.length}</div>
          ${г.записи.slice(0,20).map(x=>`<a class="pr" href="#" onclick="event.preventDefault();${г.раздел.открыть?г.раздел.открыть(x):("открытьИзПоиска('"+г.раздел.вид+"','"+(г.раздел.kind||"")+"','"+esc(String(x.id))+"')")}"
            title="Открыть ${г.раздел.н.toLowerCase()}">
            <span class="g" style="white-space:normal">${esc(г.раздел.п(x)||"(без названия)")}</span>
            <span class="st" style="color:var(--brand)">открыть →</span></a>`).join("")}
          ${г.записи.length>20?`<div class="note" style="margin:2px 0 0">… и ещё ${г.записи.length-20};
            уточните запрос</div>`:""}
        </div>`).join("")
      : `<div class="note">Ничего не нашлось.</div>`);
  if(толькоРезультат && document.getElementById("поискРез")){
    document.getElementById("поискРез").innerHTML=тело;
    const с=document.getElementById("поискСчёт"); if(с) с.textContent=всего;
    return;
  }
  document.getElementById("main").innerHTML=`
    <div class="head"><h2>Поиск по базе</h2><span class="sub">найдено: <b id="поискСчёт">${всего}</b></span></div>
    <div class="card" style="padding:20px">
      <div class="search"><span class="ic">⌕</span>
        <input id="поискQ" placeholder="Заводской номер, фамилия, ГОСТ, № акта, объект…"
          value="${esc(_поиск)}" oninput="поискВвод(this.value)"
          onkeydown="if(event.key==='Enter'){ запомнитьПоиск(this.value); }">
        <span class="searchX" onclick="очиститьПоиск()" style="display:${_поиск?"block":"none"}" title="Очистить поиск">✕</span>
        <span class="searchRec" onclick="показатьНедавние()" title="Недавние поиски">⌄</span>
        <div class="недавние-дроп" id="недавниеДроп" style="display:none">${блокНедавнихПоисков()}</div>
      </div>
      <div id="поискРез">${тело}</div>
    </div>`;
  // Открыли найденное — запрос себя оправдал. Перехват в фазе захвата:
  // обработчик строки сам перерисовывает #main, но _поиск к этому моменту
  // ещё тот, по которому нашли.
  document.getElementById("поискРез").addEventListener("click",e=>{
    if(e.target.closest(".pr")) запомнитьПоиск(_поиск);
  },true);
  const q=document.getElementById("поискQ");
  if(q){ q.focus(); q.setSelectionRange(q.value.length,q.value.length); }
  // Закрыть дроп при клике вне его
  document.addEventListener("click",очитьНедавниеДроп,true);
}
function очиститьПоиск(){
  _поиск=""; renderНайти();
}
function показатьНедавние(){
  const др=document.getElementById("недавниеДроп");
  if(!др) return;
  др.style.display=др.style.display==="none"?"block":"none";
}
function очитьНедавниеДроп(e){
  const др=document.getElementById("недавниеДроп");
  if(др && др.style.display==="block" && !др.contains(e.target) && !e.target.classList.contains("searchRec")){
    др.style.display="none";
  }
}
// Ctrl+K — открыть поиск с клавиатуры (в Chrome страница это сочетание
// получает, поэтому preventDefault работает; F3 и Ctrl+F не трогаю —
// они ищут по видимой странице, это другая задача).
// Ctrl+S в форме — то же, что кнопка «✓ Сохранить» этой формы (ищется
// по самой кнопке, а не по виду: так не надо помнить десяток функций
// сохранения). Вне форм сочетание остаётся браузеру. «ы» — та же клавиша в
// русской раскладке: e.key там кириллический, поэтому смотрю и e.code.
document.addEventListener("keydown",e=>{
  if(!(e.ctrlKey||e.metaKey) || e.altKey || !(e.code==="KeyS" || /^[sSыЫ]$/.test(e.key))) return;
  if(ВИДЫ_С_ФОРМОЙ.indexOf(curView)<0) return;
  const кн=[...document.querySelectorAll("#main button.btn.primary")].find(b=>/Сохранить|Добавить части/.test(b.textContent) && b.offsetParent!==null);
  if(!кн) return;
  e.preventDefault();
  if(document.activeElement && document.activeElement.blur) document.activeElement.blur();   // дописанное поле — в его значение
  кн.click();
});
// Ручная разметка в любом поле ввода (указание заказчика): Ctrl+Shift+
// Пробел — жёсткий пробел «^_» (то же сочетание, что в Word), Shift+Enter
// в однострочном поле — «с новой строки» «^/» (в многострочном Enter и так
// переводит строку). Вставляется видимой разметкой, а не невидимым знаком —
// так видно, где она стоит; в документ уходит неразрывный пробел и перевод
// строки (разметкаВвода). Работает и в редактируемом тексте акта.
function вставитьРазметку(эл, с){
  if(!эл) return false;
  if(эл.isContentEditable){ document.execCommand("insertText", false, с); return true; }
  if(!(эл.tagName==="TEXTAREA" || (эл.tagName==="INPUT" && /^(text|search|)$/.test(эл.type||"")))) return false;
  const a=эл.selectionStart==null?эл.value.length:эл.selectionStart, b=эл.selectionEnd==null?a:эл.selectionEnd;
  эл.value=эл.value.slice(0,a)+с+эл.value.slice(b);
  try{ эл.selectionStart=эл.selectionEnd=a+с.length; }catch(e){}
  эл.dispatchEvent(new Event("input",{bubbles:true}));
  return true;
}
document.addEventListener("keydown",e=>{
  const эл=document.activeElement;
  if(e.code==="Space" && (e.ctrlKey||e.metaKey) && e.shiftKey && !e.altKey){
    if(вставитьРазметку(эл,"^_")) e.preventDefault();
  } else if(e.key==="Enter" && e.shiftKey && !e.ctrlKey && !e.altKey && эл && эл.tagName==="INPUT"){
    if(вставитьРазметку(эл,"^/")) e.preventDefault();
  }
});
// Alt+← / Alt+→ в форме записи журнала и карточки справочника — соседняя
// запись списка (те же кнопки «◀ ▶» в шапке формы). В других видах сочетание
// остаётся браузеру.
document.addEventListener("keydown",e=>{
  if(!e.altKey || e.ctrlKey || e.metaKey || e.shiftKey || (curView!=="edit" && curView!=="regedit")) return;
  if(e.key!=="ArrowLeft" && e.key!=="ArrowRight") return;
  e.preventDefault();
  if(document.activeElement && document.activeElement.blur) document.activeElement.blur();
  листатьНаШаг(e.key==="ArrowLeft"?-1:1);
});
document.addEventListener("keydown",e=>{
  if((e.ctrlKey||e.metaKey) && (e.key==="k"||e.key==="K")){
    e.preventDefault(); if(уходСФормы()){ _возвратВПроверку=false; renderНайти(); }
  }
});

function switchView(v){
  // «раздел:вкладка» — открыть раздел на нужной вкладке (3.93)
  if(String(v).indexOf(":")>0){ const ч=String(v).split(":"); if(curView!==ч[0] && !уходСФормы()) return; ВКЛ_РАЗДЕЛА[ч[0]]=ч[1]; v=ч[0]; }
  if(v!==curView && !уходСФормы()) return;
  if(_возвратВПроверку && ВИДЫ_С_ФОРМОЙ.indexOf(curView)>=0) v=typeof _возвратВПроверку==="string"?_возвратВПроверку:"check";
  delete ВКЛ_ДЕЙСТВИЕ[v];
  curView=v; query=_навЗапрос!=null?_навЗапрос:""; _актИзЗаписи=null;
  document.querySelectorAll(".nav").forEach(n=>n.classList.toggle("on",n.dataset.view===v));
  скрытьТопПоиск();
  ({dash:renderDash,find:renderНайти,journal:renderJournal,objects:renderObjects,si:renderSi,people:renderPeople,managers:renderManagers,docs:renderDocs,exchange:renderExchange,plan:renderPlan,check:renderCheck,podr:renderPodr,nd:renderNd,premises:renderPremises,lab:renderLab,tasks:renderTasks,passport:renderПаспорт,metod:renderMetod,calendar:renderКалендарь,setup:renderМастер,siissue:renderВыдачаСИ,vibro:renderВибрация,vibronorm:renderНормыВибр,smk:renderСМК,ideas:renderПредложения,requests:renderЗаявки,reqedit:renderЗаявки,filesort:renderРаскладка,pg:renderПГ,pgedit:renderПГ,week:renderПланНедели,weekedit:renderПланНедели,month:renderПланМесяца,prot:()=>_прот?открытьПротокол(_прот.zid,_прот.м,_прот.ф):renderJournal(),
    vibrocard:()=>открытьКартуВибрации(_картаВибр),vibroizm:()=>открытьКартуВибрации(_картаВибр),
    vibroprint:()=>печатьКартВибрации(_печатьВибр),certsheet:renderЛистУдостоверений,guide:renderРуководство,labels:renderБирки,prep:renderПодготовка,contacts:renderКонтакты,absence:renderОтсутствия}[v]
    ||(()=>renderPlaceholder(v==="docs"?"Акты и протоколы":"ППР",
       v==="docs"?"Формирование документов по записям журнала — следующий шаг.":"Плановые и внеплановые работы — следующий шаг.")))();
  // Показать верхнее поле поиска для разделов, где он нужен.
  const топНазвания={journal:"Поиск: объект, № акта, зав. №, метод…",objects:"Поиск: наименование, зав. №, тип…",si:"Поиск: наименование, тип, метод…",tasks:"Поиск по задаче или исполнителю…",vibro:"Поиск по номеру, наименованию, двигателю…",nd:"Поиск: номер, наименование…",premises:"Поиск по номеру, наименованию…",podr:"Поиск по названию…",contacts:"ФИО, телефон, подразделение…",ideas:"Поиск…",requests:"Номер, подразделение, объект…",pg:"Поиск по наименованию, методам…",week:"Поиск: мероприятие, ответственный, исполнитель…",find:"Заводской номер, фамилия, ГОСТ, № акта, объект…"};
  if(топНазвания[v]) показатьТопПоиск(v,топНазвания[v]);
  if(МЕНЮ_РОДИТЕЛЬ[v]) подсветитьМеню(v);
  _инфоЗакреп=null; инфоСкрыть(); справВИконки();
}
// Пункт меню открывает раздел на той вкладке, где его оставили, — и
// вкладку-страницу тоже («Файлы по папкам», «Бирки», «Акты»). Только из
// меню: «Сохранить» и прочие переходы ведут, как раньше, в сам список.
document.getElementById("side").addEventListener("click",e=>{const b=e.target.closest(".nav");if(b){ _возвратВПроверку=false;
  const в=b.dataset.view;
  if(в!==curView && ВКЛ_ДЕЙСТВИЕ[в]){
    if(!уходСФормы()) return;
    if(вклПеренаправить(в)){ подсветитьМеню(в); return; }
  }
  switchView(в); }});

