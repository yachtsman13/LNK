// ── План на неделю (этап 1: разделы, мероприятия, сохранение) ─────────
// ТЗ — ИЗМЕНЕНИЯ_4.0_ПЛАН_НЕДЕЛЯ.md, бланк — образец заказчика
// «ТЗ/образцы/План на неделю.docx»: 7 разделов, колонки «№ п/п /
// Наименование мероприятий / Ответственный / Исполнитель / Срок /
// Отметка о выполнении».
//
// Здесь только РУЧНОЙ план: разделы бланка, мероприятия, сохранение.
// Наполнение из планов-графиков, ППР, задач и заявок, подзадачи НК/ВД/ТК,
// ответственные с учётом отсутствий, выгрузка в Word и утверждение
// подписью — этапы 2–5. Их здесь нет намеренно: сначала должен заработать
// сам план, иначе проверять будет нечего.
const REG_ПЛАН_НЕД="lnk_plan_week";
let ПЛАН_НЕД=[];
let _план=null;                 // план, открытый в форме (копия записи)
// Разделы — в порядке БЛАНКА заказчика, а не перечня ТЗ: в бланке первым
// идёт спортивная работа. Названия редактируемые, раздел можно добавить и
// убрать — у подразделений бланк может отличаться.
const ПЛАН_РАЗДЕЛЫ_ОБРАЗЦА=[
  "Мероприятия спортивной работы",
  "Эксплуатационно-технические мероприятия",
  "Мероприятия по пожарной безопасности, безопасности и охране труда",
  "Мероприятия в сфере правового обеспечения",
  "Организационные и контрольные мероприятия",
  "Отчетные материалы",
  "Прочие мероприятия"
];
// Состояние плана. Утверждение подписью — этап 5, поэтому пока это просто
// пометка, которую ставят руками.
const ПЛАН_СОСТ={черновик:{т:"Черновик",к:""}, на_утверждении:{т:"На утверждении",к:"work"},
  утверждён:{т:"Утверждён",к:"ok"}};
function состПлана(п){ return ПЛАН_СОСТ[(п&&п.статус)||"черновик"]||ПЛАН_СОСТ.черновик; }
// Нумерация бланка: разделы — римскими цифрами, пункты — «номер раздела и
// порядок внутри» (раздел V, третье мероприятие → 5.3).
const ПЛАН_РИМ=[[10,"X"],[9,"IX"],[5,"V"],[4,"IV"],[1,"I"]];
function планРим(n){ let s="", x=+n||0; ПЛАН_РИМ.forEach(([з,б])=>{ while(x>=з){ s+=б; x-=з; } }); return s; }
ДОП_РЕЕСТРЫ.push({поле:"планы_недели", ключ:REG_ПЛАН_НЕД, н:"Планы на неделю", вид:"week",
  arr:()=>ПЛАН_НЕД, set:v=>{ ПЛАН_НЕД=v; },
  п:x=>[неделяТекст(x), x.подр].filter(Boolean).join(" · "),
  поиск:{поля:x=>[неделяТекст(x), x.подр].concat(планТексты(x)),
    п:x=>[неделяТекст(x), x.подр].filter(Boolean).join(" · "),
    открыть:x=>"открытьПланНедели('"+esc(String(x.id))+"')"}});
// Всё, по чему план находится поиском: разделы, мероприятия, кто отвечает.
function планТексты(п){
  const из=[];
  ((п&&п.разделы)||[]).forEach(р=>{
    из.push(р.наименование||"");
    (р.пункты||[]).forEach(пт=>из.push(пт.что||"", пт.ответственный||"", пт.исполнитель||"", пт.отметка||""));
  });
  return из.filter(Boolean);
}

// ── Неделя плана ────────────────────────────────────────────
// Рабочая неделя — понедельник–пятница: суббота и воскресенье в бланке не
// печатаются, поэтому и в плане их нет. Даты выставляются сами.
function планISO(d){
  return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
}
function границыНедели(iso){
  const д=/^\d{4}-\d{2}-\d{2}$/.test(String(iso||""))?iso:сегодняМестн();
  const d=new Date(д+"T00:00:00");
  d.setDate(d.getDate()-((d.getDay()+6)%7));      // 0 — понедельник
  const пн=планISO(d);
  d.setDate(d.getDate()+4);
  return [пн, планISO(d)];
}
function неделяТекст(п){
  if(!п || !п.неделя_с) return "неделя не задана";
  return "с "+ru(п.неделя_с)+" по "+ru(п.неделя_по||п.неделя_с);
}
function планМероприятий(п){
  return ((п&&п.разделы)||[]).reduce((n,р)=>n+((р.пункты||[]).length),0);
}

// ── Список планов ───────────────────────────────────────────
function рядыПланов(){
  const q=String(query||"").toLowerCase();
  return live(ПЛАН_НЕД)
    .filter(п=>!q || [неделяТекст(п), п.подр].concat(планТексты(п)).join(" ").toLowerCase().includes(q))
    .sort((a,b)=>String(b.неделя_с||"").localeCompare(String(a.неделя_с||"")));
}
// Одна функция на два вида: switchView ведёт сюда и «week», и «weekedit»,
// поэтому форма открывается отсюда же, а не отдельной точкой входа.
function renderПланНедели(){
  if(curView==="weekedit" && _план) renderФормаПлана();
  else renderСписокПланов();
}
function renderСписокПланов(){
  curView="week";
  document.querySelectorAll(".nav").forEach(n=>n.classList.toggle("on",n.dataset.view==="week"));
  const rows=рядыПланов();
  const body=rows.length?rows.map(п=>{ const с=состПлана(п);
    return `<tr data-id="${esc(п.id)}" onclick="открытьПланНедели('${esc(п.id)}')">
      <td class="num"><b>${esc(неделяТекст(п))}</b><br><span class="muted">${esc(п.автор||"")}</span></td>
      <td>${esc(п.подр||"")||'<span class="muted">—</span>'}</td>
      <td class="num">${(п.разделы||[]).length}</td>
      <td class="num">${планМероприятий(п)}</td>
      <td><span class="st ${с.к}">${esc(с.т)}</span></td></tr>`; }).join("")
    :`<tr><td colspan="5" class="empty">${live(ПЛАН_НЕД).length?"Ничего не найдено.":"Планов пока нет — «＋ План на неделю»."}</td></tr>`;
  document.getElementById("main").innerHTML=`
    ${printHead("План на неделю", "планов "+rows.length)}
    <div class="head"><h2>План на неделю</h2><span class="sub">мероприятия подразделения по разделам бланка · ${rows.length} из ${live(ПЛАН_НЕД).length}</span>
      <div class="search"><span class="ic">⌕</span><input id="q" placeholder="Неделя, подразделение, мероприятие…" value="${esc(query)}"></div>
      <div class="spring"></div>
      <button class="btn primary" onclick="открытьПланНедели('')">＋ План на неделю</button>
      <button class="btn" onclick="window.print()">⎙ Печать / PDF</button></div>
    <div class="card"><div class="tblwrap"><table data-список="week">
      <thead><tr><th style="width:210px">Неделя</th><th>Структурное подразделение</th>
        <th style="width:100px">Разделов</th><th style="width:120px">Мероприятий</th><th style="width:150px">Состояние</th></tr></thead>
      <tbody>${body}</tbody></table></div></div>
    <div class="note справ">План на неделю — мероприятия подразделения по разделам бланка заказчика: спортивная работа,
      эксплуатационно-технические, пожарная безопасность и охрана труда, правовое обеспечение, организационные и
      контрольные, отчётные материалы, прочие. Неделя — понедельник–пятница; номер пункта — номер раздела и порядок
      внутри (5.1, 5.2). Наполнение из планов-графиков, задач и заявок, подзадачи НК, ВД, ТК и выгрузка в Word —
      следующие этапы.</div>`;
  wireSearch(renderСписокПланов); setChrome(); инициализироватьКрестикиПоиска();
}

// ── Форма плана ─────────────────────────────────────────────
function открытьПланНедели(id){
  if(curView!=="weekedit" && !уходСФормы()) return;
  const з=id?найтиПоИд(ПЛАН_НЕД,id):null;
  if(id && (!з || з.удалено)){ toast("План не найден"); return; }
  формаСохранена(); curView="weekedit";
  document.querySelectorAll(".nav").forEach(n=>n.classList.toggle("on",n.dataset.view==="week"));
  if(з){
    _план=JSON.parse(JSON.stringify(з));
    if(!Array.isArray(_план.разделы)) _план.разделы=[];
  } else {
    const [пн,пт]=границыНедели(сегодняМестн());
    _план={id:null, неделя_с:пн, неделя_по:пт, подр:"", статус:"черновик",
      разделы:ПЛАН_РАЗДЕЛЫ_ОБРАЗЦА.map(н=>({наименование:н, пункты:[]}))};
  }
  renderФормаПлана();
}
// Один раздел формы. Вынесен отдельно, чтобы добавление мероприятия
// перерисовывало только свой раздел, а не всю форму: иначе длинный план
// прыгал бы к началу на каждое нажатие.
function блокРаздела(р,i){
  const v=x=>esc(x==null?"":x);
  const пункты=(р.пункты||[]).map((пт,j)=>`<tr>
      <td class="num">${i+1}.${j+1}</td>
      <td><input data-р="${i}" data-п="${j}" data-поле="что" value="${v(пт.что)}" oninput="планВвод(this)" placeholder="Наименование мероприятия"></td>
      <td><input data-р="${i}" data-п="${j}" data-поле="ответственный" value="${v(пт.ответственный)}" oninput="планВвод(this)" placeholder="Кто отвечает"></td>
      <td><input data-р="${i}" data-п="${j}" data-поле="исполнитель" value="${v(пт.исполнитель)}" oninput="планВвод(this)" placeholder="Кто выполняет"></td>
      <td><input type="date" data-р="${i}" data-п="${j}" data-поле="срок" value="${v(пт.срок)}" onchange="планВвод(this)"></td>
      <td><input data-р="${i}" data-п="${j}" data-поле="отметка" value="${v(пт.отметка)}" oninput="планВвод(this)" placeholder="Выполнено"></td>
      <td><button class="btn small" type="button" title="Убрать мероприятие" onclick="планПунктМинус(${i},${j})">✕</button></td></tr>`).join("");
  return `<div class="card" id="планРазд${i}" style="padding:14px 18px;margin-top:12px">
    <div class="head" style="margin:0 0 8px">
      <h3 style="margin:0">${планРим(i+1)}.</h3>
      <input data-р="${i}" data-поле="наименование" value="${v(р.наименование)}" oninput="планВвод(this)"
        placeholder="Название раздела" style="flex:1;min-width:260px">
      <span class="muted">мероприятий: ${(р.пункты||[]).length}</span>
      <button class="btn small" type="button" onclick="планПунктПлюс(${i})">＋ Мероприятие</button>
      <button class="btn small" type="button" title="Убрать раздел" onclick="планРазделМинус(${i})">✕</button>
    </div>
    <div class="tblwrap"><table>
      <thead><tr><th style="width:64px">№ п/п</th><th>Наименование мероприятия</th>
        <th style="width:150px">Ответственный</th><th style="width:150px">Исполнитель</th>
        <th style="width:130px">Срок</th><th style="width:140px">Отметка о выполнении</th><th style="width:36px"></th></tr></thead>
      <tbody>${пункты||`<tr><td colspan="7" class="empty">Мероприятий нет — «＋ Мероприятие».</td></tr>`}</tbody></table></div>
  </div>`;
}
function renderФормаПлана(){
  const п=_план; if(!п) return renderСписокПланов();
  curView="weekedit";
  document.querySelectorAll(".nav").forEach(n=>n.classList.toggle("on",n.dataset.view==="week"));
  const v=x=>esc(x==null?"":x);
  const разделы=(п.разделы||[]).map((р,i)=>блокРаздела(р,i)).join("");
  document.getElementById("main").innerHTML=`
    ${printHead("План на неделю", неделяТекст(п)+(п.подр?" · "+п.подр:""))}
    <div class="head"><h2>${п.id?"План на неделю "+esc(неделяТекст(п)):"Новый план на неделю"}</h2>
      <span class="st ${состПлана(п).к}">${esc(состПлана(п).т)}</span>
      <span class="sub">мероприятий: ${планМероприятий(п)}</span>
      ${п.id?`<span class="sub">создал ${esc(п.автор||"")} ${esc(датаВремя(п.создано))}</span>`:""}</div>
    <div class="card" style="padding:20px">
      <div class="grid">
        <label>Неделя с<input type="date" data-поле="неделя_с" value="${v(п.неделя_с)}" onchange="планНеделяИзменить(this)"></label>
        <label>Неделя по<input type="date" data-поле="неделя_по" value="${v(п.неделя_по)}" onchange="планНеделяИзменить(this)"></label>
        <label>Состояние<select data-поле="статус" onchange="планВвод(this)">${Object.keys(ПЛАН_СОСТ).map(к=>
          `<option value="${esc(к)}" ${(п.статус||"черновик")===к?"selected":""}>${esc(ПЛАН_СОСТ[к].т)}</option>`).join("")}</select></label>
        <label class="wide">Структурное подразделение<input data-поле="подр" value="${v(п.подр)}" oninput="планВвод(this)"
          placeholder="Наименование подразделения — как в бланке"></label>
      </div>
      <div class="formbtns" style="margin:10px 0 0">
        <button class="btn small" type="button" onclick="планСдвиг(-1)">‹ Предыдущая неделя</button>
        <button class="btn small" type="button" onclick="планСдвиг(1)">Следующая неделя ›</button>
        <span class="muted">Рабочая неделя — понедельник–пятница, даты выставляются сами.</span>
      </div>
      ${разделы}
      <div class="formbtns" style="margin-top:12px">
        <button class="btn" type="button" onclick="планРазделПлюс()">＋ Раздел</button>
        <span class="muted">Пустые разделы сохраняются — в них просто не будет мероприятий.</span>
      </div>
      <div class="formbtns закреп">
        <button class="btn primary" onclick="saveПланНедели()">✓ Сохранить</button>
        ${кнопкаНазад("week")}
        ${п.id?`<button class="btn danger" style="margin-left:auto" onclick="delПланНедели('${esc(п.id)}')">✕ Удалить</button>`:""}
      </div>
    </div>`;
  setChrome(); инициализироватьКрестикиПоиска();
}

// ── Правка полей ────────────────────────────────────────────
// Ввод пишется в модель сразу, поэтому перерисовка раздела (добавили
// мероприятие) не теряет набранное и не перерисовывает форму на каждый знак.
function планЗаписать(эл){
  if(!_план || !эл || !эл.dataset) return;
  const i=эл.dataset.р, j=эл.dataset.п, поле=эл.dataset.поле;
  if(!поле) return;
  if(i==null){ _план[поле]=эл.value; return; }
  const р=(_план.разделы||[])[+i]; if(!р) return;
  if(j==null){ р[поле]=эл.value; return; }
  const пт=(р.пункты||[])[+j]; if(пт) пт[поле]=эл.value;
}
function планВвод(эл){ планЗаписать(эл); }
// Перед сохранением — ещё раз с полей: дата и выбор меняются по change,
// который при быстром нажатии на «Сохранить» мог не дойти до модели.
function планСобратьПоля(){
  if(!_план) return;
  document.querySelectorAll("#main [data-поле]").forEach(планЗаписать);
}
function планНеделяИзменить(эл){
  if(!_план) return;
  if(эл.dataset.поле==="неделя_с"){
    const [пн,пт]=границыНедели(эл.value); _план.неделя_с=пн; _план.неделя_по=пт;
  } else _план.неделя_по=эл.value||_план.неделя_по;
  renderФормаПлана();
}
function планСдвиг(шаг){
  if(!_план) return;
  const d=new Date((_план.неделя_с||сегодняМестн())+"T00:00:00");
  d.setDate(d.getDate()+7*шаг);
  const [пн,пт]=границыНедели(планISO(d));
  _план.неделя_с=пн; _план.неделя_по=пт;
  renderФормаПлана();
}
function планРазделПлюс(){
  if(!_план) return;
  (_план.разделы=_план.разделы||[]).push({наименование:"", пункты:[]});
  renderФормаПлана();
}
function планРазделМинус(i){
  const р=_план && _план.разделы && _план.разделы[i]; if(!р) return;
  if((р.пункты||[]).length && !confirm("В разделе есть мероприятия — убрать раздел вместе с ними?")) return;
  _план.разделы.splice(i,1);
  renderФормаПлана();
}
function перерисоватьРаздел(i){
  const блок=document.getElementById("планРазд"+i);
  const р=_план && _план.разделы && _план.разделы[i];
  if(!блок || !р) return renderФормаПлана();
  блок.outerHTML=блокРаздела(р,i);
}
function планПунктПлюс(i){
  const р=_план && _план.разделы && _план.разделы[i]; if(!р) return;
  (р.пункты=р.пункты||[]).push({что:"", ответственный:"", исполнитель:"", срок:"", отметка:""});
  перерисоватьРаздел(i);
}
function планПунктМинус(i,j){
  const р=_план && _план.разделы && _план.разделы[i]; if(!р) return;
  if(!(р.пункты||[])[j]) return;
  р.пункты.splice(j,1);
  перерисоватьРаздел(i);
}

// ── Сохранение ──────────────────────────────────────────────
function saveПланНедели(остаться){
  if(!_план) return null;
  планСобратьПоля();
  if(!_план.неделя_с || !_план.неделя_по){ toast("Укажите неделю плана"); return null; }
  if(!String(_план.подр||"").trim()){ toast("Укажите структурное подразделение"); return null; }
  const now=new Date().toISOString();
  const данные={неделя_с:_план.неделя_с, неделя_по:_план.неделя_по,
    подр:String(_план.подр||"").trim(), статус:_план.статус||"черновик",
    разделы:JSON.parse(JSON.stringify(_план.разделы||[]))};
  let п=_план.id?найтиПоИд(ПЛАН_НЕД,_план.id):null;
  if(п) Object.assign(п, данные, {изменено:now, место:getWS().код});
  else {
    const к=ктоПишет();
    п=Object.assign({id:newId("ПН"), создано:now, изменено:now,
      автор:к.автор, автор_ид:к.автор_ид}, данные, {место:getWS().код});
    ПЛАН_НЕД.push(п); _план.id=п.id;
  }
  saveReg(REG_ПЛАН_НЕД, ПЛАН_НЕД);
  формаСохранена();
  if(остаться){ renderФормаПлана(); toast("План сохранён"); return п; }
  _план=null;
  switchView("week"); toast("План на неделю сохранён");
  return п;
}
function delПланНедели(id){
  const п=найтиПоИд(ПЛАН_НЕД,id); if(!п) return;
  if(!confirm("Удалить план на неделю "+неделяТекст(п)+(п.подр?" ("+п.подр+")":"")+"?")) return;
  п.удалено=new Date().toISOString(); п.изменено=п.удалено; п.место=getWS().код;
  saveReg(REG_ПЛАН_НЕД, ПЛАН_НЕД);
  формаСохранена(); _план=null;
  switchView("week"); toast("План удалён");
}
