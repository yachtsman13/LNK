// ── Комментарии, заметки, проекты задач (3.88) ──────────────
// Этап 2 проработки (ТЗ/Проработка_календарь_задачи.md, п. 3).
//
// Кто пишет: с включённым входом — вошедший специалист (автор_ид — id
// карточки, автор — «Фамилия И.О.»), без входа — рабочее место (код).
// «Своё» (правка и удаление своего комментария, своя заметка «только мне»,
// свой проект) — по автор_ид при входе, иначе по месту (мойКод учитывает и
// прежние коды места после смены кода).
function ктоПишет(){
  return {автор:ктоЯ()||getWS().код, автор_ид:(входВкл()&&_я!=null)?String(_я):"", место:getWS().код};
}
// строго — правка и удаление комментария: при входе запись без автор_ид
// (написана до включения входа) не своя ни для кого, иначе её правил бы
// любой, кто вошёл на том же месте. Не строго (заметки, проекты) — такая
// запись своя для места, где написана: иначе заметка «только мне»,
// написанная до входа, пропала бы и у автора.
function своёЗаписи(x, строго){
  if(!x) return false;
  if(входВкл()){
    if(x.автор_ид) return String(x.автор_ид)===String(_я);
    if(строго) return false;
  }
  return мойКод(x.место);
}
function датаВремя(iso){
  const с=String(iso||""); if(!с) return "";
  const д=new Date(с); if(isNaN(д)) return ru(с.slice(0,10));
  const два=n=>String(n).padStart(2,"0");
  return два(д.getDate())+"."+два(д.getMonth()+1)+"."+д.getFullYear()+(/T00:00:00/.test(с)?"":" "+два(д.getHours())+":"+два(д.getMinutes()));
}

// ── Комментарии ─────────────────────────────────────────────
// Отдельный реестр, а не список внутри задачи: два места, написавшие
// комментарий к одной задаче между обменами, иначе перетёрли бы друг
// друга («свежее побеждает» у задачи целиком). Запись — {ид (задачи),
// текст, автор, автор_ид, место, создано, изменено, правлен}.
const REG_КОММ="lnk_comments";
let КОММ=[];
ДОП_РЕЕСТРЫ.push({поле:"комментарии", ключ:REG_КОММ, н:"Комментарии к задачам", вид:"tasks",
  arr:()=>КОММ, set:v=>{ КОММ=v; }, п:x=>String(x.текст||"").slice(0,80)});
function комментарииЗадачи(id){
  return live(КОММ).filter(к=>String(к.ид)===String(id))
    .sort((a,b)=>String(a.создано||"").localeCompare(String(b.создано||"")));
}
// Прочитанное — настройка места (в обмен не идёт), но по человеку: при
// входе у каждого специалиста своя отметка, без входа — у места.
const REG_ПРОЧТ="lnk_comm_read";
function ключПрочтения(){ return (входВкл()&&_я!=null)?"У"+_я:"М"+getWS().код; }
function прочтения(){ try{ const o=JSON.parse(ХР.getItem(REG_ПРОЧТ)||"{}"); return o&&typeof o==="object"?o:{}; }catch(e){ return {}; } }
function новыхКомментариев(id){
  const п=(прочтения()[ключПрочтения()]||{})[String(id)]||"";
  return комментарииЗадачи(id).filter(к=>!к.перенесено && !своёЗаписи(к) && String(к.создано||"")>п).length;
}
function отметитьПрочтено(id){
  const все=прочтения(), к=ключПрочтения(); все[к]=все[к]||{};
  все[к][String(id)]=new Date().toISOString();
  try{ ХР.setItem(REG_ПРОЧТ, JSON.stringify(все)); }catch(e){}
}
function значокНовых(id){
  const н=новыхКомментариев(id);
  return н?` <span class="st warn ком-нов" title="Новые комментарии">💬 ${н} ${н===1?"новый":"новых"}</span>`:"";
}
function добавитьКомментарий(id, текст){
  const т=String(текст||"").trim(); if(!т) return null;
  const now=new Date().toISOString();
  const к=Object.assign({id:newId("КМ"), ид:String(id), текст:т, создано:now, изменено:now}, ктоПишет());
  КОММ.push(к); saveReg(REG_КОММ,КОММ);
  return к;
}
function блокКомментариев(id){
  const сп=комментарииЗадачи(id);
  const новых=новыхКомментариев(id);
  отметитьПрочтено(id);
  const пр=(прочтения()[ключПрочтения()]||{});
  return `<div class="неформа комблок" id="комблок" data-ид="${esc(id)}">
    <div class="sect" style="margin-top:14px">Комментарии${сп.length?" ("+сп.length+")":""}${новых?` <span class="st warn">💬 ${новых} ${новых===1?"новый":"новых"}</span>`:""}</div>
    ${сп.length?`<div class="комлента">${сп.map(к=>{ const моё=своёЗаписи(к,true);
      return `<div class="ком${моё?" моё":""}" data-id="${esc(к.id)}">
        <div class="комшап"><b>${esc(к.автор||к.место||"")}</b><span class="muted">${esc(датаВремя(к.создано))}${к.правлен?` · изменён ${esc(датаВремя(к.правлен))}`:""}</span>
          ${моё?`<span class="spring"></span><button class="btn small" type="button" title="Поправить свой комментарий" onclick="правитьКомментарий('${esc(к.id)}')">✎</button>
            <button class="btn small" type="button" title="Удалить свой комментарий" onclick="удалитьКомментарий('${esc(к.id)}')">✕</button>`:""}</div>
        <div class="комтекст">${esc(к.текст||"")}</div></div>`; }).join("")}</div>`
      :`<div class="note">Комментариев ещё нет.</div>`}
    <div class="комввод"><textarea id="ком_текст" rows="2" placeholder="Комментарий… Ctrl+Enter — отправить"
        onkeydown="if((event.ctrlKey||event.metaKey)&&event.key==='Enter'){event.preventDefault();отправитьКомментарий('${esc(id)}');}"></textarea>
      <button class="btn" type="button" onclick="отправитьКомментарий('${esc(id)}')">Отправить</button></div>
    <div class="fnote">Автор — ${входВкл()?"вошедший специалист":"рабочее место (вход в программу выключен)"}. Свой комментарий можно поправить и удалить.</div>
  </div>`;
}
function перерисоватьКомментарии(id){
  const б=document.getElementById("комблок"); if(!б) return;
  б.outerHTML=блокКомментариев(id);
}
function отправитьКомментарий(id){
  const п=document.getElementById("ком_текст"); if(!п) return;
  if(!добавитьКомментарий(id, п.value)){ toast("Напишите комментарий"); return; }
  перерисоватьКомментарии(id);
  const н=document.getElementById("ком_текст"); if(н) н.focus();
}
function правитьКомментарий(кид){
  const к=найтиПоИд(КОММ,кид); if(!к || !своёЗаписи(к,true)) return;
  const т=prompt("Комментарий:", к.текст||""); if(т===null) return;
  if(!т.trim()){ удалитьКомментарий(кид); return; }
  if(т.trim()===к.текст) return;
  const now=new Date().toISOString();
  к.текст=т.trim(); к.правлен=now; к.изменено=now; к.место=getWS().код;
  saveReg(REG_КОММ,КОММ); перерисоватьКомментарии(к.ид);
}
function удалитьКомментарий(кид){
  const к=найтиПоИд(КОММ,кид); if(!к || !своёЗаписи(к,true)) return;
  if(!confirm("Удалить комментарий?")) return;
  к.удалено=new Date().toISOString(); к.изменено=к.удалено;
  saveReg(REG_КОММ,КОММ); перерисоватьКомментарии(к.ид);
}
// Заметки задач до 3.88 (з.заметки — список внутри задачи) переносятся в
// комментарии без потерь. id выводится из задачи и номера заметки — у
// одной и той же заметки он одинаков на всех местах, поэтому перенос,
// сделанный каждым местом у себя, при обмене не двоится. Сами з.заметки
// не стираются (запись задачи не трогается — иначе это была бы её
// «правка»), просто больше не показываются; перенос повторяется при
// загрузке и после приёма обмена — заметка, дописанная старой версией,
// тоже переедет. Перенесённые не считаются «новыми».
function перенестиЗаметкиЗадач(){
  let н=0;
  (ЗАД||[]).forEach(з=>{
    if(!Array.isArray(з.заметки)) return;
    з.заметки.forEach((x,i)=>{
      const id="КМ-"+з.id+"-"+(i+1);
      if(КОММ.some(к=>к.id===id) || !String(x&&x.текст||"").trim()) return;
      КОММ.push({id, ид:String(з.id), текст:String(x.текст).trim(), автор:x.место||"", автор_ид:"", место:x.место||"",
        создано:(x.когда||"")+"T00:00:00", изменено:"", перенесено:1});
      н++;
    });
  });
  if(н) saveReg(REG_КОММ,КОММ);
  return н;
}

// ── Проекты задач ───────────────────────────────────────────
function моиПроекты(){
  return (ЗАД||[]).filter(з=>!з.удалено && проектЗадачи(з) && своёЗаписи({автор_ид:з.автор_ид, место:з.место_автора}))
    .sort((a,b)=>String(b.создано||"").localeCompare(String(a.создано||"")));
}
function наУтверждение(){
  if(!яНачальник()) return [];
  return (ЗАД||[]).filter(з=>!з.удалено && з.статус==="проект")
    .sort((a,b)=>String(a.создано||"").localeCompare(String(b.создано||"")));
}
function действияПроекта(з,я,автор){
  const b=(т,ф,к,т2)=>`<button class="btn ${к||""}" type="button" onclick="${ф}"${т2?` title="${т2}"`:""}>${т}</button>`;
  const ид=esc(з.id);
  let из="";
  if(я && з.статус==="проект"){
    из+=b("✓ Утвердить",`утвердитьПроект('${ид}')`,"primary","Проект станет задачей; исполнитель и срок — из формы");
    из+=b("Вернуть автору",`вернутьПроект('${ид}')`,"","С комментарием — автор поправит и отправит снова");
    из+=b("Отклонить",`отклонитьПроект('${ид}')`,"","С причиной");
  }
  if(автор && з.статус==="возвращён") из+=b("Отправить на утверждение",`отправитьПроект('${ид}')`,"primary");
  return из;
}
function утвердитьПроект(id){
  if(!яНачальник()){ toast("Утверждают начальник и заместитель"); return; }
  const з=ЗАД.find(x=>x.id===id); if(!з || з.статус!=="проект") return;
  const поля=поляФормыЗадачи(); if(!поля) return;
  if(!поля.исполнитель || !поля.срок){ toast("Назначьте исполнителя и срок — тогда проект можно утвердить"); return; }
  Object.assign(з, поля, {статус:"назначена", постановщик:getWS().код, постановщик_ид:ктоПишет().автор_ид,
    постановщик_кто:ктоЯ(), утвердил:ктоЯ()||getWS().код, утверждено:сегодняМестн(), причина_проекта:""});
  отметитьЗадачу(з); формаСохранена(); editTask(id); toast("Проект утверждён — это задача");
}
function решитьПроект(id, статус, вопрос, начало){
  if(!яНачальник()){ toast("Решают начальник и заместитель"); return; }
  const з=ЗАД.find(x=>x.id===id); if(!з || з.статус!=="проект") return;
  const т=prompt(вопрос); if(т===null) return;
  if(!т.trim()){ toast("Напишите "+(статус==="возвращён"?"комментарий":"причину")); return; }
  const поля=поляФормыЗадачи(); if(поля) Object.assign(з, поля);
  Object.assign(з, {статус, причина_проекта:т.trim(), проект_решил:ктоЯ()||getWS().код, проект_решено:сегодняМестн()});
  отметитьЗадачу(з);
  добавитьКомментарий(id, начало+т.trim());
  формаСохранена(); editTask(id);
}
function вернутьПроект(id){ решитьПроект(id,"возвращён","Комментарий автору — что поправить:","Возвращено автору: "); }
function отклонитьПроект(id){ решитьПроект(id,"отклонён","Причина отклонения:","Отклонено: "); }
function отправитьПроект(id){
  const з=ЗАД.find(x=>x.id===id); if(!з || з.статус!=="возвращён") return;
  const поля=поляФормыЗадачи(); if(!поля) return;
  Object.assign(з, поля, {статус:"проект"});
  отметитьЗадачу(з); формаСохранена(); editTask(id); toast("Проект снова на утверждении");
}
function блокПроектов(){
  const видно=new Map();
  наУтверждение().forEach(з=>видно.set(з.id,з));
  моиПроекты().forEach(з=>видно.set(з.id,з));
  const сп=[...видно.values()];
  if(!сп.length) return "";
  const я=яНачальник();
  return `<div class="card noprint" style="margin-bottom:14px"><div class="tblwrap"><table data-отбор="нет">
    <thead><tr><th style="width:110px">Предложен</th><th>Проект задачи</th><th style="width:150px">Автор</th>
      <th style="width:200px">Предложено</th><th style="width:190px">Состояние</th></tr></thead>
    <tbody>${сп.map(з=>`<tr onclick="editTask('${esc(з.id)}')">
      <td class="num">${ru(мигМестн(String(з.создано||"")).slice(0,10))}</td>
      <td class="obj"><b>${esc(з.что||"")}</b>${значокНовых(з.id)}${з.причина_проекта&&з.статус!=="проект"?`<br><span class="muted" style="font-size:12px">${esc(з.причина_проекта)}</span>`:""}</td>
      <td>${esc(з.автор||з.место_автора||"")}</td>
      <td>${[з.исполнитель, з.срок?"срок "+ru(з.срок):""].filter(Boolean).map(esc).join(", ")||'<span class="muted">—</span>'}</td>
      <td><span class="st ${состКласс(з)}">${esc(состТекст(з))}</span></td></tr>`).join("")}</tbody></table></div>
    <div class="note справ" style="margin:6px 12px 10px">${я?"Проекты на утверждение и ваши проекты. Утвердить, вернуть автору с комментарием или отклонить — в самом проекте.":
      "Ваши проекты задач. Утверждают начальник и заместитель; возвращённый проект поправьте и отправьте снова."}</div></div>`;
}

// ── Заметки ─────────────────────────────────────────────────
// Пишет любой. «Только мне» — видна только автору: при входе — этому
// специалисту на любом компьютере (поэтому идёт в обмен вместе с прочими:
// иначе на другом компьютере её бы не было), без входа — этому месту.
// «Всем» — всем. Со сроком — в календаре, без срока — списком «Без срока».
// Из заметки — проект задачи (у руководителя — задача) одним нажатием.
// Скрытие «только мне» — от случайного взгляда, не от умысла: данные
// лежат в браузере (та же оговорка, что у входа).
const REG_ЗАМ="lnk_notes";
let ЗАМ=[];
ДОП_РЕЕСТРЫ.push({поле:"заметки", ключ:REG_ЗАМ, н:"Заметки", вид:"tasks",
  arr:()=>ЗАМ, set:v=>{ ЗАМ=v; }, п:x=>String(x.текст||"").slice(0,80)});
const ЗАМ_ВИДИМОСТЬ=[["мне","Только мне"],["всем","Всем"]];
function заметкаВидна(з){ return !з.удалено && (з.видимость==="всем" || своёЗаписи(з)); }
function видимыеЗаметки(){ return (ЗАМ||[]).filter(заметкаВидна); }
function блокЗаметокСписок(){
  const сп=видимыеЗаметки().filter(з=>!з.сделано);
  if(!сп.length) return "";
  const без=сп.filter(з=>!з.срок).sort((a,b)=>String(b.создано||"").localeCompare(String(a.создано||"")));
  const со=сп.filter(з=>з.срок).sort((a,b)=>String(a.срок).localeCompare(String(b.срок)));
  const сег=сегодняМестн();
  const стр=з=>`<div class="pr" onclick="editЗаметка('${esc(з.id)}')" title="Открыть заметку">
      <span class="num" style="flex:0 0 92px;${з.срок&&з.срок<сег?"color:var(--danger);font-weight:600":""}">${з.срок?ru(з.срок):"без срока"}</span>
      <span class="g" style="white-space:pre-line">${esc(String(з.текст||"").slice(0,160))}</span>
      <span class="muted" style="font-size:12px;white-space:nowrap">${з.видимость==="всем"?"всем · "+esc(з.автор||""):"🔒 только мне"}${з.проект?" · → задача":""}</span></div>`;
  return `<div class="panel noprint" style="margin-bottom:14px"><h3>✎ Заметки <span class="pc">${сп.length}</span></h3>
    ${со.length?`<div class="plist">${со.map(стр).join("")}</div>`:""}
    ${без.length?`<div class="note" style="margin:8px 0 4px">Без срока</div><div class="plist">${без.map(стр).join("")}</div>`:""}
  </div>`;
}
// Пульт (3.91): колонка справа от календаря — заметки без срока (со сроком
// они и так в календаре).
function блокЗаметокБезСрока(){
  const сп=видимыеЗаметки().filter(з=>!з.сделано && !з.срок)
    .sort((a,b)=>String(b.создано||"").localeCompare(String(a.создано||"")));
  return `<div class="panel" style="margin-top:14px"><h3>✎ Заметки без срока <span class="pc">${сп.length}</span></h3>
    ${сп.length?`<div class="plist">${сп.slice(0,12).map(з=>`<div class="pr" onclick="_возвратВПроверку='dash';editЗаметка('${esc(з.id)}')" title="Открыть заметку">
      <span class="g" style="white-space:pre-line">${esc(String(з.текст||"").slice(0,140))}</span>
      <span class="muted" style="font-size:12px;white-space:nowrap">${з.видимость==="всем"?"всем":"🔒"}</span></div>`).join("")}
      ${сп.length>12?`<div class="pr" onclick="switchView('tasks')"><span class="g">…и ещё ${сп.length-12}</span></div>`:""}</div>`
      :`<div class="note">Нет.</div>`}
    <button class="btn small" style="margin-top:6px" onclick="_возвратВПроверку='dash';editЗаметка('')">＋ Заметка</button></div>`;
}
let _заметкаИд=null;
function editЗаметка(id, срокЗаранее){
  if(!уходСФормы()) return;
  const з=id?найтиПоИд(ЗАМ,id):null;
  if(id && (!з || !заметкаВидна(з))){ toast("Заметка не найдена"); return; }
  _заметкаИд=з?з.id:null;
  формаСохранена(); curView="noteedit";
  document.querySelectorAll(".nav").forEach(n=>n.classList.toggle("on",n.dataset.view==="tasks"));
  const моя=!з || своёЗаписи(з);
  const ДИС=моя?"":"disabled";
  document.getElementById("main").innerHTML=`
    <div class="head"><h2>${з?"Заметка":"Новая заметка"}</h2>
      ${з?`<span class="sub">${esc(з.автор||"")} · ${esc(датаВремя(з.создано))}${з.проект?" · по ней поставлена задача":""}</span>`:""}</div>
    <div class="card" style="padding:20px"><div class="form">
      <div class="grid">
        <label class="wide">Текст<textarea id="зм_текст" rows="5" ${ДИС}>${esc(з?з.текст||"":"")}</textarea></label>
        <label>Срок (необязательно)<input id="зм_срок" type="date" value="${esc(з?з.срок||"":(срокЗаранее||""))}" ${ДИС}>
          <span class="полеподсказ справ">Со сроком — в календаре; без срока — в списке «Без срока».</span></label>
        <label>Кому видна<select id="зм_видимость" ${ДИС}>${ЗАМ_ВИДИМОСТЬ.map(([к,т])=>`<option value="${к}" ${(з?з.видимость||"мне":"мне")===к?"selected":""}>${т}</option>`).join("")}</select>
          <span class="полеподсказ справ">${входВкл()?"«Только мне» — видна вам на любом компьютере, другим не показывается.":"«Только мне» — видна только на этом рабочем месте (вход в программу выключен)."}</span></label>
        ${з?`<label class="wide" style="flex-direction:row;align-items:center;gap:8px"><input type="checkbox" id="зм_сделано" ${з.сделано?"checked":""} ${ДИС}> Сделано — убрать из списка и календаря</label>`:""}
      </div>
      <div class="formbtns закреп">
        ${моя?`<button class="btn primary" onclick="saveЗаметка()">✓ Сохранить</button>`:""}
        ${з&&!з.проект?`<button class="btn" type="button" onclick="заметкуВЗадачу('${esc(з.id)}')">${яНачальник()?"→ Задача":"→ Проект задачи"}</button>`:""}
        ${кнопкаНазад('tasks')}
        ${з&&моя?`<button class="btn danger" style="margin-left:auto" onclick="delЗаметка('${esc(з.id)}')">✕ Удалить</button>`:""}
      </div>
      ${з?блокИстории(REG_ЗАМ,з.id):""}</div></div>`;
  if(!з) setTimeout(()=>{ const п=document.getElementById("зм_текст"); if(п) п.focus(); },50);
}
function saveЗаметка(){
  const v=k=>{ const el=document.getElementById(k); return el?el.value.trim():""; };
  const текст=v("зм_текст");
  if(!текст){ toast("Напишите заметку"); return; }
  const now=new Date().toISOString();
  const поля={текст, срок:v("зм_срок"), видимость:v("зм_видимость")||"мне"};
  const сд=document.getElementById("зм_сделано"); if(сд) поля.сделано=сд.checked?сегодняМестн():"";
  let з=_заметкаИд?найтиПоИд(ЗАМ,_заметкаИд):null;
  if(з){ if(!своёЗаписи(з)) return; Object.assign(з, поля, {изменено:now, место:getWS().код}); }
  else { з=Object.assign({id:newId("ЗМ"), создано:now, изменено:now}, ктоПишет(), поля); ЗАМ.push(з); }
  saveReg(REG_ЗАМ,ЗАМ);
  формаСохранена(); switchView("tasks"); toast("Заметка сохранена");
}
function delЗаметка(id){
  const з=найтиПоИд(ЗАМ,id); if(!з || !своёЗаписи(з)) return;
  if(!confirm("Удалить заметку?")) return;
  з.удалено=new Date().toISOString(); з.изменено=з.удалено; з.место=getWS().код;
  saveReg(REG_ЗАМ,ЗАМ); формаСохранена(); switchView("tasks"); toast("Заметка удалена");
}
function заметкуВЗадачу(id){
  const з=найтиПоИд(ЗАМ,id); if(!з) return;
  if(!уходСФормы()) return;
  const т=String(з.текст||"").trim(), стр=т.split("\n");
  const что=стр[0].length>150?стр[0].slice(0,150)+"…":стр[0];
  const подробно=[стр[0].length>150?стр[0]:"", стр.slice(1).join("\n")].filter(Boolean).join("\n").trim();
  формаСохранена();
  editTask("", {что, подробно, изЗаметки:з.id});
  if(з.срок){ const с=document.getElementById("t_срок"); if(с) с.value=з.срок; }
  _несохранено=true;
}
// Заметка, по которой поставлена задача (проект), помнит её и в списке
// помечается «→ задача». Отметка — правка заметки, поэтому только у своей.
function заметкаСтала(id, задачаИд){
  const з=найтиПоИд(ЗАМ,id); if(!з || !своёЗаписи(з)) return;
  з.проект=задачаИд; з.изменено=new Date().toISOString(); з.место=getWS().код;
  saveReg(REG_ЗАМ,ЗАМ);
}
