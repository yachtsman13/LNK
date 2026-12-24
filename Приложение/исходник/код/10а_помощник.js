// ── Помощник: файлы флешки без запросов браузера (4.24) ─────────────
// Решение заказчика 23.12.2026. «Запустить ЛНК.cmd» на флешке поднимает
// lnk-pomoshnik.ps1, тот открывает программу с адреса http://localhost:47615
// и сам читает и пишет файлы. Браузер разрешений не спрашивает: папки
// открывает не он.
//
// ПОМОЩНИК — папки помощника, null — программа открыта прямо с диска. Объекты
// здесь повторяют ту часть File System Access API, которой пользуется
// программа, поэтому остальной код не знает, с чем работает:
//   ПОМОЩНИК.корень — папка, где лежит помощник: «Документы\ЛНК», если
//     программа стоит на компьютере (ПОМОЩНИК.дома), иначе флешка;
//   флешкиПомощника() — вставленные флешки, когда программа на компьютере;
//   ПОМОЩНИК.пк     — «Документы\ЛНК копии» на этом компьютере.
// Протокол описан в самом lnk-pomoshnik.ps1; менять их только вместе.
const ФАЙЛ_ЗАПУСКА="Запустить ЛНК.cmd", АДРЕС_ПОМОЩНИКА="http://localhost:47615";
let _помСвязь=true;
function связьСПомощником(есть){
  if(есть===_помСвязь) return; _помСвязь=есть;
  let э=document.getElementById("помНет");
  if(есть){ if(э) э.remove(); return; }
  э=document.createElement("div"); э.id="помНет"; э.className="помнет";
  э.innerHTML=`<b>Помощник остановлен: документы и обмен недоступны.</b> Записи сохраняются как обычно.
    Закройте эту вкладку и запустите ЛНК снова («${ФАЙЛ_ЗАПУСКА}»).`;
  document.body.appendChild(э);
}
async function помощнику(операция, о){
  о=о||{}; const з={"X-LNK":"1"};
  if(о.корень){ const д=/^drive:(.*)$/.exec(о.корень); з["X-LNK-Root"]=д?"drive":о.корень; if(д) з["X-LNK-Drive"]=encodeURIComponent(д[1]); }
  if(о.путь) з["X-LNK-Path"]=encodeURIComponent(о.путь);
  if(о.куда) з["X-LNK-To"]=encodeURIComponent(о.куда);
  if(о.часть) з["X-LNK-Range"]=о.часть.join("-");
  if(о.всё) з["X-LNK-Recursive"]="1";
  let р;
  try{ р=await fetch("/api/"+операция, {method:"POST", headers:з, body:о.тело||"", cache:"no-store"}); }
  catch(e){ связьСПомощником(false); throw new DOMException("помощник не отвечает — запустите «"+ФАЙЛ_ЗАПУСКА+"»","NetworkError"); }
  связьСПомощником(true);
  if(р.ok) return р;
  const текст=await р.text().catch(()=>"");
  throw new DOMException(текст||("ответ помощника "+р.status),
    {404:"NotFoundError",409:"TypeMismatchError",412:"InvalidModificationError",403:"NotAllowedError",423:"NoModificationAllowedError"}[р.status]||"OperationError");
}
function строкаПомощника(т){ const ч=т.split("|"); return {имя:decodeURIComponent(ч[0]), вид:ч[1], размер:+ч[2], изменён:+ч[3]}; }
// html и svg здесь нет нарочно: открытые отсюда, они получили бы доступ к
// записям и файлам флешки. Без вида браузер такой файл скачает, а не откроет.
const ВИДЫ_ФАЙЛОВ={pdf:"application/pdf",png:"image/png",jpg:"image/jpeg",jpeg:"image/jpeg",gif:"image/gif",bmp:"image/bmp",webp:"image/webp",
  txt:"text/plain",json:"application/json",
  docx:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",xlsx:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"};
// Содержимое берётся, только когда понадобилось: размер и дата нужны
// всем файлам папки, а сами файлы — единицам.
class ПомСодержимое{
  constructor(ручка, с, часть){ this._р=ручка; this._ч=часть||null; this.name=с.имя; this.lastModified=с.изменён;
    this.size=часть?часть[1]-часть[0]:с.размер; this.type=ВИДЫ_ФАЙЛОВ[(/\.([^.]+)$/.exec(с.имя)||["",""])[1].toLowerCase()]||""; }
  _ответ(){ return помощнику("read", {корень:this._р._к, путь:this._р._п, часть:this._ч}); }
  async arrayBuffer(){ return (await this._ответ()).arrayBuffer(); }
  async text(){ return (await this._ответ()).text(); }
  async блоб(){ return new Blob([await this.arrayBuffer()], {type:this.type}); }
  stream(){ const я=this; return new ReadableStream({async start(п){ п.enqueue(new Uint8Array(await я.arrayBuffer())); п.close(); }}); }
  slice(от, до){
    const начало=this._ч?this._ч[0]:0, край=x=>Math.max(0, Math.min(this.size, x<0?this.size+x:x));
    const а=край(от||0), б=Math.max(а, край(до===undefined?this.size:до));
    return new ПомСодержимое(this._р, {имя:this.name, изменён:this.lastModified}, [начало+а, начало+б]); }
}
class ПомРучка{
  constructor(корень, путь, имя){ this._к=корень; this._п=путь; this.name=имя!==undefined?имя:путь.split("/").pop(); }
  async queryPermission(){ return "granted"; }
  async requestPermission(){ return "granted"; }
  async isSameEntry(х){ return х instanceof ПомРучка && х.kind===this.kind && х._к===this._к && х._п.toLowerCase()===this._п.toLowerCase(); }
}
class ПомФайл extends ПомРучка{
  get kind(){ return "file"; }
  async getFile(){
    const с=строкаПомощника((await (await помощнику("stat", {корень:this._к, путь:this._п})).text()).trim());
    if(с.вид!=="f") throw new DOMException("это папка, а не файл","TypeMismatchError");
    return new ПомСодержимое(this, с);
  }
  // Файл появляется на флешке целиком в close(): до того прежний цел.
  async createWritable(){
    const части=[], я=this;
    return { async write(д){ части.push(д instanceof ПомСодержимое?await д.arrayBuffer():д instanceof ArrayBuffer||ArrayBuffer.isView(д)?д.slice(0):д); },
      async close(){ await помощнику("write", {корень:я._к, путь:я._п, тело:new Blob(части)}); }, async abort(){} };
  }
  async move(папка, имя){
    if(!(папка instanceof ПомПапка) || папка._к!==this._к) throw new DOMException("папка другого хранилища","NotSupportedError");
    const куда=папка._путь(имя||this.name);
    await помощнику("move", {корень:this._к, путь:this._п, куда}); this._п=куда; this.name=куда.split("/").pop();
  }
}
class ПомПапка extends ПомРучка{
  get kind(){ return "directory"; }
  _путь(имя){ имя=String(имя); if(!имя || имя==="." || имя==="..") throw new TypeError("недопустимое имя"); return (this._п?this._п+"/":"")+имя; }
  async _что(путь){
    try{ return строкаПомощника((await (await помощнику("stat", {корень:this._к, путь})).text()).trim()).вид; }
    catch(e){ if(e.name==="NotFoundError") return ""; throw e; }
  }
  async getFileHandle(имя, о){
    const путь=this._путь(имя), вид=await this._что(путь);
    if(вид==="d") throw new DOMException("это папка, а не файл","TypeMismatchError");
    if(!вид && !(о&&о.create)) throw new DOMException("файла нет: "+имя,"NotFoundError");
    return new ПомФайл(this._к, путь);
  }
  async getDirectoryHandle(имя, о){
    const путь=this._путь(имя), вид=await this._что(путь);
    if(вид==="f") throw new DOMException("это файл, а не папка","TypeMismatchError");
    if(!вид){ if(!(о&&о.create)) throw new DOMException("папки нет: "+имя,"NotFoundError"); await помощнику("mkdir", {корень:this._к, путь}); }
    return new ПомПапка(this._к, путь);
  }
  async removeEntry(имя, о){ await помощнику("delete", {корень:this._к, путь:this._путь(имя), всё:!!(о&&о.recursive)}); }
  async *entries(){
    const т=await (await помощнику("list", {корень:this._к, путь:this._п})).text();
    for(const с of т.split("\n").filter(Boolean).map(строкаПомощника))
      yield [с.имя, new (с.вид==="d"?ПомПапка:ПомФайл)(this._к, this._путь(с.имя))];
  }
  async resolve(х){
    if(!(х instanceof ПомРучка) || х._к!==this._к) return null;
    if(х._п===this._п) return [];
    const н=this._п?this._п+"/":""; return х._п.startsWith(н)?х._п.slice(н.length).split("/"):null;
  }
}
const ПОМОЩНИК=(function(){
  const h=window.LNK_HELPER; if(!h) return null;
  const имя=п=>String(п||"").replace(/[\\\/]+$/,"").split(/[\\\/]/).pop();
  return {версия:h.version, дома:!!h.home, путь:h.root, путьПК:h.pc, корень:new ПомПапка("flash","",имя(h.root)), пк:new ПомПапка("pc","",имя(h.pc))};
})();
// Вставленные флешки. Метку («ЛНК флешка.json») читает уже программа.
async function флешкиПомощника(){
  const т=await (await помощнику("drives")).text();
  return т.split("\n").filter(Boolean).map(с=>{ const [п,м]=с.split("|").map(decodeURIComponent);
    return new ПомПапка("drive:"+п, "", п.replace(/[\\\/]+$/,"").split(/[\\\/]/).pop()+(м?" ("+м+")":"")); });
}
// В базу браузера объект с методами не положить — хранится, куда он указывает.
function ручкаВБазу(х){ return х instanceof ПомРучка?{помощник:х._к, путь:х._п, вид:х.kind}:х; }
// Чего в базе ещё нет, помощник знает сам: где программа и куда класть
// копии на компьютере. null — пользователь папку забыл, не подставлять.
function ручкаИзБазы(ключ, х){
  if(ПОМОЩНИК && (ключ==="папкаПрограммы" || (ключ==="рабочаяФлешка" && !ПОМОЩНИК.дома))) return ПОМОЩНИК.корень;
  if(х===undefined) return ПОМОЩНИК&&ключ==="папкаКопий"?ПОМОЩНИК.пк:null;
  if(!х || !х.помощник) return х||null;
  if(!ПОМОЩНИК) return null;
  return х.путь?new (х.вид==="file"?ПомФайл:ПомПапка)(х.помощник, х.путь):х.помощник==="pc"?ПОМОЩНИК.пк:ПОМОЩНИК.корень;
}
async function настоящийФайл(ф){ return ф instanceof ПомСодержимое?ф.блоб():ф; }
// Помощника закрыли, пока вкладка открыта, — сказать, как только в неё вернулись.
if(ПОМОЩНИК) window.addEventListener("focus", ()=>{ помощнику("ping").catch(()=>{}); });

