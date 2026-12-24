// Помощник ЛНК для проверки программы (раздел 81).
//
// Настоящий — Приложение/lnk-pomoshnik.ps1. Если есть PowerShell (путь в
// переменной PWSH), проверяется он сам. Иначе — двойник с тем же протоколом
// на Node: он проверяет программу, но НЕ сам .ps1. После правки
// lnk-pomoshnik.ps1 прогон с PWSH обязателен.
"use strict";
const http = require("http"), fs = require("fs"), path = require("path"), { spawn } = require("child_process");
const ПОРТ = 47615, БАЗА = "http://localhost:" + ПОРТ;
const ЗАПРЕТ = /\.(exe|com|bat|cmd|ps1|psm1|psd1|vbs|vbe|js|jse|wsf|wsh|msi|msc|scr|pif|lnk|reg|hta|cpl|dll|jar|inf|url)$/i;

function спросить(операция, заголовки, тело){
  return new Promise((ок, нет) => {
    const р = http.request(БАЗА + "/api/" + операция, { method: "POST", headers: Object.assign({ "X-LNK": "1", "X-LNK-Root": "flash" }, заголовки) }, о => {
      const ч = []; о.on("data", x => ч.push(x)); о.on("end", () => ок({ код: о.statusCode, текст: Buffer.concat(ч).toString() })); });
    р.on("error", нет); р.end(тело || "");
  });
}
async function ждать(){ for(let i = 0; i < 100; i++){ try{ if((await спросить("ping")).код === 200) return; }catch(e){} await new Promise(р => setTimeout(р, 200)); } throw new Error("помощник не запустился"); }

function двойник(корень, пк, о2){
  const { дом, флешки } = о2 || {}; let дома = !!дом && корень === дом;
  const файлы = ["ЛНК.html", "ЛНК.html.sha256", "Запустить ЛНК.cmd", "lnk-pomoshnik.ps1"];
  const копия = (из, в, имена) => { fs.mkdirSync(в, { recursive: true }); for(const и of имена) if(fs.existsSync(path.join(из, и))) fs.copyFileSync(path.join(из, и), path.join(в, и)); };
  const номер = п => { try{ return +/^\$Version = (\d+)/m.exec(fs.readFileSync(path.join(п, "lnk-pomoshnik.ps1"), "utf8"))[1]; }catch(e){ return 0; } };
  const беда = (код, т) => Object.assign(new Error(т), { код });
  const куда = (р, з) => { const в = р.headers["x-lnk-root"], диск = decodeURIComponent(р.headers["x-lnk-drive"] || ""), верх = в === "pc" ? пк : в === "flash" ? корень : в === "drive" && (флешки || []).includes(диск) ? диск : null; if(в === "drive" && (!верх || !fs.existsSync(верх))) throw беда(404, "флешка не вставлена"); if(!верх) throw беда(400, "неизвестная папка");
    let п = верх; const о = decodeURIComponent(р.headers[з] || ""); if(о) for(const с of о.split("/")){ if(!с || /[\\:*?"<>|\x00-\x1f]|[. ]$/.test(с)) throw беда(400, "недопустимое имя: " + с); п = path.join(п, с); } return п; };
  const что = п => { try{ return fs.statSync(п); }catch(e){ throw беда(404, fs.existsSync(корень) ? "не найдено" : "флешка не вставлена"); } };
  const строка = (имя, с) => encodeURIComponent(имя) + (с.isDirectory() ? "|d|0|0" : "|f|" + с.size + "|" + Math.floor(с.mtimeMs));
  const оп = {
    ping: () => "lnk-pomoshnik\n2\n" + encodeURIComponent(корень),
    quit: () => { setTimeout(() => сервер.close(), 50); return ""; },
    drives: () => (флешки || []).filter(x => fs.existsSync(x)).map(x => encodeURIComponent(x) + "|" + encodeURIComponent("проба")).join("\n"),
    install: () => { if(дома) throw беда(412, "программа уже на компьютере"); копия(корень, дом, файлы); setTimeout(() => { корень = дом; дома = true; }, 300); return encodeURIComponent(дом) + "\n"; },
    sync: (р, п) => { const з = номер(корень), т = номер(п); if(т > з){ копия(п, корень, файлы.slice(2)); return "home"; } if(т < з){ копия(корень, п, файлы.slice(2)); return "flash"; } return ""; },
    browser: р => { fs.writeFileSync(path.join(пк, "браузер.txt"), /^(chrome|msedge)$/.test(р.headers["x-lnk-path"]) ? р.headers["x-lnk-path"] : ""); return ""; },
    list: (р, п) => { if(!что(п).isDirectory()) throw беда(409, "это файл"); return fs.readdirSync(п).map(x => строка(x, fs.statSync(path.join(п, x))) + "\n").join(""); },
    stat: (р, п) => строка(path.basename(п), что(п)),
    read: (р, п) => { if(что(п).isDirectory()) throw беда(409, "это папка"); const д = fs.readFileSync(п), ч = /^(\d+)-(\d+)$/.exec(р.headers["x-lnk-range"] || ""); return ч ? д.subarray(+ч[1], +ч[2]) : д; },
    write: (р, п, т) => { if(ЗАПРЕТ.test(п)) throw беда(403, "исполняемые файлы помощник не записывает"); if(!fs.existsSync(path.dirname(п))) throw беда(404, "папки нет"); fs.writeFileSync(п, т); return ""; },
    mkdir: (р, п) => { fs.mkdirSync(п, { recursive: true }); return ""; },
    delete: (р, п) => { const с = что(п); if(!с.isDirectory()) fs.unlinkSync(п); else { if(р.headers["x-lnk-recursive"] !== "1" && fs.readdirSync(п).length) throw беда(412, "папка не пустая"); fs.rmSync(п, { recursive: true }); } return ""; },
    move: (р, п) => { const в = куда(р, "x-lnk-to"); if(ЗАПРЕТ.test(в)) throw беда(403, "исполняемые файлы помощник не записывает"); что(п); if(fs.existsSync(в)) throw беда(412, "такое имя уже занято"); fs.renameSync(п, в); return ""; },
  };
  const сервер = http.createServer((р, о) => {
    const ч = []; р.on("data", x => ч.push(x)); р.on("end", () => {
      const ответ = (код, т, вид) => { о.writeHead(код, { "Content-Type": вид || "text/plain; charset=utf-8", "Cache-Control": "no-store", "X-Frame-Options": "DENY" }); о.end(т); };
      try{
        const адрес = decodeURIComponent(new URL(р.url, БАЗА).pathname);
        if(адрес.startsWith("/api/")){
          if(р.method !== "POST" || р.headers["x-lnk"] !== "1" || (р.headers.origin && р.headers.origin !== БАЗА)) throw беда(403, "запрещено");
          const и = адрес.slice(5); if(!Object.hasOwn(оп, и)) throw беда(404, "неизвестная операция");
          if(/^(write|mkdir|delete|move)$/.test(и) && !р.headers["x-lnk-path"]) throw беда(403, "саму папку менять нельзя");
          return ответ(200, оп[и](р, /^(ping|quit|browser|drives|install)$/.test(и) ? "" : куда(р, "x-lnk-path"), Buffer.concat(ч)));
        }
        if(адрес === "/"){ о.writeHead(302, { Location: "/" + encodeURIComponent("ЛНК.html") }); return о.end(); }
        const п = path.join(корень, адрес); if(!/^\/[^\/\\:]+\.html?$/.test(адрес) || !fs.existsSync(п)) return ответ(404, "");
        ответ(200, fs.readFileSync(п, "utf8").replace("<head>", () => "<head><script>window.LNK_HELPER=" + JSON.stringify({ version: 2, root: корень, pc: пк, home: дома }) + ";</script>"), "text/html; charset=utf-8");
      }catch(e){ ответ(e.код || 500, e.message); }
    });
  });
  сервер.keepAliveTimeout = 1;
  return new Promise(ок => сервер.listen(ПОРТ, "localhost", ок));
}

// о.дом — куда ставится программа, о.флешки — папки вместо съёмных дисков.
async function запустить(корень, пк, о){
  if(process.env.PWSH){
    // Обычный запуск, как из «Запустить ЛНК.cmd», только без браузера.
    const п = spawn(process.env.PWSH, ["-NoProfile", "-File", path.join(корень, "lnk-pomoshnik.ps1"), "-Pc", пк, "-NoBrowser", "-Installed", (о && о.дом) || пк + "-нет"].concat(о && о.флешки ? ["-Sticks", о.флешки.join(";")] : []), { stdio: "ignore", env: Object.assign({ DOTNET_SYSTEM_GLOBALIZATION_INVARIANT: "1" }, process.env) });
    await new Promise(р => п.on("exit", р));
  } else await двойник(корень, пк, о);
  await ждать();
}
async function остановить(){ try{ await спросить("quit"); }catch(e){} await new Promise(р => setTimeout(р, 700)); }
module.exports = { запустить, остановить, спросить, БАЗА };
