# Проверка: можно ли на этом компьютере запускать ЛНК через помощник.
# Ничего не устанавливает и не меняет в Windows. Отвечает только этому
# компьютеру (localhost), в сеть не выходит. Пишет только рядом с собой:
# временный файл (сам удаляет) и «Результат проверки.txt».
param([int]$Port = 47615, [switch]$NoBrowser)
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$report = Join-Path $here 'Результат проверки.txt'
$test = Join-Path $here 'lnk-proverka.tmp'

$mode = "$($ExecutionContext.SessionState.LanguageMode)"
if ($mode -ne 'FullLanguage') {
  Write-Host "НЕ ПОДХОДИТ: PowerShell на этом компьютере ограничен ($mode)."
  exit 3
}
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
try { $listener.Start() }
catch { Write-Host "НЕ ПОДХОДИТ: не удалось запустить помощник. $($_.Exception.Message)"; exit 4 }

# Случайный ключ в адресе: чужая страница в браузере обратиться не сможет.
$key = [Guid]::NewGuid().ToString('N')
$page = @'
<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8"><title>Проверка помощника ЛНК</title>
<style>body{font:17px/1.5 "Segoe UI",Arial,sans-serif;max-width:680px;margin:40px auto;padding:0 20px;color:#1d2733}
h1{font-size:26px}li{margin:6px 0}.ok{color:#17703a}.bad{color:#b3261e}</style></head><body>
<h1 id="итог">Идёт проверка…</h1><ul id="список"></ul><p id="далее"></p>
<script>
const К = location.pathname, строки = [];
const запрос = async (путь, о) => { const р = await fetch(К + путь, о); if (!р.ok) throw new Error(await р.text() || ('ответ ' + р.status)); return р; };
let плохо = 0;
async function шаг(имя, f) {
  const li = document.createElement('li'); let т;
  try { const д = await f(); т = '✓ ' + имя + (д ? ': ' + д : ''); li.className = 'ok'; }
  catch (e) { плохо++; т = '✗ ' + имя + ': ' + e.message; li.className = 'bad'; }
  li.textContent = т; document.getElementById('список').append(li); строки.push(т);
}
(async () => {
  const n = 20 * 1048576, a = new Uint8Array(n); for (let i = 0; i < n; i += 997) a[i] = i % 251;
  const сек = async f => { const t = performance.now(); await f(); return ((performance.now() - t) / 1000).toFixed(1) + ' с'; };
  await шаг('запись файла на флешку без запроса, 20 МБ', () => сек(() => запрос('file', { method: 'PUT', body: a })));
  await шаг('чтение того же файла', () => сек(async () => {
    const b = new Uint8Array(await (await запрос('file')).arrayBuffer());
    if (b.length !== n || b.some((x, i) => x !== a[i])) throw new Error('прочитано не то, что записано'); }));
  await шаг('удаление файла', async () => { await запрос('file', { method: 'DELETE' }); });
  await шаг('хранилище браузера', () => new Promise((ок, нет) => { const о = indexedDB.open('lnk_proverka', 1);
    о.onsuccess = () => { о.result.close(); indexedDB.deleteDatabase('lnk_proverka'); ок(''); }; о.onerror = () => нет(new Error('недоступно')); }));
  const итог = плохо ? 'Не подходит' : 'Подходит: помощник здесь работает';
  строки.unshift(итог, ''); строки.push('', 'Браузер: ' + navigator.userAgent);
  let сохранено = true; try { await запрос('report', { method: 'POST', body: строки.join('\r\n') }); } catch (e) { сохранено = false; }
  const h = document.getElementById('итог'); h.textContent = итог; h.className = плохо ? 'bad' : 'ok'; h.dataset.готово = 1;
  document.getElementById('далее').textContent = (сохранено ? 'Результат записан рядом с проверкой, в файл «Результат проверки.txt». ' : 'Записать результат не удалось, сделайте снимок этой страницы. ') + 'Страницу можно закрыть.';
})();
</script></body></html>
'@

function Send($ctx, [int]$code, [byte[]]$data, [string]$type) {
  $ctx.Response.StatusCode = $code
  $ctx.Response.ContentType = $type
  $ctx.Response.Headers['Cache-Control'] = 'no-store'
  $ctx.Response.ContentLength64 = $data.Length
  $ctx.Response.OutputStream.Write($data, 0, $data.Length)
  $ctx.Response.Close()
}
$utf = New-Object System.Text.UTF8Encoding($false)
$url = "http://localhost:$Port/$key/"
Write-Host "Проверка открыта в браузере. Если страница не появилась, откройте сами:"
Write-Host $url
if (-not $NoBrowser) { Start-Process $url }

$until = (Get-Date).AddMinutes(3)
$done = $false
try {
  while (-not $done -and (Get-Date) -lt $until) {
    $wait = $listener.BeginGetContext($null, $null)
    while (-not $wait.AsyncWaitHandle.WaitOne(500)) { if ((Get-Date) -ge $until) { break } }
    if (-not $wait.IsCompleted) { break }
    $ctx = $listener.EndGetContext($wait)
    try {
      $what = "$($ctx.Request.HttpMethod) $($ctx.Request.Url.AbsolutePath)"
      if ($what -eq "GET /$key/") { Send $ctx 200 $utf.GetBytes($page) 'text/html; charset=utf-8' }
      elseif ($what -eq "PUT /$key/file") {
        $out = [System.IO.File]::Create($test)
        try { $ctx.Request.InputStream.CopyTo($out) } finally { $out.Close() }
        Send $ctx 200 @() 'text/plain'
      }
      elseif ($what -eq "GET /$key/file") { Send $ctx 200 ([System.IO.File]::ReadAllBytes($test)) 'application/octet-stream' }
      elseif ($what -eq "DELETE /$key/file") { [System.IO.File]::Delete($test); Send $ctx 200 @() 'text/plain' }
      elseif ($what -eq "POST /$key/report") {
        $reader = New-Object System.IO.StreamReader($ctx.Request.InputStream, $utf)
        $text = $reader.ReadToEnd()
        $text += "`r`nPowerShell: $($PSVersionTable.PSVersion)`r`nСистема: $([Environment]::OSVersion.VersionString)`r`n"
        # Компьютеров несколько, файл один: новый результат дописывается ниже.
        $text = "=== Компьютер $env:COMPUTERNAME, $(Get-Date -Format 'dd.MM.yyyy HH:mm') ===`r`n" + $text + "`r`n"
        [System.IO.File]::AppendAllText($report, $text, (New-Object System.Text.UTF8Encoding($true)))
        Send $ctx 200 @() 'text/plain'
        $done = $true
      }
      else { Send $ctx 404 @() 'text/plain' }
    }
    catch { try { Send $ctx 500 $utf.GetBytes($_.Exception.Message) 'text/plain; charset=utf-8' } catch { } }
  }
}
finally {
  $listener.Close()
  if ([System.IO.File]::Exists($test)) { [System.IO.File]::Delete($test) }
}
if ($done) { Write-Host 'Готово: результат в файле «Результат проверки.txt».'; exit 0 }
Write-Host 'Страница в браузере не ответила за 3 минуты.'
exit 5
