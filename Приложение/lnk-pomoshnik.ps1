# Помощник ЛНК: открывает программу с флешки и сам читает и пишет на ней
# файлы, поэтому браузер не спрашивает разрешений (решение 23.12.2026).
# Запускается файлом «Запустить ЛНК.cmd». Ничего не устанавливает, прав
# администратора не требует, в сеть не выходит: отвечает только страницам
# самой программы на этом компьютере (http://localhost).
#
# Доступны две папки: flash — та, где лежит этот файл (флешка), и pc —
# «Документы\ЛНК копии» (резервные копии на компьютере). Выйти за них
# нельзя, записать исполняемый файл — тоже.
#
# Порт НЕ МЕНЯТЬ: браузер хранит записи отдельно для каждого адреса, и с
# другим портом программа откроется пустой.
#
# Без ключей — запуск: поднять помощник (или найти уже работающий) и
# открыть браузер. С ключом -Serve — сам помощник, окно свёрнуто.
# Должен работать в Windows PowerShell 5.1.
param([switch]$Serve, [int]$Port = 47615, [string]$Pc = '', [switch]$NoBrowser)
$ErrorActionPreference = 'Stop'
$Version = 1
$Root = $PSScriptRoot
$Base = "http://localhost:$Port"
$Page = [Uri]::EscapeDataString('ЛНК.html')
$OnWindows = $env:OS -eq 'Windows_NT'
$utf = New-Object System.Text.UTF8Encoding($false)

if ("$($ExecutionContext.SessionState.LanguageMode)" -ne 'FullLanguage') {
  Write-Host 'PowerShell на этом компьютере ограничен, помощник работать не может.'
  exit 3
}
if (-not $Pc) {
  $docs = [Environment]::GetFolderPath('MyDocuments')
  if (-not $docs) { $docs = [Environment]::GetFolderPath('LocalApplicationData') }
  $Pc = [IO.Path]::Combine($docs, 'ЛНК копии')
}

# ── Запуск ──────────────────────────────────────────────────────────
function Ask([string]$op, [int]$timeout) {
  $req = [Net.HttpWebRequest][Net.WebRequest]::Create("$Base/api/$op")
  $req.Proxy = $null
  $req.Method = 'POST'
  $req.ContentLength = 0
  $req.Timeout = $timeout
  $req.Headers.Add('X-LNK', '1')
  try {
    $res = $req.GetResponse()
    try { return (New-Object IO.StreamReader($res.GetResponseStream(), $utf)).ReadToEnd() } finally { $res.Close() }
  } catch { return '' }
}
# Ответ работающего помощника: «lnk-pomoshnik», версия, папка.
function Running([int]$timeout) {
  $a = (Ask 'ping' $timeout) -split "`n"
  if ($a.Count -ge 3 -and $a[0] -eq 'lnk-pomoshnik') { return @{ Version = [int]$a[1]; Root = [Uri]::UnescapeDataString($a[2]) } }
  return $null
}
function Open-Page {
  if ($NoBrowser) { return }
  $url = "$Base/$Page"
  # Записи лежат в том браузере, где работали: его имя программа
  # записывает при переносе (см. операцию browser).
  $name = ''
  try { $name = [IO.File]::ReadAllText([IO.Path]::Combine($Pc, 'браузер.txt')).Trim() } catch { }
  if ($name -eq 'chrome' -or $name -eq 'msedge') { try { Start-Process "$name.exe" $url; return } catch { } }
  Start-Process $url
}
if (-not $Serve) {
  Write-Host 'Открываю ЛНК...'
  $now = Running 3000
  if ($now -and ($now.Root -ne $Root -or $now.Version -lt $Version)) {
    # Работает помощник другой флешки или прежний: заменяем.
    [void](Ask 'quit' 5000)
    Start-Sleep -Milliseconds 500
    $now = $null
  }
  if (-not $now) {
    $start = @{
      FilePath = (Get-Process -Id $PID).Path
      ArgumentList = "-NoProfile -ExecutionPolicy RemoteSigned -File `"$PSCommandPath`" -Serve -Port $Port -Pc `"$Pc`""
      PassThru = $true
    }
    # Рабочая папка не на флешке, иначе Windows не даст её извлечь.
    if ($OnWindows) { $start.WindowStyle = 'Minimized'; $start.WorkingDirectory = $env:SystemRoot }
    $child = Start-Process @start
    [void]$child.Handle
    for ($i = 0; $i -lt 60 -and -not $now; $i++) {
      if ($child.HasExited) { break }
      Start-Sleep -Milliseconds 250
      $now = Running 2000
    }
    if (-not $now) {
      if ($child.HasExited -and $child.ExitCode -eq 4) { Write-Host "Помощник не запустился: адрес $Base занят другой программой или запрещён." }
      else { Write-Host 'Помощник не запустился.' }
      exit 4
    }
  }
  Open-Page
  exit 0
}

# ── Помощник ────────────────────────────────────────────────────────
if ($OnWindows) { [Environment]::CurrentDirectory = $env:SystemRoot; Set-Location -LiteralPath $env:SystemRoot }
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("$Base/")
try { $listener.Start() } catch { Write-Host $_.Exception.Message; exit 4 }
try { $Host.UI.RawUI.WindowTitle = 'ЛНК: не закрывать' } catch { }
Write-Host 'ЛНК работает. Не закрывайте это окно, пока работаете с программой.'
Write-Host 'Флешку можно вынимать после «Обновить всё», окно ей не мешает.'
try { [void][IO.Directory]::CreateDirectory($Pc) } catch { }

$Forbidden = 'exe,com,bat,cmd,ps1,psm1,psd1,vbs,vbe,js,jse,wsf,wsh,msi,msc,scr,pif,lnk,reg,hta,cpl,dll,jar,inf,url' -split ','
$BadChars = [char[]]'\:*?"<>|'

function Fail([int]$code, [string]$text) {
  $e = New-Object System.Exception($text)
  $e.Data['code'] = $code
  throw $e
}
function Send($ctx, [int]$code, [byte[]]$data, [string]$type) {
  $r = $ctx.Response
  $r.StatusCode = $code
  $r.ContentType = $type
  $r.Headers['Cache-Control'] = 'no-store'
  $r.Headers['X-Content-Type-Options'] = 'nosniff'
  $r.Headers['X-Frame-Options'] = 'DENY'
  $r.ContentLength64 = $data.Length
  if ($data.Length) { $r.OutputStream.Write($data, 0, $data.Length) }
  $r.Close()
}
function Send-Text($ctx, [int]$code, [string]$text) { Send $ctx $code $utf.GetBytes($text) 'text/plain; charset=utf-8' }
function Send-Html($ctx, [int]$code, [string]$text) {
  $html = '<!DOCTYPE html><html lang="ru"><meta charset="utf-8"><title>ЛНК</title><body style="font:18px/1.5 Segoe UI,Arial,sans-serif;max-width:640px;margin:60px auto;padding:0 20px">' + $text + '</body></html>'
  Send $ctx $code $utf.GetBytes($html) 'text/html; charset=utf-8'
}
# Путь из заголовка: части через «/», внутри выбранной папки.
function Get-Target($ctx, [string]$header) {
  $sel = $ctx.Request.Headers['X-LNK-Root']
  if ($sel -eq 'pc') { $top = $Pc } elseif ($sel -eq 'flash') { $top = $Root } else { Fail 400 'неизвестная папка' }
  $full = $top
  $rel = [Uri]::UnescapeDataString("$($ctx.Request.Headers[$header])")
  if ($rel) {
    foreach ($s in $rel.Split('/')) {
      if (-not $s -or $s.IndexOfAny($BadChars) -ge 0 -or $s -match '[\x00-\x1f]' -or $s -match '[. ]$') { Fail 400 "недопустимое имя: $s" }
      $full = [IO.Path]::Combine($full, $s)
    }
  }
  return $full
}
function Assert-Writable([string]$path) {
  if ($Forbidden -contains [IO.Path]::GetExtension($path).TrimStart('.').ToLowerInvariant()) { Fail 403 'исполняемые файлы помощник не записывает' }
}
function Get-Millis([DateTime]$utcTime) { return [long]($utcTime - [DateTime]'1970-01-01').TotalMilliseconds }
function Get-Line($info) {
  $name = [Uri]::EscapeDataString($info.Name)
  if ($info -is [IO.DirectoryInfo]) { return "$name|d|0|0" }
  return "$name|f|$($info.Length)|$(Get-Millis $info.LastWriteTimeUtc)"
}
function Get-Info([string]$path) {
  if ([IO.File]::Exists($path)) { return New-Object IO.FileInfo($path) }
  if ([IO.Directory]::Exists($path)) { return New-Object IO.DirectoryInfo($path) }
  if (-not [IO.Directory]::Exists($Root)) { Fail 404 'флешка не вставлена' }
  Fail 404 'не найдено'
}
function Get-Listing([string]$path) {
  $dir = Get-Info $path
  if ($dir -isnot [IO.DirectoryInfo]) { Fail 409 'это файл, а не папка' }
  $out = New-Object System.Text.StringBuilder
  foreach ($x in $dir.GetFileSystemInfos()) {
    if ($OnWindows -and ($x.Attributes -band [IO.FileAttributes]::System)) { continue }
    if ($x.Name -like '~lnk-*.tmp') {
      # Обрывок записи, прерванной вынутой флешкой.
      if ($x.LastWriteTimeUtc -lt [DateTime]::UtcNow.AddHours(-1)) { try { $x.Delete() } catch { } }
      continue
    }
    [void]$out.Append((Get-Line $x)).Append("`n")
  }
  return $out.ToString()
}
# Сначала рядом, потом на место: оборванная запись не портит прежний файл.
function Write-File($ctx, [string]$path) {
  Assert-Writable $path
  if ([IO.Directory]::Exists($path)) { Fail 409 'это папка, а не файл' }
  $dir = [IO.Path]::GetDirectoryName($path)
  if (-not [IO.Directory]::Exists($dir)) { Fail 404 'папки нет' }
  $tmp = [IO.Path]::Combine($dir, '~lnk-' + [Guid]::NewGuid().ToString('N') + '.tmp')
  try {
    $out = New-Object IO.FileStream($tmp, [IO.FileMode]::CreateNew)
    try {
      $ctx.Request.InputStream.CopyTo($out, 1048576)
      if ($out.Length -ne $ctx.Request.ContentLength64) { Fail 400 'файл дошёл не полностью' }
      $out.Flush($true)
    } finally { $out.Close() }
    if ([IO.File]::Exists($path)) {
      try { [IO.File]::Replace($tmp, $path, [NullString]::Value) }
      catch {
        # Не всякая флешка умеет замену одним действием.
        if (-not [IO.File]::Exists($tmp)) { throw }
        [IO.File]::Delete($path)
        [IO.File]::Move($tmp, $path)
      }
    } else { [IO.File]::Move($tmp, $path) }
  } finally { if ([IO.File]::Exists($tmp)) { try { [IO.File]::Delete($tmp) } catch { } } }
}
function Send-File($ctx, [string]$path) {
  if ((Get-Info $path) -isnot [IO.FileInfo]) { Fail 409 'это папка, а не файл' }
  $in = New-Object IO.FileStream($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]'ReadWrite, Delete')
  try {
    $from = 0L; $left = $in.Length
    if ("$($ctx.Request.Headers['X-LNK-Range'])" -match '^(\d+)-(\d+)$') {
      $from = [Math]::Min([long]$Matches[1], $in.Length)
      $left = [Math]::Max(0L, [Math]::Min([long]$Matches[2], $in.Length) - $from)
    }
    [void]$in.Seek($from, [IO.SeekOrigin]::Begin)
    $r = $ctx.Response
    $r.ContentType = 'application/octet-stream'
    $r.Headers['Cache-Control'] = 'no-store'
    $r.ContentLength64 = $left
    $buf = New-Object byte[] 1048576
    while ($left -gt 0) {
      $n = $in.Read($buf, 0, [int][Math]::Min($left, $buf.Length))
      if ($n -le 0) { break }
      $r.OutputStream.Write($buf, 0, $n)
      $left -= $n
    }
    $r.Close()
  } finally { $in.Close() }
}
function Send-Program($ctx, [string]$name) {
  $path = [IO.Path]::Combine($Root, $name)
  if (-not [IO.File]::Exists($path)) {
    Send-Html $ctx 404 '<h2>Программа не найдена</h2><p>Вставьте рабочую флешку и обновите страницу. Если флешка вставлена, запустите с неё «Запустить ЛНК.cmd»: Windows могла дать ей другую букву диска.</p>'
    return
  }
  $data = [IO.File]::ReadAllBytes($path)
  $head = [Text.Encoding]::GetEncoding(28591).GetString($data, 0, [Math]::Min(4096, $data.Length))
  $at = $head.IndexOf('<head>')
  if ($at -lt 0 -or $head.IndexOf('name="lnk-version"') -lt 0) { Send-Html $ctx 404 '<h2>Это не программа ЛНК</h2>'; return }
  $at += 6
  # Страница узнаёт, что открыта через помощник.
  $add = $utf.GetBytes("<script>window.LNK_HELPER={version:$Version,root:decodeURIComponent('" + [Uri]::EscapeDataString($Root).Replace("'", '%27') + "'),pc:decodeURIComponent('" + [Uri]::EscapeDataString($Pc).Replace("'", '%27') + "')};</script>")
  $all = New-Object byte[] ($data.Length + $add.Length)
  [Buffer]::BlockCopy($data, 0, $all, 0, $at)
  [Buffer]::BlockCopy($add, 0, $all, $at, $add.Length)
  [Buffer]::BlockCopy($data, $at, $all, $at + $add.Length, $data.Length - $at)
  Send $ctx 200 $all 'text/html; charset=utf-8'
}
# Возвращает $true, если помощнику велено закончить.
function Invoke-Api($ctx, [string]$op) {
  $req = $ctx.Request
  # Чужая страница не может ни подставить этот заголовок, ни скрыть, откуда она.
  $origin = $req.Headers['Origin']
  if ($req.HttpMethod -ne 'POST' -or $req.Headers['X-LNK'] -ne '1' -or ($origin -and $origin -ne $Base)) { Fail 403 'запрещено' }
  if ($op -eq 'ping') { Send-Text $ctx 200 "lnk-pomoshnik`n$Version`n$([Uri]::EscapeDataString($Root))"; return $false }
  if ($op -eq 'quit') { Send-Text $ctx 200 ''; return $true }
  if ($op -eq 'browser') {
    $name = "$($req.Headers['X-LNK-Path'])"
    if ($name -ne 'chrome' -and $name -ne 'msedge') { $name = '' }
    [IO.File]::WriteAllText([IO.Path]::Combine($Pc, 'браузер.txt'), $name)
    Send-Text $ctx 200 ''; return $false
  }
  $path = Get-Target $ctx 'X-LNK-Path'
  $isTop = -not $req.Headers['X-LNK-Path']
  if ($op -eq 'list') { Send-Text $ctx 200 (Get-Listing $path) }
  elseif ($op -eq 'stat') { Send-Text $ctx 200 (Get-Line (Get-Info $path)) }
  elseif ($op -eq 'read') { Send-File $ctx $path }
  elseif ($isTop) { Fail 403 'саму папку менять нельзя' }
  elseif ($op -eq 'write') { Write-File $ctx $path; Send-Text $ctx 200 '' }
  elseif ($op -eq 'mkdir') {
    if ([IO.File]::Exists($path)) { Fail 409 'это файл, а не папка' }
    [void][IO.Directory]::CreateDirectory($path); Send-Text $ctx 200 ''
  }
  elseif ($op -eq 'delete') {
    $info = Get-Info $path
    if ($info -is [IO.DirectoryInfo]) {
      $deep = $req.Headers['X-LNK-Recursive'] -eq '1'
      if (-not $deep -and $info.GetFileSystemInfos().Length) { Fail 412 'папка не пустая' }
      $info.Delete($deep)
    } else { $info.Delete() }
    Send-Text $ctx 200 ''
  }
  elseif ($op -eq 'move') {
    if (-not $req.Headers['X-LNK-To']) { Fail 400 'не указано, куда переместить' }
    $to = Get-Target $ctx 'X-LNK-To'
    Assert-Writable $to
    if ((Get-Info $path) -isnot [IO.FileInfo]) { Fail 409 'это папка, а не файл' }
    if ([IO.File]::Exists($to) -or [IO.Directory]::Exists($to)) { Fail 412 'такое имя уже занято' }
    [IO.File]::Move($path, $to); Send-Text $ctx 200 ''
  }
  else { Fail 404 'неизвестная операция' }
  return $false
}

# Без обращений 12 часов — закончить (сон компьютера не считается).
$idle = 0; $stop = $false
try {
  $wait = $listener.BeginGetContext($null, $null)
  while (-not $stop) {
    if (-not $wait.AsyncWaitHandle.WaitOne(60000)) { $idle++; if ($idle -ge 720) { break }; continue }
    $idle = 0
    $ctx = $listener.EndGetContext($wait)
    $wait = $listener.BeginGetContext($null, $null)
    try {
      $what = [Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath)
      if ($what -like '/api/*') { $stop = Invoke-Api $ctx $what.Substring(5) }
      elseif ($ctx.Request.HttpMethod -ne 'GET') { Fail 403 'запрещено' }
      elseif ($what -eq '/') { $ctx.Response.Redirect("$Base/$Page"); $ctx.Response.Close() }
      elseif ($what -match '^/[^/\\:]+\.html?$') { Send-Program $ctx $what.Substring(1) }
      else { Send-Text $ctx 404 '' }
    }
    catch {
      $e = $_.Exception
      while ($e.InnerException) { $e = $e.InnerException }
      $code = 500
      if ($e.Data.Contains('code')) { $code = $e.Data['code'] }
      elseif ($e -is [IO.FileNotFoundException] -or $e -is [IO.DirectoryNotFoundException] -or $e -is [IO.DriveNotFoundException]) { $code = 404 }
      elseif ($e -is [UnauthorizedAccessException]) { $code = 403 }
      elseif ($e -is [IO.IOException]) { $code = 423 }
      try { Send-Text $ctx $code $e.Message } catch { try { $ctx.Response.Abort() } catch { } }
    }
  }
  if ($stop) { Start-Sleep -Milliseconds 200 }
}
finally { $listener.Close() }
exit 0
