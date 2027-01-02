# LABVAULT 도우미: 이 PC에서만(localhost) 듣고, 서버 폴더를 LABVAULT 화면이 읽고 쓰게 해 줍니다. 인터넷으로는 아무것도 보내지 않습니다.
# 「LABVAULT 실행.bat」이 이 파일을 실행합니다. 창을 닫으면 끝납니다.
param([string]$Root = '', [int]$Port = 0, [switch]$NoBrowser, [switch]$Install)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$appdata = $env:APPDATA; if (-not $appdata) { $appdata = $here }
$cfgDir = Join-Path $appdata 'LABVAULT'; $cfg = Join-Path $cfgDir 'root.txt'
$def = 'K:\' + [string][char]0xD611 + [char]0xC5C5 + ' ' + [char]0xBB38 + [char]0xC11C + [char]0xD568 + '\LABVAULT'   # K:\협업 문서함\LABVAULT
if (-not $Root) { if (Test-Path $cfg) { $Root = (Get-Content $cfg -Encoding UTF8 | Select-Object -First 1).Trim() } }
if (-not $Root -or -not (Test-Path -LiteralPath $Root)) { $Root = $def }
# 윈도를 켤 때 조용히 뜨는 경우: Brity Drive 로그인 전이라 폴더가 아직 없으면, 보일 때까지 기다림 (엉뚱한 폴더를 묻지 않음)
if ($NoBrowser -and -not $env:LV_URL_FILE) { while (-not (Test-Path -LiteralPath $Root)) { Start-Sleep -Seconds 5 } }
if (-not (Test-Path -LiteralPath $Root)) {
  Add-Type -AssemblyName System.Windows.Forms
  $d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = 'LABVAULT folder (first time only)'
  if ($d.ShowDialog() -ne 'OK') { exit 1 }
  $Root = $d.SelectedPath; New-Item -ItemType Directory -Force -Path $cfgDir | Out-Null; Set-Content -Path $cfg -Value $Root -Encoding UTF8
}
$Root = (Resolve-Path -LiteralPath $Root).Path.TrimEnd('\', '/')
$page = Join-Path $here 'LABVAULT.html'
if (-not (Test-Path -LiteralPath $page)) { $page = ''; $NoBrowser = $true }
# 열쇠는 이 PC 사용자 폴더에 두고 계속 씀 (한 번 짝을 맺은 화면이 다음에도 바로 연결되게)
$keyFile = Join-Path $cfgDir 'key.txt'; $key = ''
if (Test-Path $keyFile) { $key = (Get-Content $keyFile | Select-Object -First 1).Trim() }
if ($key -notmatch '^[0-9a-f]{64}$') { $key = [guid]::NewGuid().ToString('N') + [guid]::NewGuid().ToString('N'); New-Item -ItemType Directory -Force -Path $cfgDir | Out-Null; Set-Content -Path $keyFile -Value $key }
function Running([int]$p) { try { $r = [System.Net.WebRequest]::Create("http://localhost:$p/__lv/hello"); $r.Timeout = 700; $x = $r.GetResponse(); $x.Close(); return $true } catch { return $false } }
if ($Install) {   # 한 번만: 윈도를 켤 때마다 도우미가 조용히 뜨게 하고, 지금도 띄움
  $dst = Join-Path $cfgDir 'labvault_server.ps1'; New-Item -ItemType Directory -Force -Path $cfgDir | Out-Null
  if ($MyInvocation.MyCommand.Path -ne $dst) { Copy-Item -LiteralPath $MyInvocation.MyCommand.Path -Destination $dst -Force }
  $arg = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $dst + '" -NoBrowser'
  $sh = New-Object -ComObject WScript.Shell; $lnk = $sh.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Startup')) 'LABVAULT.lnk')); $lnk.TargetPath = 'powershell.exe'; $lnk.Arguments = $arg; $lnk.WindowStyle = 7; $lnk.Save()
  if (-not (Running 47810)) { Start-Process powershell.exe -ArgumentList $arg -WindowStyle Hidden }
  Add-Type -AssemblyName System.Windows.Forms; [void][System.Windows.Forms.MessageBox]::Show('설치했습니다. 이제 LABVAULT를 열면 폴더를 고르지 않아도 공유 폴더에 연결됩니다.', 'LABVAULT'); exit 0
}
$l = $null
if (-not $Port) { $Port = 47810 }
if ($NoBrowser -and -not $env:LV_URL_FILE -and (Running $Port)) { exit 0 }   # 이미 떠 있음
for ($i = 0; $i -lt 5; $i++) { try { $l = New-Object System.Net.HttpListener; $l.Prefixes.Add("http://localhost:$($Port + $i)/"); $l.Start(); $Port = $Port + $i; break } catch { $l = $null } }
if (-not $l) { Write-Host 'cannot open a local port'; Read-Host; exit 1 }
$url = "http://localhost:$Port/?k=$key"
Write-Host "LABVAULT  $Root"; Write-Host "http://localhost:$Port/  (close this window to stop)"
if ($env:LV_URL_FILE) { Set-Content -Path $env:LV_URL_FILE -Value $url }
if (-not $NoBrowser) { Start-Process $url }
function Send($c, [int]$code, [byte[]]$body, [string]$type) { $c.Response.StatusCode = $code
  if ($c.Request.Headers['Origin'] -eq 'null') { $h = $c.Response.Headers; $h['Access-Control-Allow-Origin'] = 'null'; $h['Access-Control-Allow-Headers'] = 'X-LV-Key, Content-Type'; $h['Access-Control-Allow-Methods'] = 'GET, PUT, POST, DELETE, OPTIONS'; $h['Access-Control-Expose-Headers'] = 'X-LV-Mtime'; $h['Access-Control-Allow-Private-Network'] = 'true'; $h['Access-Control-Max-Age'] = '600' }
  if ($type) { $c.Response.ContentType = $type }; $c.Response.Headers['Cache-Control'] = 'no-store'; if ($body) { $c.Response.ContentLength64 = $body.Length; $c.Response.OutputStream.Write($body, 0, $body.Length) }; $c.Response.Close() }
function Json($c, $o) { Send $c 200 ([Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $o -Compress -Depth 4))) 'application/json; charset=utf-8' }
function Q($rq, [string]$k) {   # 주소의 값을 늘 UTF-8 로 읽음 (윈도 파워셸 5.1 의 QueryString 은 한글을 PC 기본 글자셋으로 풀어 깨질 수 있음)
  $u = $rq.RawUrl; $i = $u.IndexOf('?'); if ($i -lt 0) { return $null }
  foreach ($kv in $u.Substring($i + 1).Split('&')) { $j = $kv.IndexOf('='); if ($j -gt 0 -and $kv.Substring(0, $j) -ceq $k) { return [Uri]::UnescapeDataString($kv.Substring($j + 1)) } }
  return $null
}
function PathOf([string]$p) {   # 서버 폴더 밖으로는 못 나감
  if ($null -eq $p) { $p = '' }
  $parts = @($p -split '/' | Where-Object { $_ -ne '' })
  foreach ($x in $parts) { if ($x -eq '.' -or $x -eq '..' -or $x -match '[\\:*?"<>|]') { return $null } }
  $full = $Root; foreach ($x in $parts) { $full = Join-Path $full $x }
  return $full
}
while ($l.IsListening) {
  $c = $l.GetContext()
  try {
    $rq = $c.Request; $path = $rq.Url.AbsolutePath; $m = $rq.HttpMethod
    $org = $rq.Headers['Origin']; if ($org -and $org -ne 'null' -and $org -ne "http://localhost:$Port") { Send $c 403 $null $null; continue }   # 웹사이트에서 오는 요청은 받지 않음 (null = 이 PC에서 연 LABVAULT.html)
    if ($m -eq 'OPTIONS') { Send $c 204 $null $null; continue }
    if ($rq.Url.Host -ne 'localhost') { Send $c 403 $null $null; continue }
    if ($path -eq '/' -or $path -eq '/LABVAULT.html') {
      if (-not $page) { Send $c 404 $null $null; continue }
      Send $c 200 ([IO.File]::ReadAllBytes($page)) 'text/html; charset=utf-8'; continue }
    if (-not $path.StartsWith('/__lv/')) { Send $c 404 $null $null; continue }
    if ($path -eq '/__lv/hello') { Json $c @{ app = 'LABVAULT' }; continue }
    if ($path -eq '/__lv/pair' -and $m -eq 'POST') {   # 화면의 「서버 연결」: 이 PC 사람이 윈도 확인 창에서 「예」를 눌러야 열쇠를 줌
      $yes = $env:LV_AUTO_PAIR -eq '1'
      if (-not $yes) { Add-Type -AssemblyName System.Windows.Forms; $top = New-Object System.Windows.Forms.Form; $top.TopMost = $true
        $yes = [System.Windows.Forms.MessageBox]::Show($top, "LABVAULT 화면을 공유 폴더에 연결할까요?`n`n$Root", 'LABVAULT', 'YesNo', 'Question') -eq 'Yes'; $top.Dispose() }
      if ($yes) { Json $c @{ key = $key } } else { Send $c 403 $null $null }; continue }
    if ($rq.Headers['X-LV-Key'] -ne $key) { Send $c 403 $null $null; continue }
    $op = $path.Substring(6); $f = PathOf (Q $rq 'p')
    if ($null -eq $f) { Send $c 400 $null $null; continue }
    if ($op -eq 'ping') { Json $c @{ ok = $true; name = 'LABVAULT' }; continue }
    if ($op -eq 'stat') { if (Test-Path -LiteralPath $f -PathType Container) { Json $c @{ kind = 'directory' } } elseif (Test-Path -LiteralPath $f -PathType Leaf) { $e = Get-Item -LiteralPath $f -Force; Json $c @{ kind = 'file'; size = [long]$e.Length; mod = [long][math]::Floor(($e.LastWriteTimeUtc - [datetime]'1970-01-01').TotalMilliseconds) } } else { Send $c 404 $null $null }; continue }
    if ($op -eq 'list') {
      if (-not (Test-Path -LiteralPath $f -PathType Container)) { Send $c 404 $null $null; continue }
      $out = New-Object System.Collections.ArrayList
      foreach ($e in (Get-ChildItem -LiteralPath $f -Force)) { if ($e.PSIsContainer) { [void]$out.Add(@{ name = $e.Name; kind = 'directory' }) } else { [void]$out.Add(@{ name = $e.Name; kind = 'file'; size = [long]$e.Length; mod = [long][math]::Floor(($e.LastWriteTimeUtc - [datetime]'1970-01-01').TotalMilliseconds) }) } }
      Send $c 200 ([Text.Encoding]::UTF8.GetBytes($(if ($out.Count) { ConvertTo-Json -InputObject @($out) -Compress -Depth 3 } else { '[]' }))) 'application/json; charset=utf-8'; continue }
    if ((Q $rq 'n') -eq '1' -and ($op -eq 'mkdir' -or $op -eq 'file') -and $m -ne 'GET' -and -not (Test-Path -LiteralPath (Split-Path -Parent $f) -PathType Container)) { Send $c 404 $null $null; continue }
    if ($op -eq 'mkdir' -and $m -eq 'POST') { New-Item -ItemType Directory -Force -Path $f | Out-Null; Json $c @{ ok = $true }; continue }
    if ($op -eq 'file' -and $m -eq 'GET') {
      if (-not (Test-Path -LiteralPath $f -PathType Leaf)) { Send $c 404 $null $null; continue }
      $ms = [long][math]::Floor(((Get-Item -LiteralPath $f -Force).LastWriteTimeUtc - [datetime]'1970-01-01').TotalMilliseconds)
      $c.Response.Headers['X-LV-Mtime'] = "$ms"; Send $c 200 ([IO.File]::ReadAllBytes($f)) 'application/octet-stream'; continue }
    if ($op -eq 'file' -and $m -eq 'PUT') {
      $dir = Split-Path -Parent $f; if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
      $buf = New-Object IO.MemoryStream; $rq.InputStream.CopyTo($buf); [IO.File]::WriteAllBytes($f, $buf.ToArray()); Json $c @{ ok = $true }; continue }
    if ($op -eq 'open' -and $m -eq 'POST') {   # 파일·폴더를 이 PC의 기본 프로그램으로 엶 (파인더에서 두 번 누름). 실행 파일은 열지 않음
      if (-not (Test-Path -LiteralPath $f)) { Send $c 404 $null $null; continue }
      if ([IO.Path]::GetExtension($f) -match '^\.(exe|bat|cmd|com|ps1|psm1|vbs|vbe|js|jse|wsf|wsh|msi|msp|scr|lnk|hta|cpl|reg|jar|pif|url|dll|sys)$') { Send $c 403 $null $null; continue }
      if ($env:LV_OPEN_LOG) { Add-Content -LiteralPath $env:LV_OPEN_LOG -Value $f } else { Invoke-Item -LiteralPath $f }
      Json $c @{ ok = $true }; continue }
    if ($op -eq 'mv' -and $m -eq 'POST') {   # 같은 자리에서 이름만 바꿈
      $t = Q $rq 't'; if (-not $t -or $t -match '[\\/:*?"<>|]' -or $t -eq '.' -or $t -eq '..' -or $f -eq $Root) { Send $c 400 $null $null; continue }
      if (-not (Test-Path -LiteralPath $f)) { Send $c 404 $null $null; continue }
      $to = Join-Path (Split-Path -Parent $f) $t; if (Test-Path -LiteralPath $to) { Send $c 409 $null $null; continue }
      if (Test-Path -LiteralPath $f -PathType Container) { [IO.Directory]::Move($f, $to) } else { [IO.File]::Move($f, $to) }
      Json $c @{ ok = $true }; continue }
    if ($op -eq 'rm' -and $m -eq 'DELETE') {
      if ($f -eq $Root) { Send $c 400 $null $null; continue }
      if (Test-Path -LiteralPath $f) { if ((Q $rq 'r') -eq '1') { Remove-Item -LiteralPath $f -Recurse -Force } else { Remove-Item -LiteralPath $f -Force } }
      Json $c @{ ok = $true }; continue }
    Send $c 404 $null $null
  } catch { try { Send $c 500 ([Text.Encoding]::UTF8.GetBytes("$_")) 'text/plain; charset=utf-8' } catch {} }
}
