# LABVAULT 도우미: 이 PC에서만(localhost) 듣고, 서버 폴더를 LABVAULT 화면이 읽고 쓰게 해 줍니다. 인터넷으로는 아무것도 보내지 않습니다.
# 「LABVAULT 실행.bat」이 이 파일을 실행합니다. 창을 닫으면 끝납니다.
param([string]$Root = '', [int]$Port = 0, [switch]$NoBrowser)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$appdata = $env:APPDATA; if (-not $appdata) { $appdata = $here }
$cfgDir = Join-Path $appdata 'LABVAULT'; $cfg = Join-Path $cfgDir 'root.txt'
$def = 'K:\' + [string][char]0xD611 + [char]0xC5C5 + ' ' + [char]0xBB38 + [char]0xC11C + [char]0xD568 + '\LABVAULT'   # K:\협업 문서함\LABVAULT
if (-not $Root) { if (Test-Path $cfg) { $Root = (Get-Content $cfg -Encoding UTF8 | Select-Object -First 1).Trim() } }
if (-not $Root -or -not (Test-Path -LiteralPath $Root)) { $Root = $def }
if (-not (Test-Path -LiteralPath $Root)) {
  Add-Type -AssemblyName System.Windows.Forms
  $d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = 'LABVAULT folder (first time only)'
  if ($d.ShowDialog() -ne 'OK') { exit 1 }
  $Root = $d.SelectedPath; New-Item -ItemType Directory -Force -Path $cfgDir | Out-Null; Set-Content -Path $cfg -Value $Root -Encoding UTF8
}
$Root = (Resolve-Path -LiteralPath $Root).Path.TrimEnd('\', '/')
$page = Join-Path $here 'LABVAULT.html'
if (-not (Test-Path -LiteralPath $page)) { Write-Host 'LABVAULT.html not found next to this script'; Read-Host; exit 1 }
$key = [guid]::NewGuid().ToString('N') + [guid]::NewGuid().ToString('N')
$l = $null
if (-not $Port) { $Port = 47810 }
for ($i = 0; $i -lt 20; $i++) { try { $l = New-Object System.Net.HttpListener; $l.Prefixes.Add("http://localhost:$($Port + $i)/"); $l.Start(); $Port = $Port + $i; break } catch { $l = $null } }
if (-not $l) { Write-Host 'cannot open a local port'; Read-Host; exit 1 }
$url = "http://localhost:$Port/?k=$key"
Write-Host "LABVAULT  $Root"; Write-Host "http://localhost:$Port/  (close this window to stop)"
if ($env:LV_URL_FILE) { Set-Content -Path $env:LV_URL_FILE -Value $url }
if (-not $NoBrowser) { Start-Process $url }
function Send($c, [int]$code, [byte[]]$body, [string]$type) { $c.Response.StatusCode = $code; if ($type) { $c.Response.ContentType = $type }; $c.Response.Headers['Cache-Control'] = 'no-store'; if ($body) { $c.Response.ContentLength64 = $body.Length; $c.Response.OutputStream.Write($body, 0, $body.Length) }; $c.Response.Close() }
function Json($c, $o) { Send $c 200 ([Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $o -Compress -Depth 4))) 'application/json; charset=utf-8' }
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
    $org = $rq.Headers['Origin']; if ($org -and $org -ne "http://localhost:$Port") { Send $c 403 $null $null; continue }
    if ($rq.Url.Host -ne 'localhost') { Send $c 403 $null $null; continue }
    if ($path -eq '/' -or $path -eq '/LABVAULT.html') {
      Send $c 200 ([IO.File]::ReadAllBytes($page)) 'text/html; charset=utf-8'; continue }
    if (-not $path.StartsWith('/__lv/')) { Send $c 404 $null $null; continue }
    if ($rq.Headers['X-LV-Key'] -ne $key) { Send $c 403 $null $null; continue }
    $op = $path.Substring(6); $f = PathOf $rq.QueryString['p']
    if ($null -eq $f) { Send $c 400 $null $null; continue }
    if ($op -eq 'ping') { Json $c @{ ok = $true; name = 'LABVAULT' }; continue }
    if ($op -eq 'stat') { if (Test-Path -LiteralPath $f -PathType Container) { Json $c @{ kind = 'directory' } } elseif (Test-Path -LiteralPath $f -PathType Leaf) { Json $c @{ kind = 'file' } } else { Send $c 404 $null $null }; continue }
    if ($op -eq 'list') {
      if (-not (Test-Path -LiteralPath $f -PathType Container)) { Send $c 404 $null $null; continue }
      $out = New-Object System.Collections.ArrayList
      foreach ($e in (Get-ChildItem -LiteralPath $f -Force)) { [void]$out.Add(@{ name = $e.Name; kind = $(if ($e.PSIsContainer) { 'directory' } else { 'file' }) }) }
      Send $c 200 ([Text.Encoding]::UTF8.GetBytes($(if ($out.Count) { ConvertTo-Json -InputObject @($out) -Compress -Depth 3 } else { '[]' }))) 'application/json; charset=utf-8'; continue }
    if ($op -eq 'mkdir' -and $m -eq 'POST') { New-Item -ItemType Directory -Force -Path $f | Out-Null; Json $c @{ ok = $true }; continue }
    if ($op -eq 'file' -and $m -eq 'GET') {
      if (-not (Test-Path -LiteralPath $f -PathType Leaf)) { Send $c 404 $null $null; continue }
      $ms = [long]((Get-Item -LiteralPath $f).LastWriteTimeUtc - [datetime]'1970-01-01').TotalMilliseconds
      $c.Response.Headers['X-LV-Mtime'] = "$ms"; Send $c 200 ([IO.File]::ReadAllBytes($f)) 'application/octet-stream'; continue }
    if ($op -eq 'file' -and $m -eq 'PUT') {
      $dir = Split-Path -Parent $f; if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
      $buf = New-Object IO.MemoryStream; $rq.InputStream.CopyTo($buf); [IO.File]::WriteAllBytes($f, $buf.ToArray()); Json $c @{ ok = $true }; continue }
    if ($op -eq 'rm' -and $m -eq 'DELETE') {
      if ($f -eq $Root) { Send $c 400 $null $null; continue }
      if (Test-Path -LiteralPath $f) { if ($rq.QueryString['r'] -eq '1') { Remove-Item -LiteralPath $f -Recurse -Force } else { Remove-Item -LiteralPath $f -Force } }
      Json $c @{ ok = $true }; continue }
    Send $c 404 $null $null
  } catch { try { Send $c 500 ([Text.Encoding]::UTF8.GetBytes("$_")) 'text/plain; charset=utf-8' } catch {} }
}
