param([Parameter(Mandatory = $true)][string]$SpecJson)
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$spec = [System.IO.File]::ReadAllText($SpecJson, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
$action = [string]$spec.action

Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public class OneNoteWin {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  public static List<string> VisibleWindows(uint pid){
    var res=new List<string>();
    EnumWindows((h,l)=>{ uint p; GetWindowThreadProcessId(h,out p); if(p==pid && IsWindowVisible(h)){
      var cn=new StringBuilder(256); GetClassName(h,cn,256);
      var t=new StringBuilder(512); GetWindowText(h,t,512);
      res.Add(h.ToInt64()+"|"+cn.ToString()+"|"+t.ToString());
    } return true; }, IntPtr.Zero);
    return res;
  }
  public static bool HasMainWindow(uint pid){
    foreach(var w in VisibleWindows(pid)){ var parts=w.Split(new char[]{'|'},3); if(parts.Length>1 && parts[1]=="Framework::CFrame") return true; }
    return false;
  }
  public static bool HasProgress(uint pid){
    foreach(var w in VisibleWindows(pid)){ var parts=w.Split(new char[]{'|'},3); if(parts.Length>1 && parts[1].IndexOf("CProgressDialogWindow", StringComparison.OrdinalIgnoreCase)>=0) return true; }
    return false;
  }
  public static string CloseNuiDialogs(uint pid){
    var closed=new List<string>();
    foreach(var w in VisibleWindows(pid)){
      var parts=w.Split(new char[]{'|'},3);
      if(parts.Length<2 || parts[1]!="NUIDialog") continue;
      IntPtr h=new IntPtr(long.Parse(parts[0]));
      PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
      closed.Add(parts.Length>2 ? parts[1]+":"+parts[2] : parts[0]);
    }
    return string.Join("；", closed.ToArray());
  }
}
"@

# 只关闭已经就绪的主窗口上的 NUIDialog（例如「共享」弹窗）。
# 绝不关闭启动阶段的 CProgressDialogWindow / NUIDialog：关掉它们会打断启动清理，导致「OneNote 似乎无法顺利启动」。
function Clear-ModalDialogs {
  $closed = ''
  $procs = Get-Process ONENOTE -ErrorAction SilentlyContinue
  foreach ($p in $procs) {
    try {
      if (-not [OneNoteWin]::HasMainWindow([uint32]$p.Id)) { continue }
      $r = [OneNoteWin]::CloseNuiDialogs([uint32]$p.Id)
      if ($r) { $closed += $r + '；' }
    } catch {}
  }
  if ($closed) { Start-Sleep -Milliseconds 700; [Console]::Out.WriteLine('DIALOGS_CLOSED ' + $closed) }
  return $closed
}

function Esc-CData([string]$s) {
  if ($null -eq $s) { return '' }
  return $s.Replace(']]>', ']]]]><![CDATA[>')
}

function New-OutlineXml($blocks) {
  $oes = ''
  foreach ($b in $blocks) {
    $t = Esc-CData ([string]$b.text)
    if ([string]$b.type -eq 'bullet') {
      $oes += '<one:OE><one:List><one:Bullet bullet="1" fontSize="11.0"/></one:List><one:T><![CDATA[' + $t + ']]></one:T></one:OE>'
    } else {
      $oes += '<one:OE><one:T><![CDATA[' + $t + ']]></one:T></one:OE>'
    }
  }
  return '<one:Outline><one:OEChildren>' + $oes + '</one:OEChildren></one:Outline>'
}

function Set-TitleXml([string]$xml, [string]$title) {
  $m = [regex]::Match($xml, '<one:Title\b[^>]*>.*?</one:Title>', 'Singleline')
  if (-not $m.Success) { return $xml }
  $t = Esc-CData $title
  $newTitle = [regex]::Replace($m.Value, '(?s)<one:T><!\[CDATA\[.*?\]\]></one:T>', '<one:T><![CDATA[' + $t + ']]></one:T>', 1)
  return $xml.Substring(0, $m.Index) + $newTitle + $xml.Substring($m.Index + $m.Length)
}

function Get-TextOfPage([string]$xml) {
  $t = [regex]::Match($xml, '<one:Title\b[^>]*>.*?</one:Title>', 'Singleline')
  $title = ''
  if ($t.Success) {
    $c = [regex]::Match($t.Value, '<one:T><!\[CDATA\[(.*?)\]\]></one:T>', 'Singleline')
    if ($c.Success) { $title = $c.Groups[1].Value }
  }
  $lines = @()
  foreach ($m in [regex]::Matches($xml, '<one:T><!\[CDATA\[(.*?)\]\]></one:T>', 'Singleline')) {
    $v = $m.Groups[1].Value
    $v = [regex]::Replace($v, '<[^>]+>', '')
    $v = [System.Net.WebUtility]::HtmlDecode($v)
    $v = $v.Trim()
    if ($v) { $lines += $v }
  }
  return @{ title = $title; text = ($lines -join "`n") }
}

function Find-DialogsAfterFail {
  $procs = Get-Process ONENOTE -ErrorAction SilentlyContinue
  $names = @()
  foreach ($p in $procs) {
    try {
      foreach ($d in [OneNoteWin]::VisibleWindows([uint32]$p.Id)) {
        $parts = $d.Split([char[]]@('|'), 3)
        if ($parts.Length -gt 2) { $names += ($parts[1] + ':' + $parts[2]) }
      }
    } catch {}
  }
  return ($names -join '、')
}

# 探测当前进程对 OneNote 数据目录是否有写权限；受限沙箱里为否（OneNote 必须在非沙箱下运行）
function Test-OneNoteDataWritable {
  $candidates = @(
    (Join-Path $env:LOCALAPPDATA 'Microsoft\OneNote\16.0'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\OneNote')
  )
  foreach ($d in $candidates) {
    if (-not (Test-Path -LiteralPath $d)) { continue }
    $f = Join-Path $d ('.dsh_probe_' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
      [System.IO.File]::WriteAllText($f, 'probe')
      Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue
      return $true
    } catch { }
  }
  return $false
}

# ---- 1) 权限闸门：受限沙箱里既起不了 OneNote 也连不上桌面 OneNote 的 COM ----
if (-not (Test-OneNoteDataWritable)) {
  [Console]::Out.WriteLine('ERR_SANDBOX_RESTRICTED: 当前会话是受限沙箱，对 OneNote 数据目录（%LOCALAPPDATA%\Microsoft\OneNote\16.0）没有写权限。在沙箱里启动的 OneNote 会卡在「正在清理上次打开之后的内容」后崩溃，COM 也会超时。请在 ops_bash 调用中传 sandbox_permissions="danger-full-access"（并写 justification）后重跑同一条命令；本脚本会在非沙箱权限下自动启动 OneNote 并等待就绪。不要在这个沙箱里直接 Start-Process ONENOTE.EXE。')
  exit 3
}

function Get-OneNoteState {
  $ps = @(Get-Process ONENOTE -ErrorAction SilentlyContinue)
  if ($ps.Count -eq 0) { return 'none' }
  foreach ($p in $ps) { try { if ([OneNoteWin]::HasMainWindow([uint32]$p.Id)) { return 'ready' } } catch {} }
  foreach ($p in $ps) { try { if ([OneNoteWin]::HasProgress([uint32]$p.Id)) { return 'starting' } } catch {} }
  return 'busy'
}

# ---- 2) 确保 OneNote 已经打开并出现主窗口（主窗口类名 Framework::CFrame） ----
$exe = 'C:\Program Files\Microsoft Office\root\Office16\ONENOTE.EXE'
$state = Get-OneNoteState
$launched = $false
if ($state -eq 'none') {
  if (-not (Test-Path -LiteralPath $exe)) {
    [Console]::Out.WriteLine('ERR_ONENOTE_NOT_INSTALLED: 找不到 ' + $exe)
    exit 4
  }
  try {
    Start-Process -FilePath $exe -ErrorAction Stop | Out-Null
    $launched = $true
    [Console]::Out.WriteLine('LAUNCHED_ONENOTE: 正在启动 OneNote 并等待主窗口就绪（不要关它的进度窗口）...')
  } catch {
    [Console]::Out.WriteLine('ERR_ONENOTE_LAUNCH: ' + $_.Exception.Message.Trim())
    exit 4
  }
}
$deadline = (Get-Date).AddSeconds(30)
$sawProgress = ($state -eq 'starting')
$ready = ($state -eq 'ready')
while (-not $ready -and (Get-Date) -lt $deadline) {
  Start-Sleep -Milliseconds 400
  $state = Get-OneNoteState
  if ($state -eq 'ready') { $ready = $true; break }
  if ($state -eq 'starting') { $sawProgress = $true }
  if ($state -eq 'none') { break }
}
if (-not $ready) {
  if ($sawProgress -or $state -eq 'starting' -or $state -eq 'busy') {
    $why = if ($sawProgress) { '启动清理/进度窗口还在' } else { 'OneNote 进程还在但主窗口未就绪' }
    [Console]::Out.WriteLine('ERR_ONENOTE_STARTING: OneNote 30 秒内还没出现主窗口（' + $why + '）。脚本不会关闭启动阶段的进度窗口或弹窗（关掉会打断启动清理导致启动失败）。请：等 OneNote 主窗口出来后再重跑；若一直卡在「正在清理上次打开之后的内容」，先在桌面完全退出 OneNote，再从桌面重新打开。')
    exit 5
  }
  [Console]::Out.WriteLine('ERR_ONENOTE_STARTUP_FAILED: OneNote 在出现主窗口前退出了。常见原因：进程是在受限沙箱里被拉起的，写不了 %LOCALAPPDATA%\Microsoft\OneNote\16.0。请在桌面启动 OneNote，等主窗口出现后再重试。')
  exit 4
}

# ---- 3) 主窗口就绪后再清掉挡 COM 的 NUIDialog（例如「共享」弹窗） ----
[void](Clear-ModalDialogs)
try { $on = New-Object -ComObject OneNote.Application } catch { [Console]::Out.WriteLine('ERR_COM_CREATE: ' + $_.Exception.Message.Trim()); exit 6 }

function Invoke-Update([string]$xml) {
  [void](Clear-ModalDialogs)
  try {
    $on.UpdatePageContent($xml, [DateTime]::MinValue, 2)
    return $true
  } catch {
    $msg = $_.Exception.Message.Trim()
    if ($msg -match '80042030') {
      [void](Clear-ModalDialogs)
      Start-Sleep -Milliseconds 300
      try { $on.UpdatePageContent($xml, [DateTime]::MinValue, 2); return $true }
      catch { [Console]::Out.WriteLine('ERR_' + $msg + ' | open_windows=' + (Find-DialogsAfterFail)); return $false }
    }
    [Console]::Out.WriteLine('ERR_' + $msg); return $false
  }
}

if ($action -eq 'find') {
  $xml = ''
  [void](Clear-ModalDialogs)
  $on.GetHierarchy('', 4, [ref]$xml)
  [xml]$doc = $xml
  $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $ns.AddNamespace('one', 'http://schemas.microsoft.com/office/onenote/2013/onenote')
  $q = [string]$spec.query
  $nbF = [string]$spec.notebook
  $secF = [string]$spec.section
  foreach ($nb in $doc.SelectNodes('//one:Notebook', $ns)) {
    if ($nbF -and $nb.name -notlike "*$nbF*") { continue }
    foreach ($sec in $nb.SelectNodes('one:Section', $ns)) {
      if ($secF -and $sec.name -notlike "*$secF*") { continue }
      foreach ($pg in $sec.SelectNodes('one:Page', $ns)) {
        if ($q -and $pg.name -notlike "*$q*") { continue }
        [Console]::Out.WriteLine('PAGE|' + $nb.name + '|' + $sec.name + '|' + $pg.name + '|' + $pg.ID)
      }
    }
  }
} elseif ($action -eq 'show') {
  $id = [string]$spec.page_id
  $xml = ''
  [void](Clear-ModalDialogs)
  $on.GetPageContent($id, [ref]$xml, 0)
  $r = Get-TextOfPage $xml
  [Console]::Out.WriteLine('TITLE|' + $r.title)
  [Console]::Out.WriteLine('TEXT|' + $r.text)
} elseif ($action -eq 'append' -or $action -eq 'replace' -or $action -eq 'settitle') {
  $id = [string]$spec.page_id
  $xml = ''
  [void](Clear-ModalDialogs)
  $on.GetPageContent($id, [ref]$xml, 0)
  if ($action -eq 'replace') {
    foreach ($m in [regex]::Matches($xml, '(?s)<one:Outline\b[^>]*>.*?</one:Outline>')) {
      $blk = $m.Value
      if ($blk -notmatch '<one:T') { continue }
      $oid = [regex]::Match($blk, 'objectID="([^"]+)"').Groups[1].Value
      if ($oid) {
        try { [void](Clear-ModalDialogs); $on.DeletePageContent($id, $oid, [DateTime]::MinValue, $true) } catch { [Console]::Out.WriteLine('ERR_DEL ' + $_.Exception.Message.Trim()) }
      }
    }
    $xml = ''
    [void](Clear-ModalDialogs)
    $on.GetPageContent($id, [ref]$xml, 0)
  }
  $title = [string]$spec.title
  if ($title -and $action -ne 'settitle') { $xml = Set-TitleXml $xml $title }
  if ($action -eq 'settitle') { $xml = Set-TitleXml $xml ([string]$spec.title) }
  if ($action -ne 'settitle') {
    $ol = New-OutlineXml $spec.blocks
    $xml = $xml.Replace('</one:Page>', $ol + '</one:Page>')
  }
  if (Invoke-Update $xml) { [Console]::Out.WriteLine('OK ' + $action) }
} elseif ($action -eq 'new') {
  $xml = ''
  [void](Clear-ModalDialogs)
  $on.GetHierarchy('', 4, [ref]$xml)
  [xml]$doc = $xml
  $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $ns.AddNamespace('one', 'http://schemas.microsoft.com/office/onenote/2013/onenote')
  $nbF = [string]$spec.notebook; $secF = [string]$spec.section
  $secId = ''
  foreach ($nb in $doc.SelectNodes('//one:Notebook', $ns)) {
    if ($nbF -and $nb.name -notlike "*$nbF*") { continue }
    foreach ($sec in $nb.SelectNodes('one:Section', $ns)) {
      if ($secF -and $sec.name -notlike "*$secF*") { continue }
      $secId = $sec.ID; break
    }
    if ($secId) { break }
  }
  if (-not $secId) { [Console]::Out.WriteLine('ERR_SECTION_NOT_FOUND'); exit }
  $newId = ''
  [void](Clear-ModalDialogs)
  $on.CreateNewPage($secId, [ref]$newId, 0)
  $xml = ''
  [void](Clear-ModalDialogs)
  $on.GetPageContent($newId, [ref]$xml, 0)
  $title = [string]$spec.title
  if ($title) { $xml = Set-TitleXml $xml $title }
  $ol = New-OutlineXml $spec.blocks
  $xml = $xml.Replace('</one:Page>', $ol + '</one:Page>')
  if (Invoke-Update $xml) { [Console]::Out.WriteLine('OK_NEW ' + $newId) }
} else {
  [Console]::Out.WriteLine('ERR_UNKNOWN_ACTION')
}
