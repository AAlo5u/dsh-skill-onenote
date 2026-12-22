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
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  public static List<string> VisibleDialogs(uint pid){
    var res=new List<string>();
    EnumWindows((h,l)=>{ uint p; GetWindowThreadProcessId(h,out p); if(p==pid && IsWindowVisible(h)){
      var cn=new StringBuilder(256); GetClassName(h,cn,256);
      var c=cn.ToString();
      if(c=="NUIDialog" || c.IndexOf("Dialog", StringComparison.OrdinalIgnoreCase)>=0){
        var t=new StringBuilder(512); GetWindowText(h,t,512); res.Add(h.ToInt64()+"|"+c+"|"+t.ToString());
      }
    } return true; }, IntPtr.Zero);
    return res;
  }
  public static string CloseDialogs(uint pid){
    var closed=new List<string>();
    foreach(var d in VisibleDialogs(pid)){
      var parts=d.Split(new char[]{'|'},3); IntPtr h=new IntPtr(long.Parse(parts[0]));
      PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
      closed.Add(parts.Length>2 ? parts[1]+":"+parts[2] : parts[0]);
    }
    return string.Join("；", closed.ToArray());
  }
}
"@

function Clear-ModalDialogs {
  $closed = ''
  $procs = Get-Process ONENOTE -ErrorAction SilentlyContinue
  foreach ($p in $procs) {
    $r = [OneNoteWin]::CloseDialogs([uint32]$p.Id)
    if ($r) { $closed += $r + '；' }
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
  foreach ($p in $procs) { foreach ($d in [OneNoteWin]::VisibleDialogs([uint32]$p.Id)) { $parts = $d.Split('|'); if ($parts.Length -gt 2) { $names += ($parts[1] + ':' + $parts[2]) } else { $names += $parts[1] } } }
  return ($names -join '、')
}

# 受限沙箱（workspace-write）里无法由脚本启动 OneNote：没运行就立刻报错，别让 COM 激活卡住
$procs0 = Get-Process ONENOTE -ErrorAction SilentlyContinue
if (-not $procs0) {
  [Console]::Out.WriteLine('ERR_ONENOTE_NOT_RUNNING: 本机 OneNote 没开。请先在桌面打开 OneNote（并关掉弹窗）再重试；受限沙箱里脚本无法启动 OneNote。')
  exit 2
}
[void](Clear-ModalDialogs)
$on = New-Object -ComObject OneNote.Application

function Invoke-Update([string]$xml) {
  # 先清掉会挡住 COM 的模态弹窗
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
      catch { [Console]::Out.WriteLine('ERR_' + $msg + ' | open_dialogs=' + (Find-DialogsAfterFail)); return $false }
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
  if ($action -eq 'settitle') { $xml = Set-TitleXml $xml ([string]$spec.title); $xml = $xml }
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
