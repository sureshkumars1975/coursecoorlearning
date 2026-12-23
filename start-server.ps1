# Serves the mark register on this computer only, at http://localhost:8080/
# All data is kept in AD23631_database.xlsx beside this file. Copies go to the excel-backup folder.
# Start: right-click this file and choose "Run with PowerShell". Stop: close the window.
param([string]$File = "$PSScriptRoot\AD23631_Mark_Register.html", [int]$Port = 8080, [string]$Db = "$PSScriptRoot\AD23631_database.xlsx")
$ErrorActionPreference = 'Stop'
$backup = Join-Path (Split-Path $Db) 'excel-backup'
$script:mine = ''   # tag of the version this server saved last

function Get-DbBytes {   # works while the file is open in Excel
  $s = New-Object IO.FileStream($Db, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
  try { $m = New-Object IO.MemoryStream; $s.CopyTo($m); , $m.ToArray() } finally { $s.Dispose() }
}
function Get-Tag([byte[]]$Bytes) {
  $h = [Security.Cryptography.SHA256]::Create()
  try { [BitConverter]::ToString($h.ComputeHash($Bytes)).Replace('-', '') } finally { $h.Dispose() }
}
function Save-Db($Request) {   # returns status code and tag
  $m = New-Object IO.MemoryStream; $Request.InputStream.CopyTo($m); $new = $m.ToArray()
  if ($new.Length -lt 100 -or $new.Length -ne $Request.ContentLength64 -or $new[0] -ne 0x50 -or $new[1] -ne 0x4B) { return 400, '' }
  $have = Test-Path -LiteralPath $Db; $tag = 'none'
  if ($have) { $old = Get-DbBytes; $tag = Get-Tag $old }
  if ($Request.Headers['If-Match'] -ne $tag) { return 412, '' }   # changed since the page read it
  $tmp = "$Db.tmp"
  [IO.File]::WriteAllBytes($tmp, $new)
  if ($have) {
    # keep the first version of each day, and every version that was edited in Excel
    $day = Join-Path $backup ('AD23631_database_{0:yyyy-MM-dd}.xlsx' -f (Get-Date))
    if (-not (Test-Path -LiteralPath $day)) { $null = New-Item -ItemType Directory -Force $backup; [IO.File]::WriteAllBytes($day, $old) }
    elseif ($tag -ne $script:mine) { [IO.File]::WriteAllBytes((Join-Path $backup ('AD23631_database_{0:yyyy-MM-dd_HHmmss}.xlsx' -f (Get-Date))), $old) }
    try { [IO.File]::Replace($tmp, $Db, [NullString]::Value) }
    catch {
      Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue
      if ($_.Exception.InnerException -is [IO.IOException]) { return 423, '' }   # open in Excel
      throw
    }
  } else { [IO.File]::Move($tmp, $Db) }
  $script:mine = Get-Tag $new
  return 200, $script:mine
}

$l = New-Object System.Net.HttpListener
$l.Prefixes.Add("http://localhost:$Port/")
$l.Start()
Write-Output "Serving $File at http://localhost:$Port/"
Write-Output "Data is saved in $Db"
while ($l.IsListening) {
  $c = $l.GetContext()
  try {
    $b = [byte[]]@(); $path = $c.Request.Url.AbsolutePath
    $c.Response.Headers.Add('Cache-Control', 'no-store')
    if ($path -in '/', '/AD23631_Mark_Register.html') {
      $b = [IO.File]::ReadAllBytes($File)
      $c.Response.ContentType = 'text/html; charset=utf-8'
    } elseif ($path -eq '/db' -and $c.Request.Headers['X-Register'] -ne '1') {
      $c.Response.StatusCode = 403   # another website cannot send this header, so it cannot reach the data
    } elseif ($path -eq '/db') {
      $c.Response.Headers.Add('X-Register-Db', '1')
      if ($c.Request.HttpMethod -eq 'POST') {
        $code, $tag = Save-Db $c.Request
        $c.Response.StatusCode = $code
        if ($tag) { $c.Response.Headers.Add('X-Tag', $tag) }
      } elseif (-not (Test-Path -LiteralPath $Db)) {
        $c.Response.StatusCode = 204
      } else {
        $d = Get-DbBytes; $tag = Get-Tag $d
        $c.Response.Headers.Add('X-Tag', $tag)
        if ($c.Request.Headers['X-Have'] -eq $tag) { $c.Response.StatusCode = 204 }
        else { $b = $d; $c.Response.ContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
      }
    } else {
      $c.Response.StatusCode = 404
      $b = [Text.Encoding]::UTF8.GetBytes('Not found')
    }
    if ($c.Response.StatusCode -ne 204) { $c.Response.ContentLength64 = $b.Length }
    if ($b.Length -and $c.Request.HttpMethod -ne 'HEAD') { $c.Response.OutputStream.Write($b, 0, $b.Length) }
  } catch { Write-Output "Request failed: $_"; try { $c.Response.StatusCode = 500 } catch {} }
  finally { try { $c.Response.Close() } catch {} }
}
