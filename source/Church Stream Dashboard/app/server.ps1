# Church Stream Dashboard - local helper.
# Serves the dashboard to this PC only and passes commands to vMix, PowerPoint and the mixer.
# Works with the Windows PowerShell 5.1 that ships with Windows 10 and 11.
param([int]$Port = 8770, [switch]$NoBrowser, [switch]$Resume, [switch]$Startup)

$ErrorActionPreference = 'Stop'
$Version   = '1.43.0'
$AppDir    = Split-Path -Parent $MyInvocation.MyCommand.Path
$Root      = Split-Path -Parent $AppDir
$SlidesDir = Join-Path $Root 'Slides'
$MediaDir  = Join-Path $Root 'Media'
$DefaultSongs = Join-Path $Root 'Songs'
$PlanFile  = Join-Path $AppDir 'service.json'
$WelcomeFile = Join-Path $AppDir 'welcome.jpg'
$WelcomeId = '*welcome*'
$script:WelcomePages = 1
$script:WelcomeCard = $false # true when that picture is a slide for one part, not the welcome
$ThumbDir  = Join-Path ([IO.Path]::GetTempPath()) 'church-stream-thumbs'
$Utf8      = New-Object System.Text.UTF8Encoding($false)
foreach ($d in $SlidesDir, $MediaDir, $DefaultSongs, $ThumbDir) {
  if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d) }
}

$SlideExt = '.pptx', '.pptm', '.ppsx', '.ppt'
$MediaTypes = @{ '.mp4'='Video'; '.mov'='Video'; '.wmv'='Video'; '.avi'='Video'; '.mkv'='Video';
                 '.jpg'='Image'; '.jpeg'='Image'; '.png'='Image'; '.mp3'='AudioFile'; '.wav'='AudioFile' }

# Only these vMix functions can be sent.
$AllowedFn = 'PreviewInput','Fade','Cut','FadeToBlack','StartStreaming','StopStreaming',
  'StartRecording','StopRecording','AudioOn','AudioOff','SetVolume','SetMasterVolume',
  'MasterAudioOn','MasterAudioOff','OverlayInput1In','OverlayInput1Out','SetText','FullscreenOn'

$script:VmixHost = '127.0.0.1'
$script:VmixPort = 8088
$script:VmixDownUntil = [DateTime]::MinValue
$script:VmixLastError = ''
$script:VmixGone = $false
$script:ThumbGen = [Guid]::NewGuid().ToString('N')
$script:GenDeck = ''
$script:Booted = $false
$script:SongsDir = $DefaultSongs
$script:SongList = @(); $script:SongLib = $false; $script:SongsGone = ''
$script:SongOpen = @{}      # presentation name as PowerPoint reports it -> song file
$script:MessageName = ''    # the message presentation, so songs can hand back to it

# ---------- Files that must not be lost ----------
# Written beside the old one, then swapped in, and the one before is kept. If the power goes out
# half way through, or Windows leaves the file blank, the one before is used.
function Write-Whole([string]$file, [string]$text) {
  $tmp = "$file.tmp"; $b = $Utf8.GetBytes($text); $s = New-Object IO.FileStream($tmp, [IO.FileMode]::Create); try { $s.Write($b, 0, $b.Length); $s.Flush($true) } finally { $s.Close() }
  if (Test-Path -LiteralPath $file) { try { [IO.File]::Replace($tmp, $file, "$file.bak"); return } catch { } }
  Move-Item -LiteralPath $tmp -Destination $file -Force
}
# Only a real settings object may replace a saved one, never a blank or broken page's leftovers.
function Read-Object([string]$raw, [string]$needs) {
  $o = $null; try { $o = $raw | ConvertFrom-Json } catch { }
  if ($o -isnot [Management.Automation.PSCustomObject] -or ($needs -and -not $o.PSObject.Properties[$needs])) { throw 'That was not saved, because part of it was missing. Close Edify and open it again.' }
  return $o
}
function Test-Whole([string]$file) {
  if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { return $false }
  $t = $null; for ($i = 0; $i -lt 5; $i++) { try { $t = [IO.File]::ReadAllText($file, $Utf8); break } catch { Start-Sleep -Milliseconds 120 } }
  if ($null -eq $t) { return $true } # something else has it open, such as a virus check. That is not damage.
  if ($t.Length -gt 2000000 -and $t.TrimStart().StartsWith('{') -and $t.TrimEnd().EndsWith('}')) { return $true } # Windows PowerShell may not read one this long
  try { return $null -ne ($t | ConvertFrom-Json) } catch { return $false }
}
# The copy before it is used first, then any older ones given. With none of those, the damaged file is set aside so everything still opens.
function Repair-Whole([string]$file, [string[]]$older) {
  if (-not (Test-Path -LiteralPath $file -PathType Leaf) -or (Test-Whole $file)) { return }
  $name = Split-Path -Leaf $file; Copy-Item -LiteralPath $file -Destination "$file.damaged" -Force
  foreach ($f in @("$file.bak") + @($older | Where-Object { $_ })) { if (Test-Whole $f) { Copy-Item -LiteralPath $f -Destination $file -Force; Write-Log "$name was damaged, so an earlier copy was used: $f"; return } }
  Remove-Item -LiteralPath $file -Force; Write-Log "$name was damaged and there was no earlier copy, so it starts fresh. The damaged one was kept as $name.damaged."
}
function Read-Whole([string]$file) { # what a page asked for, or null when there is none
  Repair-Whole $file; if (Test-Path -LiteralPath $file -PathType Leaf) { return [IO.File]::ReadAllText($file, $Utf8) }; return 'null'
}

# ---------- Problem log ----------
# What went wrong and when, for whoever looks after this. The same thing over and over is written once.
$LogFile = Join-Path $AppDir 'problems.txt'
$script:LogLast = ''; $script:LogAt = [DateTime]::MinValue
function Write-Log([string]$text) {
  try {
    $t = ($text -replace '[\x00-\x1f]+', ' ').Trim(); if ($t.Length -gt 400) { $t = $t.Substring(0, 400) }
    if ($t -eq $script:LogLast -and ([DateTime]::UtcNow - $script:LogAt).TotalMinutes -lt 10) { return }
    $script:LogLast = $t; $script:LogAt = [DateTime]::UtcNow
    if ((Test-Path -LiteralPath $LogFile) -and (Get-Item -LiteralPath $LogFile).Length -gt 200KB) { $l = [IO.File]::ReadAllLines($LogFile, $Utf8); [IO.File]::WriteAllLines($LogFile, [string[]]@($l | Select-Object -Last 700), $Utf8) }
    [IO.File]::AppendAllText($LogFile, (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '  ' + $t + "`r`n", $Utf8)
  } catch { }
}
function Get-LogTail { try { if (Test-Path -LiteralPath $LogFile) { return @([IO.File]::ReadAllLines($LogFile, $Utf8) | Select-Object -Last 25) } } catch { }; return @() }

# The church's song library has a folder of slides that are ready to use. When it is there, only those
# are shown, along with any added from Stream. Its other folders are not checked against the book yet.
$ReadySongs = Join-Path '1 - READY TO USE' 'Slides'
$script:SongBook = @()
function Get-SongRoot([string]$dir) { # someone may pick a folder inside the library, so look above it too
  $d = Get-Item -LiteralPath $dir
  for ($i = 0; $i -lt 3 -and $d; $i++) { if (Test-Path -LiteralPath (Join-Path $d.FullName $ReadySongs) -PathType Container) { return $d.FullName }; $d = $d.Parent }
  return (Get-Item -LiteralPath $dir).FullName
}
function Read-Songs {
  $base = $script:SongsDir.TrimEnd('\', '/'); $lib = Test-Path -LiteralPath (Join-Path $base $ReadySongs) -PathType Container
  $script:SongLib = $lib
  $from = $(if ($lib) { (Join-Path $base $ReadySongs), (Join-Path $base 'Added') } else { $base })
  $script:SongList = @(Get-ChildItem -LiteralPath $from -File -Recurse -ErrorAction SilentlyContinue |
    Where-Object { $SlideExt -contains $_.Extension.ToLower() -and $_.Name -notlike '~$*' } |
    Sort-Object Name | Select-Object -First 20000 | ForEach-Object { $_.FullName.Substring($base.Length + 1) })
  if ($lib) { # a song with no number is not in the book. It is found wherever it is in the library
    $have = @{}; foreach ($f in $script:SongList) { $have[[IO.Path]::GetFileName($f)] = 1 }
    $script:SongList += @(Get-ChildItem -LiteralPath $base -File -Recurse -ErrorAction SilentlyContinue | Where-Object { $SlideExt -contains $_.Extension.ToLower() -and $_.Name -notmatch '^(~\$|#?\d)' -and -not $have.ContainsKey($_.Name) } | Sort-Object Name | Select-Object -First 5000 | ForEach-Object { $_.FullName.Substring($base.Length + 1) })
  }
  # Every number in the book with its title, and its file if there is one. Files are found by the number they start with.
  $files = @{}; foreach ($f in $script:SongList) { if ([IO.Path]::GetFileName($f) -match '^#?0*(\d{1,4})[\s._-]') { $n = [int]$Matches[1]; if (-not $files.ContainsKey($n)) { $files[$n] = @() }; $files[$n] += $f } }
  $titles = @{}
  foreach ($csv in (Join-Path $AppDir 'song-index.csv'), (Join-Path $base 'Song List.csv')) { # the list in the song folder wins
    if (-not (Test-Path -LiteralPath $csv -PathType Leaf)) { continue }
    try { foreach ($r in Import-Csv -LiteralPath $csv -Encoding UTF8) { $n = 0; $t = ([string]$r.Title -replace '[\x00-\x1f]', ' ').Trim(); if ([int]::TryParse([string]$r.Number, [ref]$n) -and $n -gt 0 -and $t) { $titles[$n] = $t.Substring(0, [Math]::Min(160, $t.Length)) } } }
    catch { Write-Log "Song list: $($_.Exception.Message)" }
  }
  $book = New-Object Collections.Generic.List[object]
  foreach ($n in @(@($titles.Keys) + @($files.Keys) | Sort-Object -Unique)) {
    $t = $titles[$n]; $l = @($files[$n] | Where-Object { $_ })
    if (-not $t) { $t = ([IO.Path]::GetFileNameWithoutExtension($l[0]) -replace '^#?\d+[\s._-]+', '').Trim() }
    if ($l.Count) { foreach ($f in $l) { $book.Add(@{ n = $n; t = $t; f = $f }) } } else { $book.Add(@{ n = $n; t = $t; f = '' }) }
  }
  $script:SongBook = $book.ToArray()
}

# Lets someone choose the song folder in a Windows box. It waits on its own thread, so the slides never do.
$script:Pick = [hashtable]::Synchronized(@{ state = ''; path = ''; from = '' }); $script:PickRun = $null
$PickScript = @'
param($P)
try {
  Add-Type -AssemblyName System.Windows.Forms
  $o = New-Object Windows.Forms.Form; $o.TopMost = $true; $o.ShowInTaskbar = $false; $o.Opacity = 0; $o.StartPosition = 'CenterScreen'; $o.Show(); $o.Activate()
  $d = New-Object Windows.Forms.FolderBrowserDialog; $d.Description = 'Choose the folder that holds the songs'; $d.ShowNewFolderButton = $false; if ($P.from) { $d.SelectedPath = $P.from }
  if ($d.ShowDialog($o) -eq 'OK') { $P.path = $d.SelectedPath; $P.state = 'done' } else { $P.state = 'none' }
  $d.Dispose(); $o.Close(); $o.Dispose()
} catch { $P.state = 'bad' }
'@
function Start-Pick {
  if ($script:Pick.state -eq 'open') { return }
  if ($script:PickRun) { $script:PickRun.Runspace.Dispose(); $script:PickRun.Dispose() }
  $script:Pick.path = ''; $script:Pick.from = $script:SongsDir; $script:Pick.state = 'open'
  $rs = [Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace(); $rs.ApartmentState = 'STA'; $rs.Open()
  $script:PickRun = [PowerShell]::Create(); $script:PickRun.Runspace = $rs; [void]$script:PickRun.AddScript($PickScript).AddArgument($script:Pick); [void]$script:PickRun.BeginInvoke()
}

$script:MixerHost = ''
$script:Mix = $null
$script:MixDownUntil = [DateTime]::MinValue
$script:MixTry = $null

function Read-Settings {
  $script:MixerHost = ''; $script:OpenVmix = $false
  $script:Rooms = @{ aud = @{ out = 'St/0'; normal = $null }; hall = @{ out = 'Mix/0'; normal = $null }; stream = @{ out = 'Mix/1'; normal = $null } } # as labeled on the church's mixer: AUX 1 is the hall, AUX 2 the stream
  $script:SongsDir = $DefaultSongs; $script:SongsGone = ''
  if (-not (Test-Path -LiteralPath $PlanFile)) { return }
  try {
    $p = [IO.File]::ReadAllText($PlanFile, $Utf8) | ConvertFrom-Json
    $script:OpenVmix = ($p.settings.openVmix -eq $true)
    if ($p.settings.vmixHost -match '^[A-Za-z0-9.\-]+$') { $script:VmixHost = [string]$p.settings.vmixHost }
    if ($p.settings.mixerHost -match '^[A-Za-z0-9.\-]+$') { $script:MixerHost = [string]$p.settings.mixerHost }
    foreach ($k in 'aud', 'hall', 'stream') {
      $x = $p.settings.rooms.$k; if (-not $x) { continue }
      $script:Rooms[$k].out = ''; if ([string]$x.out -match '^(St/0|Mono/0|Mix/1?[0-9]|Mtrx/[0-3])$') { $script:Rooms[$k].out = [string]$x.out }
      $n = $x.normal -as [int]; if ($null -ne $x.normal -and $null -ne $n -and $n -ge -6000 -and $n -le 1000) { $script:Rooms[$k].normal = $n }
    }
    $dir = [string]$p.settings.songsDir
    $port = $p.settings.vmixPort -as [int]; if ($port -gt 0 -and $port -lt 65536) { $script:VmixPort = $port }
    if ($dir -and (Test-Path -LiteralPath $dir -PathType Container)) { $script:SongsDir = Get-SongRoot $dir } elseif ($dir) { $script:SongsGone = $dir } # on a drive that is not plugged in, or moved
  } catch { Write-Log "Reading the settings: $($_.Exception.Message)" }
}

# ---------- vMix ----------
function Test-Port([string]$name, [int]$port, [int]$ms) { $c = New-Object Net.Sockets.TcpClient; try { return [bool]($c.ConnectAsync($name, $port).Wait($ms) -and $c.Connected) } catch { return $false } finally { $c.Close() } }
function Invoke-Vmix([string]$Query, [bool]$IsPoll) {
  if ($IsPoll -and [DateTime]::UtcNow -lt $script:VmixDownUntil) { throw $script:VmixLastError }
  if ($script:VmixGone -and -not (Test-Port $script:VmixHost $script:VmixPort 200)) { # asked quickly first, because Windows takes a second or two to say no
    $script:VmixDownUntil = [DateTime]::UtcNow.AddSeconds(2); $script:VmixLastError = "Can't reach vMix at $($script:VmixHost):$($script:VmixPort)."; throw $script:VmixLastError
  }
  $script:VmixGone = $false
  $url = 'http://{0}:{1}/api/{2}' -f $script:VmixHost, $script:VmixPort, $Query
  $req = [Net.HttpWebRequest][Net.WebRequest]::Create($url)
  $req.Timeout = 2500; $req.ReadWriteTimeout = 2500; $req.Proxy = $null; $req.AllowAutoRedirect = $false
  try {
    $res = $req.GetResponse()
    $moved = [int]$res.StatusCode -ge 300
    try {
      $sr = New-Object IO.StreamReader($res.GetResponseStream(), $Utf8)
      $text = $sr.ReadToEnd()
    } finally { $res.Close() }
    $script:VmixDownUntil = [DateTime]::MinValue
  } catch {
    $web = $_.Exception
    while ($web -and -not ($web -is [Net.WebException])) { $web = $web.InnerException }
    if ($web -and $web.Response) {
      $code = [int]$web.Response.StatusCode
      $web.Response.Close()
      if ($code -eq 401) { throw 'vMix is asking for a password. Keep the password, and in vMix Settings, Web Controller, tick Allow software on this computer access without login.' }
      throw "vMix refused that command (error $code)."
    }
    # Wait a little between retries so PowerPoint controls stay quick while vMix is closed.
    $script:VmixDownUntil = [DateTime]::UtcNow.AddSeconds(3); $script:VmixGone = $true
    $script:VmixLastError = "Can't reach vMix at $($script:VmixHost):$($script:VmixPort)."
    throw $script:VmixLastError
  }
  if ($moved) { throw 'vMix is asking for a password. Keep the password, and in vMix Settings, Web Controller, tick Allow software on this computer access without login.' }
  return $text
}

# Opens vMix with the preset it had last time, so nobody has to go looking for it.
$PresetFile = Join-Path $AppDir 'vmix-preset.txt'
$script:Preset = ''; if (Test-Path -LiteralPath $PresetFile) { try { $script:Preset = [IO.File]::ReadAllText($PresetFile, $Utf8).Trim() } catch { } }
function Save-Preset([string]$xml) {
  if ($xml -notmatch '<preset>([^<]+)</preset>') { return }
  $p = [Net.WebUtility]::HtmlDecode($Matches[1]).Trim(); if ($p -ceq $script:Preset -or $p -notmatch '^[A-Za-z]:\\.+\.vmix$') { return }
  $script:Preset = $p; try { [IO.File]::WriteAllText($PresetFile, $p, $Utf8) } catch { }
}
function Get-VmixExe {
  foreach ($r in ${env:ProgramFiles(x86)}, $env:ProgramFiles, $env:ProgramW6432) { foreach ($n in 'vMix64.exe', 'vMix.exe') { if ($r) { $f = Join-Path $r "vMix\$n"; if (Test-Path -LiteralPath $f) { return $f } } } }
  return ''
}
function Test-VmixOpen { return @(Get-Process -Name 'vMix', 'vMix64' -ErrorAction SilentlyContinue).Count -gt 0 }
function Open-Vmix {
  if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost) { throw 'vMix is on another PC, so open it there.' }
  if (Test-VmixOpen) { throw 'vMix is already open. If it is still loading, give it a minute. If not, check that its Web Controller is on.' }
  $exe = Get-VmixExe; if (-not $exe) { throw 'vMix was not found in its usual place. Open it from its own icon.' }
  if ($script:Preset -and (Test-Path -LiteralPath $script:Preset -PathType Leaf)) { Start-Process -FilePath $exe -ArgumentList "`"$($script:Preset)`"" -WorkingDirectory (Split-Path -Parent $exe) } else { Start-Process -FilePath $exe -WorkingDirectory (Split-Path -Parent $exe) }
  $script:VmixDownUntil = [DateTime]::MinValue; Watch-Front
}

# vMix takes a minute to load, and each window it opens lands on top. While it is starting, the
# dashboard is put back in front. As soon as someone clicks into vMix, it is left alone.
$script:Front = $null
function Watch-Front { $script:Front = @{ from = [DateTime]::Now.AddMinutes(-3); until = [DateTime]::UtcNow.AddMinutes(6); next = [DateTime]::MinValue; up = $null; seen = @{} } }
function Get-DashWindow {
  $t = New-Object Text.StringBuilder 200; $h = [IntPtr]::Zero
  for ($i = 0; $i -lt 200; $i++) { # front to back
    $h = [Gs.Win]::FindWindowEx([IntPtr]::Zero, $h, 'Chrome_WidgetWin_1', [NullString]::Value); if ($h -eq [IntPtr]::Zero) { break }
    if (-not [Gs.Win]::IsWindowVisible($h)) { continue }; [void][Gs.Win]::GetWindowText($h, $t, 200); $n = $t.ToString()
    if ('Edify', 'Service Dashboard' -ccontains $n -or $n -cmatch '^(Stream|Hand Outs|Signs|Mixer|Songs|DVD only|PowerPoint only) - Edify$' -or $n -cmatch '^(Pamphlet \d|Worship duties )' -or $n.StartsWith([string][char]0x26A0)) { return $h }
  }
  return [IntPtr]::Zero
}
function Keep-Front {
  $f = $script:Front; if (-not $f) { return }; $now = [DateTime]::UtcNow; if ($now -lt $f.next) { return }; $f.next = $now.AddMilliseconds(700)
  if ($now -gt $f.until) { $script:Front = $null; return }
  try {
    $mine = @(Get-Process -Name 'vMix', 'vMix64' -ErrorAction SilentlyContinue | Where-Object { $s = $null; try { $s = $_.StartTime } catch { }; -not $s -or $s -gt $f.from }); if (-not $mine.Count) { return }
    if (-not $f.up) { $f.up = $now; $f.until = $now.AddSeconds(150) }
    Add-WindowTools; $h = [Gs.Win]::GetForegroundWindow(); $id = [uint32]0; [void][Gs.Win]::GetWindowThreadProcessId($h, [ref]$id); if (@($mine | ForEach-Object { $_.Id }) -notcontains [int]$id) { return }
    $li = New-Object 'Gs.Win+LI'; $li.size = 8; [void][Gs.Win]::GetLastInputInfo([ref]$li); $idle = [int64][Gs.Win]::GetTickCount() - $li.time
    if ($f.seen.ContainsKey([string]$h) -and $idle -ge 0 -and $idle -lt 1500) { $script:Front = $null; Clear-Top; return } # a person went to vMix on purpose
    $d = Get-DashWindow; if ($d -eq [IntPtr]::Zero -or [Gs.Win]::IsIconic($d)) { return }
    $f.seen[[string]$h] = 1
    foreach ($z in $(if ($script:Boot -and $script:Boot.top) { , -1 } else { -1, -2 })) { [void][Gs.Win]::SetWindowPos($d, [IntPtr]$z, 0, 0, 0, 0, 0x13) }
    [void][Gs.Win]::SetForegroundWindow($d)
  } catch { $script:Front = $null; Write-Log "Keeping Edify in front of vMix: $($_.Exception.Message)" }
}

# ---------- Opening with Windows ----------
# A per-user startup entry, the kind Windows lists under Startup apps. It needs no administrator,
# stores no password, and is the only place the choice is kept, so updates leave it alone.
$RunKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'; $RunName = 'Service Dashboard'
$RunAsk = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run' # where Task Manager notes that one was turned off
$DashExe = Join-Path $Root 'Service Dashboard.exe'
function Read-Reg([string]$k, [string]$n) { try { return (Get-ItemProperty -LiteralPath $k -Name $n -ErrorAction Stop).$n } catch { return $null } }
function Write-Reg([string]$k, [string]$n, [string]$v) { if (-not (Test-Path -LiteralPath $k)) { [void](New-Item -Path $k -Force) }; Set-ItemProperty -LiteralPath $k -Name $n -Value $v -Type String }
function Clear-Reg([string]$k, [string]$n) { Remove-ItemProperty -LiteralPath $k -Name $n -ErrorAction SilentlyContinue }
function Get-RunLine { return "`"$DashExe`" /startup" }
function Test-Startup { # on, off, or turned off in Windows
  if (-not (Read-Reg $RunKey $RunName)) { return 'off' }
  $a = Read-Reg $RunAsk $RunName; if ($a -is [byte[]] -and $a.Length -and ($a[0] -band 1)) { return 'blocked' }
  return 'on'
}
function Set-Startup([bool]$on) {
  if (-not $on) { Clear-Reg $RunKey $RunName; Clear-Reg $RunAsk $RunName; if (Read-Reg $RunKey $RunName) { throw 'Windows did not turn it off. Try again.' }; return }
  if (-not (Test-Path -LiteralPath $DashExe -PathType Leaf)) { throw 'Part of Edify is missing. Run the setup file again.' }
  $l = Get-RunLine; if ($l.Length -gt 255) { throw 'Windows cannot open it from a folder with a name this long.' }
  Clear-Reg $RunAsk $RunName; Write-Reg $RunKey $RunName $l; if ([string](Read-Reg $RunKey $RunName) -cne $l) { throw 'Windows did not save that. Try again.' }
}
function Repair-Startup { # the program's folder was moved or renamed
  try { $l = [string](Read-Reg $RunKey $RunName); if ($l -and $l -cne (Get-RunLine) -and (Test-Path -LiteralPath $DashExe -PathType Leaf) -and -not ($l -match '^"([^"]+)"' -and (Test-Path -LiteralPath $Matches[1]))) { Write-Reg $RunKey $RunName (Get-RunLine) } } catch { }
}

# Full screen is Edge's own, the same as pressing F11, so F11 always gets out of it.
function Get-MainBox { return @(Get-Screens | Where-Object { $_.main })[0] }
function Test-FullScreen([IntPtr]$h) {
  $b = Get-WindowBox $h; $m = Get-MainBox; if (-not $b -or -not $m) { return $false }
  return ($b.l -le $m.l -and $b.t -le $m.t -and $b.r -ge $m.r -and $b.b -ge $m.b -and -not ([Gs.Win]::GetWindowLong($h, -16) -band 0x40000)) # full screen has no sizing border; a maximized window does
}
function Send-F11([IntPtr]$h) { [void][Gs.Win]::PostMessage($h, 0x100, [IntPtr]0x7A, [IntPtr]0x570001); [void][Gs.Win]::PostMessage($h, 0x101, [IntPtr]0x7A, [IntPtr][int64]0xC0570001) }
function Set-OnMain([IntPtr]$h) { # the operator's screen is the one Windows calls main
  $b = Get-WindowBox $h; $m = Get-MainBox; if (-not $b -or -not $m) { return }; $x = ($b.l + $b.r) / 2; $y = ($b.t + $b.b) / 2
  if ([Gs.Win]::IsIconic($h) -or $x -lt $m.l -or $x -ge $m.r -or $y -lt $m.t -or $y -ge $m.b) { [void][Gs.Win]::ShowWindow($h, 9); [void][Gs.Win]::SetWindowPos($h, [IntPtr]::Zero, $m.l + 40, $m.t + 40, [Math]::Min(1280, $m.r - $m.l - 80), [Math]::Min(800, $m.b - $m.t - 80), 0x14) }
}
function Show-Window([IntPtr]$h) { if ([Gs.Win]::IsIconic($h)) { [void][Gs.Win]::ShowWindow($h, 9) }; foreach ($z in -1, -2) { [void][Gs.Win]::SetWindowPos($h, [IntPtr]$z, 0, 0, 0, 0, 0x13) }; [void][Gs.Win]::SetForegroundWindow($h) }
# While vMix loads after signing in, this window stays above it, so vMix never flashes over it.
function Clear-Top { $b = $script:Boot; if (-not $b -or -not $b.top) { return }; $b.top = $false; try { $h = Get-DashWindow; if ($h -ne [IntPtr]::Zero) { [void][Gs.Win]::SetWindowPos($h, [IntPtr](-2), 0, 0, 0, 0, 0x13) } } catch { } }
function Set-Full([bool]$on) {
  Add-WindowTools; Clear-Top; $h = Get-DashWindow; if ($h -eq [IntPtr]::Zero) { throw 'The window was not found. Press F11 on the keyboard instead.' }
  Use-RealPixels { if ((Test-FullScreen $h) -ne $on) { if ($on) { Set-OnMain $h }; Show-Window $h; Send-F11 $h; for ($i = 0; $i -lt 15; $i++) { Start-Sleep -Milliseconds 100; if ((Test-FullScreen $h) -eq $on) { return } } } }
}
function Show-Desktop { # only this window is put away, so nothing on the projector or hall TV moves
  Set-Full $false; $h = Get-DashWindow; if ($h -ne [IntPtr]::Zero) { [void][Gs.Win]::ShowWindow($h, 6) }
}
function Show-Vmix {
  Add-WindowTools; $q = @(Get-Process -Name 'vMix', 'vMix64' -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero })[0]; if (-not $q) { throw 'vMix is not open yet.' }
  $script:Front = $null; Clear-Top; $h = Get-DashWindow; Show-Window $q.MainWindowHandle; if ($h -ne [IntPtr]::Zero) { [void][Gs.Win]::ShowWindow($h, 6) } # this window goes to the taskbar, still full screen
}

# What happens after signing in: this window, full screen, vMix behind it, then the home screen runs its checks.
# One small step at a time from the main loop, so a slow PC only makes it take longer. Nothing here can go live or record.
$script:Boot = $null
function Start-Boot { $n = [DateTime]::UtcNow; $script:Boot = @{ step = 'full'; at = (Get-Date).ToString('o'); since = $n; next = $n; tries = 0; full = $false; top = $false; vmix = 'wait'; say = ''; note = '' } }
function Set-BootVmix([string]$s, [string]$say) { if ($s -ne 'wait') { Clear-Top }; $script:Boot.vmix = $s; $script:Boot.say = $say; if ($say) { Write-Log "Opening with Windows: $say" } }
function Update-Boot {
  $b = $script:Boot; if (-not $b) { return }; $now = [DateTime]::UtcNow; if ($b.step -eq 'done') { if ($b.top -and ($now - $b.next).TotalSeconds -gt 12) { Clear-Top }; return }; if ($now -lt $b.next) { return }; $b.next = $now.AddMilliseconds(800); $age = ($now - $b.since).TotalSeconds
  try {
    if ($b.step -eq 'full') {
      Add-WindowTools; $h = Get-DashWindow
      if ($h -ne [IntPtr]::Zero) { Use-RealPixels { $b.full = Test-FullScreen $h; if (-not $b.full -and $b.tries -lt 4) { $b.tries++; Set-OnMain $h; Show-Window $h; Send-F11 $h; $b.next = [DateTime]::UtcNow.AddSeconds(3) } elseif ($b.full) { Show-Window $h } } }
      if ($b.full -or $b.tries -ge 4 -or $age -gt 90) { if (-not $b.full) { Write-Log 'Opening with Windows: the window did not go full screen.' }; $b.step = 'vmix'; $b.since = $now; if ($h -ne [IntPtr]::Zero) { $b.top = [Gs.Win]::SetWindowPos($h, [IntPtr](-1), 0, 0, 0, 0, 0x13) } }
    } elseif ($b.step -eq 'vmix') {
      $b.step = 'wait'; $b.since = $now
      if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost) { Set-BootVmix 'wait' '' }
      elseif (Test-VmixOpen) { Watch-Front }
      elseif (-not (Get-VmixExe)) { Set-BootVmix 'missing' 'vMix was not found on this PC.'; $b.step = 'done' }
      else {
        if (-not $script:Preset) { $b.note = 'vMix opened without a preset, because none has been used with Edify yet.' } elseif (-not (Test-Path -LiteralPath $script:Preset -PathType Leaf)) { $b.note = "The vMix preset was not found: $($script:Preset)" }
        try { Open-Vmix } catch { Set-BootVmix 'bad' $_.Exception.Message }
      }
    } elseif ($b.step -eq 'wait') {
      $b.next = $now.AddSeconds($(if ($age -gt 240) { 10 } else { 4 })); $x = ''; try { $x = Invoke-Vmix '' $true } catch { $why = $_.Exception.Message }
      if ($x) { Save-Preset $x; $b.vmix = 'ok'; $b.say = ''; $b.step = 'done' }
      elseif ($why -match 'password') { if ($b.vmix -ne 'bad') { Set-BootVmix 'bad' $why } }
      elseif ($age -gt 240 -and $b.vmix -eq 'wait') { if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost) { Set-BootVmix 'bad' 'vMix on the other PC is not answering.' } elseif (Test-VmixOpen) { Set-BootVmix 'slow' 'vMix is open but not answering. It may be asking a question.' } else { Set-BootVmix 'bad' 'vMix closed while it was opening.' } }
      elseif ($age -gt 1800) { $b.step = 'done' }
    }
  } catch { Write-Log "Opening with Windows: $($_.Exception.Message)"; $b.next = $now.AddSeconds(3); if ($b.step -eq 'full' -and ++$b.tries -ge 4) { $b.step = 'vmix'; $b.since = $now } }
}
function Get-Startup {
  $b = $script:Boot; $v = $(if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost) { 'other' } elseif (Get-VmixExe) { 'here' } else { 'missing' })
  return @{ on = (Test-Startup); vmix = $v; preset = $(if ($script:Preset) { Split-Path -Leaf $script:Preset } else { '' }); gone = [bool]($script:Preset -and -not (Test-Path -LiteralPath $script:Preset -PathType Leaf))
            boot = $(if ($b) { @{ step = $b.step; at = $b.at; full = $b.full; vmix = $b.vmix; say = $b.say; note = $b.note } } else { $null }) }
}
function Invoke-Startup($q) {
  switch ([string]$q.do) {
    'on' { Set-Startup $true } 'off' { Set-Startup $false } 'full' { Set-Full $true } 'window' { Set-Full $false } 'desktop' { Show-Desktop } 'showvmix' { Show-Vmix }
    'vmix' { if (-not $script:Boot) { Start-Boot }; $script:Boot.vmix = 'wait'; $script:Boot.say = ''; $script:Boot.step = 'vmix'; $script:Boot.since = [DateTime]::UtcNow; $script:Boot.next = [DateTime]::UtcNow; $script:VmixDownUntil = [DateTime]::MinValue; Update-Boot }
    default { throw 'That is not something it can do.' }
  }
}

# The clicker's receiver looks like a keyboard. If one goes missing during a service, Stream says so.
$script:Keys = @{ at = [DateTime]::MinValue; list = @() }
function Read-Keyboards { Add-WindowTools; return @([Gs.Win]::Keyboards()) }
function Get-Keyboards {
  if (([DateTime]::UtcNow - $script:Keys.at).TotalSeconds -gt 3) { $script:Keys.at = [DateTime]::UtcNow; try { $script:Keys.list = @(Read-Keyboards | ForEach-Object { if ($_ -match '(?i)VID[_&][0-9A-F]+.{0,3}PID[_&][0-9A-F]+') { $Matches[0].ToUpperInvariant() } } | Select-Object -Unique) } catch { $script:Keys.list = @() } }
  return , $script:Keys.list
}

function Test-Live { try { return [bool]((Invoke-Vmix '' $false) -match '<streaming[^>]*>\s*True') } catch { return $false } }

# ---------- Test mode ----------
# Everything is real except the stream: nothing can start streaming or recording from here. It is
# never saved, so closing the dashboard ends it, and it ends by itself after three hours.
$script:TestUntil = [DateTime]::MinValue
function Test-Testing { return ([DateTime]::UtcNow -lt $script:TestUntil) }
function Set-Testing($b) {
  if ($b.on -eq $true) {
    if (Test-Live) { throw 'You are live now. End the stream before testing.' }
    $script:TestUntil = [DateTime]::UtcNow.AddHours(3)
  } else { $script:TestUntil = [DateTime]::MinValue }
}

function Send-VmixCommand($b) {
  if ((Test-Testing) -and [string]$b.fn -match '^(Start|StartStop)(Streaming|Recording)$') { throw 'Test mode is on, so nothing is streamed or recorded.' }
  if ($script:Dvd.on -and [string]$b.fn -match 'StartStopRecording|^StartRecording$|^MasterAudioOn$|MasterAudio$') { throw 'A DVD is playing, so nothing is recorded and the stream stays silent. Stop the DVD first.' }
  if ($AllowedFn -notcontains [string]$b.fn) { throw 'That vMix command is not allowed.' }
  $q = '?Function=' + [string]$b.fn
  foreach ($k in 'Input', 'Value', 'SelectedName', 'Duration') {
    $v = $b.$k
    if ($null -ne $v) { $q += '&' + $k + '=' + [Uri]::EscapeDataString([string]$v) }
  }
  [void](Invoke-Vmix $q $false)
  if ([string]$b.fn -match '^(Start|Stop)Recording$') { $script:BapRec = $Matches[1] -eq 'Start' }
}
$script:BapRec = $false # a baptism is being recorded, so it is stopped if the dashboard closes

# Asks vMix to save one still picture from each camera, for the buttons.
$script:Shots = @{}
function Save-Shots($b) {
  if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost) { throw 'Camera pictures only work when vMix is on this PC.' }
  foreach ($old in @($script:Shots.Values)) { Remove-Item -LiteralPath $old -Force -ErrorAction SilentlyContinue }
  $script:Shots = @{}
  $stamp = [Guid]::NewGuid().ToString('N')
  $i = 0
  foreach ($k in @($b.keys) | Select-Object -First 24) {
    $key = [string]$k
    if ($key -notmatch '^[A-Za-z0-9\-]+$') { continue }
    $i++
    $path = Join-Path $ThumbDir "cam-$stamp-$i.jpg"
    [void](Invoke-Vmix ('?Function=SnapshotInput&Input=' + $key + '&Value=' + [Uri]::EscapeDataString($path)) $false)
    $script:Shots[$key] = $path
  }
}
function Get-Shot([string]$key) {
  $path = $script:Shots[$key]
  if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }
  try { $bytes = [IO.File]::ReadAllBytes($path) } catch { return $null }
  if ($bytes.Length -lt 100) { return $null }
  return ,$bytes
}

# ---------- PowerPoint ----------
$PptBusy = '0x80010001|0x8001010A|busy|rejected'
function Get-PptApp {
  try { return [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') } catch { return $null }
}

function Get-PptShow($app) {
  if ($app -and $app.SlideShowWindows.Count -gt 0) { return $app.SlideShowWindows.Item(1) }
  return $null
}

# PowerPoint says 0x80048240 when it cannot do something yet: it is still starting, its window is hidden,
# or it is in the middle of a change. Waiting a moment and asking again nearly always works.
$PptAsk = 'PowerPoint is not ready. Look for a PowerPoint window that is asking something and close it, then try again. If it keeps happening, close PowerPoint.'
function Test-NotYet($err) {
  for ($e = $err.Exception; $e; $e = $e.InnerException) { if (-2147188160, -2147418111, -2147417846 -contains [int]$e.HResult -or $e.Message -match '0x80048240|0x80010001|0x8001010A|Invalid request') { return $true } }
  return $false
}
function Step-Ppt([string]$what, [scriptblock]$do) { # one step, tried for about two seconds
  for ($i = 1;; $i++) {
    try { return (& $do) }
    catch { if (-not (Test-NotYet $_)) { throw }; if ($i -eq 1 -or $i -eq 5) { Write-Log "PowerPoint, $what, try ${i}: $($_.Exception.Message)" }; if ($i -ge 5) { throw $PptAsk }; Start-Sleep -Milliseconds (150 * $i) }
  }
}
function Get-PptReady { # nothing can be opened or shown while its window is hidden or it is still starting
  $app = Get-PptApp
  if (-not $app) { $app = New-Object -ComObject PowerPoint.Application }
  Step-Ppt 'getting ready' { if ([int]$app.Visible -ne -1) { $app.Visible = -1 }; [void][int]$app.Presentations.Count }
  return $app
}

function Find-Deck($app, [string]$fullName) {
  for ($i = 1; $i -le [int]$app.Presentations.Count; $i++) {
    $d = $app.Presentations.Item($i)
    if ([string]$d.FullName -eq $fullName) { return $d }
  }
  return $null
}

# PowerPoint runs macros by default in files opened by another program. Songs and sermons
# never need them, so they are switched off for every file this opens.
function Open-Deck($app, [string]$Path, [int]$ReadOnly, [int]$Window) {
  $was = $null; $off = $false
  try { $was = [int]$app.AutomationSecurity; $app.AutomationSecurity = 3; $off = ([int]$app.AutomationSecurity -eq 3) } catch { }
  if (-not $off -and '.pptx', '.ppsx' -notcontains [IO.Path]::GetExtension($Path).ToLower()) { throw 'This older or macro file could not be opened safely. Save it as .pptx and try again.' }
  try { return (Step-Ppt 'opening a file' { $app.Presentations.Open($Path, $ReadOnly, 0, $Window) }) }
  catch { if ($_.Exception.Message -match $PptBusy) { throw }; Write-Log "PowerPoint could not open $Path. $($_.Exception.Message)"; throw "PowerPoint could not open $([IO.Path]::GetFileName($Path)). Open it in PowerPoint yourself to see why." }
  finally { if ($null -ne $was) { try { $app.AutomationSecurity = $was } catch { } } }
}

# The message is the last non-song presentation used, or the first one open.
# The sermon chosen for this service. It may have been closed since it was chosen, because closing
# the dashboard closes it too, so it is opened again at the slide it was left on.
function Test-SermonPath([string]$path) {
  if ($path.Length -gt 400 -or $SlideExt -notcontains [IO.Path]::GetExtension($path).ToLower()) { return $false }
  if ($path -match '^https://([a-z0-9\-]+\.sharepoint\.com|d\.docs\.live\.net)/') { return $true }
  return ($path -match $LocalPath -and (Test-Path -LiteralPath $path -PathType Leaf))
}
$LocalPath = '^[A-Za-z]:\\'
function Open-Sermon([string]$path, [int]$at) {
  if (-not $path) { return $null }
  $app = Get-PptApp
  if ($app) { $d = Find-Deck $app $path; if ($d) { $script:MessageName = [string]$d.FullName; return $d } }
  if (-not (Test-SermonPath $path)) { return $null }
  $app = Get-PptReady
  $d = Open-Deck $app $path 0 -1
  $script:MessageName = [string]$d.FullName; $script:Shown[$script:MessageName] = $true
  if ($at -gt 1 -and $at -le [int]$d.Slides.Count) { try { [void]$d.Windows.Item(1).View.GotoSlide($at) } catch { } }
  return $d
}
function Get-MessageDeck($app) {
  if (-not $app -or $app.Presentations.Count -eq 0) { return $null }
  if ($script:MessageName) { $d = Find-Deck $app $script:MessageName; if ($d) { return $d } }
  try { $d = $app.ActivePresentation; if ($d -and -not $script:SongOpen.ContainsKey([string]$d.FullName)) { return $d } } catch { }
  for ($i = 1; $i -le [int]$app.Presentations.Count; $i++) {
    $d = $app.Presentations.Item($i)
    if (-not $script:SongOpen.ContainsKey([string]$d.FullName)) { return $d }
  }
  return $null
}

function Get-PptDeck($app) {
  if (-not $app) { return $null }
  $show = Get-PptShow $app
  if ($show) { return $show.Presentation }
  return Get-MessageDeck $app
}

function Get-ScreenCount {
  try { Add-Type -AssemblyName System.Windows.Forms; return [int][System.Windows.Forms.SystemInformation]::MonitorCount } catch { return 0 }
}

# Once per run: a plain welcome screen, unless something is already on the projector.
function Start-Welcome([string]$mode, [bool]$again) {
  if ($script:Booted -and -not $again) { return @{ show = $false } }
  if (-not $again -and (Get-Roles).projector -and -not (Get-RoleScreen 'projector')) { return @{ show = $false; wait = $true } } # or it would open on top of the dashboard
  $script:Booted = $true
  if (-not $again -and (Get-PptShow (Get-PptApp))) { return @{ show = $false } }
  $script:WelcomeCard = $false; $script:WelcomePages = 1
  Copy-Item -LiteralPath (Join-Path $AppDir 'welcome-start.jpg') -Destination $WelcomeFile -Force
  Invoke-Ppt ([pscustomobject]@{ action = 'welcome'; mode = $mode })
  return @{ show = $true }
}

# Songs are opened here with no editing window. One with a window was opened by a person, who may
# have changes in it, so it is never closed without saving.
function Test-Theirs($deck) { try { return ([int]$deck.Windows.Count -gt 0) } catch { return $false } }

# Starts a slide show, then ends any other, so the projector never drops to the desktop in between.
function Start-Show($app, $deck, [string]$mode, [int]$from) {
  $name = [string]$deck.FullName
  $script:Shown[$name] = $true
  $wasSaved = $deck.Saved
  if ($mode -ne 'keep') {
    # With only one screen, such as a laptop, use a window so the dashboard is not covered.
    $one = (Get-ScreenCount) -eq 1
    $deck.SlideShowSettings.ShowType = $(if ($one) { 2 } else { 1 })
    try { $deck.SlideShowSettings.ShowPresenterView = 0 } catch { }
  }
  if (-not $one) { Set-SlideScreen }
  $window = Step-Ppt 'starting a slide show' { $deck.SlideShowSettings.Run() }
  if (-not $one -and $mode -ne 'keep') { try { Move-SlideShow $window } catch { Write-Log "Moving the slide show: $($_.Exception.Message)" } }
  if ($one) { try { $window.Width = 480; $window.Height = 300; $window.Left = 20; $window.Top = 20 } catch { } }
  try { $deck.Saved = $wasSaved } catch { }
  if ($from -gt 1) { Step-Ppt 'going to the first slide' { [void]$window.View.GotoSlide($from) } }
  for ($i = [int]$app.SlideShowWindows.Count; $i -ge 1; $i--) {
    $w = $app.SlideShowWindows.Item($i)
    $old = $w.Presentation
    if ([string]$old.FullName -eq $name) { continue }
    $at = 0
    try { $at = [int]$w.View.Slide.SlideIndex } catch { }
    Step-Ppt 'ending the last slide show' { [void]$w.View.Exit() }
    if (-not $script:SongOpen.ContainsKey([string]$old.FullName)) {
      $script:MessageName = [string]$old.FullName
      # Leave the editor on the same slide; that is where the message picks up again.
      if ($at -ge 1) { try { [void]$old.Windows.Item(1).View.GotoSlide($at) } catch { } }
    }
  }
  # Close songs that are finished with.
  foreach ($k in @($script:SongOpen.Keys)) {
    if ($k -eq $name) { continue }
    $d = Find-Deck $app $k
    if ($d -and -not (Test-Theirs $d)) { try { $d.Saved = -1; [void]$d.Close() } catch { Write-Log "Closing a song: $($_.Exception.Message)" } }
    $script:SongOpen.Remove($k)
  }
  $script:ThumbGen = [Guid]::NewGuid().ToString('N')
}

# ---------- Closing up ----------
# When Service Dashboard is closed, its presentations close too. Two things are left alone:
# a file with changes nobody has saved, and any presentation this never used.
function Close-Slides {
  try {
    $app = Get-PptApp
    if (-not $app) { return }
    # While live, the slides stay up so the projector and the stream do not drop to the desktop.
    if (Test-Live) { return }
    $show = Get-PptShow $app
    if ($show) { $script:Shown[[string]$show.Presentation.FullName] = $true }
    $ours = @()
    for ($i = 1; $i -le [int]$app.Presentations.Count; $i++) {
      $d = $app.Presentations.Item($i); $n = [string]$d.FullName
      $in = $false
      foreach ($f in $script:SongsDir, $SlidesDir) { if ($f -and $n.StartsWith($f.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) { $in = $true } }
      if ($in -or $script:SongOpen.ContainsKey($n) -or $script:Shown.ContainsKey($n)) { $ours += $d }
    }
    for ($i = [int]$app.SlideShowWindows.Count; $i -ge 1; $i--) {
      $w = $app.SlideShowWindows.Item($i); $n = [string]$w.Presentation.FullName
      if (@($ours | Where-Object { [string]$_.FullName -eq $n }).Count) { try { [void]$w.View.Exit() } catch { } }
    }
    foreach ($d in $ours) {
      try {
        if ($script:SongOpen.ContainsKey([string]$d.FullName) -and -not (Test-Theirs $d)) { $d.Saved = -1 }
        if ([int]$d.Saved -ne 0) { [void]$d.Close() }
      } catch { }
    }
    if ([int]$app.Presentations.Count -eq 0) { [void]$app.Quit() }
  } catch { }
}

function Get-SlideTitle($slide) {
  try {
    if ($slide.Shapes.HasTitle) {
      $t = [string]$slide.Shapes.Title.TextFrame.TextRange.Text
      return ($t -replace '[\r\n\v]+', ' ').Trim()
    }
  } catch { }
  return ''
}

function Get-SlideNotes($slide) {
  try { return ([string]$slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text) -replace '[\r\v]', "`n" }
  catch { return '' }
}

# The slide selected in the PowerPoint editor, so a long series deck can start partway in.
function Get-EditorSlide($deck) {
  try { return [int]$deck.Windows.Item(1).View.Slide.SlideIndex } catch { return 1 }
}

# True once the last slide has shown everything on it.
function Test-LastClick($deck, $view) {
  try {
    if ([int]$view.State -eq 5) { return $true }
    return ([int]$view.Slide.SlideIndex -ge [int]$deck.Slides.Count -and [int]$view.GetClickIndex() -ge [int]$view.GetClickCount())
  } catch { return $false }
}

# Bring slides back if the projector was blanked.
function Clear-Black($show) { if ($show -and [int]$show.View.State -eq 3) { $show.View.State = 1 } }

# PowerPoint can be between two shows for a moment, so what was true a second ago is used until it answers.
$script:PptLast = $null; $script:PptLastAt = [DateTime]::MinValue
function Get-PptState {
  try { $script:PptLast = Read-PptState; try { Step-Script $script:PptLast } catch { Write-Log "Script: $($_.Exception.Message)" }; $script:PptLastAt = [DateTime]::UtcNow; return $script:PptLast }
  catch { if (-not (Test-NotYet $_)) { throw }; if ($script:PptLast -and ([DateTime]::UtcNow - $script:PptLastAt).TotalSeconds -lt 10) { return $script:PptLast }; throw $PptAsk }
}
function Read-PptState {
  try { Update-Camera } catch { Write-Log "Camera window: $($_.Exception.Message)" }
  try { Update-Signs } catch { Write-Log "Signs: $($_.Exception.Message)" }
  Update-Dvd; Update-Hall
  $s = @{ dvd = (Get-DvdState); hall = $script:Hall.mode; signs = @($script:Sign.win.Keys); stage = (Get-StageState); camera = $script:Cam.status; cameraWhy = $script:Cam.why; cameraNote = $script:Cam.note; test = (Test-Testing); keys = (Get-Keyboards); away = @(Get-Away); open = $false; show = $false; slide = 0; total = 0; name = ''; title = ''; notes = '';
          nextTitle = ''; black = $false; ended = $false; last = $false; focus = $true; song = ''; card = $script:WelcomeCard; message = ''; gen = $script:ThumbGen }
  $app = Get-PptApp
  $deck = Get-PptDeck $app
  if (-not $deck) { $script:GenDeck = ''; $script:Present = $false; Set-SongCopy $false; Update-HallCopy; return $s }
  # A different file means new pictures, even when the slide number is the same.
  if ([string]$deck.FullName -ne $script:GenDeck) { $script:GenDeck = [string]$deck.FullName; $script:ThumbGen = [Guid]::NewGuid().ToString('N'); $s.gen = $script:ThumbGen; Clear-Thumbs }
  $s.open = $true
  $msg = Get-MessageDeck $app
  if ($msg) { $s.message = [string]$msg.Name; $s.messagePath = [string]$msg.FullName; $s.messageAt = Get-EditorSlide $msg }
  $s.name = [string]$deck.Name
  $s.total = [int]$deck.Slides.Count
  if ($script:SongOpen.ContainsKey([string]$deck.FullName)) { $s.song = $script:SongOpen[[string]$deck.FullName] }
  $n = Get-EditorSlide $deck
  $show = Get-PptShow $app; $script:Present = ($show -and $s.song -like 'Presenter/*'); if (-not $show -or -not $s.song -or $s.song -eq $WelcomeId) { Set-SongCopy $false }; $s.songCopy = $script:SongCopy; Update-HallCopy; $s.dvd.hall = $script:Copy.why
  if ($show) {
    $s.show = $true
    $state = [int]$show.View.State
    $s.black = ($state -eq 3)
    if ($state -eq 5) {
      # A clicker went past the end: hold the last slide instead of PowerPoint's black screen.
      try { [void]$show.View.GotoSlide($s.total) } catch { $s.ended = $true }
    }
    try { $s.focus = [bool]$show.Active } catch { }
    try { $n = [int]$show.View.Slide.SlideIndex } catch { $n = $s.total }
    $s.last = Test-LastClick $deck $show.View
  }
  $s.slide = $n
  if ($s.total -ge $n -and $n -ge 1) {
    $slide = $deck.Slides.Item($n)
    $s.title = Get-SlideTitle $slide
    $s.notes = Get-SlideNotes $slide
    if ($n -lt $s.total) { $s.nextTitle = Get-SlideTitle ($deck.Slides.Item($n + 1)) }
  }
  return $s
}

function Get-ShowSpot { try { $v = (Get-PptShow (Get-PptApp)).View; return "$([int]$v.State)|$([int]$v.Slide.SlideIndex)|$([int]$v.GetClickIndex())" } catch { return '' } }
function Invoke-Ppt($b) {
  $action = [string]$b.action; $turn = ('next', 'prev', 'black' -contains $action); $was = ''; if ($turn) { $was = Get-ShowSpot }
  for ($i = 1;; $i++) {
    try { Invoke-PptOnce $b; return }
    catch {
      if (-not (Test-NotYet $_)) { throw }
      Write-Log "PowerPoint, $action, try ${i}: $($_.Exception.Message) $([string]$_.InvocationInfo.Line.Trim())"
      if ($turn -and (Get-ShowSpot) -ne $was) { return } # it did turn, so it is not turned twice
      if ($i -ge 4) { throw $PptAsk }
      Start-Sleep -Milliseconds (200 * $i)
    }
  }
}
function Invoke-PptOnce($b) {
  $action = [string]$b.action
  if ($action -eq 'open') {
    $file = Get-ChildItem -LiteralPath $SlidesDir -File | Where-Object { $_.Name -eq [string]$b.value -and $SlideExt -contains $_.Extension.ToLower() } | Select-Object -First 1
    if (-not $file) { throw 'That file is no longer in the Slides folder.' }
    $app = Get-PptReady
    $deck = Open-Deck $app $file.FullName 0 -1
    $script:MessageName = [string]$deck.FullName; $script:Shown[$script:MessageName] = $true
    $script:ThumbGen = [Guid]::NewGuid().ToString('N')
    return
  }
  if ($action -eq 'sermon') { if (-not (Open-Sermon ([string]$b.path) ([int]$b.at))) { throw 'The sermon file was not found. It may have been moved. Choose it again.' }; return }
  if ($action -eq 'welcome') {
    if (-not (Test-Path -LiteralPath $WelcomeFile)) { throw 'Fill in the welcome slide on the Set up page first.' }
    $app = Get-PptReady
    # A one-slide show made from the welcome picture. It loops so a clicker cannot end it.
    $deck = $app.Presentations.Add(0)
    $deck.PageSetup.SlideWidth = 960; $deck.PageSetup.SlideHeight = 540
    $page = $deck.Slides.Add(1, 12)
    [void]$page.Shapes.AddPicture($WelcomeFile, 0, -1, 0, 0, 960, 540)
    for ($n = 2; $n -le $script:WelcomePages; $n++) { [void]$deck.Slides.Add($n, 12).Shapes.AddPicture((Join-Path $AppDir "welcome-$n.jpg"), 0, -1, 0, 0, 960, 540) }
    $deck.SlideShowSettings.LoopUntilStopped = -1
    $deck.Saved = -1
    $script:SongOpen[[string]$deck.FullName] = $WelcomeId
    Start-Show $app $deck ([string]$b.mode) 1
    return
  }
  if ($action -eq 'present') { # the PowerPoint tile: any file in the Slides folder, shown from the start and never taken for the sermon
    $file = Get-ChildItem -LiteralPath $SlidesDir -File | Where-Object { $_.Name -eq [string]$b.value -and $SlideExt -contains $_.Extension.ToLower() } | Select-Object -First 1
    if (-not $file) { throw 'That file is no longer in the Slides folder. Choose it again.' }
    if ($script:Cam.on) { throw 'The baptism camera is on. Turn it off first.' }; if ($script:Dvd.on) { Stop-Dvd '' }; Stop-Signs '' ''
    $app = Get-PptReady; $deck = Find-Deck $app $file.FullName
    if (-not $deck) { $deck = Open-Deck $app $file.FullName -1 0 }
    if ($script:MessageName -eq [string]$deck.FullName) { $script:MessageName = '' }
    $script:SongOpen[[string]$deck.FullName] = 'Presenter/' + $file.Name; $script:ThumbGen = [Guid]::NewGuid().ToString('N')
    Start-Show $app $deck ([string]$b.mode) 1; if (Get-PptShow $app) { Clear-Black (Get-PptShow $app) }; $script:Present = $true; Update-HallCopy
    return
  }
  if ($action -eq 'song') {
    $rel = [string]$b.value
    if ($script:SongList -notcontains $rel) { throw 'That song file was not found. Check the Songs folder in Settings.' }
    $app = Get-PptReady
    $deck = $null
    foreach ($k in @($script:SongOpen.Keys)) { if ($script:SongOpen[$k] -eq $rel) { $deck = Find-Deck $app $k } }
    if ($deck -and (Get-PptShow $app) -and [string](Get-PptShow $app).Presentation.FullName -eq [string]$deck.FullName) { Clear-Black (Get-PptShow $app); return }
    if (-not $deck) {
      # Read-only and with no editing window, so nothing pops up over vMix.
      $deck = Open-Deck $app (Join-Path $script:SongsDir $rel) -1 0
      $script:SongOpen[[string]$deck.FullName] = $rel
    }
    Start-Show $app $deck ([string]$b.mode) 1
    return
  }
  if ($action -eq 'blank') { $w = Get-PptShow (Get-PptApp); if ($w) { $w.View.State = 3 }; return }
  if ($action -eq 'refresh') { $script:ThumbGen = [Guid]::NewGuid().ToString('N'); return }
  if ($action -eq 'start' -and $b.path) { [void](Open-Sermon ([string]$b.path) ([int]$b.at)) }
  $app = Get-PptApp
  $deck = Get-PptDeck $app
  if (-not $deck -and $action -eq 'start') { throw 'The sermon PowerPoint is not open. Choose it, then press the button again.' }
  if (-not $deck) { throw 'No presentation is open in PowerPoint.' }
  $show = Get-PptShow $app
  if ($action -eq 'start') {
    $deck = Get-MessageDeck $app
    if (-not $deck) { throw 'The sermon PowerPoint is not open. Choose it, then press the button again.' }
    if ($show -and [string]$show.Presentation.FullName -eq [string]$deck.FullName) { Clear-Black $show; return }
    Start-Show $app $deck ([string]$b.mode) (Get-EditorSlide $deck)
    return
  }
  if (-not $show -and $action -eq 'goto') {
    $n = [int]$b.value
    if ($n -lt 1 -or $n -gt [int]$deck.Slides.Count) { throw "There is no slide $n." }
    try { [void]$deck.Windows.Item(1).View.GotoSlide($n) } catch { $deck.Windows.Item(1).ViewType = 9; [void]$deck.Windows.Item(1).View.GotoSlide($n) } # it may be in another view, such as the slide sorter
    return
  }
  if (-not $show) { throw 'Start the slide show first.' }
  $view = $show.View
  switch ($action) {
    'next' {
      # Stop on the last slide instead of falling through to PowerPoint's black end screen.
      $atEnd = Test-LastClick $deck $view
      if ($atEnd) { throw 'That was the last slide.' }
      [void]$view.Next()
    }
    'prev'  { [void]$view.Previous() }
    'goto'  {
      $n = [int]$b.value
      if ($n -lt 1 -or $n -gt [int]$deck.Slides.Count) { throw "There is no slide $n." }
      [void]$view.GotoSlide($n)
    }
    'black' { if ([int]$view.State -eq 3) { $view.State = 1 } else { $view.State = 3 } }
    'stop'  { [void]$view.Exit() }
    default { throw 'Unknown slide command.' }
  }
}

function Clear-Thumbs { # left open for weeks, the pictures of old slides would pile up
  try { $old = [DateTime]::UtcNow.AddHours(-1); Get-ChildItem -LiteralPath $ThumbDir -Filter '*.png' -File | Where-Object { $_.LastWriteTimeUtc -lt $old } | Remove-Item -Force -ErrorAction SilentlyContinue } catch { }
}
function Get-SlidePicture([int]$n) {
  $deck = Get-PptDeck (Get-PptApp)
  if (-not $deck -or $n -lt 1 -or $n -gt [int]$deck.Slides.Count) { return $null }
  $slide = $deck.Slides.Item($n)
  $path = Join-Path $ThumbDir ('{0}-{1}.png' -f $script:ThumbGen, [int]$slide.SlideID)
  if (-not (Test-Path -LiteralPath $path)) {
    $h = [int](640 * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
    try { [void]$slide.Export($path, 'PNG', 640, $h) } catch { if (Test-NotYet $_) { return $null }; throw } # the page asks for it again
  }
  return $path
}

# ---------- YouTube name ----------
$YtScript = [IO.File]::ReadAllText((Join-Path $AppDir 'youtube.ps1'), $Utf8)
. ([scriptblock]::Create($YtScript))
$YtFile = Join-Path $AppDir 'youtube.json'
$script:Yt = [hashtable]::Synchronized(@{ job = 0; status = ''; why = ''; watch = 0; run = 0; seen = [DateTime]::MinValue; stats = $null })
$script:YtWatching = $false
$script:YtSign = $null
$script:YtRun = @()

function Get-YtSaved { if (Test-Path -LiteralPath $YtFile) { try { return [IO.File]::ReadAllText($YtFile, $Utf8) | ConvertFrom-Json } catch { } }; return $null }
function Get-YtState {
  $c = Get-YtSaved
  $script:Yt.seen = [DateTime]::UtcNow
  if ($script:YtWatching -and $script:Yt.run -ne $script:Yt.watch) { $script:YtWatching = $false } # it stopped, so it can be started again
  $st = $null; $x = $script:Yt.stats
  if ($x) { $st = @{ viewers = $x.viewers; peak = $x.peak; likes = $x.likes; views = $x.views; health = $x.health; issue = $x.issue; age = [int]([DateTime]::UtcNow - $x.at).TotalSeconds } }
  return @{ stats = $st; watching = $script:YtWatching; key = [bool]$c.id; connected = [bool]$c.refresh; channel = [string]$c.channel; status = $script:Yt.status; why = $script:Yt.why }
}
function Save-Yt($o) { Write-Whole $YtFile (ConvertTo-Json $o) }
function New-Code { $b = New-Object byte[] 48; $g = [Security.Cryptography.RandomNumberGenerator]::Create(); $g.GetBytes($b); return [Convert]::ToBase64String($b).Replace('+', '-').Replace('/', '_').TrimEnd('=') }

function Start-YtThread([string]$Call, [object[]]$With) {
  $ps = [PowerShell]::Create()
  [void]$ps.AddScript($YtScript + "`n" + $Call)
  foreach ($a in $With) { [void]$ps.AddArgument($a) }
  $script:YtRun = @($script:YtRun | Where-Object { if ([string]$_.InvocationStateInfo.State -eq 'Running') { $true } else { $_.Dispose(); $false } }) + @($ps)
  [void]$ps.BeginInvoke()
}

function Invoke-Yt($b) {
  switch ([string]$b.action) {
    'key' { # the file Google gives for a desktop app
      $k = $null; try { $k = ([string]$b.text | ConvertFrom-Json).installed } catch { }
      if (-not $k.client_id -or -not $k.client_secret) { throw 'That is not the right file. Make a client of the type Desktop app, then download its JSON file.' }
      Save-Yt @{ id = [string]$k.client_id; secret = (Protect-Text ([string]$k.client_secret)); refresh = ''; channel = '' }
    }
    'signin' {
      $c = Get-YtSaved; if (-not $c.id) { throw 'Choose the key file first.' }
      $script:YtSign = @{ state = New-Code; verifier = New-Code }
      $h = [Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::ASCII.GetBytes($script:YtSign.verifier))
      $q = @{ client_id = $c.id; redirect_uri = "http://localhost:$Port/"; response_type = 'code'; scope = $YtScope; access_type = 'offline'; prompt = 'consent'; state = $script:YtSign.state
              code_challenge = [Convert]::ToBase64String($h).Replace('+', '-').Replace('/', '_').TrimEnd('='); code_challenge_method = 'S256' }
      Start-Process ('https://accounts.google.com/o/oauth2/v2/auth?' + (ConvertTo-Form $q))
    }
    'forget' {
      $c = Get-YtSaved
      if ($c.refresh) { try { [void](Invoke-Google 'POST' 'https://oauth2.googleapis.com/revoke' $null ('token=' + [Uri]::EscapeDataString((Unprotect-Text $c.refresh))) 'application/x-www-form-urlencoded') } catch { } }
      foreach ($f in $YtFile, "$YtFile.bak") { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
      $script:Yt.job++; $script:Yt.watch++; $script:YtWatching = $false; $script:Yt.stats = $null; $script:Yt.status = ''; $script:Yt.why = ''
    }
    'watch' {
      if ((Test-Testing) -or $script:YtWatching -or -not (Get-YtSaved).refresh) { return }
      $script:YtWatching = $true; $script:Yt.watch++; $script:Yt.run = $script:Yt.watch; $script:Yt.stats = $null; $script:Yt.seen = [DateTime]::UtcNow
      Start-YtThread "Start-YtWatch `$args[0] `$args[1] `$args[2] `$args[3]" @($script:Yt, $YtFile, $script:Yt.watch, 15)
    }
    'unwatch' { $script:YtWatching = $false; $script:Yt.watch++ }
    'dismiss' { $script:Yt.status = ''; $script:Yt.why = '' }
    'name' {
      if (Test-Testing) { return }
      if (-not (Get-YtSaved).refresh) { return }
      $t = ([string]$b.title -replace '[<>\r\n]', ' ').Trim(); if (-not $t) { return }
      if ($t.Length -gt 100) { $t = $t.Substring(0, 100).Trim() }
      $script:Yt.job++; $script:Yt.status = 'working'; $script:Yt.why = ''
      Start-YtThread "Start-YtNaming `$args[0] `$args[1] `$args[2] `$args[3] `$args[4] `$args[5]" @($script:Yt, $YtFile, $t, $script:Yt.job, 6, 100)
    }
  }
}

# Google sends the browser back here after the sign-in.
function Complete-YtSignIn($ctx) {
  $q = $ctx.Request.QueryString; $msg = 'YouTube is connected. You can close this tab.'
  try {
    if (-not $script:YtSign -or [string]$q['state'] -cne $script:YtSign.state) { throw 'That sign-in had expired. Start it again from Settings.' }
    $sign = $script:YtSign; $script:YtSign = $null
    if (-not $q['code']) { throw 'The sign-in was canceled.' }
    $c = Get-YtSaved
    $f = @{ client_id = $c.id; client_secret = (Unprotect-Text $c.secret); code = [string]$q['code']; code_verifier = $sign.verifier; grant_type = 'authorization_code'; redirect_uri = "http://localhost:$Port/" }
    $t = Invoke-Google 'POST' $YtToken $null (ConvertTo-Form $f) 'application/x-www-form-urlencoded'
    if (-not $t.refresh_token) { throw 'Google did not finish the sign-in. Try it again.' }
    $ch = @((Invoke-Google 'GET' "$YtApi/channels?part=snippet&mine=true" @{ Authorization = 'Bearer ' + $t.access_token } $null '').items)[0]
    if (-not $ch) { throw 'That Google account has no YouTube channel. Sign in again and choose the church channel.' }
    Save-Yt @{ id = $c.id; secret = $c.secret; refresh = (Protect-Text $t.refresh_token); channel = [string]$ch.snippet.title }
    $script:Yt.status = ''; $script:Yt.why = ''
  } catch { $msg = $_.Exception.Message }
  Send-Text $ctx 200 'text/html' ('<!DOCTYPE html><meta charset="utf-8"><title>Edify</title><body style="font:600 24px Segoe UI,sans-serif;background:#081124;color:#f3f6fb;display:grid;place-items:center;height:90vh;text-align:center"><p>' + [Net.WebUtility]::HtmlEncode($msg) + '</p>')
}

# ---------- Camera on the projector ----------
# vMix HD has one full screen output and the hall TV uses it, so for a baptism the camera is
# shown on the projector by its own Edge window, on top of the slides.
$script:Cam = @{ on = $false; status = ''; why = ''; name = ''; proc = $null; rect = $null; since = [DateTime]::MinValue; mirror = $false; note = ''; tries = 0 }
$CamProfile = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'ServiceDashboard\camera'

function Add-WindowTools {
  if ('Gs.Win' -as [type]) { return }
  Add-Type -Namespace Gs -Name Win -MemberDefinition @'
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] public struct RECT { public int L; public int T; public int R; public int B; }
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool GetWindowRect(System.IntPtr h, out RECT r);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetWindowPos(System.IntPtr h, System.IntPtr after, int x, int y, int w, int t, uint flags);
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, CharSet = System.Runtime.InteropServices.CharSet.Unicode)] public struct DD { public int cb; [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst = 32)] public string Name; [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst = 128)] public string Text; public int Flags; [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst = 128)] public string Id; [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst = 128)] public string Key; }
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] public static extern bool EnumDisplayDevices(string device, uint i, ref DD d, uint flags);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool PostMessage(System.IntPtr h, uint m, System.IntPtr w, System.IntPtr l);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern System.IntPtr GetForegroundWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetForegroundWindow(System.IntPtr h);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool IsIconic(System.IntPtr h);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool IsWindowVisible(System.IntPtr h);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] public static extern System.IntPtr FindWindowEx(System.IntPtr parent, System.IntPtr after, string cls, string title);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] public static extern int GetWindowText(System.IntPtr h, System.Text.StringBuilder s, int max);
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] public struct LI { public uint size; public uint time; }
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool GetLastInputInfo(ref LI i);
[System.Runtime.InteropServices.DllImport("kernel32.dll")] public static extern uint GetTickCount();
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool ShowWindow(System.IntPtr h, int how);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern int GetWindowLong(System.IntPtr h, int i);
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] public struct RD { public System.IntPtr h; public uint type; }
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern uint GetRawInputDeviceList([System.Runtime.InteropServices.In, System.Runtime.InteropServices.Out] RD[] l, ref uint n, uint size);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] static extern uint GetRawInputDeviceInfo(System.IntPtr h, uint what, System.Text.StringBuilder s, ref uint n);
// The names of the keyboards plugged in. A clicker's receiver is one. No keys are read.
public static string[] Keyboards() {
  uint n = 0, z = (uint)System.Runtime.InteropServices.Marshal.SizeOf(typeof(RD)); GetRawInputDeviceList(null, ref n, z); if (n == 0) return new string[0];
  RD[] l = new RD[n + 8]; n += 8; uint got = GetRawInputDeviceList(l, ref n, z); System.Collections.Generic.List<string> o = new System.Collections.Generic.List<string>(); if (got == 0xFFFFFFFF) return new string[0];
  for (int i = 0; i < got; i++) { if (l[i].type != 1) continue; System.Text.StringBuilder s = new System.Text.StringBuilder(600); uint c = 600; if (GetRawInputDeviceInfo(l[i].h, 0x20000007, s, ref c) != 0xFFFFFFFF && s.Length > 0) o.Add(s.ToString()); }
  return o.ToArray();
}
'@
}

function Get-WindowBox([IntPtr]$h) {
  $box = New-Object 'Gs.Win+RECT'
  if (-not [Gs.Win]::GetWindowRect($h, [ref]$box)) { return $null }
  return @{ l = $box.L; t = $box.T; r = $box.R; b = $box.B }
}

# The projector's own screen, or wherever the slides are if the screens have not been worked out.
function Get-ProjectorBox {
  Add-WindowTools
  $p = Get-RoleScreen 'projector'; if ($p) { return @{ l = $p.l; t = $p.t; r = $p.r; b = $p.b } }
  $show = Get-PptShow (Get-PptApp)
  if (-not $show) { return $null }
  return Get-WindowBox ([IntPtr][int64]$show.HWND)
}

function Open-CameraWindow($box, [bool]$one) {
  $page = "http://localhost:$Port/open?to=camera&t=$(New-Ticket)"
  $flags = "--user-data-dir=`"$CamProfile`" --no-first-run --no-default-browser-check --auto-accept-camera-and-microphone-capture --window-size=480,300"
  if ($one) { $flags += " --app=$page --window-position=60,60" }
  else {
    $x = [int](($box.l + $box.r) / 2) - 240; $y = [int](($box.t + $box.b) / 2) - 150
    $flags += " --window-position=$x,$y --kiosk $page --edge-kiosk-type=fullscreen"
  }
  $edge = Get-AppPath 'msedge.exe'; if (-not $edge) { throw 'Microsoft Edge was not found.' }
  return Start-Process -FilePath $edge -ArgumentList $flags -PassThru
}

# The camera and the signs each have their own full screen Edge window, known by its title.
function Get-EdgeWindow([string]$title) {
  foreach ($q in Get-Process msedge -ErrorAction SilentlyContinue) { if ($q.MainWindowTitle -like "$title*") { return $q.MainWindowHandle } }
  return [IntPtr]::Zero
}
function Close-EdgeWindow([string]$title, $proc) {
  Add-WindowTools; $h = Get-EdgeWindow $title
  if ($h -ne [IntPtr]::Zero) { [void][Gs.Win]::PostMessage($h, 0x10, [IntPtr]::Zero, [IntPtr]::Zero) } elseif ($proc) { try { $proc.Kill() } catch { } }
}
# $null when the window is gone, $false when it was on the wrong screen, otherwise it is kept on top.
function Set-EdgeOnTop([string]$title, $box) {
  Add-WindowTools; $h = Get-EdgeWindow $title
  if ($h -eq [IntPtr]::Zero) { return $null }
  $w = Get-WindowBox $h
  $cx = ($w.l + $w.r) / 2; $cy = ($w.t + $w.b) / 2
  if ($cx -lt $box.l -or $cx -gt $box.r -or $cy -lt $box.t -or $cy -gt $box.b) {
    # It opened somewhere else, so it is moved, then looked at again.
    [void][Gs.Win]::SetWindowPos($h, [IntPtr](-1), $box.l, $box.t, $box.r - $box.l, $box.b - $box.t, 0x10); return $false
  }
  [void][Gs.Win]::SetWindowPos($h, [IntPtr](-1), 0, 0, 0, 0, 0x13)
  return $true
}

function Close-CameraWindow { Close-EdgeWindow 'Service Dashboard Camera' $script:Cam.proc }
function Set-CameraOnTop($box) { return (Set-EdgeOnTop 'Service Dashboard Camera' $box) }
function Open-Mirror($to, $from) { return Start-StageExe "/mirror `"$($to.name)`" `"$($from.name)`" $PID" }
# The camera would not open here, often because vMix has it to itself. The hall TV is already
# showing it, so the projector gets a copy of the hall TV instead.
function Use-Mirror([string]$why) {
  $to = Get-RoleScreen 'projector'; $from = Get-RoleScreen 'hall'
  if ($script:Cam.mirror -or -not $to -or -not $from) { Stop-Camera $why; return }
  try { Close-CameraWindow } catch { }
  try { $script:Cam.proc = Open-Mirror $to $from; $script:Cam.mirror = $true; $script:Cam.note = $why; $script:Cam.status = 'on'; $script:Cam.since = [DateTime]::UtcNow } catch { Stop-Camera $why }
}

function Stop-Camera([string]$why) {
  if ($script:Cam.on) { try { if ($script:Cam.mirror) { $script:Cam.proc.Kill() } else { Close-CameraWindow } } catch { } }
  $script:Cam.mirror = $false; $script:Cam.note = ''; $script:Cam.tries = 0
  $script:Cam.on = $false; $script:Cam.status = ''; $script:Cam.why = $why; $script:Cam.proc = $null
}

function Set-Camera($b) {
  if ($b.status) { # from the camera window itself
    if (-not $script:Cam.on -or $script:Cam.mirror) { return }
    if ([string]$b.status -eq 'ready') { $script:Cam.status = 'ready' } else { Use-Mirror ([string]$b.why) }
    return
  }
  if (-not $b.on) { Stop-Camera ''; return }
  if ($script:Cam.on) { return }
  if ($script:Dvd.on) { Stop-Dvd '' }; Stop-HallCopy; Stop-Signs 'projector' ''
  $one = (Get-ScreenCount) -eq 1
  $box = Get-ProjectorBox
  if (-not $box -and -not $one) { $script:Cam.why = 'Nothing is on the projector yet, so its screen is not known.'; return }
  $script:Cam.name = [string]$b.name; $script:Cam.rect = $box; $script:Cam.one = $one; $script:Cam.why = ''
  $script:Cam.on = $true; $script:Cam.status = 'starting'; $script:Cam.since = [DateTime]::UtcNow
  try { $script:Cam.proc = Open-CameraWindow $box $one } catch { Use-Mirror 'Microsoft Edge did not open.' }
}

# Called on every poll: puts the window in place and gives up if it never appears.
function Update-Camera {
  if (-not $script:Cam.on) { return }
  $age = ([DateTime]::UtcNow - $script:Cam.since).TotalSeconds
  if ($script:Cam.mirror) { if ($script:Cam.proc -and $script:Cam.proc.HasExited) { Stop-Camera $(if ($script:Cam.note) { $script:Cam.note } else { 'The copy of the hall TV closed.' }) }; return }
  if ($script:Cam.status -eq 'ready' -and -not $script:Cam.one) {
    $ok = Set-CameraOnTop $script:Cam.rect
    if ($null -eq $ok) { Stop-Camera 'The camera window was closed.'; return }
    if (-not $ok) { $script:Cam.tries++; if ($script:Cam.tries -gt 5) { Use-Mirror 'The camera opened on the wrong screen, so it was closed.' }; return }
    $script:Cam.status = 'on'
  }
  elseif ($script:Cam.status -eq 'ready') { $script:Cam.status = 'on' }
  elseif ($script:Cam.status -eq 'starting' -and $age -gt 15) { Use-Mirror 'The camera did not start in time.' }
}

# ---------- The hall TV as a copy of the projector ----------
# For the PowerPoint tile and for DVDs. The hall TV normally shows vMix, so this puts a copy of the
# projector over it. vMix is not needed, and what it streams does not change.
$script:SongCopy = $false # a song is on the projector and the stream shows only its title, so the hall TV copies the projector
$script:Present = $false; $script:Copy = @{ proc = $null; at = [DateTime]::MinValue; why = '' }
function Stop-HallCopy { $p = $script:Copy.proc; $script:Copy.proc = $null; $script:Copy.why = ''; if ($p) { try { if (-not $p.HasExited) { $p.Kill() } } catch { } } }
function Set-SongCopy([bool]$on) { $script:SongCopy = $on; $script:Hall.still = $on } # the small picture then comes from vMix, so it shows what people online see
function Update-HallCopy {
  $c = $script:Copy; $need = ($script:Present -or $script:Dvd.on -or $script:SongCopy) -and -not $script:Cam.on
  if (-not $need) { if ($c.proc -or $c.why) { Stop-HallCopy }; return }
  if ($c.proc -and -not $c.proc.HasExited) { return }
  if (([DateTime]::UtcNow - $c.at).TotalSeconds -lt 3) { return }; $c.at = [DateTime]::UtcNow; $c.proc = $null
  if ((Get-ScreenCount) -eq 1) { return }
  try {
    $to = Get-RoleScreen 'hall'; $from = Get-RoleScreen 'projector'
    if (-not $to -or -not $from) { $c.why = $(if (-not $from) { 'The projector is not set. Choose it in Screens.' } else { 'The hall TV is not set or is off. Choose it in Screens.' }); return }
    $c.proc = Open-Mirror $to $from; $c.why = ''
  } catch { $c.why = $_.Exception.Message }
}

# ---------- DVDs ----------
# Plays with VLC, a free player, because Windows cannot play DVDs by itself. It covers the
# projector, so the slide that was up is still there afterward. VLC takes its orders on this PC
# only, with a new password each time.
$script:Dvd = @{ on = $false; proc = $null; port = 0; pass = ''; why = ''; since = [DateTime]::MinValue; looked = [DateTime]::MinValue; box = $null; state = ''; time = 0; length = 0; menu = $false; chapter = 0; chapters = 0; played = $false; name = ''; title = 0; from = 0; over = 0; titles = @() }
$script:Disc = [hashtable]::Synchronized(@{ list = @(); at = [DateTime]::MinValue; busy = $false; key = ''; titles = @() })
$DiscScript = @'
param($S)
# Every title on the disc with its length, read from the disc's own index. A show has one for each episode.
function Read-Titles([string]$dir) {
  $n4 = { param($b, $o) [long]$b[$o] * 16777216 + [long]$b[$o + 1] * 65536 + [long]$b[$o + 2] * 256 + [long]$b[$o + 3] }; $n2 = { param($b, $o) [int]$b[$o] * 256 + [int]$b[$o + 1] }; $bcd = { param($x) [int][Math]::Floor($x / 16) * 10 + ($x -band 15) }
  $v = [IO.File]::ReadAllBytes((Join-Path $dir 'VIDEO_TS.IFO')); $o = (& $n4 $v 0xC4) * 2048; $sets = @{}; $l = @()
  for ($i = 0; $i -lt [Math]::Min(99, (& $n2 $v $o)); $i++) {
    try {
      $e = $o + 8 + $i * 12; $k = 'VTS_{0:00}_0.IFO' -f [int]$v[$e + 6]; if (-not $sets[$k]) { $sets[$k] = [IO.File]::ReadAllBytes((Join-Path $dir $k)) }; $t = $sets[$k]
      $p = (& $n4 $t 0xC8) * 2048; $q = $p + (& $n4 $t ($p + 8 + ([int]$v[$e + 7] - 1) * 4)); $g = (& $n4 $t 0xCC) * 2048; $c = $g + (& $n4 $t ($g + 12 + ((& $n2 $t $q) - 1) * 8))
      $l += @{ n = $i + 1; sec = (& $bcd $t[$c + 4]) * 3600 + (& $bcd $t[$c + 5]) * 60 + (& $bcd $t[$c + 6]) }
    } catch { }
  }
  return $l
}
try { # an empty or slow drive can take several seconds to answer
  $l = @(); foreach ($v in [IO.DriveInfo]::GetDrives()) { if ([string]$v.DriveType -eq 'CDRom') { $r = $false; $n = ''; try { if ($v.IsReady) { $r = (Test-Path -LiteralPath (Join-Path $v.Name 'VIDEO_TS')); $n = [string]$v.VolumeLabel } } catch { }; $ts = @(); if ($r) { $key = "$n $($v.TotalSize)"; if ($S.key -eq $key) { $ts = $S.titles } else { try { $ts = @(Read-Titles (Join-Path $v.Name 'VIDEO_TS')) } catch { }; $S.titles = $ts; $S.key = $key } }; $l += @{ drive = $v.Name; ready = $r; name = $n; titles = $ts } } }
  $S.list = $l
} catch { } finally { $S.at = [DateTime]::UtcNow; $S.busy = $false }
'@
function Find-Discs {
  if ($script:Disc.busy -or ([DateTime]::UtcNow - $script:Disc.at).TotalSeconds -lt 3) { return }
  $script:Disc.busy = $true; $p = [PowerShell]::Create(); [void]$p.AddScript($DiscScript).AddArgument($script:Disc); [void]$p.BeginInvoke()
}
function Get-VlcPath {
  $f = Get-AppPath 'vlc.exe'; if ($f) { return $f }
  foreach ($k in 'HKLM:\SOFTWARE\VideoLAN\VLC', 'HKLM:\SOFTWARE\WOW6432Node\VideoLAN\VLC') { try { if (Test-Path $k) { $f = Join-Path ([string](Get-ItemProperty $k).InstallDir) 'vlc.exe'; if (Test-Path -LiteralPath $f) { return $f } } } catch { } }
  foreach ($r in $env:ProgramFiles, ${env:ProgramFiles(x86)}) { if ($r) { $f = Join-Path $r 'VideoLAN\VLC\vlc.exe'; if (Test-Path -LiteralPath $f) { return $f } } }
  return ''
}
function Open-Vlc([string]$line) { return Start-Process -FilePath (Get-VlcPath) -ArgumentList $line -PassThru }
function Invoke-Vlc([string]$q) {
  $r = [Net.HttpWebRequest][Net.WebRequest]::Create("http://127.0.0.1:$($script:Dvd.port)/requests/status.json$q"); $r.Timeout = 600; $r.ReadWriteTimeout = 600; $r.Proxy = $null; $r.KeepAlive = $false
  $r.Headers['Authorization'] = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(':' + $script:Dvd.pass))
  $a = $r.GetResponse(); try { $s = New-Object IO.StreamReader($a.GetResponseStream(), $Utf8); return ($s.ReadToEnd() | ConvertFrom-Json) } finally { $a.Close() }
}
function Get-DvdState {
  $d = $script:Dvd
  return @{ on = $d.on; state = $d.state; time = $d.time; length = $d.length; menu = $d.menu; chapter = $d.chapter; chapters = $d.chapters; title = $d.title; over = ($d.over -gt 0 -and $d.over -eq $d.title -and $d.state -eq 'paused'); titles = @($d.titles); why = $d.why; name = $d.name; hall = $script:Copy.why }
}
function Get-DvdDiscs { Find-Discs; return @{ vlc = [bool](Get-VlcPath); looked = ($script:Disc.at -ne [DateTime]::MinValue); discs = @($script:Disc.list | ForEach-Object { @{ drive = $_.drive; ready = $_.ready; name = $_.name; titles = @($_.titles) } }) } }
function Stop-Dvd([string]$why) {
  $d = $script:Dvd; $p = $d.proc; $d.on = $false; $d.proc = $null; $d.why = $why; $d.state = ''
  if ($p) { try { if (-not $p.HasExited) { $p.Kill() } } catch { } }
  if (-not $script:Present) { Stop-HallCopy }; $script:Tv.looked = [DateTime]::MinValue; Update-Stage
}
function Start-Dvd([string]$drive, [int]$title, [int]$from) {
  if ($script:Dvd.on) { return }
  if ($script:Cam.on) { throw 'The baptism camera is on. Turn it off first.' }
  if (-not (Get-VlcPath)) { throw 'DVDs need VLC, a free player from videolan.org. Install it once, then try again.' }
  $disc = @($script:Disc.list | Where-Object { $_.ready -and (-not $drive -or $_.drive -eq $drive) })[0]; if (-not $disc) { throw 'There is no DVD in the drive. Put it in, wait a few seconds, then try again.' }
  $one = (Get-ScreenCount) -eq 1; $box = Get-RoleScreen 'projector'; if (-not $box -and -not $one) { throw 'The projector is not set or is off. Choose it in Screens.' }; if ($box) { $box = Get-RealBox $box }
  Stop-Signs '' ''
  $d = $script:Dvd; $d.pass = (New-Code) -replace '[^A-Za-z0-9]', ''; $l = New-Object Net.Sockets.TcpListener ([Net.IPAddress]::Loopback), 0; $l.Start(); $d.port = $l.LocalEndpoint.Port; $l.Stop()
  $line = "--intf http --http-host 127.0.0.1 --http-port $($d.port) --http-password $($d.pass) --no-embedded-video --no-video-title-show --no-osd --no-loop --no-repeat --no-metadata-network-access --video-title `"Service Dashboard DVD`""
  if (-not $one) { $line += " --no-video-deco --video-on-top --fullscreen --video-x=$([int]($box.l + 40)) --video-y=$([int]($box.t + 40))" }
  $d.why = ''; $d.state = 'starting'; $d.time = 0; $d.length = 0; $d.menu = $false; $d.chapter = 0; $d.chapters = 0; $d.played = $false; $d.title = 0; $d.over = 0; $d.from = [Math]::Max(0, $from); $d.titles = @($disc.titles); $d.name = [string]$disc.name; $d.box = $(if ($one) { $null } else { $box }); $d.since = [DateTime]::UtcNow; $d.looked = [DateTime]::UtcNow
  try { $d.proc = Open-Vlc "$line `"dvd:///$($disc.drive.Replace('\', '/').TrimStart('/'))$(if ($title -gt 0) { "#$title" })`"" } catch { throw 'VLC did not open. Open VLC yourself once, then try again.' }
  $d.on = $true; Update-HallCopy; $script:Tv.looked = [DateTime]::MinValue; Update-Stage
}
function Set-DvdWindow { # VLC can open on another screen, so it is moved to the projector and kept on top
  $d = $script:Dvd; if (-not $d.box) { return }
  try {
    Add-WindowTools; $d.proc.Refresh(); $h = $d.proc.MainWindowHandle; if ($h -eq [IntPtr]::Zero) { return }; $b = $d.box
    Use-RealPixels { $w = Get-WindowBox $h
    if ([Math]::Abs($w.l - $b.l) + [Math]::Abs($w.t - $b.t) + [Math]::Abs($w.r - $b.r) + [Math]::Abs($w.b - $b.b) -gt 8) { [void][Gs.Win]::SetWindowPos($h, [IntPtr](-1), $b.l, $b.t, $b.r - $b.l, $b.b - $b.t, 0x10) } else { [void][Gs.Win]::SetWindowPos($h, [IntPtr](-1), 0, 0, 0, 0, 0x13) } }
  } catch { }
}
function Test-OnAir { # is vMix streaming or recording?
  try { $x = [xml](Invoke-Vmix '' $true) } catch { return $false }; return ([string]$x.vmix.streaming.InnerText + [string]$x.vmix.streaming -match 'True' -or [string]$x.vmix.recording.InnerText + [string]$x.vmix.recording -match 'True')
}
function Test-DvdHidden { # while streaming or recording, vMix must show the holding picture, or black, with its sound off
  try { $x = [xml](Invoke-Vmix '' $true) } catch { return $true }
  if (-not (Test-OnAir)) { return $true }
  $on = @($x.vmix.inputs.input | Where-Object { [string]$_.number -eq [string]$x.vmix.active })[0]
  return ([string]$x.vmix.recording.InnerText + [string]$x.vmix.recording -notmatch 'True' -and [string]$x.vmix.audio.master.muted -eq 'True' -and ([string]$x.vmix.fadeToBlack -eq 'True' -or [string]$on.title -match 'watching a video'))
}
function Stop-ThisPC { Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\shutdown.exe') -ArgumentList '/s /t 0' -WindowStyle Hidden } # nothing is forced, so work that is not saved can still be saved
function Update-Dvd {
  $d = $script:Dvd; if (-not $d.on -or ([DateTime]::UtcNow - $d.looked).TotalMilliseconds -lt 900) { return }; $d.looked = [DateTime]::UtcNow; $age = ([DateTime]::UtcNow - $d.since).TotalSeconds
  if ($d.proc.HasExited) { Stop-Dvd $(if ($age -lt 8) { 'VLC closed right away. Open VLC yourself once, answer its questions, then try again.' } else { 'The DVD player was closed.' }); return }
  if ($d.only -and ([DateTime]::UtcNow - $d.air).TotalSeconds -gt 3) { $d.air = [DateTime]::UtcNow; if (Test-OnAir) { Stop-Dvd 'vMix started to stream or record, so the DVD was stopped. Use the DVD button in Stream during a service.'; return } }
  if (-not $d.only -and ([DateTime]::UtcNow - $d.air).TotalSeconds -gt 3) { # Stream covers it. This still works with Stream closed, or when somebody changes vMix by hand
    $d.air = [DateTime]::UtcNow; if (Test-DvdHidden) { $d.seen = 0 } else { $d.seen++; if ($d.seen -ge 3) { Stop-Dvd 'vMix was changed while the DVD was on, so the DVD was stopped to keep it off the stream.'; return } }
  }
  Set-DvdWindow
  try {
    $s = Invoke-Vlc ''; $st = [string]$s.state
    if ($st -eq 'playing' -or $st -eq 'paused') {
      if (-not $d.played) { $d.played = $true; try { [void](Invoke-Vlc '?command=volume&val=256') } catch { } }
      $d.state = $st; $d.time = [int]$s.time; $d.length = [int]$s.length; $d.title = [int]$s.information.title; $d.menu = ($d.title -eq 0); $d.chapter = [int]$s.information.chapter + 1; $d.chapters = @($s.information.chapters).Count
      if ($d.from -gt 0 -and $d.title -gt 0 -and $st -eq 'playing') { $go = $d.from; $d.from = 0; if ($go -lt $d.length - 5) { [void](Invoke-Vlc "?command=seek&val=$go") } }
      # It holds at the end of an episode, so the next one does not start by itself.
      elseif ($st -eq 'playing' -and $d.title -gt 0 -and $d.length -ge 30 -and $d.over -ne $d.title -and $d.length - $d.time -le 2) { $d.over = $d.title; [void](Invoke-Vlc '?command=pl_forcepause'); $d.state = 'paused' }
      elseif ($d.over -and ($d.over -ne $d.title -or $d.length - $d.time -gt 5)) { $d.over = 0 }
    } elseif ($d.played) { Stop-Dvd 'The DVD is over.'; return }
  } catch { }
  if (-not $d.played -and $age -gt 30) { Stop-Dvd 'The DVD would not play. Wipe the disc and try again, or try it in VLC to see why.' }
}
function Invoke-Dvd($b) {
  $do = [string]$b.do; if ($do -eq 'start') { $only = ($b.only -eq $true); if ($only -and (Test-OnAir)) { throw 'vMix is streaming or recording. Open Stream and use its DVD button, so the DVD is kept off the stream.' }; Start-Dvd ([string]$b.drive) ([int]$b.title) ([int]$b.at); $script:Dvd.only = $only; $script:Dvd.air = [DateTime]::UtcNow; $script:Dvd.seen = 0; return }; if ($do -eq 'stop') { Stop-Dvd ''; return }; if ($do -eq 'seen') { $script:Dvd.why = ''; return }
  $q = @{ pause = 'pl_forcepause'; play = 'pl_forceresume'; back = 'seek&val=-10'; ahead = 'seek&val=%2B30'; prev = 'key&val=chapter-prev'; next = 'key&val=chapter-next'; menu = 'key&val=disc-menu'; up = 'key&val=nav-up'; down = 'key&val=nav-down'; left = 'key&val=nav-left'; right = 'key&val=nav-right'; ok = 'key&val=nav-activate'; subs = 'key&val=subtitle-track'; lang = 'key&val=audio-track' }[$do]
  if ($do -eq 'title' -and [int]$b.title -ge 1 -and [int]$b.title -le 99) { $q = "title&val=$([int]$b.title)"; $script:Dvd.from = [Math]::Max(0, [int]$b.at) }
  if ($do -eq 'seek' -and [int]$b.at -ge 0 -and [int]$b.at -lt 86400) { $q = "seek&val=$([int]$b.at)" }
  if (-not $q) { throw 'Unknown DVD button.' }; if (-not $script:Dvd.on) { throw 'The DVD is not playing.' }
  try { if ($do -eq 'title' -and $script:Dvd.state -eq 'paused') { $again = $true } else { $again = $false }; [void](Invoke-Vlc "?command=$q"); if ($again) { Start-Sleep -Milliseconds 400; [void](Invoke-Vlc '?command=pl_forceresume') } } catch { throw 'The DVD player did not answer. Try again.' }; $script:Dvd.looked = [DateTime]::MinValue; Update-Dvd
}

# ---------- Song history ----------
$SungFile = Join-Path $AppDir 'songlog.json'
function Get-Sung { $raw = Read-Whole $SungFile; if (-not $raw) { return @() }; try { return @((ConvertFrom-Json $raw).list | Where-Object { $_ -and $_.d }) } catch { throw 'The song history could not be read, so nothing was changed.' } }
function Get-SungKey($x) { if ([string]$x.n) { return '#' + ([string]$x.n).ToLower() }; return (([string]$x.t).ToLower() -replace '[^a-z0-9]', '') }
function Set-Sung([string]$raw) {
  $b = $raw | ConvertFrom-Json; $n = ([string]$b.n).Trim(); $t = ([string]$b.t).Trim(); $d = [string]$b.d; $k = [string]$b.k
  if ($d -notmatch '^20\d\d-(0[1-9]|1[0-2])-([0-2]\d|3[01])$' -or 'am', 'pm', 'wed', 'other' -notcontains $k -or -not $t -or $t.Length -gt 200 -or $n.Length -gt 12 -or 'add', 'del' -notcontains $b.do) { throw 'That song could not be added to the history.' }
  $x = @{ d = $d; k = $k; n = $n; t = $t }; $key = Get-SungKey $x; $l = @(Get-Sung | Where-Object { -not ($_.d -eq $d -and $_.k -eq $k -and (Get-SungKey $_) -eq $key) })
  if ($b.do -eq 'add') { $l += , $x }
  Write-Whole $SungFile (ConvertTo-Json @{ list = @($l) } -Depth 4 -Compress)
}

# ---------- Is vMix on the right screens? ----------
# Compares pictures: the hall TV's screen with what vMix is putting out, and the projector's screen
# with the slides input. That shows a wrong screen choice in vMix, which vMix itself does not report.
$script:Look = [hashtable]::Synchronized(@{ busy = $false; hall = ''; slides = ''; at = [DateTime]::MinValue })
$LookScript = @'
param($L, $J)
$ErrorActionPreference = 'Stop'
function Get-Gray($img) { # a tiny gray copy
  $s = New-Object Drawing.Bitmap 32, 18; try { $g = [Drawing.Graphics]::FromImage($s); try { $g.InterpolationMode = 'HighQualityBilinear'; $g.DrawImage($img, 0, 0, 32, 18) } finally { $g.Dispose() }; $o = New-Object double[] 576; for ($y = 0; $y -lt 18; $y++) { for ($x = 0; $x -lt 32; $x++) { $c = $s.GetPixel($x, $y); $o[$y * 32 + $x] = .3 * $c.R + .59 * $c.G + .11 * $c.B } }; return , $o } finally { $s.Dispose() }
}
function Get-Screen($b) { $m = New-Object Drawing.Bitmap ($b.r - $b.l), ($b.b - $b.t); try { $g = [Drawing.Graphics]::FromImage($m); try { $g.CopyFromScreen($b.l, $b.t, 0, 0, $m.Size) } finally { $g.Dispose() }; return , (Get-Gray $m) } finally { $m.Dispose() } }
function Get-Vmix([string]$q, [string]$f) {
  Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue; $r = [Net.HttpWebRequest][Net.WebRequest]::Create($J.vmix + $q + '&Value=' + [Uri]::EscapeDataString($f)); $r.Timeout = 2500; $r.Proxy = $null; $r.GetResponse().Close()
  for ($i = 0; $i -lt 30; $i++) { Start-Sleep -Milliseconds 120; try { $b = [IO.File]::ReadAllBytes($f); if ($b.Length -gt 200 -and $b[$b.Length - 2] -eq 0xFF -and $b[$b.Length - 1] -eq 0xD9) { $ms = New-Object IO.MemoryStream (, $b); $im = [Drawing.Image]::FromStream($ms); try { return , (Get-Gray $im) } finally { $im.Dispose() } } } catch { } }
  return $null
}
# ok, bad, or nothing when a picture is too plain to tell
function Test-Same([double[]]$a, [double[]]$b) {
  if (-not $a -or -not $b) { return '' }; $n = $a.Length; $ma = 0; $mb = 0; for ($i = 0; $i -lt $n; $i++) { $ma += $a[$i]; $mb += $b[$i] }; $ma /= $n; $mb /= $n
  $va = 0; $vb = 0; $ab = 0; $df = 0; for ($i = 0; $i -lt $n; $i++) { $p = $a[$i] - $ma; $q = $b[$i] - $mb; $va += $p * $p; $vb += $q * $q; $ab += $p * $q; $df += [Math]::Abs($a[$i] - $b[$i]) }
  $sa = [Math]::Sqrt($va / $n); $sb = [Math]::Sqrt($vb / $n); $df /= $n; if ($sa -lt 5 -and $sb -lt 5) { return $(if ($df -gt 60) { 'bad' } else { '' }) }; if ($sa -lt 5 -or $sb -lt 5) { return 'bad' }
  $c = $ab / $n / $sa / $sb; if ($c -gt .8) { return 'ok' }; if ($c -lt .55) { return 'bad' }; return ''
}
try {
  Add-Type -AssemblyName System.Drawing; try { [void][Gs.Disp]::Real([IntPtr](-4)) } catch { }
  foreach ($k in 'hall', 'slides') {
    $box = $J[$k]; if (-not $box) { continue }; $q = $(if ($k -eq 'hall') { '?Function=Snapshot' } else { '?Function=SnapshotInput&Input=' + $J.key }); $res = ''
    for ($t = 0; $t -lt 3 -and $res -ne 'ok'; $t++) { $v = Get-Vmix $q "$($J.file)-$k$t.jpg"; $s = Get-Screen $box; $res = Test-Same $s $v } # a moving picture can miss once
    $L[$k] = $res
  }
} catch { $L.why = $_.Exception.Message } finally { $L.at = [DateTime]::UtcNow; $L.busy = $false }
'@
function Start-Look([string]$key) {
  $l = $script:Look; if ($l.busy) { return }; $l.hall = ''; $l.slides = ''; $l.why = ''
  if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost -or $script:Dvd.on -or $script:Present -or $script:SongCopy -or $script:Cam.on) { return } # something else is over the screens
  $j = @{ vmix = ('http://{0}:{1}/api/' -f $script:VmixHost, $script:VmixPort); file = (Join-Path $ThumbDir 'look'); key = ''; hall = $null; slides = $null }
  try { $h = Get-RoleScreen 'hall'; if ($h -and -not $script:Sign.win.ContainsKey('hall')) { $j.hall = Get-RealBox $h }; $p = Get-RoleScreen 'projector'; if ($p -and $key -match '^[A-Za-z0-9\-]+$') { $j.key = $key; $j.slides = Get-RealBox $p } } catch { }
  $l.busy = $true; $q = [PowerShell]::Create(); [void]$q.AddScript($LookScript).AddArgument($l).AddArgument($j); [void]$q.BeginInvoke()
}
function Get-Look { return @{ busy = $script:Look.busy; hall = $script:Look.hall; slides = $script:Look.slides } }

# ---------- Live picture of the hall TV ----------
# A small copy of the hall TV's screen for the dashboard, several times a second. It is taken on its
# own thread, only while a page is asking, so it never holds up a slide. If that screen is not known
# or cannot be copied, vMix is asked for a still of its output every couple of seconds instead.
$HallScript = @'
param($H)
$ErrorActionPreference = 'Stop'
$ok = $false; $enc = $null; $par = $null; $dark = 0; $useStill = [DateTime]::MinValue; $lastStill = [DateTime]::MinValue; $still = $null; $no = 0
try { . ([scriptblock]::Create("Add-Type -AssemblyName System.Drawing; `$enc = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { `$_.MimeType -eq 'image/jpeg' } | Select-Object -First 1; `$par = New-Object Drawing.Imaging.EncoderParameters 1; `$par.Param[0] = New-Object Drawing.Imaging.EncoderParameter ([Drawing.Imaging.Encoder]::Quality), ([long]72)")); $ok = $true } catch { }; try { [void][Gs.Disp]::Real([IntPtr](-4)) } catch { } # made here, so a PC without picture support still gets the stills
function Get-Screenful($b) {
  $w = $b.r - $b.l; $t = $b.b - $b.t; $big = New-Object Drawing.Bitmap $w, $t; $small = New-Object Drawing.Bitmap 640, ([int](640 * $t / $w))
  try {
    $g = [Drawing.Graphics]::FromImage($big); try { $g.CopyFromScreen($b.l, $b.t, 0, 0, $big.Size) } finally { $g.Dispose() }
    $g = [Drawing.Graphics]::FromImage($small); try { $g.InterpolationMode = 'Bilinear'; $g.DrawImage($big, 0, 0, $small.Width, $small.Height) } finally { $g.Dispose() }
    $lit = $false; foreach ($x in 60, 200, 320, 440, 580) { foreach ($y in 40, 120, 180, 240, 320) { if (-not $lit -and $y -lt $small.Height) { $c = $small.GetPixel($x, $y); if ($c.R + $c.G + $c.B -gt 36) { $lit = $true } } } }
    $ms = New-Object IO.MemoryStream; $small.Save($ms, $enc, $par); return @{ jpg = $ms.ToArray(); lit = $lit }
  } finally { $big.Dispose(); $small.Dispose() }
}
function Get-Still {
  if (([DateTime]::UtcNow - $script:lastStill).TotalMilliseconds -lt 1800) { return $script:still }
  $script:lastStill = [DateTime]::UtcNow; $script:no = 1 - $script:no; $f = "$($H.file)-$($script:no).jpg"
  Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue
  $r = [Net.HttpWebRequest][Net.WebRequest]::Create($H.vmix + '?Function=Snapshot&Value=' + [Uri]::EscapeDataString($f)); $r.Timeout = 1500; $r.Proxy = $null; $r.GetResponse().Close()
  for ($i = 0; $i -lt 12; $i++) { # vMix writes the file a moment later; a whole one ends in FF D9
    Start-Sleep -Milliseconds 120
    try { $b = [IO.File]::ReadAllBytes($f); if ($b.Length -gt 200 -and $b[$b.Length - 2] -eq 0xFF -and $b[$b.Length - 1] -eq 0xD9) { $script:still = $b; return $b } } catch { }
  }
  return $script:still
}
while (-not $H.quit) {
  if (([DateTime]::UtcNow - $H.want).TotalSeconds -gt 3) { $H.mode = ''; $H.jpg = $null; Start-Sleep -Milliseconds 120; continue }
  $sw = [Diagnostics.Stopwatch]::StartNew(); $jpg = $null; $why = ''; $now = [DateTime]::UtcNow; $box = $H.box
  if ($ok -and $box -and -not $H.still -and $now -gt $useStill) {
    try {
      $p = Get-Screenful $box; $jpg = $p.jpg; $H.mode = 'screen'
      if ($p.lit) { $dark = 0 } elseif (-not $dark) { $dark = 1; $darkAt = $now }
      elseif (($now - $darkAt).TotalSeconds -gt 3) { $dark = 0; try { $s = Get-Still; if ($s -and $s.Length -gt 14000) { $useStill = $now.AddSeconds(60); $jpg = $s } } catch { } } # a full screen window can copy as black
    } catch { $why = $_.Exception.Message; $useStill = $now.AddSeconds(5) }
  }
  if (-not $jpg) { try { $jpg = Get-Still; if ($jpg) { $H.mode = 'vmix' } } catch { $why = $_.Exception.Message; $still = $null; $jpg = $null } }
  $H.why = $why; $H.jpg = $jpg; if (-not $jpg) { $H.mode = 'none' }
  Start-Sleep -Milliseconds ([int][Math]::Max(110, [Math]::Min(1000, 3 * $sw.ElapsedMilliseconds))) # a slow PC gets fewer pictures, not more work
}
'@
$script:Hall = [hashtable]::Synchronized(@{ box = $null; vmix = ''; file = (Join-Path $ThumbDir 'hall'); mode = ''; why = ''; quit = $false; still = $false; jpg = $null; want = [DateTime]::MinValue })
$script:HallRun = $null; $script:HallAt = [DateTime]::MinValue
function Update-Hall { # where the hall TV is can change, so it is looked up again now and then
  if (([DateTime]::UtcNow - $script:HallAt).TotalSeconds -lt 10) { return }
  $script:HallAt = [DateTime]::UtcNow; $b = $null; try { $b = Get-RoleScreen 'hall' } catch { }
  $script:Hall.box = $(if ($b) { Get-RealBox $b } else { $null })
  $script:Hall.vmix = 'http://{0}:{1}/api/' -f $script:VmixHost, $script:VmixPort
}
function Start-Hall {
  Update-Hall
  if (-not $script:HallRun -or [string]$script:HallRun.InvocationStateInfo.State -ne 'Running') {
    if ($script:HallRun) { $script:HallRun.Dispose() }; $script:HallRun = [PowerShell]::Create(); [void]$script:HallRun.AddScript($HallScript).AddArgument($script:Hall); [void]$script:HallRun.BeginInvoke()
  }
}
function Send-Hall($ctx) {
  $script:Hall.want = [DateTime]::UtcNow; Start-Hall
  for ($i = 0; $i -lt 6 -and -not $script:Hall.jpg; $i++) { Start-Sleep -Milliseconds 50 }
  $b = $script:Hall.jpg; if ($b) { Send-Bytes $ctx 200 'image/jpeg' $b } else { Send-Json $ctx @{ error = 'No picture.' } 404 }
}

# ---------- What is new, once after an update ----------
$SeenFile = Join-Path $AppDir 'seen.txt'
function Set-Seen { [IO.File]::WriteAllText($SeenFile, $Version, $Utf8) }
function Get-News {
  $seen = ''; if (Test-Path -LiteralPath $SeenFile) { $seen = [IO.File]::ReadAllText($SeenFile, $Utf8).Trim() }
  # A brand new copy has nothing to compare with.
  $new = (-not $seen -and -not (Test-Path -LiteralPath $PlanFile)); if ($new) { Set-Seen; $seen = $Version }
  $h = ''; $f = Join-Path $Root 'Version history.txt'; if (Test-Path -LiteralPath $f) { $h = [IO.File]::ReadAllText($f, $Utf8) }
  return @{ version = $Version; seen = $seen; history = $h }
}

# ---------- Updates ----------
# Looks for a newer version on the project's GitHub page and installs it when someone presses Update.
# The details are signed with a private key that is not on GitHub, and the setup file must match
# them exactly, so a file put there by someone else is refused.
$UpdateDir  = Join-Path $Root 'Updates'
$UpdateFeed = 'https://raw.githubusercontent.com/wvpilotman/Service-Dashboard/'
$UpdateKey  = '<RSAKeyValue><Modulus>iRIg2oDMSD862PnoOZcodz5UaO1NsgzClNHkj1ZMJGyMiLvfVEDAjxbZCP3maNDjYU00bqO6hTkaITU0b4G2UADuhtCJJpJQd+JRtZDb6xMmtbA9c9XMvuEUWq0H1nhkJojJCS9XbbZ2RPvyhHtnZgNZfOBJ5uwRR7JVNVPtrEvQCBGRUFvYO3Xpb/hfYHcRh83ObshwlO4wpqhp7be8Dn59cuKvTWv7VGZoWuZRZCPjJRnehXRl/DwqeGInK9KbKpoIiFvhb6F72Y37TUFjRUC9JSdRkk4Y6VdDKyZOyMTzFpnlluHVJJDKb/wrKlmc9luExSroApUJTNwUfHsoFdmz7GS8HOmSLISNhBv06IKkY4uXNYnHugjs4JCRz4HkjL+zyMU3WY8SGQoQX/ghruLIwUhRfiFzbZXUK8llVH3YKGOf6O0s9E6Mvuq0QxMnto6C2I3wqz04VWKIubtJmag2cSW2MWunhK2Uayy3QRUGf9S0XB7FybaT4v2dPnNX</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'
$UpdateTry  = Join-Path $UpdateDir 'trying.txt'
$UpdateSkip = Join-Path $UpdateDir 'skip.txt'
$script:Up = [hashtable]::Synchronized(@{ state = 'idle'; why = ''; at = [DateTime]::MinValue; version = ''; notes = ''; size = 0; sha = ''; url = ''; raw = ''; got = 0; err = ''; dir = $UpdateDir; feed = $UpdateFeed; key = $UpdateKey; mine = $Version })
$script:UpRun = $null; $script:UpFailed = ''; $script:UpErr = ''
$UpdateTools = @'
function Get-Sum([string]$file) { $h = [Security.Cryptography.SHA256]::Create(); $s = [IO.File]::OpenRead($file); try { return [BitConverter]::ToString($h.ComputeHash($s)).Replace('-', '').ToLower() } finally { $s.Close(); $h.Dispose() } }
# The details of one version, or nothing if they were not signed with our key.
function Read-Signed([string]$text, [string]$key) {
  $o = $text | ConvertFrom-Json; $data = [Convert]::FromBase64String([string]$o.data)
  $rsa = New-Object Security.Cryptography.RSACryptoServiceProvider
  try { $rsa.PersistKeyInCsp = $false; $rsa.FromXmlString($key); if (-not $rsa.VerifyData($data, 'SHA256', [Convert]::FromBase64String([string]$o.sig))) { return $null } } finally { $rsa.Dispose() }
  $i = [Text.Encoding]::UTF8.GetString($data) | ConvertFrom-Json
  if ([string]$i.version -notmatch '^\d{1,4}\.\d{1,4}\.\d{1,4}$' -or [string]$i.sha256 -notmatch '^[0-9a-f]{64}$') { throw 'unclear' }
  return $i
}
'@
. ([scriptblock]::Create($UpdateTools))
$UpdateScript = "param(`$U, [string]`$Do)`n" + $UpdateTools + @'
$ErrorActionPreference = 'Stop'
function Open-Once([string]$url, [bool]$Direct) {
  $r = [Net.HttpWebRequest][Net.WebRequest]::Create($url); $r.Timeout = 20000; $r.ReadWriteTimeout = 20000; $r.UserAgent = 'Service-Dashboard'; $r.AllowAutoRedirect = $false
  if ($Direct) { $r.Proxy = $null }
  $a = $r.GetResponse(); if ([int]$a.StatusCode -ne 200) { $a.Close(); throw 'moved' }; return $a
}
# If Windows' own way out does not work, such as a proxy that never answers, it goes straight to GitHub.
function Open-Url([string]$url) { try { return Open-Once $url $false } catch { return Open-Once $url $true } }
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  if ($Do -eq 'check') {
    $a = Open-Url ($U.feed + 'main/update.json'); $b = New-Object IO.MemoryStream
    try { $s = $a.GetResponseStream(); $buf = New-Object byte[] 8192; while (($n = $s.Read($buf, 0, $buf.Length)) -gt 0) { $b.Write($buf, 0, $n); if ($b.Length -gt 200000) { throw 'too big' } } } finally { $a.Close() }
    $raw = [Text.Encoding]::UTF8.GetString($b.ToArray()); $i = Read-Signed $raw $U.key
    if (-not $i) { $U.version = ''; $U.why = 'The update on GitHub is not signed by Blue Ridge Communications, so it was refused.'; $U.state = 'refused'; $U.at = [DateTime]::UtcNow; return }
    if (-not ([string]$i.url).StartsWith($U.feed, [StringComparison]::Ordinal) -or [long]$i.size -lt 100000 -or [long]$i.size -gt 300000000) { throw 'unclear' }
    $U.at = [DateTime]::UtcNow; $U.why = ''
    if ([version][string]$i.version -gt [version]$U.mine) { $U.raw = $raw; $U.notes = [string]$i.notes; $U.size = [long]$i.size; $U.sha = [string]$i.sha256; $U.url = [string]$i.url; $U.version = [string]$i.version; $U.state = 'new' }
    else {
      $U.version = ''; $U.state = 'idle' # the details of this version are kept, so going back to it later can be checked too
      if ([string]$i.version -eq $U.mine -and (Test-Path -LiteralPath $U.dir)) { [IO.File]::WriteAllText((Join-Path $U.dir "Service Dashboard Setup $($U.mine).signed"), $raw) }
    }
    return
  }
  $file = Join-Path $U.dir "Service Dashboard Setup $($U.version).exe"
  if (-not ((Test-Path -LiteralPath $file) -and (Get-Sum $file) -eq $U.sha)) {
    $part = "$file.part"; $a = Open-Url $U.url; $w = $null
    try { $s = $a.GetResponseStream(); $w = [IO.File]::Create($part); $buf = New-Object byte[] 65536
      while (($n = $s.Read($buf, 0, $buf.Length)) -gt 0) { $w.Write($buf, 0, $n); $U.got += $n; if ($U.got -gt $U.size) { break } }
    } finally { if ($w) { $w.Close() }; $a.Close() }
    if ((Get-Item -LiteralPath $part).Length -ne $U.size -or (Get-Sum $part) -ne $U.sha) { Remove-Item -LiteralPath $part -Force; $U.why = 'The download did not arrive whole, so it was not used. Try again.'; $U.state = 'new'; return }
    Move-Item -LiteralPath $part -Destination $file -Force
  }
  [IO.File]::WriteAllText([IO.Path]::ChangeExtension($file, '.signed'), $U.raw)
  $U.state = 'ready'
} catch {
  $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; $U.err = [string]$e.Message
  if ($Do -eq 'check') { $U.state = $(if ($U.version) { 'new' } else { 'idle' }); $U.why = 'GitHub did not answer. Check the internet, then try again.' }
  else { $U.state = 'new'; $U.why = $(if ($_.Exception.Message -match 'space|0x80070070') { 'There is not enough room on the disk for the update.' } else { 'The download stopped. Check the internet, then try again.' }) }
}
'@
function Start-UpdateThread([string]$do) { if ($script:UpRun -and [string]$script:UpRun.InvocationStateInfo.State -ne 'Running') { $script:UpRun.Dispose() }; $ps = [PowerShell]::Create(); [void]$ps.AddScript($UpdateScript).AddArgument($script:Up).AddArgument($do); $script:UpRun = $ps; [void]$ps.BeginInvoke() }
function Get-SetupFile([string]$v) { return Join-Path $UpdateDir "Service Dashboard Setup $v.exe" }
function Get-SignedFile([string]$v) { return [IO.Path]::ChangeExtension((Get-SetupFile $v), '.signed') }
function Get-Setups { # versions kept here, newest first
  if (-not (Test-Path -LiteralPath $UpdateDir)) { return }
  Get-ChildItem -LiteralPath $UpdateDir -Filter 'Service Dashboard Setup *.exe' -File | ForEach-Object { if ($_.Name -match '^Service Dashboard Setup (\d+\.\d+\.\d+)\.exe$') { $Matches[1] } } | Sort-Object { [version]$_ } -Descending
}
# Run once at the start: says if an update did not finish, and keeps only the last three setup files.
function Initialize-Updates {
  if (-not (Test-Path -LiteralPath $UpdateDir)) { return }
  try {
    if (Test-Path -LiteralPath $UpdateTry) {
      $v = [IO.File]::ReadAllText($UpdateTry, $Utf8).Trim(); Remove-Item -LiteralPath $UpdateTry -Force
      if ($v -ne $Version) { $script:UpFailed = "Version $v did not install, so this is still version $Version. Try again, or run the setup file by hand."; Write-Log $script:UpFailed; Rename-Icons 'Service Dashboard' 'Edify' } else { Write-Log "Changed to version $v." }
      Close-OldWindows
    }
    # The signed details of the version before this one come with the program, so going back to it can be checked.
    $e = Join-Path $AppDir 'earlier.json'
    if (Test-Path -LiteralPath $e) {
      $i = Read-Signed ([IO.File]::ReadAllText($e, $Utf8)) $UpdateKey
      if ($i -and (Test-Path -LiteralPath (Get-SetupFile $i.version)) -and -not (Test-Path -LiteralPath (Get-SignedFile $i.version))) { Copy-Item -LiteralPath $e -Destination (Get-SignedFile $i.version) }
    }
    Get-ChildItem -LiteralPath $UpdateDir -Filter '*.part' -File | Remove-Item -Force -ErrorAction SilentlyContinue
    Get-Setups | Select-Object -Skip 3 | ForEach-Object { foreach ($f in (Get-SetupFile $_), (Get-SignedFile $_)) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
  } catch { Write-Log "Updates: $($_.Exception.Message)" }
}
function Close-OldWindows { # the window that said Updating
  Add-WindowTools
  for ($i = 0; $i -lt 4; $i++) { $h = Get-DashWindow; if ($h -eq [IntPtr]::Zero) { return }; [void][Gs.Win]::PostMessage($h, 0x10, [IntPtr]::Zero, [IntPtr]::Zero); Start-Sleep -Milliseconds 250 }
}
function Get-ServiceNear([DateTime]$now) { # from an hour before a service until it is over
  $h = $now.TimeOfDay.TotalHours; $d = [int]$now.DayOfWeek
  if ($d -eq 0 -and $h -ge 8.5 -and $h -lt 12.25) { return 'the Sunday morning service' }
  if ($d -eq 0 -and $h -ge 17 -and $h -lt 19.5) { return 'the Sunday evening service' }
  if ($d -eq 3 -and $h -ge 17 -and $h -lt 19.5) { return 'the Wednesday Bible study' }
  return ''
}
# Only something really going on stops an update: streaming, recording, a baptism or a DVD.
# Near a service time, or with slides still up, it asks first, so it can be done as soon as a service is over.
function Test-CanUpdate([bool]$sure) {
  Test-CanReset
  if ($script:Cam.on) { throw 'The baptism camera is on. Turn it off first.' }; if ($script:Dvd.on) { throw 'A DVD is playing. Stop it first.' }
  if ($sure) { return }
  $n = Get-ServiceNear (Get-Date); if ($n) { throw "It is around the time of $n. If it is over, or there is time before it, press Update anyway." }
  $p = $null; try { $p = Get-PptState } catch { }
  if ($p -and $p.show -and $p.song -ne $WelcomeId) { throw 'Slides are still on the projector, and this closes them. If you are finished with them, press Update anyway.' }
}
function Get-Back { return @(Get-Setups | Where-Object { [version]$_ -lt [version]$Version -and (Test-Path -LiteralPath (Get-SignedFile $_)) })[0] }
# A kept setup file is checked again before it runs, in case something changed it.
function Test-Setup([string]$v) { try { $i = Read-Signed ([IO.File]::ReadAllText((Get-SignedFile $v), $Utf8)) $UpdateKey; return ($i -and [string]$i.version -eq $v -and (Get-Sum (Get-SetupFile $v)) -eq [string]$i.sha256) } catch { return $false } }
function Get-UpdateState {
  $u = $script:Up; $skip = ''; if (Test-Path -LiteralPath $UpdateSkip) { $skip = [IO.File]::ReadAllText($UpdateSkip, $Utf8).Trim() }
  if ($u.err -and $u.err -ne $script:UpErr) { Write-Log "Update: $($u.err)" }; $script:UpErr = $u.err
  $pc = 0; if ($u.size) { $pc = [Math]::Min(100, [int](100 * $u.got / $u.size)) }
  return @{ version = $Version; state = $u.state; why = $u.why; next = $u.version; notes = $u.notes; percent = $pc; checked = ($u.at -ne [DateTime]::MinValue); quiet = ($u.version -and $u.version -eq $skip); back = [string](Get-Back); failed = $script:UpFailed; err = $u.err; file = [bool]($u.version -and (Test-Path -LiteralPath (Get-SetupFile $u.version))); mb = [Math]::Round($u.size / 1MB) }
}
# Before 1.42.0 this was called Service Dashboard. Going back to one of those puts the icons' old name back first,
# so its setup replaces them instead of adding a second set.
function Rename-Icons([string]$from, [string]$to) {
  foreach ($k in 'DesktopDirectory', 'Programs') {
    try { $d = [Environment]::GetFolderPath($k); if (-not $d) { continue }; if ($k -eq 'Programs') { $d = Join-Path $d 'George Street' }; $a = Join-Path $d "$from.lnk"; if (Test-Path -LiteralPath $a) { Move-Item -LiteralPath $a -Destination (Join-Path $d "$to.lnk") -Force } } catch { Write-Log "Icon: $($_.Exception.Message)" }
  }
}
function Start-Setup([string]$v, [string]$skip) {
  $f = Get-SetupFile $v; [IO.File]::WriteAllText($UpdateTry, $v, $Utf8)
  if ($skip) { [IO.File]::WriteAllText($UpdateSkip, $skip, $Utf8) } elseif (Test-Path -LiteralPath $UpdateSkip) { Remove-Item -LiteralPath $UpdateSkip -Force }
  $old = [version]$v -lt [version]'1.42.0'; if ($old) { Rename-Icons 'Edify' 'Service Dashboard' }
  try { Open-Setup $f "/S /OPEN /D=$Root" } catch { if ($old) { Rename-Icons 'Service Dashboard' 'Edify' }; Remove-Item -LiteralPath $UpdateTry -Force; Write-Log "Update: $($_.Exception.Message)"; throw 'Windows did not let the setup file run. Norton may have stopped it.' }
  $script:Up.state = 'installing'; $script:UpAt = [DateTime]::UtcNow; Write-Log "Changing from version $Version to $v."
}
function Open-Setup([string]$file, [string]$line) { [void](Start-Process -FilePath $file -ArgumentList $line -PassThru) }
function Invoke-Update($b) {
  $u = $script:Up
  if ($u.state -eq 'installing' -and ([DateTime]::UtcNow - $script:UpAt).TotalSeconds -gt 90) { $u.state = 'new'; if (-not $u.version) { $u.state = 'idle' } }
  if ('checking', 'getting', 'installing' -contains $u.state) { return }
  switch ([string]$b.do) {
    'check' { if ($b.auto -eq $true -and ([DateTime]::UtcNow - $u.at).TotalMinutes -lt 10) { return }; $u.why = ''; $u.err = ''; $u.state = 'checking'; Start-UpdateThread 'check' }
    'get' {
      if (-not $u.version) { throw 'There is no newer version.' }; Test-CanUpdate ($b.sure -eq $true)
      if (-not (Test-Path -LiteralPath $UpdateDir)) { [void](New-Item -ItemType Directory -Path $UpdateDir) }
      $script:UpFailed = ''; $u.why = ''; $u.err = ''; $u.got = 0; $u.state = 'getting'; Start-UpdateThread 'get'
    }
    'install' {
      if ($u.state -ne 'ready') { throw 'The update is not here yet.' }; Test-CanUpdate ($b.sure -eq $true)
      if (-not (Test-Setup $u.version)) { $u.state = 'new'; throw 'The setup file was changed after it arrived, so it was not used. Try again.' }
      Start-Setup $u.version ''
    }
    'back' { $v = Get-Back; if (-not $v) { throw 'There is no earlier version here.' }; Test-CanUpdate ($b.sure -eq $true); if (-not (Test-Setup $v)) { throw "The kept copy of version $v is damaged, so it was not used. Download it from GitHub instead." }; Start-Setup $v $Version }
    default { throw 'Unknown update button.' }
  }
}

# ---------- Bible verses for the Scripture Reading slide ----------
# Six public-domain Bibles, kept on this PC so no internet is needed. One line per verse:
# book|chapter|verse|words
$BibleBooks = 'Genesis;Exodus;Leviticus;Numbers;Deuteronomy;Joshua;Judges;Ruth;1 Samuel;2 Samuel;1 Kings;2 Kings;1 Chronicles;2 Chronicles;Ezra;Nehemiah;Esther;Job;Psalms;Proverbs;Ecclesiastes;Song of Solomon;Isaiah;Jeremiah;Lamentations;Ezekiel;Daniel;Hosea;Joel;Amos;Obadiah;Jonah;Micah;Nahum;Habakkuk;Zephaniah;Haggai;Zechariah;Malachi;Matthew;Mark;Luke;John;Acts;Romans;1 Corinthians;2 Corinthians;Galatians;Ephesians;Philippians;Colossians;1 Thessalonians;2 Thessalonians;1 Timothy;2 Timothy;Titus;Philemon;Hebrews;James;1 Peter;2 Peter;1 John;2 John;3 John;Jude;Revelation' -split ';'
$BibleShort = @{ gn = 'Genesis'; dt = 'Deuteronomy'; jdg = 'Judges'; pss = 'Psalms'; prv = 'Proverbs'; sos = 'Song of Solomon'; songofsongs = 'Song of Solomon'; mt = 'Matthew'; mk = 'Mark'; mr = 'Mark'; lk = 'Luke'; jn = 'John'; jhn = 'John'; rm = 'Romans'; php = 'Philippians'; phm = 'Philemon'; jas = 'James'; jm = 'James'; rv = 'Revelation'; '1jn' = '1 John'; '2jn' = '2 John'; '3jn' = '3 John'; '1pt' = '1 Peter'; '2pt' = '2 Peter'; '1tm' = '1 Timothy'; '2tm' = '2 Timothy' }
function Find-Book([string]$name) {
  $k = ($name -replace '^\s*(first|1st|I)\s+', '1' -replace '^\s*(second|2nd|II)\s+', '2' -replace '^\s*(third|3rd|III)\s+', '3').ToLower() -replace '[^a-z0-9]', ''
  if (-not $k) { return '' }
  if ($BibleShort.ContainsKey($k)) { return $BibleShort[$k] }
  foreach ($b in $BibleBooks) { if (($b.ToLower() -replace ' ', '') -eq $k) { return $b } }
  if (($k -replace '^\d', '').Length -ge 2) { foreach ($b in $BibleBooks) { if (($b.ToLower() -replace ' ', '').StartsWith($k)) { return $b } } }
  return ''
}
function Get-Verses([string]$version, [string]$ref) {
  $file = Join-Path $AppDir $(if ('bsb', 'asv', 'web', 'nheb', 'ylt' -ccontains $version) { "bible-$version.txt" } else { 'bible-kjv.txt' })
  if ($ref.Length -gt 120) { throw 'That is not a Bible passage.' }
  $dash = '[' + [char]0x2010 + '-' + [char]0x2015 + ']'
  $spans = @(); $book = ''
  foreach ($part in (($ref -replace $dash, '-') -split ';')) {
    $part = $part.Trim(); if (-not $part) { continue }
    if ($part -match '^((?:[1-3]|1st|2nd|3rd|I{1,3}(?=\s))?\s*[A-Za-z][A-Za-z. ]*?)\.?\s*(\d.*)$') { $book = Find-Book $Matches[1]; $part = $Matches[2] }
    if (-not $book) { throw 'That passage was not found. Type it like 1 Timothy 6:11-21.' }
    if ('Obadiah', 'Philemon', '2 John', '3 John', 'Jude' -contains $book -and $part -notmatch ':') { $part = '1:' + $part }
    $ch = 0
    foreach ($x in ($part -split ',')) {
      $x = $x -replace '\s', ''
      if ($x -match '^(\d{1,3})[:.](\d{1,3})[a-z]?-(\d{1,3})[:.](\d{1,3})[a-z]?$') { $spans += , @($book, [int]$Matches[1], [int]$Matches[2], [int]$Matches[3], [int]$Matches[4]); $ch = [int]$Matches[3] }
      elseif ($x -match '^(\d{1,3})[:.](\d{1,3})[a-z]?(?:-(\d{1,3})[a-z]?)?$') { $ch = [int]$Matches[1]; $spans += , @($book, $ch, [int]$Matches[2], $ch, [int]$(if ($Matches[3]) { $Matches[3] } else { $Matches[2] })) }
      elseif ($ch -and $x -match '^(\d{1,3})[a-z]?(?:-(\d{1,3})[a-z]?)?$') { $spans += , @($book, $ch, [int]$Matches[1], $ch, [int]$(if ($Matches[2]) { $Matches[2] } else { $Matches[1] })) }
      elseif ($x -match '^(\d{1,3})$') { $spans += , @($book, [int]$x, 1, [int]$x, 999) }
      else { throw 'That passage was not found. Type it like 1 Timothy 6:11-21.' }
    }
  }
  if (-not $spans.Count) { throw 'That passage was not found. Type it like 1 Timothy 6:11-21.' }
  $lines = [IO.File]::ReadAllLines($file, $Utf8); $out = New-Object Collections.Generic.List[string]
  foreach ($s in $spans) {
    $head = $s[0] + '|'; $from = $s[1] * 1000 + $s[2]; $to = $s[3] * 1000 + $s[4]; $seen = $false
    foreach ($l in $lines) {
      if (-not $l.StartsWith($head, [StringComparison]::Ordinal)) { if ($seen) { break }; continue }
      $seen = $true; $f = $l.Split([char[]]'|', 4); $n = [int]$f[1] * 1000 + [int]$f[2]
      if ($n -ge $from -and $n -le $to -and $f[3]) { $out.Add($f[2] + ' ' + $f[3]) }
      if ($out.Count -gt 60) { throw 'That passage is too long for the screen. Use 60 verses or fewer.' }
    }
  }
  if (-not $out.Count) { throw 'That passage was not found. Check the chapter and verse.' }
  return ($out -join "`n")
}

# ---------- Which screen is which ----------
# Kept apart from the plans because it belongs to this PC. The church has four, by Windows' numbers:
# 3 is this desk, 1 is the projector, 2 is the preacher's TV ('stage') and 4 is the hall TV.
# With only two besides the desk, the preacher's TV is wired to the projector and nothing extra runs.
$ScreenFile = Join-Path $AppDir 'screens.json'
$StageExe = Join-Path $Root 'Service Dashboard.exe'
$script:ScreenSet = @{ projector = ''; hall = ''; stage = ''; auto = $false; tv = @{} }
$TvReady = $true # turns the preacher's own TV on or off everywhere
$TvParts = [ordered]@{ live = $true; words = $true; mic = $true; golive = $true; click = $true; clock = $true; serving = $false; list = $false; next = $false; peek = $false }
$StageFile = Join-Path $AppDir 'stage.txt'
$script:Tv = @{ proc = $null; key = ''; looked = [DateTime]::MinValue; opened = [DateTime]::MinValue; fails = 0; say = ''; until = [DateTime]::MaxValue; words = @{}; heard = [DateTime]::MinValue; wrote = ''; why = '' }

function Read-ScreenSet {
  $s = @{ projector = ''; hall = ''; stage = ''; auto = $false; tv = @{} }; foreach ($k in $TvParts.Keys) { $s.tv[$k] = $TvParts[$k] }
  try {
    if (Test-Path -LiteralPath $ScreenFile) {
      $p = [IO.File]::ReadAllText($ScreenFile, $Utf8) | ConvertFrom-Json
      foreach ($k in 'projector', 'hall', 'stage') { $s[$k] = [string]$p.$k }
      $s.auto = ($p.auto -eq $true); foreach ($k in $TvParts.Keys) { if ($p.tv.$k -is [bool]) { $s.tv[$k] = $p.tv.$k } }
    }
  } catch { }
  if (-not $TvReady) { $s.stage = '' }
  $script:ScreenSet = $s
}
function Save-ScreenSet($new) {
  Write-Whole $ScreenFile (ConvertTo-Json @{ projector = $new.projector; hall = $new.hall; stage = [string]$new.stage; auto = ($new.auto -eq $true); tv = $(if ($new.tv) { $new.tv } else { $script:ScreenSet.tv }) } -Compress); Read-ScreenSet; $script:HallAt = [DateTime]::MinValue
}
# The same order as Windows' own numbers, so they match the ones in Windows Settings.
function Get-ScreenList {
  $n = 0; $list = @(Get-Screens | Sort-Object { if ($_.name -match '(\d+)\D*$') { [int]$Matches[1] } else { 99 } } | ForEach-Object { $n++; @{ n = $n; id = $_.id; main = $_.main; l = $_.l; t = $_.t; w = $_.r - $_.l; h = $_.b - $_.t; linked = $_.linked; name = $_.name } })
  return $list
}
# What was chosen, or else the church's usual order: projector, preacher's TV, hall TV. It is written
# down once, so a screen that is off or unplugged later does not move the others.
function Get-Roles {
  $s = $script:ScreenSet
  if ($TvReady -and -not $s.stage) { # the preacher's TV has just been given its own cable
    $x = @(Get-ScreenList | Where-Object { -not $_.main } | ForEach-Object { $_.id })
    if ($x.Count -eq 3 -and ($s.auto -or $x -notcontains $s.projector -or $x -notcontains $s.hall)) {
      try { Save-ScreenSet @{ projector = $x[0]; stage = $x[1]; hall = $x[2]; auto = $false; tv = $s.tv }; return $script:ScreenSet } catch { }
    }
  }
  if (-not $s.auto -and ($s.projector -or $s.hall -or $s.stage)) {
    # A changed cable or splitter can give a screen a new name. When only one can be missing and only one is spare, that is it.
    if ($s.projector -and $s.hall -and -not $s.stage) {
      $x = @(Get-ScreenList | Where-Object { -not $_.main } | ForEach-Object { $_.id })
      if ($x.Count -eq 2) {
        $p = $x -contains $s.projector; $h = $x -contains $s.hall
        if ($h -and -not $p) { return @{ projector = @($x | Where-Object { $_ -ne $s.hall })[0]; hall = $s.hall; stage = ''; tv = $s.tv } }
        if ($p -and -not $h) { return @{ projector = $s.projector; hall = @($x | Where-Object { $_ -ne $s.projector })[0]; stage = ''; tv = $s.tv } }
      }
    }
    return $s
  }
  $x = @(Get-ScreenList | Where-Object { -not $_.main })
  if ($x.Count -eq 2 -and ($s.projector -ne $x[0].id -or $s.hall -ne $x[1].id)) {
    $s.projector = $x[0].id; $s.hall = $x[1].id; $s.auto = $true
    try { Save-ScreenSet $s; $s = $script:ScreenSet } catch { }
  }
  return $s
}
function Get-RoleScreen([string]$role) {
  $id = (Get-Roles)[$role]; if (-not $id) { return $null }
  foreach ($s in Get-Screens) { if ($s.id -eq $id) { return $s } }
  return $null
}
function Get-ScreenState { $r = Get-Roles; return @{ list = @(Get-ScreenList); projector = $r.projector; hall = $r.hall; stage = $r.stage; tv = $r.tv; ready = $TvReady } }
function Set-Screens($b) {
  $ids = @(Get-Screens | Where-Object { -not $_.main } | ForEach-Object { $_.id }); $new = @{ projector = [string]$b.projector; hall = [string]$b.hall; stage = [string]$b.stage; tv = @{} }; $old = Get-Roles
  if (-not $TvReady) { $new.stage = '' }
  foreach ($k in $TvParts.Keys) { $new.tv[$k] = $(if ($b.tv.$k -is [bool]) { $b.tv.$k } else { $old.tv[$k] }) }
  foreach ($k in 'projector', 'hall', 'stage') { if ($new[$k] -and $ids -notcontains $new[$k] -and $new[$k] -ne $old[$k]) { throw 'That screen is not connected now. Open this page again.' } }
  $used = @($new.projector, $new.hall, $new.stage | Where-Object { $_ }); if (@($used | Select-Object -Unique).Count -ne $used.Count) { throw 'Two of these are set to the same screen. Each one needs its own.' }
  Save-ScreenSet $new; $script:Tv.looked = [DateTime]::MinValue; $script:Tv.fails = 0; Update-Stage
}
# ---------- Windows display settings ----------
# How Windows has the screens set: which is the main one, where each sits, its size and how it is
# scaled. They are saved here, and put back if someone changes them. A change that is not kept
# within 20 seconds is undone, in case the screens cannot be seen.
$DisplayFile = Join-Path $AppDir 'display.json'
$script:DispWas = $null; $script:DispUntil = [DateTime]::MinValue
function Add-DisplayTools {
  if ('Gs.Disp' -as [type]) { return }
  Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
namespace Gs { public static class Disp {
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] public struct DM {
    [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string dev; public short spec; public short drv; public short size; public short extra; public int fields;
    public int x; public int y; public int rot; public int fix; public short a; public short b; public short c; public short d; public short e;
    [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string form; public short log; public int bits; public int w; public int h; public int flags; public int hz;
    public int m1; public int m2; public int m3; public int m4; public int r1; public int r2; public int p1; public int p2; }
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern bool EnumDisplaySettingsEx(string dev, int n, ref DM m, int flags);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int ChangeDisplaySettingsEx(string dev, ref DM m, IntPtr w, int flags, IntPtr p);
  [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "ChangeDisplaySettingsEx")] static extern int Commit(string dev, IntPtr m, IntPtr w, int flags, IntPtr p);
  [DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr c);
  // With screens at different sizes in Windows, a program sees made-up pixels unless its thread asks for real ones.
  public static IntPtr Real(IntPtr c) { try { return SetThreadDpiAwarenessContext(c); } catch { return IntPtr.Zero; } }
  [DllImport("user32.dll")] static extern int SetDisplayConfig(int np, IntPtr p, int nm, IntPtr m, int flags);
  static DM New() { DM m = new DM(); m.dev = ""; m.form = ""; m.size = (short)Marshal.SizeOf(typeof(DM)); return m; }
  public static int[] Read(string dev) { DM m = New(); if (!EnumDisplaySettingsEx(dev, -1, ref m, 0) || m.w == 0) return null; return new int[] { m.x, m.y, m.w, m.h, m.hz, m.bits, m.rot, m.fix }; }
  public static int Write(string dev, int[] v, bool main, bool test) {
    int r = -2; for (int t = 0; t < 3; t++) { // without the scaling, then without the exact speed, if the screen will not take them
      DM m = New(); EnumDisplaySettingsEx(dev, -1, ref m, 0); m.x = v[0]; m.y = v[1]; m.w = v[2]; m.h = v[3]; m.hz = v[4]; m.bits = v[5]; m.rot = v[6]; m.fix = v[7];
      m.fields = 0x20 | 0x80 | 0x40000 | 0x80000 | 0x100000 | (t < 2 ? 0x400000 : 0) | (t < 1 ? 0x20000000 : 0);
      r = ChangeDisplaySettingsEx(dev, ref m, IntPtr.Zero, 2, IntPtr.Zero); if (r != 0) continue; if (test) return 0;
      r = ChangeDisplaySettingsEx(dev, ref m, IntPtr.Zero, 0x10000001 | (main ? 0x10 : 0), IntPtr.Zero); if (r >= 0) return 0; }
    return r; }
  public static int Apply() { return Commit(null, IntPtr.Zero, IntPtr.Zero, 0, IntPtr.Zero); }
  public static int Extend() { return SetDisplayConfig(0, IntPtr.Zero, 0, IntPtr.Zero, 0x84); }
} }
'@
}
# Runs something with real pixels, then goes back.
function Use-RealPixels([scriptblock]$do) { Add-DisplayTools; $was = [Gs.Disp]::Real([IntPtr](-4)); try { & $do } finally { if ($was -ne [IntPtr]::Zero) { [void][Gs.Disp]::Real($was) } } }
function Get-RealBox($s) { try { $v = Read-Mode $s.name; if ($v) { return @{ l = $v[0]; t = $v[1]; r = $v[0] + $v[2]; b = $v[1] + $v[3]; name = $s.name } } } catch { }; return @{ l = $s.l; t = $s.t; r = $s.r; b = $s.b; name = $s.name } }
function Read-Mode([string]$name) { Use-RealPixels { [Gs.Disp]::Read($name) } }
function Write-Mode([string]$name, [int[]]$v, [bool]$main, [bool]$test) { Use-RealPixels { [Gs.Disp]::Write($name, $v, $main, $test) } }
function Complete-Modes { Add-DisplayTools; $r = [Gs.Disp]::Apply(); Clear-ScreenCache; return $r }
function Set-Extend { Add-DisplayTools; [void][Gs.Disp]::Extend(); Start-Sleep -Milliseconds 2500; Clear-ScreenCache }
function Clear-ScreenCache { try { $f = [System.Windows.Forms.Screen].GetField('screens', [Reflection.BindingFlags]'NonPublic,Static'); if ($f) { $f.SetValue($null, $null) } } catch { } }
function Get-DisplayNow { return @(Get-ScreenList | ForEach-Object { $v = Read-Mode $_.name; if ($v) { @{ id = $_.id; n = $_.n; main = [bool]$_.main; v = @($v | ForEach-Object { [int]$_ }) } } }) }
function Read-DisplaySaved {
  try {
    if (-not (Test-Path -LiteralPath $DisplayFile)) { return $null }; $j = [IO.File]::ReadAllText($DisplayFile, $Utf8) | ConvertFrom-Json
    $l = @(@($j.list) | Where-Object { $_.id -and @($_.v).Count -eq 8 } | ForEach-Object { @{ id = [string]$_.id; n = [int]$_.n; main = ($_.main -eq $true); v = @($_.v | ForEach-Object { [int]$_ }) } })
    if (-not $l.Count -or @($l | Where-Object { $_.main }).Count -ne 1) { return $null }; return @{ at = [string]$j.at; list = $l }
  } catch { return $null }
}
function Test-SameDisplay($a, $b) { # the speed can read one off, so it is not compared
  if (@($a).Count -ne @($b).Count) { return $false }
  foreach ($x in $a) { $y = @($b | Where-Object { $_.id -eq $x.id })[0]; if (-not $y -or $y.main -ne $x.main) { return $false }; foreach ($i in 0, 1, 2, 3, 6) { if ($x.v[$i] -ne $y.v[$i]) { return $false } } }
  return $true
}
function Get-DisplayState {
  $s = Read-DisplaySaved; $w = 0; if ($script:DispWas) { $w = [Math]::Max(1, [int][Math]::Ceiling(($script:DispUntil - [DateTime]::UtcNow).TotalSeconds)) }
  if (-not $s) { return @{ saved = ''; same = $false; wait = $w } }
  $same = $false; try { $same = Test-SameDisplay $s.list (Get-DisplayNow) } catch { }
  return @{ saved = $s.at; same = $same; wait = $w }
}
function Save-Display {
  $l = @(Get-DisplayNow); if (-not $l.Count -or @($l | Where-Object { $_.main }).Count -ne 1) { throw 'Windows did not say how the screens are set. Try again.' }
  Write-Whole $DisplayFile (ConvertTo-Json @{ at = (Get-Date).ToString('o'); list = $l } -Depth 5 -Compress)
}
function Set-Display($want) { # gives back the screens that are not connected
  $here = @(Get-ScreenList); $gone = @($want | Where-Object { $w = $_; -not @($here | Where-Object { $_.id -eq $w.id }).Count })
  if ($gone.Count) { Set-Extend; $here = @(Get-ScreenList); $gone = @($want | Where-Object { $w = $_; -not @($here | Where-Object { $_.id -eq $w.id }).Count }) } # they may be duplicated or turned off
  if (@($gone | Where-Object { $_.main }).Count) { throw 'This PC''s own screen is not the one that was saved, so nothing was changed. Set the screens in Windows, then save them again.' }
  $do = @($want | Where-Object { $gone -notcontains $_ } | Sort-Object { -not $_.main }); $name = @{}; foreach ($h in $here) { $name[$h.id] = $h.name }
  foreach ($x in $do) { if ((Write-Mode $name[$x.id] $x.v $x.main $true) -ne 0) { throw "Screen $($x.n) would not take its saved size, so nothing was changed." } }
  foreach ($x in $do) { [void](Write-Mode $name[$x.id] $x.v $x.main $false) }
  [void](Complete-Modes); $script:HallAt = [DateTime]::MinValue; $script:Tv.looked = [DateTime]::MinValue
  return $gone
}
function Undo-Display {
  $w = $script:DispWas; $script:DispWas = $null; if (-not $w) { return }
  try { [void](Set-Display $w); Write-Log 'Display settings were not kept, so they went back.' } catch { Write-Log "Display settings: $($_.Exception.Message)" }
}
function Update-Display { if ($script:DispWas -and [DateTime]::UtcNow -gt $script:DispUntil) { Undo-Display } }
function Invoke-Display($b) {
  $say = ''
  switch ([string]$b.do) {
    'save' { if ($script:DispWas) { throw 'Press Keep these first.' }; Save-Display }
    'back' {
      if (Test-Live) { throw 'You are live. End the stream first.' }; if ($script:DispWas) { throw 'The screens are already changing.' }
      $s = Read-DisplaySaved; if (-not $s) { throw 'No display settings are saved yet.' }
      $was = @(Get-DisplayNow); $gone = @(); try { $gone = @(Set-Display $s.list) } catch { try { [void](Set-Display $was) } catch { }; throw }
      $script:DispWas = $was; $script:DispUntil = [DateTime]::UtcNow.AddSeconds(20); if ($gone.Count) { $say = "Screen $(@($gone | ForEach-Object { $_.n }) -join ' and ') is not connected or is off." }
    }
    'keep' { $script:DispWas = $null }
    'undo' { Undo-Display }
    default { throw 'Unknown display button.' }
  }
  $r = Get-DisplayState; $r.say = $say; return $r
}

# ---------- The preacher's own TV ----------
# Shows what the projector shows, with a clock under it. The dashboard sends the extra words, and
# they are passed on in a small file. Everything stays off until a screen is chosen for it.
function Get-StageLine([string]$s, [int]$max) { $s = ($s -replace '[\x00-\x1F]+', ' ').Trim(); if ($s.Length -gt $max) { $s = $s.Substring(0, $max) }; return $s }
# ---------- A script for the sermon, on the preacher's TV ----------
# A Word file, plain text, or the notes in the PowerPoint. The desk moves it, or it follows the slides:
# notes belong to their slide, and a line such as [Slide 3] or CLICK in a Word file does the same.
$ScriptFile = Join-Path $AppDir 'scripts.json'; $ScriptText = Join-Path $AppDir 'script.txt'
$script:Scr = @{ key = ''; on = $false; run = $false; at = 0.0; since = [DateTime]::UtcNow; wpm = 130; size = 85; slides = $false; slide = 0; x = $null; stamp = '' }
function Get-Scripts {
  $o = @{ am = $null; pm = $null; wed = $null }; $raw = Read-Whole $ScriptFile
  try { $j = $raw | ConvertFrom-Json; foreach ($k in 'am', 'pm', 'wed') { if ($j.$k -and [string]$j.$k.date -ge (Get-Date).ToString('yyyy-MM-dd')) { $o[$k] = $j.$k } } } catch { }
  return $o
}
function Get-ScriptList { $o = @{}; $a = Get-Scripts; foreach ($k in 'am', 'pm', 'wed') { $x = $a[$k]; $o[$k] = $(if ($x) { @{ name = $x.name; date = $x.date; words = [int]$x.words; follows = (@($x.marks).Count -gt 0) } } else { $null }) }; return $o }
function Read-ZipXml($zip, [string]$name) {
  $e = $zip.GetEntry($name); if (-not $e) { return $null }; if ($e.Length -gt 60MB) { throw 'That file is too large.' }
  $st = $e.Open(); try { $x = New-Object Xml.XmlDocument; $x.XmlResolver = $null; $x.Load($st); return $x } finally { $st.Close() }
}
function Get-Para($node) { # the words of one paragraph
  $t = ''; foreach ($n in $node.SelectNodes('.//*[local-name()="t" or local-name()="tab" or local-name()="br" or local-name()="cr"]')) { if ($n.LocalName -eq 't') { $t += $n.InnerText } elseif ($n.LocalName -eq 'tab') { if ($n.ParentNode.LocalName -ne 'tabs') { $t += ' ' } } else { $t += "`n" } }; return $t
}
function Read-WordText([string]$file) {
  Add-Type -AssemblyName System.IO.Compression.FileSystem; $z = [IO.Compression.ZipFile]::OpenRead($file)
  try { $x = Read-ZipXml $z 'word/document.xml'; if (-not $x) { throw 'That is not a Word file.' }; return (@($x.SelectNodes('//*[local-name()="p" and not(ancestor::*[local-name()="txbxContent"])]') | ForEach-Object { Get-Para $_ }) -join "`n") } finally { $z.Dispose() }
}
function Get-ZipLinks($zip, [string]$dir, [string]$name) { # the files a part points to, by id
  $o = @{}; $x = Read-ZipXml $zip "$dir/_rels/$name.rels"; if ($x) { foreach ($n in $x.SelectNodes('//*[local-name()="Relationship"]')) { $t = [string]$n.Target; $f = $(if ($t.StartsWith('/')) { $t.Substring(1) } else { "$dir/$t" }); while ($f -match '[^/]+/\.\./') { $f = $f -replace '[^/]+/\.\./', '' }; $o[[string]$n.Id] = @{ to = $f; type = ([string]$n.Type -split '/')[-1] } } }; return $o
}
function Read-SlideNotes([string]$file) { # one block for each slide, with a mark between them
  Add-Type -AssemblyName System.IO.Compression.FileSystem; $tmp = Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N') + '.pptx')
  $in = [IO.File]::Open($file, 'Open', 'Read', 'ReadWrite,Delete'); try { $out = [IO.File]::Create($tmp); try { $in.CopyTo($out) } finally { $out.Close() } } finally { $in.Close() } # it can be open in PowerPoint
  try {
    $z = [IO.Compression.ZipFile]::OpenRead($tmp)
    try {
      $p = Read-ZipXml $z 'ppt/presentation.xml'; if (-not $p) { throw 'The notes could not be read. Save the file as a .pptx first.' }; $links = Get-ZipLinks $z 'ppt' 'presentation.xml'; $n = 0; $any = $false; $all = @()
      foreach ($i in $p.SelectNodes('//*[local-name()="sldId"]')) {
        $n++; $id = [string]$i.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'); $f = [string]$links[$id].to; $t = ''; $k = $f.LastIndexOf('/')
        $note = @((Get-ZipLinks $z $f.Substring(0, $k) $f.Substring($k + 1)).Values | Where-Object { $_.type -eq 'notesSlide' })[0]
        if ($note) { $x = Read-ZipXml $z $note.to; foreach ($sp in $x.SelectNodes('//*[local-name()="sp"][.//*[local-name()="ph" and @type="body"]]')) { $t += (@($sp.SelectNodes('.//*[local-name()="p"]') | ForEach-Object { Get-Para $_ }) -join "`n") } }
        if ($t.Trim()) { $any = $true }; $all += "[Slide $n]`n" + $t.Trim()
      }
      if (-not $any) { throw 'That PowerPoint has no notes in it.' }; return ($all -join "`n")
    } finally { $z.Dispose() }
  } catch [IO.InvalidDataException] { throw 'The notes could not be read. Save the file as a .pptx first.' } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
}
function Save-Script([string]$kind, [string]$date, [string]$name, [string]$text, [int]$first) {
  if ('am', 'pm', 'wed' -notcontains $kind) { throw 'Choose which service it is for.' }; if ($date -notmatch '^\d{4}-\d{2}-\d{2}$') { throw 'That is not a date.' }
  $text = ($text -replace "`r`n?", "`n" -replace '[\x00-\x08\x0B-\x1F]', ' '); if ($text.Length -gt 200000) { throw 'That script is too long.' }
  $out = New-Object Text.StringBuilder; $marks = @(); $slide = [Math]::Max(1, $first); $gap = $true
  foreach ($l in $text.Split("`n")) {
    $l = ($l -replace '[\t\u00A0 ]+', ' ').Trim()
    if ($l -match '^[\[\(<{*\-\s]*(?:next slide|click|slide)\s*(?:#|no\.?)?\s*(\d{1,3})?[\]\)>}*\-:.\s]*$') {
      $slide = $(if ($Matches[1]) { [int]$Matches[1] } else { $slide + 1 }); if ($out.ToString().Trim()) { [void]$out.Append([char]0xBB + " Click for slide $slide`n") }
      $marks += @{ s = $slide; c = $out.Length }; $gap = $true; continue
    }
    if (-not $l) { if (-not $gap) { [void]$out.Append("`n"); $gap = $true }; continue }
    [void]$out.Append($l + "`n"); $gap = $false
  }
  $t = $out.ToString().TrimEnd(); $w = @($t -split '\s+' | Where-Object { $_ }).Count; if ($w -lt 3) { throw 'There are no words in that script.' }
  $all = Get-Scripts; $all[$kind] = @{ date = $date; name = (Get-StageLine $name 120); text = $t; marks = @($marks); words = $w; stamp = [Guid]::NewGuid().ToString('N') }
  Write-Whole $ScriptFile (ConvertTo-Json $all -Depth 5 -Compress); $script:Scr.stamp = ''; return Get-ScriptList
}
function Add-Script($ctx) {
  $q = $ctx.Request.QueryString; $name = ''; if ($ctx.Request.RawUrl -match '[?&]name=([^&]*)') { $name = [IO.Path]::GetFileName([Uri]::UnescapeDataString($Matches[1]).Replace('\', '/')) }
  $ext = ([string]($name -replace '^.*(\.[^.]*)$', '$1')).ToLower(); if ('.docx', '.txt' -notcontains $ext) { throw 'Choose a Word file (.docx) or a text file. In Pages or Google Docs, save it as a Word file first.' }
  if ($ctx.Request.ContentLength64 -gt 60MB) { throw 'That file is too large.' }
  $tmp = Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N') + $ext)
  try {
    $o = [IO.File]::Create($tmp); try { Copy-Limited $ctx.Request.InputStream $o 60MB } finally { $o.Close() }
    if ($ext -eq '.docx') { try { $t = Read-WordText $tmp } catch [IO.InvalidDataException] { throw 'That is not a Word file.' } } else { $r = New-Object IO.StreamReader($tmp, $Utf8, $true); try { $t = $r.ReadToEnd() } finally { $r.Close() } }
  } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
  return Save-Script ([string]$q['kind']) ([string]$q['date']) $name $t ([int]$q['first'])
}
function Use-Script([string]$kind) { # loads the one for this service
  $c = $script:Scr; if ($c.stamp -and $c.key -eq $kind) { return $c.x }; $x = (Get-Scripts)[$kind]; $new = $(if ($x) { [string]$x.stamp } else { '-' })
  if ($c.x -and $x -and [string]$c.x.stamp -eq $new) { $c.key = $kind; $c.stamp = $new; return $c.x }
  $c.x = $x; $c.key = $kind; $c.stamp = $new; $c.at = 0.0; $c.run = $false; $c.slides = $false; $c.slide = 0; if ($x) { [IO.File]::WriteAllText($ScriptText, [string]$x.text, $Utf8) }; return $x
}
function Get-ScriptRate { $c = $script:Scr; if (-not $c.x -or -not $c.run) { return 0.0 }; return ([string]$c.x.text).Length / [Math]::Max(1, [int]$c.x.words) * $c.wpm / 60 }
function Get-ScriptStop { # moving by itself never runs past the slide that is up
  $c = $script:Scr; $n = ([string]$c.x.text).Length; foreach ($m in @($c.x.marks)) { if ($m -and $c.slide -and [int]$m.c -gt $c.at + 1) { return [Math]::Max($c.at, [int]$m.c - 2) } }; return $n
}
function Get-ScriptAt { $c = $script:Scr; if (-not $c.x) { return 0.0 }; $a = $c.at + ([DateTime]::UtcNow - $c.since).TotalSeconds * (Get-ScriptRate); return [Math]::Max(0, [Math]::Min($a, (Get-ScriptStop))) }
function Set-ScriptAt([double]$a) { $c = $script:Scr; $c.at = [Math]::Max(0, [Math]::Min($a, ([string]$c.x.text).Length)); $c.since = [DateTime]::UtcNow }
function Step-Script($s) { # the clicker turns the script with the slides
  $c = $script:Scr; if (-not $c.on -or -not $c.x -or -not $s.show -or $s.song -or -not $s.message -or $c.slide -eq [int]$s.slide) { return }; $c.slide = [int]$s.slide; $m = @(@($c.x.marks) | Where-Object { $_ -and [int]$_.s -le $c.slide }); if (-not @($c.x.marks).Count) { return }
  Set-ScriptAt $(if ($m.Count) { [int]$m[-1].c } else { 0 }); Write-Stage
}
function Invoke-Script($b) {
  $c = $script:Scr; $do = [string]$b.do
  if ($do -eq 'text') { return Save-Script ([string]$b.kind) ([string]$b.date) 'Typed in' ([string]$b.text) ([int]$b.first) }
  if ($do -eq 'notes') {
    if ([string]$b.file) { $f = Get-ChildItem -LiteralPath $SlidesDir -File | Where-Object { $_.Name -eq [string]$b.file } | Select-Object -First 1; if (-not $f) { throw 'Add the PowerPoint first.' }; $path = $f.FullName }
    else { $d = Get-MessageDeck (Get-PptApp); if (-not $d) { throw 'Open the sermon PowerPoint first.' }; $path = [string]$d.FullName; if (-not (Test-Path -LiteralPath $path)) { throw 'Save the PowerPoint on this PC first.' } }
    return Save-Script ([string]$b.kind) ([string]$b.date) ('Notes in ' + [IO.Path]::GetFileName($path)) (Read-SlideNotes $path) 1
  }
  if ($do -eq 'remove') { $all = Get-Scripts; if ($all.ContainsKey([string]$b.kind)) { $all[[string]$b.kind] = $null }; Write-Whole $ScriptFile (ConvertTo-Json $all -Depth 5 -Compress); $c.stamp = ''; if ($c.key -eq [string]$b.kind) { $c.x = $null; $c.on = $false; $c.run = $false }; Write-StageIfUp; return Get-ScriptList }
  if (-not $c.x) { throw 'There is no script for this service.' }
  $a = Get-ScriptAt; $t = [string]$c.x.text; Set-ScriptAt $a
  switch ($do) {
    'run' { $c.run = $true } 'pause' { $c.run = $false } 'top' { $c.run = $false; Set-ScriptAt 0 }
    'faster' { $c.wpm = [Math]::Min(260, $c.wpm + 10) } 'slower' { $c.wpm = [Math]::Max(40, $c.wpm - 10) }
    'bigger' { $c.size = [Math]::Min(140, $c.size + 10) } 'smaller' { $c.size = [Math]::Max(45, $c.size - 10) }
    'slides' { $c.slides = $true; $c.run = $false } 'script' { $c.slides = $false }
    'next' { $i = $t.IndexOf("`n", [int][Math]::Min($a, $t.Length - 1)); while ($i -ge 0 -and $i + 1 -lt $t.Length -and $t[$i + 1] -eq "`n") { $i++ }; if ($i -ge 0) { Set-ScriptAt ($i + 1) } }
    'back' { $k = [int][Math]::Min($a, $t.Length) - 2; while ($k -gt 0 -and $t[$k] -eq "`n") { $k-- }; $i = $(if ($k -gt 0) { $t.LastIndexOf("`n", $k) } else { -1 }); Set-ScriptAt ($i + 1) }
    default { throw 'Unknown script button.' }
  }
  Write-StageIfUp; return @{ ok = $true }
}
function Write-StageIfUp { if (Test-StageUp) { Write-Stage } }
function Get-ScriptState { $c = $script:Scr; if (-not $c.on -or -not $c.x) { return $null }; $a = [int](Get-ScriptAt); $t = [string]$c.x.text; $i = $(if ($a -gt 0) { $t.LastIndexOf("`n", [Math]::Min($a, $t.Length) - 1) + 1 } else { 0 }); $near = $t.Substring($i, [Math]::Min(220, $t.Length - $i)).Trim(); return @{ name = $c.x.name; run = $c.run; wpm = $c.wpm; size = $c.size; slides = $c.slides; done = [int](100 * $a / [Math]::Max(1, $t.Length)); near = $near; follows = (@($c.x.marks).Count -gt 0) } }
function Write-Stage {
  $t = $script:Tv; if ($t.say -and [DateTime]::UtcNow -gt $t.until) { $t.say = '' }
  $w = $(if (([DateTime]::UtcNow - $t.heard).TotalSeconds -lt 30) { $t.words } else { @{} }) # the page went away: only the slide and the clock
  $c = $script:Scr; if (([DateTime]::UtcNow - $t.heard).TotalSeconds -lt 30) { $was = $c.on; $c.on = $(if ([string]$w.script) { [bool](Use-Script ([string]$w.script)) } else { $false }); if ($was -and -not $c.on -and $c.x) { Set-ScriptAt (Get-ScriptAt); $c.run = $false }; if (-not $was) { $c.slide = 0 } } # the page went away: the script stays up
  if ($script:Dvd.on) { $w = @{ live = $w.live; mid = $true; text = 'DVD is playing on projector' } }
  $out = ''; $say = $(if ($t.say) { $t.say } else { [string]$w.warn }); if ($say) { $out += "alert=$say`n" }
  foreach ($k in 'live', 'go', 'clock', 'mid') { if ($w[$k]) { $out += "$k=1`n" } }
  foreach ($k in 'cue', 'next', 'title', 'text', 'peek') { if ($w[$k]) { $out += "$k=$($w[$k])`n" } }
  if ($c.on -and $c.x -and -not $c.slides -and -not $script:Dvd.on -and -not $w.clock) { # a new starting point only when something changed, so the TV moves smoothly by itself
    if (-not $t.wrote) { Set-ScriptAt (Get-ScriptAt) }; $iv = [Globalization.CultureInfo]::InvariantCulture
    $out += "script=$ScriptText|$($c.x.stamp)`nat=$($c.at.ToString('0.0', $iv))`nrate=$((Get-ScriptRate).ToString('0.00', $iv))`nstop=$([int](Get-ScriptStop))`nsize=$($c.size)`n"
  }
  if ($out -cne $t.wrote) { Write-Whole $StageFile $out; $t.wrote = $out }
}
function Set-StageWords($b) {
  $w = @{ script = $(if ('am', 'pm', 'wed' -contains [string]$b.script) { [string]$b.script } else { '' }); live = ($b.live -eq $true); go = ($b.go -eq $true); clock = ($b.clock -eq $true); cue = (Get-StageLine $b.cue 60); warn = (Get-StageLine $b.warn 60); next = (Get-StageLine $b.next 110); title = (Get-StageLine $b.title 110); peek = '' }
  $w.text = Get-StageLine (([string]$b.text).Trim() -replace '\|', '/' -replace '\r?\n', '|') 3500
  if ([int]$b.peek -gt 0) { try { $w.peek = [string](Get-SlidePicture ([int]$b.peek)) } catch { } }
  $script:Tv.words = $w; $script:Tv.heard = [DateTime]::UtcNow; if (Test-StageUp) { Write-Stage }
}
function Send-StageAlert($b) {
  if ((Get-StageLine $b.text 60) -and -not (Test-StageUp)) { throw 'The preacher''s TV is not on.' }
  $script:Tv.say = Get-StageLine $b.text 60; $n = [int]$b.secs
  $script:Tv.until = $(if ($n -gt 0) { [DateTime]::UtcNow.AddSeconds([Math]::Min($n, 600)) } else { [DateTime]::MaxValue })
  Write-Stage
}
function Test-StageUp { $p = $script:Tv.proc; return ($null -ne $p -and -not $p.HasExited) }
function Stop-Stage {
  $p = $script:Tv.proc; $script:Tv.proc = $null; $script:Tv.key = ''; $script:Tv.say = ''; $script:Tv.wrote = ''
  if ($p) { try { if (-not $p.HasExited) { $p.Kill() } } catch { } }
  foreach ($f in $StageFile, "$StageFile.bak") { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
}
function Update-Stage {
  if (-not $TvReady) { return }; $t = $script:Tv; if (-not $script:ScreenSet.stage -and -not $t.proc) { return }
  if (([DateTime]::UtcNow - $t.looked).TotalSeconds -lt 2) { return }
  $t.looked = [DateTime]::UtcNow
  try {
    $to = Get-RoleScreen 'stage'; $from = Get-RoleScreen 'projector'
    if (-not $to -or -not $from) { $t.why = $(if (-not $to) { 'The preacher''s TV is not connected.' } else { 'The projector is not connected.' }); if ($t.proc) { Stop-Stage }; return }
    $key = "$($to.name) $($to.l),$($to.t),$($to.r),$($to.b) $($from.name) $($from.l),$($from.t),$($from.r),$($from.b)" # screens can move while it is up
    if ($t.key -ne $key -or -not (Test-StageUp)) {
      if ($t.key -eq $key) { if (([DateTime]::UtcNow - $t.opened).TotalSeconds -lt 60) { $t.fails++ } else { $t.fails = 0 } } else { $t.fails = 0 }
      if ($t.fails -gt 2 -and ([DateTime]::UtcNow - $t.opened).TotalSeconds -lt 60) { $t.why = 'The preacher''s TV keeps closing. Trying again in a minute.'; return }
      $say = $t.say; Stop-Stage; $t.say = $say; $t.key = $key; $t.opened = [DateTime]::UtcNow
      Write-Stage; if (-not (Test-Path -LiteralPath $StageFile)) { Write-Whole $StageFile '' }
      $t.proc = Start-StageExe "/stage `"$($to.name)`" `"$($from.name)`" $PID `"$StageFile`""
    }
    $t.why = ''; Write-Stage
  } catch { if ($t.why -ne $_.Exception.Message) { $t.why = $_.Exception.Message; Write-Log "Preacher's TV: $($t.why)" } }
}
function Get-StageState {
  if (-not $script:ScreenSet.stage) { return $null }
  return @{ on = (Test-StageUp); say = $script:Tv.say; why = $script:Tv.why; tv = $script:ScreenSet.tv; script = (Get-ScriptState) }
}
function Show-ScreenNumbers { foreach ($s in Get-ScreenList) { Start-StageExe "/number `"$($s.name)`" $($s.n)" | Out-Null } }
function Start-StageExe([string]$line) {
  if (-not (Test-Path -LiteralPath $StageExe)) { throw 'Part of Edify is missing. Run the setup file again.' }
  return Start-Process -FilePath $StageExe -ArgumentList $line -PassThru
}
# With more screens connected, PowerPoint can pick the wrong one, so it is told which is the projector.
function Set-SlideScreen {
  $p = Get-RoleScreen 'projector'; if (-not $p) { return }
  try {
    $k = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Options'
    if (-not (Test-Path $k)) { [void](New-Item -Path $k -Force) }
    Set-ItemProperty -Path $k -Name DisplayMonitor -Value $p.name; Set-ItemProperty -Path $k -Name UseAutoMonSelection -Value 0 -Type DWord
  } catch { }
}
function Move-SlideShow($window) { # and if it still opened somewhere else, it is moved
  $p = Get-RoleScreen 'projector'; if (-not $p) { return }
  try {
    Add-WindowTools; $h = [IntPtr][int64]$window.HWND; $w = Get-WindowBox $h; $x = ($w.l + $w.r) / 2; $y = ($w.t + $w.b) / 2
    if ($x -ge $p.l -and $x -lt $p.r -and $y -ge $p.t -and $y -lt $p.b) { return }
    [void][Gs.Win]::SetWindowPos($h, [IntPtr]::Zero, $p.l, $p.t, $p.r - $p.l, $p.b - $p.t, 0x14)
  } catch { }
}

# ---------- Signs ----------
# Slides for VBS, meals and announcements, shown in their own full screen windows on the hall TV
# and the projector. They sit on top of what is there, so stopping them brings it back.
$SignDir = Join-Path $Root 'Signs'
$SignFile = Join-Path $SignDir 'signs.json'
$SignProfile = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'ServiceDashboard\sign-'
$script:Sign = @{ set = ''; why = ''; swap = $false; win = @{}; looked = [DateTime]::MinValue; proj = $null }

function Get-Screens {
  Add-Type -AssemblyName System.Windows.Forms; Add-WindowTools; Clear-ScreenCache # Windows' own list is only made once here, so a TV turned on later would never be seen
  return @([System.Windows.Forms.Screen]::AllScreens | ForEach-Object {
    # The monitor's own id stays the same after a restart; Windows' screen numbers may not.
    $id = $_.DeviceName; $n = 0
    for ($i = 0; $i -lt 4; $i++) { $d = New-Object 'Gs.Win+DD'; $d.cb = [Runtime.InteropServices.Marshal]::SizeOf($d); if (-not [Gs.Win]::EnumDisplayDevices($_.DeviceName, $i, [ref]$d, 1)) { break }; if ($d.Flags -band 1) { $n++; if ($n -eq 1 -and $d.Id) { $id = $d.Id } } }
    @{ l = $_.Bounds.Left; t = $_.Bounds.Top; r = $_.Bounds.Right; b = $_.Bounds.Bottom; main = $_.Primary; name = $_.DeviceName; id = $id; linked = ($n -gt 1) }
  })
}
# A screen that was off can be turned on at any time. Once Windows has settled, everything that belongs on it is put there.
$script:Seen = @{ at = [DateTime]::MinValue; sig = $null; maybe = ''; have = @{}; hall = $null }
function Get-Away { return @('projector', 'stage', 'hall' | Where-Object { $script:Seen.have.ContainsKey($_) -and -not $script:Seen.have[$_] }) }
function Watch-Screens {
  $w = $script:Seen; $now = [DateTime]::UtcNow; if (($now - $w.at).TotalSeconds -lt 2) { return }; $w.at = $now
  try {
    $l = @(Get-Screens); $sig = @($l | ForEach-Object { "$($_.id) $($_.l),$($_.t),$($_.r),$($_.b)" } | Sort-Object) -join '|'
    if ($w.hall -and $now -gt $w.hall) { $w.hall = $null; Restart-HallPicture }
    if ($sig -ceq $w.sig) { $w.maybe = ''; return }
    if ($null -ne $w.sig -and $sig -cne $w.maybe) { $w.maybe = $sig; return } # Windows moves things more than once, so wait for it to stop
    $first = $null -eq $w.sig; $w.sig = $sig; $w.maybe = ''; $o = Get-Roles; $was = $w.have; $w.have = @{}
    foreach ($k in 'projector', 'stage', 'hall') { if ($o[$k]) { $w.have[$k] = (@($l | ForEach-Object { $_.id }) -contains $o[$k]) } }
    if ($first) { return }
    $script:HallAt = [DateTime]::MinValue; $script:Tv.looked = [DateTime]::MinValue; if ($script:Copy.proc) { Stop-HallCopy }
    foreach ($k in @($script:Sign.win.Keys)) { $b = Get-SignBox $k; if ($b) { $script:Sign.win[$k].box = $b; $script:Sign.win[$k].tries = 0 } }
    if ($script:Dvd.on) { $b = Get-RoleScreen 'projector'; if ($b) { $script:Dvd.box = Get-RealBox $b } }
    if ($script:Cam.on -and $script:Cam.rect) { $b = Get-RoleScreen 'projector'; if ($b) { $script:Cam.rect = @{ l = $b.l; t = $b.t; r = $b.r; b = $b.b } } }
    if ($w.have.projector) { Set-SlideScreen; $q = Get-PptShow (Get-PptApp); if ($q) { Move-SlideShow $q } }
    if ($w.have.hall -and -not $was.hall) { $w.hall = $now.AddSeconds(3) }
    foreach ($k in $w.have.Keys) { if ($was.ContainsKey($k) -and $was[$k] -ne $w.have[$k]) { Write-Log "Screens: the $(@{ projector = 'projector'; stage = 'preacher''s TV'; hall = 'hall TV' }[$k]) $(if ($w.have[$k]) { 'came on.' } else { 'went off.' })" } }
  } catch { Write-Log "Screens: $($_.Exception.Message)" }
}
# vMix puts its full screen picture up when it opens. If the hall TV was off then, it has to be told again. The stream is not touched.
function Restart-HallPicture {
  try { $x = Invoke-Vmix '' $true } catch { return }
  try { if ($x -match '<fullscreen>\s*True') { [void](Invoke-Vmix '?Function=FullscreenOff' $false); Start-Sleep -Milliseconds 400 }; [void](Invoke-Vmix '?Function=FullscreenOn' $false) } catch { Write-Log "Hall TV picture: $($_.Exception.Message)" }
}
# The projector is the screen with the slide show. If nothing is up, it is the first extra screen.
function Get-SignBox([string]$which) {
  if ((Get-Roles)[$which]) { return (Get-RoleScreen $which) }
  $extra = @(Get-Screens | Where-Object { -not $_.main } | Sort-Object { $_.l }, { $_.t })
  if (-not $extra.Count) { return $null }
  if ($extra.Count -gt 2) { throw 'There are more than three screens now. In Settings, open Screens and choose which is which.' }
  $at = 0; $box = $null; try { $box = Get-ProjectorBox } catch { }
  if ($box) { $x = ($box.l + $box.r) / 2; $y = ($box.t + $box.b) / 2; for ($i = 0; $i -lt $extra.Count; $i++) { $e = $extra[$i]; if ($x -ge $e.l -and $x -lt $e.r -and $y -ge $e.t -and $y -lt $e.b) { $at = $i } } }
  if ($script:Sign.swap -and $extra.Count -gt 1) { $at = 1 - [Math]::Min($at, 1) }
  if ($which -eq 'projector') { return $extra[$at] }
  $rest = @(for ($i = 0; $i -lt $extra.Count; $i++) { if ($i -ne $at) { $extra[$i] } })
  if ($rest.Count) { return $rest[0] }
  return $null
}
function Open-SignWindow([string]$which, $box, [bool]$one) {
  $page = "http://localhost:$Port/open?to=sign-$which&t=$(New-Ticket)"
  $flags = "--user-data-dir=`"$SignProfile$which`" --no-first-run --no-default-browser-check --window-size=640,360"
  if ($one) { $flags += " --app=$page --window-position=80,80" }
  else { $flags += " --window-position=$([int](($box.l + $box.r) / 2) - 320),$([int](($box.t + $box.b) / 2) - 180) --kiosk $page --edge-kiosk-type=fullscreen" }
  $edge = Get-AppPath 'msedge.exe'; if (-not $edge) { throw 'Microsoft Edge was not found.' }
  return Start-Process -FilePath $edge -ArgumentList $flags -PassThru
}
function Close-SignWindow([string]$which) { $w = $script:Sign.win[$which]; Close-EdgeWindow "Service Dashboard Sign $which" $(if ($w) { $w.proc }) }
function Set-SignOnTop([string]$which, $box) { return (Set-EdgeOnTop "Service Dashboard Sign $which" $box) }
function Stop-Signs([string]$which, [string]$why) {
  foreach ($k in @($script:Sign.win.Keys)) {
    if ($which -and $k -ne $which) { continue }
    try { Close-SignWindow $k } catch { }
    $script:Sign.win.Remove($k)
  }
  $script:Sign.why = $why
  if (-not $script:Sign.win.Count) { $script:Sign.set = '' }
}
function Show-Signs($b) {
  $want = @('hall', 'projector' | Where-Object { $b.$_ -eq $true })
  if (-not $want.Count) { throw 'Choose at least one screen.' }
  if ($want -contains 'projector') {
    if (Test-Live) { throw 'You are live, and the projector is part of the stream. Use the fellowship hall TV, or end the stream first.' }
    if ($script:Cam.on) { throw 'The baptism camera is on the projector. Turn it off first.' }
  }
  if ($b.swap -eq $true) { $r = Get-Roles; if ($r.projector -and $r.hall) { Save-ScreenSet @{ projector = $r.hall; hall = $r.projector; stage = $r.stage; tv = $r.tv } } else { $script:Sign.swap = -not $script:Sign.swap }; Stop-Signs '' '' }
  $screens = @(Get-Screens); $one = $screens.Count -lt 2; $boxes = @{}
  foreach ($k in $want) {
    if ($one) { continue }
    $boxes[$k] = Get-SignBox $k
    if (-not $boxes[$k]) { throw $(if ($k -eq 'hall') { 'The fellowship hall TV was not found. Check that it is on and connected to this PC.' } else { 'The projector was not found. Check that it is on and connected to this PC.' }) }
  }
  foreach ($k in @($script:Sign.win.Keys)) { if ($want -notcontains $k) { Stop-Signs $k '' } }
  $script:Sign.set = [string]$b.set; $script:Sign.why = ''
  foreach ($k in $want) {
    if ($script:Sign.win.ContainsKey($k)) { continue }
    if ($one -and $script:Sign.win.Count) { continue } # one small window is enough on a laptop
    try { $script:Sign.win[$k] = @{ proc = (Open-SignWindow $k $boxes[$k] $one); ready = $false; since = [DateTime]::UtcNow; box = $boxes[$k]; one = $one; tries = 0 } } catch { Stop-Signs '' 'Microsoft Edge did not open.' }
  }
}
function Update-Signs {
  if (-not $script:Sign.win.Count -or ([DateTime]::UtcNow - $script:Sign.looked).TotalSeconds -lt 3) { return }
  $script:Sign.looked = [DateTime]::UtcNow
  foreach ($k in @($script:Sign.win.Keys)) {
    $w = $script:Sign.win[$k]; $name = $(if ($k -eq 'hall') { 'fellowship hall TV' } else { 'projector' })
    if (-not $w.ready) { if (([DateTime]::UtcNow - $w.since).TotalSeconds -gt 20) { Stop-Signs $k "The signs did not open on the $name." }; continue }
    if ($w.one) { continue }
    $ok = Set-SignOnTop $k $w.box
    if ($null -eq $ok) { Stop-Signs $k "The signs on the $name were closed." }
    elseif ($ok) { $w.tries = 0 }
    elseif ((++$w.tries) -gt 3) { Stop-Signs $k "The signs for the $name opened on the wrong screen, so they were closed. Try again." }
  }
}
function Get-SignState {
  Update-Signs
  $ver = ''; if (Test-Path -LiteralPath $SignFile) { $ver = [string](Get-Item -LiteralPath $SignFile).LastWriteTimeUtc.Ticks }
  return @{ on = @($script:Sign.win.Keys); set = $script:Sign.set; why = $script:Sign.why; ver = $ver }
}
function Save-Signs([string]$raw) {
  [void](Read-Object $raw '')
  if (-not (Test-Path -LiteralPath $SignDir)) { [void](New-Item -ItemType Directory -Path $SignDir) }
  Write-Whole $SignFile $raw
  # Pictures no longer on any slide go to the Recycle Bin after a week.
  foreach ($f in @(Get-ChildItem -LiteralPath $SignDir -Filter '*.jpg' -File)) { if (-not $raw.Contains($f.BaseName) -and ([DateTime]::UtcNow - $f.LastWriteTimeUtc).TotalDays -gt 7) { try { Send-ToBin $f.FullName } catch { } } }
}
function Save-SignPicture($ctx) {
  $b = Read-Bytes $ctx
  if ($b.Length -lt 100 -or $b[0] -ne 0xFF -or $b[1] -ne 0xD8) { throw 'That is not a picture.' }
  if (-not (Test-Path -LiteralPath $SignDir)) { [void](New-Item -ItemType Directory -Path $SignDir) }
  $n = [Guid]::NewGuid().ToString('N'); [IO.File]::WriteAllBytes((Join-Path $SignDir "$n.jpg"), $b)
  return @{ name = $n }
}

# ---------- Yamaha TF mixer ----------
# Plain text commands on TCP port 49280. This switches input channels on or off, and moves
# the output level for each room.
$MixerChannels = 32

# This PC's own addresses, to tell when the mixer is on some other network.
function Get-MyNets {
  $l = @()
  foreach ($n in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
    if ([string]$n.OperationalStatus -ne 'Up' -or [string]$n.NetworkInterfaceType -eq 'Loopback') { continue }
    foreach ($a in $n.GetIPProperties().UnicastAddresses) { if ([string]$a.Address.AddressFamily -eq 'InterNetwork' -and $a.IPv4Mask) { $l += @{ ip = [string]$a.Address; b = $a.Address.GetAddressBytes(); m = $a.IPv4Mask.GetAddressBytes(); real = ($n.GetIPProperties().GatewayAddresses.Count -gt 0) } } }
  }
  return @($l | Sort-Object { -not $_.real })
}
function Get-MixerFail {
  $msg = "Can't reach the mixer at $($script:MixerHost)."; $ip = $null
  try {
    if (-not [Net.IPAddress]::TryParse($script:MixerHost, [ref]$ip)) { return $msg }
    $h = $ip.GetAddressBytes(); $nets = @(Get-MyNets); if (-not $nets.Count -or $h[0] -eq 127) { return $msg }
    foreach ($n in $nets) { $same = $true; for ($i = 0; $i -lt 4; $i++) { if (($h[$i] -band $n.m[$i]) -ne ($n.b[$i] -band $n.m[$i])) { $same = $false } }; if ($same) { return $msg } }
    return "$msg It is on a different network from this PC, which is $($nets[0].ip)."
  } catch { return $msg }
}
# Asks every address near this PC whether a TF mixer answers there.
function Find-Mixer {
  $nets = @(Get-MyNets | Where-Object { $_.ip -notlike '169.254.*' } | Select-Object -First 3); $try = @{}
  foreach ($n in $nets) { $base = $n.ip -replace '\d+$', ''; foreach ($i in 1..254) { $a = "$base$i"; if ($a -ne $n.ip) { $try[$a] = $null } } }
  foreach ($a in @($try.Keys)) { $t = New-Object Net.Sockets.TcpClient; try { $try[$a] = @{ tcp = $t; task = $t.ConnectAsync($a, 49280) } } catch { $try.Remove($a) } }
  $end = [DateTime]::UtcNow.AddMilliseconds(1800)
  while ([DateTime]::UtcNow -lt $end -and @($try.Values | Where-Object { -not $_.task.IsCompleted }).Count) { Start-Sleep -Milliseconds 100 }
  $found = @(); foreach ($a in $try.Keys) { if ([string]$try[$a].task.Status -eq 'RanToCompletion') { $found += $a }; try { $try[$a].tcp.Close() } catch { } }
  $script:MixDownUntil = [DateTime]::MinValue
  return @{ found = @($found | Sort-Object); pc = @($nets | ForEach-Object { $_.ip }) }
}

# ---------- The Mixer app ----------
# Names, normal levels and the mics for each one-press button, kept apart from the service plans.
$MixFile = Join-Path $AppDir 'mixer.json'
$script:MixSet = $null
function Get-MixSet {
  if (-not $script:MixSet) {
    $script:MixSet = @{ names = @{}; shown = $null; normal = @{}; sets = @{} }
    if (Test-Path -LiteralPath $MixFile) { try { $script:MixSet = Convert-MixSet ([IO.File]::ReadAllText($MixFile, $Utf8) | ConvertFrom-Json) } catch { } }
  }
  return $script:MixSet
}
function Convert-MixSet($b) { # keeps only what belongs there
  $o = @{ names = @{}; shown = $null; normal = @{}; sets = @{} }
  $good = { param($l) return ,@(@($l) | Where-Object { "$_" -match '^\d{1,2}$' -and [int]$_ -lt $MixerChannels } | ForEach-Object { [int]$_ } | Select-Object -Unique) }
  foreach ($i in 0..($MixerChannels - 1)) {
    $n = ([string]$b.names."$i" -replace '[\x00-\x1f]', ' ').Trim(); if ($n) { $o.names["$i"] = $n.Substring(0, [Math]::Min(24, $n.Length)) }
    $v = $b.normal."$i"; if ("$v" -match '^-?\d{1,5}$' -and [int]$v -ge -6000 -and [int]$v -le 1000) { $o.normal["$i"] = [int]$v }
  }
  if ($null -ne $b.shown) { $o.shown = & $good $b.shown }
  foreach ($k in 'songs', 'prayers', 'sermon', 'announce') { if ($null -ne $b.sets.$k) { $o.sets[$k] = & $good $b.sets.$k } }
  return $o
}
function Save-MixSet($b) {
  $o = Convert-MixSet $b
  Write-Whole $MixFile (ConvertTo-Json $o -Depth 5 -Compress)
  $script:MixSet = $o
}
function Test-MixerNumber($n) { if ("$n" -notmatch '^\d{1,2}$' -or [int]$n -ge $MixerChannels) { throw 'There is no such mixer channel.' }; return [int]$n }
# One mic louder or quieter by half a number, never more than 6 dB over its normal level, or 0 dB when none is saved.
# The labels on the church's mixer, in words anyone knows. A name typed in the Mixer app comes first.
function Get-PlainMic([string]$t) {
  $t = $t.Trim()
  if ($t -match '^W/?L ?([12])$') { return 'Handheld ' + $Matches[1] }
  if ($t -match '^W/?L ?(\d+)$') { return 'Wireless ' + $Matches[1] }
  if ($t -match '^LAV ?(\d+)$') { return 'Lapel ' + $Matches[1] }
  if ($t -eq 'PULPIT') { return 'Pulpit' }; if ($t -eq 'STAGE') { return 'Stage' }
  return $t
}
function Set-MixerLevel($b) {
  $n = Test-MixerNumber $b.n; $do = [string]$b.do
  if (-not $script:MixerHost) { throw 'Connect the mixer first.' }
  Connect-Mixer
  $c = $script:Mix.ch[$n]; if (-not $c -or $null -eq $c.level) { throw 'Still reading the mixer. Try again in a moment.' }
  $normal = (Get-MixSet).normal["$n"]; $max = Get-RoomLimit @{ normal = $normal }; $now = [int]$c.level; $val = 0
  switch ($do) {
    'up'   { if ($now -ge $max) { throw 'That is as loud as it goes from here. Use the mixer to go higher.' }
             $val = Get-RoomStep $now $max 'up' }
    'down' { if ($now -le -6000) { return }; $val = Get-RoomStep $now $max 'down' }
    'normal' { if ($null -eq $normal) { throw 'Save the normal levels first.' }; $val = [int]$normal }
    default { throw 'Unknown volume button.' }
  }
  try { Send-Mixer "set MIXER:Current/InCh/Fader/Level $n 0 $val`n" } catch { Close-Mixer; throw 'The mixer connection dropped. Check the mixer, then try again.' }
  $c.level = $val # so quick presses add up
}
# ---------- Every control ----------
# What a TF lets a computer change, from Yamaha's own parameter list: how many across, how many
# down, and what kind of value. EQ, gain, phantom power and dynamics are not in that list.
$MixSpec = @{}
foreach ($k in 'InCh:32', 'StInCh:4', 'FxRtnCh:4', 'DCA:8', 'Mix:20', 'Mtrx:4', 'St:2', 'Mono:1') {
  $a, $c = $k.Split(':'); $c = [int]$c
  $MixSpec["$a/Fader/Level"] = @($c, 1, 'level'); $MixSpec["$a/Fader/On"] = @($c, 1, 'on'); $MixSpec["$a/Label/Name"] = @($c, 1, 'name'); $MixSpec["$a/Label/Color"] = @($c, 1, 'color')
  if ('InCh', 'StInCh', 'FxRtnCh' -contains $a) {
    $MixSpec["$a/ToMix/Level"] = @($c, 20, 'level'); $MixSpec["$a/ToMix/On"] = @($c, 20, 'on'); $MixSpec["$a/ToMix/PrePost"] = @($c, 20, 'on'); $MixSpec["$a/ToMix/Pan"] = @($c, 20, 'pan')
    $MixSpec["$a/ToMono/Level"] = @($c, 1, 'level'); $MixSpec["$a/ToMono/On"] = @($c, 1, 'on'); $MixSpec["$a/ToSt/Pan"] = @($c, 1, 'pan')
    if ($a -ne 'FxRtnCh') { $MixSpec["$a/ToFx/Level"] = @($c, 2, 'level'); $MixSpec["$a/ToFx/On"] = @($c, 2, 'on'); $MixSpec["$a/ToFx/PrePost"] = @($c, 2, 'on') }
  }
  if ('Mix', 'St', 'Mono' -contains $a) { $MixSpec["$a/ToMtrx/Level"] = @($c, 4, 'level'); $MixSpec["$a/ToMtrx/On"] = @($c, 4, 'on') }
  if ('Mix', 'St' -contains $a) { $MixSpec["$a/Out/Balance"] = @($c, 1, 'pan') }
}
$MixSpec['MuteMaster/On'] = @(6, 1, 'on'); $MixSpec['MuteMaster/Label/Name'] = @(6, 1, 'name')
$MixColors = 'Blue', 'Orange', 'Yellow', 'Purple', 'SkyBlue', 'Pink', 'Red', 'Green', 'Off'

function Set-MixerCache([string]$key, $val) { # remembers when each value last changed, so a page gets only what is new
  $m = $script:Mix; if ($m.v.ContainsKey($key) -and $m.v[$key] -ceq $val) { return }
  $m.v[$key] = $val; $m.ver++; $m.at[$key] = $m.ver
}
function Add-MixerAsk([string]$path, [int]$y) { $s = $MixSpec[$path]; for ($x = 0; $x -lt $s[0]; $x++) { $script:Mix.q.Enqueue("get MIXER:Current/$path $x $y") } }
function Request-View([string]$view) {
  $m = $script:Mix; $f = $view.Split(':'); $in = 'InCh', 'StInCh', 'FxRtnCh'
  if ($m.views.ContainsKey($view) -and ([DateTime]::UtcNow - $m.views[$view]).TotalSeconds -lt 45) { return }
  $n = 0; if ($f.Count -gt 1 -and -not [int]::TryParse($f[$f.Count - 1], [ref]$n)) { return }
  switch ($f[0]) {
    'main' { foreach ($k in $MixSpec.Keys) { if ($k -match '^\w+/(Fader|Label)/|^MuteMaster|ToSt/Pan$') { Add-MixerAsk $k 0 } } }
    'all'  { foreach ($k in $MixSpec.Keys) { for ($y = 0; $y -lt $MixSpec[$k][1]; $y++) { Add-MixerAsk $k $y } } }
    'mix'  { if ($n -gt 19) { return }; foreach ($k in $in) { foreach ($w in 'Level', 'On', 'PrePost', 'Pan') { Add-MixerAsk "$k/ToMix/$w" $n } } }
    'fx'   { if ($n -gt 1) { return }; foreach ($k in 'InCh', 'StInCh') { foreach ($w in 'Level', 'On', 'PrePost') { Add-MixerAsk "$k/ToFx/$w" $n } } }
    'mono' { foreach ($k in $in) { foreach ($w in 'Level', 'On') { Add-MixerAsk "$k/ToMono/$w" 0 } } }
    'one'  { # everything one channel or output is sent to
      if ($f.Count -ne 3) { return }
      foreach ($k in $MixSpec.Keys) { $s = $MixSpec[$k]; if ($k.StartsWith($f[1] + '/', [StringComparison]::Ordinal) -and $k -match '/(To\w+|Out)/' -and $n -lt $s[0]) { for ($y = 0; $y -lt $s[1]; $y++) { $m.q.Enqueue("get MIXER:Current/$k $n $y") } } } }
    default { return }
  }
  $m.views[$view] = [DateTime]::UtcNow
}
# Sends what is waiting a little at a time, so the mixer is never flooded.
function Send-MixerQueue([bool]$meters) {
  $m = $script:Mix; $sb = New-Object Text.StringBuilder
  if ($meters -and ([DateTime]::UtcNow - $m.mtrAt).TotalSeconds -gt 7) {
    foreach ($k in 'InCh/PreHPF', 'StInCh/PreEQ', 'FxRtnCh/PostOn', 'Mix/PostOn', 'Mtrx/PostOn', 'St/PostOn', 'Mono/PostOn') { [void]$sb.Append("mtrstart MIXER:Current/$k 200`n") }
    $m.mtrAt = [DateTime]::UtcNow
  }
  for ($i = 0; $i -lt 70 -and $m.q.Count; $i++) { [void]$sb.Append($m.q.Dequeue() + "`n") }
  if ($sb.Length) { Send-Mixer $sb.ToString() }
}
function Get-MixerBoard($q) {
  if (-not $script:MixerHost) { return '{"set":false}' }
  try {
    Connect-Mixer; Read-Mixer; Update-MixerClock
    $m = $script:Mix; if ($q['fresh'] -eq '1') { $m.views = @{} }; if ($m.q.Count -eq 0 -and ([DateTime]::UtcNow - $m.heard).TotalSeconds -gt 4) { $m.q.Enqueue('get MIXER:Current/St/Fader/On 0 0') }
    if (([DateTime]::UtcNow - $m.heard).TotalSeconds -gt 12) { throw 'silent' }
    foreach ($v in ([string]$q['view']).Split(',') | Select-Object -First 4) { if ($v) { Request-View $v } }
    Send-MixerQueue ($q['m'] -eq '1')
  } catch {
    Close-Mixer; if ([DateTime]::UtcNow -ge $script:MixDownUntil) { $script:MixDownUntil = [DateTime]::UtcNow.AddSeconds(3) }
    throw (Get-MixerFail)
  }
  $since = 0; if ([string]$q['gen'] -ceq $m.gen) { [void][int]::TryParse([string]$q['since'], [ref]$since) }
  $sb = New-Object Text.StringBuilder; [void]$sb.Append("{`"set`":true,`"gen`":`"$($m.gen)`",`"ver`":$($m.ver),`"wait`":$($m.q.Count),`"v`":{"); $c = ''
  foreach ($k in @($m.at.Keys)) { if ($m.at[$k] -gt $since) { $v = $m.v[$k]; if ($v -isnot [int]) { $v = ConvertTo-Json ([string]$v) -Compress }; [void]$sb.Append("$c`"$k`":$v"); $c = ',' } }
  [void]$sb.Append('},"mtr":{'); $c = ''
  foreach ($k in $m.mtr.Keys) { if ($m.mtr[$k] -match '^[0-9A-Fa-f ]+$' -and $k -match '^MIXER:Current/(\w+)/') { [void]$sb.Append("$c`"$($Matches[1])`":`"$($m.mtr[$k])`""); $c = ',' } }
  return $sb.Append('}}').ToString()
}
function Set-MixerValue($b) {
  $p = [string]$b.p; $s = $null; foreach ($k in $MixSpec.Keys) { if ($k -ceq $p) { $s = $MixSpec[$k] } }
  if (-not $s) { throw 'The mixer has no such control.' }
  if ("$($b.x)" -notmatch '^\d{1,2}$' -or "$($b.y)" -notmatch '^\d{1,2}$' -or [int]$b.x -ge $s[0] -or [int]$b.y -ge $s[1]) { throw 'There is no such mixer channel.' }
  $x = [int]$b.x; $y = [int]$b.y; $v = $null
  switch ($s[2]) {
    'level' { if ("$($b.v)" -notmatch '^-?\d{1,5}$') { throw 'That is not a level.' }; $v = [Math]::Min(1000, [int]$b.v); if ($v -lt -13800) { $v = -32768 } }
    'on'    { $v = $(if ("$($b.v)" -eq '1') { 1 } else { 0 }) }
    'pan'   { if ("$($b.v)" -notmatch '^-?\d{1,2}$') { throw 'That is not a pan setting.' }; $v = [Math]::Max(-63, [Math]::Min(63, [int]$b.v)) }
    'color' { if ($MixColors -cnotcontains [string]$b.v) { throw 'The mixer has no such color.' }; $v = [string]$b.v }
    'name'  { $v = ([string]$b.v -replace '[\x00-\x1f"\\]', ' ').Trim(); if ($v.Length -gt 16) { $v = $v.Substring(0, 16) } }
  }
  # Stereo inputs, effects, the main speakers and AUX 9 to 20 are left and right pairs.
  $kind = $p.Split('/')[0]; $xs = @($x); $ys = @($y)
  if ('StInCh', 'FxRtnCh', 'St' -ccontains $kind -or ($kind -ceq 'Mix' -and $x -ge 8)) { if ($s[2] -eq 'pan' -and $p -notmatch 'Out/Balance') { throw 'Stereo channels have no pan here.' }; $x -= $x % 2; $xs = @($x, ($x + 1)) }
  if ($p -match '/ToMix/' -and $y -ge 8) { $y -= $y % 2; $ys = @($y, ($y + 1)) }
  if (-not $script:MixerHost) { throw 'Connect the mixer first.' }
  Connect-Mixer
  $sb = New-Object Text.StringBuilder; $t = $v; if ($v -is [string]) { $t = "`"$v`"" }
  foreach ($a in $xs) { foreach ($c in $ys) { [void]$sb.Append("set MIXER:Current/$p $a $c $t`n") } }
  try { Send-Mixer $sb.ToString() } catch { Close-Mixer; throw 'The mixer connection dropped. Check the mixer, then try again.' }
  foreach ($a in $xs) { foreach ($c in $ys) { Set-MixerCache "$p|$a|$c" $v } }
  $o = $null; if ($kind -ceq 'InCh') { $o = $script:Mix.ch[$x] } elseif ($script:Mix.out.ContainsKey("$kind/$x")) { $o = $script:Mix.out["$kind/$x"] }
  if ($o) { if ($p -match '/Fader/On$') { $o.on = ($v -eq 1) } elseif ($p -match '/Fader/Level$') { $o.level = $v } elseif ($p -match '/Label/Name$') { $o.name = $v } }
}
# ---------- Safe copy ----------
# How everything is set when it works: the vMix preset and settings, the mixer and this dashboard.
# Kept in the Backups folder, so it can be put back if someone changes the computer.
$SafeDir = Join-Path $Root 'Backups'
function Get-KeptFiles { return $PlanFile, $MixFile, $ScreenFile, $AppsFile, $DisplayFile, $SungFile, $ScriptFile }
$KeptDirs = @{ Signs = (Join-Path $Root 'Signs'); Pamphlets = (Join-Path $Root 'Pamphlets') } # the pamphlets, schedules, signs and their pictures
function Get-Kept([string]$dir) { if (Test-Path -LiteralPath $dir) { Get-ChildItem -LiteralPath $dir -File | Where-Object { '.json', '.jpg' -contains $_.Extension.ToLower() } } }
function Test-Quiet {
  $x = ''; try { $x = Invoke-Vmix '' $false } catch { }
  if (-not $x -and '127.0.0.1', 'localhost' -contains $script:VmixHost -and (Test-VmixOpen)) { throw 'vMix is open but not answering, so it could be live. Close vMix, or turn on its Web Controller, then try again.' }
  if ($x -match '<streaming[^>]*>\s*True') { throw 'You are live. End the stream first.' }
  if ($x -match '<recording[^>]*>\s*True') { throw 'vMix is recording. Stop the recording first.' }
  return $x
}
function Get-SafePath([string]$id) {
  if ($id -notmatch '^\d{4}-\d\d-\d\d \d{6}$') { throw 'That copy was not found.' }
  $d = Join-Path $SafeDir $id; if (-not (Test-Path -LiteralPath (Join-Path $d 'about.json'))) { throw 'That copy was not found.' }
  return $d
}
function Get-VmixConfigs {
  $b = $env:LOCALAPPDATA; if (-not $b -or -not (Test-Path -LiteralPath $b)) { return @() }
  return @(Get-ChildItem -LiteralPath $b -Directory -Filter 'StudioCoast*' -ErrorAction SilentlyContinue | ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -Recurse -File -Filter 'user.config' -ErrorAction SilentlyContinue })
}
function Get-SafeList {
  $l = @(); if (Test-Path -LiteralPath $SafeDir) { foreach ($d in @(Get-ChildItem -LiteralPath $SafeDir -Directory | Sort-Object Name -Descending)) { $f = Join-Path $d.FullName 'about.json'; if (Test-Path -LiteralPath $f) { try { $l += [IO.File]::ReadAllText($f, $Utf8) | ConvertFrom-Json } catch { } } } }
  return @{ list = @($l); mixer = [bool]$script:MixerHost }
}
function Save-Safe($b) {
  if ($b.auto -eq $true) { $last = @((Get-SafeList).list | Where-Object { $_.auto })[0]; if ($last -and ([DateTime]::UtcNow - ([DateTime]$last.at).ToUniversalTime()).TotalDays -lt 6) { return @{ id = '' } } }
  $id = (Get-Date).ToString('yyyy-MM-dd HHmmss'); $d = Join-Path $SafeDir $id; [void](New-Item -ItemType Directory -Path $d -Force)
  try { return (Write-Safe $b $id $d) } catch { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue; Write-Log "Safe copy: $($_.Exception.Message)"; throw 'The safe copy could not be finished. Check that the disk is not full, then try again.' }
}
function Write-Safe($b, [string]$id, [string]$d) {
  $a = @{ id = $id; at = (Get-Date).ToString('o'); preset = ''; config = 0; mixer = 0; dash = $false; auto = ($b.auto -eq $true); notes = @() }
  if (-not $a.auto -and -not $script:DispWas) { try { Save-Display } catch { $a.notes += 'The Windows display settings could not be read, so they were not copied.' } } # an automatic copy never replaces the ones that were saved
  foreach ($f in Get-KeptFiles) { if (Test-Path -LiteralPath $f) { Copy-Item -LiteralPath $f -Destination $d; $a.dash = $true } }
  foreach ($k in $KeptDirs.Keys) { foreach ($f in @(Get-Kept $KeptDirs[$k])) { $to = Join-Path $d $k; if (-not (Test-Path -LiteralPath $to)) { [void](New-Item -ItemType Directory -Path $to) }; Copy-Item -LiteralPath $f.FullName -Destination $to; $a.dash = $true } }
  $x = ''; try { $x = Invoke-Vmix '' $false } catch { }
  if ($x) {
    $p = ''; try { $p = [string]([xml]$x).vmix.preset } catch { }
    if ($p -match '\.vmix(zip)?$' -and (Test-Path -LiteralPath $p -PathType Leaf)) {
      if ((Get-Item -LiteralPath $p).Length -gt 300MB) { $a.notes += 'The vMix preset is very large, so it was not copied.' } else { Copy-Item -LiteralPath $p -Destination (Join-Path $d ('preset' + [IO.Path]::GetExtension($p))); $a.preset = $p }
    } else { $a.notes += 'The vMix preset has not been saved to a file. In vMix, press Save, then make the copy again.' }
  } else { $a.notes += 'vMix was not open, so its preset was not copied.' }
  $n = 0; $map = @(); foreach ($c in Get-VmixConfigs) { Copy-Item -LiteralPath $c.FullName -Destination (Join-Path $d "vmix-$n.config"); $map += $c.FullName.Substring($env:LOCALAPPDATA.Length).TrimStart('\', '/'); $n++ }
  $a.config = $n; $a.paths = @($map); if (-not $n) { $a.notes += 'vMix settings were not found on this PC.' }
  if ($b.mixer -eq $true -and $script:Mix) {
    $v = @{}; foreach ($k in @($script:Mix.v.Keys)) { if ($MixSpec.ContainsKey($k.Split('|')[0])) { $v[$k] = $script:Mix.v[$k] } }
    if ($v.Count -gt 200) { [IO.File]::WriteAllText((Join-Path $d 'mixer-values.json'), (ConvertTo-Json $v -Compress), $Utf8); $a.mixer = $v.Count; if ($b.asked -and $v.Count -lt [int]$b.asked * .95) { $a.notes += "The mixer answered $($v.Count) of $([int]$b.asked) settings, so make the copy again." } } else { $a.notes += 'The mixer did not answer, so it was not copied.' }
  } else { $a.notes += 'The mixer was not connected, so it was not copied.' }
  [IO.File]::WriteAllText((Join-Path $d 'about.json'), (ConvertTo-Json $a -Depth 4), $Utf8)
  # The ten newest made by hand and the four newest automatic ones are kept, so neither pushes out the other.
  $all = @((Get-SafeList).list); foreach ($o in @($all | Where-Object { -not $_.auto } | Select-Object -Skip 10) + @($all | Where-Object { $_.auto } | Select-Object -Skip 4)) { if ([string]$o.id -match '^\d{4}-\d\d-\d\d \d{6}$') { Remove-Item -LiteralPath (Join-Path $SafeDir ([string]$o.id)) -Recurse -Force } }
  return $a
}
function Restore-Safe($b) {
  $d = Get-SafePath ([string]$b.id); $a = [IO.File]::ReadAllText((Join-Path $d 'about.json'), $Utf8) | ConvertFrom-Json; $x = ''; if ([string]$b.part -eq 'config' -and (Test-VmixOpen)) { throw 'Close vMix first, then try again.' }; $x = Test-Quiet
  switch ([string]$b.part) {
    'preset' {
      $p = [string]$a.preset; $f = @(Get-ChildItem -LiteralPath $d -File -Filter 'preset.*')[0]
      if (-not $f -or $p -notmatch '\.vmix(zip)?$') { throw 'There is no vMix preset in that copy.' }
      if (-not $x) { throw 'Open vMix first, then try again.' }
      $dir = Split-Path -Parent $p; if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
      if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination (Join-Path $d ('replaced' + [IO.Path]::GetExtension($p))) -Force } # what was there, just in case
      Copy-Item -LiteralPath $f.FullName -Destination $p -Force
      [void](Invoke-Vmix ('?Function=OpenPreset&Value=' + [Uri]::EscapeDataString($p)) $false)
      return 'vMix is opening the saved preset. Give it a minute, then look at every camera.'
    }
    'config' {
      if (-not [int]$a.config) { throw 'There are no vMix settings in that copy.' }
      if ($x) { throw 'Close vMix first, then try again.' }
      $n = 0; foreach ($r in @($a.paths)) {
        if ([string]$r -notmatch '^StudioCoast[^:]*[\\/]user\.config$' -or [string]$r -match '\.\.') { continue }
        $to = Join-Path $env:LOCALAPPDATA ([string]$r); $td = Split-Path -Parent $to; if (-not (Test-Path -LiteralPath $td)) { [void](New-Item -ItemType Directory -Path $td -Force) }
        if (Test-Path -LiteralPath $to) { Copy-Item -LiteralPath $to -Destination (Join-Path $d "replaced-$n.config") -Force }
        Copy-Item -LiteralPath (Join-Path $d "vmix-$n.config") -Destination $to -Force; $n++
      }
      return 'The vMix settings are back. Open vMix now.'
    }
    'mixer' {
      $f = Join-Path $d 'mixer-values.json'; if (-not (Test-Path -LiteralPath $f)) { throw 'The mixer is not in that copy.' }
      if (-not $script:MixerHost) { throw 'Connect the mixer first.' }; Connect-Mixer
      $m = $script:Mix; $n = 0
      foreach ($q in ([IO.File]::ReadAllText($f, $Utf8) | ConvertFrom-Json).PSObject.Properties) {
        $k = $q.Name.Split('|'); $s = $MixSpec[$k[0]]; if (-not $s -or $k.Count -ne 3 -or "$($k[1])$($k[2])" -notmatch '^\d+$') { continue }
        $v = $q.Value; if ($m.v.ContainsKey($q.Name) -and [string]$m.v[$q.Name] -ceq [string]$v) { continue }
        if ('name', 'color' -contains $s[2]) { $v = '"' + ([string]$v -replace '[\x00-\x1f"\\]', ' ') + '"' } else { $v = [int]$v }
        $m.q.Enqueue("set MIXER:Current/$($k[0]) $([int]$k[1]) $([int]$k[2]) $v"); $n++
      }
      $m.views = @{}; return "$n"
    }
    'dash' {
      if (-not $a.dash) { throw 'Edify is not in that copy.' }
      Test-CanReset # another window would save over it
      $put = @(); foreach ($f in Get-KeptFiles) { if ($SungFile, $ScriptFile -contains $f -and (Test-Whole $f)) { continue } # an old copy never takes songs off the history, or replaces a newer script
        $put += , @((Join-Path $d (Split-Path -Leaf $f)), $f) }
      # A pamphlet, schedule or picture made since then is never replaced. Only the ones that are gone come back.
      foreach ($k in $KeptDirs.Keys) { foreach ($s in @(Get-Kept (Join-Path $d $k))) { $f = Join-Path $KeptDirs[$k] $s.Name; if ('signs.json', 'People.json' -contains $s.Name -or -not (Test-Path -LiteralPath $f)) { $put += , @($s.FullName, $f) } } }
      $put = @($put | Where-Object { Test-Path -LiteralPath $_[0] })
      foreach ($q in $put) { if ($q[0] -like '*.json' -and -not (Test-Whole $q[0])) { throw 'That copy is damaged, so nothing was changed. Choose another one.' } }
      $was = Join-Path $d 'replaced'; if (-not (Test-Path -LiteralPath $was)) { [void](New-Item -ItemType Directory -Path $was) } # what was there, just in case
      foreach ($q in $put) {
        if (Test-Path -LiteralPath $q[1]) { Copy-Item -LiteralPath $q[1] -Destination $was -Force }
        $to = Split-Path -Parent $q[1]; if (-not (Test-Path -LiteralPath $to)) { [void](New-Item -ItemType Directory -Path $to) }; Copy-Item -LiteralPath $q[0] -Destination $q[1] -Force
      }
      $script:MixSet = $null; $script:Scr.stamp = ''; Read-ScreenSet; Use-NewPlan
      return 'Edify is back to the way it was.'
    }
  }
  throw 'Choose what to put back.'
}

# Several mics at once, sent together.
function Set-MixerMics($b) {
  $on = @(@($b.on) | Where-Object { $null -ne $_ } | ForEach-Object { Test-MixerNumber $_ }); $off = @(@($b.off) | Where-Object { $null -ne $_ } | ForEach-Object { Test-MixerNumber $_ } | Where-Object { $on -notcontains $_ })
  if (-not $script:MixerHost) { throw 'Connect the mixer first.' }
  Connect-Mixer
  $sb = New-Object Text.StringBuilder
  foreach ($n in $on) { [void]$sb.Append("set MIXER:Current/InCh/Fader/On $n 0 1`n") }
  foreach ($n in $off) { [void]$sb.Append("set MIXER:Current/InCh/Fader/On $n 0 0`n") }
  if ($sb.Length) { try { Send-Mixer $sb.ToString() } catch { Close-Mixer; throw 'The mixer connection dropped. Check the mixer, then try again.' } }
  foreach ($n in $on) { if ($script:Mix.ch[$n]) { $script:Mix.ch[$n].on = $true } }
  foreach ($n in $off) { if ($script:Mix.ch[$n]) { $script:Mix.ch[$n].on = $false } }
}

function Close-Mixer { if ($script:Mix) { try { $script:Mix.tcp.Close() } catch { } }; $script:Mix = $null }

function Send-Mixer([string]$text) {
  $bytes = [Text.Encoding]::UTF8.GetBytes($text)
  $script:Mix.stream.Write($bytes, 0, $bytes.Length)
}

$AllOuts = @('St 0', 'St 1', 'Mono 0') + @(0..19 | ForEach-Object { "Mix $_" }) + @(0..3 | ForEach-Object { "Mtrx $_" })
function Request-Mixer([bool]$names) {
  $sb = New-Object Text.StringBuilder
  $outs = $AllOuts
  if (-not $names) { $outs = @(); foreach ($r in $script:Rooms.Values) { if ($r.out) { $outs += $r.out.Replace('/', ' ') } } }
  foreach ($o in $outs) {
    $k, $n = $o.Split(' ')
    [void]$sb.Append("get MIXER:Current/$k/Fader/On $n 0`nget MIXER:Current/$k/Fader/Level $n 0`n")
    if ($names) { [void]$sb.Append("get MIXER:Current/$k/Label/Name $n 0`n") }
  }
  for ($i = 0; $i -lt $MixerChannels; $i++) {
    [void]$sb.Append("get MIXER:Current/InCh/Fader/On $i 0`nget MIXER:Current/InCh/Fader/Level $i 0`n")
    if ($names) { [void]$sb.Append("get MIXER:Current/InCh/Label/Name $i 0`n") }
  }
  Send-Mixer $sb.ToString()
  $script:Mix.asked = [DateTime]::UtcNow
}

function Connect-Mixer {
  if ($script:Mix) { return }
  $msg = $(if ($script:MixMsgFor -eq $script:MixerHost) { $script:MixMsg } else { Get-MixerFail }); $script:MixMsg = $msg; $script:MixMsgFor = $script:MixerHost
  if ([DateTime]::UtcNow -lt $script:MixDownUntil) { throw $msg }
  # The try carries on by itself between looks, so a mixer that is off never holds up the slides.
  $try = $script:MixTry; $ok = $false
  if ($try -and $try.to -ne $script:MixerHost) { try { $try.tcp.Close() } catch { }; $try = $null }
  if (-not $try) { $tcp = New-Object Net.Sockets.TcpClient; $try = @{ to = $script:MixerHost; tcp = $tcp; at = [DateTime]::UtcNow; task = $null }; try { $try.task = $tcp.ConnectAsync($script:MixerHost, 49280) } catch { } }
  try { $ok = $try.task.Wait(200) -and $try.tcp.Connected } catch { }
  $script:MixTry = $null; $tcp = $try.tcp
  if (-not $ok) {
    if ($try.task -and -not $try.task.IsCompleted -and ([DateTime]::UtcNow - $try.at).TotalSeconds -lt 3) { $script:MixTry = $try } else { try { $tcp.Close() } catch { }; $script:MixDownUntil = [DateTime]::UtcNow.AddSeconds(8) }
    throw $msg
  }
  $tcp.NoDelay = $true; $tcp.SendTimeout = 800
  $ch = @{}
  $script:Mix = @{ tcp = $tcp; stream = $tcp.GetStream(); buf = ''; heard = [DateTime]::UtcNow; asked = [DateTime]::MinValue; count = 0; ch = $ch; out = @{}; v = @{}; at = @{}; ver = 1; gen = (New-Code).Substring(0, 8); q = (New-Object Collections.Generic.Queue[string]); views = @{}; mtr = @{}; mtrAt = [DateTime]::MinValue; polled = [DateTime]::UtcNow; again = [DateTime]::MaxValue }
  Request-Mixer $true
}

function Read-Mixer {
  $m = $script:Mix
  $tmp = New-Object byte[] 16384
  $data = New-Object IO.MemoryStream
  while ($m.stream.DataAvailable) {
    $n = $m.stream.Read($tmp, 0, $tmp.Length)
    if ($n -le 0) { break }
    $data.Write($tmp, 0, $n)
  }
  if ($data.Length -eq 0) { return }
  $m.heard = [DateTime]::UtcNow
  $m.buf += [Text.Encoding]::UTF8.GetString($data.ToArray())
  if ($m.buf.Length -gt 1000000) { throw 'Too much data from the mixer.' }
  $lines = $m.buf.Split("`n")
  $m.buf = $lines[$lines.Length - 1]
  for ($i = 0; $i -lt $lines.Length - 1; $i++) {
    $l = $lines[$i]
    if ($l.StartsWith('NOTIFY mtr ')) { $f = $l.Trim().Split([char[]]' ', 5); if ($f.Count -eq 5) { $m.mtr[$f[2]] = $f[4] }; continue }
    if ($l -match '^(?:OK|OKm|NOTIFY) (?:get|set) MIXER:Current/(\w+)/(\S+) (\d+) (\d+) (?:"([^"]*)"|(-?\d+))') {
      $kind = $Matches[1]; $what = $Matches[2]; $n = [int]$Matches[3]; $text = [string]$Matches[5]; $num = $Matches[6]
      if ($null -ne $num) { Set-MixerCache "$kind/$what|$n|$($Matches[4])" ([int]$num) } else { Set-MixerCache "$kind/$what|$n|$($Matches[4])" $text }
      if ('Fader/On', 'Fader/Level', 'Label/Name' -notcontains $what -or 'InCh', 'St', 'Mono', 'Mix', 'Mtrx' -notcontains $kind) { continue }
      if ($kind -ne 'InCh') {
        $id = "$kind/$n"
        if (-not $m.out.ContainsKey($id)) { $m.out[$id] = @{ id = $id; name = ''; on = $null; level = $null } }
        if ($what -eq 'Label/Name') { $m.out[$id].name = $text } elseif ($what -eq 'Fader/On') { $m.out[$id].on = ($num -eq '1') } else { $m.out[$id].level = [int]$num }
        continue
      }
      if (-not $m.ch.ContainsKey($n)) { $m.ch[$n] = @{ n = $n; name = ''; on = $null; level = $null } }
      if ($what -eq 'Label/Name') { $m.ch[$n].name = $text }
      elseif ($what -eq 'Fader/On') { $m.ch[$n].on = ($num -eq '1') }
      else { $m.ch[$n].level = [int]$num }
    }
    elseif ($l -match '^(OK|NOTIFY) ssrecall_ex ') { # a scene picked on the TF1 itself changes everything, so it is all read again
      $m.again = [DateTime]::UtcNow.AddSeconds(1); $m.views = @{}; $m.asked = [DateTime]::MinValue; $m.count = 4
    }
  }
}

# Nobody may have looked at the mixer for a while, so its silence until now means nothing. After a
# scene, everything is read once more when the mixer has had time to finish changing.
function Update-MixerClock {
  $m = $script:Mix; $now = [DateTime]::UtcNow
  if (($now - $m.polled).TotalSeconds -gt 6) { $m.heard = $now; $m.asked = [DateTime]::MinValue; $m.views = @{}; $m.q.Enqueue('get MIXER:Current/St/Fader/On 0 0') }
  if ($now -gt $m.again) { $m.again = [DateTime]::MaxValue; $m.views = @{}; $m.asked = [DateTime]::MinValue; $m.count = 4 }
  $m.polled = $now
}
function Get-MixerState {
  if (-not $script:MixerHost) { return @{ set = $false; ch = @() } }
  try {
    Connect-Mixer
    Read-Mixer
    Update-MixerClock
    $now = [DateTime]::UtcNow
    if (($now - $script:Mix.heard).TotalSeconds -gt 12) { throw 'silent' }
    # The mixer reports changes itself; asking again catches anything missed.
    if (($now - $script:Mix.asked).TotalSeconds -gt 4) { $script:Mix.count++; Request-Mixer ($script:Mix.count % 5 -eq 0) }
  } catch {
    Close-Mixer
    if ([DateTime]::UtcNow -ge $script:MixDownUntil) { $script:MixDownUntil = [DateTime]::UtcNow.AddSeconds(3) }
    throw (Get-MixerFail)
  }
  $own = Get-MixSet
  $list = @($script:Mix.ch.Values | Where-Object { $null -ne $_.on } | Sort-Object { $_.n } | ForEach-Object {
    $k = "$($_.n)"; $name = Get-PlainMic $_.name; if ($own.names[$k]) { $name = $own.names[$k] }
    @{ n = $_.n; name = $name; board = $_.name; on = $_.on; level = $_.level; normal = $own.normal[$k]; max = (Get-RoomLimit @{ normal = $own.normal[$k] }) } })
  return @{ set = $true; ch = $list; rooms = @(Get-RoomState); outs = @($script:Mix.out.Values | Where-Object { $null -ne $_.level } | ForEach-Object { @{ id = $_.id; name = $_.name } }) }
}

function Set-MixerChannel($b) {
  $n = Test-MixerNumber $b.n
  $on = 0; if ($b.on -eq $true) { $on = 1 }
  if (-not $script:MixerHost) { throw 'Connect the mixer first.' }
  Connect-Mixer
  try { Send-Mixer "set MIXER:Current/InCh/Fader/On $n 0 $on`nget MIXER:Current/InCh/Fader/On $n 0`n" }
  catch { Close-Mixer; throw 'The mixer connection dropped. Check the mixer, then try again.' }
}

# ---------- Room volume ----------
# Moves one mixer output for each room, in small steps. The auditorium is the main stereo
# output unless Settings says otherwise. Levels are in hundredths of a dB, as the TF uses.
function Get-OutParts([string]$id) { # the main output, and AUX 9 to 20, are left and right pairs
  $k, $n = $id.Split('/'); $n = [int]$n
  if ($k -eq 'St' -or ($k -eq 'Mix' -and $n -ge 8)) { $n = $n - ($n % 2); return @("$k $n", "$k $($n + 1)") }
  return @("$k $n")
}
function Get-RoomLimit($room) { # never more than 6 dB over normal, or 0 dB when no normal is saved
  $max = 0; if ($null -ne $room.normal) { $max = [Math]::Min(1000, $room.normal + 600) }
  return $max
}
# The page shows the volume out of 10, by where the fader sits on the mixer: 0 dB is 7 and the
# top is 10. Each press is half a number, and 0 is silent. The same list is in the pages.
$Dial = @(@(-6000, 0), @(-4000, 1.5), @(-3000, 2.5), @(-2000, 3.5), @(-1000, 5), @(-500, 6), @(0, 7), @(500, 8.5), @(1000, 10))
function Get-Between([double]$x, [int]$f, [int]$t) {
  $i = 1; while ($i -lt 8 -and $x -gt $Dial[$i][$f]) { $i++ }; $a = $Dial[$i - 1]; $b = $Dial[$i]
  return [double]$a[$t] + ($x - $a[$f]) / ($b[$f] - $a[$f]) * ($b[$t] - $a[$t])
}
function Get-RoomStep([int]$now, [int]$max, [string]$do) {
  $n = 0; if ($now -ge 1000) { $n = 10 } elseif ($now -gt -6000) { $n = [Math]::Max(.5, [Math]::Floor((Get-Between $now 0 1) * 2 + .5) / 2) }
  if ($do -eq 'up') { $n += .5 } else { $n -= .5 }
  if ($n -le 0) { return -6000 }; $l = 1000; if ($n -lt 10) { $l = [int][Math]::Floor((Get-Between $n 1 0) / 10 + .5) * 10 }
  if ($do -eq 'up') { return [Math]::Min($max, $l) }; return $l
}
function Get-RoomState {
  $list = @()
  foreach ($k in 'aud', 'hall', 'stream') {
    $r = $script:Rooms[$k]; if (-not $r.out) { continue }
    $o = $script:Mix.out[$r.out]; if (-not $o -or $null -eq $o.on -or $null -eq $o.level) { continue }
    $list += @{ id = $k; out = $r.out; on = $o.on; level = $o.level; normal = $r.normal; max = (Get-RoomLimit $r) }
  }
  return $list
}
function Set-Room($b) {
  $k = [string]$b.room; $do = [string]$b.do
  if ('aud', 'hall', 'stream' -notcontains $k) { throw 'There is no such room.' }
  $r = $script:Rooms[$k]; if (-not $script:MixerHost -or -not $r.out) { throw 'Choose the mixer output for this room in Settings.' }
  Connect-Mixer
  $o = $script:Mix.out[$r.out]
  if (-not $o -or $null -eq $o.level) { throw 'Still reading the mixer. Try again in a moment.' }
  $what = 'Level'; $val = 0; $now = [int]$o.level; $max = Get-RoomLimit $r
  switch ($do) {
    'on'  { $what = 'On'; $val = 1 }
    'off' { $what = 'On'; $val = 0 }
    'up'  { if ($now -ge $max) { throw 'That is as loud as it goes from here. Use the mixer to go higher.' }
            $val = Get-RoomStep $now $max 'up' }
    'down' { if ($now -le -6000) { return }; $val = Get-RoomStep $now $max 'down' }
    'normal' { if ($null -eq $r.normal) { throw 'Save the normal level in Settings first.' }; $val = [int]$r.normal }
    default { throw 'Unknown volume button.' }
  }
  $sb = New-Object Text.StringBuilder
  foreach ($p in Get-OutParts $r.out) { $k2, $n = $p.Split(' '); [void]$sb.Append("set MIXER:Current/$k2/Fader/$what $n 0 $val`n") }
  try { Send-Mixer $sb.ToString() } catch { Close-Mixer; throw 'The mixer connection dropped. Check the mixer, then try again.' }
  if ($what -eq 'On') { $o.on = ($val -eq 1) } else { $o.level = $val } # so quick presses add up
}

# ---------- Pre-service check ----------
function Get-Precheck {
  $r = @{ net = 'no'; disks = @(); battery = $false; restart = $false; screens = (Get-ScreenCount) }
  if (Test-Port 'a.rtmp.youtube.com' 1935 2000) { $r.net = 'ok' } elseif (Test-Port 'www.youtube.com' 443 2000) { $r.net = 'blocked' }
  foreach ($d in [IO.DriveInfo]::GetDrives()) {
    try { if ([string]$d.DriveType -eq 'Fixed' -and $d.IsReady -and $d.TotalSize -gt 30GB) { $r.disks += @{ name = $d.Name.TrimEnd('\'); free = [int][Math]::Floor($d.AvailableFreeSpace / 1GB) } } } catch { }
  }
  try { Add-Type -AssemblyName System.Windows.Forms; $r.battery = ([string][System.Windows.Forms.SystemInformation]::PowerStatus.PowerLineStatus -eq 'Offline') } catch { }
  try { $r.restart = [bool](Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') } catch { }
  return $r
}

# ---------- Pamphlets ----------
# One file for each Sunday, in the Pamphlets folder. The date is the only thing used for the name.
$PamDir = Join-Path $Root 'Pamphlets'
function Get-PamFile([string]$date) {
  $d = [DateTime]::MinValue
  if ($date -notmatch '^\d{4}-\d{2}-\d{2}$' -or -not [DateTime]::TryParseExact($date, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$d)) { throw 'That is not a date.' }
  return (Join-Path $PamDir "$date.json")
}
function Get-Pamphlets {
  if (-not (Test-Path -LiteralPath $PamDir)) { return @() }
  return @(Get-ChildItem -LiteralPath $PamDir -Filter '*.json' -File | Where-Object { $_.BaseName -match '^\d{4}-\d{2}-\d{2}$' } | Sort-Object BaseName -Descending | ForEach-Object { $_.BaseName })
}
# The finished ones say so in their file. One from before that was kept counts once its day has passed.
function Get-DoneDocs($list, [string]$head, [string]$now) {
  $n = 0; foreach ($d in $list) { if (++$n -gt 80) { if ($d -lt $now) { $d }; continue }; try { $t = [IO.File]::ReadAllText((Join-Path $PamDir "$head$d.json"), $Utf8); if ($t -match '"done":\s*(true|false)') { if ($Matches[1] -eq 'true') { $d } } elseif ($d -lt $now) { $d } } catch { } }
}
function Save-Pamphlet([string]$raw) {
  $f = Get-PamFile ([string](Read-Object $raw 'date').date)
  if (-not (Test-Path -LiteralPath $PamDir)) { [void](New-Item -ItemType Directory -Path $PamDir) }
  Write-Whole $f $raw
}

# The monthly duties schedule: one file for each month, kept beside the pamphlets.
function Get-DutyFile([string]$month) {
  if ($month -notmatch '^\d{4}-(0[1-9]|1[0-2])$') { throw 'That is not a month.' }
  return (Join-Path $PamDir "Schedule $month.json")
}
function Get-Duties {
  if (-not (Test-Path -LiteralPath $PamDir)) { return @() }
  return @(Get-ChildItem -LiteralPath $PamDir -Filter 'Schedule *.json' -File | Where-Object { $_.BaseName -match '^Schedule \d{4}-\d{2}$' } | Sort-Object BaseName -Descending | ForEach-Object { $_.BaseName.Substring(9) })
}
function Save-Duties([string]$raw) {
  $f = Get-DutyFile ([string](Read-Object $raw 'month').month)
  if (-not (Test-Path -LiteralPath $PamDir)) { [void](New-Item -ItemType Directory -Path $PamDir) }
  Write-Whole $f $raw
}

# Who does what: the jobs each man has said yes to, kept beside the schedules.
$PeopleFile = Join-Path $PamDir 'People.json'
function Save-People([string]$raw) {
  [void](Read-Object $raw 'people')
  if (-not (Test-Path -LiteralPath $PamDir)) { [void](New-Item -ItemType Directory -Path $PamDir) }
  Write-Whole $PeopleFile $raw
}

# ---------- Files ----------
function Get-FileLists {
  $slides = @(Get-ChildItem -LiteralPath $SlidesDir -File | Where-Object { $SlideExt -contains $_.Extension.ToLower() -and $_.Name -notlike '~$*' } |
    Sort-Object LastWriteTime -Descending | ForEach-Object { @{ name = $_.Name; date = $_.LastWriteTime.ToString('yyyy-MM-dd') } })
  $media = @(Get-ChildItem -LiteralPath $MediaDir -File | Where-Object { $MediaTypes.ContainsKey($_.Extension.ToLower()) } |
    Sort-Object Name | ForEach-Object { @{ name = $_.Name; type = $MediaTypes[$_.Extension.ToLower()] } })
  return @{ slides = $slides; media = $media }
}

# A PowerPoint chosen on the Set up page. Songs go in an Added folder inside the songs folder;
# sermons go in Slides. Nothing already there is ever replaced.
function Save-Upload($ctx) {
  $kind = [string]$ctx.Request.QueryString['kind']
  # Read from the raw address so names with accents or curly quotes come through intact.
  $name = ''; if ($ctx.Request.RawUrl -match '[?&]name=([^&]*)') { $name = [Uri]::UnescapeDataString($Matches[1]) }
  $name = [IO.Path]::GetFileName($name.Replace('\', '/'))
  foreach ($c in [IO.Path]::GetInvalidFileNameChars()) { $name = $name.Replace([string]$c, '') }
  $name = ($name -replace '[<>:"/\\|?*]', '').Trim()
  $ext = [IO.Path]::GetExtension($name).ToLower(); $stem = [IO.Path]::GetFileNameWithoutExtension($name).Trim(); if ($stem.Length -gt 120) { $stem = $stem.Substring(0, 120).Trim() }
  if ('.pptx', '.ppsx', '.ppt' -notcontains $ext -or -not $stem -or $name.StartsWith('~$')) { throw 'Choose a PowerPoint file.' }
  if ($ctx.Request.ContentLength64 -gt 300MB) { throw 'That file is too large.' }
  $dir = $SlidesDir
  if ($kind -eq 'song') { $dir = Join-Path $script:SongsDir 'Added' }
  if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
  $tmp = Join-Path $dir ([Guid]::NewGuid().ToString('N') + '.part')
  try {
    $out = [IO.File]::Create($tmp)
    try { Copy-Limited $ctx.Request.InputStream $out 300MB } finally { $out.Close() }
    $head = New-Object byte[] 4; $in = [IO.File]::OpenRead($tmp); try { [void]$in.Read($head, 0, 4) } finally { $in.Close() }
    $sig = '{0:X2}{1:X2}' -f $head[0], $head[1]
    if ($sig -ne '504B' -and $sig -ne 'D0CF') { throw 'That does not look like a PowerPoint file.' }
    $size = (Get-Item -LiteralPath $tmp).Length; $hash = (Get-FileHash -LiteralPath $tmp).Hash
    for ($i = 1; ; $i++) {
      $try = $stem + $ext; if ($i -gt 1) { $try = "$stem ($i)$ext" }
      $path = Join-Path $dir $try
      if (-not (Test-Path -LiteralPath $path)) { Move-Item -LiteralPath $tmp -Destination $path; break }
      # The same file chosen again is simply used again.
      if ((Get-Item -LiteralPath $path).Length -eq $size -and (Get-FileHash -LiteralPath $path).Hash -eq $hash) { break }
    }
  } finally { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force } }
  if ($kind -eq 'song') { Read-Songs; return @{ file = [string]($script:SongList | Where-Object { $_ -replace '\\', '/' -eq "Added/$try" } | Select-Object -First 1) } }
  return @{ file = $try }
}

# ---------- Sermons dropped off from the home screen ----------
# The minister adds the file and a few words before the service. Stream picks it up for that day.
$SermonFile = Join-Path $AppDir 'sermons.json'
function Get-Sermons {
  $o = @{ am = $null; pm = $null; wed = $null }
  try { if (Test-Path -LiteralPath $SermonFile) { $j = [IO.File]::ReadAllText($SermonFile, $Utf8) | ConvertFrom-Json; foreach ($k in 'am', 'pm', 'wed') { if ($j.$k -and [string]$j.$k.date -ge (Get-Date).ToString('yyyy-MM-dd')) { $o[$k] = $j.$k } } } } catch { }
  return $o
}
function Save-Sermon($b) {
  $k = [string]$b.kind; if ('am', 'pm', 'wed' -notcontains $k) { throw 'Choose which service it is for.' }
  $all = Get-Sermons
  if ($b.remove -eq $true) { $all[$k] = $null }
  else {
    if ([string]$b.date -notmatch '^\d{4}-\d{2}-\d{2}$') { throw 'That is not a date.' }
    $title = ([string]$b.title -replace '[\x00-\x1f]', ' ').Trim(); if (-not $title) { throw 'Type the sermon name.' }
    $file = Get-ChildItem -LiteralPath $SlidesDir -File | Where-Object { $_.Name -eq [string]$b.file -and $SlideExt -contains $_.Extension.ToLower() } | Select-Object -First 1
    if (-not $file) { throw 'Choose the sermon PowerPoint.' }
    $cut = { param($t, $n) $t = ([string]$t -replace '[\x00-\x1f]', ' ').Trim(); if ($t.Length -gt $n) { $t.Substring(0, $n) } else { $t } }
    $all[$k] = @{ date = [string]$b.date; path = $file.FullName; file = $file.Name; at = [Math]::Max(1, [Math]::Min(9999, [int]$b.at)); title = (& $cut $title 120); ref = (& $cut $b.ref 120); who = (& $cut $b.who 60); stamp = [Guid]::NewGuid().ToString('N') }
  }
  Write-Whole $SermonFile (ConvertTo-Json $all -Depth 4 -Compress)
  return Get-Sermons
}

function Add-Media($b) {
  if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost) { throw 'vMix is on another PC, so add this file from vMix itself.' }
  $file = Get-ChildItem -LiteralPath $MediaDir -File | Where-Object { $_.Name -eq [string]$b.name } | Select-Object -First 1
  if (-not $file -or -not $MediaTypes.ContainsKey($file.Extension.ToLower())) { throw 'That file is no longer in the Media folder.' }
  $value = $MediaTypes[$file.Extension.ToLower()] + '|' + $file.FullName
  [void](Invoke-Vmix ('?Function=AddInput&Value=' + [Uri]::EscapeDataString($value)) $false)
}

# ---------- Song cards ----------
# A picture with a song's number and title, for the stream. vMix gets one for this song and one for the next.
$CardDir = Join-Path $AppDir 'cards'
function Add-SongCard($ctx) {
  if ('127.0.0.1', 'localhost' -notcontains $script:VmixHost) { throw 'vMix is on another PC, so the song card could not be added.' }
  $n = [string]$ctx.Request.QueryString['name']; if ($n -notmatch '^Song card [A-Za-z0-9 ]{0,75}\.jpg$') { throw 'That is not a song card.' }
  $b = Read-Bytes $ctx; if ($b.Length -lt 100 -or $b[0] -ne 0xFF -or $b[1] -ne 0xD8) { throw 'The song card was not valid.' }
  if (-not (Test-Path -LiteralPath $CardDir)) { [void](New-Item -ItemType Directory -Path $CardDir) }
  $f = Join-Path $CardDir $n; try { [IO.File]::WriteAllBytes($f, $b) } catch { if (-not (Test-Path -LiteralPath $f)) { throw } } # vMix may still have it open
  if ((Invoke-Vmix '' $false) -match [regex]::Escape("title=`"$n`"")) { return }
  [void](Invoke-Vmix ('?Function=AddInput&Value=' + [Uri]::EscapeDataString("Image|$f")) $false)
}
function Clear-SongCards($keep) {
  $x = [xml](Invoke-Vmix '' $false); $on = @([string]$x.vmix.active, [string]$x.vmix.preview)
  foreach ($i in @($x.vmix.inputs.input)) { if ([string]$i.title -match '^Song card [A-Za-z0-9 ]*\.jpg$' -and @($keep) -notcontains [string]$i.title -and [string]$i.number -ne $on[0]) { [void](Invoke-Vmix ('?Function=RemoveInput&Input=' + [Uri]::EscapeDataString([string]$i.key)) $false); Remove-Item -LiteralPath (Join-Path $CardDir ([string]$i.title)) -Force -ErrorAction SilentlyContinue } }
}

# ---------- Weather ----------
# From the National Weather Service, for St. Marys. It is free and needs no account. Looked up in the background.
$script:Wx = [hashtable]::Synchronized(@{ url = 'https://api.weather.gov/points/39.3917,-81.2051'; raw = ''; at = [DateTime]::MinValue; tried = [DateTime]::MinValue; busy = $false; err = '' }); $script:WxRun = $null
$WxScript = @'
param($W)
function Get-Text([string]$url, [bool]$direct) {
  $r = [Net.HttpWebRequest][Net.WebRequest]::Create($url); $r.Timeout = 15000; $r.ReadWriteTimeout = 15000; $r.UserAgent = 'Service-Dashboard (blueridgecom.com)'; $r.Accept = 'application/geo+json'; if ($direct) { $r.Proxy = $null }
  $a = $r.GetResponse(); try { $s = New-Object IO.StreamReader($a.GetResponseStream(), [Text.Encoding]::UTF8); $t = $s.ReadToEnd(); if ($t.Length -gt 500000) { throw 'too big' }; return $t } finally { $a.Close() }
}
function Get-Any([string]$url) { try { return Get-Text $url $false } catch { return Get-Text $url $true } }
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  $f = [string]((Get-Any $W.url) | ConvertFrom-Json).properties.forecast; if (([Uri]$f).Host -ne ([Uri]$W.url).Host) { throw 'unclear' }
  $t = Get-Any $f; if (-not @(($t | ConvertFrom-Json).properties.periods).Count) { throw 'empty' }; $W.raw = $t; $W.at = [DateTime]::UtcNow; $W.err = ''
} catch { $W.err = $_.Exception.Message } finally { $W.busy = $false }
'@
function Get-Weather {
  $w = $script:Wx; $now = [DateTime]::UtcNow
  if (-not $w.busy -and ($now - $w.at).TotalMinutes -gt 20 -and ($now - $w.tried).TotalSeconds -gt 45) { $w.busy = $true; $w.tried = $now; if ($script:WxRun) { $script:WxRun.Dispose() }; $script:WxRun = [PowerShell]::Create(); [void]$script:WxRun.AddScript($WxScript).AddArgument($w); [void]$script:WxRun.BeginInvoke() }
  if ($w.raw -and ($now - $w.at).TotalHours -lt 8) { return $w.raw }; return 'null'
}

# ---------- Stream Deck ----------
# A button opens a private link; the open dashboard picks the command up and runs it.
$DeckKeyFile = Join-Path $AppDir 'deck-key.txt'
if (-not (Test-Path -LiteralPath $DeckKeyFile) -or (Get-Item -LiteralPath $DeckKeyFile).Length -lt 16) { [IO.File]::WriteAllText($DeckKeyFile, [Guid]::NewGuid().ToString('N'), $Utf8) }
$DeckKey = [IO.File]::ReadAllText($DeckKeyFile, $Utf8).Trim()
$script:DeckQueue = @()

function Add-DeckCommand($req) {
  if ($DeckKey.Length -lt 16 -or $req.QueryString['k'] -cne $DeckKey) { throw 'That Stream Deck link is out of date. Copy it again from Settings.' }
  $do = [string]$req.QueryString['do']
  if ($do -notmatch '^(next|slide|back|blank|live|hide|name|tech|look[1-8])$') { throw 'Unknown Stream Deck button.' }
  if ($script:DeckQueue.Count -lt 10) { $script:DeckQueue += @{ do = $do; at = [DateTime]::UtcNow } }
}
function Read-DeckQueue {
  # Anything older than three seconds is dropped, so a stale press never fires late.
  $now = [DateTime]::UtcNow
  $list = @($script:DeckQueue | Where-Object { ($now - $_.at).TotalSeconds -lt 3 } | ForEach-Object { $_.do })
  $script:DeckQueue = @()
  return @{ cmds = $list; key = $DeckKey }
}

# ---------- Home screen ----------
# Web links are kept in apps.json. An app made for this PC is a folder inside Apps that
# holds index.html and app.json, such as: { "name": "Attendance", "desc": "Weekly count" }
$AppsDir  = Join-Path $Root 'Apps'
$AppsFile = Join-Path $AppDir 'apps.json'
$FileTypes = @{ '.html'='text/html; charset=utf-8'; '.js'='text/javascript; charset=utf-8'; '.css'='text/css; charset=utf-8'; '.json'='application/json; charset=utf-8';
                '.png'='image/png'; '.jpg'='image/jpeg'; '.svg'='image/svg+xml'; '.woff2'='font/woff2' }

function Get-Apps {
  $links = @()
  if (Test-Path -LiteralPath $AppsFile) { try { $links = @(([IO.File]::ReadAllText($AppsFile, $Utf8) | ConvertFrom-Json).links | Where-Object { $_ }) } catch { } }
  $built = @()
  if (Test-Path -LiteralPath $AppsDir) {
    foreach ($d in Get-ChildItem -LiteralPath $AppsDir -Directory) {
      if ($d.Name -notmatch '^[A-Za-z0-9-]+$' -or -not (Test-Path -LiteralPath (Join-Path $d.FullName 'index.html'))) { continue }
      $info = $null
      try { $info = [IO.File]::ReadAllText((Join-Path $d.FullName 'app.json'), $Utf8) | ConvertFrom-Json } catch { }
      $name = $d.Name; if ($info.name) { $name = [string]$info.name }
      $built += @{ name = $name; desc = [string]$info.desc; url = '/apps/' + $d.Name + '/' }
    }
  }
  return @{ links = $links; built = $built }
}

function Save-Apps($b) {
  $clean = @()
  foreach ($a in @($b.links) | Where-Object { $_ } | Select-Object -First 40) {
    if ([string]$a.url -notmatch '^https?://\S+$' -or -not [string]$a.name) { throw 'Apps need a name and a web address.' }
    $clean += @{ name = [string]$a.name; desc = [string]$a.desc; url = [string]$a.url }
  }
  Write-Whole $AppsFile (ConvertTo-Json @{ links = $clean } -Depth 4)
}

function Send-AppFile($ctx, [string]$rel) {
  if ($rel -match '^[A-Za-z0-9-]+$') { $ctx.Response.Redirect("/apps/$rel/"); $ctx.Response.Close(); return }
  if ($rel -notmatch '^[A-Za-z0-9 ._/-]+$' -or $rel -match '\.\.') { Send-Json $ctx @{ error = 'Not found.' } 404; return }
  if ($rel.EndsWith('/')) { $rel += 'index.html' }
  $ext = [IO.Path]::GetExtension($rel).ToLower()
  $base = [IO.Path]::GetFullPath($AppsDir) + [IO.Path]::DirectorySeparatorChar
  $path = [IO.Path]::GetFullPath((Join-Path $AppsDir $rel))
  if (-not $path.StartsWith($base) -or -not $FileTypes.ContainsKey($ext) -or -not (Test-Path -LiteralPath $path -PathType Leaf)) { Send-Json $ctx @{ error = 'Not found.' } 404; return }
  if ($ext -eq '.html') { Send-Html $ctx ([IO.File]::ReadAllText($path, $Utf8) + $PageScript); return }
  Send-Bytes $ctx 200 $FileTypes[$ext] ([IO.File]::ReadAllBytes($path))
}

# ---------- About ----------
# Read-only facts for the About page. Nothing here is a password, key or sign-in.
$script:AboutPc = $null
function Get-Fact([scriptblock]$Do) { try { return [string]((& $Do) -join ', ') } catch { return '' } }
function Get-AppVersion([string]$Exe) { $f = Get-AppPath $Exe; if ($f) { return [string](Get-Item -LiteralPath $f).VersionInfo.ProductVersion }; return '' }
function Get-AppPath([string]$Exe) {
  $k = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$Exe"
  if (Test-Path $k) { $f = ([string](Get-ItemProperty $k).'(default)').Trim('"'); if ($f -and (Test-Path -LiteralPath $f)) { return $f } }
  if ($Exe -eq 'msedge.exe') { foreach ($r in ${env:ProgramFiles(x86)}, $env:ProgramFiles) { if ($r) { $f = Join-Path $r 'Microsoft\Edge\Application\msedge.exe'; if (Test-Path -LiteralPath $f) { return $f } } } }
  return ''
}
function Get-PcFacts {
  if ($script:AboutPc) { return $script:AboutPc }
  $os = $null; try { $os = Get-CimInstance Win32_OperatingSystem } catch { }
  $script:AboutPc = @(
    @('Name', $env:COMPUTERNAME),
    @('Windows', (Get-Fact { if (-not $os) { return '' }; "$($os.Caption) (build $($os.BuildNumber))".Replace('Microsoft ', '') })),
    @('Model', (Get-Fact { $c = Get-CimInstance Win32_ComputerSystem; "$($c.Manufacturer) $($c.Model)" })),
    @('Processor', (Get-Fact { @(Get-CimInstance Win32_Processor)[0].Name.Trim() })),
    @('Memory', (Get-Fact { if (-not $os) { return '' }; '{0:N0} GB' -f ([double]$os.TotalVisibleMemorySize / 1MB) })),
    @('Graphics', (Get-Fact { Get-CimInstance Win32_VideoController | ForEach-Object { $_.Name } })),
    @('Screens', (Get-Fact { Add-Type -AssemblyName System.Windows.Forms; [System.Windows.Forms.Screen]::AllScreens | ForEach-Object { '{0} x {1}{2}' -f $_.Bounds.Width, $_.Bounds.Height, $(if ($_.Primary) { ' (main)' } else { '' }) } }))
  )
  return $script:AboutPc
}
# Could another Windows account on this PC change the program?
function Get-FolderSafety {
  try {
    $write = [Security.AccessControl.FileSystemRights]'WriteData, AppendData, Delete, DeleteSubdirectoriesAndFiles, ChangePermissions, TakeOwnership'
    foreach ($x in (Get-Acl -LiteralPath $AppDir).GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier])) {
      if ([string]$x.AccessControlType -eq 'Allow' -and ($x.FileSystemRights -band $write) -and 'S-1-1-0', 'S-1-5-11', 'S-1-5-32-545', 'S-1-5-4' -contains [string]$x.IdentityReference) { return 'Other Windows accounts can change it. Uninstall, then install again.' }
    }
    return 'Private to this Windows account'
  } catch { return '' }
}
function Get-About {
  $pc = @(Get-PcFacts) + @(
    , @('Free disk space', (Get-Fact { $d = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='$env:SystemDrive'"; '{0:N0} GB of {1:N0} GB' -f ($d.FreeSpace / 1GB), ($d.Size / 1GB) }))
    , @('Network address', (Get-Fact { Get-NetIPAddress -AddressFamily IPv4 | Where-Object { $_.IPAddress -notmatch '^(127|169\.254)\.' } | ForEach-Object { $_.IPAddress } }))
    , @('Running since', (Get-Fact { (Get-CimInstance Win32_OperatingSystem).LastBootUpTime.ToString('dddd, MMMM d, h:mm tt') }))
  )
  $vm = ''; try { $x = Invoke-Vmix '' $true; if ($x -match '<version>([^<]*)') { $vm = $Matches[1] }; if ($x -match '<edition>([^<]*)') { $vm += ' ' + $Matches[1] } } catch { $vm = 'Not running' }
  $pp = Get-Fact { Get-AppVersion 'powerpnt.exe' }
  $mx = 'Not set up'; if ($script:MixerHost) { $mx = $script:MixerHost; try { [void](Get-MixerState); $mx += ' (connected)' } catch { $mx += ' (not answering)' } }
  $yt = Get-YtState; $h = ''; $f = Join-Path $Root 'Version history.txt'; if (Test-Path -LiteralPath $f) { $h = [IO.File]::ReadAllText($f, $Utf8) }
  return @{ version = $Version; pc = @($pc | ForEach-Object { , @($_[0], $_[1]) }); history = $h; problems = @(Get-LogTail)
    apps = @(@('vMix', $vm), @('PowerPoint', $pp), @('Microsoft Edge', (Get-Fact { Get-AppVersion 'msedge.exe' })), @('PowerShell', [string]$PSVersionTable.PSVersion))
    security = @(@('Macros in songs and sermons', 'Always off'), @('Who can control this', 'Only the Edify window'), @('Program folder', (Get-FolderSafety)), @('YouTube sign-in', $(if ($yt.connected) { 'Stored encrypted' } else { 'None stored' })), @('vMix from other PCs', 'Set a password in vMix, Settings, Web Controller'))
    config = @(@('Program folder', $Root), @('Songs folder', ('{0} ({1:N0} files)' -f $script:SongsDir, $script:SongList.Count)), @('vMix address', "$($script:VmixHost):$($script:VmixPort)"), @('Yamaha TF1', $mx), @('YouTube channel', $(if ($yt.connected) { $yt.channel } else { 'Not connected' }))) }
}

# ---------- Closing with the window ----------
# Every page says when it opens, hides and closes. When the last one has closed, so does this.
$PageScript = @'
<script>{
const id = Math.random().toString(36).slice(2), say = s => fetch('/api/page', { method: 'POST', keepalive: true, headers: { 'X-Dashboard': '1' }, body: JSON.stringify({ id, s }) }).catch(() => {});
let gone = false; const now = () => gone || say(document.hidden ? 'hidden' : 'open');
for (const f of ['print', 'prompt']) { const old = window[f]; window[f] = (...a) => { say('busy'); try { return old.apply(window, a); } finally { now(); } }; } // these stop the page until they close
addEventListener('beforeprint', () => say('busy')); addEventListener('afterprint', now);
for (const t of ['dragover', 'drop']) addEventListener(t, e => { if (e.dataTransfer?.types?.includes('Files')) e.preventDefault(); }); // a file dropped in the wrong place must not replace the page
now(); addEventListener('pageshow', e => { if (e.persisted) { gone = false; now(); } }); addEventListener('visibilitychange', now); setInterval(now, 10000); for (const t of ['pagehide', 'retired']) addEventListener(t, () => { gone = true; say('closed'); }); // hiding is reported after this, so ignore it
}</script>
'@
$script:Pages = @{}
$script:QuitIn = -1
$script:Quiet = 0
$script:Shown = @{}      # presentations this has used
$script:Tidy = $false   # closed on purpose, not a crash
$script:ResumeBy = $null
# Which open PowerPoint is which, so it is still known after a crash.
$RunFile = Join-Path $ThumbDir 'run.json'
function Save-Run { try { [IO.File]::WriteAllText($RunFile, (ConvertTo-Json @{ song = $script:SongOpen; sermon = $script:MessageName; shown = @($script:Shown.Keys); card = $script:WelcomeCard; pages = $script:WelcomePages; booted = $script:Booted } -Compress), $Utf8) } catch { } }
function Read-Run {
  try {
    $j = [IO.File]::ReadAllText($RunFile, $Utf8) | ConvertFrom-Json
    foreach ($q in $j.song.PSObject.Properties) { $script:SongOpen[$q.Name] = [string]$q.Value }
    foreach ($q in @($j.shown)) { if ($q) { $script:Shown[[string]$q] = $true } }
    $script:MessageName = [string]$j.sermon; $script:WelcomeCard = [bool]$j.card; $script:WelcomePages = [Math]::Max(1, [int]$j.pages); $script:Booted = [bool]$j.booted
  } catch { }
}

function Set-Page($b) {
  $id = [string]$b.id
  if ([string]$b.s -eq 'closed') {
    $script:Pages.Remove($id)
    # A page not heard from in five minutes is gone, for example after a crash.
    foreach ($k in @($script:Pages.Keys)) { if (([DateTime]::UtcNow - $script:Pages[$k].at).TotalMinutes -gt 5) { $script:Pages.Remove($k) } }
    if ($script:Pages.Count -eq 0) { $script:QuitIn = 20 }
    return
  }
  $script:Pages[$id] = @{ at = [DateTime]::UtcNow; hidden = ('hidden', 'busy' -contains [string]$b.s) }
  $script:QuitIn = -1
}

# Called four times a second while nothing is asking for anything. Counts turns, not time, so
# a PC waking from sleep does not look like a closed window.
function Test-Closed {
  if ($script:ResumeBy -and [DateTime]::UtcNow -gt $script:ResumeBy) { if (-not $script:Pages.Count) { return $true }; $script:ResumeBy = $null } # nobody was using it any more
  if ($script:QuitIn -gt 0) { $script:QuitIn--; if ($script:QuitIn -eq 0) { $script:Tidy = $true; return $true } }
  $script:Quiet++
  # The window vanished without saying so. A minimized one may simply be asleep, so leave that.
  if ($script:Quiet -le 160 -or $script:Quiet % 40 -ne 1 -or -not $script:Pages.Count -or @($script:Pages.Values | Where-Object { $_.hidden }).Count) { return $false }
  # Windows can also stop a page from answering, such as while its print window is open. It only counts as closed when no window is left.
  try { Add-WindowTools; return ((Get-DashWindow) -eq [IntPtr]::Zero) } catch { return $true }
}

function Send-Page($ctx, [string]$file, [bool]$Live = $true, [string]$Page = 'practice') {
  $html = [IO.File]::ReadAllText((Join-Path $AppDir $file), $Utf8)
  if ($Live) { $html = $html.Replace('DASHBOARD_LIVE = false', 'DASHBOARD_LIVE = true') }
  if ($Page -ne 'practice') { $html = $html.Replace("const PAGE = 'practice'", "const PAGE = '$Page'") }
  if ($file -ne 'camera.html' -and $Page -ne 'show') { $html += $PageScript }
  Send-Html $ctx $html
}

# ---------- Web ----------
function Send-Bytes($ctx, [int]$code, [string]$type, [byte[]]$bytes) {
  $r = $ctx.Response
  $r.StatusCode = $code; $r.ContentType = $type; $r.ContentLength64 = $bytes.Length
  $r.Headers['Cache-Control'] = 'no-store'
  $r.Headers['X-Content-Type-Options'] = 'nosniff'
  $r.Headers['X-Frame-Options'] = $(if ($ctx.Request.Url.AbsolutePath -like '/mixer*') { 'SAMEORIGIN' } else { 'DENY' }) # only Stream shows the Mixer inside itself
  $r.Headers['Referrer-Policy'] = 'no-referrer'
  $r.Headers['Cross-Origin-Resource-Policy'] = 'same-origin'
  $r.Headers['Cross-Origin-Opener-Policy'] = 'same-origin'
  if (-not $r.Headers['Content-Security-Policy']) { $r.Headers['Content-Security-Policy'] = "default-src 'none'; style-src 'unsafe-inline'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'" }
  $r.OutputStream.Write($bytes, 0, $bytes.Length)
  $r.Close()
}
function Send-Text($ctx, [int]$code, [string]$type, [string]$text) { Send-Bytes $ctx $code "$type; charset=utf-8" $Utf8.GetBytes($text) }
function Send-Html($ctx, [string]$html) {
  $n = New-Code; $path = $ctx.Request.Url.AbsolutePath
  $by = $(if ($path -like '/mixer*') { "'self'" } else { "'none'" }); $in = $(if ('/stream', '/practice', '/tutorial' -contains $path) { "frame-src 'self'; " } else { '' })
  $ctx.Response.Headers['Content-Security-Policy'] = "default-src 'none'; script-src 'nonce-$n'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; media-src 'self' blob:; font-src 'self' data:; connect-src 'self'; ${in}frame-ancestors $by; base-uri 'none'; form-action 'none'"
  Send-Text $ctx 200 'text/html' ([regex]::Replace($html, '<script(?=[ >])', "<script nonce=`"$n`""))
}
function Send-Json($ctx, $obj, [int]$code = 200) { Send-Text $ctx $code 'application/json' (ConvertTo-Json $obj -Depth 8 -Compress) }

# Counts what really arrives; a sender can leave out or lie about the length.
function Copy-Limited($From, $To, [long]$Max) {
  $buf = New-Object byte[] 65536; $sum = [long]0
  while (($n = $From.Read($buf, 0, $buf.Length)) -gt 0) { $sum += $n; if ($sum -gt $Max) { throw 'That is too large.' }; $To.Write($buf, 0, $n) }
}
function Read-Bytes($ctx) { $ms = New-Object IO.MemoryStream; Copy-Limited $ctx.Request.InputStream $ms 8000000; return , $ms.ToArray() }
function Read-Body($ctx) { return $Utf8.GetString((Read-Bytes $ctx)) }

function Open-Dashboard([string]$Address) {
  # Edge app mode gives a clean window that can snap beside vMix.
  $edge = Get-AppPath 'msedge.exe'
  if ($edge) { Start-Process -FilePath $edge -ArgumentList "--app=$Address --disable-background-timer-throttling --disable-backgrounding-occluded-windows --disable-renderer-backgrounding" } # keeps working behind vMix
  else { Start-Process $Address }
}

function Save-Welcome($ctx) {
  $bytes = Read-Bytes $ctx
  if ($bytes.Length -lt 100 -or $bytes[0] -ne 0xFF -or $bytes[1] -ne 0xD8) { throw 'The welcome slide picture was not valid.' }
  # A long passage takes several pages. The first one says how many there are.
  $n = 0; $of = 0; [void][int]::TryParse([string]$ctx.Request.QueryString['page'], [ref]$n); [void][int]::TryParse([string]$ctx.Request.QueryString['of'], [ref]$of)
  if ($n -le 1) { [IO.File]::WriteAllBytes($WelcomeFile, $bytes); $script:WelcomePages = [Math]::Max(1, [Math]::Min(20, $of)); $script:WelcomeCard = ($ctx.Request.QueryString['card'] -eq '1') }
  elseif ($n -le $script:WelcomePages) { [IO.File]::WriteAllBytes((Join-Path $AppDir "welcome-$n.jpg"), $bytes) }
}

# ---------- Who may use this ----------
# A new random key each time this starts. The Service Dashboard window gets it as a cookie by
# way of a short-lived ticket; everything else on the PC is turned away. The key file is in
# this Windows user's own folder, for a second launch and for setup.
$KeyFile = Join-Path $AppDir 'session.key'
$script:Key = New-Code
# Started again after a crash: the same key, so the window that is already open just carries on.
if ($Resume -and (Test-Path -LiteralPath $KeyFile)) { $k = [IO.File]::ReadAllText($KeyFile, $Utf8).Trim(); if ($k -match '^[A-Za-z0-9_-]{60,70}$') { $script:Key = $k } }
$script:Tickets = @{}
function New-Ticket { $t = New-Code; $script:Tickets[$t] = [DateTime]::UtcNow.AddMinutes(3); return $t }
function Test-Ticket([string]$t) {
  foreach ($k in @($script:Tickets.Keys)) { if ($script:Tickets[$k] -lt [DateTime]::UtcNow) { $script:Tickets.Remove($k) } }
  if (-not $t -or -not $script:Tickets.ContainsKey($t)) { return $false }
  $script:Tickets.Remove($t); return $true # works once
}
function Test-Same([string]$a, [string]$b) { # takes the same time however much matches
  if ($a.Length -ne $b.Length) { return $false }
  $d = 0; for ($i = 0; $i -lt $a.Length; $i++) { $d = $d -bor ([int]$a[$i] -bxor [int]$b[$i]) }
  return ($d -eq 0)
}
function Test-Key($req) {
  foreach ($c in ([string]$req.Headers['Cookie']).Split(';')) { $p = $c.Trim(); if ($p.StartsWith('gsdash=') -and (Test-Same $p.Substring(7) $script:Key)) { return $true } }
  return $false
}

# ---------- Total reset ----------
# Puts everything back to the first day. The plan and app links are kept as one backup, so a
# reset can be undone. The songs folder itself is never touched, only the files uploaded here.
$UndoPlan = Join-Path $AppDir 'before-reset.json'
$UndoApps = Join-Path $AppDir 'before-reset-apps.json'
function Send-ToBin([string]$Path) {
  $f = [IO.File]::Open($Path, 'Open', 'ReadWrite', 'None'); $f.Close() # fails at once if it is open somewhere
  Add-Type -AssemblyName Microsoft.VisualBasic
  [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($Path, 'OnlyErrorDialogs', 'SendToRecycleBin')
}
function Test-CanReset {
  [void](Test-Quiet)
  if (@($script:Pages.Values | Where-Object { ([DateTime]::UtcNow - $_.at).TotalSeconds -lt 90 }).Count -gt 1) { throw 'Edify is open in another window. Close that window first.' }
}
function Use-NewPlan {
  $script:VmixHost = '127.0.0.1'; $script:VmixPort = 8088; $script:VmixDownUntil = [DateTime]::MinValue
  Close-Mixer; $script:MixDownUntil = [DateTime]::MinValue
  Read-Settings; Read-Songs
}
function Invoke-Reset($b) {
  Test-CanReset
  $dirs = @($SlidesDir, (Join-Path $script:SongsDir 'Added'))
  Stop-Camera ''
  if (Test-Path -LiteralPath $PlanFile) {
    Move-Item -LiteralPath $PlanFile -Destination $UndoPlan -Force
    if (Test-Path -LiteralPath $UndoApps) { Remove-Item -LiteralPath $UndoApps -Force }
    if (Test-Path -LiteralPath $AppsFile) { Copy-Item -LiteralPath $AppsFile -Destination $UndoApps -Force }
  }
  if (Test-Path -LiteralPath $AppsFile) { Remove-Item -LiteralPath $AppsFile -Force }
  Invoke-Yt ([pscustomobject]@{ action = 'forget' })
  $script:DeckKey = [Guid]::NewGuid().ToString('N'); $script:DeckQueue = @()
  [IO.File]::WriteAllText($DeckKeyFile, $script:DeckKey, $Utf8)
  # Back to the plain welcome screen, if what is showing came from here.
  $note = ''
  try {
    $app = Get-PptApp; $show = Get-PptShow $app
    if ($show -and $script:Shown.ContainsKey([string]$show.Presentation.FullName)) {
      Copy-Item -LiteralPath (Join-Path $AppDir 'welcome-start.jpg') -Destination $WelcomeFile -Force; $script:WelcomePages = 1; $script:WelcomeCard = $false
      Invoke-Ppt ([pscustomobject]@{ action = 'welcome'; mode = 'full' })
    }
    if ($app) {
      $now = ''; $show = Get-PptShow $app; if ($show) { $now = [string]$show.Presentation.FullName }
      for ($i = [int]$app.Presentations.Count; $i -ge 1; $i--) {
        $d = $app.Presentations.Item($i); $n = [string]$d.FullName
        if ($n -ne $now -and $script:Shown.ContainsKey($n) -and [int]$d.Saved -ne 0) { [void]$d.Close() }
      }
    }
  } catch { $note = 'PowerPoint did not go back to the welcome screen.' }
  $script:MessageName = ''; $script:Shots = @{}
  $left = 0; $gone = 0
  if ($b.files -eq $true) {
    foreach ($dir in $dirs) {
      if (-not (Test-Path -LiteralPath $dir)) { continue }
      foreach ($f in @(Get-ChildItem -LiteralPath $dir -File | Where-Object { $SlideExt -contains $_.Extension.ToLower() })) { try { Send-ToBin $f.FullName; $gone++ } catch { $left++ } }
    }
  }
  if ($left) { $note = "$left of the PowerPoints could not be removed because they are open. Close PowerPoint and remove them by hand." }
  $script:MixSet = $null; if (Test-Path -LiteralPath $MixFile) { Move-Item -LiteralPath $MixFile -Destination "$MixFile.before" -Force }
  if (Test-Path -LiteralPath $ScreenFile) { Move-Item -LiteralPath $ScreenFile -Destination "$ScreenFile.before" -Force }
  foreach ($f in $SermonFile, $ScriptFile, $ScriptText) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }; $script:Scr.x = $null; $script:Scr.on = $false; Read-ScreenSet
  Use-NewPlan
  return @{ ok = $true; gone = $gone; note = $note }
}
function Undo-Reset {
  Test-CanReset
  if (-not (Test-Path -LiteralPath $UndoPlan)) { throw 'There is no reset to undo.' }
  Move-Item -LiteralPath $UndoPlan -Destination $PlanFile -Force
  if (Test-Path -LiteralPath $UndoApps) { Move-Item -LiteralPath $UndoApps -Destination $AppsFile -Force }
  $script:MixSet = $null; if (Test-Path -LiteralPath "$MixFile.before") { Move-Item -LiteralPath "$MixFile.before" -Destination $MixFile -Force }
  if (Test-Path -LiteralPath "$ScreenFile.before") { Move-Item -LiteralPath "$ScreenFile.before" -Destination $ScreenFile -Force }; Read-ScreenSet
  Use-NewPlan
}
function Get-Undo {
  if (Test-Path -LiteralPath $UndoPlan) { return (Get-Item -LiteralPath $UndoPlan).LastWriteTimeUtc.ToString('o') }
  return ''
}

function Invoke-Route($ctx) {
  $req = $ctx.Request
  # Other websites open in the browser must not be able to drive the stream.
  if ($req.Headers['Host'] -notmatch ('^(localhost|127\.0\.0\.1):{0}$' -f $Port)) { Send-Json $ctx @{ error = 'Not allowed.' } 403; return }
  $path = $req.Url.AbsolutePath; $get = $req.HttpMethod -eq 'GET'; $isPost = $req.HttpMethod -eq 'POST'
  if (-not $get -and -not $isPost) { Send-Json $ctx @{ error = 'Not allowed.' } 405; return }
  # The browser says when a request was started by another site. Only Google's way back is expected.
  $back = $get -and $path -eq '/' -and $req.QueryString['state']
  $from = [string]$req.Headers['Sec-Fetch-Site']
  if ($from -and 'same-origin', 'none' -notcontains $from -and -not $back) { Send-Json $ctx @{ error = 'Not allowed.' } 403; return }
  if ($back) { Complete-YtSignIn $ctx; return }
  if ($get -and $path -eq '/api/hello') { Send-Json $ctx @{ app = 'Service Dashboard' }; return }
  if ($get -and $path -eq '/deck') { try { Add-DeckCommand $req } catch { Send-Json $ctx @{ error = $_.Exception.Message } 403; return }; Send-Text $ctx 200 'text/plain' 'OK'; return }
  if ($get -and $path -eq '/open') {
    if ((Test-Ticket ([string]$req.QueryString['t'])) -or (Test-Key $req)) {
      $to = '/'; if ($req.QueryString['to'] -eq 'camera') { $to = '/camera' }
      if ([string]$req.QueryString['to'] -match '^sign-(hall|projector)$') { $to = '/signs/show?screen=' + $Matches[1] }
      $ctx.Response.Headers['Set-Cookie'] = "gsdash=$($script:Key); Path=/; HttpOnly; SameSite=Strict"
      $ctx.Response.Headers['Cache-Control'] = 'no-store'; $ctx.Response.Headers['Referrer-Policy'] = 'no-referrer'
      $ctx.Response.StatusCode = 302; $ctx.Response.Headers['Location'] = $to; $ctx.Response.Close(); return
    }
  }
  if (-not (Test-Key $req)) {
    if ($path -like '/api/*') { Send-Json $ctx @{ error = 'Open Edify again from the desktop icon.' } 403; return }
    Send-Text $ctx 403 'text/html' '<!DOCTYPE html><meta charset="utf-8"><title>Edify</title><body style="font:600 24px Segoe UI,sans-serif;background:#081124;color:#f3f6fb;display:grid;place-items:center;height:90vh;text-align:center"><p>Open Edify from its desktop icon.</p>'
    return
  }
  if ($isPost -and $req.Headers['X-Dashboard'] -ne '1') { Send-Json $ctx @{ error = 'Not allowed.' } 403; return }
  if ($get -and $path -eq '/api/live') { $live = Test-Live; Send-Json $ctx @{ live = $live } $(if ($live) { 423 } else { 200 }); return } # setup asks this, and will not run during a stream
  if ($get -and $path -match '^/apps/(.+)$') { Send-AppFile $ctx ([Uri]::UnescapeDataString($Matches[1])); return }
  $route = $req.HttpMethod + ' ' + $req.Url.AbsolutePath
  switch ($route) {
    'GET /'         { Send-Page $ctx 'home.html' }
    'POST /api/ticket' { Send-Json $ctx @{ t = (New-Ticket) } }
    'GET /api/youtube'  { Send-Json $ctx (Get-YtState) }
    'POST /api/youtube' { Invoke-Yt (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx (Get-YtState) }
    'GET /stream'   { Send-Page $ctx 'index.html' }
    'GET /api/screens'  { Send-Json $ctx (Get-ScreenState) }
    'POST /api/screens' { Set-Screens (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx (Get-ScreenState) }
    'POST /api/stage' { if (-not $TvReady) { Send-Json $ctx @{ error = 'Not found.' } 404; return }; Set-StageWords (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'POST /api/stage/alert' { if (-not $TvReady) { Send-Json $ctx @{ error = 'Not found.' } 404; return }; Send-StageAlert (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/display'  { Send-Json $ctx (Get-DisplayState) }
    'POST /api/display' { Send-Json $ctx (Invoke-Display (Read-Body $ctx | ConvertFrom-Json)) }
    'POST /api/screens/number' { Show-ScreenNumbers; Send-Json $ctx @{ ok = $true } }
    'GET /signs/tutorial' { Send-Page $ctx 'signs.html' $false 'signtour' }
    'GET /api/update'  { Send-Json $ctx (Get-UpdateState) }
    'POST /api/update' { Invoke-Update (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx (Get-UpdateState) }
    'GET /api/news'   { Send-Json $ctx (Get-News) }
    'POST /api/news'  { Set-Seen; Send-Json $ctx @{ ok = $true } }
    'POST /api/mixer/find' { Send-Json $ctx (Find-Mixer) }
    'GET /api/mixer/board'  { Send-Text $ctx 200 'application/json' (Get-MixerBoard $req.QueryString) }
    'POST /api/mixer/set'   { Set-MixerValue (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/safe'          { Send-Json $ctx (Get-SafeList) }
    'POST /api/safe'         { Send-Json $ctx (Save-Safe (Read-Body $ctx | ConvertFrom-Json)) }
    'POST /api/safe/restore' { Send-Json $ctx @{ say = (Restore-Safe (Read-Body $ctx | ConvertFrom-Json)) } }
    'GET /songs'      { Send-Page $ctx 'songs.html' }
    'GET /dvd'        { Send-Page $ctx 'dvd.html' }
    'GET /powerpoint' { Send-Page $ctx 'present.html' }
    'GET /mixer'      { Send-Page $ctx 'mixer.html' }
    'GET /mixer/practice' { Send-Page $ctx 'mixer.html' $false }
    'GET /api/mixer/setup'  { Send-Json $ctx (Get-MixSet) }
    'POST /api/mixer/setup' { Save-MixSet (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx (Get-MixSet) }
    'POST /api/mixer/level' { Set-MixerLevel (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'POST /api/mixer/mics'  { Set-MixerMics (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/verse'  { Send-Json $ctx @{ text = (Get-Verses ([string]$ctx.Request.QueryString['v']) ([string]$ctx.Request.QueryString['ref'])) } }
    'GET /signs'      { Send-Page $ctx 'signs.html' }
    'GET /signs/show' { Send-Page $ctx 'signs.html' $true 'show' }
    'GET /api/signs'  { Send-Json $ctx (Get-SignState) }
    'GET /api/signs/data' { Send-Text $ctx 200 'application/json' (Read-Whole $SignFile) }
    'POST /api/signs' { Save-Signs (Read-Body $ctx); Send-Json $ctx @{ ok = $true } }
    'POST /api/signs/show' { Show-Signs (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'POST /api/signs/stop' { Stop-Signs '' ''; Send-Json $ctx @{ ok = $true } }
    'POST /api/signs/window' { $k = [string](Read-Body $ctx | ConvertFrom-Json).screen; if ($script:Sign.win.ContainsKey($k)) { $script:Sign.win[$k].ready = $true }; Send-Json $ctx @{ ok = $true } }
    'POST /api/signs/picture' { Send-Json $ctx (Save-SignPicture $ctx) }
    'GET /api/signs/picture' {
      $n = [string]$req.QueryString['name']; $f = Join-Path $SignDir "$n.jpg"
      if ($n -notmatch '^[0-9a-f]{32}$' -or -not (Test-Path -LiteralPath $f)) { Send-Json $ctx @{ error = 'Not found.' } 404; return }
      Send-Bytes $ctx 200 'image/jpeg' ([IO.File]::ReadAllBytes($f))
    }
    'GET /pamphlet' { Send-Page $ctx 'pamphlet.html' }
    'GET /api/pamphlets' { $l = @(Get-Pamphlets); Send-Json $ctx @{ list = $l; done = @(Get-DoneDocs $l '' (Get-Date).ToString('yyyy-MM-dd')) } }
    'GET /api/pamphlet'  { Send-Text $ctx 200 'application/json' (Read-Whole (Get-PamFile ([string]$req.QueryString['date']))) }
    'POST /api/pamphlet' { Save-Pamphlet (Read-Body $ctx); Send-Json $ctx @{ ok = $true } }
    'POST /api/pamphlet/remove' { $f = Get-PamFile ([string](Read-Body $ctx | ConvertFrom-Json).date); if (Test-Path -LiteralPath $f) { Send-ToBin $f }; Send-Json $ctx @{ ok = $true } }
    'GET /api/duties/people' { Send-Text $ctx 200 'application/json' (Read-Whole $PeopleFile) }
    'POST /api/duties/people' { Save-People (Read-Body $ctx); Send-Json $ctx @{ ok = $true } }
    'GET /api/duties' {
      $q = [string]$req.QueryString['month']; if (-not $q) { $l = @(Get-Duties); Send-Json $ctx @{ list = $l; done = @(Get-DoneDocs $l 'Schedule ' (Get-Date).ToString('yyyy-MM')) }; break }
      Send-Text $ctx 200 'application/json' (Read-Whole (Get-DutyFile $q))
    }
    'POST /api/duties' { Save-Duties (Read-Body $ctx); Send-Json $ctx @{ ok = $true } }
    'POST /api/duties/remove' { $f = Get-DutyFile ([string](Read-Body $ctx | ConvertFrom-Json).month); if (Test-Path -LiteralPath $f) { Send-ToBin $f }; Send-Json $ctx @{ ok = $true } }
    'GET /practice' { Send-Page $ctx 'index.html' $false }
    'GET /tutorial' { Send-Page $ctx 'index.html' $false 'tutorial' }
    'POST /api/boot' { $b = Read-Body $ctx | ConvertFrom-Json; Send-Json $ctx (Start-Welcome ([string]$b.mode) ($b.again -eq $true)) }
    'POST /api/power' { if (Test-OnAir) { throw 'vMix is streaming or recording. End that first.' }; Send-Json $ctx @{ ok = $true }; $script:Quit = $true; $script:Tidy = $true; $script:PowerOff = $true }
    'POST /api/quit' { Send-Json $ctx @{ ok = $true }; $script:Quit = $true; $script:Tidy = $true }
    'POST /api/page'   { Set-Page (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/about'   { Send-Json $ctx (Get-About) }
    'GET /camera'      { Send-Page $ctx 'camera.html' }
    'GET /api/songlog'  { Send-Json $ctx @{ list = @(Get-Sung) } }
    'POST /api/songlog' { Set-Sung (Read-Body $ctx); Send-Json $ctx @{ list = @(Get-Sung) } }
    'GET /api/vmix/look'  { Send-Json $ctx (Get-Look) }
    'POST /api/vmix/look' { Start-Look ([string](Read-Body $ctx | ConvertFrom-Json).key); Send-Json $ctx (Get-Look) }
    'GET /api/startup'  { Send-Json $ctx (Get-Startup) }
    'POST /api/startup' { Invoke-Startup (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx (Get-Startup) }
    'GET /api/dvd'     { Send-Json $ctx (Get-DvdDiscs) }
    'POST /api/dvd'    { Invoke-Dvd (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx (Get-DvdState) }
    'GET /api/camera'  { Send-Json $ctx @{ on = ($script:Cam.on -and -not $script:Cam.mirror); name = $script:Cam.name } }
    'POST /api/camera' { Set-Camera (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/apps'  { Send-Json $ctx (Get-Apps) }
    'POST /api/apps' { Save-Apps (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/vmix'  { $x = Invoke-Vmix '' $true; Save-Preset $x; Send-Text $ctx 200 'text/xml' $x }
    'POST /api/vmix/open' { Open-Vmix; Send-Json $ctx @{ ok = $true } }
    'GET /api/hall'   { Send-Hall $ctx }
    'POST /api/hall/copy' { Set-SongCopy ((Read-Body $ctx | ConvertFrom-Json).on -eq $true); Update-HallCopy; Send-Json $ctx @{ ok = $true } }
    'GET /api/weather' { Send-Text $ctx 200 'application/json' (Get-Weather) }
    'POST /api/songcard' { Add-SongCard $ctx; Send-Json $ctx @{ ok = $true } }
    'POST /api/songcard/clean' { Clear-SongCards ((Read-Body $ctx | ConvertFrom-Json).keep); Send-Json $ctx @{ ok = $true } }
    'POST /api/log'  { Write-Log ('Page: ' + [string](Read-Body $ctx | ConvertFrom-Json).text); Send-Json $ctx @{ ok = $true } }
    'POST /api/test'  { Set-Testing (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ test = (Test-Testing) } }
    'POST /api/vmix' { Send-VmixCommand (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/ppt'   { Send-Json $ctx (Get-PptState) }
    'POST /api/ppt'  { $ask = Read-Body $ctx | ConvertFrom-Json; if ('start', 'song', 'welcome', 'blank', 'present' -contains [string]$ask.action) { Stop-Signs 'projector' '' }; Invoke-Ppt $ask; if ('next', 'prev', 'goto', 'black' -notcontains [string]$ask.action) { Save-Run }; Send-Json $ctx @{ ok = $true } }
    'POST /api/welcome' { Save-Welcome $ctx; Send-Json $ctx @{ ok = $true } }
    'GET /api/deck'   { Send-Json $ctx (Read-DeckQueue) }
    'GET /api/shots'  { Send-Json $ctx @{ keys = @($script:Shots.Keys) } }
    'POST /api/shots' { Save-Shots (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/shot' {
      $bytes = Get-Shot ([string]$req.QueryString['k'])
      if ($bytes) { Send-Bytes $ctx 200 'image/jpeg' $bytes } else { Send-Json $ctx @{ error = 'No picture.' } 404 }
    }
    'GET /api/slide' {
      $path = Get-SlidePicture ([int]$req.QueryString['n'])
      if ($path) { Send-Bytes $ctx 200 'image/png' ([IO.File]::ReadAllBytes($path)) } else { Send-Json $ctx @{ error = 'No picture.' } 404 }
    }
    'GET /api/mixer'  { Send-Json $ctx (Get-MixerState) }
    'POST /api/room'  { Set-Room (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/precheck' { Send-Json $ctx (Get-Precheck) }
    'POST /api/mixer' { Set-MixerChannel (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/files'  { Send-Json $ctx (Get-FileLists) }
    'POST /api/media' { Add-Media (Read-Body $ctx | ConvertFrom-Json); Send-Json $ctx @{ ok = $true } }
    'GET /api/script'  { Send-Json $ctx (Get-ScriptList) }
    'POST /api/script' { Send-Json $ctx (Add-Script $ctx) }
    'POST /api/script/do' { Send-Json $ctx (Invoke-Script (Read-Body $ctx | ConvertFrom-Json)) }
    'GET /api/sermon'  { Send-Json $ctx (Get-Sermons) }
    'POST /api/sermon' { Send-Json $ctx (Save-Sermon (Read-Body $ctx | ConvertFrom-Json)) }
    'POST /api/upload' { Send-Json $ctx (Save-Upload $ctx) }
    'GET /api/songs'  { Send-Json $ctx @{ songs = @($script:SongList); songsDir = $script:SongsDir; book = @($script:SongBook); lib = $script:SongLib; gone = $script:SongsGone } }
    'GET /api/folder/pick'  { Send-Json $ctx @{ state = $script:Pick.state; path = $script:Pick.path } }
    'POST /api/folder/pick' { Start-Pick; Send-Json $ctx @{ ok = $true } }
    'POST /api/songs' { Read-Settings; Read-Songs; Send-Json $ctx @{ ok = $true } }
    'POST /api/folder' {
      $dir = @{ slides = $SlidesDir; media = $MediaDir; songs = $script:SongsDir; program = $Root; signs = $SignDir; pamphlets = $PamDir; backups = $SafeDir; updates = $UpdateDir }[[string](Read-Body $ctx | ConvertFrom-Json).which]
      if (-not $dir) { $dir = $SlidesDir }; if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
      Start-Process -FilePath (Join-Path $env:SystemRoot 'explorer.exe') -ArgumentList ('"{0}"' -f $dir); Send-Json $ctx @{ ok = $true }
    }
    'GET /api/reset'  { Send-Json $ctx @{ undo = (Get-Undo) } }
    'POST /api/reset' { Send-Json $ctx (Invoke-Reset (Read-Body $ctx | ConvertFrom-Json)) }
    'POST /api/undo'  { Undo-Reset; Send-Json $ctx @{ ok = $true } }
    'GET /api/plan' { Send-Text $ctx 200 'application/json' (Read-Whole $PlanFile) }
    'POST /api/plan' {
      $raw = Read-Body $ctx
      [void](Read-Object $raw 'items')
      Write-Whole $PlanFile $raw
      $before = $script:SongsDir; $oldMixer = $script:MixerHost
      Read-Settings
      if ($before -ne $script:SongsDir) { Read-Songs }
      if ($oldMixer -ne $script:MixerHost) { Close-Mixer; $script:MixDownUntil = [DateTime]::MinValue }
      $script:VmixDownUntil = [DateTime]::MinValue
      Send-Json $ctx @{ ok = $true }
    }
    default { Send-Json $ctx @{ error = 'Not found.' } 404 }
  }
}

$url = "http://localhost:$Port/"
# Already running, or another copy is starting at this moment: its window is brought forward, so there is never a second one.
function Join-Running([bool]$wait) {
  if ($NoBrowser -or $Resume) { return }
  for ($i = 0; $i -lt 40; $i++) { # up to 20 seconds, for a PC that is still busy signing in
    if ($i) { Start-Sleep -Milliseconds 500 }
    try { $q = [Net.HttpWebRequest][Net.WebRequest]::Create($url + 'api/hello'); $q.Proxy = $null; $q.Timeout = 1500; $a = $q.GetResponse(); $a.Close() } catch { if (-not $wait) { return }; continue }
    try { Add-WindowTools; $h = Get-DashWindow; if ($h -ne [IntPtr]::Zero) { Show-Window $h; exit 0 } } catch { }
    if ($i -lt 8) { continue } # its window may still be opening
    try { # it is running with no window, so it is asked for a ticket to open one
      $w = New-Object Net.WebClient; $w.Proxy = $null
      $w.Headers['X-Dashboard'] = '1'; $w.Headers['Cookie'] = 'gsdash=' + [IO.File]::ReadAllText($KeyFile, $Utf8).Trim()
      $t = ($w.UploadString($url + 'api/ticket', '{}') | ConvertFrom-Json).t
      if ($t) { Open-Dashboard ($url + 'open?t=' + $t); exit 0 }
    } catch { }
  }
}
Join-Running $false

Repair-Whole $PlanFile (@(Join-Path $AppDir 'service before update.json') + @(Get-ChildItem -LiteralPath $SafeDir -Directory -ErrorAction SilentlyContinue | Sort-Object Name -Descending | ForEach-Object { Join-Path $_.FullName 'service.json' }))
foreach ($f in $MixFile, $ScreenFile, $SignFile, $SermonFile, $AppsFile, $YtFile, $PeopleFile, $DisplayFile, $SungFile, $ScriptFile) { Repair-Whole $f }
Read-Settings
Read-ScreenSet
Get-ChildItem -LiteralPath $ThumbDir -File | Where-Object { -not ($Resume -and $_.Name -eq 'run.json') } | Remove-Item -Force -ErrorAction SilentlyContinue
$script:Quit = $false; $script:PowerOff = $false
$listener = New-Object Net.HttpListener
$listener.Prefixes.Add($url)
try { $listener.TimeoutManager.HeaderWait = [TimeSpan]::FromSeconds(10) } catch { }
try { $listener.Start() }
catch {
  Join-Running $true
  Write-Host "Edify could not start: $($_.Exception.Message)"
  exit 1
}
[IO.File]::WriteAllText($KeyFile, $script:Key, $Utf8)
Write-Host ''
Write-Host "  Edify $Version - George Street Church of Christ"
Write-Host "  by Blue Ridge Communications"
Write-Host "  Running at $url"
Write-Host '  Leave this window alone. It closes by itself when you close Edify.'
Write-Host ''
if ($Resume) { Write-Log 'Edify stopped by itself and was started again.'; Read-Run; $script:ResumeBy = [DateTime]::UtcNow.AddSeconds(90) }
elseif (-not $NoBrowser) {
  Initialize-Updates; Repair-Startup; Open-Dashboard ($url + 'open?t=' + (New-Ticket)); Watch-Front
  if ($Startup) { Start-Boot }
  elseif ($script:OpenVmix -and -not (Test-VmixOpen)) { try { Open-Vmix } catch { Write-Log "Opening vMix: $($_.Exception.Message)" } }
}

Read-Songs # done while the window is opening, and every time it starts, so new songs are found
foreach ($f in 'ai.json', 'ai.json.bak') { Remove-Item -LiteralPath (Join-Path $AppDir $f) -Force -ErrorAction SilentlyContinue } # 1.29 could keep a key there, and it is not used any more
$count = 0
try {
  while ($listener.IsListening -and -not $script:Quit) {
    $ctx = $null
    try { # a connection that drops part way must not stop everything
      $task = $listener.GetContextAsync()
      while (-not $task.AsyncWaitHandle.WaitOne(250)) { Watch-Screens; Update-Boot; Keep-Front; Update-Stage; Update-Display; Update-Dvd; if (Test-Closed) { $script:Quit = $true; break } }
      if (-not $script:Quit) { $ctx = $task.Result }
    } catch { Write-Log "Connection: $($_.Exception.Message)"; Start-Sleep -Milliseconds 100; continue }
    if ($script:Quit) { break }
    $script:Quiet = 0; Watch-Screens; Update-Boot; Keep-Front; Update-Stage
    $watch = [Diagnostics.Stopwatch]::StartNew(); $what = "$($ctx.Request.HttpMethod) $($ctx.Request.Url.AbsolutePath)"
    try { Invoke-Route $ctx }
    catch {
      $msg = $_.Exception.Message
      if ((Test-NotYet $_) -and $what -match '/api/(ppt|boot|slide|welcome)') { $msg = $PptAsk }
      elseif ($msg -match $PptBusy) { $msg = 'PowerPoint is busy. Close any window it is asking about and try again.' }
      elseif ($msg -match '0x80040154|0x80080005|class factory') { $msg = 'PowerPoint did not start. Open PowerPoint once by hand, close anything it asks about, then try again.' }
      elseif ($msg -match '0x800706B[AE]|RPC server') { $msg = 'PowerPoint closed. Try again and it will open.' }
      if ($msg -notmatch "^Can't reach|^No picture|^That passage was not found|different network") { Write-Log "$($ctx.Request.HttpMethod) $($ctx.Request.Url.AbsolutePath): $($_.Exception.Message)" }
      try { Send-Json $ctx @{ error = $msg } 502 } catch { try { $ctx.Response.Abort() } catch { } }
    }
    if ($watch.ElapsedMilliseconds -gt 3000 -and $what -notmatch 'upload|precheck|about|find|safe') { Write-Log "Slow: $what took $([Math]::Round($watch.ElapsedMilliseconds / 1000, 1)) seconds" }
    # Let go of PowerPoint objects so it can close normally.
    $count++
    if ($count % 40 -eq 0) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
  }
} finally { $script:Hall.quit = $true; $script:Yt.watch++; $script:Yt.job++; Stop-Camera ''; Stop-Dvd ''; Stop-HallCopy; Stop-Signs '' ''; Stop-Stage; Close-Mixer
  if ($script:BapRec) { try { Send-VmixCommand @{ fn = 'StopRecording' } } catch { Write-Log "Stopping the baptism recording: $($_.Exception.Message)" } }
  if ($script:Tidy) { Close-Slides }
  if ($script:PowerOff) { Stop-ThisPC }
  $listener.Close()
  Remove-Item -LiteralPath $KeyFile -Force -ErrorAction SilentlyContinue
  Get-ChildItem -LiteralPath $ThumbDir -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue }
