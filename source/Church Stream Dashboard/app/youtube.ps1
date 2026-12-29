# Names the live YouTube video. Used by server.ps1, and again on a background thread so that
# waiting for Google never holds up the slides.
$YtToken = 'https://oauth2.googleapis.com/token'
$YtApi   = 'https://www.googleapis.com/youtube/v3'
$YtScope = 'https://www.googleapis.com/auth/youtube.force-ssl'

# Secrets are encrypted by Windows for this user on this PC.
function Protect-Text([string]$t) { ConvertTo-SecureString $t -AsPlainText -Force | ConvertFrom-SecureString }
function Unprotect-Text([string]$t) {
  $c = New-Object System.Management.Automation.PSCredential('x', (ConvertTo-SecureString $t))
  return $c.GetNetworkCredential().Password
}

function Invoke-Google([string]$Method, [string]$Uri, $Headers, $Body, [string]$Type) {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 # nothing older
  $p = @{ Method = $Method; Uri = $Uri; TimeoutSec = 15; ErrorAction = 'Stop' }
  if ($Headers) { $p.Headers = $Headers }
  if ($null -ne $Body) { $p.Body = $Body; $p.ContentType = $Type }
  try { return Invoke-RestMethod @p }
  catch {
    $text = [string]$_.ErrorDetails.Message
    if (-not $text) { try { $text = (New-Object IO.StreamReader($_.Exception.Response.GetResponseStream())).ReadToEnd() } catch { } }
    if ($text -match 'invalid_grant') { throw 'YouTube needs you to sign in again. Open Settings, then YouTube name.' }
    if ($text -match 'accessNotConfigured|SERVICE_DISABLED|has not been used in project') { throw 'YouTube Data API v3 is not turned on yet for your Google project.' }
    if ($text -match 'quotaExceeded') { throw 'YouTube has had too many requests today.' }
    if ($text -match 'invalid_client|client_user_mismatch') { throw 'Google did not accept the key file. Use the same Google account that made it.' }
    if ($text -match 'insufficientPermissions|ACCESS_TOKEN_SCOPE_INSUFFICIENT') { throw 'Sign in again and tick the box that lets it manage YouTube.' }
    if ($text -match 'liveStreamingNotEnabled') { throw 'Live streaming is not turned on for that YouTube channel. Check that the right channel was chosen.' }
    if ($text) { throw 'YouTube refused that. Check the name in YouTube Studio.' }
    throw 'YouTube could not be reached. Check the internet connection.'
  }
}

function ConvertTo-Form($h) { (@($h.Keys | ForEach-Object { $_ + '=' + [Uri]::EscapeDataString([string]$h[$_]) }) -join '&') }

function Get-YtAccess([string]$File) {
  $c = [IO.File]::ReadAllText($File) | ConvertFrom-Json
  $f = @{ client_id = $c.id; client_secret = (Unprotect-Text $c.secret); refresh_token = (Unprotect-Text $c.refresh); grant_type = 'refresh_token' }
  $r = Invoke-Google 'POST' $YtToken $null (ConvertTo-Form $f) 'application/x-www-form-urlencoded'
  return @{ Authorization = 'Bearer ' + $r.access_token }
}

# Changes the title only; everything else about the video is sent back as it was.
function Set-YtTitle($auth, [string]$id, [string]$title) {
  $v = @((Invoke-Google 'GET' "$YtApi/videos?part=snippet&id=$id" $auth $null '').items)[0]
  if (-not $v) { throw 'The live video was not found.' }
  if ([string]$v.snippet.title -ceq $title) { return }
  $s = @{ title = $title; description = [string]$v.snippet.description; categoryId = [string]$v.snippet.categoryId }
  if (-not $s.categoryId) { $s.categoryId = '29' }
  if ($v.snippet.tags) { $s.tags = @($v.snippet.tags) }
  if ($v.snippet.defaultLanguage) { $s.defaultLanguage = [string]$v.snippet.defaultLanguage }
  if ($v.snippet.defaultAudioLanguage) { $s.defaultAudioLanguage = [string]$v.snippet.defaultAudioLanguage }
  $json = ConvertTo-Json @{ id = $id; snippet = $s } -Depth 6
  [void](Invoke-Google 'PUT' "$YtApi/videos?part=snippet" $auth ([Text.Encoding]::UTF8.GetBytes($json)) 'application/json; charset=utf-8')
}

function Get-YtBroadcasts($auth, [string]$status) {
  return @((Invoke-Google 'GET' "$YtApi/liveBroadcasts?part=id,snippet&broadcastType=all&maxResults=10&broadcastStatus=$status" $auth $null '').items | Where-Object { $_ })
}

# Minutes between a YouTube time and now. No time yet counts as just now.
function Get-YtAge([object]$When, [DateTime]$Now) {
  if (-not $When) { return 0 }
  if ($When -is [DateTime]) { return ($Now - $When.ToUniversalTime()).TotalMinutes }
  $t = [DateTime]::MinValue
  if ([DateTime]::TryParse([string]$When, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$t)) { return ($Now - $t).TotalMinutes }
  return 0
}
function Get-YtLive($auth) { # newest first
  $n = [DateTime]::UtcNow
  return @((Invoke-Google 'GET' "$YtApi/liveBroadcasts?part=id,snippet,contentDetails&broadcastType=all&maxResults=10&broadcastStatus=active" $auth $null '').items | Where-Object { $_ } | Sort-Object { Get-YtAge $_.snippet.actualStartTime $n })
}

# Waits for the stream to appear on YouTube, then names it.
function Start-YtNaming($State, [string]$File, [string]$Title, [int]$Job, [int]$Every, [int]$Tries, [int]$Grace = 45) {
  $auth = $null; $soonDone = $false; $began = [DateTime]::UtcNow; $last = 'The live video did not show up on that channel.'
  try {
    for ($i = 0; $i -lt $Tries -and $State.job -eq $Job; $i++) {
      try {
        if (-not $auth) { $auth = Get-YtAccess $File }
        if (-not $soonDone) { # one scheduled for about now can be named before anyone sees the old name
          $soon = @(Get-YtBroadcasts $auth 'upcoming' | Where-Object { [Math]::Abs((Get-YtAge $_.snippet.scheduledStartTime $began)) -lt 180 })
          if ($soon.Count -eq 1) { Set-YtTitle $auth $soon[0].id $Title }
          $soonDone = $true
        }
        # This morning's video can still count as live for a while, so a new one is waited for first.
        $live = @(Get-YtLive $auth)
        $pick = $live | Where-Object { (Get-YtAge $_.snippet.actualStartTime $began) -lt 5 } | Select-Object -First 1
        if (-not $pick -and ([DateTime]::UtcNow - $began).TotalSeconds -ge $Grace) { $pick = $live | Where-Object { (Get-YtAge $_.snippet.actualStartTime $began) -lt 240 } | Select-Object -First 1 }
        if ($pick -and $State.job -eq $Job) { Set-YtTitle $auth $pick.id $Title; if ($State.job -eq $Job) { $State.status = 'done'; $State.why = '' }; return }
      } catch { # a hiccup is tried again; anything that needs a person is reported right away
        if ($_.Exception.Message -notmatch 'could not be reached|refused that|was not found') { throw }
        $last = $_.Exception.Message
      }
      Start-Sleep -Seconds $Every
    }
    if ($State.job -eq $Job) { $State.status = 'failed'; $State.why = $last }
  } catch { if ($State.job -eq $Job) { $State.status = 'failed'; $State.why = $_.Exception.Message } }
}

# While live: how many are watching, and whether YouTube is getting a good signal. Stops when
# the stream ends, or when no dashboard has asked for ten minutes.
function Start-YtWatch($State, [string]$File, [int]$Watch, [int]$Every) {
  $auth = $null; $at = [DateTime]::MinValue; $id = ''; $stream = ''; $peak = 0; $n = 0; $pass = 0
  try { while ($State.watch -eq $Watch -and ([DateTime]::UtcNow - $State.seen).TotalSeconds -lt 600) {
    try {
      if (([DateTime]::UtcNow - $at).TotalMinutes -gt 45) { $auth = Get-YtAccess $File; $at = [DateTime]::UtcNow }
      # looked up again each minute, because YouTube starts a new video if the stream drops
      if (-not $id -or $pass % 4 -eq 0) {
        $b = @(Get-YtLive $auth | Where-Object { (Get-YtAge $_.snippet.actualStartTime ([DateTime]::UtcNow)) -lt 360 })
        if ($b.Count) { $id = [string]$b[0].id; $stream = [string]$b[0].contentDetails.boundStreamId } else { $id = '' }
      }
      $pass++
      if ($id) {
        $v = @((Invoke-Google 'GET' "$YtApi/videos?part=statistics,liveStreamingDetails&id=$id" $auth $null '').items)[0]
        $c = 0; if ($v.liveStreamingDetails.concurrentViewers) { $c = [int]$v.liveStreamingDetails.concurrentViewers }
        $n = $c; if ($n -gt $peak) { $peak = $n }
        $health = ''; $issue = ''
        if ($stream) {
          $h = @((Invoke-Google 'GET' "$YtApi/liveStreams?part=status&id=$stream" $auth $null '').items)[0].status.healthStatus
          $health = [string]$h.status; $issue = [string]@(@($h.configurationIssues | Where-Object { $_ -and $_.severity -eq 'error' }) + @($h.configurationIssues | Where-Object { $_ -and $_.severity -eq 'warning' }))[0].type
        }
        if ($State.watch -eq $Watch) { $State.stats = @{ viewers = $n; peak = $peak; likes = [string]$v.statistics.likeCount; views = [string]$v.statistics.viewCount; health = $health; issue = $issue; at = [DateTime]::UtcNow } }
      }
    } catch { $at = [DateTime]::MinValue; $pass = 0 }
    for ($i = 0; $i -lt $Every -and $State.watch -eq $Watch; $i++) { Start-Sleep -Seconds 1 }
  } } finally { if ($State.run -eq $Watch) { $State.run = 0 } }
}
