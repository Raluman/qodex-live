<#
  Vue en direct du robot Key M2K (lecture seule).
  Lit le journal des ordres écrit par le robot dans Documents, calcule position, trades (FIFO),
  PnL brut et net, puis publie un petit fichier JSON dans un Gist secret GitHub.
  Ne touche ni à ATAS ni au robot : lecture seule du CSV, partage en lecture/écriture pour ne pas gêner ATAS.
  Le numéro de compte n'est jamais publié : il est lu dans %LOCALAPPDATA%\QodexLive\compte.txt et sert seulement de filtre local.
  PowerShell 5.1 (Windows) ou 7.
  Test local sans publication :  .\publier-vue-live.ps1 -Once -OutFile .\qodex-live.json
#>
param(
  [string]$OrdersCsv = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'KeyM2K_ordres_reels_session.csv'),
  [string]$Account = '',
  [string]$Start = '2027-01-04',
  [double]$FeePerSide = 0.82,
  [double]$PointValue = 5,
  [string]$GistId = '',
  [string]$TokenFile = (Join-Path $env:LOCALAPPDATA 'QodexLive\token.txt'),
  [string]$GistFile = 'qodex-live.json',
  [int]$IntervalSec = 60,
  [int]$IdleIntervalSec = 900,
  [switch]$Once,
  [string]$OutFile = ''
)
$ErrorActionPreference = 'Stop'
if (-not $Account) { $f = Join-Path $env:LOCALAPPDATA 'QodexLive\compte.txt'; if (Test-Path $f) { $Account = (Get-Content -Raw $f).Trim() } }
$ci = [Globalization.CultureInfo]::InvariantCulture
try { $tz = [TimeZoneInfo]::FindSystemTimeZoneById('Central Standard Time') } catch { $tz = [TimeZoneInfo]::FindSystemTimeZoneById('America/Chicago') }
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}

function Read-Shared([string]$path) {
  # Ouverture partagée : ATAS peut continuer d'écrire pendant la lecture.
  $fs = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]'ReadWrite, Delete')
  try { $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8, $true); return $sr.ReadToEnd() } finally { $fs.Dispose() }
}
function ToChicago([datetime]$utc) { [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::SpecifyKind($utc, 'Utc'), $tz) }
function R2([double]$x) { [math]::Round($x, 2) }

function Build-State {
  $nowUtc = [datetime]::UtcNow
  $nowCh = ToChicago $nowUtc
  $rows = New-Object Collections.Generic.List[object]
  if (Test-Path $OrdersCsv) {
    $lines = (Read-Shared $OrdersCsv) -split "`r?`n"
    $hdr = $lines[0].TrimStart([char]0xFEFF).Split(';')
    $ix = @{}; for ($i = 0; $i -lt $hdr.Length; $i++) { $ix[$hdr[$i]] = $i }
    foreach ($l in $lines[1..($lines.Length - 1)]) {
      if (-not $l) { continue }
      $c = $l.Split(';')
      if ($c.Length -lt $hdr.Length) { continue }        # ligne en cours d'écriture
      if ($Account -and $ix.ContainsKey('compte') -and $c[$ix['compte']] -ne $Account) { continue }
      $t = [datetime]::ParseExact($c[$ix['heure_utc']], 'yyyy-MM-dd HH:mm:ss.fff', $ci)
      $rows.Add([pscustomobject]@{
        t = ToChicago $t; ev = $c[$ix['evenement']]; role = $c[$ix['role']]; lib = $c[$ix['libelle']]
        dir = $(if ($c[$ix['sens']] -eq 'achat') { 1 } else { -1 }); qty = [int]$c[$ix['quantite']]; kind = $c[$ix['type']]
        px = [double]::Parse($c[$ix['prix_ordre']], $ci); qx = [int]$c[$ix['quantite_exec']]; pxx = [double]::Parse($c[$ix['prix_exec']], $ci)
        contrat = $c[$ix['contrat']]
      })
    }
  }
  # FIFO contrat par contrat sur toutes les exécutions (la position peut passer la nuit).
  $lots = New-Object Collections.Generic.List[object]
  $trades = New-Object Collections.Generic.List[object]
  $n = 0
  foreach ($r in $rows) {
    if ($r.ev -ne 'execution') { continue }
    $n++
    for ($k = 0; $k -lt $r.qx; $k++) {
      if ($lots.Count -gt 0 -and $lots[0].dir -ne $r.dir) {
        $e = $lots[0]; $lots.RemoveAt(0)
        $last = $(if ($trades.Count) { $trades[$trades.Count - 1] } else { $null })
        if ($last -and $last.eid -eq $e.id -and $last.xid -eq $n) { $last.ctr++; continue }
        $trades.Add([pscustomobject]@{ eid = $e.id; xid = $n; dir = $e.dir; ctr = 1; te = $e.t; pe = $e.px; le = $e.lib; tx = $r.t; px = $r.pxx; lx = $r.lib })
      } else { $lots.Add([pscustomobject]@{ id = $n; dir = $r.dir; px = $r.pxx; t = $r.t; lib = $r.lib }) }
    }
  }
  $out = foreach ($tr in $trades) {
    $brut = $tr.dir * ($tr.px - $tr.pe) * $PointValue * $tr.ctr
    [pscustomobject]@{
      jour = $tr.tx.ToString('yyyy-MM-dd'); sens = $(if ($tr.dir -gt 0) { 'long' } else { 'short' }); contrats = $tr.ctr
      entree = $tr.te.ToString('HH:mm:ss'); prix_entree = $tr.pe; signal_entree = $tr.le
      sortie = $tr.tx.ToString('HH:mm:ss'); prix_sortie = $tr.px; signal_sortie = $tr.lx
      brut = R2 $brut; net = R2 ($brut - 2 * $FeePerSide * $tr.ctr)
    }
  }
  $out = @($out)
  # Séance affichée : aujourd'hui (Chicago) s'il y a de l'activité, sinon la dernière séance avec activité.
  $today = $nowCh.ToString('yyyy-MM-dd')
  $actDays = @($rows | ForEach-Object { $_.t.ToString('yyyy-MM-dd') } | Sort-Object -Unique)
  $session = $(if ($actDays -contains $today -or $actDays.Count -eq 0) { $today } else { $actDays[-1] })
  $sesTrades = @($out | Where-Object { $_.jour -eq $session })
  # Position ouverte
  $pos = 0; $sum = 0.0
  foreach ($l in $lots) { $pos += $l.dir; $sum += $l.px }
  $position = [ordered]@{ contrats = $pos; prix_moyen = $(if ($lots.Count) { R2 ($sum / $lots.Count) } else { $null }); depuis = $(if ($lots.Count) { $lots[0].t.ToString('yyyy-MM-dd HH:mm:ss') } else { $null }) }
  # Ordres en attente (envoyés, ni terminés ni refusés)
  $pend = [ordered]@{}
  foreach ($r in $rows) {
    $key = '{0}|{1}|{2}|{3}|{4}|{5}' -f $r.lib, $r.role, $r.dir, $r.kind, $r.px, $r.qty
    if ($r.ev -eq 'envoi') { $pend[$key] = $r } elseif ($r.ev -eq 'fin' -or $r.ev -like 'refus*') { $pend.Remove($key) }
  }
  $pending = @(foreach ($p in $pend.Values) { if ($p.t.ToString('yyyy-MM-dd') -eq $today) { [ordered]@{ heure = $p.t.ToString('HH:mm:ss'); sens = $(if ($p.dir -gt 0) { 'achat' } else { 'vente' }); quantite = $p.qty; type = $p.kind; prix = $p.px; signal = $p.lib; role = $p.role } } })
  # Journal du jour (derniers événements)
  $events = @($rows | Where-Object { $_.t.ToString('yyyy-MM-dd') -eq $session } | Select-Object -Last 30 | ForEach-Object {
      [ordered]@{ heure = $_.t.ToString('HH:mm:ss'); evenement = ($_.ev -replace '^refus.*', 'refus'); sens = $(if ($_.dir -gt 0) { 'achat' } else { 'vente' }); quantite = $_.qty; type = $_.kind; prix = $(if ($_.ev -eq 'execution') { $_.pxx } else { $_.px }); signal = $_.lib } })
  # Historique par jour depuis $Start
  $days = @($out | Where-Object { $_.jour -ge $Start } | Group-Object jour | Sort-Object Name | ForEach-Object {
      $b = ($_.Group | Measure-Object brut -Sum).Sum; $ne = ($_.Group | Measure-Object net -Sum).Sum
      $c = ($_.Group | Measure-Object contrats -Sum).Sum
      [ordered]@{ jour = $_.Name; trades = [int]$c; brut = R2 $b; net = R2 $ne } })
  $sb = ($sesTrades | Measure-Object brut -Sum).Sum; $sn = ($sesTrades | Measure-Object net -Sum).Sum
  $contract = $(if ($rows.Count) { $rows[$rows.Count - 1].contrat } else { '' })
  [ordered]@{
    version = 1
    genere_utc = $nowUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
    genere_chicago = $nowCh.ToString('yyyy-MM-dd HH:mm:ss')
    dernier_evenement_chicago = $(if ($rows.Count) { $rows[$rows.Count - 1].t.ToString('yyyy-MM-dd HH:mm:ss') } else { $null })
    journal_trouve = [bool](Test-Path $OrdersCsv)
    instrument = $contract
    frais_par_cote = $FeePerSide; valeur_point = $PointValue; debut = $Start
    seance = [ordered]@{ jour = $session; trades = [int](($sesTrades | Measure-Object contrats -Sum).Sum); brut = R2 $sb; net = R2 $sn
      gagnants = @($sesTrades | Where-Object { $_.brut -gt 0 }).Count; perdants = @($sesTrades | Where-Object { $_.brut -lt 0 }).Count }
    position = $position
    ordres_en_attente = $pending
    trades = $sesTrades
    journal = $events
    jours = $days
  }
}

function In-Session {
  $ch = ToChicago ([datetime]::UtcNow)
  if ($ch.DayOfWeek -eq 'Saturday' -or $ch.DayOfWeek -eq 'Sunday') { return $false }
  $m = $ch.Hour * 60 + $ch.Minute
  return ($m -ge 8 * 60 -and $m -le 16 * 60 + 15)
}

function Publish([string]$json) {
  if ($OutFile) { [IO.File]::WriteAllText($OutFile, $json, (New-Object Text.UTF8Encoding($false))); return }
  if (-not $GistId) { throw 'GistId manquant' }
  $token = (Get-Content -Raw $TokenFile).Trim()
  $body = @{ files = @{ $GistFile = @{ content = $json } } } | ConvertTo-Json -Depth 5 -Compress
  $h = @{ Authorization = "Bearer $token"; Accept = 'application/vnd.github+json'; 'User-Agent' = 'qodex-live'; 'X-GitHub-Api-Version' = '2022-11-28' }
  Invoke-RestMethod -Method Patch -Uri "https://api.github.com/gists/$GistId" -Headers $h -Body ([Text.Encoding]::UTF8.GetBytes($body)) -ContentType 'application/json; charset=utf-8' -TimeoutSec 30 | Out-Null
}

$logDir = Join-Path $env:LOCALAPPDATA 'QodexLive'
if (-not (Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir | Out-Null }
$log = Join-Path $logDir 'publier.log'
while ($true) {
  try {
    $state = Build-State
    Publish ($state | ConvertTo-Json -Depth 6 -Compress)
  } catch {
    Add-Content -Path $log -Value ("{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $_.Exception.Message)
    if ($Once) { throw }
  }
  if ($Once) { break }
  Start-Sleep -Seconds $(if (In-Session) { $IntervalSec } else { $IdleIntervalSec })
}
