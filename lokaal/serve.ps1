<#
  Mijn opvolging - lokale webserver (alleen voor deze pc)

  Wat dit doet
  - Deelt de bestanden van de add-in uit via https://localhost:<poort>/.
  - Luistert ALLEEN op 127.0.0.1 (deze pc). Vanaf het netwerk of internet is hij niet te bereiken.
  - Deelt alleen add-in-bestanden uit (html, js, css, json, png, svg, ico), geen mappen of andere bestanden.
  - Gebruikt een eigen certificaat voor "localhost" dat alleen voor jouw Windows-gebruiker geldt
    (geen beheerder nodig). De privesleutel is niet te exporteren.

  Gebruik
    start.cmd                                  (dubbelklik; houd het venster open)
    serve.ps1 -Autostart                       (start voortaan vanzelf bij inloggen, onzichtbaar)
    serve.ps1 -GeenAutostart                   (weer uit)
    serve.ps1 -Stop                            (stopt een draaiende server)
    serve.ps1 -Opruimen                        (verwijdert autostart en het certificaat)
#>
param(
  [int]$Port = 8443,
  [string]$Map = $PSScriptRoot,
  [switch]$Autostart,
  [switch]$GeenAutostart,
  [switch]$Stop,
  [switch]$Opruimen
)
$ErrorActionPreference = 'Stop'
$certNaam = 'Mijn opvolging localhost'
$runSleutel = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$runNaam = 'MijnOpvolgingServer'
$snelkoppeling = Join-Path ([Environment]::GetFolderPath('Startup')) 'Mijn opvolging server.lnk'
$startCmd = Join-Path ([Environment]::GetFolderPath('Startup')) 'Mijn opvolging server.cmd'

# Logbestand (handig als de server onzichtbaar start): %LOCALAPPDATA%\MijnOpvolging\server.log
$logMap = Join-Path $env:LOCALAPPDATA 'MijnOpvolging'
$logBestand = Join-Path $logMap 'server.log'
function Log($tekst) {
  try {
    if (-not (Test-Path $logMap)) { New-Item -ItemType Directory -Path $logMap -Force | Out-Null }
    Add-Content -Path $logBestand -Value ('{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $tekst)
  } catch { }
}
trap { Log ('FOUT: ' + $_.Exception.Message); Write-Host ('Fout: ' + $_.Exception.Message) -ForegroundColor Red; break }

function Stop-Server {
  Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='pwsh.exe'" |
    Where-Object { $_.CommandLine -like '*serve.ps1*' -and $_.ProcessId -ne $PID -and $_.CommandLine -notlike '*-Stop*' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force; Write-Host "Server gestopt (proces $($_.ProcessId))." }
}

if ($Stop) { Stop-Server; return }

if ($GeenAutostart -or $Opruimen) {
  if (Test-Path $snelkoppeling) { Remove-Item $snelkoppeling -Force }
  if (Test-Path $startCmd) { Remove-Item $startCmd -Force }
  Remove-ItemProperty -Path $runSleutel -Name $runNaam -ErrorAction SilentlyContinue
  Write-Host 'Automatisch starten staat uit.'
  else { Write-Host 'Automatisch starten stond al uit.' }
}
if ($Opruimen) {
  Stop-Server
  $eigen = @(Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.FriendlyName -eq $certNaam })
  foreach ($c in $eigen) {
    Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $c.Thumbprint } | ForEach-Object { Remove-Item $_.PSPath -Force; Write-Host 'Vertrouwd certificaat verwijderd.' }
    Remove-Item $c.PSPath -Force; Write-Host 'Eigen certificaat verwijderd.'
  }
  Write-Host 'Opgeruimd.'
}
if ($GeenAutostart -or $Opruimen) { return }

if ($Autostart) {
  # Kopieer de site naar een lokale map buiten OneDrive: bij het inloggen is een OneDrive-map soms nog niet beschikbaar.
  $site = Join-Path $env:LOCALAPPDATA 'MijnOpvolging\site'
  $bron = [System.IO.Path]::GetFullPath($Map).TrimEnd('\', '/')
  if ($bron -ne $site) {
    New-Item -ItemType Directory -Path (Join-Path $site 'assets') -Force | Out-Null
    foreach ($f in 'app.html', 'app.js', 'app.css', 'commands.html', 'index.html', 'version.json') {
      if (Test-Path (Join-Path $bron $f)) { Copy-Item (Join-Path $bron $f) $site -Force }
    }
    if (Test-Path (Join-Path $bron 'assets')) { Copy-Item (Join-Path $bron 'assets\*') (Join-Path $site 'assets') -Force }
    Copy-Item $PSCommandPath (Join-Path $site 'serve.ps1') -Force
    Write-Host 'Bestanden gekopieerd naar een lokale map (buiten OneDrive).'
  }
  $scriptPad = Join-Path $site 'serve.ps1'
  $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
  $argsTekst = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$scriptPad`" -Port $Port -Map `"$site`""
  # Startbestand (batch) in de Opstartmap: start de server onzichtbaar en sluit zichzelf direct weer af.
  if (Test-Path $snelkoppeling) { Remove-Item $snelkoppeling -Force }
  # De batch start via PowerShell een los, verborgen proces (Start-Process) en sluit zichzelf direct; de server hangt dus niet aan de batch.
  $argsBat = $argsTekst.Replace('"', '\"')
  $cmdTekst = "@echo off`r`n`"$psExe`" -NoProfile -WindowStyle Hidden -Command `"Start-Process -FilePath '$psExe' -WindowStyle Hidden -ArgumentList '$argsBat'`"`r`nexit`r`n"
  [System.IO.File]::WriteAllText($startCmd, $cmdTekst, [System.Text.Encoding]::ASCII)
  # Tweede startmethode (register Run-sleutel, geen beheerder nodig). Start een tweede kopie? Die stopt zelf als de poort bezet is.
  $runCmd = '"' + $psExe + '" ' + $argsTekst
  Set-ItemProperty -Path $runSleutel -Name $runNaam -Value $runCmd
  Write-Host ('Opstartbestand: ' + $startCmd + '  (bestaat: ' + (Test-Path $startCmd) + ')')
  Write-Host 'Ook ingesteld via het register (Run-sleutel).'
  Log "Automatisch starten aangezet voor $scriptPad (poort $Port)"

  Write-Host 'Automatisch starten staat aan: de server start voortaan onzichtbaar bij het inloggen.'
  $eigenCert = Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.FriendlyName -eq $certNaam } | Select-Object -First 1
  $isVertrouwd = $eigenCert -and (Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $eigenCert.Thumbprint })
  if (-not $isVertrouwd) {
    Write-Host 'Het certificaat is nog niet vertrouwd. Open eerst een keer start.cmd (kies "Ja" bij de vraag) en voer dit commando daarna opnieuw uit.' -ForegroundColor Yellow
    return
  }
  Stop-Server
  Start-Process -FilePath $psExe -ArgumentList $argsTekst -WindowStyle Hidden
  Log 'Server nu onzichtbaar gestart'
  Start-Sleep -Seconds 3
  $draait = $false
  try { $tcp = New-Object System.Net.Sockets.TcpClient; $tcp.Connect('127.0.0.1', $Port); $draait = $tcp.Connected; $tcp.Close() } catch { }
  if ($draait) { Write-Host "De server draait nu, onzichtbaar, op https://localhost:$Port/" -ForegroundColor Green }
  else { Write-Host 'De server is gestart maar antwoordt nog niet. Kijk in het logbestand: %LOCALAPPDATA%\MijnOpvolging\server.log' -ForegroundColor Yellow }
  return
}

# ---- controle van de map -------------------------------------------------
Log "Start (poort $Port, map $Map, gebruiker $env:USERNAME, pid $PID)"
$root = [System.IO.Path]::GetFullPath($Map).TrimEnd('\', '/')
if (-not (Test-Path (Join-Path $root 'app.html'))) {
  Write-Host "Kan app.html niet vinden in $root" -ForegroundColor Red
  Write-Host 'Zet serve.ps1 in dezelfde map als app.html, of geef de map mee met -Map.'
  return
}

# ---- certificaat voor localhost ------------------------------------------
$cert = Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.FriendlyName -eq $certNaam -and $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date).AddDays(30) } |
  Sort-Object NotAfter -Descending | Select-Object -First 1
if (-not $cert) {
  Write-Host 'Certificaat voor localhost aanmaken...'
  $cert = New-SelfSignedCertificate -Subject 'CN=localhost' -DnsName 'localhost' -FriendlyName $certNaam `
    -CertStoreLocation Cert:\CurrentUser\My -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 `
    -KeyExportPolicy NonExportable -KeyUsage DigitalSignature, KeyEncipherment `
    -TextExtension @('2.5.29.37={text}1.3.6.1.5.5.7.3.1') -NotAfter (Get-Date).AddYears(2)
}
$vertrouwd = Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $cert.Thumbprint }
if (-not $vertrouwd) {
  Write-Host ''
  Write-Host 'Windows vraagt zo om dit certificaat te vertrouwen. Kies "Ja".' -ForegroundColor Yellow
  Write-Host 'Het certificaat geldt alleen voor localhost op deze pc, voor jouw Windows-gebruiker.'
  $tmp = Join-Path $env:TEMP 'mijn-opvolging-localhost.cer'
  Export-Certificate -Cert $cert -FilePath $tmp | Out-Null
  Import-Certificate -FilePath $tmp -CertStoreLocation Cert:\CurrentUser\Root | Out-Null
  Remove-Item $tmp -Force
}

# ---- afhandeling van een verbinding (draait per verbinding in een eigen thread) --
$afhandeling = {
  param($client, $cert, $root, $port)
  $typen = @{ '.html' = 'text/html; charset=utf-8'; '.js' = 'application/javascript; charset=utf-8'; '.css' = 'text/css; charset=utf-8'
              '.json' = 'application/json; charset=utf-8'; '.png' = 'image/png'; '.svg' = 'image/svg+xml'; '.ico' = 'image/x-icon' }
  $tekst = @{ 200 = 'OK'; 400 = 'Bad Request'; 403 = 'Forbidden'; 404 = 'Not Found'; 405 = 'Method Not Allowed' }
  $ssl = $null
  try {
    $net = $client.GetStream()
    $net.ReadTimeout = 5000; $net.WriteTimeout = 5000
    $ssl = New-Object System.Net.Security.SslStream($net, $false)
    $ssl.AuthenticateAsServer($cert, $false, [System.Security.Authentication.SslProtocols]::Tls12, $false)

    function Stuur($status, $type, [byte[]]$inhoud, $alleenKop) {
      $kop = "HTTP/1.1 $status $($tekst[$status])`r`nContent-Type: $type`r`nContent-Length: $($inhoud.Length)`r`n" +
             "Cache-Control: no-cache`r`nX-Content-Type-Options: nosniff`r`nReferrer-Policy: no-referrer`r`nConnection: close`r`n`r`n"
      $b = [System.Text.Encoding]::ASCII.GetBytes($kop)
      $ssl.Write($b, 0, $b.Length)
      if (-not $alleenKop -and $inhoud.Length -gt 0) { $ssl.Write($inhoud, 0, $inhoud.Length) }
      $ssl.Flush()
    }
    function Fout($status) { Stuur $status 'text/plain; charset=utf-8' ([System.Text.Encoding]::UTF8.GetBytes("$status $($tekst[$status])")) $false }

    $buf = New-Object byte[] 16384
    $n = 0; $kop = $null
    while ($n -lt $buf.Length) {
      $r = $ssl.Read($buf, $n, $buf.Length - $n)
      if ($r -le 0) { break }
      $n += $r
      $t = [System.Text.Encoding]::ASCII.GetString($buf, 0, $n)
      $i = $t.IndexOf("`r`n`r`n")
      if ($i -ge 0) { $kop = $t.Substring(0, $i); break }
    }
    if (-not $kop) { return }

    $regels = $kop -split "`r`n"
    $delen = $regels[0] -split ' '
    if ($delen.Length -lt 2) { Fout 400; return }
    $methode = $delen[0].ToUpperInvariant(); $doel = $delen[1]
    if ($methode -ne 'GET' -and $methode -ne 'HEAD') { Fout 405; return }

    # Alleen verzoeken voor localhost (beschermt tegen "DNS rebinding")
    $host_ = ($regels | Where-Object { $_ -match '^(?i)host:' } | Select-Object -First 1)
    $host_ = if ($host_) { ($host_ -replace '^(?i)host:\s*', '').Trim().ToLowerInvariant() } else { '' }
    if ($host_ -ne "localhost:$port" -and $host_ -ne "127.0.0.1:$port") { Fout 403; return }

    $pad = [System.Uri]::UnescapeDataString(($doel -split '[?#]')[0])
    if ($pad -eq '/' -or $pad -eq '') { $pad = '/index.html' }
    if ($pad -match '[\x00-\x1f\\:]' -or $pad.Contains('..') -or -not $pad.StartsWith('/')) { Fout 403; return }
    $sep = [string][System.IO.Path]::DirectorySeparatorChar
    $volledig = [System.IO.Path]::GetFullPath((Join-Path $root ($pad.TrimStart('/').Replace('/', $sep))))
    if (-not $volledig.StartsWith($root + $sep, [System.StringComparison]::OrdinalIgnoreCase)) { Fout 403; return }
    $ext = [System.IO.Path]::GetExtension($volledig).ToLowerInvariant()
    if (-not $typen.ContainsKey($ext)) { Fout 403; return }
    if (-not [System.IO.File]::Exists($volledig)) { Fout 404; return }
    Stuur 200 $typen[$ext] ([System.IO.File]::ReadAllBytes($volledig)) ($methode -eq 'HEAD')
  }
  catch { }   # verbroken of verlopen verbinding: negeren
  finally {
    if ($ssl) { $ssl.Dispose() }
    $client.Close()
  }
}

# ---- server ---------------------------------------------------------------
try {
  $luisteraar = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
  $luisteraar.Start()
}
catch {
  Log "Kan niet luisteren op poort ${Port}: $($_.Exception.Message)"
  Write-Host "Kan niet luisteren op poort $Port. Draait de server al? ($($_.Exception.Message))" -ForegroundColor Red
  Write-Host 'Stop hem met: serve.ps1 -Stop   (of kies een andere poort met -Port).'
  return
}
$pool = [runspacefactory]::CreateRunspacePool(1, 8)
$pool.Open()
$taken = New-Object System.Collections.ArrayList

Log "Server draait op https://localhost:$Port/"
Write-Host ''
Write-Host "Mijn opvolging draait op https://localhost:$Port/  (alleen op deze pc)" -ForegroundColor Green
Write-Host "Test in Edge:  https://localhost:$Port/app.html?mode=read"
Write-Host 'Laat dit venster open. Sluiten (of Ctrl+C) stopt de server.'
Write-Host ''

try {
  while ($true) {
    $client = $luisteraar.AcceptTcpClient()
    $ps = [powershell]::Create()
    $ps.RunspacePool = $pool
    [void]$ps.AddScript($afhandeling).AddArgument($client).AddArgument($cert).AddArgument($root).AddArgument($Port)
    [void]$taken.Add([pscustomobject]@{ Ps = $ps; Hendel = $ps.BeginInvoke() })
    foreach ($t in @($taken | Where-Object { $_.Hendel.IsCompleted })) {
      try { $t.Ps.EndInvoke($t.Hendel) } catch { }
      $t.Ps.Dispose(); $taken.Remove($t)
    }
  }
}
finally {
  $luisteraar.Stop()
  $pool.Close()
}
