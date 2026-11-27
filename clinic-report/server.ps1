$ErrorActionPreference = 'Stop'
$root = 'C:\yTemp\claude\9d8b8ec41607c6a7\395a7f39-76b6-47f9-af5c-bf47bc7483ce\scratchpad'
$bin = 'D:\Sours\eghis2.0\eGhisSolution\bin'
[System.Reflection.Assembly]::LoadFrom("$bin\Npgsql.dll") | Out-Null

function Invoke-Sql([string]$Sql) {
  $k = Get-ItemProperty 'HKLM:\SOFTWARE\WOW6432Node\MccClinic\Setting' -ErrorAction SilentlyContinue
  if (-not $k) { $k = Get-ItemProperty 'HKLM:\SOFTWARE\MccClinic\Setting' }
  $cs = "Host=$($k.DB_IP);Port=$($k.DB_PORT);Username=$($k.DB_ID);Password=$($k.DB_PW);Database=postgres;Timeout=10;CommandTimeout=60"
  $c = New-Object Npgsql.NpgsqlConnection($cs); $c.Open()
  $ro = $c.CreateCommand(); $ro.CommandText = 'SET default_transaction_read_only = on'; $ro.ExecuteNonQuery() | Out-Null
  $cmd = $c.CreateCommand(); $cmd.CommandText = $Sql
  $r = $cmd.ExecuteReader(); $rows = @()
  while ($r.Read()) { $o = [ordered]@{}; for ($i = 0; $i -lt $r.FieldCount; $i++) { $v = $r.GetValue($i); if ($v -is [DBNull]) { $v = $null }; $o[$r.GetName($i)] = $v }; $rows += [pscustomobject]$o }
  $r.Close(); $c.Close(); return ,$rows
}

function Get-Report {
  # aggregate-only queries, no patient identifiers. target month = previous month
  $target = (Get-Date).ToString('yyyyMM')
  $monthly = Invoke-Sql "select substr(clinic_ymd,1,6) ym, count(*) visits, count(distinct ptnt_no) patients from h1opdin where clinic_ymd >= (to_char(now() - interval '8 months','YYYYMM') || '01') and clinic_ymd <= to_char(now(),'YYYYMMDD') group by 1 order by 1"
  $top = Invoke-Sql "select d.diag_nm as name, count(*) as n from h2opd_ptnt_diag d join h1opdin i on i.recept_no=d.recept_no where substr(i.clinic_ymd,1,6)='$target' and d.ro_diag_gb is distinct from '1' group by 1 having count(*) >= 10 order by 2 desc limit 10"
  $dow = Invoke-Sql "select extract(dow from to_date(clinic_ymd,'YYYYMMDD'))::int dow, count(*) n from h1opdin where substr(clinic_ymd,1,6)='$target' group by 1 order by 1"
  return @{ targetMonth = $target; monthly = $monthly; top = $top; dow = $dow }
}

function Get-News([string]$q) {
  $u = 'https://news.google.com/rss/search?q=' + [uri]::EscapeDataString($q) + '&hl=ko&gl=KR&ceid=KR:ko'
  $resp = Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 10
  $xml = [xml]([System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()))
  $raw = @($xml.rss.channel.item) | Where-Object { $_ }
  $items = @($raw | Select-Object -First 3 | ForEach-Object { @{ title = $_.title; link = $_.link; source = $_.source.'#text'; pubDate = $_.pubDate } })
  return @{ query = $q; items = $items }
}

function Get-Trend([string]$q) {
  # monthly news mention count via Google News RSS date operators (cap ~100 per query)
  $out = @()
  for ($m = 4; $m -ge 0; $m--) {
    $start = (Get-Date -Day 1).AddMonths(-$m)
    $end = $start.AddMonths(1)
    $qq = "$q after:" + $start.ToString('yyyy-MM-dd') + " before:" + $end.ToString('yyyy-MM-dd')
    $u = 'https://news.google.com/rss/search?q=' + [uri]::EscapeDataString($qq) + '&hl=ko&gl=KR&ceid=KR:ko'
    $n = 0
    try {
      $resp = Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 10
      $xml = [xml]([System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()))
      $n = @($xml.rss.channel.item | Where-Object { $_ }).Count
    } catch { $n = -1 }
    $out += @{ ym = $start.ToString('yyyyMM'); count = $n }
  }
  return @{ query = $q; months = $out }
}

function Get-MonthDx([string]$ym) {
  if ($ym -notmatch '^\d{6}$') { throw 'bad month format' }
  $dx = Invoke-Sql "select d.diag_nm as name, count(*) as n from h2opd_ptnt_diag d join h1opdin i on i.recept_no=d.recept_no where substr(i.clinic_ymd,1,6)='$ym' and d.ro_diag_gb is distinct from '1' group by 1 having count(*) >= 10 order by 2 desc limit 8"
  $v = Invoke-Sql "select count(*) as visits from h1opdin where substr(clinic_ymd,1,6)='$ym'"
  return @{ ym = $ym; visits = @($v)[0].visits; items = $dx }
}

function Get-Hours {
  # visit counts by weekday and hour over the previous 3 full months (aggregate only)
  $rows = Invoke-Sql "select extract(dow from to_date(clinic_ymd,'YYYYMMDD'))::int as dow, substr(clinic_time,1,2) as hr, count(*) as n from h1opdin where clinic_ymd >= to_char(date_trunc('month', now()),'YYYYMMDD') and clinic_ymd < to_char(date_trunc('month', now()) + interval '1 month','YYYYMMDD') and length(clinic_time) >= 2 group by 1,2 order by 1,2"
  $range = Invoke-Sql "select to_char(date_trunc('month', now()),'YYYYMM') as from_ym, to_char(date_trunc('month', now()),'YYYYMM') as to_ym"
  return @{ range = @($range)[0]; cells = $rows }
}

function Get-Cells {
  # per weekday x hour: sex / age band / dept counts and fee totals (aggregate only, last full month)
  $w = "i.clinic_ymd >= to_char(date_trunc('month', now()),'YYYYMMDD') and i.clinic_ymd < to_char(date_trunc('month', now()) + interval '1 month','YYYYMMDD') and length(i.clinic_time) >= 2"
  $dx = "extract(dow from to_date(i.clinic_ymd,'YYYYMMDD'))::int as dow, substr(i.clinic_time,1,2) as hr"
  $pts = Invoke-Sql "select $dx, coalesce(nullif(p.sex,''),'?') as sex, case when p.birth_ymd ~ '^[0-9]{8}$' then least(6, greatest(0, (cast(substr(i.clinic_ymd,1,4) as int) - cast(substr(p.birth_ymd,1,4) as int)) / 10)) else -1 end as age, coalesce(nullif((select max(d.dept_nm) from hz_mst_dept d where d.dept_cd=i.dept_cd),''), nullif(i.dept_cd,''), '?') as dept, count(*) as n from h1opdin i left join hz_mst_ptnt p on p.ptnt_no=i.ptnt_no where $w group by 1,2,3,4,5"
  $fee = Invoke-Sql "select $dx, sum(coalesce(nullif(o.base_amt,0), nullif(o.user_amt,0), nullif(o.use_amt,0), 0)) as tot, sum(case when o.edi_gb='01' then coalesce(nullif(o.base_amt,0), nullif(o.user_amt,0), nullif(o.use_amt,0), 0) else 0 end) as nonpay from h1opdin i join h2opd_doct_ord o on o.recept_no=i.recept_no and o.ord_ymd=i.clinic_ymd where $w group by 1,2"
  return @{ pts = $pts; fee = $fee }
}

function Get-Images([string]$q) {
  # free-licensed photos from Wikimedia Commons (no key); returns thumb url + credit
  if (-not $q) { return @{ items = @() } }
  $u = 'https://commons.wikimedia.org/w/api.php?action=query&format=json&generator=search&gsrnamespace=6&gsrlimit=24&prop=imageinfo&iiprop=url%7Cextmetadata%7Cmime&iiurlwidth=640&gsrsearch=' + [uri]::EscapeDataString($q + ' filetype:bitmap')
  $resp = Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 20 -UserAgent 'clinic-report-prototype/0.1'
  $j = [System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) | ConvertFrom-Json
  $out = @()
  if ($j.query -and $j.query.pages) {
    foreach ($p in ($j.query.pages.PSObject.Properties | ForEach-Object { $_.Value } | Sort-Object index)) {
      $ii = @($p.imageinfo)[0]; if (-not $ii) { continue }
      if ($ii.mime -notmatch 'image/(jpeg|png)') { continue }
      $m = $ii.extmetadata
      $lic = [string]$m.LicenseShortName.value
      if ($lic -notmatch '^(CC|Public|PD)') { continue }
      $txt = ([string]$p.title + ' ' + ([string]$m.ImageDescription.value) + ' ' + ([string]$m.Categories.value)).ToLower()
      if ($txt -match 'surg|wound|lesion|endoscop|x-ray|xray|radiograph|tomograph|\bct\b|\bmri\b|patholog|histolog|biops|rash|blood|vomit|stool|feces|faec|diarrh|infect|virus|viral|bacteri|microscop|patient|dead|corpse|autops|tumou?r|cancer|ulcer|swollen|swelling|abscess|scar|skin|genital|nude|naked|breast|baby|child|infant|kid|boy|girl|\bear\b|\beye|tongue|throat|teeth|dental|wart|disease|syndrome|clinical|diagram|chart|graph|\bmap\b|anatom|organ|injur|burn|bleed|sick|ill\b|hospital bed|icu|operation|specimen|culture|parasite|worm|larva|insect|mosquito|rat\b|rodent|dirty|garbage|waste|plug|electric| gin |alcohol|beer|wine|whisk|liquor|vodka|comic|cartoon|shock|weapon| gun |knife|cigarette|smok') { continue }
      $artist = ([string]$m.Artist.value) -replace '<[^>]+>', ''
      $out += @{ title = ($p.title -replace '^File:', ''); thumb = $ii.thumburl; page = $ii.descriptionurl; artist = $artist.Trim(); license = $lic }
    }
  }
  return @{ items = @($out | Select-Object -First 12) }
}

function Get-NonPay {
  # top non-covered order codes (edi_gb = 01) over the last 6 months; price = first non-zero of base/user/use amount
  $items = Invoke-Sql "select medfee_cd as code, max(medfee_nm) as name, count(*) as n, round(avg(nullif(coalesce(nullif(base_amt,0), nullif(user_amt,0), nullif(use_amt,0), 0),0))) as price from h2opd_doct_ord where ord_ymd >= to_char(date_trunc('month', now()),'YYYYMMDD') and ord_ymd < to_char(date_trunc('month', now()) + interval '1 month','YYYYMMDD') and edi_gb = '01' and coalesce(medfee_cd,'') <> '' group by medfee_cd order by 3 desc limit 50"
  return @{ months = 1; items = $items }
}

function Get-Strengthen {
  # SQL (contains non-ASCII regex) lives in a UTF-8 file next to this script
  $sql = [IO.File]::ReadAllText("$root\strengthen.sql", [Text.Encoding]::UTF8)
  return @{ cats = (Invoke-Sql $sql) }
}

function Start-NpayJob($near, [string]$key) {
  # background: per-clinic non-covered price lists for the nearest clinics, written progressively to npay.json
  if ($script:npayJobStarted) { return }
  $script:npayJobStarted = $true
  $out = "$root\npay.json"
  if (Test-Path $out) { Remove-Item $out -Force }
  $targets = @(@($near.items) | Sort-Object { [int]$_.distance } | Select-Object -First 15 | ForEach-Object { @{ ykiho = $_.ykiho; name = $_.name; distance = $_.distance } })
  $json = $targets | ConvertTo-Json -Depth 3
  Start-Job -ArgumentList $key, $json, $out -ScriptBlock {
    param($key, $json, $out)
    Add-Type -AssemblyName System.Net.Http
    $hc = New-Object System.Net.Http.HttpClient
    $hc.Timeout = [TimeSpan]::FromSeconds(40)
    $targets = @($json | ConvertFrom-Json)
    $clinics = @(); $done = 0
    foreach ($t in $targets) {
      $items = @(); $ok = $false
      for ($a = 0; $a -lt 5 -and -not $ok; $a++) {
        try {
          $u = "https://apis.data.go.kr/B551182/nonPaymentDamtInfoService/getNonPaymentItemHospDtlList?ServiceKey=$key&pageNo=1&numOfRows=1000&ykiho=" + [uri]::EscapeDataString($t.ykiho) + "&_type=json"
          $raw = [Text.Encoding]::UTF8.GetString($hc.GetAsync($u).Result.Content.ReadAsByteArrayAsync().Result)
          $j = $raw | ConvertFrom-Json
          if ([string]$j.response.header.resultCode -eq '00') {
            foreach ($it in @($j.response.body.items.item)) { if ($it -and [double]$it.curAmt -gt 0) { $items += @{ c = $it.npayCd; n = $it.npayKorNm; a = $it.yadmNpayCdNm; p = [int][double]$it.curAmt } } }
            $ok = $true
          }
        } catch {}
        if (-not $ok) { Start-Sleep -Seconds 2 }
      }
      $clinics += @{ name = $t.name; distance = $t.distance; ok = $ok; items = $items }
      $done++
      try { (@{ done = $done; total = $targets.Count; clinics = $clinics } | ConvertTo-Json -Depth 5) | Set-Content -Path $out -Encoding UTF8 } catch {}
    }
  } | Out-Null
}

function Get-Npay([string]$q) {
  if (-not $env:DATA_GO_KR_KEY) { return @{ needKey = $true } }
  $f = "$root\npay.json"
  if (-not (Test-Path $f)) { return @{ pending = $true; done = 0; total = 0 } }
  $d = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) | ConvertFrom-Json
  $list = @()
  foreach ($c in @($d.clinics)) {
    foreach ($it in @($c.items)) {
      if ($it -and (([string]$it.n).Contains($q) -or ([string]$it.a).Contains($q))) {
        $nm = [string]$it.a; if (-not $nm) { $nm = [string]$it.n }
        $list += @{ name = $c.name; item = $nm; price = [int]$it.p; nearby = $true; distance = $c.distance }
      }
    }
  }
  return @{ query = $q; done = $d.done; total = $d.total; okCount = @(@($d.clinics) | Where-Object { $_.ok }).Count; items = $list }
}

function Start-DeptJob([string]$key, [double]$lat, [double]$lng, [int]$radius) {
  if ($script:deptJobStarted) { return }
  $script:deptJobStarted = $true
  $out = "$root\depts.json"
  if (Test-Path $out) { Remove-Item $out -Force }
  Start-Job -ArgumentList $key, $lat, $lng, $radius, $out -ScriptBlock {
    param($key, $lat, $lng, $radius, $out)
    $codes = '01','02','03','04','05','06','07','08','09','10','11','12','13','14','15','16','21','23'
    $map = @{}; $failed = @(); $done = 0
    foreach ($c in $codes) {
      $ok = $false
      for ($t = 0; $t -lt 6 -and -not $ok; $t++) {
        try {
          $u = "http://apis.data.go.kr/B551182/hospInfoServicev2/getHospBasisList?ServiceKey=$key&pageNo=1&numOfRows=300&xPos=$lng&yPos=$lat&radius=$radius&clCd=31&dgsbjtCd=$c&_type=json"
          $resp = Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 30
          $j = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) | ConvertFrom-Json
          if ([string]$j.response.header.resultCode -eq '00') {
            foreach ($it in @($j.response.body.items.item)) { if ($it -and $it.ykiho) { if (-not $map.ContainsKey($it.ykiho)) { $map[$it.ykiho] = @() }; $map[$it.ykiho] += $c } }
            $ok = $true
          }
        } catch {}
        if (-not $ok) { Start-Sleep -Seconds 1 }
      }
      if (-not $ok) { $failed += $c }
      $done++
      try { (@{ ready = $false; map = $map; failed = $failed; done = $done; total = $codes.Count } | ConvertTo-Json -Depth 4) | Set-Content -Path $out -Encoding UTF8 } catch {}
    }
    (@{ ready = $true; map = $map; failed = $failed } | ConvertTo-Json -Depth 4) | Set-Content -Path $out -Encoding UTF8
  } | Out-Null
}

$script:geoCache = $null
function Get-Origin {
  if ($script:geoCache) { return $script:geoCache }
  $h = Invoke-Sql "select hosp_no, hosp_nm, addr from hz_mst_hosp where main_yn = 'Y' limit 1"
  if (-not $h -or @($h).Count -eq 0) { throw 'main hospital not found' }
  $h = @($h)[0]
  $u = 'https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=kr&q=' + [uri]::EscapeDataString($h.addr)
  $resp = Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 15 -UserAgent 'clinic-report-prototype/0.1'
  $g = [System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) | ConvertFrom-Json
  if (-not $g) { throw 'geocode failed' }
  $script:geoCache = @{ name = $h.hosp_nm; addr = $h.addr; lat = [double]$g[0].lat; lng = [double]$g[0].lon }
  return $script:geoCache
}

function Get-Nearby([int]$radius) {
  if ($script:nearCache -and $script:nearCache.radius -eq $radius -and ((Get-Date) - $script:nearAt).TotalMinutes -lt 30) { return $script:nearCache }
  $nf = "$root\nearby.json"
  if ((Test-Path $nf) -and (((Get-Date) - (Get-Item $nf).LastWriteTime).TotalHours -lt 24)) {
    $script:nearCache = [IO.File]::ReadAllText($nf, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $script:nearAt = Get-Date
    if ($script:nearCache.radius -eq $radius) { return $script:nearCache }
  }
  $o = Get-Origin
  $key = $env:DATA_GO_KR_KEY
  if (-not $key) { return @{ needKey = $true; origin = $o; radius = $radius } }
  if ($key -notmatch '%') { $key = [uri]::EscapeDataString($key) }
  $u = "http://apis.data.go.kr/B551182/hospInfoServicev2/getHospBasisList?ServiceKey=$key&pageNo=1&numOfRows=300&xPos=$($o.lng)&yPos=$($o.lat)&radius=$radius&clCd=31&_type=json"
  $j = $null
  for ($t = 0; $t -lt 3; $t++) {
    try {
      $resp = Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 45
      $j = [System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) | ConvertFrom-Json
      if ([string]$j.response.header.resultCode -eq '00') { break }
    } catch { if ($t -eq 2) { throw } }
    Start-Sleep -Seconds 3
  }
  if ([string]$j.response.header.resultCode -ne '00') { throw ('HIRA API error ' + $j.response.header.resultCode + ': ' + ([string]$j.response.header.resultMsg).Substring(0, [Math]::Min(80, ([string]$j.response.header.resultMsg).Length))) }
  $items = @($j.response.body.items.item) | Where-Object { $_ }
  $list = @($items | ForEach-Object { @{ ykiho = $_.ykiho; sido = [string]$_.sidoCd; sggu = [string]$_.sgguCd; name = $_.yadmNm; type = $_.clCdNm; addr = $_.addr; doctors = [int]$_.drTotCnt; lat = [double]$_.YPos; lng = [double]$_.XPos; distance = [int][double]$_.distance } })
  $script:nearCache = @{ needKey = $false; origin = $o; radius = $radius; total = [int]$j.response.body.totalCount; items = $list }
  $script:nearAt = Get-Date
  [IO.File]::WriteAllText($nf, ($script:nearCache | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding($false)))
  Start-DeptJob $key $o.lat $o.lng $radius
  return $script:nearCache
}

$script:RCACHE = @{}
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add('http://localhost:8765/')
$listener.Start()
Write-Host 'listening http://localhost:8765/'
while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  $path = $ctx.Request.Url.AbsolutePath
  $ckey = $ctx.Request.Url.PathAndQuery
  $cacheable = ($path -match '^/api/(report|news|trend|images|nearby|monthdx|cells|hours|nonpay|strengthen)$')
  $hit = $false
  if ($cacheable -and $script:RCACHE.ContainsKey($ckey) -and ((Get-Date) - $script:RCACHE[$ckey].t).TotalSeconds -lt 900) { $body = $script:RCACHE[$ckey].b; $type = 'application/json; charset=utf-8'; $hit = $true }
  try {
    if ($hit) { }
    elseif ($path -eq '/api/report') { $body = (Get-Report | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/news') { $qs = $ctx.Request.Url.Query; $q = ''; if ($qs -match '[?&]q=([^&]*)') { $q = [uri]::UnescapeDataString($Matches[1]) }; $body = (Get-News $q | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/trend') { $qs = $ctx.Request.Url.Query; $q = ''; if ($qs -match '[?&]q=([^&]*)') { $q = [uri]::UnescapeDataString($Matches[1]) }; $body = (Get-Trend $q | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/nearby') { $body = (Get-Nearby 1000 | ConvertTo-Json -Depth 6); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/monthdx') { $qs = $ctx.Request.Url.Query; $q = ''; if ($qs -match '[?&]ym=([^&]*)') { $q = $Matches[1] }; $body = (Get-MonthDx $q | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/images') { $qs = $ctx.Request.Url.Query; $q = ''; if ($qs -match '[?&]q=([^&]*)') { $q = [uri]::UnescapeDataString($Matches[1]) }; $body = (Get-Images $q | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/cells') { $body = (Get-Cells | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/hours') { $body = (Get-Hours | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/nonpay') { $body = (Get-NonPay | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/strengthen') { $body = (Get-Strengthen | ConvertTo-Json -Depth 5); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/npay') { $qs = $ctx.Request.Url.Query; $q = ''; if ($qs -match '[?&]q=([^&]*)') { $q = [uri]::UnescapeDataString($Matches[1]) }; $body = (Get-Npay $q | ConvertTo-Json -Depth 6); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/config') { $body = (@{ kakaoKey = $env:KAKAO_JS_KEY } | ConvertTo-Json); $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/api/depts') { $f = "$root\depts.json"; if (Test-Path $f) { $body = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) } else { $body = '{"ready":false}' }; $type = 'application/json; charset=utf-8' }
    elseif ($path -eq '/' -or $path -eq '/live.html') { $body = [IO.File]::ReadAllText("$root\live.html", [Text.Encoding]::UTF8); $type = 'text/html; charset=utf-8' }
    else { $ctx.Response.StatusCode = 404; $body = 'not found'; $type = 'text/plain' }
    if ($cacheable -and -not $hit -and $ctx.Response.StatusCode -eq 200) { $script:RCACHE[$ckey] = @{ t = (Get-Date); b = $body } }
  } catch { $ctx.Response.StatusCode = 500; $body = (@{ error = $_.Exception.Message } | ConvertTo-Json); $type = 'application/json; charset=utf-8' }
  # a client that disconnects mid-request must not kill the server
  try {
    $bytes = [Text.Encoding]::UTF8.GetBytes($body)
    $ctx.Response.ContentType = $type
    $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
  } catch {}
  try { $ctx.Response.Close() } catch {}
}
