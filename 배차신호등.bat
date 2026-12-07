<# :
@echo off
set "SELF=%~f0"
start "" conhost.exe --headless powershell -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -Command "iex ([IO.File]::ReadAllText($env:SELF,[Text.Encoding]::UTF8))"
exit /b
#>
# ===== 배차 신호등 - 바탕화면 위젯 =====
$ErrorActionPreference = 'Stop'
$Dir  = Split-Path -Parent $env:SELF
$LogF = Join-Path $Dir 'signal_error.txt'
try {
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
Add-Type -Namespace BS -Name Win -MemberDefinition @'
[DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
[DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr h, int idx);
[DllImport("user32.dll")] public static extern int SetWindowLong(IntPtr h, int idx, int val);
'@

$mutex = New-Object Threading.Mutex($false, 'BaechaSignalDeskWidget')
$mine = $false
try { $mine = $mutex.WaitOne(0) } catch { $mine = $true }
if (-not $mine) {
    [void][Windows.MessageBox]::Show('배차 신호등 위젯이 이미 바탕화면에 떠 있습니다.', '배차 신호등')
    return
}

# API 키는 코드에 넣지 않는다. 같은 폴더의 api_keys.json 에 각자 발급받은 키를 적는다.
$KmaKey = ''; $ExKey = ''; $OilKey = ''
$KeyF = Join-Path $Dir 'api_keys.json'
if (Test-Path -LiteralPath $KeyF) {
    try {
        $kj = Get-Content -LiteralPath $KeyF -Raw -Encoding UTF8 | ConvertFrom-Json
        $KmaKey = "$($kj.kma)"; $ExKey = "$($kj.ex)"; $OilKey = "$($kj.oil)"
    } catch {}
}
$OilCsv = Join-Path $Dir '배차신호등_유가기록.csv'
$Csv    = Join-Path $Dir '배차신호등_통행량기록.csv'
$CfgF   = Join-Path $Dir 'signal_settings.json'
$Lnk    = Join-Path ([Environment]::GetFolderPath('Startup')) 'BaechaSignalWidget.lnk'
$DOW    = '일','월','화','수','목','금','토'
$DAYNAME = '오늘', '내일', '모레'

# ---------- 설정 ----------
$global:Cfg = @{ ton = '1'; lp = 'cap'; r = '0'; arr = 'ik'; hw = 'fork'; late = 'day'; scale = '100'; opac = '100'; left = -1; top = -1; day = '0' }
$firstRun = -not (Test-Path -LiteralPath $CfgF)
if (-not $firstRun) {
    try {
        $o = Get-Content -LiteralPath $CfgF -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($k in @($global:Cfg.Keys)) { if ($null -ne $o.$k) { $global:Cfg[$k] = $o.$k } }
    } catch {}
}
function Save-Cfg {
    try { [IO.File]::WriteAllText($CfgF, (ConvertTo-Json -InputObject $global:Cfg), (New-Object Text.UTF8Encoding($false))) } catch {}
}
function Set-AutoStart($on) {
    if ($on) {
        $sc = (New-Object -ComObject WScript.Shell).CreateShortcut($Lnk)
        $sc.TargetPath = $env:SELF
        $sc.WorkingDirectory = $Dir
        $sc.WindowStyle = 7
        $sc.Save()
    } elseif (Test-Path -LiteralPath $Lnk) { Remove-Item -LiteralPath $Lnk -Force }
}
if ($firstRun) { try { Set-AutoStart $true } catch {} }
if ("$($global:Cfg.ton)" -eq '5') { $global:Cfg.ton = '11' }
if ("$($global:Cfg.r)" -in '1b', '2b') { $global:Cfg.r = 'ys' }

# ---------- 점수 규칙 ----------
$HOL = @{
 '2026-01-01'='신정';'2026-02-16'='설날';'2026-02-17'='설날';'2026-02-18'='설날';'2026-03-01'='삼일절';'2026-03-02'='대체휴일'
 '2026-05-05'='어린이날';'2026-05-24'='부처님오신날';'2026-05-25'='대체휴일';'2026-06-03'='지방선거';'2026-06-06'='현충일'
 '2026-08-15'='광복절';'2026-08-17'='대체휴일';'2026-09-24'='추석';'2026-09-25'='추석';'2026-09-26'='추석'
 '2026-10-03'='개천절';'2026-10-05'='대체휴일';'2026-10-09'='한글날';'2026-12-25'='성탄절'
 '2027-01-01'='신정';'2027-02-06'='설날';'2027-02-07'='설날';'2027-02-08'='설날';'2027-02-09'='대체휴일';'2027-03-01'='삼일절'
 '2027-05-05'='어린이날';'2027-05-13'='부처님오신날';'2027-06-06'='현충일';'2027-08-15'='광복절';'2027-08-16'='대체휴일'
 '2027-09-14'='추석';'2027-09-15'='추석';'2027-09-16'='추석';'2027-10-03'='개천절';'2027-10-04'='대체휴일'
 '2027-10-09'='한글날';'2027-10-11'='대체휴일';'2027-12-25'='성탄절';'2027-12-27'='대체휴일'
}
$MYEONG = @($HOL.Keys | Where-Object { $HOL[$_] -match '설날|추석' } | Sort-Object)
$REGION = @{ '0' = @(0, '수도권'); '1' = @(0, '충청권'); '2' = @(0, '강원권'); 'ys' = @(0, '경상권'); 'hn' = @(0, '전라권'); '3' = @(0, '제주·도서·산간'); '1b' = @(0, '경상권'); '2b' = @(0, '경상권') }
$LOAD = @{ cap = @('capital', 'cap', '수도권'); cc = @('chungcheong', 'cc', '충청권'); gw = @('gangwon', 'gw', '강원권'); ys = @('busan', 'yh', '영남권'); hn = @('gwangju', 'yh', '호남권'); jj = @('jeju', 'jj', '제주') }
$FAM  = @{ '0' = 'cap'; '1' = 'cc'; '2' = 'gw'; 'ys' = 'yh'; 'hn' = 'yh'; '3' = 'jj'; '1b' = 'yh'; '2b' = 'yh' }
$TON  = @{ '1' = '1톤'; '5' = '2.5~5톤'; '11' = '5~11톤' }
$RPTS = @{ '0' = @(); '1' = @('chungcheong'); '2' = @('gangwon'); 'ys' = @('busan'); 'hn' = @('gwangju'); '3' = @('jeju'); '1b' = @('busan'); '2b' = @('busan') }
$global:WX = $null
$global:TR = @()
$global:OIL = @()
$global:OilNow = $null
$global:OilMonth = $null
$global:SnowPrev = $null
$global:Busy = $false

function Get-DayDiff($a, $b) { return ([datetime]::ParseExact($a, 'yyyy-MM-dd', $null) - [datetime]::ParseExact($b, 'yyyy-MM-dd', $null)).TotalDays }
function Get-WxDays($k) {
    # 상차지 + 하차지 지점들의 해당 날짜 예보 목록
    $out = @()
    if (-not $global:WX) { return $out }
    $ids = @($LOAD[$global:Cfg.lp][0]) + @($RPTS[$global:Cfg.r])
    foreach ($id in $ids) {
        $pt = $global:WX.points[$id]
        if ($pt -and $pt.days -and $pt.days[$k]) { $out += @{ name = $pt.name; d = $pt.days[$k] } }
    }
    return $out
}
function Get-TrafficInfo {
    $t = @($global:TR)
    if ($t.Count -eq 0) { return $null }
    $last = $t[0]
    $same = @()
    for ($i = 1; $i -lt $t.Count; $i++) { if ($t[$i].dow -eq $last.dow -and $t[$i].hour -eq $last.hour -and $t[$i].truck -gt 0) { $same += $t[$i] } }
    if ($same.Count -lt 2) { return @{ last = $last; ratio = $null; n = $same.Count } }
    $avg = ($same | ForEach-Object { $_.truck } | Measure-Object -Average).Average
    return @{ last = $last; ratio = ($last.truck / $avg); n = $same.Count }
}
function Get-DayK($d) { return $d.ToString('yyyy-MM-dd') }
# 점수가 높을수록 배차가 어렵다. 아래 값은 예시이니 각자 업무에 맞게 고쳐 쓴다.
$CALRULE = @{ sun = 3; mon = 1; sat = 2; nh = 2; pre = 4; peak = 2; post = 2; postwk = 1; ms = 1; me = 2 }
$RLABEL = @{
    sun = '일요일 상차'; mon = '월요일 상차'; sat = '토요일 상차'; ms = '월초 (1~7일)'; me = '월말 (24일~)'; nh = '다음날 공휴일'
    pre = '명절 직전 3일'; post = '명절 끝나고 2일'; postwk = '명절 끝나고 1주'; peak = '명절 전 성수기'
}
function Get-Cls { if ("$($global:Cfg.ton)" -eq '1') { return 'small' } return 'big' }

function Get-CalFactors($day) {
    # 그날에 해당하는 날짜 요인 이름 목록
    $k = Get-DayK $day; $dw = [int]$day.DayOfWeek
    $tags = @()
    if ($dw -eq 0) { $tags += 'sun' }
    if ($dw -eq 1) { $tags += 'mon' }
    if ($dw -eq 6) { $tags += 'sat' }
    if ($day.Day -le 7) { $tags += 'ms' } elseif ($day.Day -ge 24) { $tags += 'me' }
    if ($HOL.ContainsKey((Get-DayK $day.AddDays(1))) -and -not $HOL.ContainsKey($k)) { $tags += 'nh' }
    # 명절: 연휴(설·추석) 묶음별 첫날·마지막날
    $groups = @(); $cur = $null
    foreach ($m in $MYEONG) {
        $dt = [datetime]::ParseExact($m, 'yyyy-MM-dd', $null)
        if ($cur -and ($dt - $cur.last).TotalDays -le 1) { $cur.last = $dt } else { $cur = @{ first = $dt; last = $dt }; $groups += $cur }
    }
    foreach ($g in $groups) {
        $toFirst = ($g.first - $day).TotalDays; $fromLast = ($day - $g.last).TotalDays
        if ($toFirst -ge 1 -and $toFirst -le 3) { $tags += 'pre' }
        elseif ($toFirst -ge 4 -and $toFirst -le 14) { $tags += 'peak' }
        if ($fromLast -ge 1 -and $fromLast -le 2) { $tags += 'post' }
        elseif ($fromLast -ge 3 -and $fromLast -le 7) { $tags += 'postwk' }
    }
    return $tags
}

function Get-Score($day) {
    if (-not $day) { $day = (Get-Date).Date }
    $c = $global:Cfg
    $k = Get-DayK $day
    $big = ((Get-Cls) -eq 'big')
    $f = New-Object Collections.ArrayList
    $warn = New-Object Collections.ArrayList

    # 1. 날짜
    if ($HOL.ContainsKey($k)) { [void]$warn.Add("공휴일 ($($HOL[$k]))") }
    foreach ($tag in @(Get-CalFactors $day)) {
        if (-not $CALRULE.ContainsKey($tag)) { continue }
        $lab = $RLABEL[$tag]
        if ($tag -in 'pre', 'post', 'postwk', 'peak') {
            $near = $MYEONG | Where-Object { [math]::Abs(([datetime]::ParseExact($_, 'yyyy-MM-dd', $null) - $day).TotalDays) -le 15 } | Select-Object -First 1
            if ($near) { $lab = $lab.Replace('명절', $HOL[$near]) }
        }
        [void]$f.Add(@{ p = $CALRULE[$tag]; t = $lab })
    }

    # 2. 날씨
    $rmax = 0.0; $smax = 0.0; $rname = ''; $sname = ''
    foreach ($x in @(Get-WxDays $k)) {
        if ($null -ne $x.d.rn -and $x.d.rn -gt $rmax) { $rmax = [double]$x.d.rn; $rname = $x.name }
        if ($null -ne $x.d.sn -and $x.d.sn -gt $smax) { $smax = [double]$x.d.sn; $sname = $x.name }
    }
    if ($rmax -ge 30) { [void]$f.Add(@{ p = 2; t = "$rname 비 $([int]$rmax)mm 예보" }) }
    if ($smax -ge 1) { [void]$f.Add(@{ p = 3; t = "$sname 눈 $([int]$smax)cm 예보" }) }
    if ($global:SnowPrev -and $day -eq (Get-Date).Date -and $global:SnowPrev[$LOAD[$c.lp][0]]) {
        [void]$f.Add(@{ p = 2; t = "$($LOAD[$c.lp][2]) 어제 눈" })
    }

    # 3. 지역·상하차 방식
    if ("$($c.r)" -in '2', 'hn', '3') { [void]$f.Add(@{ p = 2; t = "$($REGION[$c.r][1]) 하차" }) }
    if ($c.hw -eq 'parcel') { [void]$f.Add(@{ p = 2; t = '택배' }) }
    elseif ($big -and $c.hw -eq 'hand') { [void]$f.Add(@{ p = 2; t = '수작업 상하차' }) }

    $total = 0
    foreach ($x in $f) { $total += [int]$x.p }
    if ($total -ge 6) { $s = 'bad' } elseif ($total -ge 3) { $s = 'mid' } else { $s = 'good' }
    return @{ s = $s; total = $total; f = $f; warn = $warn; ti = (Get-TrafficInfo) }
}

# ---------- 자료 받기 (뒤에서 따로 실행) ----------
$FetchSrc = @'
param($KmaKey, $ExKey, $Csv, $OilKey, $OilCsv)
$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
$Days = '일','월','화','수','목','금','토'
$now = Get-Date
$out = @{ wx = $null; tr = @(); failed = @(); trErr = ''; oil = @(); oilNow = $null; oilErr = ''; oilMonth = $null; snowPrev = $null }

# A. 기상청 단기예보 (발표 02,05,08,11,14,17,20,23시 + 10분)
$latest = $null
foreach ($h in 23,20,17,14,11,8,5,2) {
    if (($now.Hour * 60 + $now.Minute) -ge ($h * 60 + 10)) { $latest = @{ d = $now.ToString('yyyyMMdd'); t = ('{0:00}00' -f $h) }; break }
}
if (-not $latest) { $latest = @{ d = $now.AddDays(-1).ToString('yyyyMMdd'); t = '2300' } }
$bases = @()
if ($latest.d -eq $now.ToString('yyyyMMdd') -and $latest.t -ne '0200') { $bases += @{ d = $latest.d; t = '0200' } }
$bases += $latest
$points = @(
    @{ id = 'capital';     name = '수도권';     nx = 60; ny = 127 },
    @{ id = 'chungcheong'; name = '충청(대전)'; nx = 67; ny = 100 },
    @{ id = 'gangwon';     name = '강원(춘천)'; nx = 73; ny = 134 },
    @{ id = 'busan';       name = '부산';       nx = 98; ny = 76 },
    @{ id = 'gwangju';     name = '광주';       nx = 58; ny = 74 },
    @{ id = 'jeju';        name = '제주';       nx = 52; ny = 38 }
)
$today = $now.ToString('yyyyMMdd')
$wxPts = @{}
foreach ($p in $points) {
    $map = @{}
    $ok = $false
    foreach ($b in $bases) {
        try {
            $u = "https://apis.data.go.kr/1360000/VilageFcstInfoService_2.0/getVilageFcst?serviceKey=$KmaKey&pageNo=1&numOfRows=1000&dataType=JSON&base_date=$($b.d)&base_time=$($b.t)&nx=$($p.nx)&ny=$($p.ny)"
            $res = Invoke-RestMethod -Uri $u -TimeoutSec 30
            if ([string]$res.response.header.resultCode -eq '00') {
                foreach ($it in $res.response.body.items.item) { $map["$($it.fcstDate)|$($it.fcstTime)|$($it.category)"] = [string]$it.fcstValue }
                if ($b.t -eq $latest.t) { $ok = $true }
            }
        } catch {}
    }
    if (-not $ok) { $out.failed += $p.name; continue }
    $agg = @{}
    foreach ($e in $map.GetEnumerator()) {
        $k = $e.Key.Split('|'); $d = $k[0]; $h = [int]$k[1].Substring(0, 2); $c = $k[2]; $v = $e.Value
        if ($d -lt $today) { continue }
        if (-not $agg.ContainsKey($d)) { $agg[$d] = @{ pty = @{}; pop = $null; wsd = $null; tmx = $null; tmn = $null; rn = 0.0; sn = 0.0 } }
        $o = $agg[$d]
        try {
            if ($c -eq 'PCP' -or $c -eq 'SNO') {
                # 시간별 강수량(mm)·신적설(cm)을 하루 합으로 ('강수없음', '1mm 미만', '30.0~50.0mm', '50.0mm 이상')
                $amt = 0.0
                if ($v -match '미만') { $amt = 0.5 }
                elseif ($v -match '([0-9.]+)') { $amt = [double]$Matches[1] }
                if ($c -eq 'PCP') { $o.rn += $amt } else { $o.sn += $amt }
            }
            elseif ($c -eq 'TMX') { $o.tmx = [double]$v }
            elseif ($c -eq 'TMN') { $o.tmn = [double]$v }
            elseif ($h -ge 5 -and $h -le 20) {
                if ($c -eq 'PTY') { if ([int]$v -ne 0) { $o.pty[$h] = [int]$v } }
                elseif ($c -eq 'POP') { $x = [int]$v; if ($null -eq $o.pop -or $x -gt $o.pop) { $o.pop = $x } }
                elseif ($c -eq 'WSD') { $x = [double]$v; if ($null -eq $o.wsd -or $x -gt $o.wsd) { $o.wsd = $x } }
            }
        } catch {}
    }
    $daysOut = @{}
    foreach ($d in @($agg.Keys)) {
        $o = $agg[$d]
        if ($null -eq $o.pop) { continue }
        $codes = @($o.pty.Values)
        $type = ''
        if ($codes -contains 2) { $type = '비/눈' }
        elseif (($codes -contains 3) -and (($codes -contains 1) -or ($codes -contains 4))) { $type = '비/눈' }
        elseif ($codes -contains 3) { $type = '눈' }
        elseif ($codes -contains 1) { $type = '비' }
        elseif ($codes -contains 4) { $type = '소나기' }
        $hrs = @($o.pty.Keys | Sort-Object)
        $parts = @()
        $i = 0
        while ($i -lt $hrs.Count) {
            $j = $i
            while (($j + 1) -lt $hrs.Count -and $hrs[$j + 1] -eq ($hrs[$j] + 1)) { $j++ }
            if ($j -gt $i) { $parts += "$($hrs[$i])~$($hrs[$j])" } else { $parts += "$($hrs[$i])" }
            $i = $j + 1
        }
        $hours = ''
        if ($parts.Count -gt 0) { $hours = ($parts -join '·') + '시' }
        $daysOut["$($d.Substring(0,4))-$($d.Substring(4,2))-$($d.Substring(6,2))"] = @{ type = $type; hours = $hours; pop = $o.pop; tmx = $o.tmx; tmn = $o.tmn; wsd = $o.wsd; rn = $o.rn; sn = $o.sn }
    }
    $wxPts[$p.id] = @{ name = $p.name; days = $daysOut }
}
if ($wxPts.Count -gt 0) {
    $out.wx = @{ updatedLabel = ('{0}월 {1}일 {2:00}:{3:00}' -f $now.Month, $now.Day, $now.Hour, $now.Minute); points = $wxPts }
}

# B. 고속도로 화물차 통행량 → 기록 파일에 누적
$Cols = '날짜','요일','시각','화물차','승용차','경차','전체','저장시각'
$rows = @()
if (Test-Path -LiteralPath $Csv) { try { $rows = @(Import-Csv -LiteralPath $Csv -Encoding UTF8) } catch {} }
try {
    $res = Invoke-RestMethod -Uri "https://data.ex.co.kr/openapi/trafficapi/trafficAll?key=$ExKey&type=json&tmType=1" -TimeoutSec 30
    if ($res.code -ne 'SUCCESS' -or -not $res.trafficAll) { throw "응답 오류 $($res.code)" }
    $sum = @{ '1' = [long]0; '2' = [long]0; '3' = [long]0; '4' = [long]0; '5' = [long]0; '6' = [long]0 }
    $total = [long]0
    foreach ($r in $res.trafficAll) {
        $c = [string]$r.carType; $a = [long]$r.trafficAmout
        if ($sum.ContainsKey($c)) { $sum[$c] += $a }
        $total += $a
    }
    $date = [datetime]::ParseExact([string]$res.trafficAll[0].sumDate, 'yyyyMMdd', $null)
    $hour = [int]$res.trafficAll[0].sumTm
    $new = [pscustomobject]@{
        '날짜' = $date.ToString('yyyy-MM-dd'); '요일' = $Days[[int]$date.DayOfWeek]; '시각' = $hour
        '화물차' = $sum['2'] + $sum['3'] + $sum['4'] + $sum['5']; '승용차' = $sum['1']; '경차' = $sum['6']; '전체' = $total
        '저장시각' = $now.ToString('yyyy-MM-dd HH:mm')
    }
    $rows = @($rows | Where-Object { -not ($_.'날짜' -eq $new.'날짜' -and [int]$_.'시각' -eq $hour) }) + $new
    $rows = @($rows | Sort-Object '날짜', { [int]$_.'시각' })
    $lines = @($Cols -join ',') + @($rows | ForEach-Object { $r = $_; ($Cols | ForEach-Object { $r.$_ }) -join ',' })
    try { [IO.File]::WriteAllText($Csv, ($lines -join "`r`n") + "`r`n", (New-Object Text.UTF8Encoding($true))) } catch { $out.trErr = '기록 파일이 열려 있어 저장하지 못함' }
} catch { $out.trErr = "$($_.Exception.Message)" }
$tr = @()
for ($i = $rows.Count - 1; $i -ge 0; $i--) {
    $r = $rows[$i]
    try {
        $d = [datetime]::ParseExact([string]$r.'날짜', 'yyyy-MM-dd', $null)
        $h = [int]$r.'시각'
        $tr += @{ date = [string]$r.'날짜'; hour = $h; dow = [int]$d.DayOfWeek; truck = [long]$r.'화물차'
                  label = ('{0}/{1}({2}) {3}시' -f $d.Month, $d.Day, $Days[[int]$d.DayOfWeek], $h) }
    } catch {}
}
$out.tr = $tr

# C. 전국 평균 기름값 (오피넷) → 하루 한 줄씩 기록 파일에 누적
$orows = @()
if (Test-Path -LiteralPath $OilCsv) { try { $orows = @(Import-Csv -LiteralPath $OilCsv -Encoding UTF8) } catch {} }
try {
    $ores = Invoke-RestMethod -Uri "https://www.opinet.co.kr/api/avgAllPrice.do?out=json&certkey=$OilKey" -TimeoutSec 30
    if ($ores -is [string]) { $ores = $ores | ConvertFrom-Json }
    $list = @($ores.RESULT.OIL)
    $dz = $list | Where-Object { $_.PRODCD -eq 'D047' } | Select-Object -First 1
    $gs = $list | Where-Object { $_.PRODCD -eq 'B027' } | Select-Object -First 1
    if (-not $dz -or -not $gs) { throw '가격 자료가 비어 있음' }
    $od = [datetime]::ParseExact([string]$dz.TRADE_DT, 'yyyyMMdd', $null).ToString('yyyy-MM-dd')
    $out.oilNow = @{ date = $od; diesel = [double]$dz.PRICE; gas = [double]$gs.PRICE; dDiff = [double]$dz.DIFF; gDiff = [double]$gs.DIFF }
    $onew = [pscustomobject]@{ '날짜' = $od; '경유' = $dz.PRICE; '휘발유' = $gs.PRICE }
    $orows = @($orows | Where-Object { $_.'날짜' -ne $od }) + $onew
    $orows = @($orows | Sort-Object '날짜')
    $olines = @('날짜,경유,휘발유') + @($orows | ForEach-Object { "$($_.'날짜'),$($_.'경유'),$($_.'휘발유')" })
    try { [IO.File]::WriteAllText($OilCsv, ($olines -join "`r`n") + "`r`n", (New-Object Text.UTF8Encoding($true))) } catch { $out.oilErr = '유가 기록 파일이 열려 있어 저장하지 못함' }
} catch { $out.oilErr = "$($_.Exception.Message)" }
$oil = @()
foreach ($r in $orows) {
    try { $oil += @{ date = [string]$r.'날짜'; diesel = [double]$r.'경유'; gas = [double]$r.'휘발유' } } catch {}
}
$out.oilMonth = $null
$best = 999
foreach ($x in $oil) {
    try {
        $ago = ($now.Date - [datetime]::ParseExact($x.date, 'yyyy-MM-dd', $null)).TotalDays
        if ($ago -ge 25 -and $ago -le 40 -and [math]::Abs($ago - 30) -lt $best) { $best = [math]::Abs($ago - 30); $out.oilMonth = $x }
    } catch {}
}
if ($oil.Count -gt 7) { $oil = @($oil[($oil.Count - 7)..($oil.Count - 1)]) }
$out.oil = $oil

# D. 어제 실제 눈 (기상청 관측, 상차 지역 대표 관측소)
$out.snowPrev = @{}
$yd = $now.AddDays(-1).ToString('yyyyMMdd')
$snowStn = @{ capital = 119; chungcheong = 133; gangwon = 101; busan = 159; gwangju = 156; jeju = 184 }
foreach ($e in $snowStn.GetEnumerator()) {
    try {
        $u = "https://apis.data.go.kr/1360000/AsosDalyInfoService/getWthrDataList?serviceKey=$KmaKey&pageNo=1&numOfRows=1&dataType=JSON&dataCd=ASOS&dateCd=DAY&startDt=$yd&endDt=$yd&stnIds=$($e.Value)"
        $res = Invoke-RestMethod -Uri $u -TimeoutSec 20
        $it = @($res.response.body.items.item)[0]
        $sn = 0.0; try { $sn = [double]$it.ddMes } catch {}
        $out.snowPrev[$e.Key] = ($sn -gt 0) -or ("$($it.iscs)" -match '\{눈\}|\{진눈깨비\}')
    } catch {}
}

$out
'@
function Start-Fetch {
    if ($global:Busy) { return }
    $ps = [powershell]::Create()
    [void]$ps.AddScript($FetchSrc).AddArgument($KmaKey).AddArgument($ExKey).AddArgument($Csv).AddArgument($OilKey).AddArgument($OilCsv)
    $global:FPS = $ps
    $global:FJob = $ps.BeginInvoke()
    $global:Busy = $true
}

# ---------- 화면 ----------
$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="배차 신호등" Width="300" SizeToContent="Height" WindowStyle="None" AllowsTransparency="True" Background="Transparent"
        ShowInTaskbar="False" ResizeMode="NoResize" FontFamily="Malgun Gothic" Foreground="White" UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Border x:Name="Root" CornerRadius="14" Background="#D6101618" BorderBrush="#26FFFFFF" BorderThickness="1">
    <Grid>
    <StackPanel>
      <Border x:Name="Band" CornerRadius="13,13,0,0" Padding="16,11,16,12" Background="#E8B03C" TextElement.Foreground="#241C06">
        <StackPanel>
          <DockPanel>
            <TextBlock x:Name="Clock" DockPanel.Dock="Right" FontSize="11" Opacity="0.75"/>
            <TextBlock Text="배차 신호등" FontSize="11" FontWeight="SemiBold" Opacity="0.8"/>
          </DockPanel>
          <DockPanel Margin="0,2,0,0">
            <StackPanel DockPanel.Dock="Right" VerticalAlignment="Bottom" Margin="0,0,0,4">
              <TextBlock x:Name="ScoreNum" Text="0점" FontSize="22" FontWeight="Bold" TextAlignment="Right"/>
              <TextBlock Text="어려움 점수" FontSize="10" TextAlignment="Right" Margin="0,-3,0,0"/>
            </StackPanel>
            <TextBlock x:Name="State" Text="보통" FontSize="36" FontWeight="ExtraBold"/>
          </DockPanel>
        </StackPanel>
      </Border>
      <StackPanel Margin="16,12,16,12">
        <Canvas Height="16" Width="266" HorizontalAlignment="Left">
          <Rectangle Canvas.Left="0" Canvas.Top="4" Width="78" Height="8" RadiusX="4" RadiusY="4" Fill="#3FB873"/>
          <Rectangle Canvas.Left="81" Canvas.Top="4" Width="78" Height="8" RadiusX="4" RadiusY="4" Fill="#F0B93A"/>
          <Rectangle Canvas.Left="162" Canvas.Top="4" Width="104" Height="8" RadiusX="4" RadiusY="4" Fill="#E2604F"/>
          <Rectangle x:Name="Mark" Canvas.Left="0" Canvas.Top="0" Width="5" Height="16" RadiusX="2.5" RadiusY="2.5" Fill="White" Stroke="#66000000" StrokeThickness="1"/>
        </Canvas>
        <Grid Margin="0,3,0,0">
          <TextBlock Text="좋음" FontSize="10" Opacity="0.5" HorizontalAlignment="Left"/>
          <TextBlock Text="보통" FontSize="10" Opacity="0.5" HorizontalAlignment="Left" Margin="108,0,0,0"/>
          <TextBlock Text="나쁨" FontSize="10" Opacity="0.5" HorizontalAlignment="Right"/>
        </Grid>
        <TextBlock x:Name="Sub" FontSize="11.5" Opacity="0.8" TextWrapping="Wrap" Margin="0,9,0,7"/>
        <StackPanel x:Name="Why"/>
        <StackPanel x:Name="Warn" Margin="0,4,0,0"/>
        <Border Margin="0,8,0,0" Background="#14FFFFFF" CornerRadius="8" Padding="9,5,9,6">
          <DockPanel>
            <TextBlock x:Name="NextVal" DockPanel.Dock="Right" FontSize="12.5" FontWeight="Bold"/>
            <TextBlock x:Name="NextTxt" FontSize="11.5" Opacity="0.85" TextWrapping="Wrap"/>
          </DockPanel>
        </Border>
        <Grid Margin="0,11,0,0">
          <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
          <Border Grid.Column="0" Margin="0,0,4,0" Background="#14FFFFFF" CornerRadius="10" Padding="10,8,10,9">
            <StackPanel>
              <TextBlock Text="고속도로 화물차" FontSize="10.5" Opacity="0.55"/>
              <TextBlock x:Name="TrVal" Text="-" FontSize="16" FontWeight="Bold"/>
              <TextBlock x:Name="TrSub" FontSize="10.5" Opacity="0.6" TextWrapping="Wrap"/>
            </StackPanel>
          </Border>
          <Border Grid.Column="1" Margin="4,0,0,0" Background="#14FFFFFF" CornerRadius="10" Padding="10,8,10,9">
            <StackPanel>
              <TextBlock Text="날씨" FontSize="10.5" Opacity="0.55"/>
              <TextBlock x:Name="WxVal" Text="-" FontSize="16" FontWeight="Bold"/>
              <TextBlock x:Name="WxSub" FontSize="10.5" Opacity="0.6" TextWrapping="Wrap"/>
            </StackPanel>
          </Border>
        </Grid>
        <Border Margin="0,8,0,0" Background="#14FFFFFF" CornerRadius="10" Padding="10,8,10,9">
          <StackPanel>
            <DockPanel>
              <StackPanel DockPanel.Dock="Right">
                <TextBlock Text="휘발유" FontSize="10.5" Foreground="#7FB4FF" TextAlignment="Right"/>
                <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                  <TextBlock x:Name="GasVal" Text="-" FontSize="16" FontWeight="Bold"/>
                  <TextBlock x:Name="GasDiff" FontSize="10.5" Opacity="0.6" VerticalAlignment="Bottom" Margin="4,0,0,2"/>
                </StackPanel>
              </StackPanel>
              <StackPanel>
                <TextBlock Text="경유" FontSize="10.5" Foreground="#F0B93A"/>
                <StackPanel Orientation="Horizontal">
                  <TextBlock x:Name="DieselVal" Text="-" FontSize="16" FontWeight="Bold"/>
                  <TextBlock x:Name="DieselDiff" FontSize="10.5" Opacity="0.6" VerticalAlignment="Bottom" Margin="4,0,0,2"/>
                </StackPanel>
              </StackPanel>
            </DockPanel>
            <Canvas x:Name="OilBox" Height="30" Margin="0,5,0,0" ClipToBounds="True">
              <Polyline x:Name="GasLine" Stroke="#7FB4FF" StrokeThickness="1.5" StrokeLineJoin="Round"/>
              <Polyline x:Name="DieselLine" Stroke="#F0B93A" StrokeThickness="2" StrokeLineJoin="Round"/>
            </Canvas>
            <TextBlock x:Name="OilRange" FontSize="10" Opacity="0.5" TextWrapping="Wrap" Margin="0,3,0,0"/>
          </StackPanel>
        </Border>
        <TextBlock x:Name="Foot" FontSize="10" Opacity="0.45" TextWrapping="Wrap" Margin="0,8,0,0"/>
      </StackPanel>
    </StackPanel>
    <Thumb x:Name="Grip" Width="16" Height="16" Cursor="SizeNWSE" HorizontalAlignment="Right" VerticalAlignment="Bottom" Margin="0,0,3,3" ToolTip="끌어서 크기 조절">
      <Thumb.Template>
        <ControlTemplate TargetType="Thumb">
          <Grid Background="Transparent"><Path Data="M 14,3 L 14,14 L 3,14 Z" Fill="#90FFFFFF"/></Grid>
        </ControlTemplate>
      </Thumb.Template>
    </Thumb>
    </Grid>
  </Border>
</Window>
'@
$win = [Windows.Markup.XamlReader]::Parse($xaml)
$global:ui = @{}
foreach ($n in 'Root', 'Grip', 'Band', 'Clock', 'State', 'ScoreNum', 'Mark', 'Sub', 'Why', 'TrVal', 'TrSub', 'WxVal', 'WxSub', 'DieselVal', 'DieselDiff', 'GasVal', 'GasDiff', 'OilBox', 'GasLine', 'DieselLine', 'OilRange', 'Foot', 'Warn', 'NextVal', 'NextTxt') { $global:ui[$n] = $win.FindName($n) }
$bc = New-Object Windows.Media.BrushConverter
$COLOR = @{ good = $bc.ConvertFromString('#4CC47E'); mid = $bc.ConvertFromString('#E8B03C'); bad = $bc.ConvertFromString('#EE6A5F') }
$LABEL = @{ good = '좋음'; mid = '보통'; bad = '나쁨' }
$global:Radios = New-Object Collections.ArrayList

function New-Band($a, $b) {
    $c1 = [Windows.Media.ColorConverter]::ConvertFromString($a)
    $c2 = [Windows.Media.ColorConverter]::ConvertFromString($b)
    return (New-Object Windows.Media.LinearGradientBrush($c1, $c2, 45.0))
}
$BAND = @{ good = (New-Band '#6AD79A' '#2FA862'); mid = (New-Band '#F3C14B' '#D99A1C'); bad = (New-Band '#F58B7E' '#D5503F') }
$PLUS = $bc.ConvertFromString('#FF8A7A')
$MINUS = $bc.ConvertFromString('#6FE0A0')
function Set-Opac {
    $ov = 100.0
    try { $ov = [double]"$($global:Cfg.opac)" } catch {}
    if ($ov -lt 15) { $ov = 15.0 }
    if ($ov -gt 100) { $ov = 100.0 }
    $win.Opacity = $ov / 100
}
function Render {
    $ui = $global:ui; $c = $global:Cfg
    $sc = 1.0
    try { $sc = [double]"$($c.scale)" / 100 } catch {}
    if ($sc -lt 0.5 -or $sc -gt 3) { $sc = 1.0 }
    $ui.Root.LayoutTransform = New-Object Windows.Media.ScaleTransform($sc, $sc)
    $win.Width = 300 * $sc
    Set-Opac
    $dOff = 0; try { $dOff = [int]"$($c.day)" } catch {}; if ($dOff -lt 0 -or $dOff -gt 2) { $dOff = 0 }
    $d0 = (Get-Date).Date.AddDays($dOff)
    $res = Get-Score $d0
    $ui.Clock.Text = "$($DAYNAME[$dOff]) ($($DOW[[int]$d0.DayOfWeek])) 상차 · $((Get-Date).ToString('HH:mm'))"
    $ui.Band.Background = $BAND[$res.s]
    $ui.State.Text = $LABEL[$res.s]
    $ui.ScoreNum.Text = "$($res.total)점"
    # 막대: 2점 이하 좋음, 3~5점 보통, 6점 이상 나쁨
    $pos = [math]::Min(261, 5 + $res.total * 27)
    [Windows.Controls.Canvas]::SetLeft($ui.Mark, [double]$pos)
    $dest = ($REGION[$c.r][1] -split ' \(')[0]
    $cl = '대형 (5톤 이상)'; if ((Get-Cls) -eq 'small') { $cl = '소형 (3.5톤 이하)' }
    $ui.Sub.Text = "$cl · $($LOAD[$c.lp][2]) → $dest"

    # 판단 근거
    $ui.Why.Children.Clear()
    $list = @($res.f)
    if ($list.Count -eq 0) { $list = @(@{ p = 0; t = '해당 요인 없음' }) }
    foreach ($x in $list) {
        $dp = New-Object Windows.Controls.DockPanel
        $dp.Margin = New-Object Windows.Thickness(0, 2, 0, 2)
        $pt = New-Object Windows.Controls.TextBlock
        if ($x.p -gt 0) { $pt.Text = "+$($x.p)점"; $pt.Foreground = $PLUS }
        else { $pt.Text = '0점' }
        $pt.FontWeight = [Windows.FontWeights]::Bold
        $pt.FontSize = 12.5
        $pt.Margin = New-Object Windows.Thickness(8, 0, 0, 0)
        [Windows.Controls.DockPanel]::SetDock($pt, [Windows.Controls.Dock]::Right)
        $tx = New-Object Windows.Controls.TextBlock
        $tx.Text = $x.t
        $tx.FontSize = 12.5
        $tx.TextWrapping = [Windows.TextWrapping]::Wrap
        [void]$dp.Children.Add($pt)
        [void]$dp.Children.Add($tx)
        [void]$ui.Why.Children.Add($dp)
    }

    # 경고 (점수에 안 넣음)
    $ui.Warn.Children.Clear()
    foreach ($w in @($res.warn)) {
        $tw = New-Object Windows.Controls.TextBlock
        $tw.Text = "⚠ $w"; $tw.FontSize = 11.5; $tw.TextWrapping = [Windows.TextWrapping]::Wrap; $tw.Foreground = $PLUS
        $tw.Margin = New-Object Windows.Thickness(0, 1, 0, 1)
        [void]$ui.Warn.Children.Add($tw)
    }
    # 다음날 미리 보기
    $tm = $d0.AddDays(1)
    $nx = Get-Score $tm
    $extra = @($nx.f | ForEach-Object { $_.t -replace ' \(.*\)$', '' })
    $tn = $DAYNAME[$dOff + 1]; if (-not $tn) { $tn = $tm.ToString('M/d') }
    $nt = "$tn ($($DOW[[int]$tm.DayOfWeek])) $($LABEL[$nx.s])"
    if ($extra.Count -gt 0) { $nt += ' · ' + ($extra -join ', ') }
    $ui.NextTxt.Text = $nt
    $ui.NextVal.Text = "$($nx.total)점"
    $ui.NextVal.Foreground = $COLOR[$nx.s]

    # 고속도로 화물차 칸
    $ti = $res.ti
    if (-not $ti) { $ui.TrVal.Text = '자료 없음'; $ui.TrSub.Text = '' }
    else {
        $ui.TrVal.Text = '{0:N0}' -f $ti.last.truck
        if ($ti.ratio) { $ui.TrSub.Text = "$($ti.last.label) · 평소의 $([int][math]::Round($ti.ratio * 100))%" }
        else { $ui.TrSub.Text = "$($ti.last.label)" }
    }

    # 날씨 칸 (오늘, 상차지·하차지 기준)
    if (-not $global:WX) { $ui.WxVal.Text = '자료 없음'; $ui.WxSub.Text = '' }
    else {
        $wd = @(Get-WxDays ((Get-Date).ToString('yyyy-MM-dd')))
        $wet = $null; $mp = -1
        foreach ($x in $wd) {
            if (-not $wet -and "$($x.d.type)" -ne '') { $wet = $x }
            if ($null -ne $x.d.pop -and $x.d.pop -gt $mp) { $mp = $x.d.pop }
        }
        if ($wet) { $ui.WxVal.Text = "$($wet.d.type)"; $ui.WxSub.Text = "$($wet.name) $($wet.d.hours)" }
        elseif ($wd.Count -eq 0) { $ui.WxVal.Text = '-'; $ui.WxSub.Text = '오늘 예보 없음' }
        else { $ui.WxVal.Text = '비 없음'; $ui.WxSub.Text = "강수확률 $mp%" }
    }

    # 기름값 칸
    $on = $global:OilNow
    $hist = @($global:OIL)
    if (-not $on -and $hist.Count -gt 0) { $z = $hist[$hist.Count - 1]; $on = @{ diesel = $z.diesel; gas = $z.gas; dDiff = $null; gDiff = $null } }
    $ui.DieselDiff.Text = ''; $ui.GasDiff.Text = ''
    if ($on) {
        $ui.DieselVal.Text = '{0:N0}' -f $on.diesel
        $ui.GasVal.Text = '{0:N0}' -f $on.gas
        if ($null -ne $on.dDiff) { $ui.DieselDiff.Text = '{0:+0.0;-0.0;0.0}' -f $on.dDiff }
        if ($null -ne $on.gDiff) { $ui.GasDiff.Text = '{0:+0.0;-0.0;0.0}' -f $on.gDiff }
    } else { $ui.DieselVal.Text = '-'; $ui.GasVal.Text = '-' }
    $pd = New-Object Windows.Media.PointCollection
    $pg = New-Object Windows.Media.PointCollection
    if ($hist.Count -ge 2) {
        $vals = @($hist | ForEach-Object { $_.diesel; $_.gas })
        $mm = $vals | Measure-Object -Minimum -Maximum
        $lo = [double]$mm.Minimum; $span = [double]$mm.Maximum - $lo
        $gw = 244.0; $gh = 22.0
        for ($i = 0; $i -lt $hist.Count; $i++) {
            $gx = $i * ($gw / ($hist.Count - 1))
            if ($span -le 0) { $yd = 4 + $gh / 2; $yg = $yd }
            else { $yd = 4 + (1 - ($hist[$i].diesel - $lo) / $span) * $gh; $yg = 4 + (1 - ($hist[$i].gas - $lo) / $span) * $gh }
            $pd.Add((New-Object Windows.Point($gx, $yd)))
            $pg.Add((New-Object Windows.Point($gx, $yg)))
        }
        $ui.OilRange.Text = "전국 평균 · 최근 1주 ($($hist[0].date.Substring(5).Replace('-', '/')) ~ $($hist[$hist.Count - 1].date.Substring(5).Replace('-', '/')))"
    } else { $ui.OilRange.Text = '전국 평균 · 그래프는 내일부터 그려집니다' }
    $ui.DieselLine.Points = $pd
    $ui.GasLine.Points = $pg

    if ($global:Busy) { $ui.Foot.Text = '자료 받는 중…' }
    elseif ($global:WX) {
        $ft = "날씨 $($global:WX.updatedLabel) 갱신"
        $ui.Foot.Text = "$ft · 오른쪽 클릭: 조건 변경"
    }
    else { $ui.Foot.Text = '오른쪽 클릭: 조건 변경 · 끌어서 이동' }
    foreach ($i in $global:Radios) { $i.IsChecked = ("$($global:Cfg[$i.Tag[0]])" -eq "$($i.Tag[1])") }
}

# 오른쪽 클릭 메뉴
$menu = New-Object Windows.Controls.ContextMenu
function Add-Group($title, $key, $opts) {
    $m = New-Object Windows.Controls.MenuItem
    $m.Header = $title
    foreach ($o in $opts) {
        $i = New-Object Windows.Controls.MenuItem
        $i.Header = $o[1]
        $i.Tag = @($key, $o[0])
        $i.Add_Click({ param($s, $e) $global:Cfg[$s.Tag[0]] = $s.Tag[1]; Save-Cfg; Render })
        [void]$m.Items.Add($i)
        [void]$global:Radios.Add($i)
    }
    [void]$menu.Items.Add($m)
}
Add-Group '상차일' 'day' @(@('0', '오늘'), @('1', '내일'), @('2', '모레'))
Add-Group '차량' 'ton' @(@('1', '소형 (3.5톤 이하)'), @('11', '대형 (5톤 이상)'))
Add-Group '상차 지역' 'lp' @(@('cap', '수도권'), @('cc', '충청권'), @('gw', '강원권'), @('ys', '영남권'), @('hn', '호남권'), @('jj', '제주'))
Add-Group '하차 지역' 'r' @(@('0', '수도권 (서울·경기·인천)'), @('1', '충청권'), @('2', '강원권'), @('ys', '경상권'), @('hn', '전라권'), @('3', '제주·도서·산간'))
Add-Group '상하차 방식' 'hw' @(@('fork', '지게차'), @('hand', '수작업 (2.5톤 이상만 점수)'), @('parcel', '택배'))
# 진하기: 좌우로 끄는 막대 (왼쪽 연하게 ~ 오른쪽 진하게, 위젯 전체에 적용)
$miAlpha = New-Object Windows.Controls.MenuItem
$miAlpha.StaysOpenOnClick = $true
$alphaRow = New-Object Windows.Controls.StackPanel
$alphaRow.Orientation = [Windows.Controls.Orientation]::Horizontal
$alphaCap = New-Object Windows.Controls.TextBlock
$alphaCap.Text = '진하기'
$alphaCap.Width = 42
$alphaCap.VerticalAlignment = [Windows.VerticalAlignment]::Center
$alphaBar = New-Object Windows.Controls.Slider
$alphaBar.Minimum = 15
$alphaBar.Maximum = 100
$alphaBar.Width = 90
$alphaBar.SmallChange = 1
$alphaBar.LargeChange = 10
$alphaBar.IsMoveToPointEnabled = $true
$alphaBar.VerticalAlignment = [Windows.VerticalAlignment]::Center
$alphaNum = New-Object Windows.Controls.TextBlock
$alphaNum.Width = 34
$alphaNum.TextAlignment = [Windows.TextAlignment]::Right
$alphaNum.VerticalAlignment = [Windows.VerticalAlignment]::Center
[void]$alphaRow.Children.Add($alphaCap)
[void]$alphaRow.Children.Add($alphaBar)
[void]$alphaRow.Children.Add($alphaNum)
$miAlpha.Header = $alphaRow
$alphaBar.Add_ValueChanged({
    try {
        $global:Cfg.opac = "$([int][math]::Round($alphaBar.Value))"
        $alphaNum.Text = "$($global:Cfg.opac)%"
        Set-Opac
    } catch {}
})
[void]$menu.Items.Add($miAlpha)
$menu.Add_Closed({ Save-Cfg })
[void]$menu.Items.Add((New-Object Windows.Controls.Separator))
$miRef = New-Object Windows.Controls.MenuItem
$miRef.Header = '지금 자료 새로 받기'
$miRef.Add_Click({ Start-Fetch; Render })
[void]$menu.Items.Add($miRef)
$miAuto = New-Object Windows.Controls.MenuItem
$miAuto.Header = 'PC 켤 때 자동 실행'
$miAuto.Add_Click({
    try { Set-AutoStart (-not (Test-Path -LiteralPath $Lnk)) } catch { [void][Windows.MessageBox]::Show("자동 실행 설정 실패: $($_.Exception.Message)", '배차 신호등') }
})
[void]$menu.Items.Add($miAuto)
$miExit = New-Object Windows.Controls.MenuItem
$miExit.Header = '위젯 끄기'
$miExit.Add_Click({ $win.Close() })
[void]$menu.Items.Add($miExit)
$menu.Add_Opened({
    $miAuto.IsChecked = (Test-Path -LiteralPath $Lnk)
    try { $alphaBar.Value = [double]"$($global:Cfg.opac)"; $alphaNum.Text = "$($global:Cfg.opac)%" } catch {}
})
$win.ContextMenu = $menu

# 바탕화면에 붙이기: 항상 다른 창들 뒤에, 작업 표시줄·Alt+Tab 에는 안 보이게
function Send-Back {
    try {
        $h = (New-Object Windows.Interop.WindowInteropHelper($win)).Handle
        [void][BS.Win]::SetWindowPos($h, [IntPtr]1, 0, 0, 0, 0, 0x13)
    } catch {}
}
$win.Add_SourceInitialized({
    try {
        $h = (New-Object Windows.Interop.WindowInteropHelper($win)).Handle
        $ex = [BS.Win]::GetWindowLong($h, -20)
        [void][BS.Win]::SetWindowLong($h, -20, ($ex -bor 0x80))
    } catch {}
    Send-Back
})
$win.Add_Activated({ Send-Back })
$win.Add_MouseLeftButtonDown({
    try { $win.DragMove() } catch {}
    $global:Cfg.left = [int]$win.Left; $global:Cfg.top = [int]$win.Top
    Save-Cfg
    Send-Back
})

# 오른쪽 아래 모서리를 끌어서 크기 조절
$global:ui.Grip.Add_DragDelta({
    try {
        $mx = [Windows.Input.Mouse]::GetPosition($win).X
        $ns = ($mx + 6) / 300
        if ($ns -lt 0.6) { $ns = 0.6 }
        if ($ns -gt 2.5) { $ns = 2.5 }
        $global:ui.Root.LayoutTransform = New-Object Windows.Media.ScaleTransform($ns, $ns)
        $win.Width = 300 * $ns
        $global:Cfg.scale = "$([int][math]::Round($ns * 100))"
    } catch {}
})
$global:ui.Grip.Add_DragCompleted({ Save-Cfg; Render; Send-Back })

# 위치: 저장된 자리, 없으면 화면 오른쪽 위
$wa = [Windows.SystemParameters]::WorkArea
$win.WindowStartupLocation = [Windows.WindowStartupLocation]::Manual
$l = [double]$global:Cfg.left; $t = [double]$global:Cfg.top
$vl = [Windows.SystemParameters]::VirtualScreenLeft; $vt = [Windows.SystemParameters]::VirtualScreenTop
$vw = [Windows.SystemParameters]::VirtualScreenWidth; $vh = [Windows.SystemParameters]::VirtualScreenHeight
if ($global:Cfg.left -eq -1 -or $l -lt $vl -or $l -gt ($vl + $vw - 100) -or $t -lt $vt -or $t -gt ($vt + $vh - 60)) {
    $l = $wa.Right - 320; $t = $wa.Top + 20
}
$win.Left = $l; $win.Top = $t

# 타이머: 1초마다 자료 도착 확인, 1분마다 화면 갱신, 30분마다 자료 새로 받기
$global:Tick = 0
$timer = New-Object Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromSeconds(1)
$timer.Add_Tick({
    try {
        $global:Tick++
        if ($global:Busy -and $global:FJob.IsCompleted) {
            try {
                $r = @($global:FPS.EndInvoke($global:FJob))[0]
                if ($r) {
                    if ($r.wx) { $global:WX = $r.wx }
                    $global:TR = @($r.tr)
                    $global:OIL = @($r.oil)
                    if ($r.oilNow) { $global:OilNow = $r.oilNow }
                    $global:OilMonth = $r.oilMonth
                    if ($r.snowPrev) { $global:SnowPrev = $r.snowPrev }
                }
            } catch {
                try { [IO.File]::AppendAllText($LogF, "$(Get-Date) 자료 받기 오류: $($_.Exception.Message)`r`n", [Text.Encoding]::UTF8) } catch {}
            }
            try { $global:FPS.Dispose() } catch {}
            $global:Busy = $false
            Render
        }
        elseif ($global:Tick % 60 -eq 0) { Render }
        if ($global:Tick % 1800 -eq 0) { Start-Fetch }
    } catch {
        try { [IO.File]::AppendAllText($LogF, "$(Get-Date) 화면 오류: $($_.Exception.Message)`r`n", [Text.Encoding]::UTF8) } catch {}
    }
})

if ($firstRun) { Save-Cfg }
Start-Fetch
Render
$timer.Start()
[void]$win.ShowDialog()
$timer.Stop()
} catch {
    $msg = "$($_.Exception.Message)`r`n$($_.InvocationInfo.PositionMessage)"
    try { [IO.File]::AppendAllText($LogF, "$(Get-Date) $msg`r`n", [Text.Encoding]::UTF8) } catch {}
    try { Add-Type -AssemblyName PresentationFramework; [void][Windows.MessageBox]::Show($msg, '배차 신호등 오류') } catch {}
}
