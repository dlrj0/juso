# ============================================================
#  사진 정리 도구 (JPG / PNG)
#  - 실행은 photo_rename.bat 을 더블클릭하세요
#  - 메뉴: 1 사진 이름 바꾸기(+되돌리기) / 2 지도로 보기 / 3 폴더로 나누기(+풀기)
#  - 1: 사진 속 GPS 좌표 -> 카카오 지번주소 -> 파일 이름
#  - 2: GPS가 있는 사진은 GPS로, 없으면 '파일 이름의 주소'를 카카오로 좌표로 바꿔 지도에 표시 (사진 파일은 건드리지 않음)
#  - 1·3번은 현재 폴더 + 하위 폴더 1단계를 함께 처리, 2번은 하위 폴더 전체. 캐시·로그가 없어도 동작
# ============================================================
param([string]$FolderArg = '')

$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
[Threading.Thread]::CurrentThread.CurrentCulture = $inv
Add-Type -AssemblyName System.Drawing

# ---- 바꾸고 싶을 때만 수정하세요 ----
$NewestFirst = $false      # $false = 가장 오래된 사진이 (1)   /   $true = 가장 최근 사진이 (1)
# 카카오 키는 이 파일에 없습니다. 아래 서버 함수가 키를 들고 대신 호출합니다.
$ProxyUrl = 'https://juso-api.wjgus3.workers.dev'
# -------------------------------------

$utf8    = New-Object System.Text.UTF8Encoding($false)
$utf8bom = New-Object System.Text.UTF8Encoding($true)
$here = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$cacheFile = Join-Path $here 'address_cache.txt'
$script:apiKey = ''
$script:cache  = @{}
$script:lastFail = ''
$script:withCoord = $true   # 파일 이름에 좌표를 넣을지 (메뉴에서 고름)

# 이미 "주소 (번호)" 또는 "주소 (번호) 위도, 경도" 형식으로 바뀐 파일 이름
# (예전 버그로 이름 맨 앞에 붙은 '닫기 ' 는 있어도 주소로 인식하지 않고 떼어 냄)
$namePattern = '^(?:닫기\s+)?(?<addr>[가-힣].*\d) \((?<n>\d+)\)(?: -?\d+\.\d+, -?\d+\.\d+)?$'

# 처리하는 사진 종류. PNG는 GPS가 거의 없어서 '파일 이름의 주소 -> 지도' 용도로 씁니다.
$imgExt  = '^\.(jpe?g|png)$'
$geoFile = Join-Path $here 'address_coord_cache.txt'   # 주소 -> 좌표 캐시 (파일 이름이 주소인 사진용)
$script:gcache = @{}
$script:gfail  = @{}
$script:infoCache = @{}   # 이번 실행에서 읽은 사진 정보
$script:revFail = @{}     # 이번 실행에서 주소를 못 받은 좌표
$nearFile = Join-Path $here 'address_near_cache.txt'   # 못 찾은 지번 -> 가까운 지번 위치 캐시 (원래 주소, 위도, 경도, 대신 쓴 주소)
$script:ncache = @{}
$script:nfail  = @{}
$script:unplacedJson = '[]'

# ---------------- 공통 ----------------
function Read-Choice([string]$prompt, $valid) {
    while ($true) {
        $v = (Read-Host $prompt).Trim()
        if ($valid -contains $v) { return $v }
        Write-Host '  목록에 있는 번호를 입력하세요.' -ForegroundColor Yellow
    }
}

# 파일 이름에 좌표를 넣을지 묻기 (1=넣기 True, 2=빼기 False)
function Read-CoordChoice([string]$note = '') {
    Write-Host ''
    Write-Host "파일 이름에 좌표를 넣을까요?$note"
    Write-Host '  1  넣기   예) ○○리 123-4 (1) 37.123456, 127.123456.jpg'
    Write-Host '  2  빼기   예) ○○리 123-4 (1).jpg'
    return ((Read-Choice '번호' @('1', '2')) -eq '1')
}

function Read-Folder([string]$arg) {
    $def = if ($arg) { $arg.Trim().Trim('"') } else { $here }
    while ($true) {
        Write-Host ''
        Write-Host "사진 폴더: $def" -ForegroundColor Cyan
        $in = (Read-Host '  맞으면 Enter / 다른 폴더면 경로 붙여넣기').Trim().Trim('"')
        if (-not $in) { $in = $def }
        if (Test-Path -LiteralPath $in -PathType Container) { return (Resolve-Path -LiteralPath $in).ProviderPath }
        Write-Host '  폴더를 찾을 수 없습니다. 다시 입력하세요.' -ForegroundColor Yellow
    }
}

# ---------------- 서버 함수 ----------------
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
function Load-Key { return 'proxy' }   # 키 대신 '주소 조회 사용 가능' 표시

function Get-StatusCode($err) {
    try { return [int]$err.Exception.Response.StatusCode } catch { return 0 }
}

function Get-ErrorBody($err) {
    try { if ($err.ErrorDetails -and $err.ErrorDetails.Message) { return [string]$err.ErrorDetails.Message } } catch { }
    try {
        $resp = $err.Exception.Response
        if ($resp) {
            $sr = New-Object IO.StreamReader($resp.GetResponseStream(), [Text.Encoding]::UTF8)
            $t = $sr.ReadToEnd(); $sr.Dispose()
            return $t
        }
    } catch { }
    return ''
}

function Get-ApiHint([int]$code, [string]$body) {
    if ($body -match 'limit has been exceeded' -or $code -eq 429) { return '오늘 사용할 수 있는 조회 횟수를 모두 썼습니다. 이미 조회한 주소는 저장되어 있어 내일 이어서 할 수 있습니다.' }
    if ($code -eq 0) { return '서버에 연결하지 못했습니다. 인터넷 연결/방화벽을 확인하세요.' }
    return '서버 오류입니다. 잠시 후 다시 실행하고, 계속되면 배포한 사람에게 알려 주세요.'
}

function Ensure-ApiKey {
    $script:apiKey = Load-Key
    Write-Host '주소 조회 서버 확인 중...' -NoNewline
    try {
        [void](Invoke-RestMethod -Uri "$ProxyUrl/coord2address?x=126.9779692&y=37.566535" -Method Get)
        Write-Host ' 정상' -ForegroundColor Green
        return $true
    } catch {
        $code = Get-StatusCode $_
        Write-Host ''
        Write-Host "  서버 응답: HTTP $code" -ForegroundColor Red
        Write-Host ('  ' + (Get-ApiHint $code (Get-ErrorBody $_))) -ForegroundColor Yellow
        return $false
    }
}

function Get-Address([double]$lat, [double]$lon) {
    $key = ('{0:F6},{1:F6}' -f $lat, $lon)
    if ($script:cache.ContainsKey($key)) { return $script:cache[$key] }

    $url = "$ProxyUrl/coord2address?x=$lon&y=$lat"
    for ($t = 1; $t -le 4; $t++) {
        try {
            $res = Invoke-RestMethod -Uri $url -Method Get
            $addr = $null
            if ($res.documents -and $res.documents.Count -gt 0) {
                $d = $res.documents[0]
                if ($d.address -and $d.address.address_name) { $addr = $d.address.address_name }
                elseif ($d.road_address -and $d.road_address.address_name) { $addr = $d.road_address.address_name }
            }
            if ($addr) {
                $addr = ($addr -replace '[\\/:*?"<>|]', '-') -replace '\s+', ' '
                $addr = $addr.Trim()
                $script:cache[$key] = $addr
                [IO.File]::AppendAllText($cacheFile, "$key`t$addr`r`n", $utf8)
                Start-Sleep -Milliseconds 60
            } else { $script:lastFail = '카카오가 이 좌표의 주소를 돌려주지 않음 (도로·하천·필지 밖 등)' }
            return $addr
        } catch {
            $code = Get-StatusCode $_
            $body = Get-ErrorBody $_
            if ($code -eq 401 -or $code -eq 403 -or $code -eq 429 -or ($body -match 'limit has been exceeded')) {
                throw (Get-ApiHint $code $body)
            }
            if ($code -eq 400) { $script:lastFail = "HTTP 400 $body"; return $null }
            $script:lastFail = "통신 오류 HTTP $code"
            Start-Sleep -Seconds (2 * $t)
        }
    }
    return $null
}

# ---------------- 파일 이름의 주소 -> 좌표 (카카오 '주소 검색') ----------------
# 지번 표기를 하나로 맞춤: 0001-0001 -> 1-1, 0123-0000 -> 123, 산0012-0003 -> 산12-3, 123번지 -> 123, 산 12 -> 산12
function Convert-Jibun([string]$j) {
    $j = ($j -replace '번지$', '' -replace '\s+', '').Trim()
    if ($j -match '^(산?)(\d+)(?:-(\d+))?$') {
        $san = $matches[1]; $main = [string][int64]$matches[2]; $sub = ''
        if ($matches[3]) { $sv = [int64]$matches[3]; if ($sv -gt 0) { $sub = '-' + [string]$sv } }
        return ($san + $main + $sub)
    }
    return $j
}

# 파일 이름(확장자 뺀 것)에서 주소를 뽑음. 못 뽑으면 빈 글자.
#  예) "충남 ○○군 ○○면 ○○리 123-4 (2)"  ->  "충남 ○○군 ○○면 ○○리 123-4"
#  규칙: 한글로 시작하는 첫 칸부터, '한글 칸 바로 뒤에 오는 지번(123, 123-4, 산 12-3, 123번지)'까지. 뒤의 (번호)·좌표·메모는 버림
function Get-NameAddress([string]$base) {
    $s = $base -replace ' -?\d+\.\d+, -?\d+\.\d+$', ''
    $s = ($s -replace '^닫기\s+', '').Trim()
    $s = ($s -replace '\s*\(\d+\)$', '').Trim()
    $s = $s -replace '(\d)_\d+$', '$1'                       # 123-4_2 -> 123-4
    if ($s -notmatch '\s' -and $s -match '_') { $s = $s -replace '_', ' ' }   # 공백 대신 _ 로 이은 이름
    $t = @($s -split '\s+' | Where-Object { $_ })
    $st = -1
    for ($i = 0; $i -lt $t.Count; $i++) { if ($t[$i] -match '^[가-힣]') { $st = $i; break } }
    if ($st -lt 0) { return '' }
    for ($i = $st + 1; $i -lt $t.Count; $i++) {
        if ($t[$i] -match '^산?\d+(-\d+)?(번지)?$' -and $t[$i - 1] -match '^[가-힣]') {
            $jb0 = Convert-Jibun ($t[$i] -replace '번지$', '')
            $p = @($t[$st..($i - 1)]) + @($jb0)
            return ($p -join ' ')
        }
    }
    return ''
}

# 첫 칸이 시/도 이름인지 (카카오는 '충남'처럼 줄여서 돌려주므로 줄임말도 인정)
function Test-ProvToken([string]$t) {
    if ($t -match '(도|시)$') { return $true }
    return ($t -match '^(서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충북|충남|전북|전남|경북|경남|제주)$')
}

# 카카오가 돌려준 주소가 우리가 물은 주소와 같은 곳인지 확인 (비슷한 다른 곳이면 지도에 엉뚱하게 찍히므로 제외)
# 물은 주소의 '마지막 지명(○○리)'과 '지번'이 결과 주소에 그대로 들어 있어야 통과
function Test-GeoMatch([string]$addr, $doc) {
    $t = @($addr -split '\s+')
    if ($t.Count -lt 2) { return $false }
    $jb = (Convert-Jibun $t[$t.Count - 1]) -replace '^산', ''
    $place = ''
    for ($k = $t.Count - 2; $k -ge 0; $k--) { if ($t[$k] -ne '산') { $place = $t[$k]; break } }
    if (-not $place) { return $false }
    $names = @()
    if ($doc.address -and $doc.address.address_name) { $names += [string]$doc.address.address_name }
    if ($doc.road_address -and $doc.road_address.address_name) { $names += [string]$doc.road_address.address_name }
    foreach ($n in $names) {
        $okPlace = [regex]::IsMatch($n, '(^|\s)' + [regex]::Escape($place) + '(\s|$)')
        $nn = (@($n -split '\s+' | ForEach-Object { if ($_ -match '^산?\d+(-\d+)?$') { (Convert-Jibun $_) -replace '^산', '' } else { $_ } })) -join ' '
        $okNo    = [regex]::IsMatch($nn, '(^|\s)' + [regex]::Escape($jb) + '(\s|$)')
        if ($okPlace -and $okNo) { return $true }
    }
    return $false
}

function Load-NearCache {
    if (Test-Path -LiteralPath $nearFile) {
        foreach ($line in [IO.File]::ReadAllLines($nearFile, $utf8)) {
            $p = $line -split "`t"
            if ($p.Count -ge 4 -and $p[0] -and $p[1] -match '^-?\d+\.\d+$' -and $p[2] -match '^-?\d+\.\d+$') {
                $script:ncache[$p[0]] = [pscustomobject]@{ Lat = $p[1]; Lon = $p[2]; Used = $p[3] }
            }
        }
    }
}

# 같은 지번이 카카오에 없을 때(지번 말소·합필 등) 가까운 지번을 차례로 찾음.
#  순서: 같은 본번에서 부번 +-1, +-2 ... (10-10 이면 10-9, 10-11, 10-8, 10-12 ...) -> 안 되면 본번 +-1, +-2 ... (최대 5)
#  결과는 "근사 위치"입니다 (지도에서 주황색 + 안내 문구로 구분). 못 찾으면 $null. 인증·사용량 오류는 예외로 던짐.
function Get-NearCoord([string]$addr) {
    $key = ($addr -replace '\s+', ' ').Trim()
    if ($script:ncache.ContainsKey($key)) { return $script:ncache[$key] }
    if ($script:nfail.ContainsKey($key)) { return $null }
    $t = @($key -split ' ')
    if ($t.Count -lt 2) { return $null }
    if ($t[$t.Count - 1] -match '^(산?)(\d+)(?:-(\d+))?$') {
        $san = $matches[1]; $main = [int64]$matches[2]; $sub = [int64]0
        if ($matches[3]) { $sub = [int64]$matches[3] }
    } else { return $null }
    $prefix = ($t[0..($t.Count - 2)] -join ' ')
    $cands = New-Object System.Collections.Generic.List[string]
    if ($sub -gt 0) {
        for ($d = 1; $d -le 5; $d++) {
            if ($sub - $d -ge 1) { $cands.Add([string]$main + '-' + [string]($sub - $d)) }
            $cands.Add([string]$main + '-' + [string]($sub + $d))
        }
    } else {
        for ($d = 1; $d -le 3; $d++) { $cands.Add([string]$main + '-' + [string]$d) }
    }
    for ($d = 1; $d -le 5; $d++) {
        if ($main - $d -ge 1) { $cands.Add([string]($main - $d)) }
        $cands.Add([string]($main + $d))
    }
    foreach ($c in $cands) {
        $q = $prefix + ' ' + $san + $c
        $r = Get-Coord $q
        if ($r) {
            $v = [pscustomobject]@{ Lat = $r.Lat; Lon = $r.Lon; Used = $q }
            $script:ncache[$key] = $v
            [IO.File]::AppendAllText($nearFile, ($key + "`t" + $r.Lat + "`t" + $r.Lon + "`t" + $q + "`r`n"), $utf8)
            return $v
        }
    }
    $script:nfail[$key] = $true
    return $null
}

function Load-GeoCache {
    if (Test-Path -LiteralPath $geoFile) {
        foreach ($line in [IO.File]::ReadAllLines($geoFile, $utf8)) {
            $p = $line -split "`t"
            if ($p.Count -ge 3 -and $p[0] -and $p[1] -match '^-?\d+\.\d+$' -and $p[2] -match '^-?\d+\.\d+$') {
                $n = 1
                if ($p.Count -ge 4 -and $p[3] -match '^\d+$') { $n = [int]$p[3] }
                $script:gcache[$p[0]] = [pscustomobject]@{ Lat = $p[1]; Lon = $p[2]; N = $n }
            }
        }
    }
}

# 주소 -> 좌표. 결과: Lat/Lon(소수 6자리 글자)/N(같은 주소 후보 수). 못 찾으면 $null (이유는 $script:lastFail)
# 인증·사용량 오류는 예외로 던져서 조회를 멈춥니다. 찾은 좌표는 address_coord_cache.txt 에 저장
function Get-Coord([string]$addr) {
    $key = ($addr -replace '\s+', ' ').Trim()
    $kt = @($key -split ' ')
    if ($kt.Count -ge 2) { $kt[$kt.Count - 1] = Convert-Jibun $kt[$kt.Count - 1]; $key = $kt -join ' ' }
    if ($script:gcache.ContainsKey($key)) { return $script:gcache[$key] }
    if ($script:gfail.ContainsKey($key)) { $script:lastFail = $script:gfail[$key]; return $null }

    $url = "$ProxyUrl/address?query=" + [uri]::EscapeDataString($key)
    for ($t = 1; $t -le 4; $t++) {
        try {
            $res = Invoke-RestMethod -Uri $url -Method Get
            $docs = @($res.documents)
            if ($docs.Count -eq 0 -or -not $docs[0]) {
                $script:lastFail = '카카오에 이런 주소가 없음 (오타, 지번 누락 확인)'
                $script:gfail[$key] = $script:lastFail
                return $null
            }
            $hits = @($docs | Where-Object { Test-GeoMatch $key $_ })
            if ($hits.Count -eq 0) {
                $script:lastFail = '카카오가 비슷한 다른 주소만 찾음 (도·시·읍면동·리와 지번을 정확히 쓰세요)'
                $script:gfail[$key] = $script:lastFail
                return $null
            }
            $lat = ([double]::Parse([string]$hits[0].y, $inv)).ToString('F6', $inv)
            $lon = ([double]::Parse([string]$hits[0].x, $inv)).ToString('F6', $inv)
            $v = [pscustomobject]@{ Lat = $lat; Lon = $lon; N = $hits.Count }
            $script:gcache[$key] = $v
            [IO.File]::AppendAllText($geoFile, "$key`t$lat`t$lon`t$($hits.Count)`r`n", $utf8)
            Start-Sleep -Milliseconds 60
            return $v
        } catch {
            $code = Get-StatusCode $_
            $body = Get-ErrorBody $_
            if ($code -eq 401 -or $code -eq 403 -or $code -eq 429 -or ($body -match 'limit has been exceeded')) {
                throw (Get-ApiHint $code $body)
            }
            if ($code -eq 400) { $script:lastFail = "HTTP 400 $body"; $script:gfail[$key] = $script:lastFail; return $null }
            $script:lastFail = "통신 오류 HTTP $code"
            Start-Sleep -Seconds (2 * $t)
        }
    }
    return $null
}

function Get-Mime([string]$path) {
    if ([IO.Path]::GetExtension($path) -match '^\.png$') { return 'image/png' }
    return 'image/jpeg'
}

# 사진 모으기: 선택한 폴더 + 그 바로 아래 하위 폴더(1단계)의 JPG/PNG
function Get-Photos([string]$root) {
    $list = New-Object System.Collections.Generic.List[object]
    $dirs = @(Get-Item -LiteralPath $root) + @(Get-ChildItem -LiteralPath $root -Directory)
    foreach ($d in $dirs) {
        foreach ($f in @(Get-ChildItem -LiteralPath $d.FullName -File)) {
            if ($f.Extension -match $imgExt -and $f.Name -notlike '__tmp_*') { $list.Add($f) }
        }
    }
    return $list.ToArray()
}

# ---------------- 사진 정보 (GPS 확인 + 촬영시각) ----------------
function Get-Rationals([byte[]]$bytes) {
    $out = @()
    for ($i = 0; ($i + 7) -lt $bytes.Length; $i += 8) {
        $n = [BitConverter]::ToUInt32($bytes, $i)
        $d = [BitConverter]::ToUInt32($bytes, $i + 4)
        if ($d -eq 0) { $out += 0.0 } else { $out += ([double]$n / [double]$d) }
    }
    return ,$out
}

# Status: GPS있음 / GPS없음 / EXIF없음 / 읽기실패
function Get-PhotoInfo($file) {
    $info = [pscustomobject]@{ Status = '읽기실패'; Lat = $null; Lon = $null; Taken = $null }
    $fs = $null; $img = $null
    try {
        $fs  = [IO.File]::Open($file.FullName, 'Open', 'Read', 'ReadWrite')
        $img = [System.Drawing.Image]::FromStream($fs, $false, $false)
        $ids = $img.PropertyIdList
        if ($ids.Count -eq 0) { $info.Status = 'EXIF없음' }
        else {
            $info.Status = 'GPS없음'
            if (($ids -contains 2) -and ($ids -contains 4)) {
                $la = Get-Rationals ($img.GetPropertyItem(2).Value)
                $lo = Get-Rationals ($img.GetPropertyItem(4).Value)
                if ($la.Count -ge 3 -and $lo.Count -ge 3) {
                    $lat = $la[0] + $la[1] / 60 + $la[2] / 3600
                    $lon = $lo[0] + $lo[1] / 60 + $lo[2] / 3600
                    if ($ids -contains 1) { if ([char]($img.GetPropertyItem(1).Value[0]) -eq 'S') { $lat = -$lat } }
                    if ($ids -contains 3) { if ([char]($img.GetPropertyItem(3).Value[0]) -eq 'W') { $lon = -$lon } }
                    if (-not ($lat -eq 0 -and $lon -eq 0)) { $info.Lat = $lat; $info.Lon = $lon; $info.Status = 'GPS있음' }
                }
            }
            if ($ids -contains 36867) {
                $s = [Text.Encoding]::ASCII.GetString($img.GetPropertyItem(36867).Value).Trim([char]0).Trim()
                try {
                    $dt = [datetime]::ParseExact($s, 'yyyy:MM:dd HH:mm:ss', $inv)
                    if ($ids -contains 37521) {
                        $ss = [Text.Encoding]::ASCII.GetString($img.GetPropertyItem(37521).Value).Trim([char]0).Trim()
                        if ($ss -match '^\d+$') { $dt = $dt.AddMilliseconds([double]('0.' + $ss) * 1000) }
                    }
                    $info.Taken = $dt
                } catch { }
            }
        }
    } catch { $info.Status = '읽기실패' }
    finally {
        if ($img) { $img.Dispose() }
        if ($fs)  { $fs.Dispose() }
    }

    if (-not $info.Taken) {
        if ($file.BaseName -match '(\d{8})_(\d{6})') {
            try { $info.Taken = [datetime]::ParseExact($matches[1] + $matches[2], 'yyyyMMddHHmmss', $inv) } catch { }
        }
        if (-not $info.Taken) { $info.Taken = $file.LastWriteTime }
    }
    return $info
}

# ---------------- 안전한 이름 변경 (임시 이름을 거쳐 충돌 방지) ----------------
function Invoke-Moves($pairs) {
    $tmps = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($p in $pairs) {
        $i++
        if ($i % 50 -eq 0 -or $i -eq $pairs.Count) { Write-Progress -Activity '이름 변경 중 (1/2)' -Status "$i / $($pairs.Count)" -PercentComplete ([int](100 * $i / $pairs.Count)) }
        $dir = Split-Path -Parent $p.To
        $tmp = Join-Path $dir ('__tmp_' + [guid]::NewGuid().ToString('N') + [IO.Path]::GetExtension($p.To))
        try {
            [IO.File]::Move($p.From, $tmp)
            $tmps.Add([pscustomobject]@{ Tmp = $tmp; To = $p.To; From = $p.From })
        } catch {
            Write-Host "  실패: $($p.From) : $($_.Exception.Message)" -ForegroundColor Red
        }
    }
    $i = 0; $ok = 0
    foreach ($x in $tmps) {
        $i++
        if ($i % 50 -eq 0 -or $i -eq $tmps.Count) { Write-Progress -Activity '이름 변경 중 (2/2)' -Status "$i / $($tmps.Count)" -PercentComplete ([int](100 * $i / $tmps.Count)) }
        try {
            [IO.File]::Move($x.Tmp, $x.To); $ok++
        } catch {
            Write-Host "  실패(원래 이름으로 복구 시도): $($x.To) : $($_.Exception.Message)" -ForegroundColor Red
            try { [IO.File]::Move($x.Tmp, $x.From) } catch { Write-Host "  복구 실패! 임시이름 파일: $($x.Tmp)" -ForegroundColor Red }
        }
    }
    Write-Progress -Activity '이름 변경' -Completed
    return $ok
}

$mapTemplate = @'
<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>사진 위치 지도 (카카오맵)</title>
<style>
  html, body, #map { height: 100%; margin: 0; }
  #map, #map * { -webkit-user-select: none; -moz-user-select: none; -ms-user-select: none; user-select: none; -webkit-user-drag: none; }   /* 지도 위 지번·핀 글자는 드래그로 선택되지 않게 */
  body { font-family: 'Malgun Gothic', 'Apple SD Gothic Neo', sans-serif; }
  .box { position: absolute; z-index: 1000; background: rgba(255,255,255,.95); border-radius: 6px; box-shadow: 0 1px 5px rgba(0,0,0,.4); font-size: 12px; line-height: 1.6; padding: 6px 8px; }
  #nm { left: 10px; top: 10px; max-width: 250px; max-height: 70%; overflow: auto; }
  #lay { right: 10px; top: 10px; }
  #info { left: 10px; bottom: 24px; max-width: 40vw; font-size: 13px; line-height: 1.5; padding: 8px 12px; word-break: break-all; }
  #detail { user-select: text; -webkit-user-select: text; cursor: auto; right: 10px; top: 120px; width: 300px; max-height: calc(100% - 260px); overflow: auto; display: none; font-size: 13px; padding: 8px 10px; }
  #err { left: 50%; top: 30%; transform: translateX(-50%); width: 420px; max-width: 90vw; display: none; font-size: 14px; padding: 12px 16px; }
  #err code { background: #eee; padding: 1px 4px; }
  .pop b { display: block; margin-bottom: 2px; word-break: break-all; }
  .pop a { margin-right: 8px; }
  .jb { padding-bottom: 12px; pointer-events: none; }
  .jb span { display: block; white-space: nowrap; background: rgba(255,255,255,.9); border: 1px solid #999; border-radius: 3px; padding: 0 4px; font-size: 11px; font-weight: bold; color: #222; }
  .jb i { font-weight: normal; color: #c62828; }
  .pin { box-sizing: border-box; border: 1.5px solid #fff; border-radius: 50%; color: #fff; font-size: 9px; font-weight: bold; display: flex; align-items: center; justify-content: center; opacity: .92; cursor: pointer; box-shadow: 0 0 2px rgba(0,0,0,.4); }
  .ring { width: 28px; height: 28px; box-sizing: border-box; border: 3px solid #ffb300; border-radius: 50%; pointer-events: none; }
</style>
</head>
<body>
<div id="map"></div>

<div id="nm" class="box">
  <div id="nm_t"></div>
  <label><input type="checkbox" id="nm_only"> 이름 없는 사진만 보기</label><br>
  <button type="button" id="nm_prev">◀ 이전</button> <button type="button" id="nm_next">다음 ▶</button> <span id="nm_pos"></span>
  <details style="margin-top:4px"><summary style="cursor:pointer">목록</summary><div id="nm_list" style="max-height:160px;overflow:auto"></div></details>
  <div id="nr_box" style="display:none;margin-top:6px;padding-top:6px;border-top:1px solid #ccc">
    <div id="nr_t"></div>
    <label><input type="checkbox" id="nr_only"> 가까운 지번 사진만 보기</label><br>
    <button type="button" id="nr_prev">◀ 이전</button> <button type="button" id="nr_next">다음 ▶</button> <span id="nr_pos"></span>
    <details style="margin-top:4px"><summary style="cursor:pointer">목록 (이름의 지번 → 표시한 지번)</summary><div id="nr_list" style="max-height:160px;overflow:auto"></div></details>
  </div>
  <details id="up_box" style="display:none;margin-top:6px;padding-top:6px;border-top:1px solid #ccc"><summary id="up_t" style="cursor:pointer;color:#c62828"></summary><div id="up_list" style="max-height:200px;overflow:auto"></div></details>
</div>

<div id="lay" class="box">
  <label><input type="radio" name="mt" value="road" checked> 일반 지도</label>
  <label><input type="radio" name="mt" value="sky"> 스카이뷰(위성)</label><br>
  <label><input type="checkbox" id="ly_dist"> 지적편집도 (필지 경계)</label><br>
  <label><input type="checkbox" id="ly_lab" checked> 지번 표시</label>
  <label><input type="checkbox" id="ly_ph" checked> 사진 위치</label>
</div>

<div id="detail" class="box"></div>
<div id="info" class="box"></div>
<div id="err" class="box"></div>

<script>
var D = __DATA__;
function esc(s) { return String(s).replace(/[&<>"']/g, function (c) { return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function $(id) { return document.getElementById(id); }

var started = false;
var map, ring;
var pos = [];           // 사진별 좌표(LatLng)
var pinOvs = [];        // 화면에 그린 핀(점/묶음)
var labelOvs = [];      // 지번 글자
var curList = [];       // 겹친 점 목록
var onlyNone = false;   // true면 이름 없는 사진만 보임
var onlyNear = false;   // true면 가까운 지번으로 표시한 사진만 보임
var nearIdx = [];       // 가까운 지번(근사 위치)으로 표시한 사진 번호
var nearCur = -1;
var showPhotos = true;
var showLabels = true;
var noneIdx = [];       // 이름에 주소가 없는 사진 번호(촬영 시각 순)
var noneCur = -1;
var GR = 14;            // 이 거리(화면 픽셀) 안에 있는 사진은 한 핀으로 묶음 (멀리서나 가까이서나 같은 규칙)

// ---- 카카오 지도 불러오기 (키/도메인이 틀리면 안내 상자를 보여줌) ----
function showErr() {
  if (started) { return; }
  var e = $('err');
  e.style.display = 'block';
  e.innerHTML = '<b>카카오 지도를 불러오지 못했습니다.</b><ol style="margin:6px 0;padding-left:20px">' +
    '<li>저장된 키가 <b>JavaScript 키</b>인지 확인 (REST API 키는 안 됩니다)</li>' +
    '<li>카카오 개발자 사이트 [플랫폼 키] &gt; JavaScript 키 &gt; [JavaScript SDK 도메인]에 <code>http://localhost:8765</code> 등록</li>' +
    '<li>[카카오맵] &gt; [사용 설정]이 ON인지</li><li>인터넷 연결</li></ol>' +
    '<button type="button" onclick="return resetKey();">저장된 JavaScript 키 지우기</button> <span id="errmsg" style="font-size:12px"></span>';
}
function resetKey() {
  fetch('/resetkey', { method: 'POST', body: JSON.stringify({ token: D.token }) })
    .then(function (r) { return r.json(); })
    .then(function (res) { $('errmsg').textContent = res.ok ? '지웠습니다. PowerShell 창에서 Enter로 닫고 다시 실행하면 키를 새로 묻습니다.' : res.msg; })
    .catch(function () { $('errmsg').textContent = '실패: PowerShell 창이 닫혔는지 확인하세요.'; });
  return false;
}
var sdk = document.createElement('script');
sdk.src = 'https://dapi.kakao.com/v2/maps/sdk.js?appkey=' + encodeURIComponent(D.jskey) + '&autoload=false&libraries=services';
sdk.onload = function () {
  if (window.kakao && kakao.maps && kakao.maps.load) { kakao.maps.load(startMap); } else { showErr(); }
};
sdk.onerror = showErr;
document.head.appendChild(sdk);
setTimeout(showErr, 10000);

// ---- 핀 그리기: 가까운 사진은 한 핀으로 묶음. 모양은 항상 같음 ----
//  초록 = 묶음 전부 '이름의 주소'로 찾은 위치, 빨강 = GPS 사진(이름에 주소 있음), 파랑 = 이름에 주소 없는 GPS 사진이 하나라도 있음, 숫자 = 사진 장수(1장이면 숫자 없음)
function byTime(x, y) { return D.photos[x].t < D.photos[y].t ? -1 : (D.photos[x].t > D.photos[y].t ? 1 : 0); }
function pinSize(g) { return 18; }
function findGroup(cells, pt) {
  var cx = Math.floor(pt.x / GR), cy = Math.floor(pt.y / GR);
  for (var a = -1; a <= 1; a++) {
    for (var b = -1; b <= 1; b++) {
      var arr = cells[(cx + a) + ',' + (cy + b)];
      if (!arr) { continue; }
      for (var k = 0; k < arr.length; k++) {
        var dx = arr[k].x - pt.x, dy = arr[k].y - pt.y;
        if (dx * dx + dy * dy <= GR * GR) { return arr[k]; }
      }
    }
  }
  return null;
}
function bestJibun(g) {
  var cnt = {}, best = '', bc = 0;
  g.m.forEach(function (i) { var j = D.photos[i].j; if (j) { cnt[j] = (cnt[j] || 0) + 1; if (cnt[j] > bc) { bc = cnt[j]; best = j; } } });
  return best;
}
// 핀 재사용: 같은 핀은 지도에 그대로 두고, 바뀐 것만 만들고 지움
var poolPin = {}, newPin = {}, poolLab = {}, newLab = {}, poolJ = {}, newJ = {};
function place(prev, next, sig, create) {
  while (next[sig]) { sig += '+'; }
  var o = prev[sig];
  if (o) { delete prev[sig]; } else { o = create(); }
  if (!o.getMap()) { o.setMap(map); }
  next[sig] = o;
  return o;
}
function drop(prev) { Object.keys(prev).forEach(function (k) { prev[k].setMap(null); }); }
function drawPin(g) {
  var size = pinSize(g), el = document.createElement('div');
  el.className = 'pin';
  el._ids = g.m; applySel(el);
  el.style.cssText = 'width:' + size + 'px;height:' + size + 'px;';
  var fi = D.pf[g.m[0]];
  g.m.forEach(function (i) { pinOff[i] = fi * 0.6 * size; });
  if (g.m.length > 1) { el.textContent = String(g.m.length); }
  shape(el, fi, g.near ? 'ap' : (g.ng === g.m.length ? 'nm' : (g.none ? 'nn' : '')));
  var ov = $('xl_show') && $('xl_show').checked && xlItems.some(function (it) { return xlDist(it.ll, g.ll) < 1; });
  el._g = g; el._at = g.ll.toString();
  el.addEventListener('click', function (e) { e.stopPropagation(); onPin(el._g); });
  var sig = [el.style.cssText, el.textContent, g.m.join(), ov].join('|');
  var o = place(poolPin, newPin, sig, function () { var c = new kakao.maps.CustomOverlay({ position: g.ll, content: el, xAnchor: 0.5 - (ov ? 0.55 : fi * 0.6), yAnchor: ov ? 0.2 : 0.5, zIndex: (g.none || g.near) ? 3 : 2, clickable: true }); c._el = el; return c; });
  o._el._g = g; applySel(o._el);
  pinOvs.push(o);
}
// 화면에 보이는 사진을 묶어서 핀과 지번 글자를 다시 그림 (지도 이동/확대, 필터, 이름 변경 때마다)
function refreshView() {
  pinOvs = []; labelOvs = []; newPin = {}; newLab = {};
  var proj = map.getProjection(), bnd = map.getBounds(), sw = bnd.getSouthWest(), ne = bnd.getNorthEast();
  var dl = (ne.getLat() - sw.getLat()) * 0.3, dg = (ne.getLng() - sw.getLng()) * 0.3;
  var lo0 = sw.getLng() - dg, lo1 = ne.getLng() + dg, la0 = sw.getLat() - dl, la1 = ne.getLat() + dl;
  var groups = [], cells = {};
  GR = map.getLevel() >= 6 ? 40 : (map.getLevel() >= 4 ? 26 : 14);
  D.photos.forEach(function (p, i) {
    if (onlyNone && p.r) { return; }
    if (onlyNear && p.g !== 2) { return; }
    if (jmode && p.jll) { return; }
    if (fdOff[D.pf[i]]) { return; }
    if (p.la < la0 || p.la > la1 || p.lo < lo0 || p.lo > lo1) { return; }
    var pt = proj.containerPointFromCoords(pos[i]), o0 = proj.containerPointFromCoords(pos[0]);
    pt = { x: pt.x - o0.x, y: pt.y - o0.y };
    var fi = D.pf[i], fc = (cells[fi] = cells[fi] || {});
    var g = findGroup(fc, pt);
    if (!g) {
      g = { x: pt.x, y: pt.y, m: [], sla: 0, slo: 0, minx: pt.x, maxx: pt.x, miny: pt.y, maxy: pt.y, none: false, near: false, ng: 0 };
      groups.push(g);
      var key = Math.floor(pt.x / GR) + ',' + Math.floor(pt.y / GR);
      (fc[key] = fc[key] || []).push(g);
    }
    g.m.push(i); g.sla += p.la; g.slo += p.lo;
    if (pt.x < g.minx) { g.minx = pt.x; } if (pt.x > g.maxx) { g.maxx = pt.x; }
    if (pt.y < g.miny) { g.miny = pt.y; } if (pt.y > g.maxy) { g.maxy = pt.y; }
    if (!p.r) { g.none = true; }
    if (p.g) { g.ng++; }
    if (p.g === 2) { g.near = true; }
  });
  groups.forEach(function (g) {
    g.ll = new kakao.maps.LatLng(g.sla / g.m.length, g.slo / g.m.length);
    g.ext = Math.max(g.maxx - g.minx, g.maxy - g.miny);
    if (showPhotos) { drawPin(g); }
  });
  drop(poolPin); poolPin = newPin;
  if (!showLabels || map.getLevel() > 4) { drop(poolLab); poolLab = {}; return; }
  // 지번 글자: 사진이 많은 핀부터, 이미 놓인 글자와 겹치면 건너뜀 (확대하면 나타남)
  var placed = [];
  groups.slice().sort(function (a, b) { return b.m.length - a.m.length; }).forEach(function (g) {
    var best = coordMode ? D.photos[g.m[0]].la.toFixed(6) + ', ' + D.photos[g.m[0]].lo.toFixed(6) : bestJibun(g);
    if (!best) { return; }
    var plain = best + (g.m.length > 1 ? ' (' + g.m.length + ')' : '');
    var w = plain.length * 7 + 14, h = 18, r = pinSize(g) / 2 + 2;
    var pt = proj.containerPointFromCoords(g.ll);
    var box = { l: pt.x - w / 2, r: pt.x + w / 2, t: pt.y - r - h, b: pt.y - r };
    var txt = esc(best) + (g.m.length > 1 ? ' <i>(' + g.m.length + ')</i>' : '');
    var o = place(poolLab, newLab, txt + '|' + g.ll.toString() + '|' + r, function () { return new kakao.maps.CustomOverlay({ position: g.ll, content: '<div class="jb" data-at="' + g.ll.toString() + '" style="padding-bottom:' + Math.round(r) + 'px"><span>' + txt + '</span></div>', xAnchor: 0.5, yAnchor: 1, zIndex: 5 }); });
    labelOvs.push(o);
  });
  drop(poolLab); poolLab = newLab;
}

// ---- 사진 상세 (오른쪽 상자) ----
// 입력칸에 미리 넣어 둘 주소: 이 사진의 주소, 없으면 가장 가까운 사진의 주소에서 지번만 뺀 것
function suggestAddr(i) {
  var p = D.photos[i];
  if (p.a) { return p.a; }
  var best = null, bd = 1e9;
  D.photos.forEach(function (q, j) {
    if (j === i || !q.a) { return; }
    var d = Math.pow(q.la - p.la, 2) + Math.pow(q.lo - p.lo, 2);
    if (d < bd) { bd = d; best = q; }
  });
  return best ? best.a.replace(/(산\s*)?\d+(-\d+)?$/, '') : '';
}
function rnKey(e, i) { e.stopPropagation(); if (e.key === 'Enter') { return doRename(i); } return true; }
function doRename(i) {
  var el = $('rn'), msg = $('rnmsg');
  var addr = el.value.trim().replace(/^[^가-힣]*닫기\s*/, '');
  if (!addr) { msg.style.color = '#c62828'; msg.textContent = '주소를 입력하세요.'; return false; }
  msg.style.color = '#555'; msg.textContent = '바꾸는 중...';
  fetch('/rename', { method: 'POST', body: JSON.stringify({ token: D.token, i: i, addr: addr, coord: $('rn_c') ? $('rn_c').checked : true }) })
    .then(function (r) { return r.json(); })
    .then(function (res) {
      if (!res.ok) { msg.style.color = '#c62828'; msg.textContent = res.msg; return; }
      var p = D.photos[i];
      var wasNone = !p.r;
      var pp = noneIdx.indexOf(i);
      p.n = res.name; p.a = res.addr; p.j = res.jibun; p.done = true; p.r = 1;
      (res.others || []).forEach(function (o) { var q = D.photos[o.i]; q.n = o.name; q.a = o.addr; q.j = o.jibun; q.r = 1; });
      collectNone();
      if (wasNone && pp >= 0) { noneCur = pp - 1; }
      if (!noneIdx.length && onlyNone) { onlyNone = false; $('nm_only').checked = false; }
      refreshView();
      refreshNone();
      showDetail(i, curList.length > 1);
    })
    .catch(function () { msg.style.color = '#c62828'; msg.textContent = '실패: PowerShell 창이 닫혔는지 확인하세요.'; });
  return false;
}
function detailHtml(i, back) {
  var p = D.photos[i];
  var c = p.la.toFixed(6) + ', ' + p.lo.toFixed(6);
  var kakao_url = 'https://map.kakao.com/link/map/' + encodeURIComponent('사진') + ',' + p.la + ',' + p.lo;
  var rn = '<details' + (p.r ? '' : ' open') + ' style="margin-top:6px"><summary style="cursor:pointer">이름 직접 바꾸기</summary>' +
    '<div style="margin-top:4px">주소를 지번까지 입력:<br>' +
    '<input id="rn" type="text" value="' + esc(suggestAddr(i)) + '" style="width:100%;box-sizing:border-box" onkeydown="return rnKey(event,' + i + ');">' +
    '<label style="display:block;margin-top:4px"><input type="checkbox" id="rn_c" checked> 이름에 좌표도 넣기</label>' +
    '<button type="button" onclick="return doRename(' + i + ');" style="margin-top:4px">이름 바꾸기</button> <span id="rnmsg" style="font-size:12px"></span></div></details>';
  var geoNote = '';
  if (p.g) {
    rn = '<div style="margin-top:6px;color:#555;font-size:12px">이 사진의 위치는 파일 이름의 주소에서 찾은 것입니다. 위치를 바꾸려면 파일 이름의 주소를 고친 뒤 지도를 다시 여세요.</div>';
    geoNote = (p.g === 2) ? '<div style="color:#e65100;font-weight:bold">⚠ 가까운 지번 위치로 표시 (근사)</div>' +
      '<div style="color:#e65100">파일 이름의 지번을 카카오에서 찾지 못했습니다(지번 말소·합필 등). <b>' + esc(p.ua) + '</b> 위치로 대신 표시했으니 실제 위치와 다를 수 있습니다. 지적편집도로 확인하세요.</div>' :
      '<div style="color:#2e7d32;font-weight:bold">파일 이름의 주소로 찾은 위치 (실제 촬영 위치와 다를 수 있음)</div>' +
      (p.k > 1 ? '<div style="color:#e65100">같은 주소 후보가 ' + p.k + '곳입니다. 첫 번째를 썼으니 맞는지 확인하세요.</div>' : '');
  }
  return '<div class="pop"><a href="#" onclick="return closeDetail();" style="float:right;margin:0">✕ 닫기</a>' +
    (back ? '<a href="#" onclick="return showList();">&larr; 목록으로</a><br>' : '') +
    (p.done ? '<div style="color:#2e7d32;font-weight:bold">✔ 이름을 바꿨습니다</div>' : '') +
    (!p.r ? '<div style="color:#1565c0;font-weight:bold">이름에 주소가 없는 사진</div>' : '') + geoNote +
    '<b>' + esc(p.n) + '</b>' + (p.a ? esc(p.a) + '<br>' : '') + esc(p.t) + '<br>' + c + '<br>' + photoInfo(i) +
    '<img src="' + esc(p.u) + '" loading="lazy" style="max-width:270px;max-height:200px;display:block;margin:4px 0">' +
    '<a href="' + esc(p.u) + '" target="_blank">사진 크게 보기</a>' +
    '<a href="https://www.google.com/maps?q=' + p.la + ',' + p.lo + '" target="_blank">구글맵에서 보기</a>' +
    '<a href="' + kakao_url + '" target="_blank">카카오맵에서 보기</a>' + rn + '</div>';
}
function listHtml() {
  var h = '<div class="pop"><a href="#" onclick="return closeDetail();" style="float:right;margin:0">✕ 닫기</a>' +
    '<b>이 위치의 사진 ' + curList.length + '장</b>(눌러서 선택)' +
    '<div style="max-height:200px;overflow:auto;margin-top:4px">';
  curList.forEach(function (i) {
    var p = D.photos[i];
    h += '<a href="#" onclick="return showDetail(' + i + ', true);" style="display:block;margin:2px 0">' + esc(p.t) + ' · ' + esc(p.n) + '</a>';
  });
  return h + '</div></div>';
}
// 선택 표시: 따로 도형을 얹지 않고 누른 핀 자체에 테두리
var selI = null, selAddr = null;
function applySel(el) {
  var on = (selI !== null && el._ids && el._ids.indexOf(selI) >= 0) || (selAddr !== null && el._addr === selAddr);
  el.classList.toggle('sel', on);
}
function markSel() { Array.prototype.forEach.call(document.querySelectorAll('.pin, .pj, .ov, .xp'), applySel); }
function selectPhoto(i) { selI = i; selAddr = null; markSel(); }
function clearSel() { selI = null; selAddr = null; markSel(); }
function showDetail(i, back) {
  var d = $('detail');
  d.innerHTML = detailHtml(i, back);
  d.style.display = 'block';
  selectPhoto(i);
  return false;
}
function showList() {
  var d = $('detail');
  d.innerHTML = listHtml();
  d.style.display = 'block';
  return false;
}
function closeDetail() { $('detail').style.display = 'none'; clearSel(); return false; }

// ---- 핀 누르기: 1장이면 상세 / 거의 같은 자리면 목록 / 넓게 흩어진 묶음이면 그 사진들이 보이게 확대 ----
function onPin(g) {
  var list = g.m.slice().sort(byTime);
  if (list.length === 1) { curList = list; showDetail(list[0], false); return; }
  if (g.ext <= 6 || map.getLevel() <= 1) { curList = list; showList(); selectPhoto(list[0]); return; }
  var b = new kakao.maps.LatLngBounds();
  list.forEach(function (i) { b.extend(pos[i]); });
  map.setBounds(b, 90, 90, 90, 90);
}

// ---- 이름 없는 사진 찾기 상자 ----
function collectNone() {
  noneIdx = [];
  D.photos.forEach(function (p, i) { if (!p.r) { noneIdx.push(i); } });
  noneIdx.sort(function (x, y) { var a = D.photos[x].t, b = D.photos[y].t; return a < b ? -1 : (a > b ? 1 : 0); });
}
function openPhoto(i) {
  if (map.getLevel() > 3) { map.setLevel(3); }
  map.setCenter(pos[i]);
  curList = [i];
  showDetail(i, false);
  refreshNone();
}
function goNone(step) {
  if (!noneIdx.length) { return; }
  if (noneCur < 0) { noneCur = step > 0 ? 0 : noneIdx.length - 1; }
  else { noneCur = (noneCur + step + noneIdx.length) % noneIdx.length; }
  openPhoto(noneIdx[noneCur]);
}
function openNone(i) { noneCur = noneIdx.indexOf(i); openPhoto(i); return false; }
function refreshNone() {
  var t = $('nm_t'), ps = $('nm_pos'), ls = $('nm_list');
  t.innerHTML = noneIdx.length ? '이름에 주소 없는 사진 <b style="color:#1565c0">' + noneIdx.length + '</b>장' : '<span style="color:#2e7d32">이름 없는 사진 없음 ✔</span>';
  ps.textContent = (noneIdx.length && noneCur >= 0) ? (noneCur + 1) + ' / ' + noneIdx.length : '';
  var h = '';
  noneIdx.forEach(function (i) { var p = D.photos[i]; h += '<a href="#" onclick="return openNone(' + i + ');" style="display:block;margin:2px 0">' + esc(p.t) + ' · ' + esc(p.n) + '</a>'; });
  ls.innerHTML = h;
  $('nm_only').disabled = !noneIdx.length;
}

// ---- 가까운 지번(근사 위치)으로 표시한 사진 찾기 / 못 올린 사진 목록 ----
function collectNear() {
  nearIdx = [];
  D.photos.forEach(function (p, i) { if (p.g === 2) { nearIdx.push(i); } });
}
function goNear(step) {
  if (!nearIdx.length) { return; }
  if (nearCur < 0) { nearCur = step > 0 ? 0 : nearIdx.length - 1; }
  else { nearCur = (nearCur + step + nearIdx.length) % nearIdx.length; }
  openPhoto(nearIdx[nearCur]);
}
function openNear(i) { nearCur = nearIdx.indexOf(i); openPhoto(i); return false; }
function refreshNear() {
  var box = $('nr_box');
  if (!nearIdx.length) { box.style.display = 'none'; return; }
  box.style.display = 'block';
  $('nr_t').innerHTML = '가까운 지번으로 표시한 사진 <b style="color:#e65100">' + nearIdx.length + '</b>장 (주황 점)';
  $('nr_pos').textContent = nearCur >= 0 ? (nearCur + 1) + ' / ' + nearIdx.length : '';
  var h = '';
  nearIdx.forEach(function (i) { var p = D.photos[i]; h += '<a href="#" onclick="return openNear(' + i + ');" style="display:block;margin:2px 0">' + esc(p.a) + ' → ' + esc(p.ua) + '</a>'; });
  $('nr_list').innerHTML = h;
}
function renderUnplaced() {
  var box = $('up_box'), u = D.unplaced || [];
  if (!u.length) { box.style.display = 'none'; return; }
  box.style.display = 'block';
  $('up_t').textContent = '지도에 못 올린 사진 ' + (D.skipped || u.length) + '장 (눌러서 이유 보기)';
  var h = '';
  u.forEach(function (x) { h += '<div style="margin:4px 0;word-break:break-all">' + esc(x.n) + '<br><span style="color:#c62828">' + esc(x.w) + '</span></div>'; });
  if ((D.skipped || 0) > u.length) { h += '<div>... 외 ' + (D.skipped - u.length) + '장 (사진 폴더의 사진위치목록.csv 참고)</div>'; }
  $('up_list').innerHTML = h;
}

// ---- 지도 시작 (카카오 SDK가 준비된 뒤 한 번 실행) ----
function startMap() {
  started = true;
  $('err').style.display = 'none';
  pos = D.photos.map(function (p) { return new kakao.maps.LatLng(p.la, p.lo); });
  map = new kakao.maps.Map($('map'), { center: pos[0], level: 4 });
  map.addControl(new kakao.maps.ZoomControl(), kakao.maps.ControlPosition.BOTTOMRIGHT);
  ring = new kakao.maps.CustomOverlay({ content: '<div class="ring"></div>', xAnchor: 0.5, yAnchor: 0.5, zIndex: 20 });

  // 사진이 한 장이면 그 자리로, 여러 장이면 전체가 보이게
  if (pos.length === 1) { map.setLevel(3); map.setCenter(pos[0]); }
  else {
    var b = new kakao.maps.LatLngBounds();
    pos.forEach(function (ll) { b.extend(ll); });
    map.setBounds(b, 70, 70, 70, 70);
  }

  kakao.maps.event.addListener(map, 'idle', refreshView);

  // 지도 종류 / 지적편집도 / 지번 / 사진 위치
  var mts = document.getElementsByName('mt');
  for (var k = 0; k < mts.length; k++) {
    mts[k].onchange = function () {
      map.setMapTypeId(this.value === 'sky' ? kakao.maps.MapTypeId.HYBRID : kakao.maps.MapTypeId.ROADMAP);
    };
  }
  $('ly_dist').onchange = function () {
    if (this.checked) { map.addOverlayMapTypeId(kakao.maps.MapTypeId.USE_DISTRICT); }
    else { map.removeOverlayMapTypeId(kakao.maps.MapTypeId.USE_DISTRICT); }
  };
  $('ly_lab').onchange = function () { showLabels = this.checked; refreshView(); };
  $('ly_ph').onchange = function () { showPhotos = this.checked; refreshView(); };

  $('nm_only').onchange = function () { onlyNone = this.checked; if (this.checked) { onlyNear = false; $('nr_only').checked = false; } refreshView(); };
  $('nr_only').onchange = function () { onlyNear = this.checked; if (this.checked) { onlyNone = false; $('nm_only').checked = false; } refreshView(); };
  $('nr_prev').onclick = function () { goNear(-1); };
  $('nr_next').onclick = function () { goNear(1); };
  $('nm_prev').onclick = function () { goNone(-1); };
  $('nm_next').onclick = function () { goNone(1); };
  collectNone();
  refreshNone();
  collectNear();
  refreshNear();
  renderUnplaced();
  refreshView();
  xlInit();
}

$('info').innerHTML = '사진 <b>' + D.photos.length + '</b>장' + (D.skipped ? ' (위치 모름 ' + D.skipped + '장 제외)' : '');
</script>
<style>
  #info { max-height: calc(100vh - 165px); overflow: auto; }
  #xl { margin-top: 8px; border-top: 1px solid #ccc; padding-top: 8px; max-height: 40vh; overflow: auto; font-size: 12px; display: none; }
  #xl label { display: flex; justify-content: space-between; margin-top: 4px; gap: 6px; }
  #xl select, #xl input[type=number] { width: 165px; }
  #xl button { margin-top: 6px; width: 100%; }
  .xp { width: 14px; height: 19px; cursor: pointer; }
  .pj { width: 14px; height: 14px; box-sizing: border-box; border: 3px solid #1565c0; background: #fff; box-shadow: 0 0 2px #000; cursor: pointer; }
  .ov { width: 24px; height: 24px; box-sizing: border-box; border: 4px solid #8e24aa; border-radius: 50%; background: #ffd600; color: #000; font: bold 13px/16px sans-serif; text-align: center; box-shadow: 0 0 0 2px #000; cursor: pointer; }
  .xlab { margin-top: 2px; white-space: nowrap; background: #f3e5f5; border: 1px solid #8e24aa; border-radius: 3px; padding: 0 4px; font: bold 11px sans-serif; color: #4a148c; pointer-events: none; }
  .xlab.both { margin-top: 17px; background: #ffd600; border-color: #000; color: #000; }
  .xp i { display: block; width: 12px; height: 12px; margin: 1px; background: #8e24aa; border: 1.5px solid #fff; box-sizing: border-box; border-radius: 50% 50% 50% 0; transform: rotate(-45deg); box-shadow: 0 0 2px #000; }
  .pin.sel, .pj.sel, .ov.sel, .xp.sel i { box-shadow: 0 0 0 3px #ffea00, 0 0 0 5px #000; opacity: 1; }
  #info { width: 250px; font-size: 12px; }
  #xl_cols > label { align-items: center; } #xl_cols select, #xl_cols input[type=number] { flex: none; }
  #info.fold > *:not(#ui_bar) { display: none !important; }
  #info select, #info input[type=number] { width: 130px !important; }
  #fd_path { width: 150px !important; }
  .pj { width: 18px; height: 18px; border: 1.5px solid #fff; border-radius: 50%; color: #fff; font: bold 12px/15px sans-serif; text-shadow: 0 0 2px #000; text-align: center; }
  .xp { width: 18px; height: 24px; } .xp i { width: 16px; height: 16px; }
  .pin { font-size: 12px; text-shadow: 0 0 2px #000; }
  .pin.near, .pj.near, .xp.near { transform: scale(1.7); }
  #viewer { display: none; position: fixed; inset: 0; z-index: 3000; background: rgba(0,0,0,.85); align-items: center; justify-content: center; overflow: hidden; }
  #viewer img { max-width: 90vw; max-height: 88vh; cursor: grab; touch-action: none; }
  #viewer div { position: absolute; bottom: 14px; }
</style>
<div id="xl">
  <b><span style="color:#8e24aa">&#9679;</span> 엑셀 주소 (보라색 물방울 핀)</b>
  <input type="file" id="xl_file" accept=".xlsx,.xls,.xlsm,.csv">
  <div id="xl_opt" style="display:none">
    <details id="xl_cols" open><summary>열 선택</summary>
    <label>시트 <select id="xl_sheet"></select></label>
    <label>제목 행 <input type="number" id="xl_head" min="1"></label>
    <label>주소(시 면 리) <select id="xl_addr"></select></label>
    <label>본번 <select id="xl_main"></select></label>
    <label>부번 <select id="xl_sub"></select></label>
    <label>산 여부(선택) <select id="xl_san"></select></label>
    </details>
    <button id="xl_go">지도에 표시</button>
    <button id="xl_del">저장한 엑셀 지우기</button>
  </div>
  <div id="xl_mode" style="margin-top:4px">사진 핀 위치: <label style="display:inline"><input type="radio" name="pm" checked onchange="setMode(true)"> 지번</label> <label style="display:inline"><input type="radio" name="pm" onchange="setMode(false)"> 좌표</label></div>
  <div id="rv_msg"></div>
  <div id="xl_msg"></div>
  <div id="xl_sum"></div>
  <div id="xl_info"></div>
  <div id="xl_fail"></div>
</div>
<script>
var jmode = true, coordMode = false, xlItems = [], xlBook = null, xlRows = [], xlFirst = 0, xlOvs = [], xlRun = 0, xlCache = {};
function xlInit() {
  $('info').appendChild($('xl'));
  $('xl').style.display = 'block';
  fdInit();
  uiInit();
  var s = document.createElement('script');
  s.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  s.onerror = function () { $('xl_msg').textContent = '엑셀 읽기 도구를 불러오지 못했습니다. 인터넷 연결을 확인하세요.'; };
  document.head.appendChild(s);
  $('xl_file').onchange = function () {
    var f = this.files[0];
    if (!f) { return; }
    var r = new FileReader();
    r.onload = function () {
      try {
        if (/\.csv$/i.test(f.name)) {
          var t;
          try { t = new TextDecoder('utf-8', { fatal: true }).decode(r.result); } catch (e) { t = new TextDecoder('euc-kr').decode(r.result); }
          xlBook = XLSX.read(t, { type: 'string', raw: true });
        } else { xlBook = XLSX.read(r.result, { type: 'array' }); }
        xlClear(); xlForget();
        $('xl_sheet').innerHTML = xlBook.SheetNames.map(function (n) { return '<option>' + esc(n) + '</option>'; }).join('');
        $('xl_opt').style.display = 'block';
        xlSheet();
      } catch (e) { $('xl_msg').textContent = '파일을 읽지 못했습니다: ' + e.message; }
    };
    r.readAsArrayBuffer(f);
  };
  $('xl_sheet').onchange = xlSheet;
  $('xl_head').onchange = xlColumns;
  $('xl_go').onclick = xlStart;
  $('xl_del').onclick = function () { xlForget(); xlClear(); xlRows = []; $('xl_file').value = ''; $('xl_opt').style.display = 'none'; refreshView(); };
  kakao.maps.event.addListener(map, 'idle', drawJ);
  $('ly_ph').addEventListener('change', drawJ);
  fetch('/geocache', { cache: 'no-store' }).then(function (r) { return r.json(); }).catch(function () { return {}; }).then(function (c) {
    var j = c.j || {}, x = c.x || {};
    Object.keys(j).forEach(function (k) { var v = j[k]; jCache[k] = v.length ? new kakao.maps.LatLng(v[0], v[1]) : v; });
    Object.keys(x).forEach(function (k) { var v = x[k]; xlCache[k] = { ll: new kakao.maps.LatLng(v[0], v[1]), key: v[2], stale: v[3] }; });
    revStart();
    xlRestore();
  });
}
// 새로고침해도 남고, 탭을 닫으면 지워짐(sessionStorage)
var XL_KEY = 'photoMapExcel';
function xlForget() { try { sessionStorage.removeItem(XL_KEY); } catch (e) { } }
function xlSave() {
  var cache = {};
  Object.keys(xlCache).forEach(function (k) { var c = xlCache[k]; cache[k] = [c.ll.getLat(), c.ll.getLng(), c.key, c.stale]; });
  try {
    var sel = $('xl_sheet');
    sessionStorage.setItem(XL_KEY, JSON.stringify({ rows: xlRows, first: xlFirst, sheet: sel.options[sel.selectedIndex].text, head: $('xl_head').value,
      cols: ['xl_addr', 'xl_main', 'xl_sub', 'xl_san'].map(function (id) { return $(id).value; }), cache: cache }));
  } catch (e) { xlForget(); $('rv_msg').textContent = '엑셀이 너무 커서 저장하지 못했습니다. 새로고침하면 다시 올려 주세요.'; }
}
function xlRestore() {
  try {
    var d = JSON.parse(sessionStorage.getItem(XL_KEY));
    if (!d) { return; }
    xlRows = d.rows; xlFirst = d.first;
    Object.keys(d.cache).forEach(function (k) { var c = d.cache[k]; xlCache[k] = { ll: new kakao.maps.LatLng(c[0], c[1]), key: c[2], stale: c[3] }; });
    $('xl_sheet').innerHTML = '<option>' + esc(d.sheet) + '</option>';
    $('xl_head').value = d.head;
    xlColumns();
    ['xl_addr', 'xl_main', 'xl_sub', 'xl_san'].forEach(function (id, n) { $(id).value = d.cols[n]; });
    $('xl_opt').style.display = 'block';
    xlStart();
  } catch (e) { xlForget(); }
}
function xlClear() {
  xlRun++;
  xlOvs.forEach(function (o) { o.setMap(null); });
  xlOvs = []; xlItems = []; $('xl_sum').textContent = '';
  drawJ();
  $('xl_msg').textContent = ''; $('xl_info').innerHTML = ''; $('xl_fail').innerHTML = '';
}
function xlSheet() {
  xlClear();
  var ws = xlBook.Sheets[xlBook.SheetNames[$('xl_sheet').selectedIndex]];
  xlRows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: true });
  xlFirst = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']).s.r : 0;
  // 제목 행 추정: 앞 20행 중 '본번'이 있는 행, 없으면 칸이 가장 많이 채워진 행
  var best = 0, bc = -1;
  xlRows.slice(0, 20).forEach(function (row, k) {
    var c = row.filter(function (v) { return String(v).trim() !== ''; }).length;
    if (/본번/.test(row.join(' '))) { c += 1000; }
    if (c > bc) { bc = c; best = k; }
  });
  $('xl_head').value = best + xlFirst + 1;
  xlColumns();
}
function xlColumns() {
  var head = xlRows[$('xl_head').value - 1 - xlFirst] || [];
  function fill(id, re, none) {
    var html = '<option value="-1">' + none + '</option>', pick = -1;
    for (var c = 0; c < head.length; c++) {
      var name = String(head[c]).replace(/\s+/g, ' ').trim();
      html += '<option value="' + c + '">' + esc(name || (c + 1) + '번째 열') + '</option>';
      if (pick < 0 && re.test(name.replace(/ /g, ''))) { pick = c; }
    }
    $(id).innerHTML = html;
    $(id).value = String(pick);
  }
  fill('xl_addr', /주소|소재지|위치|동리|리명/, '선택하세요');
  fill('xl_main', /본번|주번/, '선택하세요');
  fill('xl_sub', /부번/, '없음');
  fill('xl_san', /^산$|산여부|산구분|대장구분|토지구분/, '없음');
}
function xlStart() {
  var a = +$('xl_addr').value, m = +$('xl_main').value, s = +$('xl_sub').value, san = +$('xl_san').value;
  xlClear();
  if (a < 0 || m < 0) { $('xl_msg').textContent = '주소 열과 본번 열을 선택하세요.'; return; }
  var list = [], byKey = {}, bad = [], total = 0, dup = [];
  for (var k = $('xl_head').value - xlFirst; k < xlRows.length; k++) {
    var row = xlRows[k], no = k + xlFirst + 1;
    var base = String(row[a] || '').replace(/\s+/g, ' ').trim();
    var mt = String(row[m] || '').replace(/[\s,]/g, '');
    if (!base && !mt) { continue; }
    total++;
    var mm = mt.match(/^(산)?0*([1-9]\d*)(?:-0*(\d+))?(번지)?$/);
    if (!base || !mm) { bad.push(no + '행: 주소 또는 본번을 확인하세요'); continue; }
    var st = s < 0 ? '' : String(row[s] || '').replace(/\s/g, '');
    if (st && !/^\d+$/.test(st)) { bad.push(no + '행: 부번이 숫자가 아닙니다'); continue; }
    var sub = +(st || mm[3] || 0);
    var isSan = !!mm[1] || / 산$/.test(base) || (san >= 0 && /^(산|y|2)$/i.test(String(row[san]).trim()));
    base = base.replace(/ 산$/, '');
    var addr = base + ' ' + (isSan ? '산 ' : '') + mm[2] + (sub ? '-' + sub : '');
    if (!byKey[addr]) { byKey[addr] = { addr: addr, place: base.split(' ').pop(), main: +mm[2], sub: sub, san: isSan, rows: [] }; list.push(byKey[addr]); }
    if (byKey[addr].rows.length) { dup.push(no + '행 = ' + byKey[addr].rows[0] + '행 (' + addr + ')'); }
    byKey[addr].rows.push(no);
  }
  xlSave();
  $('xl_cols').open = false;
  var run = xlRun, geo = new kakao.maps.services.Geocoder(), n = 0, ok = 0, bounds = new kakao.maps.LatLngBounds();
  function done() {
    xlSave();
    gcSave();
    drawJ();
    $('xl_msg').innerHTML = '완료: 데이터 ' + total + '행 → 서로 다른 지번 ' + list.length + '곳 중 ' + ok + '곳 표시' + (dup.length ? '<details><summary>같은 지번이라 합친 행 ' + dup.length + '건</summary>' + dup.map(esc).join('<br>') + '</details>' : '');
    xlSummary();
    if (bad.length) { $('xl_fail').innerHTML = '<b>표시 못 함 ' + bad.length + '건</b><br>' + bad.map(esc).join('<br>'); }
    if (ok) {
      pos.forEach(function (ll) { bounds.extend(ll); });
      map.setBounds(bounds, 70, 70, 70, 70);
    }
  }
  function next() {
    if (run !== xlRun) { return; }
    if (n >= list.length) { done(); return; }
    var it = list[n++];
    $('xl_msg').textContent = '주소 찾는 중 ' + n + ' / ' + list.length;
    function show(c) { ok++; it.ll = c.ll; it.key = c.key; it.stale = c.stale; xlItems.push(it); bounds.extend(c.ll); if (ok % 20 === 0) { gcSave(); drawJ(); } }
    if (xlCache[it.addr]) { show(xlCache[it.addr]); setTimeout(next, 0); return; }
    geo.addressSearch(it.addr, function (res, status) {
      if (run !== xlRun) { return; }
      var hit = null;
      if (status === kakao.maps.services.Status.OK) {
        res.forEach(function (d) {
          var j = d.address;
          if (!hit && j && +j.main_address_no === it.main && +(j.sub_address_no || 0) === it.sub && (j.mountain_yn === 'Y') === it.san && j.address_name.indexOf(it.place) >= 0) { hit = d; }
        });
      }
      if (hit) { show(xlCache[it.addr] = { ll: new kakao.maps.LatLng(+hit.y, +hit.x), key: jkey(hit.address) }); }
      else { bad.push(it.rows.join(',') + '행: ' + it.addr + (status === kakao.maps.services.Status.ERROR ? ' (조회 오류)' : ' (일치하는 지번 없음)')); }
      setTimeout(next, 60);
    });
  }
  next();
}
var FD_COL = ['#e53935', '#00897b', '#fb8c00', '#1e88e5', '#6d4c41'], fdOff = {};
function fdInit() {
  var box = document.createElement('div');
  box.style.cssText = 'margin-top:8px;border-top:1px solid #ccc;padding-top:6px';
  box.innerHTML = '<b>사진 폴더</b>' + D.roots.map(function (r, n) {
    return '<label style="display:block"><input type="checkbox" data-f="' + n + '" checked> ' + (D.roots.length > 1 ? '<span style="color:' + FD_COL[n % FD_COL.length] + '">&#9679;</span> ' : '') + esc(r) + '</label>';
  }).join('') + '<input type="text" id="fd_path" placeholder="추가할 폴더 경로 붙여넣기" style="width:220px"> <button id="fd_add">폴더 추가</button><div id="fd_msg"></div>';
  $('info').appendChild(box);
  box.addEventListener('change', function (e) {
    var n = e.target.getAttribute('data-f');
    if (n === null) { return; }
    fdOff[n] = !e.target.checked; closeDetail(); refreshView(); drawJ(); xlSummary();
  });
  $('fd_add').onclick = function () {
    var btn = this;
    btn.disabled = true;
    $('fd_msg').textContent = '확인 중...';
    fetch('/addfolder', { method: 'POST', body: JSON.stringify({ token: D.token, path: $('fd_path').value }) })
      .then(function (r) { return r.json(); })
      .then(function (res) {
        if (!res.ok) { btn.disabled = false; $('fd_msg').textContent = res.msg; return; }
        $('fd_msg').textContent = '사진을 읽는 중입니다. 끝나면 자동으로 새로고침됩니다. (PowerShell 창에서 진행 확인)';
        (function wait() {
          setTimeout(function () {
            fetch('/', { cache: 'no-store' }).then(function (r) { return r.text(); })
              .then(function (t) { if (t.indexOf(D.token) < 0) { location.reload(); } else { wait(); } })
              .catch(wait);
          }, 1500);
        })();
      })
      .catch(function () { btn.disabled = false; $('fd_msg').textContent = '실패: PowerShell 창이 닫혔는지 확인하세요.'; });
  };
}
function shape(el, fi, kind) {
  var c = FD_COL[fi % FD_COL.length];
  el.style.background = kind === 'ap' ? '#fff' : (kind === 'nn' ? 'radial-gradient(circle,#fff 0 3px,' + c + ' 4px)' : c);
  if (kind === 'ap') { el.style.border = '4px solid ' + c; el.style.color = '#000'; el.style.textShadow = 'none'; }
  if (kind === 'nm') { el.style.borderRadius = '3px'; }
  if (kind === 'nn' && el.textContent) { el.style.background = c; }
}
function uiInit() {
  var bar = document.createElement('div');
  bar.id = 'ui_bar';
  bar.innerHTML = '<a href="#" id="ui_fold" style="float:right">접기</a><label><input type="checkbox" id="ui_all" checked> <b>전체</b></label><br>핀 <label><input type="checkbox" id="ui_pp" checked> 사진</label> <label><input type="checkbox" id="xl_show" checked> 엑셀</label><br>라벨 <label><input type="checkbox" id="ui_pl" checked> 사진</label> <label><input type="checkbox" id="xl_lab" checked> 엑셀</label>' +
    '<div style="color:#555">색=폴더 · ●GPS · ◉이름에 주소 없음<br>■이름 주소 · ○가까운 지번 · <span style="color:#8e24aa">보라=엑셀</span></div>';
  $('info').insertBefore(bar, $('info').firstChild);
  bar.insertBefore($('xl_mode'), bar.lastChild);
  // 왼쪽 창과 겹치는 오른쪽 위 체크박스는 숨김
  $('ly_ph').parentNode.style.display = 'none'; $('ly_lab').parentNode.style.display = 'none';
  function set(id, v) { var e = $(id); if (e.checked !== v) { e.checked = v; e.dispatchEvent(new Event('change')); } }
  $('ui_pp').onchange = function () { set('ly_ph', this.checked); };
  $('ui_pl').onchange = function () { set('ly_lab', this.checked); };
  $('ly_ph').addEventListener('change', function () { $('ui_pp').checked = this.checked; });
  $('ly_lab').addEventListener('change', function () { $('ui_pl').checked = this.checked; drawJ(); });
  $('xl_show').onchange = function () { refreshView(); drawJ(); };
  $('xl_lab').onchange = drawJ;
  $('ui_all').onchange = function () { var v = this.checked; ['ui_pp', 'ui_pl', 'xl_show', 'xl_lab'].forEach(function (id) { set(id, v); }); };
  $('ui_fold').onclick = function () {
    var fold = this.textContent === '접기', box = $('info');
    box.classList.toggle('fold', fold);
    this.textContent = fold ? '펼치기' : '접기';
    return false;
  };
  // 마우스에 가장 가까운 핀 하나만 크게
  var big = null;
  var last = 0, front = [];
  document.addEventListener('mousemove', function (e) {
    if (e.buttons || Date.now() - last < 80) { return; }
    last = Date.now();
    var best = null, bd = 28;
    if (!e.target.closest('.box, #viewer')) {
      Array.prototype.forEach.call(document.querySelectorAll('.pin, .pj, .xp'), function (el) {
        var r = el.getBoundingClientRect(), d = Math.hypot(r.left + r.width / 2 - e.clientX, r.top + r.height / 2 - e.clientY);
        if (d < bd) { bd = d; best = el; }
      });
    }
    // 커지는 핀의 라벨만 맨 위로 (지도를 다시 그린 뒤에도 다시 맞춤)
    front.forEach(function (w) { w.style.zIndex = w._z; Array.prototype.forEach.call(w.querySelectorAll('.front'), function (f) { f.classList.remove('front'); }); });
    front = [];
    if (best) {
      Array.prototype.forEach.call(document.querySelectorAll('[data-at]'), function (el) {
        if (el.getAttribute('data-at') !== best._at) { return; }
        var w = el.parentNode, mark = el.classList.contains('jb') ? el.firstElementChild : el;
        w._z = w.style.zIndex; w.style.zIndex = 100; mark.classList.add('front'); front.push(w);
      });
    }
    if (best === big) { return; }
    if (big) { big.classList.remove('near'); if (big.parentNode) { big.parentNode.style.zIndex = big._z; } }
    big = best;
    if (big) { big._z = big.parentNode.style.zIndex; big.parentNode.style.zIndex = 50; big.classList.add('near'); }
  });
  viewerInit();
}
// 사진 크게 보기: 새 탭 대신 팝업 (휠 확대·축소, 끌어서 이동)
function viewerInit() {
  var v = document.createElement('div');
  v.id = 'viewer';
  v.innerHTML = '<img draggable="false"><div><button data-z="1.3">＋</button> <button data-z="0.77">－</button> <button data-z="0">원래대로</button> <button data-z="x">✕ 닫기</button></div>';
  document.body.appendChild(v);
  var im = v.querySelector('img'), z = 1, x = 0, y = 0, drag = null;
  function show() { im.style.transform = 'translate(' + x + 'px,' + y + 'px) scale(' + z + ')'; }
  function zoom(f) { if (f) { var n = Math.min(12, Math.max(0.5, z * f)); x *= n / z; y *= n / z; z = n; } else { z = 1; x = y = 0; } show(); }
  function close() { v.style.display = 'none'; }
  $('detail').addEventListener('click', function (e) {
    var t = e.target.closest('img, a');
    var u = t && t.getAttribute(t.tagName === 'IMG' ? 'src' : 'href');
    if (!u || u.indexOf('/p/') < 0) { return; }
    e.preventDefault(); e.stopPropagation();
    im.src = u; v.style.display = 'flex'; zoom(0);
  }, true);
  v.addEventListener('wheel', function (e) { e.preventDefault(); zoom(e.deltaY < 0 ? 1.2 : 0.83); }, { passive: false });
  v.addEventListener('click', function (e) {
    var f = e.target.getAttribute('data-z');
    if (f === 'x' || e.target === v) { close(); } else if (f !== null) { zoom(+f); }
  });
  im.onpointerdown = function (e) { drag = [e.clientX - x, e.clientY - y]; im.setPointerCapture(e.pointerId); };
  im.onpointermove = function (e) { if (drag) { x = e.clientX - drag[0]; y = e.clientY - drag[1]; show(); } };
  im.onpointerup = im.onpointercancel = function () { drag = null; };
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') { close(); } });
}
var jCache = {}, pinOff = {};
function gcSave() {
  var j = {}, x = {};
  Object.keys(jCache).forEach(function (k) { var v = jCache[k]; j[k] = v.getLat ? [v.getLat(), v.getLng()] : v; });
  Object.keys(xlCache).forEach(function (k) { var v = xlCache[k]; x[k] = [v.ll.getLat(), v.ll.getLng(), v.key, v.stale]; });
  fetch('/geocache', { method: 'POST', body: D.token + '\n' + JSON.stringify({ j: j, x: x }) }).catch(function () { });
}
function jkey(a) {
  var t = a.address_name.split(' ').filter(function (x) { return x !== '산'; });
  t.pop();
  return t.slice(-2).join(' ') + '|' + a.mountain_yn + '|' + (+a.main_address_no) + '-' + (+(a.sub_address_no || 0));
}
// GPS 사진은 좌표의 지번으로, 이름 주소 사진은 같은 위치인지로 비교
function xlSame(it) {
  var out = [];
  D.photos.forEach(function (p, i) { if (!fdOff[D.pf[i]] && (p.g ? (p.g === 1 && xlDist(it.ll, pos[i]) < 1) : p.key === it.key)) { out.push(i); } });
  return out;
}
function xlSummary() {
  if (!xlItems.length) { return; }
  var none = xlItems.filter(function (it) { return !xlSame(it).length; });
  $('xl_sum').innerHTML = '사진 있는 지번 ' + (xlItems.length - none.length) + '곳' + (none.length ? '<details><summary>사진 없는 지번 ' + none.length + '곳</summary>' + none.map(function (it) { return esc(it.rows.join(',') + '행: ' + it.addr); }).join('<br>') + '</details>' : '');
}
function photoInfo(i) {
  var p = D.photos[i];
  if (p.g) { return ''; }
  if (!p.ja) { return '좌표의 지번: ' + (p.ja === '' ? '찾지 못함' : '조회 중') + '<br>'; }
  var m = xlItems.filter(function (it) { return it.key === p.key; })[0];
  return '<b>좌표의 지번: ' + esc(p.ja) + '</b><br>' + (xlItems.length ? (m ? '엑셀 ' + m.rows.join(', ') + '행과 같은 지번' : '엑셀에 없는 지번') + '<br>' : '');
}
function revStart() {
  var geo = new kakao.maps.services.Geocoder(), list = D.photos.filter(function (p) { return !p.g; }), n = 0, fail = 0, nopin = 0, cache = jCache;
  function next() {
    if (n >= list.length) {
      $('rv_msg').textContent = list.length ? '사진 좌표 → 지번: ' + (list.length - fail) + '장 확인' + (fail ? ', ' + fail + '장 실패' : '') + (nopin ? ', ' + nopin + '장은 지번 위치를 못 찾음' : '') : '';
      gcSave(); refreshView(); drawJ(); xlSummary(); return;
    }
    var p = list[n++], k = p.la.toFixed(6) + ',' + p.lo.toFixed(6);
    $('rv_msg').textContent = '사진 지번 찾는 중 ' + n + ' / ' + list.length;
    function set(a) {
      p.ja = a ? a.address_name : '';
      if (a) { p.key = jkey(a); var t = a.address_name.split(' '); p.j = t.slice(t[t.length - 2] === '산' ? -3 : -2).join(' '); } else { fail++; }
      if (n % 20 === 0) { gcSave(); refreshView(); drawJ(); }
    }
    function place() {
      if (!p.key) { setTimeout(next, 60); return; }
      if (cache[p.key]) { p.jll = cache[p.key]; setTimeout(next, 0); return; }
      geo.addressSearch(p.ja, function (res, status) {
        if (status === kakao.maps.services.Status.OK) {
          res.forEach(function (d) { if (!p.jll && d.address && jkey(d.address) === p.key) { p.jll = cache[p.key] = new kakao.maps.LatLng(+d.y, +d.x); } });
        }
        if (!p.jll) { nopin++; }
        setTimeout(next, 60);
      });
    }
    if (cache[k]) { set(cache[k]); place(); return; }
    geo.coord2Address(p.lo, p.la, function (res, status) {
      var a = status === kakao.maps.services.Status.OK && res[0] ? res[0].address : null;
      if (a) { cache[k] = a; }
      set(a);
      place();
    });
  }
  next();
}
function xlDist(p, q) {
  var r = Math.PI / 180, x = (q.getLng() - p.getLng()) * r * Math.cos((p.getLat() + q.getLat()) * r / 2), y = (q.getLat() - p.getLat()) * r;
  return Math.sqrt(x * x + y * y) * 6371000;
}
// 지번 위치 핀: 사진만 / 엑셀만 / 겹침, 그리고 촬영 좌표에서 지번 위치까지 점선
function setMode(j) { jmode = j; closeDetail(); $('xl_info').innerHTML = ''; refreshView(); drawJ(); }
function drawJ() {
  if (!map) { return; }
  xlOvs = []; newJ = {};
  var showP = jmode && showPhotos, showX = $('xl_show').checked, near = map.getLevel() <= 4, far = map.getLevel() >= 5, used = {};
  var b = padded(), proj = map.getProjection(), taken = {};
  // 겹침 검색용 색인: 매번 모든 사진을 훑지 않도록 한 번만 만듦
  var byKey = {}, named = [];
  D.photos.forEach(function (p, i) {
    if (fdOff[D.pf[i]]) { return; }
    if (p.g === 1) { named.push(i); } else if (!p.g && p.key) { (byKey[p.key] = byKey[p.key] || []).push(i); }
  });
  function rel(ll) { var a = proj.containerPointFromCoords(ll), z = proj.containerPointFromCoords(pos[0]); return { x: a.x - z.x, y: a.y - z.y }; }
  function padded() {
    var m = map.getBounds(), sw = m.getSouthWest(), ne = m.getNorthEast(), dl = (ne.getLat() - sw.getLat()) * 0.3, dg = (ne.getLng() - sw.getLng()) * 0.3;
    return new kakao.maps.LatLngBounds(new kakao.maps.LatLng(sw.getLat() - dl, sw.getLng() - dg), new kakao.maps.LatLng(ne.getLat() + dl, ne.getLng() + dg));
  }
  function add(sig, create) { xlOvs.push(place(poolJ, newJ, xlRun + '|' + sig, create)); }
  function done() { drop(poolJ); poolJ = newJ; }
  function mark(ll, cls, title, ids, it, fi, n, ov) {
    var el = document.createElement('div');
    el.className = cls; el.title = title; el._at = ll.toString();
    el._ids = cls === 'xp' ? [] : ids; el._addr = it ? it.addr : null; applySel(el);
    if (cls === 'pj') { if (ids.length > 1) { el.textContent = ids.length; } shape(el, fi, ids.every(function (i) { return !D.photos[i].r; }) ? 'nn' : ''); }
    if (cls === 'xp') { el.innerHTML = '<i></i>'; }
    el.addEventListener('click', function (e) { e.stopPropagation(); jInfo(ll, title, ids, it); });
    var sig = [cls, el.style.cssText, el.textContent, title, ids.join(), it ? it.addr : '', ll.toString(), n, ov].join('|');
    add(sig, function () { var c = new kakao.maps.CustomOverlay({ position: ll, content: el, xAnchor: ov ? -0.05 : 0.5 - (n || 0) * 0.8, yAnchor: ov ? 0.2 : (cls === 'xp' ? 1 : 0.5), zIndex: ov ? 10 : cls === 'ov' ? 8 : (cls === 'xp' ? 7 : 6), clickable: true }); c._el = el; return c; });
    applySel(xlOvs[xlOvs.length - 1]._el);
  }
  if (showX) {
    xlItems.forEach(function (it) {
      var ids = (byKey[it.key] || []).concat(named.filter(function (i) { return xlDist(it.ll, pos[i]) < 1; }));
      var both = jmode && showPhotos && ids.length > 0;
      if (both) { used[it.key] = true; }
      if (!b.contain(it.ll)) { return; }
      if (far) {
        var q = rel(it.ll), cell = Math.floor(q.x / 22) + ',' + Math.floor(q.y / 22);
        if (taken[cell]) { return; }
        taken[cell] = true;
      }
      mark(it.ll, 'xp', it.addr, ids, it);
      if (both) { var g1 = ids.filter(function (i) { return !D.photos[i].g; }); if (g1.length) { mark(it.ll, 'pj', it.addr, g1, it, D.pf[g1[0]], 0, true); } }
      if ($('xl_lab').checked && near) {
        var t = it.place + ' ' + (it.san ? '산 ' : '') + it.main + (it.sub ? '-' + it.sub : '') + (ids.length ? (jmode ? ' · 겹침 ' : ' · 같은 지번 사진 ') + ids.length + '장' : '');
        add('<div data-at="' + it.ll.toString() + '" class="xlab' + (both ? ' both' : '') + '">' + esc(t) + '</div>' + it.ll.toString(), function () { return new kakao.maps.CustomOverlay({ position: it.ll, content: '<div data-at="' + it.ll.toString() + '" class="xlab' + (both ? ' both' : '') + '">' + esc(t) + '</div>', xAnchor: 0.5, yAnchor: 0, zIndex: 9 }); });
      }
    });
  }
  if (!showP) { done(); return; }
  var groups = {};
  D.photos.forEach(function (p, i) {
    if (!p.jll || fdOff[D.pf[i]]) { return; }
    var gk = p.key + '#' + D.pf[i];
    (groups[gk] = groups[gk] || []).push(i);
  });
  var nth = {};
  if (far) {
    var cl = {};
    Object.keys(groups).forEach(function (k) {
      var ids = groups[k], p = D.photos[ids[0]];
      if (used[p.key] || !b.contain(p.jll)) { return; }
      var q = rel(p.jll), ck = D.pf[ids[0]] + ':' + Math.floor(q.x / 40) + ',' + Math.floor(q.y / 40);
      if (!cl[ck]) { cl[ck] = { ll: p.jll, fi: D.pf[ids[0]], ids: [] }; }
      cl[ck].ids = cl[ck].ids.concat(ids);
    });
    Object.keys(cl).forEach(function (k) { var c = cl[k]; mark(c.ll, 'pj', '사진 ' + c.ids.length + '장', c.ids, null, c.fi, 0); });
    done(); return;
  }
  Object.keys(groups).forEach(function (k) {
    var p = D.photos[groups[k][0]], fi = D.pf[groups[k][0]];
    if (used[p.key]) { groups[k].forEach(function (i) { pinOff[i] = 0; }); return; }
    var n = nth[p.key] || 0; nth[p.key] = n + 1;
    groups[k].forEach(function (i) { pinOff[i] = n * 0.8 * 14; });
    if (!b.contain(p.jll)) { return; }
    mark(p.jll, 'pj', p.ja, groups[k], null, fi, n);
    if (showLabels && near) {
      add('<div data-at="' + p.jll.toString() + '" class="xlab" style="margin-top:12px;background:#e3f2fd;border-color:#1565c0;color:#0d47a1">' + esc(p.j) + (groups[k].length > 1 ? ' (' + groups[k].length + ')' : '') + '</div>' + p.jll.toString(), function () { return new kakao.maps.CustomOverlay({ position: p.jll, content: '<div data-at="' + p.jll.toString() + '" class="xlab" style="margin-top:12px;background:#e3f2fd;border-color:#1565c0;color:#0d47a1">' + esc(p.j) + (groups[k].length > 1 ? ' (' + groups[k].length + ')' : '') + '</div>', xAnchor: 0.5, yAnchor: 0, zIndex: 9 }); });
    }
  });
  done();
}
function jInfo(ll, title, ids, it) {
  var d = Math.min.apply(null, pos.map(function (q) { return xlDist(ll, q); }));
  var head = '<div class="pop" style="border-bottom:1px solid #ccc;padding-bottom:6px;margin-bottom:6px"><b>' + esc(title) + '</b>' +
    (it ? '엑셀 ' + it.rows.join(', ') + '행' : '엑셀 핀과 겹치지 않는 사진 지번') +
    '<br>가장 가까운 촬영 좌표까지 약 ' + Math.round(d) + 'm<br>이 지번의 사진 ' + ids.length + '장</div>';
  var box = $('detail');
  curList = ids.slice().sort(byTime);
  if (curList.length === 1) { showDetail(curList[0], false); }
  else if (curList.length) { showList(); selectPhoto(curList[0]); }
  else { box.innerHTML = '<div class="pop"><a href="#" onclick="return closeDetail();" style="float:right">✕ 닫기</a></div>'; box.style.display = 'block'; clearSel(); }
  if (it) { selAddr = it.addr; markSel(); }
  box.insertAdjacentHTML('afterbegin', head.replace(/<\/div>$/, (it && it.stale ? '<br><b style="color:#e65100">현재 조회 안 됨 (예전 위치). 지적편집도로 확인하세요.</b>' : '') +
    '<br><button type="button" id="rq_btn">이 지번 다시 조회</button> <span id="rq_msg"></span></div>'));
  $('rq_btn').onclick = function () { this.disabled = true; $('rq_msg').textContent = '조회 중...'; requery(ll, title, ids, it); };
}
// 캐시를 건너뛰고 이 지번만 다시 조회. 새 결과가 없으면 예전 위치를 남기고 표시
function requery(ll, title, ids, it) {
  var geo = new kakao.maps.services.Geocoder(), S = kakao.maps.services.Status, lost = 0, error = 0;
  var list = ids.map(function (i) { return D.photos[i]; }).filter(function (p) { return !p.g; }), n = 0;
  function find(addr, ok, cb) {
    geo.addressSearch(addr, function (res, status) {
      var hit = null;
      if (status === S.OK) { res.forEach(function (d) { if (!hit && d.address && ok(d.address)) { hit = d; } }); }
      if (status === S.ERROR) { error++; }
      cb(hit, status !== S.ERROR);
    });
  }
  function photo() {
    if (n >= list.length) { finish(); return; }
    var p = list[n++];
    geo.coord2Address(p.lo, p.la, function (res, status) {
      var a = status === S.OK && res[0] ? res[0].address : null;
      if (!a) { if (status === S.ERROR) { error++; } else { lost++; } setTimeout(photo, 60); return; }
      var key = jkey(a);
      find(a.address_name, function (d) { return jkey(d) === key; }, function (hit, answered) {
        if (hit) {
          jCache[p.la.toFixed(6) + ',' + p.lo.toFixed(6)] = a;
          p.ja = a.address_name; p.key = key;
          var t = a.address_name.split(' '); p.j = t.slice(t[t.length - 2] === '산' ? -3 : -2).join(' ');
          p.jll = jCache[key] = new kakao.maps.LatLng(+hit.y, +hit.x);
        } else if (answered) { lost++; }
        setTimeout(photo, 60);
      });
    });
  }
  function finish() {
    xlSave(); gcSave(); refreshView(); drawJ(); xlSummary();
    var now = it ? it.ll : (list.length && list[0].jll) || ll;
    jInfo(now, it || !list.length ? title : list[0].ja, it ? xlSame(it) : ids, it);
    $('rq_msg').textContent = error ? '조회 실패가 있습니다. 잠시 후 다시 눌러 주세요.' : (lost ? '일부는 조회되지 않아 예전 값을 남겼습니다.' : '새로 확인했습니다.');
  }
  if (!it) { photo(); return; }
  var want = it.san ? 'Y' : 'N';
  find(it.addr, function (j) {
    return +j.main_address_no === it.main && +(j.sub_address_no || 0) === it.sub && j.mountain_yn === want && j.address_name.indexOf(it.place) >= 0;
  }, function (hit, answered) {
    if (hit) { it.ll = new kakao.maps.LatLng(+hit.y, +hit.x); it.key = jkey(hit.address); it.stale = false; }
    else if (answered) { it.stale = true; }
    xlCache[it.addr] = { ll: it.ll, key: it.key, stale: it.stale };
    photo();
  });
}
</script>
</body>
</html>
'@

# ---------------- 사진 위치 지도 (카카오 지도 JavaScript SDK, JavaScript 키 필요) ----------------
function JsStr([string]$s) {
    $s = $s.Replace('\', '\\').Replace('"', '\"').Replace('<', '\u003c').Replace("`r", '').Replace("`n", ' ').Replace("`t", ' ')
    return ('"' + $s + '"')
}

function Load-Cache {
    if (Test-Path -LiteralPath $cacheFile) {
        foreach ($line in [IO.File]::ReadAllLines($cacheFile, $utf8)) {
            $kv = $line -split "`t", 2
            if ($kv.Count -eq 2 -and $kv[1]) { $script:cache[$kv[0]] = $kv[1] }
        }
    }
}

# ---- 카카오 지도(JavaScript SDK)용 JavaScript 키 ----
# 지도는 주소 조회용 REST API 키와 다른 "JavaScript 키"를 씁니다. 지도 서버 주소는 http://localhost:8765 로 고정입니다.
$script:jsKey = ''
$mapPort = 8765

function Ensure-JsKey {
    try { return [string](Invoke-RestMethod -Uri "$ProxyUrl/mapkey" -Method Get).jsKey }
    catch {
        $code = Get-StatusCode $_
        Write-Host ('  ' + (Get-ApiHint $code (Get-ErrorBody $_))) -ForegroundColor Yellow
        return ''
    }
}

# 같은 주소 사진을 촬영 시각 순으로 (1), (2)... 다시 매기는 계획 (메뉴 1의 번호 규칙과 같음)
# $exclude: 계획에서 뺄 파일 경로, $extra: 이 주소 모음에 추가로 넣을 파일(FileInfo)
function Get-GroupPlan([string]$dir, [string]$addr, [string]$exclude, $extra) {
    $cand = New-Object System.Collections.Generic.List[object]
    if ($extra) { $cand.Add($extra) }
    foreach ($f in @(Get-ChildItem -LiteralPath $dir -File)) {
        if ($f.FullName -eq $exclude -or $f.Name -like '__tmp_*') { continue }
        if ($f.BaseName -match $namePattern -and $matches['addr'] -eq $addr) { $cand.Add($f) }
    }
    $recs = New-Object System.Collections.Generic.List[object]
    foreach ($f in $cand) {
        $inf = Get-PhotoInfo $f
        $coord = ''
        if ($script:withCoord) {
            if ($null -ne $inf.Lat) { $coord = ' ' + ([double]$inf.Lat).ToString('F6', $inv) + ', ' + ([double]$inf.Lon).ToString('F6', $inv) }
            elseif ($f.BaseName -match '( -?\d+\.\d+, -?\d+\.\d+)$') { $coord = $matches[1] }
        }
        $recs.Add([pscustomobject]@{ File = $f; Taken = $inf.Taken; Name = $f.Name; Coord = $coord })
    }
    $sorted = @($recs | Sort-Object -Property @{ Expression = 'Taken'; Descending = $NewestFirst }, @{ Expression = 'Name'; Descending = $NewestFirst })
    $out = New-Object System.Collections.Generic.List[object]
    for ($k = 0; $k -lt $sorted.Count; $k++) {
        $r = $sorted[$k]
        $nn = '{0} ({1}){2}{3}' -f $addr, ($k + 1), $r.Coord, $r.File.Extension
        $out.Add([pscustomobject]@{ From = $r.File.FullName; To = (Join-Path $r.File.DirectoryName $nn); Name = $nn; Addr = $addr })
    }
    return $out.ToArray()
}

function Send-Bytes($ctx, [byte[]]$bytes, [string]$type) {
    $ctx.Response.ContentType = $type
    $ctx.Response.ContentLength64 = $bytes.Length
    $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $ctx.Response.OutputStream.Close()
}

function Get-ItemJson([string]$name, [string]$lat, [string]$lon, [string]$when, [string]$addr, [string]$jibun, [int]$idx, [int]$named = 0, [int]$geo = 0, [int]$cand = 1, [string]$used = '') {
    return ('{"n":' + (JsStr $name) + ',"la":' + $lat + ',"lo":' + $lon + ',"t":' + (JsStr $when) + ',"a":' + (JsStr $addr) + ',"j":' + (JsStr $jibun) + ',"r":' + $named + ',"g":' + $geo + ',"k":' + $cand + ',"ua":' + (JsStr $used) + ',"u":"/p/' + $idx + '"}')
}

function Build-MapHtml([string]$root, [int]$skipped, [string]$token, $items) {
    $json = '{"roots":[' + (@($script:roots | ForEach-Object { JsStr $_ }) -join ',') + '],"pf":[' + ($script:pf -join ',') + '],"folder":' + (JsStr $root) + ',"skipped":' + $skipped + ',"token":' + (JsStr $token) + ',"jskey":' + (JsStr $script:jsKey) + ',"unplaced":' + $script:unplacedJson + ',"photos":[' + ($items.ToArray() -join ',') + ']}'
    return $utf8.GetBytes($mapTemplate.Replace('__DATA__', $json))
}

function Invoke-Map([string]$root) {
    $script:roots = New-Object System.Collections.Generic.List[string]
    $script:roots.Add($root)
    $script:reopened = $false
    do {
        $script:reload = $false
        Invoke-MapOnce $root
        $script:reopened = $true
    } while ($script:reload)
}

function Invoke-MapOnce([string]$root) {
    $script:jsKey = Ensure-JsKey
    if (-not $script:jsKey) { Write-Host 'JavaScript 키가 없어 지도를 열지 않습니다.' -ForegroundColor Red; return }
    $folderOf = @{}
    $files = @(for ($r = 0; $r -lt $script:roots.Count; $r++) {
        foreach ($x in @(Get-ChildItem -LiteralPath $script:roots[$r] -File -Recurse | Where-Object { $_.Extension -match $imgExt -and $_.Name -notlike '__tmp_*' })) {
            if (-not $folderOf.ContainsKey($x.FullName)) { $folderOf[$x.FullName] = $r; $x }
        }
    })
    $script:pf = New-Object System.Collections.Generic.List[int]
    if ($files.Count -eq 0) { throw '이 폴더(하위 폴더 포함)에 JPG/PNG 사진이 없습니다.' }
    Write-Host ''
    Write-Host "사진 $($files.Count)장 읽는 중... (하위 폴더 포함)" -ForegroundColor Cyan

    # ---- 1단계: 사진마다 위치를 알아낼 방법 정하기 (GPS가 있으면 GPS, 없으면 파일 이름의 주소) ----
    $plan = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($f in $files) {
        $i++
        if ($i % 20 -eq 0 -or $i -eq $files.Count) { Write-Progress -Activity '사진 읽는 중' -Status "$i / $($files.Count)" -PercentComplete ([int](100 * $i / $files.Count)) }
        $ik = '{0}|{1}|{2}' -f $f.FullName, $f.Length, $f.LastWriteTimeUtc.Ticks
        if (-not $script:infoCache.ContainsKey($ik)) { $script:infoCache[$ik] = Get-PhotoInfo $f }
        $info = $script:infoCache[$ik]
        $na = Get-NameAddress $f.BaseName
        $src = 'none'
        if ($info.Status -eq 'GPS있음') { $src = 'gps' } elseif ($na) { $src = 'name' }
        $plan.Add([pscustomobject]@{ File = $f; Info = $info; NameAddr = $na; Src = $src })
    }
    Write-Progress -Activity '사진 읽는 중' -Completed

    # ---- 2단계: 파일 이름의 주소 -> 좌표 (캐시에 없는 주소만 카카오에 물음. 같은 주소는 한 번만) ----
    Load-Cache
    Load-GeoCache
    Load-NearCache
    $script:apiKey = Load-Key
    $needGeo = @($plan | Where-Object { $_.Src -eq 'name' } |
        ForEach-Object { ($_.NameAddr -replace '\s+', ' ').Trim() } |
        Where-Object { -not $script:gcache.ContainsKey($_) -and -not $script:ncache.ContainsKey($_) -and -not $script:gfail.ContainsKey($_) } | Sort-Object -Unique)
    if ($needGeo.Count -gt 0) {
        Write-Host ''
        Write-Host "[주소 -> 위치] 파일 이름의 주소 중 새로 조회할 곳 $($needGeo.Count)곳 (창을 닫지 마세요. 멈춰도 다시 실행하면 이어서 합니다)" -ForegroundColor Cyan
        if (Ensure-ApiKey) {
            $j = 0; $geoStopped = $false
            foreach ($a in $needGeo) {
                $j++
                if ($j % 10 -eq 0 -or $j -eq $needGeo.Count) { Write-Progress -Activity '주소 -> 위치 조회 중' -Status "$j / $($needGeo.Count)  $a" -PercentComplete ([int](100 * $j / $needGeo.Count)) }
                try { [void](Get-Coord $a) }
                catch { Write-Host "  주소 조회를 중단합니다: $($_.Exception.Message)" -ForegroundColor Yellow; $geoStopped = $true; break }
            }
            Write-Progress -Activity '주소 -> 위치 조회 중' -Completed
            if (-not $geoStopped) {
                $needNear = @($needGeo | Where-Object { $script:gfail.ContainsKey($_) -and -not $script:gcache.ContainsKey($_) })
                if ($needNear.Count -gt 0) {
                    Write-Host ''
                    Write-Host "[가까운 지번 찾기] 같은 지번을 못 찾은 주소 $($needNear.Count)곳 -> 부번·본번을 조금씩 바꿔 가까운 지번을 찾습니다 (지번 말소 등)" -ForegroundColor Cyan
                    $j = 0
                    foreach ($a in $needNear) {
                        $j++
                        if ($j % 5 -eq 0 -or $j -eq $needNear.Count) { Write-Progress -Activity '가까운 지번 찾는 중' -Status "$j / $($needNear.Count)  $a" -PercentComplete ([int](100 * $j / $needNear.Count)) }
                        try { [void](Get-NearCoord $a) }
                        catch { Write-Host "  가까운 지번 찾기를 중단합니다: $($_.Exception.Message)" -ForegroundColor Yellow; break }
                    }
                    Write-Progress -Activity '가까운 지번 찾는 중' -Completed
                    $nFound = @($needNear | Where-Object { $script:ncache.ContainsKey($_) }).Count
                    Write-Host "  가까운 지번으로 찾음 $($nFound)곳 / 그래도 못 찾음 $($needNear.Count - $nFound)곳" -ForegroundColor Yellow
                }
            }
        } else {
            Write-Host '  API 키 문제로 이름이 주소인 사진은 지도에 표시하지 못합니다. (위 메시지를 확인하세요)' -ForegroundColor Yellow
        }
    }

    # ---- 3단계: 지도에 올릴 목록 만들기 ----
    $items = New-Object System.Collections.Generic.List[string]
    $paths = New-Object System.Collections.Generic.List[string]
    $meta  = New-Object System.Collections.Generic.List[object]
    $rows  = New-Object System.Collections.Generic.List[object]
    $unplaced = New-Object System.Collections.Generic.List[string]
    $skipped = 0; $unnamed = 0; $nGps = 0; $nGeo = 0; $nAmb = 0; $nNear = 0
    $unplJson = New-Object System.Collections.Generic.List[string]
    # GPS 사진 중 이름에 주소가 없는 것은 지번 표시용으로 주소를 조회(저장된 API 키가 있을 때만)
    $needRev = @($plan | Where-Object { $_.Src -eq 'gps' -and -not $_.NameAddr }).Count
    $lookup = [bool]$script:apiKey
    if ($needRev -gt 0 -and -not $lookup) { Write-Host '(저장된 API 키가 없어, 이름에 주소가 없는 GPS 사진은 지번이 비어 보일 수 있습니다)' -ForegroundColor DarkGray }
    foreach ($p in $plan) {
        $f = $p.File; $info = $p.Info
        $lat = ''; $lon = ''; $addr = ''; $named = 0; $geo = 0; $cand = 1; $why = ''; $used = ''
        if ($p.Src -eq 'gps') {
            $lat = ([double]$info.Lat).ToString('F6', $inv)
            $lon = ([double]$info.Lon).ToString('F6', $inv)
            if ($p.NameAddr) { $addr = $p.NameAddr; $named = 1 }
            else {
                $unnamed++
                $ck = ('{0:F6},{1:F6}' -f $info.Lat, $info.Lon)
                if ($script:cache.ContainsKey($ck)) { $addr = $script:cache[$ck] }
                elseif ($lookup -and -not $script:revFail.ContainsKey($ck)) {
                    try { $a2 = Get-Address $info.Lat $info.Lon; if ($a2) { $addr = $a2 } else { $script:revFail[$ck] = $true } }
                    catch { $lookup = $false; Write-Host "  주소 조회를 중단합니다(일부 지번 표시가 빠집니다): $($_.Exception.Message)" -ForegroundColor Yellow }
                }
            }
        } elseif ($p.Src -eq 'name') {
            $nk = ($p.NameAddr -replace '\s+', ' ').Trim()
            if ($script:gcache.ContainsKey($nk)) {
                $c = $script:gcache[$nk]
                $lat = $c.Lat; $lon = $c.Lon; $addr = $p.NameAddr; $named = 1; $geo = 1; $cand = $c.N
            }
            elseif ($script:ncache.ContainsKey($nk)) {
                $c = $script:ncache[$nk]
                $lat = $c.Lat; $lon = $c.Lon; $addr = $p.NameAddr; $named = 1; $geo = 2; $cand = 1; $used = $c.Used
            }
            elseif ($script:gfail.ContainsKey($nk)) { $why = $script:gfail[$nk] + ' / 가까운 지번(부번·본번 ±5)도 찾지 못함' }
            else { $why = '주소를 조회하지 못함 (API 키·사용량 확인 후 다시 실행)' }
        } else {
            $why = 'GPS가 없고 파일 이름에서 주소(지번)도 못 찾음'
        }
        if (-not $lat) {
            $skipped++
            if ($unplJson.Count -lt 1000) { $unplJson.Add('{"n":' + (JsStr $f.Name) + ',"w":' + (JsStr $why) + '}') }
            $unplaced.Add("$($f.Name)  -  $why")
            $rows.Add([pscustomobject]@{ '파일' = $f.Name; '폴더' = $f.DirectoryName; '주소' = $p.NameAddr; '위도' = ''; '경도' = ''; '위치출처' = '표시 못 함'; '비고' = $why })
            continue
        }
        $idx = $paths.Count
        $paths.Add($f.FullName)
        $script:pf.Add($folderOf[$f.FullName])
        $jibun = ''
        if ($addr -match '((?:산\s*)?\d+(?:-\d+)?)$') { $jibun = $matches[1] }
        $when = ([datetime]$info.Taken).ToString('yyyy-MM-dd HH:mm', $inv)
        $meta.Add([pscustomobject]@{ Lat = $lat; Lon = $lon; When = $when; Geo = $geo; Cand = $cand; Used = $used })
        $items.Add((Get-ItemJson $f.Name $lat $lon $when $addr $jibun $idx $named $geo $cand $used))
        $note = ''
        if ($geo -eq 2) { $nNear++; $note = "같은 지번을 못 찾아 가까운 지번 $used 위치로 표시(근사)" }
        elseif ($geo) { $nGeo++; if ($cand -gt 1) { $nAmb++; $note = "같은 주소 후보 $cand 곳 중 첫 번째" } } else { $nGps++ }
        $rows.Add([pscustomobject]@{ '파일' = $f.Name; '폴더' = $f.DirectoryName; '주소' = $addr; '위도' = $lat; '경도' = $lon; '위치출처' = $(if ($geo -eq 2) { '가까운 지번(근사)' } elseif ($geo) { '이름의 주소' } else { 'GPS' }); '비고' = $note })
    }

    $script:unplacedJson = '[' + ($unplJson -join ',') + ']'
    Write-Host ''
    Write-Host "[위치 확인] 사진 $($files.Count)장 중 지도에 표시 $($items.Count)장 (GPS $($nGps)장 / 이름의 주소 $($nGeo)장 / 가까운 지번 $($nNear)장), 표시 못 함 $($skipped)장" -ForegroundColor Cyan
    if ($nNear -gt 0) { Write-Host "  가까운 지번 위치로 표시한 사진 $($nNear)장은 주황색 점입니다 (지번 말소 등으로 같은 지번이 없어 근사 위치로 표시, 지도 왼쪽 위 상자에서 모아 보기)" -ForegroundColor Yellow }
    if ($nAmb -gt 0) { Write-Host "  같은 주소 후보가 여러 곳인 사진 $($nAmb)장 (첫 결과를 썼으니 지도에서 확인하세요)" -ForegroundColor Yellow }
    if ($unplaced.Count -gt 0) {
        Write-Host '  표시 못 한 사진 (파일명 - 이유):' -ForegroundColor Yellow
        $unplaced | Select-Object -First 10 | ForEach-Object { Write-Host "    $_" }
        if ($unplaced.Count -gt 10) { Write-Host "    ... 외 $($unplaced.Count - 10)장" }
    }
    if ($rows.Count -gt 0) {
        $csvPath = Join-Path $root '사진위치목록.csv'
        try {
            $rows | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
            Write-Host "  전체 목록(파일·주소·좌표): $csvPath"
        } catch { Write-Host '  (사진위치목록.csv 를 저장하지 못했습니다. 엑셀에서 열어 둔 파일이면 닫고 다시 실행하세요)' -ForegroundColor DarkGray }
    }
    if ($items.Count -eq 0) {
        Write-Host ''
        Write-Host '지도에 올릴 사진이 없습니다. GPS가 있는 사진이거나, 파일 이름에 주소(예: ○○리 123-4)가 있어야 합니다.' -ForegroundColor Yellow
        Write-Host '(GPS는 카톡/메신저로 옮기면 지워집니다. USB로 복사한 원본을 쓰세요)' -ForegroundColor Yellow
        return
    }
    $token = [guid]::NewGuid().ToString('N')
    $htmlBytes = Build-MapHtml $root $skipped $token $items
    $manualLog = ''

    # 내 PC 안에서만 열리는 작은 웹 서버 (카카오 지도는 [JavaScript SDK 도메인]에 등록된 주소 http://localhost:8765 에서만 열림)
    $listener = $null; $port = $mapPort
    $l = New-Object System.Net.HttpListener
    $l.Prefixes.Add("http://localhost:$port/")
    try { $l.Start(); $listener = $l } catch { try { $l.Close() } catch { } }
    if (-not $listener) { throw "지도용 주소(http://localhost:$port)를 열 수 없습니다. 이전 지도 PowerShell 창이 아직 열려 있을 수 있습니다. 그 창에서 Enter를 눌러 닫거나 PowerShell 창을 모두 닫은 뒤 다시 실행하세요." }

    try {
        $url = "http://localhost:$port/"
        Write-Host ''
        Write-Host "지도를 브라우저로 엽니다 - 사진 $($items.Count)장 표시, 위치 모름 $($skipped)장 제외" -ForegroundColor Green
        if ($unnamed -gt 0) { Write-Host "  이름에 주소가 없는 사진 $($unnamed)장은 파란 점입니다 (지도 왼쪽 위 '이름 없는 사진' 상자에서 찾기)" -ForegroundColor Cyan }
        Write-Host "  지도가 비어 있으면: 카카오 개발자 사이트 [JavaScript SDK 도메인]에 http://localhost:$port 등록 / JavaScript 키 확인" -ForegroundColor DarkGray
        Write-Host '  ※ 다 봤으면 이 창에서 Enter (그때까지 창을 닫지 마세요)' -ForegroundColor Yellow
        if (-not $script:reopened) { Start-Process -FilePath $url }

        $task = $listener.GetContextAsync()
        while ($true) {
            if ($task.AsyncWaitHandle.WaitOne(300)) {
                $ctx = $task.Result
                $task = $listener.GetContextAsync()
                try {
                    $path = $ctx.Request.Url.AbsolutePath
                    if ($path -eq '/') { Send-Bytes $ctx $htmlBytes 'text/html; charset=utf-8' }
                    elseif ($path -eq '/resetkey' -and $ctx.Request.HttpMethod -eq 'POST') {
                        $res = '{"ok":false,"msg":"처리하지 못했습니다."}'
                        try {
                            $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
                            $raw = $sr.ReadToEnd(); $sr.Dispose()
                            if ($raw.Length -gt 1000) { throw '요청이 너무 깁니다.' }
                            $req = $raw | ConvertFrom-Json
                            if ([string]$req.token -ne $token) { throw '허용되지 않은 요청입니다. 지도 창을 새로고침하세요.' }
                            $res = '{"ok":false,"msg":"지도 키는 서버에서 관리합니다. 지도가 안 뜨면 배포한 사람에게 알려 주세요."}'
                        } catch {
                            $res = '{"ok":false,"msg":' + (JsStr $_.Exception.Message) + '}'
                        }
                        Send-Bytes $ctx ($utf8.GetBytes($res)) 'application/json; charset=utf-8'
                    }
                    elseif ($path -eq '/geocache') {
                        $gf = Join-Path $here 'map_geo_cache.json'
                        if ($ctx.Request.HttpMethod -eq 'POST') {
                            $res = '{"ok":false}'
                            try {
                                $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
                                $raw = $sr.ReadToEnd(); $sr.Dispose()
                                $cut = $raw.IndexOf("`n")
                                if ($cut -gt 0 -and $raw.Length -lt 20000000 -and $raw.Substring(0, $cut) -eq $token) {
                                    [IO.File]::WriteAllText($gf, $raw.Substring($cut + 1), $utf8)
                                    $res = '{"ok":true}'
                                }
                            } catch { Write-Host "  (지도 조회 캐시 저장 실패: $($_.Exception.Message))" -ForegroundColor DarkGray }
                        } else {
                            $res = '{}'
                            try { if (Test-Path -LiteralPath $gf) { $res = [IO.File]::ReadAllText($gf, $utf8) } } catch { }
                        }
                        Send-Bytes $ctx ($utf8.GetBytes($res)) 'application/json; charset=utf-8'
                    }
                    elseif ($path -eq '/addfolder' -and $ctx.Request.HttpMethod -eq 'POST') {
                        $res = '{"ok":true}'
                        try {
                            $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
                            $raw = $sr.ReadToEnd(); $sr.Dispose()
                            if ($raw.Length -gt 4000) { throw '요청이 너무 깁니다.' }
                            $req = $raw | ConvertFrom-Json
                            if ([string]$req.token -ne $token) { throw '허용되지 않은 요청입니다. 지도 창을 새로고침하세요.' }
                            $dir = ([string]$req.path).Trim().Trim('"')
                            if (-not $dir -or -not (Test-Path -LiteralPath $dir -PathType Container)) { throw '폴더를 찾을 수 없습니다.' }
                            $dir = (Get-Item -LiteralPath $dir).FullName
                            if ($script:roots -contains $dir) { throw '이미 추가한 폴더입니다.' }
                            if (-not (Get-ChildItem -LiteralPath $dir -File -Recurse | Where-Object { $_.Extension -match $imgExt } | Select-Object -First 1)) { throw '이 폴더에 JPG/PNG 사진이 없습니다.' }
                            $script:roots.Add($dir)
                            $script:reload = $true
                        } catch {
                            $res = '{"ok":false,"msg":' + (JsStr $_.Exception.Message) + '}'
                        }
                        Send-Bytes $ctx ($utf8.GetBytes($res)) 'application/json; charset=utf-8'
                    }
                    elseif ($path -eq '/rename' -and $ctx.Request.HttpMethod -eq 'POST') {
                        $res = '{"ok":false,"msg":"처리하지 못했습니다."}'
                        try {
                            $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
                            $raw = $sr.ReadToEnd(); $sr.Dispose()
                            if ($raw.Length -gt 4000) { throw '요청이 너무 깁니다.' }
                            $req = $raw | ConvertFrom-Json
                            if ([string]$req.token -ne $token) { throw '허용되지 않은 요청입니다. 지도 창을 새로고침하세요.' }
                            if ($null -ne $req.coord) { $script:withCoord = [bool]$req.coord }
                            $ix = [int]$req.i
                            if ($ix -lt 0 -or $ix -ge $paths.Count) { throw '사진 번호가 올바르지 않습니다.' }
                            $newAddr = ([string]$req.addr -replace '\s+', ' ').Trim()
                            $newAddr = ($newAddr -replace '^[^가-힣]*닫기\s*', '').Trim()   # 복사할 때 딸려 온 '닫기' 글자 제거
                            if ($newAddr -notmatch '^[가-힣].*\d$') { throw '주소는 한글로 시작해서 지번(숫자)으로 끝나야 합니다. 예) ○○도 ○○시 ○○면 ○○리 123-4' }
                            $tk = @($newAddr -split ' ')
                            if ($tk.Count -lt 3 -or -not (Test-ProvToken $tk[0])) { throw '주소가 "충남 ○○군 ○○면 ○○리 123-4"처럼 시/도(충남, 경기, ○○도, ○○시 등)로 시작해야 합니다. (복사할 때 다른 글자가 같이 들어갔는지 확인하세요)' }
                            if ($newAddr.Length -gt 120 -or $newAddr -match '[\\/:*?"<>|]') { throw '주소가 너무 길거나 쓸 수 없는 글자( \ / : * ? " < > | )가 있습니다.' }
                            $old = $paths[$ix]
                            if (-not (Test-Path -LiteralPath $old)) { throw '원본 파일을 찾을 수 없습니다. (다른 곳에서 이름을 바꿨나요?)' }
                            $dir = Split-Path -Parent $old
                            # 같은 주소 사진 전체를 촬영 시각 순으로 다시 번호 매김 (이 사진 포함). 주소를 바꾼 경우 예전 주소 쪽도 빈 번호를 메움
                            $oldAddr = ''
                            if ([IO.Path]::GetFileNameWithoutExtension($old) -match $namePattern) { $oldAddr = $matches['addr'] }
                            $plan = @(Get-GroupPlan $dir $newAddr $old (Get-Item -LiteralPath $old))
                            if ($oldAddr -and ($oldAddr -ne $newAddr)) { $plan += @(Get-GroupPlan $dir $oldAddr $old $null) }
                            $pairs = @($plan | Where-Object { $_.From -ne $_.To })
                            if ($pairs.Count -eq 0) { throw '이미 이 이름입니다.' }
                            $srcSet = @{}
                            foreach ($x in $plan) { $srcSet[$x.From.ToLowerInvariant()] = 1 }
                            foreach ($x in $pairs) {
                                if ((Test-Path -LiteralPath $x.To) -and (-not $srcSet.ContainsKey($x.To.ToLowerInvariant()))) { throw ('같은 이름의 파일이 이미 있습니다: ' + (Split-Path -Leaf $x.To)) }
                            }
                            # 되돌리기용 기록 (1번 > 2번 되돌리기로 복구 가능)
                            if (-not $manualLog) {
                                $manualLog = Join-Path $root ('이름변경로그_지도_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.csv')
                                [IO.File]::WriteAllText($manualLog, ('"OldPath","NewPath"' + "`r`n"), $utf8bom)
                            }
                            foreach ($x in $pairs) {
                                [IO.File]::AppendAllText($manualLog, ('"' + $x.From.Replace('"', '""') + '","' + $x.To.Replace('"', '""') + '"' + "`r`n"), $utf8)
                            }
                            $okMoves = Invoke-Moves $pairs
                            # 지도 데이터 갱신 (실제로 옮겨진 파일만)
                            $oth = New-Object System.Collections.Generic.List[string]
                            $newName = ''
                            foreach ($x in $pairs) {
                                if (-not (Test-Path -LiteralPath $x.To)) { continue }
                                $jx = $paths.IndexOf($x.From)
                                $jb = ''
                                if ($x.Addr -match '((?:산\s*)?\d+(?:-\d+)?)$') { $jb = $matches[1] }
                                if ($jx -ge 0) {
                                    $paths[$jx] = $x.To
                                    $items[$jx] = Get-ItemJson $x.Name $meta[$jx].Lat $meta[$jx].Lon $meta[$jx].When $x.Addr $jb $jx 1 $meta[$jx].Geo $meta[$jx].Cand $meta[$jx].Used
                                    if ($jx -ne $ix) { $oth.Add('{"i":' + $jx + ',"name":' + (JsStr $x.Name) + ',"addr":' + (JsStr $x.Addr) + ',"jibun":' + (JsStr $jb) + '}') }
                                }
                                if ($x.From -eq $old) { $newName = $x.Name }
                            }
                            $htmlBytes = Build-MapHtml $root $skipped $token $items
                            if ($okMoves -ne $pairs.Count) { throw '일부 사진 이름을 바꾸지 못했습니다. PowerShell 창의 메시지를 확인하고, 지도 창을 새로고침하세요.' }
                            if (-not $newName) { throw '이름을 바꾸지 못했습니다. PowerShell 창의 메시지를 확인하세요.' }
                            $jb = ''
                            if ($newAddr -match '((?:산\s*)?\d+(?:-\d+)?)$') { $jb = $matches[1] }
                            $res = '{"ok":true,"name":' + (JsStr $newName) + ',"addr":' + (JsStr $newAddr) + ',"jibun":' + (JsStr $jb) + ',"others":[' + ($oth -join ',') + ']}'
                            Write-Host "  (지도에서 이름 변경) $newName  (같은 주소 $($pairs.Count)장 번호 갱신)" -ForegroundColor Green
                        } catch {
                            $res = '{"ok":false,"msg":' + (JsStr $_.Exception.Message) + '}'
                        }
                        Send-Bytes $ctx ($utf8.GetBytes($res)) 'application/json; charset=utf-8'
                    }
                    elseif ($path -match '^/p/(\d+)$' -and [int]$matches[1] -lt $paths.Count) {
                        Send-Bytes $ctx ([IO.File]::ReadAllBytes($paths[[int]$matches[1]])) (Get-Mime $paths[[int]$matches[1]])
                    }
                    else { $ctx.Response.StatusCode = 404; $ctx.Response.Close() }
                } catch { try { $ctx.Response.Abort() } catch { } }
            }
            if ($script:reload) { break }
            if ([Console]::KeyAvailable) {
                $k = [Console]::ReadKey($true)
                if ($k.Key -eq 'Enter') { break }
            }
        }
    } finally {
        try { $listener.Stop(); $listener.Close() } catch { }
    }
    Write-Host '지도를 닫았습니다.'
}

# ---------------- 폴더 정리 (주소 단위로 폴더 만들기 / 없애기) ----------------
$levelNames = @('도', '시/군/구', '읍/면/동', '리')

# 주소 -> 단계별 이름 4개 (도, 시/군/구, 읍/면/동, 리). 없는 단계는 빈 글자
function Split-AddressLevels([string]$addr) {
    $t = @($addr -split '\s+' | Where-Object { $_ })
    $n = $t.Count
    # 끝의 지번(123-4 / 산 12-3) 제외
    if ($n -gt 0 -and $t[$n - 1] -match '^산?\d+(-\d+)?$') {
        $n--
        if ($n -gt 0 -and $t[$n - 1] -eq '산') { $n-- }
    }
    $lv = @('', '', '', '')
    if ($n -eq 0) { return ,$lv }
    $lv[0] = $t[0]
    $i = 1
    $gu = New-Object System.Collections.Generic.List[string]
    while ($i -lt $n -and $t[$i] -match '[시군구]$') { $gu.Add($t[$i]); $i++ }
    if ($gu.Count -gt 0) { $lv[1] = ($gu -join ' ') }
    if ($i -lt $n -and $t[$i] -match '[읍면동가]$') { $lv[2] = $t[$i]; $i++ }
    if ($i -lt $n -and $t[$i] -match '리$') { $lv[3] = $t[$i]; $i++ }
    return ,$lv
}

# 고른 단계($level: 1~4)까지의 주소로 폴더 이름을 만듦. 그 단계가 주소에 없으면 있는 곳까지만(Used가 level보다 작음)
function Get-FolderKey([string]$addr, [int]$level) {
    $lv = Split-AddressLevels $addr
    $parts = @()
    $used = 0
    for ($k = 0; $k -lt $level; $k++) {
        if ($lv[$k]) { $parts += $lv[$k]; $used = $k + 1 }
    }
    return [pscustomobject]@{ Name = ($parts -join ' '); Used = $used }
}

# 한 번에 한 단계 이동 (같은 이름이 있으면 덮어쓰지 않고 실패 처리)
function Move-Direct($pairs) {
    $ok = 0
    $i = 0
    foreach ($p in $pairs) {
        $i++
        if ($i % 50 -eq 0 -or $i -eq $pairs.Count) { Write-Progress -Activity '사진 옮기는 중' -Status "$i / $($pairs.Count)" -PercentComplete ([int](100 * $i / $pairs.Count)) }
        try { [IO.File]::Move($p.From, $p.To); $ok++ }
        catch { Write-Host "  실패: $($p.From) : $($_.Exception.Message)" -ForegroundColor Red }
    }
    Write-Progress -Activity '사진 옮기는 중' -Completed
    return $ok
}

function Invoke-FolderCreate([string]$root) {
    $files = @(Get-Photos $root)
    if ($files.Count -eq 0) { throw '이 폴더(하위 폴더 1단계 포함)에 JPG/PNG 사진이 없습니다.' }
    Write-Host ''
    Write-Host "사진 $($files.Count)장 확인 (현재 폴더 + 하위 폴더 1단계)" -ForegroundColor Cyan
    Write-Host ''
    Write-Host '어느 단위로 폴더를 나눌까요?'
    Write-Host '  1  도          예) ○○도'
    Write-Host '  2  시/군/구    예) ○○도 ○○시'
    Write-Host '  3  읍/면/동    예) ○○도 ○○시 ○○면'
    Write-Host '  4  리          예) ○○도 ○○시 ○○면 ○○리'
    $level = [int](Read-Choice '번호' @('1', '2', '3', '4'))

    $plan = New-Object System.Collections.Generic.List[object]
    $noAddr = 0; $fallback = 0; $clash = 0; $badAddr = 0; $okAlready = 0
    foreach ($f in $files) {
        $addr = Get-NameAddress $f.BaseName
        if (-not $addr) { $noAddr++; continue }
        if (-not (Test-ProvToken (@($addr -split '\s+')[0]))) { $badAddr++; continue }
        $k = Get-FolderKey $addr $level
        if (-not $k.Name) { $noAddr++; continue }
        if ($k.Used -lt $level) { $fallback++ }
        $destDir = Join-Path $root $k.Name
        $to = Join-Path $destDir $f.Name
        if ($to -eq $f.FullName) { $okAlready++; continue }     # 이미 맞는 폴더에 있음
        if (Test-Path -LiteralPath $to) { $clash++; continue }
        $plan.Add([pscustomobject]@{ From = $f.FullName; To = $to; Dir = $destDir; Folder = $k.Name })
    }

    $byFolder = @($plan | Group-Object -Property Folder | Sort-Object -Property Name)
    $newCount = 0
    $created = @{}
    foreach ($g in $byFolder) {
        $d = Join-Path $root $g.Name
        $isNew = -not (Test-Path -LiteralPath $d -PathType Container)
        $created[$d] = $isNew
        if ($isNew) { $newCount++ }
    }

    Write-Host ''
    Write-Host "[폴더 나누기 계획] $($levelNames[$level - 1]) 단위 - 폴더 $($byFolder.Count)개 (새로 만듦 $newCount, 이미 있음 $($byFolder.Count - $newCount)), 옮길 사진 $($plan.Count)장" -ForegroundColor Green
    foreach ($g in ($byFolder | Select-Object -First 20)) {
        $d = Join-Path $root $g.Name
        $tag = if ($created[$d]) { '새 폴더' } else { '기존 폴더' }
        Write-Host ("    {0}   {1}장  ({2})" -f $g.Name, $g.Count, $tag)
    }
    if ($byFolder.Count -gt 20) { Write-Host "    ... 외 $($byFolder.Count - 20)개 폴더" }
    if ($fallback -gt 0) { Write-Host "  주소에 $($levelNames[$level - 1]) 단계가 없는 사진 $($fallback)장은 있는 단계까지만으로 폴더를 만듭니다 (예: 동 지역에는 리가 없음)" }
    if ($noAddr -gt 0) { Write-Host "  이름에 주소가 없어 그대로 둘 사진 $($noAddr)장 (먼저 1번 이름 바꾸기 / 2번 지도에서 직접 지정)" -ForegroundColor Yellow }
    if ($badAddr -gt 0) { Write-Host "  이름의 주소가 시/도(충남·경기·○○도 등)로 시작하지 않아 그대로 둘 사진 $($badAddr)장 (이름 확인 필요)" -ForegroundColor Yellow }
    if ($clash -gt 0) { Write-Host "  폴더에 같은 이름이 이미 있어 건너뜀 $($clash)장" -ForegroundColor Yellow }
    if ($okAlready -gt 0) { Write-Host "  이미 맞는 폴더에 있음 $($okAlready)장" }
    if ($plan.Count -gt 0) {
        Write-Host '  예시:'
        $plan | Select-Object -First 3 | ForEach-Object {
            Write-Host ('    ' + (Split-Path -Leaf $_.From))
            Write-Host ('    -> ' + $_.Folder + '\') -ForegroundColor Green
        }
    }
    if ($plan.Count -eq 0) { Write-Host ''; Write-Host '옮길 사진이 없습니다.'; return }

    Write-Host ''
    if ((Read-Host '폴더를 만들고 사진을 옮길까요? (Y=실행, 그 외=취소)') -notmatch '^[Yy]') {
        Write-Host '취소했습니다. (바뀐 것 없음)'; return
    }

    # 실행 전 기록 (되돌리기용)
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $logPath = Join-Path $root "폴더정리로그_$stamp.csv"
    $plan | ForEach-Object {
        $c = 'N'
        if ($created[$_.Dir]) { $c = 'Y' }
        [pscustomobject]@{ OldPath = $_.From; NewPath = $_.To; Created = $c }
    } | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8

    $todo = New-Object System.Collections.Generic.List[object]
    foreach ($g in $byFolder) {
        $d = Join-Path $root $g.Name
        try {
            [void][IO.Directory]::CreateDirectory($d)
            foreach ($p in $g.Group) { $todo.Add($p) }
        } catch {
            Write-Host "  폴더를 만들 수 없어 건너뜀: $($g.Name) : $($_.Exception.Message)" -ForegroundColor Red
        }
    }
    $ok = Move-Direct $todo
    # 사진을 다른 폴더로 옮기고 비게 된 하위 폴더는 지움 (현재 폴더 자체는 지우지 않음)
    $emptied = 0
    foreach ($sd in @($plan | ForEach-Object { Split-Path -Parent $_.From } | Sort-Object -Unique)) {
        if ($sd -ne $root -and (Test-Path -LiteralPath $sd -PathType Container)) {
            if (@(Get-ChildItem -LiteralPath $sd -Force).Count -eq 0) {
                try { Remove-Item -LiteralPath $sd; $emptied++ } catch { }
            }
        }
    }
    Write-Host ''
    Write-Host "완료: 사진 $ok / $($plan.Count)장을 폴더로 옮겼습니다. (되돌리려면 3번 > 2번 폴더 풀기)" -ForegroundColor Green
    if ($emptied -gt 0) { Write-Host "  비어 버린 예전 폴더 $($emptied)개를 지웠습니다." }
}

function Invoke-FolderUndo([string]$root) {
    # 기록 파일 없이, 지금 폴더 안 상태를 보고 처리: 바로 아래 하위 폴더의 사진을 현재 폴더로 꺼내고, 빈 폴더를 지움
    $pairs = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $clash = 0
    foreach ($d in @(Get-ChildItem -LiteralPath $root -Directory)) {
        foreach ($f in @(Get-ChildItem -LiteralPath $d.FullName -File)) {
            if ($f.Extension -notmatch $imgExt -or $f.Name -like '__tmp_*') { continue }
            $to = Join-Path $root $f.Name
            if ((Test-Path -LiteralPath $to) -or $seen.ContainsKey($to.ToLowerInvariant())) { $clash++; continue }
            $seen[$to.ToLowerInvariant()] = 1
            $pairs.Add([pscustomobject]@{ From = $f.FullName; To = $to; Dir = $d.FullName })
        }
    }
    $byDir = @($pairs | Group-Object -Property Dir | Sort-Object -Property Name)
    Write-Host ''
    Write-Host "[폴더 풀기 계획] 폴더 $($byDir.Count)개 안의 사진 $($pairs.Count)장을 현재 폴더로 꺼냅니다 (직접 만든 폴더도 포함되니 목록을 확인하세요)" -ForegroundColor Green
    foreach ($g in ($byDir | Select-Object -First 20)) {
        $left = @(Get-ChildItem -LiteralPath $g.Name -Force).Count - $g.Count
        $tag = if ($left -le 0) { '폴더도 삭제' } else { '다른 파일이 있어 폴더는 남김' }
        Write-Host ("    {0}   {1}장  ({2})" -f (Split-Path -Leaf $g.Name), $g.Count, $tag)
    }
    if ($byDir.Count -gt 20) { Write-Host "    ... 외 $($byDir.Count - 20)개 폴더 (비면 함께 삭제)" }
    if ($clash -gt 0) { Write-Host "  현재 폴더에 같은 이름이 이미 있어 건너뜀 $($clash)장" -ForegroundColor Yellow }
    if ($pairs.Count -eq 0) { Write-Host '꺼낼 사진이 없습니다. (하위 폴더에 JPG/PNG 사진이 없음)'; return }

    Write-Host ''
    if ((Read-Host '사진을 꺼내고 빈 폴더를 지울까요? (Y=실행, 그 외=취소)') -notmatch '^[Yy]') {
        Write-Host '취소했습니다. (바뀐 것 없음)'; return
    }
    $ok = Move-Direct $pairs
    $removed = 0
    foreach ($g in $byDir) {
        $d = $g.Name
        if (Test-Path -LiteralPath $d -PathType Container) {
            if (@(Get-ChildItem -LiteralPath $d -Force).Count -eq 0) {
                try { Remove-Item -LiteralPath $d; $removed++ } catch { Write-Host "  폴더 삭제 실패: $d" -ForegroundColor Red }
            }
        }
    }
    Write-Host ''
    Write-Host "완료: 사진 $ok / $($pairs.Count)장 꺼냄, 빈 폴더 $($removed)개 삭제" -ForegroundColor Green
    if ($ok -eq $pairs.Count -and $clash -eq 0) {
        foreach ($lg in @(Get-ChildItem -LiteralPath $root -Filter '폴더정리로그_*.csv' -File)) {
            try { Rename-Item -LiteralPath $lg.FullName -NewName ('되돌림완료_' + $lg.Name) } catch { }
        }
    }
}

function Invoke-FolderMenu([string]$root) {
    Write-Host ''
    Write-Host '=== 폴더로 나누기 ===' -ForegroundColor Cyan
    Write-Host '  (이름에 주소가 있는 사진만 나눕니다. 폴더 안의 폴더도 같이 봅니다)'
    Write-Host ''
    Write-Host '  1  폴더로 나누기   이름의 주소 단위로 폴더를 만들어 사진 옮기기'
    Write-Host '  2  폴더 풀기       하위 폴더의 사진을 현재 폴더로 꺼내고 빈 폴더 삭제'
    $m = Read-Choice '번호' @('1', '2')
    if ($m -eq '1') { Invoke-FolderCreate $root } else { Invoke-FolderUndo $root }
}

# ====================== 메인 ======================
try {
    Write-Host ''
    Write-Host '=== 사진 정리 ===' -ForegroundColor Cyan
    Write-Host '  (원본 사진은 그대로, 이름·폴더만 바뀝니다. 폴더 안의 폴더도 같이 봅니다)'
    Write-Host ''
    Write-Host '  1  사진 이름 바꾸기   GPS 위치를 주소로 바꿔 파일 이름에 붙이기 (되돌리기 포함)'
    Write-Host '  2  지도로 보기       GPS 사진 + 이름이 주소인 사진(JPG·PNG)을 지도에 표시'
    Write-Host '  3  폴더로 나누기     이름의 주소 단위(도·시·읍면동·리)로 폴더 만들기 (풀기 포함)'
    $top = Read-Choice '번호' @('1', '2', '3')

    $act = 'folder'
    if ($top -eq '2') { $act = 'map' }
    elseif ($top -eq '1') {
        Write-Host ''
        Write-Host '  1  이름 바꾸기   사진 속 GPS를 주소로 바꿔 이름에 붙임   예) 충남 ○○군 ○○면 ○○리 123-4 (1).jpg'
        Write-Host '  2  되돌리기      가장 최근에 바꾼 이름을 원래 이름으로'
        $act = 'rename'
        if ((Read-Choice '번호' @('1', '2')) -eq '2') { $act = 'undo' }
    }

    $root = Read-Folder $FolderArg

    # ---------- 지도 ----------
    if ($act -eq 'map') { Invoke-Map $root; return }

    # ---------- 폴더로 나누기 / 풀기 ----------
    if ($act -eq 'folder') { Invoke-FolderMenu $root; return }

    # ---------- 되돌리기 ----------
    if ($act -eq 'undo') {
        # 기록은 현재 폴더와 하위 폴더 1단계에서 찾고, 사진은 기록의 경로에 없으면 같은 이름의 파일을 현재 폴더/하위 폴더에서 찾음
        $logDirs = @(Get-Item -LiteralPath $root) + @(Get-ChildItem -LiteralPath $root -Directory)
        $logList = @()
        foreach ($ld in $logDirs) { $logList += @(Get-ChildItem -LiteralPath $ld.FullName -Filter '이름변경로그_*.csv' -File) }
        $latest = $logList | Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if (-not $latest) { throw '이 폴더(하위 폴더 1단계 포함)에 되돌릴 기록(이름변경로그_*.csv)이 없습니다.' }
        Write-Host ''
        $rows = Import-Csv -LiteralPath $latest.FullName -Encoding UTF8
        $byName = @{}
        foreach ($pf in @(Get-Photos $root)) {
            $nk = $pf.Name.ToLowerInvariant()
            if ($byName.ContainsKey($nk)) { $byName[$nk] = '' } else { $byName[$nk] = $pf.FullName }   # 같은 이름이 둘이면 모호하므로 제외
        }
        $pairs = @()
        foreach ($r in $rows) {
            $from = ''
            if (Test-Path -LiteralPath $r.NewPath) { $from = $r.NewPath }
            else {
                $nk = (Split-Path -Leaf $r.NewPath).ToLowerInvariant()
                if ($byName.ContainsKey($nk) -and $byName[$nk]) { $from = $byName[$nk] }
            }
            if ($from) { $pairs += [pscustomobject]@{ From = $from; To = (Join-Path (Split-Path -Parent $from) (Split-Path -Leaf $r.OldPath)) } }
        }
        Write-Host "[되돌리기] 가장 최근에 이름을 바꾼 기록: $($latest.LastWriteTime.ToString('yyyy-MM-dd HH:mm'))  ($($latest.Name))" -ForegroundColor Green
        Write-Host "  원래 이름으로 돌아갈 사진 $($pairs.Count)장 (한 번 더 하면 그 전 기록을 되돌립니다)"
        if ($pairs.Count -eq 0) { Write-Host '되돌릴 사진이 없습니다. (이미 되돌렸거나 사진 이름을 직접 바꾼 경우)'; return }
        Write-Host '  예시:'
        $pairs | Select-Object -First 3 | ForEach-Object {
            Write-Host ('    ' + (Split-Path -Leaf $_.From))
            Write-Host ('    -> ' + (Split-Path -Leaf $_.To)) -ForegroundColor Green
        }
        Write-Host ''
        if ((Read-Host '되돌릴까요? (Y=실행, 그 외=취소)') -notmatch '^[Yy]') { Write-Host '취소했습니다. (바뀐 파일 없음)'; return }
        $ok = Invoke-Moves $pairs
        Write-Host ''
        Write-Host "완료: $($ok)장을 원래 이름으로 되돌렸습니다." -ForegroundColor Green
        if ($ok -eq $pairs.Count) { Rename-Item -LiteralPath $latest.FullName -NewName ('되돌림완료_' + $latest.Name) }
        return
    }

    # ---------- 좌표 넣기/빼기 ----------
    $script:withCoord = Read-CoordChoice

    # ---------- API 키 ----------
    if (-not (Ensure-ApiKey)) { return }
    if (Test-Path -LiteralPath $cacheFile) {
        foreach ($line in [IO.File]::ReadAllLines($cacheFile, $utf8)) {
            $kv = $line -split "`t", 2
            if ($kv.Count -eq 2 -and $kv[1]) { $script:cache[$kv[0]] = $kv[1] }
        }
    }

    # ---------- 1단계: GPS 확인 ----------
    $files = @(Get-Photos $root)
    if ($files.Count -eq 0) { throw '이 폴더(하위 폴더 1단계 포함)에 JPG/PNG 사진이 없습니다.' }
    Write-Host ''
    Write-Host "사진 $($files.Count)장 확인 중..." -ForegroundColor Cyan

    $infos = @{}
    $i = 0
    foreach ($f in $files) {
        $i++
        if ($i % 20 -eq 0 -or $i -eq $files.Count) { Write-Progress -Activity 'GPS 확인 중' -Status "$i / $($files.Count)" -PercentComplete ([int](100 * $i / $files.Count)) }
        $infos[$f.FullName] = Get-PhotoInfo $f
    }
    Write-Progress -Activity 'GPS 확인 중' -Completed

    $has    = @($files | Where-Object { $infos[$_.FullName].Status -eq 'GPS있음' })
    $noGps  = @($files | Where-Object { $infos[$_.FullName].Status -eq 'GPS없음' })
    $noExif = @($files | Where-Object { $infos[$_.FullName].Status -eq 'EXIF없음' })
    $fail   = @($files | Where-Object { $infos[$_.FullName].Status -eq '읽기실패' })
    $already = @($files | Where-Object { $_.BaseName -match $namePattern })

    Write-Host ''
    Write-Host "[GPS 확인] 사진 $($files.Count)장 중 GPS 있음 $($has.Count)장" -ForegroundColor Cyan
    $noGpsAll = $noGps.Count + $noExif.Count
    if ($noGpsAll -gt 0) { Write-Host "  GPS 없음 $($noGpsAll)장 (건너뜀)" -ForegroundColor Yellow }
    if ($fail.Count -gt 0) { Write-Host "  읽기 실패 $($fail.Count)장 (건너뜀)" -ForegroundColor Red }
    if ($already.Count -gt 0) { Write-Host "  이름에 이미 주소가 붙은 사진 $($already.Count)장 (사진 위치와 다르면 고칩니다)" }

    if ($has.Count -eq 0 -and $already.Count -eq 0) {
        Write-Host ''
        Write-Host 'GPS가 있는 사진이 없습니다. 카톡/메신저로 옮기면 위치가 지워져요. USB로 폰의 DCIM\Camera 폴더를 복사해 다시 해 보세요.' -ForegroundColor Yellow
        return
    }

    # ---------- 2단계: 주소 조회 ----------
    $recs   = New-Object System.Collections.Generic.List[object]
    $noAddr = New-Object System.Collections.Generic.List[string]
    $noAddrShow = New-Object System.Collections.Generic.List[string]
    $skipGps = New-Object System.Collections.Generic.List[string]
    # 기준은 항상 사진 속 GPS입니다. 이름이나 로그에 적힌 주소는 믿지 않고, 캐시에 있는 좌표만 조회를 생략합니다. (캐시가 없어도 카카오에서 새로 조회)
    $need = @{}
    foreach ($f in $files) {
        $inf0 = $infos[$f.FullName]
        if ($inf0.Status -eq 'GPS있음') {
            $k0 = ('{0:F6},{1:F6}' -f $inf0.Lat, $inf0.Lon)
            if (-not $script:cache.ContainsKey($k0)) { $need[$k0] = 1 }
        }
    }
    $todo = $need.Count
    $fixAddr = New-Object System.Collections.Generic.List[string]
    $keptName = 0
    if ($todo -gt 0) {
        Write-Host ''
        Write-Host "[주소 조회] 캐시에 없는 좌표 $($todo)곳 (창을 닫지 마세요. 멈춰도 다시 실행하면 이어서 합니다)" -ForegroundColor Cyan
    }
    $i = 0
    foreach ($f in $files) {
        $info = $infos[$f.FullName]
        $nameAddr = $null
        if ($f.BaseName -match $namePattern) { $nameAddr = $matches['addr'] }
        $nameCoord = ''
        if ($f.BaseName -match '( -?\d+\.\d+, -?\d+\.\d+)$') { $nameCoord = $matches[1] }
        $addr = $null
        if ($info.Status -eq 'GPS있음') {
            $ck = ('{0:F6},{1:F6}' -f $info.Lat, $info.Lon)
            if (-not $script:cache.ContainsKey($ck)) {
                $i++
                if ($i % 10 -eq 0 -or $i -eq $todo) { Write-Progress -Activity '주소 조회 중' -Status "$i / $todo  $($f.Name)" -PercentComplete ([int](100 * $i / [math]::Max($todo, 1))) }
            }
            $addr = Get-Address $info.Lat $info.Lon
            if (-not $addr) {
                if ($nameAddr) { $addr = $nameAddr; $keptName++ }      # 조회 실패: 이름에 있는 주소를 그대로 씀
                else {
                    $la6 = ([double]$info.Lat).ToString('F6', $inv); $lo6 = ([double]$info.Lon).ToString('F6', $inv)
                    $noAddr.Add($f.FullName + "`r`n    좌표: $la6, $lo6`r`n    이유: $($script:lastFail)`r`n    구글맵: https://www.google.com/maps?q=$la6,$lo6`r`n    카카오맵: https://map.kakao.com/link/map/사진,$la6,$lo6")
                    $noAddrShow.Add("    $($f.Name)   $la6, $lo6")
                    continue
                }
            } elseif ($nameAddr -and ($nameAddr -ne $addr)) {
                $fixAddr.Add(("    {0}  ->  {1}" -f $nameAddr, $addr))
            }
        } elseif ($nameAddr) {
            $addr = $nameAddr                                          # GPS는 없지만 이름에 주소가 있음: 그대로 두고 번호만 정리
        } else {
            $skipGps.Add(("{0}`t{1}" -f $info.Status, $f.FullName)); continue
        }
        $recs.Add([pscustomobject]@{ File = $f; Address = $addr; Taken = $info.Taken; Name = $f.Name; Lat = $info.Lat; Lon = $info.Lon; NameCoord = $nameCoord })
    }
    Write-Progress -Activity '주소 조회 중' -Completed

    # ---------- 새 이름 계산 ----------
    $plan = New-Object System.Collections.Generic.List[object]
    $same = 0
    foreach ($g in ($recs | Group-Object -Property Address)) {
        $sorted = @($g.Group | Sort-Object -Property @{ Expression = 'Taken'; Descending = $NewestFirst }, @{ Expression = 'Name'; Descending = $NewestFirst })
        for ($k = 0; $k -lt $sorted.Count; $k++) {
            $r = $sorted[$k]
            $coord = ''
            if ($script:withCoord) {
                if ($null -ne $r.Lat) { $coord = ' ' + ([double]$r.Lat).ToString('F6', $inv) + ', ' + ([double]$r.Lon).ToString('F6', $inv) }
                elseif ($r.NameCoord) { $coord = $r.NameCoord }
            }
            $newName = '{0} ({1}){2}{3}' -f $r.Address, ($k + 1), $coord, $r.File.Extension
            $newPath = Join-Path $r.File.DirectoryName $newName
            if ($newPath -eq $r.File.FullName) { $same++ }
            else { $plan.Add([pscustomobject]@{ From = $r.File.FullName; To = $newPath }) }
        }
    }

    # ---------- 결과 요약 ----------
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    Write-Host ''
    $coordText = if ($script:withCoord) { '넣기' } else { '빼기' }
    Write-Host "[변경 계획] 이름이 바뀔 사진 $($plan.Count)장 (이름에 좌표 $coordText)" -ForegroundColor Green
    if ($same -gt 0) { Write-Host "  이미 올바른 이름 $($same)장" }
    if ($fixAddr.Count -gt 0) {
        Write-Host "  이름의 주소가 사진 위치와 달라 고쳐질 사진 $($fixAddr.Count)장 (현재 이름  ->  바뀔 주소)" -ForegroundColor Yellow
        $fixAddr | Select-Object -First 3 | ForEach-Object { Write-Host $_ }
    }
    if ($keptName -gt 0) { Write-Host "  주소를 못 찾아 현재 이름을 그대로 둔 사진 $($keptName)장" }
    if (($skipGps.Count + $noAddr.Count) -gt 0) { Write-Host "  건너뜀 $($skipGps.Count + $noAddr.Count)장 (GPS 없음 $($skipGps.Count), 주소 못 찾음 $($noAddr.Count))" }
    if ($noAddrShow.Count -gt 0) {
        Write-Host '  주소 못 찾은 사진 (파일명  좌표):' -ForegroundColor Yellow
        $noAddrShow | Select-Object -First 15 | ForEach-Object { Write-Host $_ }
    }
    if ($plan.Count -gt 0) {
        Write-Host '  예시:'
        $plan | Select-Object -First 3 | ForEach-Object {
            Write-Host ('    ' + (Split-Path -Leaf $_.From))
            Write-Host ('    -> ' + (Split-Path -Leaf $_.To)) -ForegroundColor Green
        }
    }
    if (($skipGps.Count + $noAddr.Count) -gt 0) {
        $skipPath = Join-Path $root "건너뜀목록_$stamp.txt"
        $lines = @('[GPS 없음/읽기 실패]') + $skipGps + @('', '[주소 못 찾음]') + $noAddr
        [IO.File]::WriteAllLines($skipPath, $lines, $utf8bom)
        Write-Host ''
        Write-Host "건너뛴 목록: $skipPath"
    }
    if ($plan.Count -eq 0) { Write-Host ''; Write-Host '바꿀 사진이 없습니다.'; return }

    Write-Host ''
    if ((Read-Host '이름을 바꿀까요? (Y=실행, 그 외=취소)') -notmatch '^[Yy]') {
        Write-Host '취소했습니다. (바뀐 파일 없음)'; return
    }

    # ---------- 실행 ----------
    $logPath = Join-Path $root "이름변경로그_$stamp.csv"
    $plan | ForEach-Object { [pscustomobject]@{ OldPath = $_.From; NewPath = $_.To } } | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8
    $ok = Invoke-Moves $plan
    Write-Host ''
    Write-Host "완료: $ok / $($plan.Count)장 (잘못됐으면 다시 실행해서 1번 > 2번 되돌리기)" -ForegroundColor Green
}
catch {
    Write-Host ''
    Write-Host "오류: $($_.Exception.Message)" -ForegroundColor Red
    try { Write-Host "  (스크립트 $($_.InvocationInfo.ScriptLineNumber)번째 줄: $($_.InvocationInfo.Line.Trim()))" -ForegroundColor DarkGray } catch { }
}
