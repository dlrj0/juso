# ============================================================
#  현장 사진일지 만들기 (현장 나간 날만, 마을별 대표사진 1장씩)
#  메뉴: 1 사진 분석 -> 배정표.csv / 2 일지(docx) 만들기 / 3 마을 중심좌표 갱신 / 4 검토 화면(사진 보며 고르기)
#  준비물: 현장일정.csv (일자, 마을)  -  이 파일과 같은 폴더에 두세요
#  실행: field_diary.bat 더블클릭
# ============================================================
param([string]$Menu = '', [string]$Folder = '', [switch]$NoBrowser)

$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
[Threading.Thread]::CurrentThread.CurrentCulture = $inv
$script:canDraw = $true
try { Add-Type -AssemblyName System.Drawing; $t0 = New-Object System.Drawing.Bitmap(1, 1); $t0.Dispose() } catch { $script:canDraw = $false }   # Windows 이외 환경에서는 사진 줄이기를 건너뜀
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ---- 바꾸고 싶을 때만 수정 ----
$RadiusM     = 350    # 이 거리(m) 안의 사진은 같은 방문지점(마을)으로 묶음
$MinPhotos   = 3      # 사진이 이보다 적은 지점은 지나가다 찍은 것으로 보고 가까운 지점에 합침
$MaxCenterM  = 1200   # 마을 중심좌표와 이 거리(m) 안이면 그 마을로 자동 배정
$ThumbPx     = 1600   # 문서에 넣을 사진의 긴 변 픽셀 (용량 줄이기)
$FontName    = '맑은 고딕'
# --------------------------------

$utf8    = New-Object System.Text.UTF8Encoding($false)
$utf8bom = New-Object System.Text.UTF8Encoding($true)
$here = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$work = Join-Path $here '일지_작업'
[void][IO.Directory]::CreateDirectory($work)
$schedFile  = Join-Path $here '현장일정.csv'
$indexFile  = Join-Path $work 'photo_index.csv'
$planFile   = Join-Path $work '배정표.csv'
$centerFile = Join-Path $work 'village_centers.csv'
$thumbDir   = Join-Path $work '썸네일'

# ---------------- 공통 ----------------
function Read-Choice([string]$prompt, $valid) {
    while ($true) {
        $v = (Read-Host $prompt).Trim()
        if ($valid -contains $v) { return $v }
        Write-Host '  목록에 있는 번호를 입력하세요.' -ForegroundColor Yellow
    }
}
function Read-Folder([string]$arg) {
    $def = if ($arg) { $arg.Trim().Trim('"') } else { $here }
    while ($true) {
        Write-Host ''
        Write-Host "사진 폴더: $def" -ForegroundColor Cyan
        $in = if ($arg) { '' } else { (Read-Host '  맞으면 Enter / 다른 폴더면 경로 붙여넣기').Trim().Trim('"') }
        if (-not $in) { $in = $def }
        if (Test-Path -LiteralPath $in -PathType Container) { return (Resolve-Path -LiteralPath $in).ProviderPath }
        Write-Host '  폴더를 찾을 수 없습니다.' -ForegroundColor Yellow
        if ($arg) { throw '폴더를 찾을 수 없습니다.' }
    }
}
function Csv-Cell($v) { '"' + ([string]$v).Replace('"', '""') + '"' }
function Write-Csv($rows, [string[]]$cols, [string]$path) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((($cols | ForEach-Object { Csv-Cell $_ }) -join ',') + "`r`n")
    foreach ($r in $rows) { [void]$sb.Append((($cols | ForEach-Object { Csv-Cell $r.$_ }) -join ',') + "`r`n") }
    [IO.File]::WriteAllText($path, $sb.ToString(), $utf8bom)
}
function Get-DistM([double]$la1, [double]$lo1, [double]$la2, [double]$lo2) {
    $dx = ($lo2 - $lo1) * 111320 * [Math]::Cos((($la1 + $la2) / 2) * [Math]::PI / 180)
    $dy = ($la2 - $la1) * 110540
    return [Math]::Sqrt($dx * $dx + $dy * $dy)
}
function Get-Median([double[]]$a) {
    $s = @($a | Sort-Object); $n = $s.Count
    if ($n -eq 0) { return 0.0 }
    if ($n % 2 -eq 1) { return [double]$s[($n - 1) / 2] }
    return ([double]$s[$n / 2 - 1] + [double]$s[$n / 2]) / 2
}
function Esc-Xml([string]$s) { $s.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;') }

function Read-Schedule {
    if (-not (Test-Path -LiteralPath $schedFile)) { throw "현장일정.csv 가 없습니다: $schedFile" }
    $out = @()
    foreach ($r in @(Import-Csv -LiteralPath $schedFile -Encoding UTF8)) {
        $d = ([string]$r.'일자').Trim()
        if (-not $d) { continue }
        $names = @(([string]$r.'마을' -split '[,，、/]') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $out += [pscustomobject]@{ Date = ([datetime]::ParseExact($d, 'yyyy-MM-dd', $inv)).ToString('yyyy-MM-dd'); Names = $names }
    }
    return @($out | Sort-Object Date)
}

# ---------------- 사진 정보 (GPS + 촬영시각) ----------------
function Get-Rationals([byte[]]$bytes) {
    $out = @()
    for ($i = 0; ($i + 7) -lt $bytes.Length; $i += 8) {
        $n = [BitConverter]::ToUInt32($bytes, $i); $d = [BitConverter]::ToUInt32($bytes, $i + 4)
        if ($d -eq 0) { $out += 0.0 } else { $out += ([double]$n / [double]$d) }
    }
    return ,$out
}
function Get-PhotoInfo($file) {
    $info = [pscustomobject]@{ Status = '읽기실패'; Lat = ''; Lon = ''; Taken = '' }
    $fs = $null; $img = $null; $taken = $null
    try {
        $fs  = [IO.File]::Open($file.FullName, 'Open', 'Read', 'ReadWrite')
        $img = [System.Drawing.Image]::FromStream($fs, $false, $false)
        $ids = $img.PropertyIdList
        if ($ids.Count -eq 0) { $info.Status = 'EXIF없음' }
        else {
            $info.Status = 'GPS없음'
            if (($ids -contains 2) -and ($ids -contains 4)) {
                $la = Get-Rationals ($img.GetPropertyItem(2).Value); $lo = Get-Rationals ($img.GetPropertyItem(4).Value)
                if ($la.Count -ge 3 -and $lo.Count -ge 3) {
                    $lat = $la[0] + $la[1] / 60 + $la[2] / 3600; $lon = $lo[0] + $lo[1] / 60 + $lo[2] / 3600
                    if ($ids -contains 1) { if ([char]($img.GetPropertyItem(1).Value[0]) -eq 'S') { $lat = -$lat } }
                    if ($ids -contains 3) { if ([char]($img.GetPropertyItem(3).Value[0]) -eq 'W') { $lon = -$lon } }
                    if (-not ($lat -eq 0 -and $lon -eq 0)) { $info.Lat = $lat.ToString('F6', $inv); $info.Lon = $lon.ToString('F6', $inv); $info.Status = 'GPS있음' }
                }
            }
            if ($ids -contains 36867) {
                $s = [Text.Encoding]::ASCII.GetString($img.GetPropertyItem(36867).Value).Trim([char]0).Trim()
                try { $taken = [datetime]::ParseExact($s, 'yyyy:MM:dd HH:mm:ss', $inv) } catch { }
            }
        }
    } catch { $info.Status = '읽기실패' }
    finally { if ($img) { $img.Dispose() }; if ($fs) { $fs.Dispose() } }
    if (-not $taken) {
        if ($file.BaseName -match '(\d{8})_(\d{6})') { try { $taken = [datetime]::ParseExact($matches[1] + $matches[2], 'yyyyMMddHHmmss', $inv) } catch { } }
        if (-not $taken) { $taken = $file.LastWriteTime }
    }
    $info.Taken = $taken.ToString('yyyy-MM-dd HH:mm:ss', $inv)
    return $info
}

# 사진 전체를 읽어 photo_index.csv 에 저장 (경로+크기가 같으면 다시 읽지 않음)
function Update-Index([string]$root) {
    $cache = @{}
    if (Test-Path -LiteralPath $indexFile) {
        foreach ($r in @(Import-Csv -LiteralPath $indexFile -Encoding UTF8)) { $cache[$r.Path + '|' + $r.Len] = $r }
    }
    $files = @(Get-ChildItem -LiteralPath $root -File -Recurse | Where-Object {
        $_.Extension -match '^\.jpe?g$' -and $_.Name -notlike '__tmp_*' -and $_.FullName -notlike ($work + '*') })
    Write-Host "사진 $($files.Count)장 확인 중... (처음 한 번만 오래 걸립니다)" -ForegroundColor Cyan
    $rows = New-Object System.Collections.Generic.List[object]; $i = 0; $new = 0
    foreach ($f in $files) {
        $i++
        if ($i % 25 -eq 0 -or $i -eq $files.Count) { Write-Progress -Activity '사진 정보 읽기' -Status "$i / $($files.Count)" -PercentComplete ([int](100 * $i / $files.Count)) }
        $k = $f.FullName + '|' + $f.Length
        if ($cache.ContainsKey($k)) { $rows.Add($cache[$k]); continue }
        $inf = Get-PhotoInfo $f; $new++
        $rows.Add([pscustomobject]@{ Path = $f.FullName; Len = $f.Length; Taken = $inf.Taken; Lat = $inf.Lat; Lon = $inf.Lon; Status = $inf.Status })
    }
    Write-Progress -Activity '사진 정보 읽기' -Completed
    Write-Csv $rows @('Path', 'Len', 'Taken', 'Lat', 'Lon', 'Status') $indexFile
    Write-Host "  새로 읽은 사진 $($new)장 (나머지는 저장된 정보 사용)"
    return $rows.ToArray()
}

# ---------------- 방문지점(마을) 묶기 ----------------
function New-Cluster($p) {
    $c = [pscustomobject]@{ M = (New-Object System.Collections.Generic.List[object]); La = $p.La; Lo = $p.Lo }
    $c.M.Add($p); return $c
}
function Update-Centroid($c) {
    $c.La = Get-Median @($c.M | ForEach-Object { $_.La }); $c.Lo = Get-Median @($c.M | ForEach-Object { $_.Lo })
}
function Merge-Into($dst, $src) { foreach ($p in $src.M) { $dst.M.Add($p) }; Update-Centroid $dst }
function Get-Nearest($c, $list) {
    $best = $null; $bd = 1e12
    foreach ($o in $list) { if ($o -eq $c) { continue }; $d = Get-DistM $c.La $c.Lo $o.La $o.Lo; if ($d -lt $bd) { $bd = $d; $best = $o } }
    return $best
}
function Get-Clusters($photos, [int]$n) {
    $sorted = @($photos | Sort-Object Taken)
    if ($n -le 1) {                                    # 마을이 하나뿐인 날: 전부 한 곳
        $c = New-Cluster $sorted[0]; for ($k = 1; $k -lt $sorted.Count; $k++) { $c.M.Add($sorted[$k]) }; Update-Centroid $c
        return ,@($c)
    }
    $cl = New-Object System.Collections.Generic.List[object]
    foreach ($p in $sorted) {
        $best = $null; $bd = 1e12
        foreach ($c in $cl) { $d = Get-DistM $c.La $c.Lo $p.La $p.Lo; if ($d -lt $bd) { $bd = $d; $best = $c } }
        if ($best -and $bd -le $RadiusM) { $best.M.Add($p); Update-Centroid $best } else { $cl.Add((New-Cluster $p)) }
    }
    # 너무 작은 지점은 가까운 곳에 합침
    while ($cl.Count -gt 1) {
        $small = @($cl | Where-Object { $_.M.Count -lt $MinPhotos } | Sort-Object { $_.M.Count })
        if ($small.Count -eq 0) { break }
        $s = $small[0]; $t = Get-Nearest $s $cl; Merge-Into $t $s; [void]$cl.Remove($s)
    }
    # 마을 수보다 지점이 많으면 가장 작은 지점부터 합침
    while ($cl.Count -gt $n) {
        $s = @($cl | Sort-Object { $_.M.Count })[0]; $t = Get-Nearest $s $cl; Merge-Into $t $s; [void]$cl.Remove($s)
    }
    return ,@($cl.ToArray())
}

function Read-Centers {
    $h = @{}
    if (Test-Path -LiteralPath $centerFile) {
        foreach ($r in @(Import-Csv -LiteralPath $centerFile -Encoding UTF8)) { $h[[string]$r.'마을'] = @([double]::Parse($r.'위도', $inv), [double]::Parse($r.'경도', $inv)) }
    }
    return $h
}

function Get-AddrFromName([string]$path) {
    $b = [IO.Path]::GetFileNameWithoutExtension($path)
    if ($b -match '^(?:닫기\s+)?(?<a>[가-힣].*?\d) \(\d+\)') { return $matches['a'] }
    return ''
}

# ---------------- 메뉴 1: 분석 -> 배정표.csv ----------------
function Invoke-Analyze([string]$root) {
    $sched = @(Read-Schedule)
    $idx = @(Update-Index $root)
    $centers = Read-Centers
    $old = @(); $keepDates = @{}
    if (Test-Path -LiteralPath $planFile) {
        $old = @(Import-Csv -LiteralPath $planFile -Encoding UTF8)
        foreach ($g in ($old | Group-Object '일자')) {
            if (@($g.Group | Where-Object { $_.'상태' -notin @('확정', '제외') }).Count -eq 0) { $keepDates[$g.Name] = @($g.Group) }
        }
        Copy-Item -LiteralPath $planFile -Destination (Join-Path $work ('배정표_이전_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.csv'))
    }
    $byDate = @{}; $noGps = @{}
    foreach ($r in $idx) {
        $d = ([string]$r.Taken).Substring(0, 10)
        if ($r.Status -eq 'GPS있음') {
            if (-not $byDate.ContainsKey($d)) { $byDate[$d] = New-Object System.Collections.Generic.List[object] }
            $byDate[$d].Add([pscustomobject]@{ Path = $r.Path; Taken = $r.Taken; La = [double]::Parse($r.Lat, $inv); Lo = [double]::Parse($r.Lon, $inv) })
        } else { $noGps[$d] = 1 + [int]$noGps[$d] }
    }
    $out = New-Object System.Collections.Generic.List[object]; $stat = @{}
    foreach ($day in $sched) {
        if ($keepDates.ContainsKey($day.Date)) { foreach ($r in $keepDates[$day.Date]) { $out.Add($r) }; $stat['확정유지'] = 1 + [int]$stat['확정유지']; continue }
        $names = @($day.Names); $n = $names.Count
        $ph = if ($byDate.ContainsKey($day.Date)) { $byDate[$day.Date].ToArray() } else { @() }
        if ($ph.Count -eq 0) {
            $k = 0; foreach ($nm in $names) { $k++; $out.Add([pscustomobject]@{ '일자' = $day.Date; '순서' = $k; '마을' = $nm; '상태' = '사진없음'; '사진수' = 0; '촬영시각' = ''; '위도' = ''; '경도' = ''; '주소' = ''; '대표사진' = '' }) }
            $stat['사진없음'] = 1 + [int]$stat['사진없음']; continue
        }
        $cl0 = Get-Clusters $ph $n
        $cl = @($cl0 | Sort-Object { ($_.M | Sort-Object Taken | Select-Object -First 1).Taken })
        # 이름 배정: (1) 마을 중심좌표 가까운 순 (2) 남은 것은 일정 목록 순서대로(추정)
        $nameOf = @{}; $how = @{}; $usedN = @{}
        if ($n -eq 1) { $nameOf[0] = $names[0]; $how[0] = '단일마을'; $usedN[$names[0]] = 1 }
        else {
            $pairs = @()
            for ($ci = 0; $ci -lt $cl.Count; $ci++) { foreach ($nm in $names) { if ($centers.ContainsKey($nm)) {
                $pairs += [pscustomobject]@{ C = $ci; N = $nm; D = (Get-DistM $cl[$ci].La $cl[$ci].Lo $centers[$nm][0] $centers[$nm][1]) } } } }
            foreach ($p in ($pairs | Sort-Object D)) {
                if ($p.D -gt $MaxCenterM) { break }
                if ($nameOf.ContainsKey($p.C) -or $usedN.ContainsKey($p.N)) { continue }
                $nameOf[$p.C] = $p.N; $how[$p.C] = '중심좌표'; $usedN[$p.N] = 1
            }
            $left = @($names | Where-Object { -not $usedN.ContainsKey($_) }); $li = 0
            for ($ci = 0; $ci -lt $cl.Count; $ci++) {
                if ($nameOf.ContainsKey($ci)) { continue }
                if ($li -lt $left.Count) { $nameOf[$ci] = $left[$li]; $usedN[$left[$li]] = 1; $li++; $how[$ci] = if ($cl.Count -eq $n) { '추정(목록순서)' } else { '확인필요' } }
                else { $nameOf[$ci] = ''; $how[$ci] = '확인필요' }
            }
        }
        $k = 0
        for ($ci = 0; $ci -lt $cl.Count; $ci++) {
            $c = $cl[$ci]; $k++
            $rep = $null; $bd = 1e12
            foreach ($p in $c.M) { $d = Get-DistM $c.La $c.Lo $p.La $p.Lo; if ($d -lt $bd) { $bd = $d; $rep = $p } }
            $first = ($c.M | Sort-Object Taken | Select-Object -First 1).Taken
            $out.Add([pscustomobject]@{ '일자' = $day.Date; '순서' = $k; '마을' = $nameOf[$ci]; '상태' = $how[$ci]; '사진수' = $c.M.Count
                '촬영시각' = $first.Substring(11, 5); '위도' = $c.La.ToString('F6', $inv); '경도' = $c.Lo.ToString('F6', $inv)
                '주소' = (Get-AddrFromName $rep.Path); '대표사진' = $rep.Path })
            $stat[$how[$ci]] = 1 + [int]$stat[$how[$ci]]
        }
        foreach ($nm in $names) { if (-not $usedN.ContainsKey($nm)) { $k++; $out.Add([pscustomobject]@{ '일자' = $day.Date; '순서' = $k; '마을' = $nm; '상태' = '사진없음'; '사진수' = 0; '촬영시각' = ''; '위도' = ''; '경도' = ''; '주소' = ''; '대표사진' = '' }); $stat['사진없음'] = 1 + [int]$stat['사진없음'] } }
    }
    Write-Csv $out @('일자', '순서', '마을', '상태', '사진수', '촬영시각', '위도', '경도', '주소', '대표사진') $planFile
    Write-Host ''
    Write-Host "[분석 완료] 일정 $($sched.Count)일 -> 배정표 $($out.Count)줄" -ForegroundColor Green
    foreach ($k in ($stat.Keys | Sort-Object)) { Write-Host ("    {0}: {1}" -f $k, $stat[$k]) }
    Write-Host "  GPS 없는 사진이 있는 날: $($noGps.Count)일 (분석에서 제외됨)"
    Write-Host ''
    Write-Host "다음: Excel로 열어 확인  ->  $planFile" -ForegroundColor Yellow
    Write-Host '  - [상태]가 추정/확인필요/사진없음인 줄만 [마을]·[대표사진]을 고치고, 맞는 줄은 상태를 "확정"으로 바꾸세요.'
    Write-Host '  - 지우고 싶은 줄은 [대표사진]을 비우면 문서에서 빠집니다. [순서]를 바꾸면 사진 배치 순서가 바뀝니다.'
}

# ---------------- 메뉴 3: 마을 중심좌표 갱신 ----------------
function Invoke-Centers {
    if (-not (Test-Path -LiteralPath $planFile)) { throw '배정표.csv 가 없습니다. 먼저 1번을 실행하세요.' }
    $rows = @(Import-Csv -LiteralPath $planFile -Encoding UTF8 | Where-Object { $_.'마을' -and $_.'위도' -and ($_.'상태' -in @('확정', '단일마을')) })
    $out = @()
    foreach ($g in ($rows | Group-Object '마을' | Sort-Object Name)) {
        $la = Get-Median @($g.Group | ForEach-Object { [double]::Parse($_.'위도', $inv) })
        $lo = Get-Median @($g.Group | ForEach-Object { [double]::Parse($_.'경도', $inv) })
        $out += [pscustomobject]@{ '마을' = $g.Name; '위도' = $la.ToString('F6', $inv); '경도' = $lo.ToString('F6', $inv); '표본수' = $g.Count }
    }
    Write-Csv $out @('마을', '위도', '경도', '표본수') $centerFile
    Write-Host "마을 중심좌표 $($out.Count)곳 저장: $centerFile" -ForegroundColor Green
    Write-Host '  (1번을 다시 실행하면 이 좌표로 마을을 더 정확히 배정합니다. 확정한 날은 그대로 유지됩니다)'
}

# ---------------- 사진 줄이기 (EXIF 회전 반영) ----------------
function Get-JpegSize([string]$path) {
    $b = [IO.File]::ReadAllBytes($path); $i = 2
    while ($i + 9 -lt $b.Length) {
        if ($b[$i] -ne 0xFF) { $i++; continue }
        $m = $b[$i + 1]
        if ($m -ge 0xC0 -and $m -le 0xCF -and $m -ne 0xC4 -and $m -ne 0xC8 -and $m -ne 0xCC) {
            return @([int]($b[$i + 7] * 256 + $b[$i + 8]), [int]($b[$i + 5] * 256 + $b[$i + 6]))   # w, h
        }
        $i += 2 + [int]($b[$i + 2] * 256 + $b[$i + 3])
    }
    throw "JPEG 크기를 읽지 못했습니다: $path"
}
function Get-PathHash([string]$p) {
    return [BitConverter]::ToString((New-Object Security.Cryptography.SHA1Managed).ComputeHash($utf8.GetBytes($p))).Replace('-', '').Substring(0, 16)
}
function Save-Thumb([string]$src, [string]$dst, [int]$px = 0) {
    if ($px -le 0) { $px = $ThumbPx }
    if (Test-Path -LiteralPath $dst) { return }
    if (-not $script:canDraw) { Copy-Item -LiteralPath $src -Destination $dst -Force; return }
    Save-ThumbGdi $src $dst $px
}
function Save-ThumbGdi([string]$src, [string]$dst, [int]$px) {
    $fs = $null; $img = $null; $bmp = $null; $g = $null
    try {
        $fs = [IO.File]::Open($src, 'Open', 'Read', 'ReadWrite')
        $img = [System.Drawing.Image]::FromStream($fs, $false, $false)
        if ($img.PropertyIdList -contains 274) {
            switch ([int]$img.GetPropertyItem(274).Value[0]) {
                3 { $img.RotateFlip('Rotate180FlipNone') } 6 { $img.RotateFlip('Rotate90FlipNone') } 8 { $img.RotateFlip('Rotate270FlipNone') } }
        }
        $sc = [Math]::Min(1.0, $px / [double][Math]::Max($img.Width, $img.Height))
        $w = [int][Math]::Max(1, [Math]::Round($img.Width * $sc)); $h = [int][Math]::Max(1, [Math]::Round($img.Height * $sc))
        $bmp = New-Object System.Drawing.Bitmap($w, $h)
        $g = [System.Drawing.Graphics]::FromImage($bmp); $g.InterpolationMode = 'HighQualityBicubic'; $g.DrawImage($img, 0, 0, $w, $h)
        $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
        $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
        $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]85)
        $bmp.Save($dst, $codec, $ep)
    } catch {
        Copy-Item -LiteralPath $src -Destination $dst -Force      # 실패하면 원본 그대로 (회전/축소 없음)
    } finally { if ($g) { $g.Dispose() }; if ($bmp) { $bmp.Dispose() }; if ($img) { $img.Dispose() }; if ($fs) { $fs.Dispose() } }
}

# ---------------- 메뉴 2: docx 만들기 ----------------
function Get-Grid([int]$n) {          # 사진 수 -> (행, 열). 최대 5x5
    if ($n -le 1) { return @(1, 1) } if ($n -eq 2) { return @(2, 1) } if ($n -le 4) { return @(2, 2) }
    if ($n -le 6) { return @(3, 2) } if ($n -le 8) { return @(4, 2) } if ($n -eq 9) { return @(3, 3) }
    if ($n -le 12) { return @(4, 3) } if ($n -le 16) { return @(4, 4) } if ($n -le 20) { return @(5, 4) }
    return @(5, 5)
}
function Run-Xml([string]$text, [int]$halfPt, [bool]$bold) {
    $b = if ($bold) { '<w:b/>' } else { '' }
    return '<w:r><w:rPr><w:rFonts w:ascii="' + $FontName + '" w:hAnsi="' + $FontName + '" w:eastAsia="' + $FontName + '" w:cs="' + $FontName + '"/>' + $b + '<w:sz w:val="' + $halfPt + '"/></w:rPr><w:t xml:space="preserve">' + (Esc-Xml $text) + '</w:t></w:r>'
}
function Invoke-BuildDoc {
    if (-not (Test-Path -LiteralPath $planFile)) { throw '배정표.csv 가 없습니다. 먼저 1번을 실행하세요.' }
    $sched = @(Read-Schedule); $namesOf = @{}; foreach ($d in $sched) { $namesOf[$d.Date] = $d.Names }
    $plan = @(Import-Csv -LiteralPath $planFile -Encoding UTF8)
    [void][IO.Directory]::CreateDirectory($thumbDir)
    $media = New-Object System.Collections.Generic.List[object]    # @{Id; Entry; File}
    $body = New-Object System.Text.StringBuilder
    $pageNo = 0; $imgNo = 0; $skipped = 0
    $days = @($plan | Group-Object '일자' | Sort-Object Name)
    foreach ($g in $days) {
        $items = @($g.Group | Where-Object { $_.'상태' -ne '제외' -and $_.'대표사진' -and (Test-Path -LiteralPath $_.'대표사진') } | Sort-Object { [int]$_.'순서' })
        $skipped += @($g.Group).Count - $items.Count
        if ($items.Count -eq 0) { Write-Host "  $($g.Name): 넣을 사진이 없어 건너뜀" -ForegroundColor Yellow; continue }
        $pageNo++
        if ($items.Count -gt 25) { Write-Host "  $($g.Name): 사진이 25장을 넘어 앞의 25장만 넣습니다" -ForegroundColor Yellow; $items = @($items | Select-Object -First 25) }
        # 사진 비율을 먼저 읽는다
        $pics = @($items | ForEach-Object {
            $tp = Join-Path $thumbDir ((Get-PathHash $_.'대표사진') + '.jpg'); Save-Thumb $_.'대표사진' $tp
            $z = Get-JpegSize $tp; [pscustomobject]@{ Tp = $tp; W = [double]$z[0]; H = [double]$z[1] } })
        # 배치: 사진을 순서대로 여러 줄로 나누고, 각 줄은 가로를 꽉 채워(한 줄 안의 사진은 높이를 같게) 늘린다.
        #  줄 수/줄별 장수를 바꿔 가며 사진 면적 합이 가장 큰 배치를 고른다. (3장이면 2장+1장: 혼자 있는 줄은 가로 전체를 사용)
        #  줄끼리 높이 차이가 $MaxRatio 배를 넘으면 감점해서 너무 들쭉날쭉한 배치는 피한다.
        $n = $pics.Count; $fullMm = 180.0; $tblH = 234.0; $capMm = 10.0; $padMm = 4.0; $MaxRatio = 2.1; $best = $null
        foreach ($nRows in 1..([Math]::Min($n, 9))) {
            $base = [int][Math]::Floor($n / $nRows); $ex = $n - $base * $nRows
            if (($base + [int]($ex -gt 0)) -gt 5) { continue }
            for ($mask = [int][Math]::Pow(2, $nRows) - 1; $mask -ge 0; $mask--) {
                $pc = 0; for ($bt = 0; $bt -lt $nRows; $bt++) { if (($mask -shr $bt) -band 1) { $pc++ } }
                if ($pc -ne $ex) { continue }
                $sizes = @(); for ($r = 0; $r -lt $nRows; $r++) { $sizes += ($base + (($mask -shr ($nRows - 1 - $r)) -band 1)) }
                $hs = @(); $i0 = 0
                foreach ($kk in $sizes) {
                    $sa = 0.0; for ($j = $i0; $j -lt $i0 + $kk; $j++) { $sa += $pics[$j].W / $pics[$j].H }
                    $hs += (($fullMm - $kk * $padMm) / $sa); $i0 += $kk
                }
                $sumH = ($hs | Measure-Object -Sum).Sum
                $f = [Math]::Min(1.0, ($tblH - $nRows * $capMm) / $sumH); if ($f -le 0) { continue }
                $area = 0.0; $i0 = 0
                for ($r = 0; $r -lt $nRows; $r++) {
                    $hh = $hs[$r] * $f
                    for ($j = $i0; $j -lt $i0 + $sizes[$r]; $j++) { $area += $hh * $hh * $pics[$j].W / $pics[$j].H }
                    $i0 += $sizes[$r]
                }
                $ratio = ($hs | Measure-Object -Maximum).Maximum / ($hs | Measure-Object -Minimum).Minimum
                if ($ratio -gt $MaxRatio) { $area *= [Math]::Pow($MaxRatio / $ratio, 2) }
                if ($null -eq $best -or $area -gt ($best.Area * 1.02)) { $best = [pscustomobject]@{ Sizes = $sizes; Hs = $hs; F = $f; Area = $area } }
            }
        }
        $pb = if ($pageNo -gt 1) { '<w:pageBreakBefore/>' } else { '' }
        $vn = @($g.Group | Sort-Object { [int]$_.'순서' } | ForEach-Object { $_.'마을' } | Where-Object { $_ } | Select-Object -Unique)  # 배정표의 카드 순서대로
        if ($namesOf.ContainsKey($g.Name)) { foreach ($nm in $namesOf[$g.Name]) { if ($vn -notcontains $nm) { $vn += $nm } } }   # 카드에 없는 일정상 마을은 뒤에
        [void]$body.Append('<w:p><w:pPr>' + $pb + '<w:jc w:val="center"/><w:spacing w:before="0" w:after="120"/></w:pPr>' + (Run-Xml $g.Name 48 $true) + '</w:p>')
        [void]$body.Append('<w:p><w:pPr><w:spacing w:before="0" w:after="160"/></w:pPr>' + (Run-Xml ('출장마을 : ' + ($vn -join ', ')) 26 $true) + '</w:p>')
        $i0 = 0
        for ($r = 0; $r -lt $best.Sizes.Count; $r++) {
            $kk = $best.Sizes[$r]; $hh = $best.Hs[$r] * $best.F
            $wsMm = @(); for ($c = 0; $c -lt $kk; $c++) { $wsMm += ($pics[$i0 + $c].W / $pics[$i0 + $c].H * $hh) }
            $cellTw = @($wsMm | ForEach-Object { [int][Math]::Floor(($_ + $padMm) * 56.6929) }); $tw = ($cellTw | Measure-Object -Sum).Sum
            [void]$body.Append('<w:tbl><w:tblPr><w:tblW w:w="' + $tw + '" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>' +
                (('top', 'left', 'bottom', 'right', 'insideH', 'insideV' | ForEach-Object { '<w:' + $_ + ' w:val="nil"/>' }) -join '') +
                '</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' +
                (($cellTw | ForEach-Object { '<w:gridCol w:w="' + $_ + '"/>' }) -join '') + '</w:tblGrid>')
            [void]$body.Append('<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="' + [int](($hh + $capMm) * 56.6929) + '" w:hRule="atLeast"/></w:trPr>')
            for ($c = 0; $c -lt $kk; $c++) {
                $k = $i0 + $c
                [void]$body.Append('<w:tc><w:tcPr><w:tcW w:w="' + $cellTw[$c] + '" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>')
                $it = $items[$k]; $imgNo++
                $tp = $pics[$k].Tp; $cx = [int64]($wsMm[$c] * 36000); $cy = [int64]($hh * 36000)
                $rid = 'rIdImg' + $imgNo; $media.Add([pscustomobject]@{ Id = $rid; Entry = ('word/media/img' + $imgNo + '.jpg'); File = $tp })
                    [void]$body.Append('<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="40"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + $cx + '" cy="' + $cy + '"/><wp:docPr id="' + $imgNo + '" name="사진 ' + $imgNo + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + $imgNo + '" name="img' + $imgNo + '.jpg"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + $rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + $cx + '" cy="' + $cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
                $cap = if ($it.'마을') { $it.'마을' } else { '(마을 미정)' }
                [void]$body.Append('<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="0"/></w:pPr>' + (Run-Xml $cap 22 $false) + '</w:p>')
                [void]$body.Append('</w:tc>')
            }
            [void]$body.Append('</w:tr></w:tbl>')
            [void]$body.Append('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>')
            $i0 += $kk
        }
    }
    if ($pageNo -eq 0) { throw '문서에 넣을 사진이 없습니다. 배정표.csv의 [대표사진]을 확인하세요.' }
    $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
    $doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ' + $ns + '><w:body>' + $body.ToString() +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" w:header="400" w:footer="400" w:gutter="0"/></w:sectPr></w:body></w:document>'
    $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        (($media | ForEach-Object { '<Relationship Id="' + $_.Id + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/' + (Split-Path -Leaf $_.Entry) + '"/>' }) -join '') + '</Relationships>'
    $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    $root = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    $outPath = Join-Path $work ('현장사진일지_' + (Get-Date -Format 'yyyyMMdd_HHmm') + '.docx')
    $zip = [IO.Compression.ZipFile]::Open($outPath, 'Create')
    try {
        foreach ($e in @(@('[Content_Types].xml', $ct), @('_rels/.rels', $root), @('word/document.xml', $doc), @('word/_rels/document.xml.rels', $rels))) {
            $en = $zip.CreateEntry($e[0]); $st = $en.Open(); $bt = $utf8.GetBytes($e[1]); $st.Write($bt, 0, $bt.Length); $st.Dispose()
        }
        foreach ($m in $media) { [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $m.File, $m.Entry) }
    } finally { $zip.Dispose() }
    Write-Host ''
    Write-Host "완료: $pageNo 일 / 사진 $imgNo 장 -> $outPath" -ForegroundColor Green
    if ($skipped -gt 0) { Write-Host "  사진이 비어 있어 뺀 줄 $skipped" }
    Write-Host '  한글에서 열어 확인하세요. (필요하면 hwp로 저장)'
}

# ---------------- 메뉴 4: 검토 화면 (사진 보면서 대표사진 고르기) ----------------
$script:rvPaths = New-Object System.Collections.Generic.List[string]
$script:rvIds = @{}
$script:rvTaken = @{}
function Get-PhotoId([string]$p) {
    if (-not $script:rvIds.ContainsKey($p)) { $script:rvIds[$p] = $script:rvPaths.Count; $script:rvPaths.Add($p) }
    return [int]$script:rvIds[$p]
}
function Send-Bytes($ctx, [byte[]]$bytes, [string]$type, [bool]$cache = $false) {
    $ctx.Response.ContentType = $type
    if ($cache) { $ctx.Response.AddHeader('Cache-Control', 'max-age=86400') }
    $ctx.Response.ContentLength64 = $bytes.Length
    $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $ctx.Response.OutputStream.Close()
}
$reviewHtml = @'
<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>현장 사진일지 검토</title>
<style>
body{font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;margin:0;background:#f3f4f6;color:#222;font-size:15px}
#bar{position:sticky;top:0;z-index:10;background:#fff;border-bottom:1px solid #ccc;padding:8px 14px;display:flex;gap:14px;align-items:center;flex-wrap:wrap}
#bar b{font-size:16px} button{cursor:pointer;border:1px solid #888;background:#fff;border-radius:4px;padding:3px 9px;font-size:13px}
button.primary{background:#1565c0;color:#fff;border-color:#1565c0;font-weight:bold;padding:5px 16px}
#msg{font-size:13px} .dirty{color:#c62828;font-weight:bold} .ok{color:#2e7d32}
.day{background:#fff;margin:10px 8px;border:1px solid #ccc;border-radius:6px;padding:10px 12px}
.dh{display:flex;gap:12px;align-items:center;flex-wrap:wrap;margin-bottom:8px}
.dh h3{margin:0;font-size:20px} .names{color:#555}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,42rem),1fr));gap:12px}
.card{border:2px solid #ddd;border-radius:6px;padding:6px;background:#fafafa}
.card.active{border-color:#1565c0;background:#eef5ff} .card.ex{opacity:.45}
.card.dup{border-color:#e53935}
.ch{display:flex;gap:4px;align-items:center;margin-bottom:4px}
.ch select{flex:1;min-width:0;font-size:14px;font-weight:bold}
.badge{font-size:11px;padding:1px 6px;border-radius:9px;background:#ddd;white-space:nowrap}
.b-확정{background:#c8e6c9;color:#1b5e20}.b-추정목록순서,.b-확인필요,.b-사진없음{background:#ffe0b2;color:#e65100}.b-중심좌표,.b-단일마을{background:#bbdefb;color:#0d47a1}.b-제외{background:#ccc}
.body{display:grid;grid-template-columns:minmax(0,3fr) minmax(0,2fr);gap:8px;align-items:start}
.left{min-width:0}
.big{width:100%;aspect-ratio:4/3;max-height:65vh;object-fit:contain;background:#222;display:block;border-radius:3px;cursor:zoom-in}
.nop{width:100%;aspect-ratio:4/3;max-height:65vh;display:flex;align-items:center;justify-content:center;background:#e0e0e0;color:#666;border-radius:3px;text-align:center}
.meta{font-size:13px;color:#555;margin:3px 0;word-break:break-all}
.strip{display:grid;grid-template-columns:repeat(auto-fill,minmax(5.5rem,1fr));gap:4px;max-height:65vh;overflow-y:auto;align-content:start}
.strip button{grid-column:1/-1}
@media (max-width:700px){.body{grid-template-columns:1fr}.strip{max-height:none}}
.th{width:100%;aspect-ratio:4/3;height:auto;box-sizing:border-box;object-fit:cover;display:block;border:3px solid transparent;border-radius:3px;cursor:pointer;background:#ccc}
.th.sel{border-color:#e53935} .th.used{opacity:.4}
.row2{display:flex;gap:8px;align-items:center;font-size:12px;margin-top:4px;flex-wrap:wrap}
details{margin-top:8px} summary{cursor:pointer;color:#1565c0}
.all{display:grid;grid-template-columns:repeat(auto-fill,minmax(7rem,1fr));gap:6px;margin-top:6px}
.all div{font-size:10px;text-align:center;color:#555}
.warn{color:#c62828;font-size:12px}
</style></head><body>
<div id="bar"><b>현장 사진일지 검토</b>
<button class="primary" onclick="save()">저장</button><span id="msg"></span>
<label><input type="checkbox" id="onlyOpen" onchange="render()"> 확정 안 된 날만 보기</label>
<span style="color:#666">카드를 클릭해 선택 → 아래 후보 사진(또는 '이 날 전체 사진')을 클릭하면 대표사진이 바뀝니다. 큰 사진을 클릭하면 크게 봅니다.</span></div>
<div id="days">불러오는 중...</div>
<script>
var D=null,tok='',active=null,dirty=false;
function $(i){return document.getElementById(i);}
function arr(x){return Array.isArray(x)?x:(x==null?[]:[x]);}
function h(tag,p,kids){var e=document.createElement(tag);for(var k in (p||{})){if(k==='text'){e.textContent=p[k];}else if(k==='cls'){e.className=p[k];}else if(k.slice(0,2)==='on'){e[k]=p[k];}else{e.setAttribute(k,p[k]);}}arr(kids).forEach(function(c){if(c){e.appendChild(c);}});return e;}
function setDirty(v){dirty=v;var m=$('msg');if(v){m.className='dirty';m.textContent='● 저장 안 된 변경이 있습니다';}}
window.onbeforeunload=function(){return dirty?'저장하지 않은 변경이 있습니다.':undefined;};
fetch('/data.json').then(function(r){return r.json();}).then(function(d){
  D=d;tok=d.token;
  D.days.forEach(function(day){day.names=arr(day.names);day.all=arr(day.all);day.rows=arr(day.rows);
    day.rows.forEach(function(r){r.cands=arr(r.cands);r.orig=r.state;r.show=12;});});
  render();
}).catch(function(e){$('days').textContent='데이터를 불러오지 못했습니다: '+e;});

function villageList(day){var v=[];day.rows.forEach(function(r){if(r.village&&v.indexOf(r.village)<0){v.push(r.village);}});day.names.forEach(function(n){if(v.indexOf(n)<0){v.push(n);}});return v;}
function isDone(day){return day.rows.every(function(r){return r.state==='확정'||r.excluded;});}
function render(){
  var box=$('days');box.innerHTML='';
  D.days.forEach(function(day,di){
    if($('onlyOpen').checked&&isDone(day)){return;}
    var sec=h('div',{cls:'day',id:'day'+di});box.appendChild(sec);fillDay(sec,day,di);
  });
}
function renderDay(di){
  var day=D.days[di],sec=$('day'+di),sx=window.pageXOffset,sy=window.pageYOffset,st=0,ai=day.rows.indexOf(active);
  var oc=sec.querySelectorAll('.card')[ai],os=oc&&oc.querySelector('.strip');if(os){st=os.scrollTop;}
  sec.innerHTML='';fillDay(sec,day,di);
  var nc=sec.querySelectorAll('.card')[ai],ns=nc&&nc.querySelector('.strip');if(ns){ns.scrollTop=st;}
  window.scrollTo(sx,sy);
}
function fillDay(sec,day,di){
  var done=isDone(day);
  sec.appendChild(h('div',{cls:'dh'},[
    h('h3',{text:day.date+(done?'  ✔':'')}),
    h('span',{cls:'names',text:'출장마을: '+(villageList(day).join(', ')||'-')}),
    h('button',{text:'이 날 모두 확정',onclick:function(){day.rows.forEach(function(r){if(!r.excluded&&r.rep>=0){r.state='확정';}});setDirty(true);renderDay(di);}}),
    h('button',{text:'+ 카드 추가',onclick:function(){day.rows.push({rid:-1,village:'',state:'확인필요',rep:-1,cands:[],time:'',addr:'',n:0,excluded:false,orig:'확인필요',show:12});setDirty(true);renderDay(di);}})
  ]));
  var cards=h('div',{cls:'cards'});sec.appendChild(cards);
  var cnt={};day.rows.forEach(function(r){if(!r.excluded&&r.village){cnt[r.village]=(cnt[r.village]||0)+1;}});
  day.rows.forEach(function(r,ri){cards.appendChild(card(day,di,r,ri,cnt));});
  var det=h('details');det.appendChild(h('summary',{text:'이 날 전체 사진 '+day.all.length+'장 (시간순)'}));
  var all=h('div',{cls:'all'});
  det.addEventListener('toggle',function(){if(det.open&&!all.hasChildNodes()){day.all.forEach(function(p){
    all.appendChild(h('div',{},[h('img',{cls:'th',loading:'lazy',src:'/t/'+p.i,title:p.t,onclick:function(){pick(day,di,p.i);}}),h('div',{text:p.t})]));});}});
  det.appendChild(all);sec.appendChild(det);
}
function card(day,di,r,ri,cnt){
  var c=h('div',{cls:'card'+(r===active?' active':'')+(r.excluded?' ex':'')+((r.village&&cnt[r.village]>1&&!r.excluded)?' dup':'')});
  c.onclick=function(){if(active!==r){active=r;renderDay(di);}};
  var sel=h('select',{onchange:function(){r.village=this.value;setDirty(true);renderDay(di);}});
  var opts=['']; day.names.forEach(function(n){opts.push(n);}); if(r.village&&opts.indexOf(r.village)<0){opts.push(r.village);}
  opts.forEach(function(n){var o=h('option',{value:n,text:n||'(마을 미정)'});if(n===r.village){o.selected=true;}sel.appendChild(o);});
  c.appendChild(h('div',{cls:'ch'},[sel,
    h('span',{cls:'badge b-'+r.state.replace(/[()]/g,'').replace('목록순서','목록순서'),text:r.state}),
    h('button',{text:'▲',onclick:function(e){e.stopPropagation();if(ri>0){var t=day.rows[ri-1];day.rows[ri-1]=r;day.rows[ri]=t;setDirty(true);renderDay(di);}}}),
    h('button',{text:'▼',onclick:function(e){e.stopPropagation();if(ri<day.rows.length-1){var t=day.rows[ri+1];day.rows[ri+1]=r;day.rows[ri]=t;setDirty(true);renderDay(di);}}})]));
  var left=h('div',{cls:'left'}),right=h('div',{cls:'strip'});
  if(r.rep>=0){left.appendChild(h('img',{cls:'big',src:'/b/'+r.rep,onclick:function(e){e.stopPropagation();window.open('/b/'+r.rep);}}));}
  else{left.appendChild(h('div',{cls:'nop',text:(r.state==='사진없음'?'자동 분석에서 이 마을의 사진 지점을 찾지 못했습니다\n카드를 클릭하고 오른쪽에서 사진을 고르세요':'대표사진 없음\n카드를 클릭하고 오른쪽에서 사진을 고르세요')}));}
  left.appendChild(h('div',{cls:'meta',text:[r.time,r.n?(r.n+'장 중'):'',r.addr].filter(Boolean).join(' · ')}));
  if(r.village&&cnt[r.village]>1&&!r.excluded){left.appendChild(h('div',{cls:'warn',text:'같은 마을 이름이 이 날 두 번 있습니다'}));}
  var strip=right,usedBy={};
  day.rows.forEach(function(o){if(o!==r&&!o.excluded&&o.rep>=0){usedBy[o.rep]=o.village||'다른 카드';}});
  r.cands.slice(0,r.show).forEach(function(id){strip.appendChild(h('img',{cls:'th'+(id===r.rep?' sel':'')+(usedBy[id]!==undefined?' used':''),title:(usedBy[id]!==undefined?'다른 카드('+usedBy[id]+')의 대표사진':''),loading:'lazy',src:'/t/'+id,onclick:function(e){e.stopPropagation();active=r;pick(day,di,id);}}));});
  c.appendChild(h('div',{cls:'body'},[left,right]));
  if(r.cands.length>r.show){right.appendChild(h('button',{text:'후보 더 보기 ('+(r.cands.length-r.show)+')',onclick:function(e){e.stopPropagation();r.show+=24;renderDay(di);}}));}
  var chk=h('input',{type:'checkbox'});chk.checked=(r.state==='확정');
  chk.onchange=function(){r.state=this.checked?'확정':(r.orig!=='확정'?r.orig:'확인필요');setDirty(true);renderDay(di);};
  var ex=h('input',{type:'checkbox'});ex.checked=r.excluded;
  ex.onchange=function(){r.excluded=this.checked;if(!r.excluded&&r.state==='제외'){r.state='확인필요';r.orig='확인필요';}setDirty(true);renderDay(di);};
  c.appendChild(h('div',{cls:'row2'},[h('label',{},[chk,document.createTextNode(' 확정')]),h('label',{},[ex,document.createTextNode(' 문서에서 제외')])]));
  return c;
}
function pick(day,di,id){
  if(!active||day.rows.indexOf(active)<0){alert('먼저 위의 마을 카드를 클릭해서 선택하세요.');return;}
  active.rep=id;active.excluded=false;if(active.cands.indexOf(id)<0){active.cands.unshift(id);}
  if(active.state==='사진없음'||active.state==='제외'){active.state='확인필요';active.orig='확인필요';}
  setDirty(true);renderDay(di);
  var sp=document.querySelector('.card.active .strip'),sl=sp&&sp.querySelector('.th.sel');
  if(sp&&sl){var ra=sl.getBoundingClientRect(),rb=sp.getBoundingClientRect();if(ra.top<rb.top){sp.scrollTop-=(rb.top-ra.top);}else if(ra.bottom>rb.bottom){sp.scrollTop+=(ra.bottom-rb.bottom);}}
}
document.addEventListener('keydown',function(e){
  if(!active||!D||['ArrowRight','ArrowLeft','ArrowDown','ArrowUp'].indexOf(e.key)<0){return;}
  var t=e.target&&e.target.tagName;if(t==='SELECT'||t==='TEXTAREA'||(t==='INPUT'&&e.target.type!=='checkbox')){return;}
  var di=-1;D.days.forEach(function(d,i){if(d.rows.indexOf(active)>=0){di=i;}});
  if(di<0||!active.cands.length){return;}
  e.preventDefault();
  var i=active.cands.indexOf(active.rep);
  var st=document.querySelector('.card.active .strip'),cols=1;
  if(st){cols=Math.max(1,getComputedStyle(st).gridTemplateColumns.split(' ').length);}
  var step=(e.key==='ArrowRight'||e.key==='ArrowLeft')?1:cols,fw=(e.key==='ArrowRight'||e.key==='ArrowDown');
  i=fw?Math.min(active.cands.length-1,i<0?0:i+step):Math.max(0,i<0?0:i-step);
  active.show=Math.max(active.show,i+1);pick(D.days[di],di,active.cands[i]);
});
function save(){
  var rows=[];
  D.days.forEach(function(day){day.rows.forEach(function(r,k){rows.push({rid:r.rid,date:day.date,order:k+1,village:r.village,state:r.state,rep:r.rep,excluded:r.excluded});});});
  var m=$('msg');m.className='';m.textContent='저장 중...';
  fetch('/save',{method:'POST',body:JSON.stringify({token:tok,rows:rows})}).then(function(r){return r.json();}).then(function(res){
    if(!res.ok){m.className='dirty';m.textContent='저장 실패: '+res.msg;return;}
    var n=0;D.days.forEach(function(day){day.rows.forEach(function(r){r.rid=n++;});});
    dirty=false;var t=new Date();m.className='ok';m.textContent='✔ 저장됨 '+t.toTimeString().slice(0,8)+' ('+res.n+'줄)';
  }).catch(function(){m.className='dirty';m.textContent='저장 실패: PowerShell 창이 닫혔는지 확인하세요.';});
}
</script></body></html>

'@

function Invoke-Review {
    if (-not (Test-Path -LiteralPath $planFile)) { throw '배정표.csv 가 없습니다. 먼저 1번을 실행하세요.' }
    if (-not (Test-Path -LiteralPath $indexFile)) { throw 'photo_index.csv 가 없습니다. 먼저 1번을 실행하세요.' }
    $sched = @(Read-Schedule); $namesOf = @{}; foreach ($d in $sched) { $namesOf[$d.Date] = $d.Names }
    $plan = @(Import-Csv -LiteralPath $planFile -Encoding UTF8)
    Write-Host '사진 목록 정리 중...' -ForegroundColor Cyan
    $byDate = @{}; $missing = 0
    foreach ($r in @(Import-Csv -LiteralPath $indexFile -Encoding UTF8)) {
        if ($r.Status -ne 'GPS있음') { continue }
        $d = ([string]$r.Taken).Substring(0, 10)
        if (-not $namesOf.ContainsKey($d)) { continue }
        if (-not (Test-Path -LiteralPath $r.Path)) { $missing++; continue }
        if (-not $byDate.ContainsKey($d)) { $byDate[$d] = New-Object System.Collections.Generic.List[object] }
        $id = Get-PhotoId $r.Path; $script:rvTaken[$id] = ([string]$r.Taken).Substring(11, 5)
        $byDate[$d].Add([pscustomobject]@{ I = $id; T = $script:rvTaken[$id]; Taken = $r.Taken; La = [double]::Parse($r.Lat, $inv); Lo = [double]::Parse($r.Lon, $inv) })
    }
    if ($missing -gt 0) { Write-Host "  (파일 이름이 바뀌었거나 없는 사진 $($missing)장은 제외 - 이름을 바꿨다면 1번을 다시 실행하세요)" -ForegroundColor Yellow }
    $days = New-Object System.Collections.Generic.List[object]
    foreach ($g in ($plan | Group-Object '일자' | Sort-Object Name)) {
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($pr in $g.Group) {
            $rid = [array]::IndexOf($plan, $pr)
            $rep = -1
            if ($pr.'대표사진' -and (Test-Path -LiteralPath $pr.'대표사진')) { $rep = Get-PhotoId $pr.'대표사진' }
            $cands = @()   # 후보 = 그날 찍은 모든 사진 (카드 지점에서 가까운 순. 좌표가 없는 카드는 촬영시각 순)
            if ($byDate.ContainsKey($g.Name)) {
                if ($pr.'위도') {
                    $la = [double]::Parse($pr.'위도', $inv); $lo = [double]::Parse($pr.'경도', $inv)
                    $cands = @($byDate[$g.Name].ToArray() | ForEach-Object { [pscustomobject]@{ I = $_.I; D = (Get-DistM $la $lo $_.La $_.Lo) } } |
                        Sort-Object D | ForEach-Object { $_.I })
                } else {
                    $cands = @($byDate[$g.Name].ToArray() | Sort-Object Taken | ForEach-Object { $_.I })
                }
            }
            if ($rep -ge 0 -and ($cands -notcontains $rep)) { $cands = @($rep) + $cands }
            $rows.Add(@{ rid = $rid; village = [string]$pr.'마을'; state = [string]$pr.'상태'; rep = $rep; cands = $cands
                time = [string]$pr.'촬영시각'; addr = [string]$pr.'주소'; n = [int]$pr.'사진수'; excluded = ($pr.'상태' -eq '제외') })
        }
        $all = @(); if ($byDate.ContainsKey($g.Name)) { $all = @($byDate[$g.Name].ToArray() | Sort-Object Taken | ForEach-Object { @{ i = $_.I; t = $_.T } }) }
        $nm = @(); if ($namesOf.ContainsKey($g.Name)) { $nm = @($namesOf[$g.Name]) }
        $days.Add(@{ date = $g.Name; names = $nm; rows = $rows.ToArray(); all = $all })
    }
    $token = [guid]::NewGuid().ToString('N')
    $dataBytes = $utf8.GetBytes((ConvertTo-Json -InputObject @{ token = $token; days = $days.ToArray() } -Depth 8 -Compress))
    $htmlBytes = $utf8.GetBytes($reviewHtml)

    $port = 8766
    $l = New-Object System.Net.HttpListener
    $l.Prefixes.Add("http://localhost:$port/")
    try { $l.Start() } catch { throw "검토 화면 주소(http://localhost:$port)를 열 수 없습니다. 이전 검토 창(PowerShell)이 열려 있으면 Enter로 닫고 다시 실행하세요." }
    [void][IO.Directory]::CreateDirectory($thumbDir)
    $backedUp = $false
    try {
        Write-Host ''
        Write-Host "검토 화면을 브라우저로 엽니다 (일 $($days.Count)일). 다 끝나면 화면의 [저장] 후, 이 창에서 Enter." -ForegroundColor Green
        if (-not $NoBrowser) { Start-Process -FilePath "http://localhost:$port/" }
        $task = $l.GetContextAsync()
        while ($true) {
            if ($task.AsyncWaitHandle.WaitOne(300)) {
                $ctx = $task.Result; $task = $l.GetContextAsync()
                try {
                    $path = $ctx.Request.Url.AbsolutePath
                    if ($path -eq '/') { Send-Bytes $ctx $htmlBytes 'text/html; charset=utf-8' }
                    elseif ($path -eq '/data.json') { Send-Bytes $ctx $dataBytes 'application/json; charset=utf-8' }
                    elseif ($path -match '^/([tb])/(\d+)$') {
                        $kind = $matches[1]; $id = [int]$matches[2]
                        if ($id -lt $script:rvPaths.Count) {
                            $px = if ($kind -eq 't') { 360 } else { 1400 }
                            $src = $script:rvPaths[$id]
                            $dst = Join-Path $thumbDir ((Get-PathHash $src) + '_' + $px + '.jpg')
                            Save-Thumb $src $dst $px
                            Send-Bytes $ctx ([IO.File]::ReadAllBytes($dst)) 'image/jpeg' $true
                        } else { $ctx.Response.StatusCode = 404; $ctx.Response.Close() }
                    }
                    elseif ($path -eq '/save' -and $ctx.Request.HttpMethod -eq 'POST') {
                        $res = '{"ok":false,"msg":"처리하지 못했습니다."}'
                        try {
                            $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
                            $raw = $sr.ReadToEnd(); $sr.Dispose()
                            $req = $raw | ConvertFrom-Json
                            if ([string]$req.token -ne $token) { throw '허용되지 않은 요청입니다. 화면을 새로고침하세요.' }
                            $newRows = New-Object System.Collections.Generic.List[object]
                            foreach ($x in @($req.rows)) {
                                $rid = [int]$x.rid
                                $b = if ($rid -ge 0 -and $rid -lt $plan.Count) { $plan[$rid] } else { [pscustomobject]@{ '사진수' = 0; '촬영시각' = ''; '위도' = ''; '경도' = ''; '주소' = ''; '대표사진' = '' } }
                                $rep = [int]$x.rep
                                $pth = ''; if ($rep -ge 0 -and $rep -lt $script:rvPaths.Count) { $pth = $script:rvPaths[$rep] }
                                $addr = [string]$b.'주소'; $tm = [string]$b.'촬영시각'
                                if ($pth -ne [string]$b.'대표사진') {
                                    $addr = Get-AddrFromName $pth
                                    if ($script:rvTaken.ContainsKey($rep)) { $tm = $script:rvTaken[$rep] }
                                }
                                $st = [string]$x.state; if ($x.excluded) { $st = '제외' }
                                $newRows.Add([pscustomobject]@{ '일자' = [string]$x.date; '순서' = [int]$x.order; '마을' = ([string]$x.village).Trim(); '상태' = $st
                                    '사진수' = $b.'사진수'; '촬영시각' = $tm; '위도' = $b.'위도'; '경도' = $b.'경도'; '주소' = $addr; '대표사진' = $pth })
                            }
                            if (-not $backedUp) { Copy-Item -LiteralPath $planFile -Destination (Join-Path $work ('배정표_이전_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.csv')); $backedUp = $true }
                            Write-Csv $newRows @('일자', '순서', '마을', '상태', '사진수', '촬영시각', '위도', '경도', '주소', '대표사진') $planFile
                            $plan = @(Import-Csv -LiteralPath $planFile -Encoding UTF8)
                            $res = '{"ok":true,"n":' + $newRows.Count + '}'
                            Write-Host "  (저장) 배정표 $($newRows.Count)줄  $(Get-Date -Format 'HH:mm:ss')" -ForegroundColor Green
                        } catch { $res = ConvertTo-Json -InputObject @{ ok = $false; msg = $_.Exception.Message } -Compress }
                        Send-Bytes $ctx ($utf8.GetBytes($res)) 'application/json; charset=utf-8'
                    }
                    else { $ctx.Response.StatusCode = 404; $ctx.Response.Close() }
                } catch { try { $ctx.Response.Abort() } catch { } }
            }
            $enter = $false
            try { if ([Console]::KeyAvailable) { if ([Console]::ReadKey($true).Key -eq 'Enter') { $enter = $true } } } catch { }
            if ($enter) { break }
        }
    } finally { try { $l.Stop(); $l.Close() } catch { } }
    Write-Host '검토 화면을 닫았습니다. 이제 2번으로 문서를 만드세요.'
}

# ====================== 메인 ======================
try {
    Write-Host ''
    Write-Host '=== 현장 사진일지 만들기 ===' -ForegroundColor Cyan
    Write-Host '  1  사진 분석 (일자·마을별 대표사진 고르기 -> 배정표.csv)'
    Write-Host '  2  일지 문서 만들기 (배정표.csv -> docx)'
    Write-Host '  3  마을 중심좌표 갱신 (확정한 배정표로 학습)'
    Write-Host '  4  검토 화면 (사진 보면서 대표사진·마을 고르기)'
    $m = if ($Menu) { $Menu } else { Read-Choice '번호' @('1', '2', '3', '4') }
    if ($m -eq '1') { Invoke-Analyze (Read-Folder $Folder) }
    elseif ($m -eq '2') { Invoke-BuildDoc }
    elseif ($m -eq '4') { Invoke-Review }
    else { Invoke-Centers }
}
catch {
    Write-Host ''
    Write-Host "오류: $($_.Exception.Message)" -ForegroundColor Red
    try { Write-Host "  (스크립트 $($_.InvocationInfo.ScriptLineNumber)번째 줄: $($_.InvocationInfo.Line.Trim()))" -ForegroundColor DarkGray } catch { }
}
