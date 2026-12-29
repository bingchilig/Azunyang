# 외란 복원 시험 (GIM6010-8 / GDS68, CANable 2.0 slcan, CAN 500k)
#
#   -Mode Check     듣기만 함. 모터에 프레임을 보내지 않음. 링크를 손으로 90도 돌려 각도 단위를 확인.
#   -Mode Simulate  장비 없이 가짜 모터로 전체 흐름 점검. COM 포트를 열지 않음.
#   -Mode Run       모터를 켬. -EnableMotor 가 없으면 거부함.
#
# 목표 자세 = 시작할 때의 자세. 링크를 지면에서 90도로 맞춘 뒤 시작해야 함.
# 설정은 저장하지 않으므로(Save_Configuration 미사용) 24V 전원을 껐다 켜면 원래대로 돌아감.
param(
  [ValidateSet('Check','Simulate','Run')][string]$Mode = 'Check',
  [switch]$EnableMotor,
  [string]$Port = 'COM3',
  [int]$Node = 1,
  [double]$GearRatio = 8.0,       # 위치 값이 모터축 기준이면 8, 출력축 기준이면 1
  [double]$TargetDeg = 90.0,      # 시작 자세를 몇 도로 표시할지
  [double]$CurrentLimit = 2.0,    # A (모터 상전류)
  [double]$VelLimitDeg = 180.0,   # 출력축 도/초
  [double]$MaxDevDeg = 45.0,      # 이보다 벗어나면 모터 끔
  [double]$Seconds = 30.0,
  [double]$BandDeg = 1.0,         # 도달, 정착 판정 폭
  [string]$OutDir = $PSScriptRoot
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture

# ---------- 프레임 ----------
function New-Frame([int]$cmd, [byte[]]$data) {
  $b = New-Object byte[] 8
  [Array]::Copy($data, $b, $data.Length)
  't{0:X3}8{1}' -f (($Node -shl 5) -bor $cmd), ([BitConverter]::ToString($b) -replace '-','')
}
function F32([double]$x) { ,[BitConverter]::GetBytes([single]$x) }
function U32([uint32]$x) { ,[BitConverter]::GetBytes($x) }

function ConvertFrom-Frame([string]$line) {
  if ($line -cnotmatch '^t([0-9A-Fa-f]{3})8([0-9A-Fa-f]{16})$') { return $null }
  $id = [Convert]::ToInt32($Matches[1],16); $h = $Matches[2]
  if (($id -shr 5) -ne $Node) { return $null }
  $b = New-Object byte[] 8
  for ($i=0; $i -lt 8; $i++) { $b[$i] = [Convert]::ToByte($h.Substring($i*2,2),16) }
  @{ Cmd = $id -band 0x1F; Bytes = $b }
}

# ---------- 통신: 실제 포트 또는 가짜 모터 ----------
$script:sp = $null; $script:buf = ''; $script:sent = New-Object Collections.Generic.List[string]
$script:clock = [Diagnostics.Stopwatch]::StartNew()
$script:sim = @{ T=0.0; X=40.79; V=0.0; State=1; Target=40.79; ILim=0.0; VLim=0.0; Iq=0.0; N=0; Hold=$null; Fault='' }

function Get-Now { if ($Mode -eq 'Simulate') { $script:sim.T } else { $script:clock.Elapsed.TotalSeconds } }

function Send-Line([string]$s) {
  $script:sent.Add($s)
  if ($Mode -ne 'Simulate') { $script:sp.Write("$s`r"); return }
  $f = ConvertFrom-Frame $s
  if ($null -eq $f) { return }
  switch ($f.Cmd) {
    0x07 { $script:sim.State = [BitConverter]::ToInt32($f.Bytes,0) }
    0x0C { $script:sim.Target = [BitConverter]::ToSingle($f.Bytes,0) }
    0x0F { $script:sim.VLim = [BitConverter]::ToSingle($f.Bytes,0); $script:sim.ILim = [BitConverter]::ToSingle($f.Bytes,4) }
  }
}

function Step-Sim {
  # 10 ms 진행. 12~13초에 사람이 +30도로 밀고 15초에 놓는 상황.
  $s = $script:sim; $dt = 0.001; $kt = 0.06; $J = 0.0012
  for ($k=0; $k -lt 10; $k++) {
    $s.T += $dt
    if ($s.State -eq 8) {
      $vr = [Math]::Max(-$s.VLim, [Math]::Min($s.VLim, 20*($s.Target-$s.X)))
      $s.Iq = [Math]::Max(-$s.ILim, [Math]::Min($s.ILim, 0.5*($vr-$s.V)))
    } else { $s.Iq = 0.0 }
    $tq = $kt*$s.Iq - 0.0005*$s.V
    if ($s.T -ge 12 -and $s.T -lt 15) {
      $goal = 40.79 + 30/360*8*[Math]::Min(1.0, $s.T-12)
      $tq += 2.0*($goal-$s.X) - 0.1*$s.V
    }
    $s.V += $tq/$J*$dt; $s.X += $s.V*$dt
  }
  $s.N++
}

function Read-Lines {
  if ($Mode -eq 'Simulate') {
    Step-Sim
    $s = $script:sim
    if ($s.Fault -eq 'silent' -and $s.T -gt 5) { return @() }
    $jit = 0.0001*($s.N % 3 - 1); if ($s.Fault -eq 'frozen') { $jit = 0.0 }
    $o = @(New-Frame 0x09 ([byte[]]((F32 ($s.X+$jit)) + (F32 $s.V))))
    if ($s.N % 10 -eq 0) {
      $err = 0; if ($s.Fault -eq 'error' -and $s.T -gt 5) { $err = 64 }
      $o += New-Frame 0x01 ([byte[]]((U32 $err) + [byte[]]@($s.State,0x80,0x1F,($s.N/10 -band 0xFF))))
    }
    if ($s.N % 2 -eq 0) { $o += New-Frame 0x14 ([byte[]]((F32 $s.Iq) + (F32 $s.Iq))) }
    return $o
  }
  Start-Sleep -Milliseconds 5
  $script:buf += $script:sp.ReadExisting()
  $parts = $script:buf -split "`r"
  $script:buf = $parts[-1]
  if ($parts.Count -gt 1) { return $parts[0..($parts.Count-2)] }
  return @()
}

$script:st = @{ Pos=$null; Vel=0.0; TPos=-1.0; State=-1; Err=0; THb=-1.0; Iq=[double]::NaN; NPos=0 }
function Update-State([Collections.Generic.List[object]]$log) {
  foreach ($line in (Read-Lines)) {
    $f = ConvertFrom-Frame $line
    if ($null -eq $f) { continue }
    $now = Get-Now
    switch ($f.Cmd) {
      0x01 { $st.Err = [BitConverter]::ToUInt32($f.Bytes,0); $st.State = [int]$f.Bytes[4]; $st.THb = $now }
      0x14 { $st.Iq = [double][BitConverter]::ToSingle($f.Bytes,4) }
      0x09 {
        $st.Pos = [double][BitConverter]::ToSingle($f.Bytes,0); $st.Vel = [double][BitConverter]::ToSingle($f.Bytes,4)
        $st.TPos = $now; $st.NPos++
        if ($null -ne $log) { $log.Add([pscustomobject]@{ T=$now; Pos=$st.Pos; Vel=$st.Vel; Iq=$st.Iq }) }
      }
    }
  }
}

function Test-Key {
  if ($Mode -eq 'Simulate') { return $false }
  if ([Console]::KeyAvailable) { $null = [Console]::ReadKey($true); return $true }
  $false
}

# ---------- 계산 ----------
# $T 초, $E 목표에서 벗어난 각도(도), $I 전류(A). 외란마다 결과 하나.
function Measure-Recovery([double[]]$T, [double[]]$E, [double[]]$I, [double]$Band, [double]$Enter = 5.0) {
  $n = $T.Length; $k = 0; $res = @()
  while ($k -lt $n) {
    while ($k -lt $n -and [Math]::Abs($E[$k]) -lt $Enter) { $k++ }
    if ($k -ge $n) { break }
    $start = $k; $peak = 0.0; $end = -1; $ss = 0.0
    for ($j=$start; $j -lt $n; $j++) {
      $a = [Math]::Abs($E[$j])
      if ($a -gt [Math]::Abs($peak)) { $peak = $E[$j] }
      if ($a -gt 0.3*[Math]::Abs($peak)) { continue }
      # 이후 1초 동안 흔들림이 판정 폭 안이면 안정된 것으로 봄
      $lo=[double]::MaxValue; $hi=-$lo; $sum=0.0; $c=0; $m=$j
      while ($m -lt $n -and $T[$m] -le $T[$j]+1.0) {
        if ($E[$m] -lt $lo) { $lo=$E[$m] }; if ($E[$m] -gt $hi) { $hi=$E[$m] }
        if ($hi-$lo -gt 2*$Band) { break }
        $sum+=$E[$m]; $c++; $m++
      }
      if ($m -ge $n -and $T[$n-1] -lt $T[$j]+0.95) { break }
      if ($hi-$lo -le 2*$Band) { $end=$m-1; break }
    }
    if ($end -lt 0) { $res += [pscustomobject]@{ Start=$T[$start]; Settled=$false; MaxDevDeg=$peak }; break }
    $sg = [Math]::Sign($peak)
    # 정상상태 값: 안정 구간의 뒤쪽 절반 평균
    $h = [int](($j+$end)/2); $sum=0.0
    for ($m=$h; $m -le $end; $m++) { $sum += $E[$m] }
    $ss = $sum/($end-$h+1)
    # 놓은 순간(추정): 되돌아오는 움직임이 시작된 때. 힘을 직접 재지는 않음.
    $half=$start; for ($m=$start; $m -le $end; $m++) { if ($sg*$E[$m] -gt 0.5*[Math]::Abs($peak)) { $half=$m } }
    $r=$half
    while ($r -gt $start+2) {
      $speed = -$sg*($E[$r]-$E[$r-2])/([Math]::Max(1e-6,$T[$r]-$T[$r-2]))
      if ($speed -lt 5.0) { break }; $r--
    }
    $reach=[double]::NaN
    for ($m=$half; $m -le $end; $m++) { if ($sg*$E[$m] -le $Band) { $reach=$T[$m]-$T[$r]; break } }
    $last=$r; $over=0.0; $imax=[double]::NaN
    for ($m=$r; $m -le $end; $m++) {
      if ([Math]::Abs($E[$m]-$ss) -gt $Band) { $last=$m }
      if (-$sg*$E[$m] -gt $over) { $over = -$sg*$E[$m] }
      if (-not [double]::IsNaN($I[$m]) -and ([double]::IsNaN($imax) -or [Math]::Abs($I[$m]) -gt $imax)) { $imax=[Math]::Abs($I[$m]) }
    }
    $res += [pscustomobject]@{ Start=$T[$start]; Settled=$true; ReleaseAt=$T[$r]; MaxDevDeg=$peak; RecoverySec=$reach
      SettlingSec=$T[[Math]::Min($last+1,$n-1)]-$T[$r]; OvershootDeg=$over; SteadyErrorDeg=$ss; MaxCurrentA=$imax }
    $k=$end+1
  }
  ,$res
}

# ---------- 실행 ----------
function Stop-Motor {
  # 대기 상태(1)를 여러 번 보내고, 실제로 바뀌었는지 하트비트로 확인
  $f = New-Frame 0x07 (U32 1); $t0 = Get-Now; $st.State = -1
  for ($i=0; $i -lt 3; $i++) { Send-Line $f }
  while ((Get-Now) -lt $t0+1.0) { Update-State $null; if ($st.State -eq 1) { return $true } }
  $false
}

function Invoke-Test {
  $motorTouched = $false; $log = New-Object Collections.Generic.List[object]; $reason=''; $target=0.0
  try {
    if ($Mode -ne 'Simulate') {
      $script:sp = New-Object IO.Ports.SerialPort $Port,115200
      $sp.DtrEnable=$true; $sp.WriteTimeout=500; $sp.Open()
      foreach ($c in 'C',$(if ($Mode -eq 'Check') {'M1'} else {'M0'}),'S6','O') { $sp.Write("$c`r"); Start-Sleep -Milliseconds 100 }
    }
    # 처음 0.5초는 어댑터에 남은 이전 값일 수 있어 버림
    $t0=Get-Now; while ((Get-Now) -lt $t0+0.5) { Update-State $null }
    $st.Pos=$null; $st.State=-1; $pre = New-Object Collections.Generic.List[object]
    $t0=Get-Now; while ((Get-Now) -lt $t0+1.0) { Update-State $pre }
    if ($pre.Count -lt 50 -or $st.State -lt 0) { throw '모터 신호가 없거나 부족합니다.' }
    if ($st.Err -ne 0) { throw "모터 오류 코드 $($st.Err)" }
    $m = $pre | Measure-Object Pos -Average -Minimum -Maximum
    $toDeg = 360.0/$GearRatio

    # 정상 엔코더는 멈춰 있어도 값이 조금씩 흔들림. 완전히 고정이면 위치를 읽지 못하는 것으로 보고 켜지 않음.
    $frozen = ($m.Maximum -eq $m.Minimum)
    if ($frozen -and $Mode -ne 'Check') { throw "위치 값이 $($m.Average)에 고정돼 있습니다. 엔코더를 확인하기 전에는 모터를 켜지 않습니다." }
    if ($frozen) { "주의: 위치 값이 $($m.Average)에 완전히 고정돼 있습니다." }

    if ($Mode -eq 'Check') {
      "시작 위치 $($m.Average.ToString('F4',$inv)) rev. 이제 링크를 손으로 정확히 90도 돌리고 멈추세요. ($Seconds 초)"
      $t0=Get-Now; while ((Get-Now) -lt $t0+$Seconds) { Update-State $log }
      $d = $log[$log.Count-1].Pos - $m.Average
      "변화량 $($d.ToString('F4',$inv)) rev  (모터축 기준이면 약 2.0, 출력축 기준이면 약 0.25)"
      return
    }

    if ($st.State -ne 1) { throw "모터가 대기 상태가 아닙니다 (상태 $($st.State))." }
    if (($m.Maximum-$m.Minimum)*$toDeg -gt 1.0) { throw '링크가 움직이고 있습니다. 90도로 맞추고 멈춘 뒤 다시 시작하세요.' }
    $target=$m.Average
    $velRev = $VelLimitDeg/$toDeg
    Send-Line (New-Frame 0x0F ([byte[]]((F32 $velRev)+(F32 $CurrentLimit))))   # 속도, 전류 제한
    Send-Line (New-Frame 0x0B ([byte[]]((U32 3)+(U32 1))))                     # 위치 제어, 바로 적용
    Send-Line (New-Frame 0x0C (F32 $target))                                  # 목표 = 지금 자세
    $motorTouched=$true
    Send-Line (New-Frame 0x07 (U32 8))                                        # 모터 켬
    $t0=Get-Now; while ($st.State -ne 8 -and (Get-Now) -lt $t0+1.0) { Update-State $null; if ($st.Err -ne 0) { break } }
    if ($st.State -ne 8) { throw "모터가 켜지지 않았습니다 (상태 $($st.State), 오류 $($st.Err))." }
    Write-Host '자세 유지 중. 손으로 밀었다가 한 번에 놓으세요. 아무 키나 누르면 정지합니다.'

    $t0=Get-Now; $tIq=0.0; $warned=$false
    while ($true) {
      Update-State $log; $now=Get-Now; $dev=($st.Pos-$target)*$toDeg
      if ($now-$tIq -ge 0.02) { $tIq=$now; Send-Line ('r{0:X3}0' -f (($Node -shl 5) -bor 0x14)) }  # 전류 값 요청
      if ($st.Err -ne 0)              { $reason="모터 오류 코드 $($st.Err)"; break }
      if ($st.State -ne 8)            { $reason="모터 상태가 $($st.State)로 바뀜"; break }
      if ($now-$st.TPos -gt 0.2)      { $reason='위치 신호 끊김'; break }
      if ($now-$st.THb -gt 0.5)       { $reason='상태 신호 끊김'; break }
      if ([Math]::Abs($dev) -gt $MaxDevDeg) { $reason="이탈 각도 초과 ($($dev.ToString('F1',$inv))도)"; break }
      if (-not [double]::IsNaN($st.Iq) -and [Math]::Abs($st.Iq) -gt 1.5*$CurrentLimit) { $reason="전류 초과 ($($st.Iq.ToString('F1',$inv)) A)"; break }
      if (Test-Key)                   { $reason='사용자 정지'; break }
      if (-not $warned -and $now -gt $t0+$Seconds-5) { $warned=$true; Write-Host '5초 뒤 모터 힘이 빠집니다. 링크를 손으로 받치세요.' }
      if ($now -ge $t0+$Seconds)      { $reason='시간 완료'; break }
    }
  }
  finally {
    if ($motorTouched) {
      $ok=$false; try { $ok=Stop-Motor } catch {}
      if ($ok) { Write-Host "모터 대기 상태 확인. 종료 이유: $reason" }
      else { Write-Host '!!! 모터가 꺼졌는지 확인하지 못했습니다. 24V 전원을 바로 끄세요. !!!' -ForegroundColor Red }
    }
    if ($null -ne $script:sp) {
      try { if ($sp.IsOpen) { $sp.Write("C`r"); Start-Sleep -Milliseconds 100; $sp.Write("M0`r"); Start-Sleep -Milliseconds 100; $sp.Close() } } finally { $sp.Dispose() }
    }
  }
  if ($log.Count -lt 10) { return }
  $toDeg=360.0/$GearRatio; $base=$log[0].T
  $T=[double[]]($log | ForEach-Object { $_.T-$base }); $E=[double[]]($log | ForEach-Object { ($_.Pos-$target)*$toDeg }); $I=[double[]]($log | ForEach-Object { $_.Iq })
  $stamp=(Get-Date).ToString('yyyyMMdd_HHmmss'); $csv=Join-Path $OutDir "restore_$($Mode.ToLower())_$stamp.csv"
  $rows = for ($q=0;$q -lt $T.Length;$q++) { [string]::Format($inv,'{0:F4},{1:F3},{2:F3},{3:F3}',$T[$q],($TargetDeg+$E[$q]),$E[$q],$I[$q]) }
  @('time_s,angle_deg,deviation_deg,current_A')+$rows | Set-Content -Path $csv -Encoding ASCII
  Write-Host "기록: $csv"
  $r = Measure-Recovery $T $E $I $BandDeg
  if ($r.Count -eq 0) { Write-Host '5도 이상 벗어난 구간이 없습니다.' }
  $r | ForEach-Object { $_ | Add-Member TargetDeg $TargetDeg -PassThru | Add-Member StopReason $reason -PassThru }
}

if ($MyInvocation.InvocationName -eq '.') { return }   # 시험 코드에서 함수만 불러올 때
if ($Mode -eq 'Run') {
  if (-not $EnableMotor) { throw '모터를 켜려면 -EnableMotor 가 필요합니다.' }
  if ([Console]::IsInputRedirected) { throw '키보드로 멈출 수 있는 터미널에서 실행해야 합니다.' }
}
Invoke-Test
