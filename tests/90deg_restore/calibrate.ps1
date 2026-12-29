# GIM6010-8 보정: 모터(상태 4) 후 엔코더(상태 7). 모터가 움직임. 결과를 저장하지 않음.
# -MoveMotor 가 없으면 거부. -Fake 는 장비 없이 점검(ok, error, stuck).
param([switch]$MoveMotor, [string]$Port='COM4', [ValidateSet('','ok','error','stuck')][string]$Fake='')
Set-StrictMode -Version 2; $ErrorActionPreference='Stop'
if (-not $MoveMotor -and -not $Fake) { throw '모터가 움직입니다. -MoveMotor 가 필요합니다.' }

$script:buf=''; $script:state=-1; $script:err=0; $script:pos=New-Object Collections.Generic.List[double]
$script:other=@(); $script:hbAt=0.0; $script:sent=@(); $clock=[Diagnostics.Stopwatch]::StartNew()
$f=@{ S=1; Until=0.0; Err=0; Cal=$false; N=0 }

function Send([string]$s) {
  $script:sent+=$s
  if (-not $Fake) { $sp.Write("$s`r"); return }
  if ($s -match '^t0278(..)') { $f.S=[Convert]::ToInt32($Matches[1],16); $f.Until=$clock.Elapsed.TotalSeconds+0.6 }
}
function Read-Raw {
  if (-not $Fake) { return $sp.ReadExisting() }
  $now=$clock.Elapsed.TotalSeconds
  if ($f.S -ne 1 -and $now -gt $f.Until -and $Fake -ne 'stuck') { if ($f.S -eq 7) { $f.Cal=$true }; if ($Fake -eq 'error') { $f.Err=64 }; $f.S=1 }
  $f.N++; $x=0.0; if ($f.Cal) { $x=0.5+0.0001*($f.N%3) }
  $h=[BitConverter]::ToString([BitConverter]::GetBytes([single]$x)) -replace '-',''
  "t0298${h}00000000`rt0218{0:X2}000000{1:X2}800000`r" -f $f.Err,$f.S
}
function Pump([double]$sec) {
  $end=$clock.Elapsed.TotalSeconds+$sec
  while ($clock.Elapsed.TotalSeconds -lt $end) {
    Start-Sleep -Milliseconds 10
    $script:buf+=Read-Raw; $parts=$script:buf -split "`r"; $script:buf=$parts[-1]
    for ($k=0; $k -lt $parts.Count-1; $k++) { $l=$parts[$k]
      if ($l -notmatch '^t[0-9A-Fa-f]{3}8[0-9A-Fa-f]{16}$') { continue }
      $b=[byte[]](0..7 | ForEach-Object { [Convert]::ToByte($l.Substring(5+$_*2,2),16) })
      if ($l -like 't021*') { $script:err=[BitConverter]::ToUInt32($b,0); $script:state=[int]$b[4]; $script:hbAt=$clock.Elapsed.TotalSeconds }
      elseif ($l -like 't029*') { $script:pos.Add([BitConverter]::ToSingle($b,0)) }
      else { $script:other+=$l }
    }
  }
}
function Get-Errors { foreach ($n in 0..3) { $script:other=@(); Send ('t0238{0:X2}00000000000000' -f $n); Pump 0.2; "  오류 $n : $($script:other -join ' ')" } }
function Invoke-Step([int]$s,[string]$name,[double]$limit) {
  Write-Host "$name 시작"
  Send ('t0278{0:X2}00000000000000' -f $s); $t0=$clock.Elapsed.TotalSeconds; $seen=$false
  while ($true) {
    Pump 0.05; $now=$clock.Elapsed.TotalSeconds
    if ($script:state -eq $s) { $seen=$true }
    if ($script:err -ne 0) { throw "$name 오류 코드 $($script:err)" }
    if ($now-$script:hbAt -gt 0.6) { throw "$name 중 신호 끊김" }
    if ($seen -and $script:state -eq 1) { break }
    if (-not $seen -and $now-$t0 -gt 2) { throw "$name 이 시작되지 않음 (상태 $($script:state))" }
    if ($now-$t0 -gt $limit) { throw "$name 시간 초과" }
  }
  Write-Host ("$name 끝, {0:F1}초" -f ($clock.Elapsed.TotalSeconds-$t0))
}

$sp=$null; $moved=$false; $code=1; $lim=180; if ($Fake) { $lim=3 }
try {
  if (-not $Fake) {
    $sp=New-Object IO.Ports.SerialPort $Port,115200; $sp.DtrEnable=$true; $sp.WriteTimeout=500; $sp.Open()
    foreach ($c in 'C','M0','S6','O') { $sp.Write("$c`r"); Start-Sleep -Milliseconds 100 }
  }
  Pump 0.5; $script:state=-1; Pump 0.5
  if ($script:state -ne 1 -or $script:err -ne 0) { throw "시작 조건 불일치 (상태 $($script:state), 오류 $($script:err))" }
  $moved=$true
  Invoke-Step 4 '모터 보정' 15
  Pump 0.3
  Invoke-Step 7 '센서 보정' $lim
  $script:pos.Clear(); Pump 1.5
  $m=$script:pos | Measure-Object -Minimum -Maximum -Average
  Write-Host "위치 최소 $($m.Minimum) 최대 $($m.Maximum), 개수 $($m.Count)"
  if ($m.Maximum -eq $m.Minimum) { Write-Host '결과: 위치 값이 아직 고정돼 있음' } else { Write-Host '결과: 위치 값이 살아남'; $code=0 }
} catch { Write-Host "중단: $($_.Exception.Message)" }
finally {
  if ($moved) {
    try { $script:state=-1; 1..3 | ForEach-Object { Send 't02780100000000000000' }; Pump 0.5
      if ($script:state -eq 1) { Write-Host '모터 대기 상태 확인' } else { Write-Host '!!! 대기 상태를 확인하지 못함. 전원을 끄세요 !!!' }
      if (-not $Fake) { Get-Errors }
    } catch { Write-Host "!!! 정지 확인 실패: $($_.Exception.Message). 전원을 끄세요 !!!" }
  }
  if ($null -ne $sp) { try { $sp.Write("C`r"); Start-Sleep -Milliseconds 100 } catch {}; $sp.Dispose() }
}
if ($Fake) { "보낸 것: $($script:sent -join ' ')" }
exit $code
