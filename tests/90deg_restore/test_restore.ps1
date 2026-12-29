# 장비 없이 하는 점검. COM 포트를 열지 않음.
$ErrorActionPreference='Stop'
$out = Join-Path $env:TEMP ("restore_selftest_" + $PID); $null = New-Item -ItemType Directory -Force $out
. "$PSScriptRoot\restore_test.ps1" -Mode Simulate -OutDir $out
$script:fail=0
function Check($name,$ok,$info) { if ($ok) { "PASS $name  $info" } else { $script:fail++; "FAIL $name  $info" } }
function Near($a,$b,$tol) { [Math]::Abs($a-$b) -le $tol }

# 1. 프레임: 제조사 문서 4.1.1 예제 (node 5, 3.14, 1000, 5000)
$Node=5
$f = New-Frame 0x0C ([byte[]]((F32 3.14)+[BitConverter]::GetBytes([int16]1000)+[BitConverter]::GetBytes([int16]5000)))
Check 'manual example' ($f -ceq 't0AC8C3F54840E8038813') $f
$Node=1
Check 'state idle' ((New-Frame 0x07 (U32 1)) -ceq 't02780100000000000000') ''
$d = ConvertFrom-Frame 't0298112923420100FA3A'
Check 'captured position' (Near ([BitConverter]::ToSingle($d.Bytes,0)) 40.79 0.001) ''
Check 'other node ignored' ($null -eq (ConvertFrom-Frame 't0098112923420100FA3A')) ''

# 2. 계산: 답을 아는 신호. 2초에 30도로 밀고 4초까지 유지, 이후 감쇠 진동 + 0.4도 잔류
$w=10.0; $z=4.0; $n=1000
$T=[double[]](0..($n-1) | % { $_*0.01 })
$E=[double[]]($T | % { if ($_ -lt 2) {0.0} elseif ($_ -lt 2.5) {($_-2)*60} elseif ($_ -lt 4) {30.0} else { $u=$_-4; 0.4+29.6*[Math]::Exp(-$z*$u)*[Math]::Cos($w*$u) } })
$I=[double[]]($T | % { if ($_ -gt 4 -and $_ -lt 4.1) {-1.7} else {0.2} })
# 정답은 0.1 ms 간격으로 따로 구함
$reach=$null;$over=0.0;$settle=0.0
for ($u=0.0;$u -lt 3;$u+=0.0001) { $x=29.6*[Math]::Exp(-$z*$u)*[Math]::Cos($w*$u); if ($null -eq $reach -and $x+0.4 -le 1) {$reach=$u}; if (-($x+0.4) -gt $over) {$over=-($x+0.4)}; if ([Math]::Abs($x) -gt 1) {$settle=$u} }
foreach ($sg in 1,-1) {
  $E2=[double[]]($E | % { $sg*$_ })
  $r = Measure-Recovery $T $E2 $I 1.0
  Check "one event ($sg)" ($r.Count -eq 1 -and $r[0].Settled) ''
  $r=$r[0]
  Check 'max deviation' (Near $r.MaxDevDeg ($sg*30) 0.01) $r.MaxDevDeg
  Check 'recovery' (Near $r.RecoverySec $reach 0.05) "$($r.RecoverySec) / $reach"
  Check 'settling' (Near $r.SettlingSec $settle 0.05) "$($r.SettlingSec) / $settle"
  Check 'overshoot' (Near $r.OvershootDeg $over 0.1) "$($r.OvershootDeg) / $over"
  Check 'steady error' (Near $r.SteadyErrorDeg ($sg*0.4) 0.05) $r.SteadyErrorDeg
  Check 'max current' (Near $r.MaxCurrentA 1.7 0.001) $r.MaxCurrentA
}
$hold=[double[]]($T | % { if ($_ -lt 2) {0.0} else {30.0} })
$r = Measure-Recovery $T $hold $I 1.0
Check 'held link is not settled' ($r.Count -eq 1 -and -not $r[0].Settled) ''

# 3. 전체 흐름과 자동 정지 (가짜 모터)
function Run-Sim($fault,$sec,$maxdev) {
  $script:sim = @{ T=0.0; X=40.79; V=0.0; State=1; Target=0.0; ILim=0.0; VLim=0.0; Iq=0.0; N=0; Hold=$null; Fault=$fault }
  $script:st = @{ Pos=$null; Vel=0.0; TPos=-1.0; State=-1; Err=0; THb=-1.0; Iq=[double]::NaN; NPos=0 }
  $script:sent.Clear(); $script:Seconds=$sec; $script:MaxDevDeg=$maxdev
  @(Invoke-Test 6>&1)
}
$idle='t02780100000000000000'; $on='t02780800000000000000'
$o=Run-Sim '' 20 45; $r=@($o | ? { $_ -is [pscustomobject] -and $_.PSObject.Properties['Settled'] })
Check 'sim one event' ($r.Count -eq 1 -and $r[0].Settled) ($r | Out-String)
$i1=$sent.IndexOf($on); $first=@($sent[0..$i1])
Check 'limits and target sent before enable' ($first.Count -eq 4 -and $first[0] -clike 't02F8*' -and $first[1] -clike 't02B8*' -and $first[2] -clike 't02C8*') ($first -join ' ')
Check 'limit values' (([BitConverter]::ToSingle((ConvertFrom-Frame $first[0]).Bytes,0) -eq 4) -and ([BitConverter]::ToSingle((ConvertFrom-Frame $first[0]).Bytes,4) -eq 2)) ''
Check 'idle at end' ($sent[$sent.Count-1] -ceq $idle -and $sim.State -eq 1) ''
Check 'no save/calibration' (@($sent | ? { $_ -cmatch '^t03F|^t0278(03|04|07)' }).Count -eq 0) ''
foreach ($c in @(@('deviation limit','',20,20,'이탈'),@('signal lost','silent',10,45,'확인하지 못'),@('motor error','error',10,45,'오류'))) {
  $o=(Run-Sim $c[1] $c[2] $c[3]) | Out-String
  Check $c[0] ($o -match $c[4] -and $sent[$sent.Count-1] -ceq $idle) ''
}
$msg=''; try { $null=Run-Sim 'frozen' 10 45 } catch { $msg=$_.Exception.Message }
Check 'frozen encoder refused before any command' ($msg -match '고정' -and $sent.Count -eq 0) $msg
Remove-Item -Recurse -Force $out
"failures: $script:fail"; exit $script:fail
