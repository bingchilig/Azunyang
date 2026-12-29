# 외란 복원 시험, USB(ODrive ASCII) 버전. CAN의 위치 값이 0으로만 나와서 USB를 씀.
#   -Mode Read      위치만 읽음. 아무것도 쓰지 않음.
#   -Mode Simulate  가짜 모터로 점검. 포트를 열지 않음.
#   -Mode Run       모터를 켬. -EnableMotor 필요.
# 목표 = 시작 순간의 자세. 바꾼 설정은 끝나면 되돌리고, 모터에 저장하지 않음.
param(
  [ValidateSet('Read','Simulate','Run')][string]$Mode='Read', [switch]$EnableMotor,
  [string]$Port='COM5', [double]$GearRatio=8.0, [double]$TargetDeg=90.0,
  [double]$CurrentLimit=2.0, [double]$VelLimitDeg=180.0, [double]$MaxDevDeg=45.0,
  [double]$Seconds=30.0, [double]$BandDeg=1.0, [double]$Watchdog=0.5,
  [string]$OutDir=$PSScriptRoot, [string]$Fault='', [switch]$NoKey
)
Set-StrictMode -Version 2; $ErrorActionPreference='Stop'
$inv=[Globalization.CultureInfo]::InvariantCulture
if ($Mode -eq 'Run' -and -not $EnableMotor) { throw '모터를 켜려면 -EnableMotor 가 필요합니다.' }
if ($Mode -eq 'Run' -and -not $NoKey -and [Console]::IsInputRedirected) { throw '키보드로 멈출 수 있는 터미널에서 실행하세요.' }

# 계산 함수는 restore_test.ps1 것을 그대로 씀
$ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'restore_test.ps1'),[ref]$null,[ref]$null)
$fn=$ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Measure-Recovery' },$true)
. ([scriptblock]::Create($fn.Extent.Text))

$sw=[Diagnostics.Stopwatch]::StartNew(); $script:u=$null; $script:sentLines=New-Object Collections.Generic.List[string]
$X=@{ T=0.0; Pos=6.1; V=0.0; Iq=0.0; Feed=0.0; Lag=0.0; P=@{
  'axis0.error'='0'; 'axis0.current_state'='1'; 'axis0.encoder.is_ready'='1'; 'axis0.motor.is_calibrated'='1'; 'axis0.motor.config.current_lim'='45.0'
  'axis0.controller.config.vel_limit'='30.0'; 'axis0.controller.config.control_mode'='3'; 'axis0.controller.config.input_mode'='3'
  'axis0.controller.input_pos'='0.0'; 'axis0.config.watchdog_timeout'='0.0'; 'axis0.config.enable_watchdog'='0'; 'axis0.requested_state'='0' } }
function Get-Now { if ($Mode -eq 'Simulate') { $X.T } else { $sw.Elapsed.TotalSeconds } }
function Step-Fake([double]$sec) {
  $n=[int]($sec/0.001); $J=0.0012; $kt=0.097
  $lim=[double]::Parse($X.P['axis0.motor.config.current_lim'],$inv); $vl=[double]::Parse($X.P['axis0.controller.config.vel_limit'],$inv); $tg=[double]::Parse($X.P['axis0.controller.input_pos'],$inv)
  $wdOn=$X.P['axis0.config.enable_watchdog'] -eq '1'; $wd=[double]::Parse($X.P['axis0.config.watchdog_timeout'],$inv)
  for ($k=0; $k -lt $n; $k++) { $X.T+=0.001
    if ($wdOn -and $X.T-$X.Feed -gt $wd) { $X.P['axis0.error']='2048'; $X.P['axis0.current_state']='1' }
    if ($X.P['axis0.current_state'] -eq '8') { $vr=[Math]::Max(-$vl,[Math]::Min($vl,20*($tg-$X.Pos))); $X.Iq=[Math]::Max(-$lim,[Math]::Min($lim,0.05*($vr-$X.V)/$kt)) } else { $X.Iq=0.0 }
    $tq=$kt*$X.Iq-0.0005*$X.V
    if ($X.T -ge 6 -and $X.T -lt 9) { $goal=6.1+30/360*8*[Math]::Min(1.0,$X.T-6); $tq+=4.0*($goal-$X.Pos)-0.1*$X.V }
    $X.V+=$tq/$J*0.001; $X.Pos+=$X.V*0.001 }
}
function Send([string]$s) {
  $script:sentLines.Add($s)
  if ($Mode -ne 'Simulate') { $u.WriteLine($s); return }
  if ($s -eq 'u 0') { $X.Feed=$X.T; return }
  $a=$s -split ' '; if ($a[0] -eq 'w') { $X.P[$a[1]]=$a[2]
    if ($a[1] -eq 'axis0.requested_state') { $X.P['axis0.current_state']=$a[2] }
    if ($a[1] -eq 'axis0.config.enable_watchdog') { $X.Feed=$X.T } }
}
function Ask([string]$s) {
  if ($Mode -ne 'Simulate') { $u.WriteLine($s); return $u.ReadLine().Trim() }
  Step-Fake 0.004
  if ($Fault -eq 'error' -and $X.T -gt 5) { $X.P['axis0.error']='64' }
  if ($Fault -eq 'hang' -and $X.T -gt 5 -and $X.Lag -eq 0) { $X.Lag=1; Step-Fake 1.0 }
  if ($s -eq 'f 0') { return [string]::Format($inv,'{0:F6} {1:F6}',$(if ($Fault -eq 'frozen') {6.1} else {$X.Pos+0.0001*([int]($X.T*1000)%3)}),$X.V) }
  $n=($s -split ' ')[1]; if ($n -like '*Iq_measured') { return $X.Iq.ToString('F4',$inv) }
  if ($X.P.ContainsKey($n)) { $X.P[$n] } else { 'invalid property' }
}
function Get-Num([string]$n) { $r=Ask "r $n"; $v=0.0; if (-not [double]::TryParse($r,'Float',$inv,[ref]$v)) { throw "$n 읽기 실패: $r" }; $v }
function Set-Checked([string]$n,[double]$v) { Send ("w $n " + $v.ToString('0.######',$inv)); $g=Get-Num $n; if ([Math]::Abs($g-$v) -gt 0.001*[Math]::Max(1,[Math]::Abs($v))) { throw "$n 설정이 적용되지 않음 ($g)" } }
function Get-Fb { $a=(Ask 'f 0') -split '\s+'; ,[double[]]@([double]::Parse($a[0],$inv),[double]::Parse($a[1],$inv)) }

$log=New-Object Collections.Generic.List[object]; $orig=[ordered]@{}; $on=$false; $reason=''; $toDeg=360.0/$GearRatio; $target=0.0; $exit=0
try {
  if ($Mode -ne 'Simulate') { $u=New-Object IO.Ports.SerialPort $Port,115200; $u.DtrEnable=$true; $u.NewLine="`n"; $u.ReadTimeout=300; $u.WriteTimeout=300; $u.Open(); Start-Sleep -Milliseconds 200; $u.DiscardInBuffer() }
  $e=Get-Num 'axis0.error'; $s0=Get-Num 'axis0.current_state'; $rd=Get-Num 'axis0.encoder.is_ready'; $mc=Get-Num 'axis0.motor.is_calibrated'
  $t0=Get-Now; $pre=New-Object Collections.Generic.List[double]
  while ((Get-Now)-$t0 -lt 1.0) { $pre.Add((Get-Fb)[0]) }
  $m=$pre | Measure-Object -Minimum -Maximum -Average; $spread=($m.Maximum-$m.Minimum)*$toDeg
  Write-Host ([string]::Format($inv,'위치 {0:F4} rev, 1초 흔들림 {1:F3}도, 초당 {2}회, 상태 {3}, 오류 {4}, 엔코더 준비 {5}',$m.Average,$spread,$m.Count,$s0,$e,$rd))
  if ($Mode -eq 'Read') { return }
  if ($e -ne 0 -or $s0 -ne 1 -or $rd -ne 1 -or $mc -ne 1) { throw '시작 조건이 맞지 않습니다.' }
  if ($m.Maximum -eq $m.Minimum) { throw '위치 값이 고정돼 있습니다.' }
  if ($spread -gt 1.0) { throw '막대가 움직이고 있습니다.' }
  $target=$m.Average
  foreach ($n in 'axis0.motor.config.current_lim','axis0.controller.config.vel_limit','axis0.controller.config.control_mode','axis0.controller.config.input_mode','axis0.config.watchdog_timeout','axis0.config.enable_watchdog') { $orig[$n]=Get-Num $n }
  Set-Checked 'axis0.motor.config.current_lim' $CurrentLimit
  Set-Checked 'axis0.controller.config.vel_limit' ($VelLimitDeg/$toDeg)
  Set-Checked 'axis0.controller.config.control_mode' 3
  Set-Checked 'axis0.controller.config.input_mode' 1
  Set-Checked 'axis0.controller.input_pos' $target
  Set-Checked 'axis0.config.watchdog_timeout' $Watchdog
  Send 'u 0'; Set-Checked 'axis0.config.enable_watchdog' 1; Send 'u 0'
  $on=$true; Send 'w axis0.requested_state 8'
  $t0=Get-Now; do { Send 'u 0'; $s=Get-Num 'axis0.current_state' } while ($s -ne 8 -and (Get-Now)-$t0 -lt 1.0)
  if ($s -ne 8) { throw "모터가 켜지지 않음 (상태 $s, 오류 $(Get-Num 'axis0.error'))" }
  Write-Host '자세 유지 중. 막대를 30도쯤 밀었다가 한 번에 놓으세요. 아무 키나 누르면 멈춥니다.'
  $t0=Get-Now; $c=0; $warned=$false; $over=0
  while ($true) {
    Send 'u 0'; $fb=Get-Fb; $now=Get-Now; $iq=Get-Num 'axis0.motor.current_control.Iq_measured'
    $dev=($fb[0]-$target)*$toDeg; $log.Add([pscustomobject]@{T=$now;E=$dev;I=$iq}); $c++
    if ($c % 5 -eq 0) { $e=Get-Num 'axis0.error'; $s=Get-Num 'axis0.current_state'
      if ($e -ne 0) { $reason="모터 오류 $e"; break }; if ($s -ne 8) { $reason="모터 상태 $s"; break } }
    if ([Math]::Abs($dev) -gt $MaxDevDeg) { $reason="이탈 각도 초과 ($($dev.ToString('F1',$inv))도)"; break }
    if ([Math]::Abs($iq) -gt 2*$CurrentLimit) { $over++ } else { $over=0 }
    if ($over -ge 3) { $reason="전류 초과 ($iq A)"; break }
    if ($Mode -eq 'Run' -and -not $NoKey -and [Console]::KeyAvailable) { $null=[Console]::ReadKey($true); $reason='사용자 정지'; break }
    if (-not $warned -and $now-$t0 -gt $Seconds-5) { $warned=$true; Write-Host '5초 뒤 모터 힘이 빠집니다.' }
    if ($now-$t0 -ge $Seconds) { $reason='시간 완료'; break }
  }
} catch { $reason=$_.Exception.Message; $exit=1; Write-Host "중단: $reason" }
finally {
  if ($on) { $ok=$false
    for ($k=0; $k -lt 3 -and -not $ok; $k++) { try { if ($null -ne $u) { $u.DiscardInBuffer() }; Send 'w axis0.requested_state 1'; if ($Mode -ne 'Simulate') { Start-Sleep -Milliseconds 50 }; $ok=((Get-Num 'axis0.current_state') -eq 1) } catch {} }
    if ($ok) { Write-Host "모터 대기 상태 확인. 종료 이유: $reason" } else { $exit=1; Write-Host '!!! 정지를 확인하지 못했습니다. 전원을 끄세요 !!!' -ForegroundColor Red }
  }
  if ($orig.Count) { # 워치독을 먼저 끄고 나머지를 되돌림
    foreach ($n in 'axis0.config.enable_watchdog','axis0.config.watchdog_timeout','axis0.controller.config.input_mode','axis0.controller.config.control_mode','axis0.controller.config.vel_limit','axis0.motor.config.current_lim') { if ($orig.Contains($n)) { try { Set-Checked $n $orig[$n] } catch { $exit=1; Write-Host "설정 복구 실패: $n" } } }
  }
  if ($null -ne $u) { $u.Dispose() }
}
if ($log.Count -gt 10) {
  $b=$log[0].T; $tt=[double[]]($log | ForEach-Object { $_.T-$b }); $ee=[double[]]($log | ForEach-Object { $_.E }); $ii=[double[]]($log | ForEach-Object { $_.I })
  $csv=Join-Path $OutDir ("restore_usb_$($Mode.ToLower())_"+(Get-Date).ToString('yyyyMMdd_HHmmss_fff')+'.csv')
  $rows=for ($q=0;$q -lt $tt.Length;$q++) { [string]::Format($inv,'{0:F4},{1:F3},{2:F3},{3:F3}',$tt[$q],($TargetDeg+$ee[$q]),$ee[$q],$ii[$q]) }
  @('time_s,angle_deg,deviation_deg,current_A')+$rows | Set-Content $csv -Encoding ASCII
  Write-Host "기록: $csv"
  $r=Measure-Recovery $tt $ee $ii $BandDeg
  if ($r.Count -eq 0) { Write-Host '5도 이상 벗어난 구간 없음' } else { $r | Format-List | Out-String | Write-Host }
  # 엑셀용 결과 파일. 여기서 실패해도 모터는 이미 꺼져 있고 CSV는 남아 있음.
  try {
    $info=[ordered]@{ Mode=$Mode; TargetDeg=$TargetDeg; CurrentLimit=$CurrentLimit; VelLimitDeg=$VelLimitDeg; MaxDevDeg=$MaxDevDeg; Seconds=$Seconds; Reason=$reason; Events=@($r) }
    [IO.File]::WriteAllText([IO.Path]::ChangeExtension($csv,'.json'),(ConvertTo-Json $info -Depth 4),(New-Object Text.UTF8Encoding $false))
    $py=Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
    if (Test-Path $py) { & $py -X utf8 (Join-Path $PSScriptRoot 'make_excel.py') --mode $Mode.ToLower() --dir $OutDir | Out-Host; if ($LASTEXITCODE -ne 0) { Write-Host '엑셀을 만들지 못함. CSV는 저장됨.' } }
  } catch { Write-Host "엑셀용 저장 실패: $($_.Exception.Message). CSV는 저장됨." }
}
if ($Mode -eq 'Simulate') { "STATE $($X.P['axis0.current_state']) CUR $($X.P['axis0.motor.config.current_lim']) VEL $($X.P['axis0.controller.config.vel_limit']) MODE $($X.P['axis0.controller.config.input_mode']) WD $($X.P['axis0.config.enable_watchdog']) SAVE $(@($sentLines | Where-Object { $_ -match '^(ss|se|sr|sb)|save|reboot|requested_state [^18]' }).Count)" }
exit $exit
