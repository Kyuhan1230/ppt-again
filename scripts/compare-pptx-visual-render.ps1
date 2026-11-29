param([Parameter(Mandatory=$true)][string]$RequestPath,[Parameter(Mandatory=$true)][string]$OutputDir)
$ErrorActionPreference='Stop'
$mutex=New-Object System.Threading.Mutex($false,'Local\ppt-again-chart-export')
$held=$false;$app=$null;$deck=$null;$inputPath=$null;$ownerPid=0;$ownerStart=$null;$originalSecurity=$null;$securityChanged=$false
function PowerPointProcesses {@(Get-Process POWERPNT -ErrorAction SilentlyContinue)}
function Test-SoleInstance([int]$ExpectedCount){
  try {
    if(!$app -or !$ownerPid -or $null -eq $ownerStart){return $false}
    $processes=@(PowerPointProcesses)
    if($processes.Count -ne 1 -or $processes[0].Id -ne $ownerPid -or $processes[0].StartTime.ToFileTimeUtc() -ne $ownerStart){return $false}
    if(@([PptAgainVisualWindows]::VisibleWindowsForPid([uint32]$ownerPid)).Count -ne 0){return $false}
    $hwnd=[IntPtr]::new([int64]$app.HWND)
    if($hwnd -ne [IntPtr]::Zero){[uint32]$hwndPid=0;[void][PptAgainVisualWindows]::GetWindowThreadProcessId($hwnd,[ref]$hwndPid);if($hwndPid -ne $ownerPid){return $false}}
    if([int]$app.Presentations.Count -ne $ExpectedCount){return $false}
    if($deck -and ![String]::Equals([string]$deck.FullName,[IO.Path]::GetFullPath($inputPath),[StringComparison]::OrdinalIgnoreCase)){return $false}
    return $true
  } catch {return $false}
}
function Require-SoleInstance([int]$ExpectedCount){if(!(Test-SoleInstance $ExpectedCount)){throw 'PPT_AGAIN_POWERPOINT_BUSY'}}
function Release-OwnReference($object){if($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($object)}}
try {
  $held=$mutex.WaitOne(120000);if(!$held){throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  $request=ConvertFrom-Json -InputObject (Get-Content -LiteralPath $RequestPath -Raw -Encoding UTF8)
  if(@(PowerPointProcesses).Count -ne 0){throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  try {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class PptAgainVisualWindows {
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hwnd);
  public delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);
  public static IntPtr[] VisibleWindowsForPid(uint targetPid) {
    var found = new System.Collections.Generic.List<IntPtr>();
    EnumWindows((hwnd, param) => { uint pid; GetWindowThreadProcessId(hwnd, out pid);
      if (pid == targetPid && IsWindowVisible(hwnd)) found.Add(hwnd); return true; }, IntPtr.Zero);
    return found.ToArray();
  }
}
"@
  } catch {throw 'PPT_AGAIN_POWERPOINT_UNAVAILABLE'}
  try {$app=New-Object -ComObject PowerPoint.Application} catch {throw 'PPT_AGAIN_POWERPOINT_UNAVAILABLE'}
  $activated=@(PowerPointProcesses);if($activated.Count -ne 1){throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  try {$ownerPid=[int]$activated[0].Id;$ownerStart=$activated[0].StartTime.ToFileTimeUtc()} catch {throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  Require-SoleInstance 0
  try {$originalSecurity=[int]$app.AutomationSecurity} catch {throw 'PPT_AGAIN_POWERPOINT_SECURITY_FAILED'}
  $records=@()
  foreach($side in @('source','result')){
    $inputPath=[string]$request.$side
    Require-SoleInstance 0
    try {$app.AutomationSecurity=3;$securityChanged=$true;if([int]$app.AutomationSecurity -ne 3){throw 'security'}} catch {throw 'PPT_AGAIN_POWERPOINT_SECURITY_FAILED'}
    Require-SoleInstance 0
    try {$deck=$app.Presentations.Open($inputPath,-1,0,0)} catch {throw 'PPT_AGAIN_POWERPOINT_OPEN_FAILED'}
    Require-SoleInstance 1
    if([int]$app.AutomationSecurity -ne 3){$securityChanged=$false;throw 'PPT_AGAIN_POWERPOINT_BUSY'}
    $app.AutomationSecurity=$originalSecurity;$securityChanged=$false
    $w=[double]$deck.PageSetup.SlideWidth;$h=[double]$deck.PageSetup.SlideHeight
    if($w -le 0 -or $h -le 0 -or [double]::IsNaN($w) -or [double]::IsNaN($h)){throw 'PPT_AGAIN_POWERPOINT_EXPORT_FAILED'}
    $scale=1280/[Math]::Max($w,$h);$width=[int][Math]::Max(1,[Math]::Round($w*$scale));$height=[int][Math]::Max(1,[Math]::Round($h*$scale))
    foreach($number in $request.slides){
      $n=[int]$number;$record=@{side=$side;slideNumber=$n;slideWidthPoints=$w;slideHeightPoints=$h}
      Require-SoleInstance 1
      if($n -lt 1 -or $n -gt [int]$deck.Slides.Count){$record.errorCode='SLIDE_NOT_FOUND'}
      else {
        $file=Join-Path $OutputDir ("{0}-{1:D3}.png" -f $side,$n)
        if(Test-Path -LiteralPath $file){throw 'PPT_AGAIN_OUTPUT_EXISTS'}
        $slide=$null
        try {$slide=$deck.Slides.Item($n);Require-SoleInstance 1;$slide.Export($file,'PNG',$width,$height);Require-SoleInstance 1;if(!(Test-Path -LiteralPath $file -PathType Leaf)){throw 'missing'};$record.file=[IO.Path]::GetFileName($file)}
        catch {if($_.Exception.Message -eq 'PPT_AGAIN_POWERPOINT_BUSY'){throw};$record.errorCode='POWERPOINT_EXPORT_FAILED'}
        finally {Release-OwnReference $slide}
      }
      $records+=$record
    }
    Require-SoleInstance 1
    $deck.Close();Release-OwnReference $deck;$deck=$null
  }
  Require-SoleInstance 0
  $json=ConvertTo-Json -InputObject @($records) -Depth 5 -Compress
  $file=Join-Path $OutputDir 'render-result.json'
  $stream=[IO.File]::Open($file,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
  try {$writer=[IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($false));try{$writer.Write($json)}finally{$writer.Dispose()}}finally{$stream.Dispose()}
} finally {
  try {
    $expected=if($deck){1}else{0}
    if($securityChanged -and (Test-SoleInstance $expected)){try {if([int]$app.AutomationSecurity -eq 3){$app.AutomationSecurity=$originalSecurity}} catch {}}
    if($deck -and (Test-SoleInstance 1)){try {$deck.Close()} catch {}}
  } finally {
    Release-OwnReference $deck;Release-OwnReference $app
    if($held){$mutex.ReleaseMutex()};$mutex.Dispose()
  }
}
