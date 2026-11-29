param([Parameter(Mandatory=$true)][string]$InputPath,
      [Parameter(Mandatory=$true)][string]$RequestPath,
      [Parameter(Mandatory=$true)][string]$OutputDir)
$ErrorActionPreference='Stop'
$mutex=New-Object System.Threading.Mutex($false,'Local\ppt-again-chart-export')
$held=$false; $app=$null; $deck=$null; $originalSecurity=$null; $securityChanged=$false
$ownerPid=0; $ownerStart=$null
function PowerPointProcesses {@(Get-Process POWERPNT -ErrorAction SilentlyContinue)}
function Test-SoleInstance([int]$ExpectedCount){
  try {
    if(!$app -or !$ownerPid -or $null -eq $ownerStart){return $false}
    $processes=@(PowerPointProcesses)
    if($processes.Count -ne 1 -or $processes[0].Id -ne $ownerPid -or $processes[0].StartTime.ToFileTimeUtc() -ne $ownerStart){return $false}
    if(@([PptAgainChartWindows]::VisibleWindowsForPid([uint32]$ownerPid)).Count -ne 0){return $false}
    $hwnd=[IntPtr]::new([int64]$app.HWND)
    if($hwnd -ne [IntPtr]::Zero){
      [uint32]$hwndPid=0
      [void][PptAgainChartWindows]::GetWindowThreadProcessId($hwnd,[ref]$hwndPid)
      if($hwndPid -ne $ownerPid){return $false}
    }
    if([int]$app.Presentations.Count -ne $ExpectedCount){return $false}
    if($deck -and ![String]::Equals([string]$deck.FullName,[IO.Path]::GetFullPath($InputPath),[StringComparison]::OrdinalIgnoreCase)){return $false}
    return $true
  } catch {return $false}
}
function Require-SoleInstance([int]$ExpectedCount){if(!(Test-SoleInstance $ExpectedCount)){throw 'PPT_AGAIN_POWERPOINT_BUSY'}}
function Release-OwnReference($object){if($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($object)}}
function Find-Chart($shapes,[int]$id){
  foreach($shape in $shapes){
    if($shape.Id -eq $id){return $shape}
    if($shape.Type -eq 6){$found=Find-Chart $shape.GroupItems $id;if($found){return $found}}
  }
  return $null
}
try {
  $held=$mutex.WaitOne(120000);if(!$held){throw 'Chart exporter is busy'}
  $requests=ConvertFrom-Json -InputObject (Get-Content -LiteralPath $RequestPath -Raw -Encoding UTF8)
  if($requests -isnot [array]){$requests=@($requests)}
  # Check after acquiring the mutex: another user can open PowerPoint while we wait.
  if(@(PowerPointProcesses).Count -ne 0){throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  try {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class PptAgainChartWindows {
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
  $activated=@(PowerPointProcesses)
  if($activated.Count -ne 1){throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  try {$ownerPid=[int]$activated[0].Id;$ownerStart=$activated[0].StartTime.ToFileTimeUtc()} catch {throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  Require-SoleInstance 0
  try {$originalSecurity=[int]$app.AutomationSecurity} catch {throw 'PPT_AGAIN_POWERPOINT_SECURITY_FAILED'}
  Require-SoleInstance 0
  try {$app.AutomationSecurity=3;$securityChanged=$true;if([int]$app.AutomationSecurity -ne 3){throw 'security'}} catch {throw 'PPT_AGAIN_POWERPOINT_SECURITY_FAILED'}
  Require-SoleInstance 0
  try {$deck=$app.Presentations.Open($InputPath,-1,0,0)} catch {throw 'PPT_AGAIN_POWERPOINT_OPEN_FAILED'}
  Require-SoleInstance 1
  if([int]$app.AutomationSecurity -ne 3){$securityChanged=$false;throw 'PPT_AGAIN_POWERPOINT_BUSY'}
  $app.AutomationSecurity=$originalSecurity;$securityChanged=$false
  $results=@()
  for($i=0;$i -lt $requests.Count;$i++){
    $item=$requests[$i];$slideNumber=[int]$item.slideNumber;$shapeId=[int]$item.shapeId
    $result=@{slideNumber=$slideNumber;shapeId=$shapeId}
    try {
      Require-SoleInstance 1
      if($slideNumber -lt 1 -or $slideNumber -gt $deck.Slides.Count -or $shapeId -lt 1){throw 'PPT_AGAIN_CHART_NOT_FOUND'}
      $shape=Find-Chart $deck.Slides.Item($slideNumber).Shapes $shapeId
      if(!$shape -or $shape.HasChart -ne -1){throw 'PPT_AGAIN_CHART_NOT_FOUND'}
      # Shape.Export scales against the slide dimensions, not the shape bounds.
      $slideWidth=$deck.PageSetup.SlideWidth;$slideHeight=$deck.PageSetup.SlideHeight
      $scale=[math]::Min(2,4096/[math]::Max($slideWidth,$slideHeight))
      $width=[int][math]::Max(1,[math]::Round($slideWidth*$scale))
      $height=[int][math]::Max(1,[math]::Round($slideHeight*$scale))
      $file=Join-Path $OutputDir ("chart-{0}.png" -f ($i+1))
      Require-SoleInstance 1
      $shape.Export($file,2,$width,$height,1)
      if(!(Test-Path -LiteralPath $file -PathType Leaf)){throw 'Chart export did not create a file'}
    } catch {if($_.Exception.Message -eq 'PPT_AGAIN_POWERPOINT_BUSY'){throw};$result.errorCode=if($_.Exception.Message -eq 'PPT_AGAIN_CHART_NOT_FOUND'){'POWERPOINT_CHART_NOT_FOUND'}else{'POWERPOINT_EXPORT_FAILED'}}
    $results+= $result
  }
  Require-SoleInstance 1
  $json=ConvertTo-Json -InputObject @($results) -Compress
  [IO.File]::WriteAllText((Join-Path $OutputDir 'result.json'),$json,(New-Object Text.UTF8Encoding($false)))
} finally {
  try {
    $expected=if($deck){1}else{0}
    if($securityChanged -and (Test-SoleInstance $expected)){
      try {if([int]$app.AutomationSecurity -eq 3){$app.AutomationSecurity=$originalSecurity}} catch {}
    }
    if($deck -and (Test-SoleInstance 1)){try {$deck.Close()} catch {}}
  } finally {
    Release-OwnReference $deck
    Release-OwnReference $app
    if($held){$mutex.ReleaseMutex()};$mutex.Dispose()
  }
}
