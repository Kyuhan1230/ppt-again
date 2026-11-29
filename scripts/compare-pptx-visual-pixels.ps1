param([Parameter(Mandatory=$true)][string]$RequestPath,[Parameter(Mandatory=$true)][string]$ResultPath)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
public static class PptAgainVisualPixels {
  public static long[] Compare(Bitmap a, Bitmap b) {
    var rectangle = new Rectangle(0, 0, a.Width, a.Height);
    BitmapData first = null, second = null;
    long changed = 0; int maximum = 0;
    try {
      first = a.LockBits(rectangle, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
      second = b.LockBits(rectangle, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
      byte[] left = new byte[a.Width * 4], right = new byte[a.Width * 4];
      for (int y = 0; y < a.Height; y++) {
        Marshal.Copy(IntPtr.Add(first.Scan0, y * first.Stride), left, 0, left.Length);
        Marshal.Copy(IntPtr.Add(second.Scan0, y * second.Stride), right, 0, right.Length);
        for (int x = 0; x < a.Width; x++) {
          bool differs = false;
          for (int c = 0; c < 4; c++) {int delta = Math.Abs(left[x * 4 + c] - right[x * 4 + c]); if (delta != 0) differs = true; if (delta > maximum) maximum = delta;}
          if (differs) changed++;
        }
      }
      return new long[] {changed, maximum};
    } finally {
      if (first != null) a.UnlockBits(first);
      if (second != null) b.UnlockBits(second);
    }
  }
}
"@
$requests=ConvertFrom-Json -InputObject (Get-Content -LiteralPath $RequestPath -Raw -Encoding UTF8)
if($requests -isnot [array]){$requests=@($requests)}
$results=@()
foreach($item in $requests){
  $a=$null;$b=$null
  try {
    $a=[System.Drawing.Bitmap]::new([string]$item.source)
    $b=[System.Drawing.Bitmap]::new([string]$item.result)
    if($a.Width -ne $b.Width -or $a.Height -ne $b.Height){$results+=@{status='not_run';reason='IMAGE_SIZE_MISMATCH';sourceSize=@{width=$a.Width;height=$a.Height};resultSize=@{width=$b.Width;height=$b.Height}};continue}
    $width=[int]$a.Width;$height=[int]$a.Height
    if($width -lt 1 -or $height -lt 1 -or $width -gt 8192 -or $height -gt 8192 -or ([long]$width*$height) -gt 16000000){throw 'INVALID_IMAGE_SIZE'}
    $diff=[PptAgainVisualPixels]::Compare($a,$b);$total=[long]$width*$height
    $results+=@{status='compared';width=$width;height=$height;changedPixels=$diff[0];totalPixels=$total;differenceRate=[double]$diff[0]/$total;maxChannelDelta=$diff[1]}
  } finally {if($a){$a.Dispose()};if($b){$b.Dispose()}}
}
$json=ConvertTo-Json -InputObject @($results) -Depth 6 -Compress
$stream=[IO.File]::Open($ResultPath,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
try {$writer=[IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($false));try{$writer.Write($json)}finally{$writer.Dispose()}}finally{$stream.Dispose()}
