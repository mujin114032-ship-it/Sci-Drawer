param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output,
 [Parameter(Mandatory)][string]$Equations,[double]$FullPt=12,[string]$Library="")
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
$out=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if ((Test-Path -LiteralPath $out) -or $FullPt -le 0) {throw 'Use an unused output path and a positive MathType Full size.'}
$items=@(Get-Content -Raw -Encoding UTF8 -LiteralPath $Equations | ConvertFrom-Json)
if (!$Library) {
 $bits=if ([Environment]::Is64BitProcess) {'64'} else {'32'}
 foreach ($base in @([Environment]::GetEnvironmentVariable('ProgramFiles(x86)'),$env:ProgramFiles)) {
  if (!$base) {continue}
  $tryPath=Join-Path $base "MathType\MathPage\$bits\MathPage.wll"
  if (Test-Path -LiteralPath $tryPath) {$Library=$tryPath;break}
 }
}
if (!$Library -or ![type]::GetTypeFromProgID('Equation.DSMT4')) {throw 'MathType is unavailable. Check with the user before installing it.'}
$Library=(Resolve-Path -LiteralPath $Library).Path
if (!$Library.EndsWith('\MathPage.wll') -or $Library.Contains('"')) {throw 'Specify MathPage.wll from a trusted MathType installation.'}
Add-Type @"
using System.Runtime.InteropServices;
using System;
public class MT {
 const string lib=@"$Library";
 [DllImport(lib)] public static extern int MTInitAPI(short flag,short t);
 [DllImport(lib)] public static extern int MTTermAPI();
 [DllImport(lib)] public static extern int MTSetEqnFromLangStr([MarshalAs(UnmanagedType.IDispatch)] object eq,int mode,[MarshalAs(UnmanagedType.LPWStr)] string tex,int len);
 [DllImport(lib)] public static extern int MTCloseOleObject(int save,[MarshalAs(UnmanagedType.IDispatch)] object eq);
}
"@
$ErrorActionPreference='Stop'

$app=New-Object -ComObject PowerPoint.Application

$doc=$app.Presentations.Open($src,-1,0,0)
$init=$false
try{
 if ($doc.Slides.Count -ne 1) {throw 'This helper requires a one-slide draft.'}
 if ([MT]::MTInitAPI(0,15) -le 0) {throw 'MathType initialization failed.'}
 $init=$true
 $sh=$doc.Slides.Item(1).Shapes
 function New-Formula($name,$eq,$cx,$cy,$scale){
  $q=$sh.AddOLEObject(20,20,-1,-1,"Equation.DSMT4")
  Start-Sleep -Milliseconds 420
  $ob=$q.OLEFormat.Object

  try {for ($ii=0; $ii -lt 5; $ii++){ $rc=[MT]::MTSetEqnFromLangStr($ob,1,$eq,$eq.Length); if ($rc -eq 0) {break}; Start-Sleep -Milliseconds 500}
  } finally {$close=[MT]::MTCloseOleObject(1,$ob)}
  if ($rc -ne 0 -or $close -ne 0){ throw "MathType $rc $close" }
  Start-Sleep -Milliseconds 420
  $q.Name=$name
  $q.LockAspectRatio=-1
  $q.Width=$scale*$q.Width
  $q.Left=$cx-$q.Width/2
  $q.Top=$cy-$q.Height/2
  "$name $($q.Width) $($q.Height)" | Write-Host
  return $q
 }


 foreach ($item in $items) {
  if (!$item.tex -or !$item.name -or $item.pt -le 0) {throw 'Each equation needs a name, TeX input, and a positive font size.'}
  $q=New-Formula ([string]$item.name) ([string]$item.tex) ([double]$item.x) ([double]$item.y) ([double]$item.pt/$FullPt)
  if ($q.Left -lt 0 -or $q.Top -lt 0 -or ($q.Left+$q.Width) -gt $doc.PageSetup.SlideWidth -or ($q.Top+$q.Height) -gt $doc.PageSetup.SlideHeight) {throw "Equation outside slide bounds: $($item.name)"}
 }
 $doc.SaveAs($out,24)
}finally{
 $doc.Saved=-1
 $doc.Close()
 if ($init) {$null=[MT]::MTTermAPI()}
}
