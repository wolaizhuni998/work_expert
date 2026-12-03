$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
try {
 $request=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::ReadLine())) | ConvertFrom-Json
 Add-Type -AssemblyName System.Drawing
 Add-Type -AssemblyName System.Windows.Forms
 Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class Desktop {
 [StructLayout(LayoutKind.Explicit, Size=40)] public struct Input {
  [FieldOffset(0)] public uint type;
  [FieldOffset(10)] public ushort scan;
  [FieldOffset(12)] public uint flags;
 }
 [DllImport("user32.dll")] static extern uint SendInput(uint count,Input[] inputs,int size);
 public static void TypeChar(char value) {
  if(IntPtr.Size!=8) throw new Exception("Requires Windows x64");
  Input down=new Input {type=1,scan=value,flags=4};
  Input up=down;
  up.flags=6;
  if(SendInput(2,new Input[]{down,up},40)!=2) throw new Exception("Windows rejected keyboard input");
 }
 [StructLayout(LayoutKind.Sequential)] public struct Rect {public int Left,Top,Right,Bottom;}
 [DllImport("user32.dll")] public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr value);
 [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
 [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
 [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h,out Rect r);
 [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h,IntPtr dc,uint flags);
 [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(System.Drawing.Point p);
 [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h,uint flags);
 [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y);
 [DllImport("user32.dll")] public static extern void mouse_event(uint f,uint x,uint y,uint data,UIntPtr extra);
}
"@ -ReferencedAssemblies System.Drawing
 [void][Desktop]::SetThreadDpiAwarenessContext([IntPtr](-4))
 $title=([string]$request.title).Trim()
 if (!$title) {throw 'Specify a window title'}
 $targets=@(Get-Process | Where-Object {$_.MainWindowHandle -ne 0 -and $_.MainWindowTitle.IndexOf($title,[StringComparison]::OrdinalIgnoreCase) -ge 0})
 if ($targets.Count -ne 1) {throw 'Open the target and provide a unique main window title'}
 $h=$targets[0].MainWindowHandle
 [void][Desktop]::SetForegroundWindow($h)
 Start-Sleep -Milliseconds 250
 function CheckTarget {
  if ([Desktop]::GetForegroundWindow() -ne $h) {throw 'Target lost focus. Bring the window to the front and retry.'}
 }
 CheckTarget
 $r=New-Object Desktop+Rect
 if (![Desktop]::GetWindowRect($h,[ref]$r)) {throw 'Cannot locate window'}
 $w=$r.Right-$r.Left
 $height=$r.Bottom-$r.Top
 if ($w -lt 1 -or $height -lt 1 -or $w*$height -gt 16000000) {throw 'Resize the target window'}
 switch ($request.action) {
  'screenshot' {}
  {$_ -in 'click','doubleClick'} {
   if ($null -eq $request.x -or $null -eq $request.y -or $request.x -lt 0 -or $request.y -lt 0 -or $request.x -ge $w -or $request.y -ge $height) {throw 'Coordinates outside window'}
   $point=[Drawing.Point]::new(($r.Left+$request.x),($r.Top+$request.y))
   if (![Desktop]::SetCursorPos($point.X,$point.Y)) {throw 'Cannot move pointer'}
   $count=if ($request.action -eq 'doubleClick') {2} else {1}
   for ($i=0;$i -lt $count;$i++) {
    CheckTarget
    if ([Desktop]::GetAncestor([Desktop]::WindowFromPoint($point),2) -ne $h) {throw 'Target is covered'}
    [Desktop]::mouse_event(2,0,0,0,[UIntPtr]::Zero)
    [Desktop]::mouse_event(4,0,0,0,[UIntPtr]::Zero)
   }
  }
  'type' {
   if (!$request.text -or $request.text.Length -gt 500) {throw 'Supply 1-500 characters'}
   foreach ($char in $request.text.ToCharArray()) {
    CheckTarget
    if ([char]::IsControl($char)) {throw 'Use a separate key action for control characters'}
    [Desktop]::TypeChar($char)
   }
  }
  'key' {
   if ($request.key -notin 'Enter','Tab','Escape','Backspace','Left','Right','Up','Down') {throw 'Unsupported key'}
   CheckTarget
   [Windows.Forms.SendKeys]::SendWait('{'+$request.key+'}')
  }
  default {throw 'Unsupported action'}
 }
 Start-Sleep -Milliseconds 180
 CheckTarget
 $bitmap=[Drawing.Bitmap]::new($w,$height)
 $graphics=[Drawing.Graphics]::FromImage($bitmap)
 $dc=$graphics.GetHdc()
 try {if (![Desktop]::PrintWindow($h,$dc,2)) {throw 'Cannot capture window'}} finally {$graphics.ReleaseHdc($dc);$graphics.Dispose()}
 $stream=[IO.MemoryStream]::new()
 $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::Jpeg)
 if ($stream.Length -gt 2000000) {throw 'Window image too large. Resize before continuing.'}
 @{info="Window image $w x $height pixels. Verify the result visually.";image=[Convert]::ToBase64String($stream.ToArray())} | ConvertTo-Json -Compress
} catch {
 @{error=$_.Exception.Message+'; check the window before repeating an action.'} | ConvertTo-Json -Compress
}
