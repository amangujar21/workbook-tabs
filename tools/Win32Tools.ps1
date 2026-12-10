# Test helpers: dump an Excel window tree and capture a window to PNG.
# Used only for development/testing; the add-in itself is pure VBA.
if (-not ('OTWin' -as [type])) {
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Text;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Collections.Generic;
public static class OTWin {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern IntPtr GetParent(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint f);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint f);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string c, string w);
  [DllImport("user32.dll")] public static extern int MapWindowPoints(IntPtr f, IntPtr t, ref RECT r, int n);
  public static RECT RectIn(IntPtr h, IntPtr parent){ RECT r; GetWindowRect(h,out r); MapWindowPoints(IntPtr.Zero,parent,ref r,2); return r; }
  public static string RectStr(IntPtr h, IntPtr parent){ var r=RectIn(h,parent); return r.L+","+r.T+","+r.R+","+r.B; }
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr v);
  [StructLayout(LayoutKind.Sequential)] public struct GUITHREADINFO { public int cbSize, flags; public IntPtr hwndActive, hwndFocus, hwndCapture, hwndMenuOwner, hwndMoveSize, hwndCaret; public RECT rcCaret; }
  [DllImport("user32.dll")] public static extern bool GetGUIThreadInfo(uint tid, ref GUITHREADINFO g);
  public static string FocusOf(IntPtr anyWindowOfThread){ uint pid; uint tid=GetWindowThreadProcessId(anyWindowOfThread,out pid); var g=new GUITHREADINFO(); g.cbSize=Marshal.SizeOf(g); GetGUIThreadInfo(tid,ref g); return string.Format("focus={0:X} [{1}] active={2:X}", g.hwndFocus.ToInt64(), Cls(g.hwndFocus), g.hwndActive.ToInt64()); }
  [DllImport("user32.dll")] public static extern bool ScreenToClient(IntPtr h, ref POINT p);
  [DllImport("user32.dll")] public static extern bool ClientToScreen(IntPtr h, ref POINT p);
  [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; }
  public static IntPtr Child(IntPtr p, string cls){ return FindWindowEx(p, IntPtr.Zero, cls, null); }
  // Post a mouse click (button: 1 left, 2 right, 4 middle) at client point x,y of window h.
  public static void Click(IntPtr h, int x, int y, int button, bool dbl){
    IntPtr lp = (IntPtr)((y << 16) | (x & 0xFFFF));
    uint dn = button==1?0x201u:(button==2?0x204u:0x207u); uint up = dn+1; uint dc = dn+2;
    IntPtr mk = (IntPtr)(button==1?1:(button==2?2:0x10));
    PostMessage(h, 0x200, IntPtr.Zero, lp);
    PostMessage(h, dn, mk, lp); PostMessage(h, up, IntPtr.Zero, lp);
    if(dbl){ PostMessage(h, dc, mk, lp); PostMessage(h, up, IntPtr.Zero, lp); } }
  public static void Move(IntPtr h, int x, int y, bool leftDown){ PostMessage(h, 0x200, (IntPtr)(leftDown?1:0), (IntPtr)((y << 16) | (x & 0xFFFF))); }
  public static void Down(IntPtr h, int x, int y){ PostMessage(h, 0x201, (IntPtr)1, (IntPtr)((y << 16) | (x & 0xFFFF))); }
  public static void Up(IntPtr h, int x, int y){ PostMessage(h, 0x202, IntPtr.Zero, (IntPtr)((y << 16) | (x & 0xFFFF))); }
  // Dialog boxes (#32770) of a process, with the text of their controls.
  public static List<string> Dialogs(uint pid, bool close){
    var res=new List<string>();
    foreach(var h in TopLevel(pid)){
      if(Cls(h)!="#32770" || !IsWindowVisible(h)) continue;
      var sb=new StringBuilder(Txt(h)+": ");
      EnumChildWindows(h,(c,x)=>{ var t=Txt(c); if(t.Length>0) sb.Append(t.Replace("\r"," ").Replace("\n"," ")).Append(" | "); return true;}, IntPtr.Zero);
      res.Add(sb.ToString());
      if(close) PostMessage(h, 0x10, IntPtr.Zero, IntPtr.Zero);
    }
    return res; }
  public static string Cls(IntPtr h){ var s=new StringBuilder(256); GetClassName(h,s,256); return s.ToString(); }
  public static string Txt(IntPtr h){ var s=new StringBuilder(256); GetWindowText(h,s,256); return s.ToString(); }
  public static List<IntPtr> TopLevel(uint pid){ var l=new List<IntPtr>(); EnumWindows((h,x)=>{uint p; GetWindowThreadProcessId(h,out p); if(p==pid) l.Add(h); return true;}, IntPtr.Zero); return l; }
  public static string Tree(IntPtr root){
    var sb=new StringBuilder(); RECT rr; GetWindowRect(root,out rr);
    Walk(root, 0, rr, sb); return sb.ToString(); }
  static void Walk(IntPtr h, int depth, RECT o, StringBuilder sb){
    RECT r; GetWindowRect(h,out r);
    sb.AppendFormat("{0}{1:X} [{2}] \"{3}\" vis={4} ({5},{6})-({7},{8}) {9}x{10}\n", new string(' ',depth*2), h.ToInt64(), Cls(h), Txt(h), IsWindowVisible(h)?1:0, r.L-o.L, r.T-o.T, r.R-o.L, r.B-o.T, r.R-r.L, r.B-r.T);
    var kids=new List<IntPtr>(); EnumChildWindows(h,(c,x)=>{ if(GetParent(c)==h) kids.Add(c); return true;}, IntPtr.Zero);
    foreach(var k in kids) Walk(k, depth+1, o, sb); }
  public static void Capture(IntPtr h, string path){
    RECT r; GetWindowRect(h,out r); int w=r.R-r.L, ht=r.B-r.T;
    using(var bmp=new Bitmap(w,ht,PixelFormat.Format32bppArgb)){ using(var g=Graphics.FromImage(bmp)){ var dc=g.GetHdc(); PrintWindow(h,dc,2); g.ReleaseHdc(dc);} bmp.Save(path,ImageFormat.Png);} }
  public static void CaptureRegion(IntPtr h, string path, int x, int y, int w, int ht){
    RECT r; GetWindowRect(h,out r);
    using(var full=new Bitmap(r.R-r.L,r.B-r.T,PixelFormat.Format32bppArgb)){ using(var g=Graphics.FromImage(full)){ var dc=g.GetHdc(); PrintWindow(h,dc,2); g.ReleaseHdc(dc);} 
      using(var crop=full.Clone(new Rectangle(x,y,Math.Min(w,full.Width-x),Math.Min(ht,full.Height-y)),full.PixelFormat)){ crop.Save(path,ImageFormat.Png);} } }
}
'@
}

# Real pixels, not DPI-virtualised ones (Excel is per-monitor DPI aware).
[void][OTWin]::SetProcessDpiAwarenessContext([IntPtr](-4))

function Get-OTExcel([string]$Anchor) {
  # Bind to the test Excel instance through a workbook file it has open.
  $wb = [Runtime.InteropServices.Marshal]::BindToMoniker($Anchor)
  return $wb.Application
}
