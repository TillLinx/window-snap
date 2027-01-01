using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace WindowSnap
{
    [StructLayout(LayoutKind.Sequential)]
    public struct RECT
    {
        public int Left, Top, Right, Bottom;
        public RECT(int l, int t, int r, int b) { Left = l; Top = t; Right = r; Bottom = b; }
        public int Width { get { return Right - Left; } }
        public int Height { get { return Bottom - Top; } }
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct POINT { public int X, Y; }

    public struct Margins { public int L, T, R, B; }

    internal static class Native
    {
        public const int EVENT_SYSTEM_MOVESIZESTART = 0x000A;
        public const int EVENT_SYSTEM_MOVESIZEEND = 0x000B;
        public const int EVENT_OBJECT_LOCATIONCHANGE = 0x800B;
        public const uint WINEVENT_OUTOFCONTEXT = 0x0000;
        public const uint WINEVENT_SKIPOWNPROCESS = 0x0002;
        public const int GWL_EXSTYLE = -20;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_APPWINDOW = 0x00040000;
        public const uint GW_OWNER = 4;
        public const uint SWP_NOZORDER = 0x0004;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const int SW_RESTORE = 9;
        public const uint MONITOR_DEFAULTTONEAREST = 2;
        public const uint SPI_SETDRAGFULLWINDOWS = 0x0025;
        public const uint SPIF_UPDATEINIFILE = 0x0001;
        public const uint SPIF_SENDCHANGE = 0x0002;

        [StructLayout(LayoutKind.Sequential)]
        public struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public int dwFlags;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct SIZE
        {
            public int cx;
            public int cy;
        }

        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        public struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
        public delegate void WinEventDelegate(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime);

        [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
        [DllImport("user32.dll")] public static extern IntPtr SetProcessDpiAwarenessContext(IntPtr dpiContext);
        [DllImport("user32.dll", SetLastError = true)] public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
        [DllImport("user32.dll", SetLastError = true)] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsZoomed(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
        [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr hWnd, int nIndex);
        [DllImport("user32.dll")] public static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);
        [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
        [DllImport("user32.dll")] public static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);
        [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT lpPoint);
        [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int vKey);
        [DllImport("user32.dll", SetLastError = true)] public static extern bool SystemParametersInfo(uint uiAction, uint uiParam, IntPtr pvParam, uint fWinIni);
        [DllImport("user32.dll")] public static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc, WinEventDelegate lpfnWinEventProc, uint idProcess, uint idThread, uint dwFlags);
        [DllImport("user32.dll")] public static extern bool UnhookWinEvent(IntPtr hWinEventHook);
        [DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out int pvAttribute, int cbAttribute);
        [DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out RECT pvAttribute, int cbAttribute);
        [DllImport("user32.dll", SetLastError = true)] public static extern IntPtr BeginDeferWindowPos(int nNumWindows);
        [DllImport("user32.dll", SetLastError = true)] public static extern IntPtr DeferWindowPos(IntPtr hWinPosInfo, IntPtr hWnd, IntPtr hWndInsertAfter, int x, int y, int cx, int cy, uint uFlags);
        [DllImport("user32.dll", SetLastError = true)] public static extern bool EndDeferWindowPos(IntPtr hWinPosInfo);
        [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);
        [DllImport("user32.dll", SetLastError = true)] public static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, ref POINT pptDst, ref SIZE psize, IntPtr hdcSrc, ref POINT pptSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);
        [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleDC(IntPtr hdc);
        [DllImport("gdi32.dll")] public static extern IntPtr SelectObject(IntPtr hdc, IntPtr hgdiobj);
        [DllImport("gdi32.dll")] public static extern bool DeleteObject(IntPtr hObject);
        [DllImport("gdi32.dll")] public static extern bool DeleteDC(IntPtr hdc);
    }

    internal sealed class SmoothFollower
    {
        private readonly object gate = new object();
        private IntPtr hwnd;
        private RECT target;
        private bool has;
        private long lastRequestMs;
        private readonly AutoResetEvent ev = new AutoResetEvent(false);
        private readonly Stopwatch clock = Stopwatch.StartNew();
        private const double TauMs = 18.0;
        public const uint SWP_FLAGS = Native.SWP_NOZORDER | Native.SWP_NOACTIVATE;

        public SmoothFollower()
        {
            Thread t = new Thread(Loop);
            t.IsBackground = true;
            t.Name = "SmoothFollower";
            t.Start();
        }

        public void Request(IntPtr h, RECT r)
        {
            lock (gate) { hwnd = h; target = r; has = true; lastRequestMs = clock.ElapsedMilliseconds; }
            ev.Set();
        }
        public void Cancel() { lock (gate) { has = false; } }

        private static bool Near(RECT a, RECT b, int tol)
        {
            return Math.Abs(a.Left - b.Left) <= tol && Math.Abs(a.Top - b.Top) <= tol
                && Math.Abs(a.Right - b.Right) <= tol && Math.Abs(a.Bottom - b.Bottom) <= tol;
        }

        private void Loop()
        {
            while (true)
            {
                ev.WaitOne();
                long last = clock.ElapsedMilliseconds;
                while (true)
                {
                    IntPtr h;
                    RECT tgt;
                    bool any;
                    long lastReq;
                    lock (gate) { any = has; h = hwnd; tgt = target; lastReq = lastRequestMs; }
                    if (!any) break;
                    if (clock.ElapsedMilliseconds - lastReq > 500) { lock (gate) { has = false; } break; }
                    RECT cur;
                    if (!Native.IsWindow(h) || !Native.GetWindowRect(h, out cur)) { lock (gate) { has = false; } break; }
                    if (Near(cur, tgt, 1))
                    {
                        lock (gate) { if (has && hwnd == h && Near(target, tgt, 1)) has = false; }
                        last = clock.ElapsedMilliseconds;
                        continue;
                    }
                    long now = clock.ElapsedMilliseconds;
                    double dt = now - last;
                    if (dt < 1) dt = 1;
                    if (dt > 32) dt = 32;
                    last = now;
                    double alpha = 1.0 - Math.Exp(-dt / TauMs);
                    RECT nr = new RECT(
                        cur.Left + (int)Math.Round((tgt.Left - cur.Left) * alpha),
                        cur.Top + (int)Math.Round((tgt.Top - cur.Top) * alpha),
                        cur.Right + (int)Math.Round((tgt.Right - cur.Right) * alpha),
                        cur.Bottom + (int)Math.Round((tgt.Bottom - cur.Bottom) * alpha));
                    if (Near(nr, tgt, 1)) nr = tgt;
                    if (Near(nr, cur, 0)) { Thread.Sleep(8); continue; }
                    Native.SetWindowPos(h, IntPtr.Zero, nr.Left, nr.Top, nr.Width, nr.Height, SWP_FLAGS);
                    Thread.Sleep(10);
                }
            }
        }
    }

    internal sealed class SnapAnimator
    {
        private readonly object gate = new object();
        private readonly AutoResetEvent wake = new AutoResetEvent(false);
        private readonly AutoResetEvent adaptWake = new AutoResetEvent(false);
        private readonly AutoResetEvent doneEv = new AutoResetEvent(false);
        private readonly Stopwatch clock = Stopwatch.StartNew();
        private readonly Thread thread;

        private bool jobActive;
        private bool jobRunning;
        private bool paused;
        private bool finishNow;
        private bool done;
        private bool needsAdapt;
        private bool needA, needB;
        private int clampStreakA;
        private int clampStreakB;
        private IntPtr hA, hB;
        private RECT fromA, toA, fromB, toB;
        private RECT origA, origB;
        private int durMs;
        private long startMs;
        private RECT actualA, actualB;
        public static Action<string> Trace;

        public SnapAnimator()
        {
            thread = new Thread(Loop);
            thread.IsBackground = true;
            thread.Name = "SnapAnimator";
            thread.Start();
        }

        public bool IsActive { get { lock (gate) { return jobActive; } } }
        public bool Done { get { lock (gate) { return done; } } }
        public bool NeedsAdapt { get { lock (gate) { return needsAdapt; } } }
        public bool NeedA { get { lock (gate) { return needA; } } }
        public bool NeedB { get { lock (gate) { return needB; } } }

        public void Start(IntPtr a, RECT fA, RECT tA, IntPtr b, RECT fB, RECT tB, int durationMs)
        {
            lock (gate)
            {
                hA = a; fromA = fA; toA = tA;
                hB = b; fromB = fB; toB = tB;
                origA = fA; origB = fB;
                durMs = durationMs;
                startMs = clock.ElapsedMilliseconds;
                jobActive = true; jobRunning = true; paused = false; finishNow = false;
                done = false; needsAdapt = false;
                needA = false; needB = false;
                clampStreakA = 0; clampStreakB = 0;
                actualA = fA; actualB = fB;
            }
            doneEv.Reset();
            wake.Set();
        }

        public void GetActual(out RECT a, out RECT b) { lock (gate) { a = actualA; b = actualB; } }

        public int RemainingMs
        {
            get
            {
                lock (gate)
                {
                    long r = durMs - (clock.ElapsedMilliseconds - startMs);
                    if (r < 0) r = 0;
                    if (r > int.MaxValue) r = int.MaxValue;
                    return (int)r;
                }
            }
        }

        public void Continue(RECT fA, RECT tA, RECT fB, RECT tB, int durationMs)
        {
            lock (gate)
            {
                if (!jobActive) return;
                fromA = fA; toA = tA; fromB = fB; toB = tB;
                durMs = Math.Max(60, durationMs);
                startMs = clock.ElapsedMilliseconds;
                paused = false; needsAdapt = false; jobRunning = true;
                needA = false; needB = false;
                clampStreakA = 0; clampStreakB = 0;
            }
            adaptWake.Set();
        }

        public void AbortJob()
        {
            if (!IsActive) return;
            bool wasPaused;
            lock (gate)
            {
                if (!jobActive) return;
                wasPaused = paused;
                jobActive = false; jobRunning = false; paused = false; needsAdapt = false; done = true;
            }
            if (wasPaused) adaptWake.Set();
            doneEv.Set();
        }

        // glide back to the pre-animation rects (used when the layout turns out infeasible)
        public void ReturnToOrigin(int durationMs)
        {
            lock (gate)
            {
                if (!jobActive) return;
                fromA = actualA; fromB = actualB;
                toA = origA; toB = origB;
                durMs = Math.Max(80, durationMs);
                startMs = clock.ElapsedMilliseconds;
                paused = false; needsAdapt = false; jobRunning = true; finishNow = false;
                needA = false; needB = false;
                clampStreakA = 0; clampStreakB = 0;
            }
            adaptWake.Set();
        }

        public void FinishNow()
        {
            if (!IsActive) return;
            bool wasPaused;
            lock (gate)
            {
                if (!jobActive) return;
                finishNow = true;
                wasPaused = paused;
            }
            if (wasPaused) adaptWake.Set();
            doneEv.WaitOne(150);
        }

        private static bool Near(RECT a, RECT b, int tol)
        {
            return Math.Abs(a.Left - b.Left) <= tol && Math.Abs(a.Top - b.Top) <= tol
                && Math.Abs(a.Right - b.Right) <= tol && Math.Abs(a.Bottom - b.Bottom) <= tol;
        }

        private static RECT Lerp(RECT a, RECT b, double e)
        {
            return new RECT(
                (int)Math.Round(a.Left + (b.Left - a.Left) * e),
                (int)Math.Round(a.Top + (b.Top - a.Top) * e),
                (int)Math.Round(a.Right + (b.Right - a.Right) * e),
                (int)Math.Round(a.Bottom + (b.Bottom - a.Bottom) * e));
        }

        private static void ApplyPair(IntPtr a, RECT ra, IntPtr b, RECT rb)
        {
            uint flags = Native.SWP_NOZORDER | Native.SWP_NOACTIVATE;
            IntPtr hd = Native.BeginDeferWindowPos(2);
            if (hd != IntPtr.Zero)
            {
                IntPtr r1 = Native.DeferWindowPos(hd, a, IntPtr.Zero, ra.Left, ra.Top, ra.Width, ra.Height, flags);
                if (r1 != IntPtr.Zero)
                {
                    IntPtr r2 = Native.DeferWindowPos(r1, b, IntPtr.Zero, rb.Left, rb.Top, rb.Width, rb.Height, flags);
                    if (r2 != IntPtr.Zero) { Native.EndDeferWindowPos(r2); return; }
                }
            }
            if (Native.IsWindow(a)) Native.SetWindowPos(a, IntPtr.Zero, ra.Left, ra.Top, ra.Width, ra.Height, flags);
            if (Native.IsWindow(b)) Native.SetWindowPos(b, IntPtr.Zero, rb.Left, rb.Top, rb.Width, rb.Height, flags);
        }

        private void Loop()
        {
            while (true)
            {
                wake.WaitOne();
                while (true)
                {
                    bool active, run, finish, pausedNow;
                    IntPtr a, b;
                    RECT fa, ta, fb, tb;
                    int dur;
                    long st;
                    lock (gate)
                    {
                        active = jobActive;
                        pausedNow = paused;
                        run = jobActive && jobRunning && !paused;
                        finish = finishNow;
                        a = hA; b = hB; fa = fromA; ta = toA; fb = fromB; tb = toB;
                        dur = durMs; st = startMs;
                    }
                    if (!active) break;
                    if (finish) { CompleteToTargets(); continue; }
                    if (pausedNow) { adaptWake.WaitOne(); continue; }
                    if (!run) break;
                    double t = dur <= 0 ? 1.0 : (double)(clock.ElapsedMilliseconds - st) / dur;
                    if (t >= 1.0) { CompleteToTargets(); continue; }
                    if (t < 0) t = 0;
                    double e = 1.0 - Math.Pow(1.0 - t, 3.0);
                    RECT ra = Lerp(fa, ta, e);
                    RECT rb = Lerp(fb, tb, e);
                    if (!Native.IsWindow(a) || !Native.IsWindow(b))
                    {
                        lock (gate) { jobActive = false; jobRunning = false; paused = false; needsAdapt = false; done = true; }
                        doneEv.Set();
                        break;
                    }
                    ApplyPair(a, ra, b, rb);
                    RECT ar, br;
                    bool okA = Native.GetWindowRect(a, out ar);
                    bool okB = Native.GetWindowRect(b, out br);
                    if (Trace != null) Trace("anim t=" + t.ToString("F2") + " wantA=" + ra.Width + " actA=" + (okA ? ar.Width : -1) + " wantB=" + rb.Width + " actB=" + (okB ? br.Width : -1));
                    lock (gate)
                    {
                        actualA = okA ? ar : ra;
                        actualB = okB ? br : rb;
                    }
                    // require two consecutive frames before trusting a clamp signal
                    if (okA && ar.Width > ra.Width + 4) clampStreakA++; else clampStreakA = 0;
                    if (okB && br.Width > rb.Width + 4) clampStreakB++; else clampStreakB = 0;
                    if (clampStreakA >= 2 || clampStreakB >= 2)
                    {
                        lock (gate)
                        {
                            needA = clampStreakA >= 2;
                            needB = clampStreakB >= 2;
                            paused = true;
                            needsAdapt = true;
                        }
                        continue;
                    }
                    if ((Native.GetAsyncKeyState(0x01) & 0x8000) != 0)
                    {
                        lock (gate) { finishNow = true; }
                        continue;
                    }
                    Thread.Sleep(12);
                }
            }
        }

        private void CompleteToTargets()
        {
            IntPtr a, b;
            RECT ta, tb;
            lock (gate) { a = hA; b = hB; ta = toA; tb = toB; }
            if (Native.IsWindow(a) && Native.IsWindow(b)) ApplyPair(a, ta, b, tb);
            else
            {
                uint flags = Native.SWP_NOZORDER | Native.SWP_NOACTIVATE;
                if (Native.IsWindow(a)) Native.SetWindowPos(a, IntPtr.Zero, ta.Left, ta.Top, ta.Width, ta.Height, flags);
                if (Native.IsWindow(b)) Native.SetWindowPos(b, IntPtr.Zero, tb.Left, tb.Top, tb.Width, tb.Height, flags);
            }
            lock (gate)
            {
                actualA = ta; actualB = tb;
                jobActive = false; jobRunning = false; paused = false; finishNow = false; needsAdapt = false; done = true;
            }
            doneEv.Set();
        }
    }

    internal sealed class PreviewForm : Form
    {
        private readonly System.Windows.Forms.Timer animTimer;
        private DateTime fadeStart;
        private const double FadeMs = 90.0;
        private const int StartAlpha = 30;
        private const int TargetAlpha = 255;
        // metaball droplet hint: two round droplets at the contact seam merge into one round drop
        private const int SurfaceW = 64;
        private const int SurfaceH = 40;
        private const float DropR = 12f;
        private const float FieldThreshold = 0.12f;
        private const float SepFactor = 1.5f;
        private const float MaxSep = 24f;
        private const int BackdropMargin = 12;
        private const int BlurRadius = 5;
        private const float LensMag = 1.18f;
        private const float GlassAlpha = 0.84f;
        private const float Milk = 0.22f;
        private const float Brighten = 4f;
        private const float RimMin = 0.22f;
        private const float RimMax = 1.0f;
        private const float DarkMin = 0.03f;
        private const float DarkMax = 0.10f;
        private const float HaloAlpha = 0.14f;
        private const float GlintAlpha = 0.45f;
        private static readonly float[] SubOffs = { -1f / 3f, 0f, 1f / 3f };
        private IntPtr memDc = IntPtr.Zero;
        private IntPtr hBitmap = IntPtr.Zero;
        private IntPtr stockBitmap = IntPtr.Zero;
        private int originX, originY;
        private int lastAlpha = TargetAlpha;
        private float targetSep;
        private float currentSep;
        private readonly byte[] pixelBuf = new byte[SurfaceW * SurfaceH * 4];
        private int[] blurR, blurG, blurB;
        private int capX, capY, capW, capH;

        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                cp.ExStyle |= 0x00000080; // WS_EX_TOOLWINDOW
                cp.ExStyle |= 0x00000020; // WS_EX_TRANSPARENT (click-through)
                cp.ExStyle |= 0x00080000; // WS_EX_LAYERED (per-pixel alpha via UpdateLayeredWindow)
                return cp;
            }
        }

        public PreviewForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            SetStyle(ControlStyles.UserPaint | ControlStyles.Opaque | ControlStyles.AllPaintingInWmPaint, true);
            animTimer = new System.Windows.Forms.Timer();
            animTimer.Interval = 16;
            animTimer.Tick += OnTick;
        }

        protected override void OnPaint(PaintEventArgs e) { }
        protected override void OnPaintBackground(PaintEventArgs e) { }

        private static float SmoothStep(float x)
        {
            if (x <= 0f) return 0f;
            if (x >= 1f) return 1f;
            return x * x * (3f - 2f * x);
        }

        // Liquid Glass droplets: refracted/magnified blurred backdrop, low-opacity clear glass,
        // dark thin edge, bright directional rim + top-left glint, soft drop shadow
        private void RenderPixels(float sep)
        {
            float frac = (float)Math.Sqrt(1.0 - Math.Sqrt(FieldThreshold));
            float rK = DropR / frac;
            float rk2 = rK * rK;
            float cx = SurfaceW * 0.5f;
            float cy = SurfaceH * 0.5f;
            float half = sep * 0.5f;
            float th = FieldThreshold;
            float haloTh = th * 0.20f;
            float haloRange = th * 1.5f;
            float lensCx = originX + cx;
            float lensCy = originY + cy;
            const float lx = -0.55f, ly = -0.835f;
            float glintSigma2 = 2f * (DropR * 0.30f) * (DropR * 0.30f);
            float glintOffX = DropR * 0.30f;
            float glintOffY = DropR * 0.34f;
            int stride = SurfaceW * 4;
            for (int y = 0; y < SurfaceH; y++)
            {
                float yMid = y + 0.5f - cy;
                if (Math.Abs(yMid) > rK + 0.8f)
                {
                    Array.Clear(pixelBuf, y * stride, stride);
                    continue;
                }
                int row = y * stride;
                float syG = lensCy + (originY + y + 0.5f - lensCy) / LensMag - 0.5f;
                for (int x = 0; x < SurfaceW; x++)
                {
                    float sxG = lensCx + (originX + x + 0.5f - lensCx) / LensMag - 0.5f;
                    float bu = sxG - capX, bv = syG - capY;
                    int iu = (int)Math.Floor(bu), iv = (int)Math.Floor(bv);
                    float fu = bu - iu, fv = bv - iv;
                    int iu0 = Math.Max(0, Math.Min(capW - 1, iu));
                    int iu1 = Math.Max(0, Math.Min(capW - 1, iu + 1));
                    int iv0 = Math.Max(0, Math.Min(capH - 1, iv));
                    int iv1 = Math.Max(0, Math.Min(capH - 1, iv + 1));
                    float w00 = (1f - fu) * (1f - fv), w10 = fu * (1f - fv), w01 = (1f - fu) * fv, w11 = fu * fv;
                    float bR = 128f, bG = 128f, bB = 128f;
                    if (blurR != null)
                    {
                        int i00 = iv0 * capW + iu0, i10 = iv0 * capW + iu1, i01 = iv1 * capW + iu0, i11 = iv1 * capW + iu1;
                        bR = blurR[i00] * w00 + blurR[i10] * w10 + blurR[i01] * w01 + blurR[i11] * w11;
                        bG = blurG[i00] * w00 + blurG[i10] * w10 + blurG[i01] * w01 + blurG[i11] * w11;
                        bB = blurB[i00] * w00 + blurB[i10] * w10 + blurB[i01] * w01 + blurB[i11] * w11;
                    }
                    float lum = (bR + bG + bB) / 3f;
                    bR = bR * 0.80f + lum * 0.20f;
                    bG = bG * 0.80f + lum * 0.20f;
                    bB = bB * 0.80f + lum * 0.20f;
                    float glR = bR * (1f - Milk) + 255f * Milk + Brighten;
                    float glG = bG * (1f - Milk) + 255f * Milk + Brighten;
                    float glB = bB * (1f - Milk) + 255f * Milk + Brighten;
                    if (glR > 255f) glR = 255f;
                    if (glG > 255f) glG = 255f;
                    if (glB > 255f) glB = 255f;
                    float sumR = 0f, sumG = 0f, sumB = 0f, sumA = 0f;
                    for (int sy = 0; sy < 3; sy++)
                    {
                        float dy = y + 0.5f + SubOffs[sy] - cy;
                        float dy2 = dy * dy;
                        float dyS = dy - 2.0f;
                        float dyS2 = dyS * dyS;
                        for (int sx = 0; sx < 3; sx++)
                        {
                            float dx = x + 0.5f + SubOffs[sx] - cx;
                            float field = 0f, gx = 0f, gy = 0f;
                            float fieldS = 0f;
                            float d1 = dx + half;
                            float q = 1f - (d1 * d1 + dy2) / rk2;
                            if (q > 0f)
                            {
                                field += q * q;
                                gx -= 4f * q * d1 / rk2;
                                gy -= 4f * q * dy / rk2;
                            }
                            float d2 = dx - half;
                            q = 1f - (d2 * d2 + dy2) / rk2;
                            if (q > 0f)
                            {
                                field += q * q;
                                gx -= 4f * q * d2 / rk2;
                                gy -= 4f * q * dy / rk2;
                            }
                            float d1s = d1 - 1.2f;
                            float qs = 1f - (d1s * d1s + dyS2) / rk2;
                            if (qs > 0f) fieldS += qs * qs;
                            float d2s = d2 - 1.2f;
                            qs = 1f - (d2s * d2s + dyS2) / rk2;
                            if (qs > 0f) fieldS += qs * qs;
                            float s = SmoothStep((field - th) / 0.16f);
                            float haloA = SmoothStep((fieldS - haloTh) / haloRange) * HaloAlpha;
                            if (s <= 0f && haloA <= 0f) continue;
                            float inner = SmoothStep((field - th) / 0.45f);
                            float rimBand = s - inner;
                            if (rimBand < 0f) rimBand = 0f;
                            float nx = -gx, ny = -gy;
                            float glen = (float)Math.Sqrt(nx * nx + ny * ny) + 1e-6f;
                            nx /= glen;
                            ny /= glen;
                            float facing = nx * lx + ny * ly;
                            if (facing < -1f) facing = -1f; else if (facing > 1f) facing = 1f;
                            float glassA = s * GlassAlpha;
                            float A = glassA + haloA * (1f - glassA);
                            float cr = glR * glassA;
                            float cg = glG * glassA;
                            float cb = glB * glassA;
                            float darkA = rimBand * (DarkMin + DarkMax * Math.Max(-facing, 0f));
                            if (darkA > 0f)
                            {
                                cr *= (1f - darkA);
                                cg *= (1f - darkA);
                                cb *= (1f - darkA);
                                A = darkA + A * (1f - darkA);
                            }
                            float posFacing = facing > 0f ? facing : 0f;
                            float rimA = rimBand * (RimMin + (RimMax - RimMin) * (float)Math.Pow(posFacing, 1.2));
                            if (rimA > 0f)
                            {
                                cr = 255f * rimA + cr * (1f - rimA);
                                cg = 255f * rimA + cg * (1f - rimA);
                                cb = 255f * rimA + cb * (1f - rimA);
                                A = rimA + A * (1f - rimA);
                            }
                            if (GlintAlpha > 0f && inner > 0f)
                            {
                                float px = x + 0.5f + SubOffs[sx];
                                float py = y + 0.5f + SubOffs[sy];
                                float g1x = px - (cx - half - glintOffX);
                                float g1y = py - (cy - glintOffY);
                                float gauss = (float)Math.Exp(-(g1x * g1x + g1y * g1y) / glintSigma2);
                                float g2x = px - (cx + half - glintOffX);
                                float g2y = py - (cy - glintOffY);
                                float g2 = (float)Math.Exp(-(g2x * g2x + g2y * g2y) / glintSigma2);
                                if (g2 > gauss) gauss = g2;
                                float spec = gauss * inner * GlintAlpha;
                                if (spec > 0.001f)
                                {
                                    cr = 255f * spec + cr * (1f - spec);
                                    cg = 255f * spec + cg * (1f - spec);
                                    cb = 255f * spec + cb * (1f - spec);
                                    A = spec + A * (1f - spec);
                                }
                            }
                            sumR += cr;
                            sumG += cg;
                            sumB += cb;
                            sumA += A;
                        }
                    }
                    int i = row + x * 4;
                    if (sumA <= 0.0005f * 9f)
                    {
                        pixelBuf[i] = 0;
                        pixelBuf[i + 1] = 0;
                        pixelBuf[i + 2] = 0;
                        pixelBuf[i + 3] = 0;
                        continue;
                    }
                    // premultiplied RGBA (UpdateLayeredWindow AlphaFormat=1)
                    pixelBuf[i] = (byte)(sumB / 9f + 0.5f);
                    pixelBuf[i + 1] = (byte)(sumG / 9f + 0.5f);
                    pixelBuf[i + 2] = (byte)(sumR / 9f + 0.5f);
                    pixelBuf[i + 3] = (byte)(sumA / 9f * 255f + 0.5f);
                }
            }
        }

        private void CaptureBackdrop(int newOx, int newOy, RECT work)
        {
            int rx = newOx - BackdropMargin;
            int ry = newOy - BackdropMargin;
            int x0 = Math.Max(rx, work.Left);
            int y0 = Math.Max(ry, work.Top);
            int x1 = Math.Min(rx + SurfaceW + BackdropMargin * 2, work.Right);
            int y1 = Math.Min(ry + SurfaceH + BackdropMargin * 2, work.Bottom);
            if (x1 - x0 < 2 || y1 - y0 < 2) return;
            int cw = x1 - x0, ch = y1 - y0;
            int[] r = new int[cw * ch], g = new int[cw * ch], b = new int[cw * ch];
            using (Bitmap bmp = new Bitmap(cw, ch, PixelFormat.Format32bppArgb))
            {
                using (Graphics gr = Graphics.FromImage(bmp))
                    gr.CopyFromScreen(x0, y0, 0, 0, new Size(cw, ch), CopyPixelOperation.SourceCopy);
                BitmapData data = bmp.LockBits(new Rectangle(0, 0, cw, ch), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                try
                {
                    byte[] buf = new byte[data.Stride * ch];
                    Marshal.Copy(data.Scan0, buf, 0, buf.Length);
                    bool recover = Visible;
                    int oldOx = originX, oldOy = originY;
                    float blend = lastAlpha / 255f;
                    for (int j = 0; j < ch; j++)
                    {
                        int y = y0 + j;
                        int srcRow = j * data.Stride;
                        int dstRow = j * cw;
                        bool inY = recover && y >= oldOy && y < oldOy + SurfaceH;
                        for (int i = 0; i < cw; i++)
                        {
                            int x = x0 + i;
                            int p = srcRow + i * 4;
                            float bb = buf[p], gg = buf[p + 1], rr = buf[p + 2];
                            if (inY && x >= oldOx && x < oldOx + SurfaceW)
                            {
                                // undo our own on-screen droplet so the backdrop stays clean
                                int oi = ((y - oldOy) * SurfaceW + (x - oldOx)) * 4;
                                float ea = (pixelBuf[oi + 3] / 255f) * blend;
                                float den = 1f - ea;
                                if (den > 0.03f)
                                {
                                    bb = (bb - pixelBuf[oi] * blend) / den;
                                    gg = (gg - pixelBuf[oi + 1] * blend) / den;
                                    rr = (rr - pixelBuf[oi + 2] * blend) / den;
                                    if (bb < 0f) bb = 0f; else if (bb > 255f) bb = 255f;
                                    if (gg < 0f) gg = 0f; else if (gg > 255f) gg = 255f;
                                    if (rr < 0f) rr = 0f; else if (rr > 255f) rr = 255f;
                                }
                            }
                            int idx = dstRow + i;
                            b[idx] = (int)(bb + 0.5f);
                            g[idx] = (int)(gg + 0.5f);
                            r[idx] = (int)(rr + 0.5f);
                        }
                    }
                }
                finally { bmp.UnlockBits(data); }
            }
            // two separable box-blur iterations per channel -> smooth frosted glass
            int[] tr = new int[cw * ch];
            BlurChannel(r, tr, cw, ch);
            BlurChannel(g, tr, cw, ch);
            BlurChannel(b, tr, cw, ch);
            capX = x0;
            capY = y0;
            capW = cw;
            capH = ch;
            blurR = r;
            blurG = g;
            blurB = b;
        }

        private static void BlurChannel(int[] a, int[] tmp, int w, int h)
        {
            BlurPass(a, tmp, w, h, true);
            BlurPass(tmp, a, w, h, false);
            BlurPass(a, tmp, w, h, true);
            BlurPass(tmp, a, w, h, false);
        }

        private static void BlurPass(int[] src, int[] dst, int w, int h, bool horizontal)
        {
            int rad = BlurRadius;
            int denom = rad * 2 + 1;
            if (horizontal)
            {
                for (int y = 0; y < h; y++)
                {
                    int row = y * w;
                    for (int x = 0; x < w; x++)
                    {
                        int sum = 0;
                        for (int k = -rad; k <= rad; k++)
                        {
                            int xx = x + k;
                            if (xx < 0) xx = 0; else if (xx >= w) xx = w - 1;
                            sum += src[row + xx];
                        }
                        dst[row + x] = sum / denom;
                    }
                }
            }
            else
            {
                for (int y = 0; y < h; y++)
                {
                    for (int x = 0; x < w; x++)
                    {
                        int sum = 0;
                        for (int k = -rad; k <= rad; k++)
                        {
                            int yy = y + k;
                            if (yy < 0) yy = 0; else if (yy >= h) yy = h - 1;
                            sum += src[yy * w + x];
                        }
                        dst[y * w + x] = sum / denom;
                    }
                }
            }
        }

        private void RenderSurface()
        {
            RenderPixels(currentSep);
            using (Bitmap bmp = new Bitmap(SurfaceW, SurfaceH, PixelFormat.Format32bppArgb))
            {
                BitmapData data = bmp.LockBits(new Rectangle(0, 0, SurfaceW, SurfaceH), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
                try
                {
                    int rowBytes = SurfaceW * 4;
                    if (data.Stride == rowBytes)
                    {
                        Marshal.Copy(pixelBuf, 0, data.Scan0, pixelBuf.Length);
                    }
                    else
                    {
                        for (int y = 0; y < SurfaceH; y++)
                            Marshal.Copy(pixelBuf, y * rowBytes, new IntPtr(data.Scan0.ToInt64() + (long)y * data.Stride), rowBytes);
                    }
                }
                finally { bmp.UnlockBits(data); }
                IntPtr newBmp = bmp.GetHbitmap(Color.FromArgb(0));
                ReplaceBitmap(newBmp);
            }
        }

        private void ReplaceBitmap(IntPtr newBmp)
        {
            if (memDc == IntPtr.Zero)
            {
                memDc = Native.CreateCompatibleDC(IntPtr.Zero);
                stockBitmap = Native.SelectObject(memDc, newBmp);
            }
            else
            {
                if (stockBitmap != IntPtr.Zero) Native.SelectObject(memDc, stockBitmap);
                if (hBitmap != IntPtr.Zero) Native.DeleteObject(hBitmap);
                Native.SelectObject(memDc, newBmp);
            }
            hBitmap = newBmp;
        }

        private void ReleaseSurface()
        {
            if (memDc != IntPtr.Zero)
            {
                if (stockBitmap != IntPtr.Zero) Native.SelectObject(memDc, stockBitmap);
                Native.DeleteDC(memDc);
                memDc = IntPtr.Zero;
            }
            stockBitmap = IntPtr.Zero;
            if (hBitmap != IntPtr.Zero)
            {
                Native.DeleteObject(hBitmap);
                hBitmap = IntPtr.Zero;
            }
        }

        private void Present(int alpha)
        {
            if (memDc == IntPtr.Zero) return;
            IntPtr hdc = Native.GetDC(IntPtr.Zero);
            Native.SIZE size;
            size.cx = SurfaceW;
            size.cy = SurfaceH;
            POINT dst;
            dst.X = originX;
            dst.Y = originY;
            POINT src;
            src.X = 0;
            src.Y = 0;
            Native.BLENDFUNCTION blend;
            blend.BlendOp = 0;
            blend.BlendFlags = 0;
            blend.SourceConstantAlpha = (byte)alpha;
            blend.AlphaFormat = 1;
            Native.UpdateLayeredWindow(Handle, hdc, ref dst, ref size, memDc, ref src, 0, ref blend, 2);
            Native.ReleaseDC(IntPtr.Zero, hdc);
        }

        private void OnTick(object sender, EventArgs e)
        {
            bool alphaChanged = false;
            if (lastAlpha < TargetAlpha)
            {
                double t = (DateTime.UtcNow - fadeStart).TotalMilliseconds / FadeMs;
                if (t >= 1.0) lastAlpha = TargetAlpha;
                else
                {
                    if (t < 0) t = 0;
                    double ease = 1.0 - (1.0 - t) * (1.0 - t);
                    lastAlpha = (int)Math.Round(StartAlpha + (TargetAlpha - StartAlpha) * ease);
                }
                alphaChanged = true;
            }
            bool sepChanged = false;
            float diff = targetSep - currentSep;
            if (Math.Abs(diff) > 0.05f)
            {
                currentSep += diff * 0.25f;
                if (Math.Abs(targetSep - currentSep) < 0.08f) currentSep = targetSep;
                sepChanged = true;
            }
            if (sepChanged) RenderSurface();
            if (sepChanged || alphaChanged) Present(lastAlpha);
            if (lastAlpha >= TargetAlpha && Math.Abs(targetSep - currentSep) <= 0.05f)
                animTimer.Stop();
        }

        public void ShowDrops(int targetEdgeX, int draggedEdgeX, int midY, RECT work)
        {
            if (work.Width <= 0 || work.Height <= 0) { HidePreview(); return; }
            int gap = Math.Abs(draggedEdgeX - targetEdgeX);
            if (gap > 16) gap = 16;
            float newSep = gap * SepFactor;
            float cx = (targetEdgeX + draggedEdgeX) * 0.5f;
            int ox = (int)Math.Round(cx) - SurfaceW / 2;
            int oy = midY - SurfaceH / 2;
            int maxOx = work.Right - SurfaceW;
            if (maxOx < work.Left) maxOx = work.Left;
            if (ox < work.Left) ox = work.Left;
            if (ox > maxOx) ox = maxOx;
            int maxOy = work.Bottom - SurfaceH;
            if (maxOy < work.Top) maxOy = work.Top;
            if (oy < work.Top) oy = work.Top;
            if (oy > maxOy) oy = maxOy;
            if (Visible && ox == originX && oy == originY && Math.Abs(newSep - targetSep) < 0.01f)
                return;
            targetSep = newSep;
            CaptureBackdrop(ox, oy, work);
            originX = ox;
            originY = oy;
            Rectangle want = new Rectangle(ox, oy, SurfaceW, SurfaceH);
            if (Bounds != want) Bounds = want;
            if (!Visible)
            {
                lastAlpha = StartAlpha;
                currentSep = MaxSep;
                RenderSurface();
                Show();
                // stay above other topmost windows (e.g. always-on-top charts/tools)
                Native.SetWindowPos(Handle, new IntPtr(-1), 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010);
                Present(lastAlpha);
                fadeStart = DateTime.UtcNow;
                if (!animTimer.Enabled) animTimer.Start();
            }
            else
            {
                RenderSurface();
                Present(lastAlpha);
                if (!animTimer.Enabled && (Math.Abs(targetSep - currentSep) > 0.05f || lastAlpha < TargetAlpha))
                    animTimer.Start();
            }
        }

        public void HidePreview()
        {
            if (animTimer.Enabled) animTimer.Stop();
            if (Visible) Hide();
            ReleaseSurface();
        }

        protected override void Dispose(bool disposing)
        {
            ReleaseSurface();
            if (disposing && animTimer != null) animTimer.Dispose();
            base.Dispose(disposing);
        }
    }

    internal sealed class PairInfo
    {
        public IntPtr A, B;      // horizontal pair: A = left, B = right
        public uint PidA, PidB;
        public RECT Union;
        public RECT RectA, RectB;
        public int MinWA, MinWB; // observed minimum widths (0 = unknown)
        public Margins MargA, MargB;
        public bool MargSet;
        public DateTime BusyUntil;
        public bool Contains(IntPtr h) { return h == A || h == B; }
    }

    internal sealed class SnapContext : ApplicationContext
    {
        private const int MinPartnerSize = 120;
        private const int HalfTolerance = 4;
        private const int ValidTolerance = 4;
        private const int BorderTol = 16;
        private const long MinCandidateArea = 40000;
        private const uint SWP_FLAGS = Native.SWP_NOZORDER | Native.SWP_NOACTIVATE;

        private readonly int myPid;
        private readonly HashSet<string> shellClasses;
        private readonly bool debug;
        private StreamWriter logWriter;

        private NotifyIcon tray;
        private ToolStripMenuItem pauseItem;
        private ToolStripMenuItem autoStartItem;
        private PreviewForm preview;
        private SmoothFollower follower;
        private SnapAnimator animator;
        private PairInfo animPair;

        private IntPtr hookMove = IntPtr.Zero;
        private IntPtr hookLoc = IntPtr.Zero;
        private Native.WinEventDelegate moveProc;
        private Native.WinEventDelegate locProc;

        private System.Windows.Forms.Timer pollTimer;
        private System.Windows.Forms.Timer taskTimer;
        private System.Windows.Forms.Timer animWatch;
        private readonly List<SchedTask> tasks = new List<SchedTask>();

        private readonly StringBuilder clsBuf = new StringBuilder(256);
        private readonly Dictionary<IntPtr, string> classCache = new Dictionary<IntPtr, string>();
        private int lastPvX = int.MinValue;
        private int lastPvY = int.MinValue;
        private RECT lastPvRect;

        private bool paused;
        private PairInfo pair;

        // live drag state
        private IntPtr dragHwnd = IntPtr.Zero;
        private uint dragPid;
        private RECT dragStartRect;
        private int dragStartVisW;
        private bool dragStartedMax;
        private bool dragActive;
        private bool dragResized;
        private bool dragMoved;
        private DateTime lastLocTime = DateTime.MinValue;
        private DateTime lastPreviewCalc = DateTime.MinValue;
        private bool previewPending;
        private int previewGen;

        // pending finalize state
        private bool finActive;
        private int finGen;
        private IntPtr finHwnd = IntPtr.Zero;
        private uint finPid;
        private RECT finStartRect;
        private int finStartVisW;
        private bool finStartedMax;

        private sealed class SchedTask
        {
            public DateTime Due;
            public Action Action;
        }

        public SnapContext(bool debug)
        {
            this.debug = debug;
            myPid = Process.GetCurrentProcess().Id;
            shellClasses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Progman", "WorkerW", "Shell_TrayWnd", "Shell_SecondaryTrayWnd",
                "ForegroundStaging", "Windows.UI.Core.CoreWindow",
                "ApplicationManager_ImmersiveShellWindow", "MultitaskingViewFrame",
                "XamlExplorerHostIslandWindow", "SysShadow"
            };
            if (debug)
            {
                try
                {
                    string dir = Path.GetDirectoryName(Application.ExecutablePath);
                    logWriter = new StreamWriter(Path.Combine(dir, "WindowSnap.log"), false, Encoding.UTF8);
                    logWriter.AutoFlush = true;
                }
                catch { logWriter = null; }
            }
            preview = new PreviewForm();
            follower = new SmoothFollower();
            animator = new SnapAnimator();
            if (debug) SnapAnimator.Trace = delegate(string s) { Log(s); };
            CreateTray();
            taskTimer = new System.Windows.Forms.Timer();
            taskTimer.Interval = 25;
            taskTimer.Tick += OnTasks;
            pollTimer = new System.Windows.Forms.Timer();
            pollTimer.Interval = 250;
            pollTimer.Tick += OnPoll;
            animWatch = new System.Windows.Forms.Timer();
            animWatch.Interval = 30;
            animWatch.Tick += OnAnimWatch;
            moveProc = new Native.WinEventDelegate(OnMoveSizeEvent);
            locProc = new Native.WinEventDelegate(OnLocationEvent);
            hookMove = Native.SetWinEventHook(Native.EVENT_SYSTEM_MOVESIZESTART, Native.EVENT_SYSTEM_MOVESIZEEND, IntPtr.Zero, moveProc, 0, 0, Native.WINEVENT_OUTOFCONTEXT | Native.WINEVENT_SKIPOWNPROCESS);
            Log("started moveHook=" + (hookMove != IntPtr.Zero));
        }

        private void EnsureLocHook()
        {
            if (hookLoc != IntPtr.Zero) return;
            hookLoc = Native.SetWinEventHook(Native.EVENT_OBJECT_LOCATIONCHANGE, Native.EVENT_OBJECT_LOCATIONCHANGE, IntPtr.Zero, locProc, 0, 0, Native.WINEVENT_OUTOFCONTEXT | Native.WINEVENT_SKIPOWNPROCESS);
            Log("locHook on=" + (hookLoc != IntPtr.Zero));
        }

        private void RemoveLocHook()
        {
            if (hookLoc != IntPtr.Zero)
            {
                Native.UnhookWinEvent(hookLoc);
                hookLoc = IntPtr.Zero;
            }
        }

        // ---------- tray / lifecycle ----------

        private void CreateTray()
        {
            tray = new NotifyIcon();
            tray.Icon = MakeIcon();
            tray.Text = "WindowSnap";
            ContextMenuStrip menu = new ContextMenuStrip();
            pauseItem = new ToolStripMenuItem("暂停联动");
            pauseItem.Click += delegate { TogglePause(); };
            ToolStripMenuItem unlink = new ToolStripMenuItem("解除当前联动");
            unlink.Click += delegate { Dissolve("manual"); preview.HidePreview(); };
            autoStartItem = new ToolStripMenuItem("开机自动启动");
            autoStartItem.Checked = IsAutoStartEnabled();
            autoStartItem.Click += delegate { ToggleAutoStart(); };
            ToolStripMenuItem exit = new ToolStripMenuItem("退出");
            exit.Click += delegate { CleanupAndExit(); };
            menu.Items.Add(pauseItem);
            menu.Items.Add(unlink);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(autoStartItem);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(exit);
            tray.ContextMenuStrip = menu;
            tray.Visible = true;
        }

        private static bool IsAutoStartEnabled()
        {
            return AutoStartUtil.IsEnabled();
        }

        private static bool SetAutoStart(bool on)
        {
            return AutoStartUtil.SetEnabled(on);
        }

        private void ToggleAutoStart()
        {
            bool want = !autoStartItem.Checked;
            bool ok = SetAutoStart(want);
            autoStartItem.Checked = IsAutoStartEnabled();
            Log("autostart want=" + want + " ok=" + ok + " now=" + autoStartItem.Checked);
        }

        private static Icon MakeIcon()
        {
            try
            {
                Bitmap bmp = new Bitmap(32, 32);
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.Transparent);
                    using (SolidBrush left = new SolidBrush(Color.FromArgb(0, 120, 215)))
                    using (SolidBrush right = new SolidBrush(Color.FromArgb(240, 240, 240)))
                    using (Pen border = new Pen(Color.FromArgb(60, 60, 60), 1f))
                    {
                        g.FillRectangle(left, 2, 3, 13, 26);
                        g.FillRectangle(right, 17, 3, 13, 26);
                        g.DrawRectangle(border, 2, 3, 13, 26);
                        g.DrawRectangle(border, 17, 3, 13, 26);
                    }
                }
                return Icon.FromHandle(bmp.GetHicon());
            }
            catch { return SystemIcons.Application; }
        }

        private void TogglePause()
        {
            paused = !paused;
            pauseItem.Text = paused ? "恢复联动" : "暂停联动";
            if (paused)
            {
                preview.HidePreview();
                follower.Cancel();
                if (animator.IsActive)
                {
                    animator.FinishNow();
                    animWatch.Stop();
                    animPair = null;
                }
            }
            Log("paused=" + paused);
        }

        private void CleanupAndExit()
        {
            try
            {
                if (animWatch != null) animWatch.Stop();
                if (animator != null) animator.AbortJob();
                if (follower != null) follower.Cancel();
                if (hookMove != IntPtr.Zero) Native.UnhookWinEvent(hookMove);
                if (hookLoc != IntPtr.Zero) Native.UnhookWinEvent(hookLoc);
                hookMove = IntPtr.Zero; hookLoc = IntPtr.Zero;
                if (pollTimer != null) pollTimer.Stop();
                if (taskTimer != null) taskTimer.Stop();
                preview.HidePreview();
                preview.Dispose();
                if (tray != null) { tray.Visible = false; tray.Dispose(); }
                if (logWriter != null) { logWriter.Flush(); logWriter.Dispose(); logWriter = null; }
            }
            catch { }
            ExitThread();
        }

        private void Log(string msg)
        {
            if (!debug || logWriter == null) return;
            try { logWriter.WriteLine(DateTime.Now.ToString("HH:mm:ss.fff") + " " + msg); }
            catch { }
        }

        // ---------- scheduling ----------

        private void Schedule(int ms, Action action)
        {
            SchedTask t = new SchedTask();
            t.Due = DateTime.UtcNow.AddMilliseconds(ms);
            t.Action = action;
            tasks.Add(t);
            if (!taskTimer.Enabled) taskTimer.Start();
        }

        private void OnTasks(object sender, EventArgs e)
        {
            if (tasks.Count > 0)
            {
                DateTime now = DateTime.UtcNow;
                int i = 0;
                while (i < tasks.Count)
                {
                    if (tasks[i].Due <= now)
                    {
                        SchedTask t = tasks[i];
                        tasks.RemoveAt(i);
                        try { t.Action(); }
                        catch (Exception ex) { Log("task error: " + ex.Message); }
                    }
                    else i++;
                }
            }
            if (tasks.Count == 0 && taskTimer.Enabled) taskTimer.Stop();
        }

        private void UpdatePollTimer()
        {
            bool need = dragActive || pair != null;
            if (need)
            {
                int want = dragActive ? 250 : 500;
                if (pollTimer.Interval != want) pollTimer.Interval = want;
                if (!pollTimer.Enabled) pollTimer.Start();
            }
            else if (pollTimer.Enabled)
            {
                pollTimer.Stop();
            }
        }

        // ---------- WinEvent handlers ----------

        private void OnMoveSizeEvent(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
        {
            try
            {
                if (eventType == (uint)Native.EVENT_SYSTEM_MOVESIZESTART) BeginDrag(hwnd);
                else if (eventType == (uint)Native.EVENT_SYSTEM_MOVESIZEEND) EndDrag(hwnd);
            }
            catch (Exception ex) { Log("OnMoveSizeEvent error: " + ex); }
        }

        private void OnLocationEvent(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
        {
            try
            {
                if (paused || !dragActive) return;
                if (hwnd != dragHwnd || idObject != 0 || idChild != 0) return;
                RECT r;
                if (!Native.GetWindowRect(dragHwnd, out r)) return;
                lastLocTime = DateTime.UtcNow;
                if (RectNear(r, dragStartRect, 0)) return;
                if (dragStartedMax) dragMoved = true;
                else if (r.Width != dragStartRect.Width || r.Height != dragStartRect.Height) dragResized = true;
                else dragMoved = true;
                if (dragResized)
                {
                    if (pair != null && pair.Contains(dragHwnd)) LiveAdjust(dragHwnd, r);
                    else if (!dragMoved) preview.HidePreview();
                    else UpdatePreview(dragHwnd, r);
                }
                else if (dragMoved)
                {
                    UpdatePreview(dragHwnd, r);
                }
            }
            catch (Exception ex) { Log("OnLocationEvent error: " + ex.Message); }
        }

        private void BeginDrag(IntPtr h)
        {
            if (paused || h == IntPtr.Zero) return;
            uint pid;
            Native.GetWindowThreadProcessId(h, out pid);
            if (pid == myPid) return;
            if (animator.IsActive)
            {
                // user grabbed a window mid-animation: land it on its target first
                animator.FinishNow();
                animWatch.Stop();
                animPair = null;
            }
            RECT r;
            if (!Native.GetWindowRect(h, out r)) return;
            if (r.Width <= 0 || r.Height <= 0) return;
            finGen++;
            finActive = false;
            dragHwnd = h;
            dragPid = pid;
            dragStartRect = r;
            RECT vr = GetVisualRect(h);
            dragStartVisW = vr.Width;
            RECT work = WorkArea(h);
            dragStartedMax = Native.IsZoomed(h) || CoversRatio(vr, work) >= 0.90;
            dragActive = true;
            dragResized = false;
            dragMoved = false;
            lastLocTime = DateTime.UtcNow;
            lastPvX = int.MinValue;
            lastPvY = int.MinValue;
            previewGen++;
            previewPending = false;
            EnsureLocHook();
            UpdatePollTimer();
            Log("start hwnd=0x" + h.ToString("X") + " rect=" + Fmt(vr) + " max=" + dragStartedMax);
        }

        private void EndDrag(IntPtr h)
        {
            try
            {
                if (!dragActive) return;
                if (h != dragHwnd) return;
                dragActive = false;
                RemoveLocHook();
                previewGen++;
                previewPending = false;
                preview.HidePreview();
                finGen++;
                int gen = finGen;
                finActive = true;
                finHwnd = dragHwnd;
                finPid = dragPid;
                finStartRect = dragStartRect;
                finStartVisW = dragStartVisW;
                finStartedMax = dragStartedMax;
                Log("end hwnd=0x" + h.ToString("X") + " moved=" + dragMoved + " resized=" + dragResized);
                dragHwnd = IntPtr.Zero;
                UpdatePollTimer();
                Schedule(140, delegate
                {
                    if (finActive && finGen == gen)
                    {
                        finActive = false;
                        FinalizeDrag();
                    }
                });
            }
            catch (Exception ex) { Log("EndDrag error: " + ex.Message); }
        }

        private void OnPoll(object sender, EventArgs e)
        {
            try
            {
                ValidatePair();
                if (dragActive)
                {
                    bool down = (Native.GetAsyncKeyState(0x01) & 0x8000) != 0;
                    if (!down && (DateTime.UtcNow - lastLocTime).TotalMilliseconds > 350)
                    {
                        Log("poll fallback end");
                        EndDrag(dragHwnd);
                    }
                    else if (!AliveWindow(dragHwnd, dragPid))
                    {
                        dragActive = false;
                        RemoveLocHook();
                        preview.HidePreview();
                        dragHwnd = IntPtr.Zero;
                        UpdatePollTimer();
                    }
                }
            }
            catch (Exception ex) { Log("poll error: " + ex.Message); }
        }

        // ---------- finalize after release ----------

        private void FinalizeDrag()
        {
            if (paused) return;
            IntPtr h = finHwnd;
            uint pid = finPid;
            if (!AliveWindow(h, pid)) return;
            RECT f;
            if (!Native.GetWindowRect(h, out f)) return;
            bool paired = pair != null && pair.Contains(h);
            if (RectNear(f, finStartRect, 0))
            {
                if (paired) RestorePairAfterCancel(pair);
                return;
            }
            bool resized = !finStartedMax && (f.Width != finStartRect.Width || f.Height != finStartRect.Height);
            RECT r = GetVisualRect(h);
            if (paired && resized)
            {
                FinalizeResize(h, r);
                return;
            }
            if (paired)
            {
                // dragging a paired window away unlinks it; do not re-snap to something behind
                Dissolve("moved away");
                return;
            }
            if (Native.IsZoomed(h)) return; // dropped at top edge -> leave OS maximize
            RECT work = WorkArea(h);
            bool isLeft;
            if (IsHalf(r, work, out isLeft))
            {
                Log("finalize: half snap detected left=" + isLeft);
                AssistHalf(h, r, work, isLeft);
                return;
            }
            if (IsQuarter(r, work)) return; // corner snap -> leave OS alone
            if (resized) return;            // plain resize, not paired
            TryDropSnap(h, r);
        }

        private void RestorePairAfterCancel(PairInfo p)
        {
            RECT a = GetVisualRect(p.A);
            RECT b = GetVisualRect(p.B);
            if (RectNear(a, p.RectA, ValidTolerance) && RectNear(b, p.RectB, ValidTolerance))
            {
                p.BusyUntil = DateTime.UtcNow.AddMilliseconds(300);
                Log("cancel: pair geometry kept");
                return;
            }
            bool aLeft, bLeft;
            bool ah = IsHalf(a, p.Union, out aLeft);
            bool bh = IsHalf(b, p.Union, out bLeft);
            if (ah && bh && aLeft != bLeft)
            {
                p.RectA = a;
                p.RectB = b;
                p.BusyUntil = DateTime.UtcNow.AddMilliseconds(300);
                Log("cancel: pair geometry restored");
            }
            else
            {
                Dissolve("cancel state");
            }
        }

        private void TryDropSnap(IntPtr h, RECT r)
        {
            RECT cr;
            bool draggedLeft;
            IntPtr cand = FindDropCandidate(h, r, out cr, out draggedLeft);
            if (cand == IntPtr.Zero) return;
            RECT work = WorkArea(cand);
            Log("drop snap: cand=0x" + cand.ToString("X") + " draggedLeft=" + draggedLeft);
            SnapTwo(h, r, cand, cr, work, draggedLeft, FinalDraggedWidth(r));
        }

        private int FinalDraggedWidth(RECT current)
        {
            if (!finStartedMax && finStartVisW > 0) return finStartVisW;
            return current.Width;
        }

        private IntPtr TopEligibleBelow(IntPtr dragged, int px, int py)
        {
            IntPtr found = IntPtr.Zero;
            POINT pt;
            pt.X = px;
            pt.Y = py;
            Native.EnumWindows(delegate(IntPtr h, IntPtr lParam)
            {
                if (!IsEligibleWindow(h, dragged)) return true;
                RECT r = GetVisualRect(h);
                if (PointInRect(pt, r)) { found = h; return false; }
                return true;
            }, IntPtr.Zero);
            return found;
        }

        // Border-based drop snap: the dragged window's left/right border must meet the
        // candidate's border. A full/maximized candidate (spans the work area) qualifies only
        // when the dragged border aligns with its screen-side border; a normal candidate
        // qualifies only when the two borders touch (dragged window beside it). Area overlap
        // alone never triggers, so moving a window across a fullscreen window does not snap.
        private IntPtr FindDropCandidate(IntPtr dragged, RECT dr, out RECT candRectOut, out bool draggedLeftOut)
        {
            IntPtr best = IntPtr.Zero;
            RECT bestRect = new RECT();
            bool bestLeft = false;
            int bestDist = int.MaxValue;
            long areaD = AreaOf(dr);
            if (areaD < MinCandidateArea) { candRectOut = bestRect; draggedLeftOut = false; return IntPtr.Zero; }
            RECT work = WorkArea(dragged);
            IntPtr mon = Native.MonitorFromWindow(dragged, Native.MONITOR_DEFAULTTONEAREST);
            // a window that itself fills (nearly) the whole work area touches a screen border
            // at almost every position; moving it must not trigger snap
            if (CoversRatio(dr, work) >= 0.90 || dr.Width >= work.Width - BorderTol * 2)
            {
                candRectOut = bestRect;
                draggedLeftOut = false;
                return IntPtr.Zero;
            }
            Native.EnumWindows(delegate(IntPtr h, IntPtr lParam)
            {
                if (!IsEligibleWindow(h, dragged)) return true;
                if (Native.MonitorFromWindow(h, Native.MONITOR_DEFAULTTONEAREST) != mon) return true;
                RECT cr = GetVisualRect(h);
                int ovTop = Math.Max(dr.Top, cr.Top);
                int ovBot = Math.Min(dr.Bottom, cr.Bottom);
                int ovY = ovBot - ovTop;
                if (ovY <= 0) return true;
                int minH = Math.Min(dr.Height, cr.Height);
                int needY = Math.Min(120, minH / 2);
                if (needY < 1) needY = 1;
                if (ovY < needY) return true;
                int midY = (ovTop + ovBot) / 2;
                bool full = IsFullOrMax(h, cr);
                int dist;
                bool left;
                if (full)
                {
                    int dl = Math.Abs(dr.Left - cr.Left);
                    int drt = Math.Abs(dr.Right - cr.Right);
                    // same width as the candidate = covering it, not a split gesture
                    if (dl <= BorderTol && drt <= BorderTol) return true;
                    if (dl <= BorderTol && dl <= drt) { dist = dl; left = true; }
                    else if (drt <= BorderTol) { dist = drt; left = false; }
                    else return true;
                }
                else
                {
                    int d1 = Math.Abs(dr.Right - cr.Left); // dragged window sits left of candidate
                    int d2 = Math.Abs(dr.Left - cr.Right); // dragged window sits right of candidate
                    int probeX;
                    if (d1 <= BorderTol && d1 <= d2) { dist = d1; left = true; probeX = cr.Left + 4; }
                    else if (d2 <= BorderTol) { dist = d2; left = false; probeX = cr.Right - 4; }
                    else return true;
                    // candidate must be the topmost eligible window under the touching border
                    if (TopEligibleBelow(dragged, probeX, midY) != h) return true;
                }
                if (dist < bestDist)
                {
                    if (debug) Log("cand 0x" + h.ToString("X") + " dist=" + dist + " full=" + full + " left=" + left + " " + Describe(h));
                    bestDist = dist;
                    best = h;
                    bestRect = cr;
                    bestLeft = left;
                }
                return true;
            }, IntPtr.Zero);
            candRectOut = bestRect;
            draggedLeftOut = bestLeft;
            return best;
        }

        private void AssistHalf(IntPtr h, RECT r, RECT work, bool draggedIsLeft)
        {
            IntPtr mon = Native.MonitorFromWindow(h, Native.MONITOR_DEFAULTTONEAREST);
            RECT opp = draggedIsLeft ? RightHalf(work) : LeftHalf(work);
            IntPtr halfCand = IntPtr.Zero;
            IntPtr fullCand = IntPtr.Zero;
            RECT fullRect = new RECT();
            double bestCov = 0;
            Native.EnumWindows(delegate(IntPtr w, IntPtr lParam)
            {
                if (!IsEligibleWindow(w, h)) return true;
                if (Native.MonitorFromWindow(w, Native.MONITOR_DEFAULTTONEAREST) != mon) return true;
                RECT cr = GetVisualRect(w);
                if (halfCand == IntPtr.Zero && RectNear(cr, opp, 4)) { halfCand = w; return true; }
                if (IsFullOrMax(w, cr))
                {
                    double cov = CoversRatio(cr, work);
                    if (cov > bestCov) { bestCov = cov; fullCand = w; fullRect = cr; }
                }
                return true;
            }, IntPtr.Zero);
            if (halfCand != IntPtr.Zero)
            {
                Log("assist: existing half partner 0x" + halfCand.ToString("X"));
                Dissolve("re-pair");
                IntPtr leftH = draggedIsLeft ? h : halfCand;
                IntPtr rightH = draggedIsLeft ? halfCand : h;
                uint pl, pr;
                Native.GetWindowThreadProcessId(leftH, out pl);
                Native.GetWindowThreadProcessId(rightH, out pr);
                PairInfo np = new PairInfo();
                np.A = leftH; np.B = rightH; np.PidA = pl; np.PidB = pr;
                np.Union = work; np.RectA = LeftHalf(work); np.RectB = RightHalf(work);
                np.BusyUntil = DateTime.UtcNow.AddMilliseconds(1200);
                pair = np;
                UpdatePollTimer();
                Schedule(150, delegate { if (pair == np) Settle(np, 0); });
                return;
            }
            if (fullCand == IntPtr.Zero) return;
            Log("assist: fullscreen partner 0x" + fullCand.ToString("X"));
            SnapTwo(h, r, fullCand, fullRect, work, draggedIsLeft, FinalDraggedWidth(r));
        }

        private void SnapTwo(IntPtr h1, RECT r1, IntPtr h2, RECT r2, RECT work, bool firstLeft, int draggedWidth)
        {
            bool targetFull = IsFullOrMax(h2, r2);
            Dissolve("resnap");
            bool restored = false;
            if (Native.IsZoomed(h1)) { Native.ShowWindow(h1, Native.SW_RESTORE); restored = true; }
            if (Native.IsZoomed(h2)) { Native.ShowWindow(h2, Native.SW_RESTORE); restored = true; }
            IntPtr leftH = firstLeft ? h1 : h2;
            IntPtr rightH = firstLeft ? h2 : h1;
            uint pidL, pidR;
            Native.GetWindowThreadProcessId(leftH, out pidL);
            Native.GetWindowThreadProcessId(rightH, out pidR);
            RECT lr, rr;
            PairLayout(work, firstLeft, targetFull, r2.Width, draggedWidth, out lr, out rr);
            PairInfo np = new PairInfo();
            np.A = leftH; np.B = rightH; np.PidA = pidL; np.PidB = pidR;
            np.Union = work; np.RectA = lr; np.RectB = rr;
            np.BusyUntil = DateTime.UtcNow.AddMilliseconds(2800);
            pair = np;
            UpdatePollTimer();
            Log("snapTwo: left=0x" + leftH.ToString("X") + " right=0x" + rightH.ToString("X") + " union=" + Fmt(work)
                + " targetFull=" + targetFull + " draggedW=" + draggedWidth + " targetW=" + r2.Width);
            if (restored)
            {
                Schedule(120, delegate
                {
                    if (pair != np) return;
                    RECT r0a = GetVisualRect(np.A);
                    RECT r0b = GetVisualRect(np.B);
                    Schedule(60, delegate { if (pair == np) WaitStable(np, r0a, r0b, 180); });
                });
            }
            else
            {
                Schedule(20, delegate { if (pair == np) StartPairAnimation(np, SnapAnimMs); });
            }
        }

        // wait for restored (un-maximized) windows to settle before animating; cap at 800 ms
        private void WaitStable(PairInfo p, RECT prevA, RECT prevB, int waitedMs)
        {
            if (pair != p) return;
            if (!AliveWindow(p.A, p.PidA) || !AliveWindow(p.B, p.PidB)) { Dissolve("anim gone"); return; }
            RECT a = GetVisualRect(p.A);
            RECT b = GetVisualRect(p.B);
            if ((RectNear(a, prevA, 1) && RectNear(b, prevB, 1)) || waitedMs >= 800)
            {
                StartPairAnimation(p, SnapAnimMs);
                return;
            }
            int w = waitedMs + 60;
            Schedule(60, delegate { if (pair == p) WaitStable(p, a, b, w); });
        }

        private const int SnapAnimMs = 200;
        private const int RestoreSettleMs = 180;
        private const int FinishAnimMs = 130;

        private void StartPairAnimation(PairInfo p, int durationMs)
        {
            if (pair != p) return;
            if (dragActive) return;
            if (!AliveWindow(p.A, p.PidA) || !AliveWindow(p.B, p.PidB)) { Dissolve("anim gone"); return; }
            if (animator.IsActive)
            {
                animator.AbortJob();
                animWatch.Stop();
                animPair = null;
            }
            RefreshMargins(p);
            RECT fa, fb;
            if (!Native.GetWindowRect(p.A, out fa) || !Native.GetWindowRect(p.B, out fb)) { Dissolve("anim rect"); return; }
            RECT ta = Expand(p.RectA, p.MargA);
            RECT tb = Expand(p.RectB, p.MargB);
            animPair = p;
            animator.Start(p.A, fa, ta, p.B, fb, tb, durationMs);
            animWatch.Start();
            Log("anim start dur=" + durationMs);
        }

        private void OnAnimWatch(object sender, EventArgs e)
        {
            try
            {
                PairInfo p = animPair;
                if (p == null) { animWatch.Stop(); return; }
                if (animator.NeedsAdapt)
                {
                    RECT fa, fb;
                    animator.GetActual(out fa, out fb);
                    RECT va = Deflate(fa, p.MargA);
                    RECT vb = Deflate(fb, p.MargB);
                    bool needA = animator.NeedA;
                    bool needB = animator.NeedB;
                    string failReason;
                    int r = AdaptTargets(p, va, vb, needA, needB, out failReason);
                    if (r < 0)
                    {
                        // layout impossible: glide both windows back to where they started, then unlink
                        if (animator.IsActive) animator.ReturnToOrigin(170);
                        DissolveKeepAnim(failReason);
                        return;
                    }
                    if (r > 0)
                    {
                        animator.AbortJob();
                        animWatch.Stop();
                        animPair = null;
                        DissolveKeepAnim("anim adapt inconclusive");
                        return;
                    }
                    int rem = animator.RemainingMs;
                    int dur = rem < 100 ? 100 : (rem > SnapAnimMs ? SnapAnimMs : rem);
                    animator.Continue(fa, Expand(p.RectA, p.MargA), fb, Expand(p.RectB, p.MargB), dur);
                    return;
                }
                if (animator.Done)
                {
                    animWatch.Stop();
                    animPair = null;
                    if (pair == p) Settle(p, 0);
                }
            }
            catch (Exception ex) { Log("anim watch error: " + ex.Message); }
        }

        private void Settle(PairInfo p, int attempt)
        {
            if (pair != p) return;
            if (attempt > 8) { Log("settle: attempts exceeded"); Dissolve("settle failed"); return; }
            if (!AliveWindow(p.A, p.PidA) || !AliveWindow(p.B, p.PidB)) { Dissolve("settle gone"); return; }
            RECT a = GetVisualRect(p.A);
            RECT b = GetVisualRect(p.B);
            if (RectNear(a, p.RectA, ValidTolerance) && RectNear(b, p.RectB, ValidTolerance))
            {
                p.BusyUntil = DateTime.MinValue;
                Log("pair verified");
                return;
            }
            RefreshMargins(p);
            bool okA = MoveWindowToVisual(p.A, p.RectA, p.MargA);
            bool okB = MoveWindowToVisual(p.B, p.RectB, p.MargB);
            if (!okA || !okB)
            {
                Log("settle: SetWindowPos failed");
                Dissolve("SetWindowPos failed");
                return;
            }
            Schedule(170, delegate { if (pair == p) AfterPush(p, attempt); });
        }

        // returns 0 = adapted, 1 = no clamp, -1 = infeasible (failReason set)
        // aWider/bWider come from the clamp detector (animation) or from final-rect comparison (verify)
        private int AdaptTargets(PairInfo p, RECT a, RECT b, bool aWider, bool bWider, out string failReason)
        {
            failReason = null;
            RECT union = p.Union;
            if (aWider && bWider)
            {
                p.MinWA = Math.Max(p.MinWA, a.Width);
                p.MinWB = Math.Max(p.MinWB, b.Width);
                failReason = "min sizes conflict (A=" + a.Width + " B=" + b.Width + ")";
                Log("layout impossible: both wider A=" + a.Width + " B=" + b.Width);
                return -1;
            }
            if (aWider)
            {
                p.MinWA = a.Width;
                int newRight = union.Left + a.Width;
                if (union.Right - newRight < 60)
                {
                    failReason = "min size conflict (A=" + a.Width + ")";
                    Log("layout impossible: A min width " + a.Width);
                    return -1;
                }
                p.RectA = new RECT(union.Left, union.Top, newRight, union.Bottom);
                p.RectB = new RECT(newRight, union.Top, union.Right, union.Bottom);
                Log("adapt: A min width " + a.Width + " -> B width " + p.RectB.Width);
            }
            else if (bWider)
            {
                p.MinWB = b.Width;
                int newX = union.Right - b.Width;
                if (newX - union.Left < 60)
                {
                    failReason = "min size conflict (B=" + b.Width + ")";
                    Log("layout impossible: B min width " + b.Width);
                    return -1;
                }
                p.RectA = new RECT(union.Left, union.Top, newX, union.Bottom);
                p.RectB = new RECT(newX, union.Top, union.Right, union.Bottom);
                Log("adapt: B min width " + b.Width + " -> A width " + p.RectA.Width);
            }
            if (p.MinWA > 0 && p.MinWB > 0 && p.MinWA + p.MinWB > union.Width + 2)
            {
                failReason = "min sizes conflict (" + p.MinWA + "+" + p.MinWB + ")";
                Log("layout impossible: both mins " + p.MinWA + "+" + p.MinWB + " > " + union.Width);
                return -1;
            }
            return (aWider || bWider) ? 0 : 1;
        }

        private void AfterPush(PairInfo p, int attempt)
        {
            if (pair != p) return;
            RECT a = GetVisualRect(p.A);
            RECT b = GetVisualRect(p.B);
            if (RectNear(a, p.RectA, ValidTolerance) && RectNear(b, p.RectB, ValidTolerance))
            {
                p.BusyUntil = DateTime.MinValue;
                Log("pair verified");
                return;
            }
            bool aWider = a.Width > p.RectA.Width + ValidTolerance;
            bool bWider = b.Width > p.RectB.Width + ValidTolerance;
            string failReason;
            if (AdaptTargets(p, a, b, aWider, bWider, out failReason) < 0)
            {
                Dissolve(failReason);
                return;
            }
            if (attempt < 8)
            {
                Settle(p, attempt + 1);
                return;
            }
            Log("settle mismatch A=" + Fmt(a) + " exp=" + Fmt(p.RectA) + " B=" + Fmt(b) + " exp=" + Fmt(p.RectB));
            Dissolve("verify mismatch");
        }

        // ---------- paired resize ----------

        private void LiveAdjust(IntPtr dragged, RECT frameRect)
        {
            PairInfo p = pair;
            if (p == null) return;
            EnsureMargins(p);
            RECT r = dragged == p.A ? Deflate(frameRect, p.MargA) : Deflate(frameRect, p.MargB);
            if (dragged == p.A)
            {
                int minB = p.MinWB > 0 ? p.MinWB : MinPartnerSize;
                int remaining = p.Union.Right - r.Right;
                if (remaining < minB) return;
                RECT b = new RECT(r.Right, p.Union.Top, p.Union.Right, p.Union.Bottom);
                p.RectA = r;
                p.RectB = b;
                follower.Request(p.B, Expand(b, p.MargB));
            }
            else if (dragged == p.B)
            {
                int minA = p.MinWA > 0 ? p.MinWA : MinPartnerSize;
                int remaining = r.Left - p.Union.Left;
                if (remaining < minA) return;
                RECT a = new RECT(p.Union.Left, p.Union.Top, r.Left, p.Union.Bottom);
                p.RectA = a;
                p.RectB = r;
                follower.Request(p.A, Expand(a, p.MargA));
            }
        }

        private void FinalizeResize(IntPtr h, RECT r)
        {
            PairInfo p = pair;
            if (p == null || !p.Contains(h)) return;
            int minA = p.MinWA > 0 ? p.MinWA : MinPartnerSize;
            int minB = p.MinWB > 0 ? p.MinWB : MinPartnerSize;
            RECT a, b;
            if (h == p.A)
            {
                int rightEdge = Math.Min(Math.Max(r.Right, p.Union.Left + minA), p.Union.Right - minB);
                a = new RECT(r.Left, p.Union.Top, rightEdge, p.Union.Bottom);
                if (a.Width < minA) a.Left = a.Right - minA;
                b = new RECT(rightEdge, p.Union.Top, p.Union.Right, p.Union.Bottom);
            }
            else
            {
                int leftEdge = Math.Min(Math.Max(r.Left, p.Union.Left + minA), p.Union.Right - minB);
                b = new RECT(leftEdge, p.Union.Top, r.Right, p.Union.Bottom);
                if (b.Width < minB) b.Right = b.Left + minB;
                a = new RECT(p.Union.Left, p.Union.Top, leftEdge, p.Union.Bottom);
            }
            p.RectA = a;
            p.RectB = b;
            p.BusyUntil = DateTime.UtcNow.AddMilliseconds(2600);
            Log("finalize resize A=" + Fmt(a) + " B=" + Fmt(b));
            follower.Cancel();
            RECT ca = GetVisualRect(p.A);
            RECT cb = GetVisualRect(p.B);
            if (RectNear(ca, a, 3) && RectNear(cb, b, 3)) { Settle(p, 0); return; }
            StartPairAnimation(p, FinishAnimMs);
        }

        // ---------- validation ----------

        private void ValidatePair()
        {
            PairInfo p = pair;
            if (p == null || paused || dragActive) return;
            if (DateTime.UtcNow < p.BusyUntil) return;
            if (!AliveWindow(p.A, p.PidA) || !AliveWindow(p.B, p.PidB)) { Dissolve("closed"); return; }
            if (Native.IsIconic(p.A) || Native.IsIconic(p.B)) { Dissolve("minimized"); return; }
            if (Native.IsZoomed(p.A) || Native.IsZoomed(p.B)) { Dissolve("maximized"); return; }
            RECT ra = GetVisualRect(p.A);
            RECT rb = GetVisualRect(p.B);
            if (RectNear(ra, p.RectA, ValidTolerance) && RectNear(rb, p.RectB, ValidTolerance)) return;
            if (TryRecalibrate(p, ra, rb)) return;
            Dissolve("external change");
        }

        private bool TryRecalibrate(PairInfo p, RECT ra, RECT rb)
        {
            RECT L = LeftHalf(p.Union);
            RECT Rr = RightHalf(p.Union);
            bool aHalf = RectNear(ra, L, 4) || RectNear(ra, Rr, 4);
            bool bHalf = RectNear(rb, L, 4) || RectNear(rb, Rr, 4);
            if (!aHalf && !bHalf) return false;
            IntPtr leftH, rightH;
            uint pl, pr;
            if (aHalf && RectNear(ra, L, 4)) { leftH = p.A; pl = p.PidA; rightH = p.B; pr = p.PidB; }
            else if (aHalf) { rightH = p.A; pr = p.PidA; leftH = p.B; pl = p.PidB; }
            else if (RectNear(rb, L, 4)) { leftH = p.B; pl = p.PidB; rightH = p.A; pr = p.PidA; }
            else { rightH = p.B; pr = p.PidB; leftH = p.A; pl = p.PidA; }
            p.A = leftH; p.PidA = pl; p.B = rightH; p.PidB = pr;
            p.RectA = L; p.RectB = Rr;
            p.BusyUntil = DateTime.UtcNow.AddMilliseconds(2000);
            Log("recalibrated A=0x" + p.A.ToString("X") + " B=0x" + p.B.ToString("X"));
            StartPairAnimation(p, 160);
            return true;
        }

        private void Dissolve(string reason)
        {
            if (pair != null)
            {
                Log("dissolve: " + reason);
                pair = null;
            }
            if (animator.IsActive)
            {
                animator.AbortJob();
                if (animWatch.Enabled) animWatch.Stop();
                animPair = null;
            }
            follower.Cancel();
            preview.HidePreview();
            UpdatePollTimer();
        }

        // unlink the pair but let an ongoing animation (e.g. glide back to origin) finish
        private void DissolveKeepAnim(string reason)
        {
            if (pair != null)
            {
                Log("dissolve: " + reason);
                pair = null;
            }
            follower.Cancel();
            preview.HidePreview();
            UpdatePollTimer();
        }

        // ---------- preview ----------

        private void UpdatePreview(IntPtr h, RECT frameRect)
        {
            DateTime now = DateTime.UtcNow;
            double since = (now - lastPreviewCalc).TotalMilliseconds;
            if (since < 100)
            {
                // trailing refresh: if the pointer stops moving, the last position must still
                // be evaluated so the preview matches what release will do
                if (previewPending) return;
                previewPending = true;
                int gen = previewGen;
                Schedule((int)Math.Ceiling(100 - since), delegate
                {
                    if (gen != previewGen) return;
                    previewPending = false;
                    if (paused || !dragActive || dragHwnd == IntPtr.Zero || (dragResized && !dragMoved)) return;
                    RECT fr;
                    if (!Native.GetWindowRect(dragHwnd, out fr)) return;
                    if (RectNear(fr, dragStartRect, 0)) return;
                    UpdatePreview(dragHwnd, fr);
                });
                return;
            }
            lastPreviewCalc = now;
            RECT r = Deflate(frameRect, GetMargins(h));
            POINT cp;
            Native.GetCursorPos(out cp);
            if (cp.X == lastPvX && cp.Y == lastPvY && RectNear(r, lastPvRect, 0)) return;
            lastPreviewCalc = now;
            lastPvX = cp.X;
            lastPvY = cp.Y;
            lastPvRect = r;
            RECT cr;
            bool draggedLeft;
            IntPtr cand = FindDropCandidate(h, r, out cr, out draggedLeft);
            if (cand == IntPtr.Zero) { preview.HidePreview(); return; }
            RECT work = WorkArea(cand);
            bool targetFull = IsFullOrMax(cand, cr);
            int targetEdge = draggedLeft ? cr.Left : cr.Right;
            int draggedEdge = targetFull
                ? (draggedLeft ? r.Left : r.Right)
                : (draggedLeft ? r.Right : r.Left);
            int ovTop = Math.Max(r.Top, cr.Top);
            int ovBot = Math.Min(r.Bottom, cr.Bottom);
            preview.ShowDrops(targetEdge, draggedEdge, (ovTop + ovBot) / 2, work);
        }

        // ---------- window helpers ----------

        private bool IsEligibleWindow(IntPtr h, IntPtr dragged)
        {
            if (h == IntPtr.Zero || h == dragged) return false;
            if (!Native.IsWindowVisible(h) || Native.IsIconic(h)) return false;
            uint pid;
            Native.GetWindowThreadProcessId(h, out pid);
            if (pid == myPid) return false;
            if (IsCloaked(h)) return false;
            int ex = Native.GetWindowLong(h, Native.GWL_EXSTYLE);
            if ((ex & Native.WS_EX_TOOLWINDOW) != 0 && (ex & Native.WS_EX_APPWINDOW) == 0) return false;
            string cls;
            if (!classCache.TryGetValue(h, out cls))
            {
                clsBuf.Length = 0;
                Native.GetClassName(h, clsBuf, clsBuf.Capacity);
                cls = clsBuf.ToString();
                if (classCache.Count > 256) classCache.Clear();
                classCache[h] = cls;
            }
            if (shellClasses.Contains(cls)) return false;
            IntPtr o = Native.GetWindow(h, Native.GW_OWNER);
            int guard = 0;
            while (o != IntPtr.Zero && guard++ < 8)
            {
                if (o == dragged) return false;
                o = Native.GetWindow(o, Native.GW_OWNER);
            }
            IntPtr doWner = Native.GetWindow(dragged, Native.GW_OWNER);
            if (doWner == h) return false;
            RECT r = GetVisualRect(h);
            if (AreaOf(r) < MinCandidateArea) return false;
            return true;
        }

        private static RECT GetVisualRect(IntPtr h)
        {
            RECT v;
            int hr = Native.DwmGetWindowAttribute(h, 9, out v, Marshal.SizeOf(typeof(RECT)));
            if (hr == 0 && v.Right > v.Left && v.Bottom > v.Top) return v;
            RECT r;
            Native.GetWindowRect(h, out r);
            return r;
        }

        private static Margins GetMargins(IntPtr h)
        {
            Margins m = new Margins();
            RECT w, v;
            if (!Native.GetWindowRect(h, out w)) return m;
            int hr = Native.DwmGetWindowAttribute(h, 9, out v, Marshal.SizeOf(typeof(RECT)));
            if (hr != 0) return m;
            int l = v.Left - w.Left;
            int t = v.Top - w.Top;
            int rr = w.Right - v.Right;
            int bb = w.Bottom - v.Bottom;
            if (l < 0 || l > 24) l = 0;
            if (t < 0 || t > 24) t = 0;
            if (rr < 0 || rr > 24) rr = 0;
            if (bb < 0 || bb > 24) bb = 0;
            m.L = l; m.T = t; m.R = rr; m.B = bb;
            return m;
        }

        private static RECT Expand(RECT vis, Margins m)
        {
            return new RECT(vis.Left - m.L, vis.Top - m.T, vis.Right + m.R, vis.Bottom + m.B);
        }

        private static RECT Deflate(RECT frame, Margins m)
        {
            return new RECT(frame.Left + m.L, frame.Top + m.T, frame.Right - m.R, frame.Bottom - m.B);
        }

        private void EnsureMargins(PairInfo p)
        {
            if (p.MargSet) return;
            RefreshMargins(p);
        }

        private void RefreshMargins(PairInfo p)
        {
            p.MargA = GetMargins(p.A);
            p.MargB = GetMargins(p.B);
            p.MargSet = true;
            Log("margins A=" + p.MargA.L + "/" + p.MargA.T + "/" + p.MargA.R + "/" + p.MargA.B
                + " B=" + p.MargB.L + "/" + p.MargB.T + "/" + p.MargB.R + "/" + p.MargB.B);
        }

        private bool MoveWindowToVisual(IntPtr h, RECT vis, Margins m)
        {
            return MoveWindowTo(h, Expand(vis, m));
        }

        private static string Describe(IntPtr h)
        {
            StringBuilder sb = new StringBuilder(256);
            Native.GetClassName(h, sb, sb.Capacity);
            StringBuilder tb = new StringBuilder(128);
            Native.GetWindowText(h, tb, tb.Capacity);
            uint pid;
            Native.GetWindowThreadProcessId(h, out pid);
            RECT r;
            Native.GetWindowRect(h, out r);
            return "cls=" + sb.ToString() + " title=" + tb.ToString() + " pid=" + pid + " rect=" + Fmt(r);
        }

        private static bool IsCloaked(IntPtr h)
        {
            int cloaked;
            int hr = Native.DwmGetWindowAttribute(h, 14, out cloaked, sizeof(int));
            return hr == 0 && cloaked != 0;
        }

        private static bool IsFullOrMax(IntPtr h, RECT r)
        {
            if (Native.IsZoomed(h)) return true;
            RECT work = WorkArea(h);
            return CoversRatio(r, work) >= 0.90;
        }

        private static bool AliveWindow(IntPtr h, uint pid)
        {
            if (h == IntPtr.Zero || !Native.IsWindow(h)) return false;
            uint p;
            Native.GetWindowThreadProcessId(h, out p);
            return p == pid;
        }

        private static RECT WorkArea(IntPtr hwnd)
        {
            IntPtr mon = Native.MonitorFromWindow(hwnd, Native.MONITOR_DEFAULTTONEAREST);
            Native.MONITORINFO mi = new Native.MONITORINFO();
            mi.cbSize = Marshal.SizeOf(typeof(Native.MONITORINFO));
            if (Native.GetMonitorInfo(mon, ref mi)) return mi.rcWork;
            return new RECT(0, 0, Screen.PrimaryScreen.Bounds.Width, Screen.PrimaryScreen.Bounds.Height);
        }

        private static long AreaOf(RECT r)
        {
            long w = r.Width, h = r.Height;
            if (w <= 0 || h <= 0) return 0;
            return w * h;
        }

        private static long InterArea(RECT a, RECT b)
        {
            int l = Math.Max(a.Left, b.Left);
            int t = Math.Max(a.Top, b.Top);
            int r = Math.Min(a.Right, b.Right);
            int bo = Math.Min(a.Bottom, b.Bottom);
            if (r <= l || bo <= t) return 0;
            return (long)(r - l) * (bo - t);
        }

        private static double CoversRatio(RECT r, RECT work)
        {
            long wa = AreaOf(work);
            if (wa <= 0) return 0;
            return (double)InterArea(r, work) / wa;
        }

        private static bool RectNear(RECT a, RECT b, int tol)
        {
            return Math.Abs(a.Left - b.Left) <= tol && Math.Abs(a.Top - b.Top) <= tol
                && Math.Abs(a.Right - b.Right) <= tol && Math.Abs(a.Bottom - b.Bottom) <= tol;
        }

        private static bool PointInRect(POINT p, RECT r)
        {
            return p.X >= r.Left && p.X < r.Right && p.Y >= r.Top && p.Y < r.Bottom;
        }

        private static RECT LeftHalf(RECT w)
        {
            int mid = w.Left + w.Width / 2;
            return new RECT(w.Left, w.Top, mid, w.Bottom);
        }

        private static RECT RightHalf(RECT w)
        {
            int mid = w.Left + w.Width / 2;
            return new RECT(mid, w.Top, w.Right, w.Bottom);
        }

        private static bool IsHalf(RECT r, RECT work, out bool isLeft)
        {
            if (RectNear(r, LeftHalf(work), HalfTolerance)) { isLeft = true; return true; }
            if (RectNear(r, RightHalf(work), HalfTolerance)) { isLeft = false; return true; }
            isLeft = false;
            return false;
        }

        private static bool IsQuarter(RECT r, RECT work)
        {
            int midX = work.Left + work.Width / 2;
            int midY = work.Top + work.Height / 2;
            RECT q1 = new RECT(work.Left, work.Top, midX, midY);
            RECT q2 = new RECT(midX, work.Top, work.Right, midY);
            RECT q3 = new RECT(work.Left, midY, midX, work.Bottom);
            RECT q4 = new RECT(midX, midY, work.Right, work.Bottom);
            return RectNear(r, q1, HalfTolerance) || RectNear(r, q2, HalfTolerance)
                || RectNear(r, q3, HalfTolerance) || RectNear(r, q4, HalfTolerance);
        }

        private static void SplitWork(RECT work, int leftWidth, out RECT leftRect, out RECT rightRect)
        {
            if (leftWidth < MinPartnerSize) leftWidth = MinPartnerSize;
            int maxLeft = work.Width - MinPartnerSize;
            if (leftWidth > maxLeft) leftWidth = maxLeft;
            int mid = work.Left + leftWidth;
            leftRect = new RECT(work.Left, work.Top, mid, work.Bottom);
            rightRect = new RECT(mid, work.Top, work.Right, work.Bottom);
        }

        // targetFull: target is fullscreen/maximized -> keep the dragged window's width,
        // target fills the rest; otherwise keep the target window's width, dragged fills the rest.
        private static void PairLayout(RECT work, bool draggedLeft, bool targetFull, int targetWidth, int draggedWidth, out RECT leftRect, out RECT rightRect)
        {
            int leftWidth;
            if (targetFull) leftWidth = draggedLeft ? draggedWidth : work.Width - draggedWidth;
            else leftWidth = draggedLeft ? work.Width - targetWidth : targetWidth;
            SplitWork(work, leftWidth, out leftRect, out rightRect);
        }

        private bool MoveWindowTo(IntPtr h, RECT r)
        {
            bool ok = Native.SetWindowPos(h, IntPtr.Zero, r.Left, r.Top, r.Width, r.Height, SWP_FLAGS);
            if (!ok) Log("SetWindowPos fail hwnd=0x" + h.ToString("X") + " err=" + Marshal.GetLastWin32Error());
            return ok;
        }

        private static string Fmt(RECT r)
        {
            return string.Format("({0},{1} {2}x{3})", r.Left, r.Top, r.Width, r.Height);
        }
    }

    internal static class AutoStartUtil
    {
        private const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        private const string ApprovedKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run";
        private const string RunValueName = "WindowSnap";

        public static string ExePathQuoted()
        {
            return "\"" + Path.GetFullPath(Application.ExecutablePath) + "\"";
        }

        public static bool IsEnabled()
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(RunKeyPath, false))
                {
                    if (k == null) return false;
                    object v = k.GetValue(RunValueName);
                    if (v == null) return false;
                    string s = v.ToString().Trim();
                    if (s.Length == 0) return false;
                    using (RegistryKey ap = Registry.CurrentUser.OpenSubKey(ApprovedKeyPath, false))
                    {
                        if (ap != null)
                        {
                            byte[] arr = ap.GetValue(RunValueName) as byte[];
                            if (arr != null && arr.Length > 0 && (arr[0] & 1) != 0) return false;
                        }
                    }
                    return s.IndexOf(Path.GetFullPath(Application.ExecutablePath), StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
            catch { return false; }
        }

        public static bool SetEnabled(bool on)
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.CreateSubKey(RunKeyPath))
                {
                    if (k == null) return false;
                    if (on) k.SetValue(RunValueName, ExePathQuoted(), RegistryValueKind.String);
                    else k.DeleteValue(RunValueName, false);
                }
                if (on)
                {
                    // clear a Task Manager "disabled" mark so the enabled entry actually starts
                    using (RegistryKey ap = Registry.CurrentUser.OpenSubKey(ApprovedKeyPath, true))
                    {
                        if (ap != null) ap.DeleteValue(RunValueName, false);
                    }
                }
                return true;
            }
            catch { return false; }
        }

        public static void Heal()
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(RunKeyPath, false))
                {
                    if (k == null) return;
                    object v = k.GetValue(RunValueName);
                    if (v == null) return;
                    string cur = v.ToString().Trim();
                    string want = ExePathQuoted();
                    if (string.Equals(cur, want, StringComparison.OrdinalIgnoreCase)) return;
                    using (RegistryKey w = Registry.CurrentUser.OpenSubKey(RunKeyPath, true))
                    {
                        if (w != null) w.SetValue(RunValueName, want, RegistryValueKind.String);
                    }
                }
            }
            catch { }
        }
    }

    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            bool debug = Array.IndexOf(args, "--debug") >= 0;
            try { Native.SetProcessDpiAwarenessContext(new IntPtr(-4)); }
            catch { try { Native.SetProcessDPIAware(); } catch { } }
            EnsureDragFullWindows();
            AutoStartUtil.Heal();
            bool createdNew;
            using (Mutex mutex = new Mutex(true, "Local\\WindowSnap_SingleInstance", out createdNew))
            {
                if (!createdNew) return;
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new SnapContext(debug));
                GC.KeepAlive(mutex);
            }
        }

        private static void EnsureDragFullWindows()
        {
            try
            {
                object v = null;
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Control Panel\Desktop", false))
                {
                    if (k != null) v = k.GetValue("DragFullWindows");
                }
                if (v != null && v.ToString() == "1") return;
                Native.SystemParametersInfo(Native.SPI_SETDRAGFULLWINDOWS, 1, IntPtr.Zero, Native.SPIF_UPDATEINIFILE | Native.SPIF_SENDCHANGE);
            }
            catch { }
        }
    }
}
