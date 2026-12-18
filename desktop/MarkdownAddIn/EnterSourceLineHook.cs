using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace MarkdownAddIn;

/// <summary>
/// 监听 OneNote 中的 Enter。光标在渲染块行末时，OneNote 原生会新建继承上一段
/// QuickStyle/列表/内联样式的新行；这里拦截这次 Enter，直接插入未渲染源码空行并放置光标，
/// 其余情况再把 Enter 原样转发给 OneNote。
/// </summary>
internal static class EnterSourceLineHook
{
    private const int WH_KEYBOARD_LL = 13;
    private const int WM_KEYDOWN = 0x0100;
    private const int WM_QUIT = 0x0012;
    private const int VK_RETURN = 0x0D;
    private const int VK_SHIFT = 0x10;
    private const int VK_CONTROL = 0x11;
    private const int VK_MENU = 0x12;
    private const int LLKHF_INJECTED = 0x10;
    private const uint KEYEVENTF_KEYUP = 0x0002;

    private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

    [StructLayout(LayoutKind.Sequential)]
    private struct KBDLLHOOKSTRUCT
    {
        public uint vkCode;
        public uint scanCode;
        public uint flags;
        public uint time;
        public IntPtr dwExtraInfo;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MSG
    {
        public IntPtr hwnd;
        public uint message;
        public UIntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public int ptX;
        public int ptY;
    }

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool UnhookWindowsHookEx(IntPtr hhk);

    [DllImport("user32.dll")]
    private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    [DllImport("user32.dll")]
    private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

    [DllImport("user32.dll")]
    private static extern short GetAsyncKeyState(int vKey);

    [DllImport("user32.dll")]
    private static extern int GetMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax);

    [DllImport("user32.dll")]
    private static extern bool PeekMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);

    [DllImport("user32.dll")]
    private static extern bool TranslateMessage(ref MSG lpMsg);

    [DllImport("user32.dll")]
    private static extern IntPtr DispatchMessage(ref MSG lpMsg);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool PostThreadMessage(uint idThread, uint Msg, IntPtr wParam, IntPtr lParam);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr GetModuleHandle(string? lpModuleName);

    private static readonly object Sync = new();
    private static readonly AutoResetEvent WorkEvent = new(false);
    private static LowLevelKeyboardProc? _hookProc; // 保持委托存活，避免被 GC 回收
    private static Thread? _hookThread;
    private static Thread? _workerThread;
    private static uint _hookThreadId;
    private static IntPtr _hookHandle;
    private static volatile bool _stopping;
    private static int _generation;
    private static int _pendingEnters;
    private static long _lastErrorTicks;

    public static void Start()
    {
        lock (Sync)
        {
            if (_hookThread != null && _hookThread.IsAlive) return;
            _stopping = false;
            Interlocked.Exchange(ref _pendingEnters, 0);
            var generation = ++_generation;
            _hookProc = HookProc;

            var ready = new ManualResetEventSlim(false);
            var hookThread = new Thread(() =>
            {
                var installed = IntPtr.Zero;
                try
                {
                    _hookThreadId = GetCurrentThreadId();
                    // 先创建消息队列，确保 Stop() 的 PostThreadMessage(WM_QUIT) 不会丢失。
                    PeekMessage(out _, IntPtr.Zero, 0, 0, 0);
                    var moduleName = Process.GetCurrentProcess().MainModule?.ModuleName;
                    installed = SetWindowsHookEx(WH_KEYBOARD_LL, _hookProc, GetModuleHandle(moduleName), 0);
                    lock (Sync) { _hookHandle = installed; }
                    ready.Set();
                    if (installed == IntPtr.Zero)
                    {
                        Connect.Log($"EnterSourceLineHook install failed: {Marshal.GetLastWin32Error()}");
                        return;
                    }
                    while (GetMessage(out var msg, IntPtr.Zero, 0, 0) > 0)
                    {
                        TranslateMessage(ref msg);
                        DispatchMessage(ref msg);
                    }
                }
                catch (Exception ex)
                {
                    Connect.Log($"EnterSourceLineHook thread error: {ex.Message}");
                    ready.Set();
                }
                finally
                {
                    if (installed != IntPtr.Zero)
                    {
                        UnhookWindowsHookEx(installed);
                        lock (Sync)
                        {
                            if (_hookHandle == installed) _hookHandle = IntPtr.Zero;
                        }
                    }
                }
            })
            {
                IsBackground = true,
                Name = "MarkdownAddIn EnterSourceLineHook",
            };
            hookThread.SetApartmentState(ApartmentState.STA);

            var workerThread = new Thread(() => WorkerLoop(generation))
            {
                IsBackground = true,
                Name = "MarkdownAddIn EnterSourceLineWorker",
            };
            workerThread.SetApartmentState(ApartmentState.STA);

            _hookThread = hookThread;
            _workerThread = workerThread;
            workerThread.Start();
            hookThread.Start();
            ready.Wait(3000);
        }
    }

    public static void Stop()
    {
        lock (Sync)
        {
            _stopping = true;
            _generation++;
            Interlocked.Exchange(ref _pendingEnters, 0);
            WorkEvent.Set();
            var hookThreadId = _hookThreadId;
            if (hookThreadId != 0)
            {
                PostThreadMessage(hookThreadId, WM_QUIT, IntPtr.Zero, IntPtr.Zero);
                _hookThreadId = 0;
            }
            _hookHandle = IntPtr.Zero;
            _hookThread = null;
            _workerThread = null;
        }
    }

    private static IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam)
    {
        try
        {
            if (nCode >= 0 && !_stopping && wParam == (IntPtr)WM_KEYDOWN)
            {
                var info = Marshal.PtrToStructure<KBDLLHOOKSTRUCT>(lParam);
                if (info.vkCode == VK_RETURN &&
                    (info.flags & LLKHF_INJECTED) == 0 &&
                    !IsModifierDown(VK_SHIFT) &&
                    !IsModifierDown(VK_CONTROL) &&
                    !IsModifierDown(VK_MENU) &&
                    IsOneNoteForeground())
                {
                    Interlocked.Increment(ref _pendingEnters);
                    WorkEvent.Set();
                    return (IntPtr)1; // 拦截 Enter，由后台线程决定插入源码行还是补发 Enter
                }
            }
        }
        catch
        {
            // 全局键盘钩子绝不能抛出异常，否则会影响系统输入。
        }
        return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
    }

    private static bool IsModifierDown(int vKey) => (GetAsyncKeyState(vKey) & 0x8000) != 0;

    private static bool IsOneNoteForeground()
    {
        var foreground = GetForegroundWindow();
        if (foreground == IntPtr.Zero) return false;
        GetWindowThreadProcessId(foreground, out var processId);
        if (processId == 0) return false;
        try
        {
            using var process = Process.GetProcessById((int)processId);
            if (!string.Equals(process.ProcessName, "ONENOTE", StringComparison.OrdinalIgnoreCase)) return false;
            var className = new StringBuilder(64);
            if (GetClassName(foreground, className, className.Capacity) <= 0) return false;
            var name = className.ToString();
            return string.Equals(name, "Framework::CFrame", StringComparison.OrdinalIgnoreCase) ||
                name.IndexOf("OneNote", StringComparison.OrdinalIgnoreCase) >= 0;
        }
        catch
        {
            return false;
        }
    }

    private static void WorkerLoop(int generation)
    {
        while (!_stopping && generation == Volatile.Read(ref _generation))
        {
            WorkEvent.WaitOne();
            if (_stopping || generation != Volatile.Read(ref _generation)) break;
            while (!_stopping && generation == Volatile.Read(ref _generation) &&
                Volatile.Read(ref _pendingEnters) > 0)
            {
                Interlocked.Decrement(ref _pendingEnters);
                var handled = false;
                try
                {
                    handled = MarkdownAddInBridge.HandleEnterKey();
                }
                catch (Exception ex)
                {
                    var now = (long)Environment.TickCount;
                    var last = Interlocked.Read(ref _lastErrorTicks);
                    if (last == 0 || unchecked(now - last) > 10000)
                    {
                        Interlocked.Exchange(ref _lastErrorTicks, now);
                        Connect.Log($"EnterSourceLineHook warning: {ex.Message}");
                    }
                }
                if (!handled)
                {
                    if (_stopping || generation != Volatile.Read(ref _generation)) break;
                    Thread.Sleep(10);
                    ReplayEnter();
                }
            }
        }
    }

    private static void ReplayEnter()
    {
        // 合成按键带 LLKHF_INJECTED 标记，会被本钩子忽略，交给 OneNote 正常处理。
        keybd_event(VK_RETURN, 0, 0, UIntPtr.Zero);
        keybd_event(VK_RETURN, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
    }
}
