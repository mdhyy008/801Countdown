using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows.Media;
using Color = System.Drawing.Color;
using Ppt = Microsoft.Office.Interop.PowerPoint;
using ComTypes = System.Runtime.InteropServices.ComTypes;

namespace _801CountdownApp1
{
    public partial class Form1 : Form
    {
        private int remainingSeconds = 800;
        private int totalSeconds = 800;
        private bool isCountingDown = false;
        private Point mouseOffset;
        private bool isMouseDown = false;
        private bool timerVisible = true;
        private WebControlServer webServer;
        private bool flash3Enabled;
        private MediaPlayer endSoundPlayer;
        private System.Windows.Forms.Timer pptTimer;
        private System.Windows.Forms.Timer topMostTimer;
        private bool pptAutoEnabled = false;
        private bool smartPptTiming;
        private string smartDocKey;
        private int smartDocProcessId;
        // 手动优先：手动暂停/重置后，全屏变化不再自动启动或重置计时
        private bool manualOverride;
        // 状态去抖：全屏状态连续两次检测一致才认定切换
        private bool? settledFullscreen;
        private int fullscreenMismatchCount;
        private bool showSlideInfoEnabled = false;
        private bool pptWasFullscreen = false;
        private string lastSlideInfo;
        private string lastDisplayText = "";
        private volatile int lastSlideIndex;
        private int? cachedTotalSlides;
        // COM 降载：读页数/文档名每秒最多一次，失败后退避，避免高频自动化调用拖垮放映软件
        // 两条通道各自记失败与退避：文档名读失败不能连带把页数也一起停掉
        private DateTime lastPageSampleTime = DateTime.MinValue;
        private DateTime lastNameSampleTime = DateTime.MinValue;
        private DateTime pageBackoffUntil = DateTime.MinValue;
        private int pageFailCount;
        private DateTime lastPageInfoTime = DateTime.MinValue;
        private bool comCallRejected;
        private DateTime nameBackoffUntil = DateTime.MinValue;
        private int nameFailCount;
        private string cachedPresentationName;
        private bool pptStrongUnreliable;
        private bool slideHeightAdjusted;
        private float originalFontSize = 16f;
        private bool allowNegative;
        private bool alarmTriggered;
        private bool pureSlideMode;
        private bool preAlertEnabled;
        private int preAlertSeconds = 60;
        private bool preAlertTriggered;
        private int webPort = 9051;
        private static readonly object previewExportLock = new object();
        private static int previewExportActive;
        private ToolStripMenuItem screenMenuItem;
        private ToolStripMenuItem opacityMenuItem;
        private ToolStripMenuItem fontSizeMenuItem;
        private CountdownStyleKind styleKind = CountdownStyleKind.Default;
        private Image customBackgroundImage;
        private System.IO.MemoryStream customBackgroundStream;
        private string customBackgroundPath;
        private BackgroundImageMode backgroundImageMode = BackgroundImageMode.Fit;
        private int[] backgroundFrameDelays;
        private int backgroundFrameIndex;
        private System.Windows.Forms.Timer backgroundTimer;
        private System.Windows.Forms.Timer detectLogTimer;
        private System.IO.StreamWriter detectLogWriter;
        private int detectLogTicks;
        private NotifyIcon trayIcon;
        private ContextMenuStrip trayMenu;
        private ToolStripMenuItem trayShowItem;
        private ToolStripMenuItem trayPauseItem;
        private ToolStripMenuItem trayLogItem;
        private bool shuttingDown;
        private double layerOpacity = 1.0;
        private bool captureMode;
        private int paddingValue = 16;
        private bool drawingLayered;
        private bool mouseInsideWindow;
        private bool tooltipEnabled = true;
        private readonly ToolTip slideToolTip = new ToolTip
        {
            InitialDelay = 300,
            AutoPopDelay = 10000,
            ReshowDelay = 100,
            ShowAlways = true
        };

        // Win32 API for PPT/WPS fullscreen detection
        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder className, int maxCount);
        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetWindowText(IntPtr hWnd, System.Text.StringBuilder text, int maxCount);
        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
        [DllImport("user32.dll")]
        private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);
        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);
        private const uint KEYEVENTF_KEYUP = 0x0002;
        private const uint KEYEVENTF_EXTENDEDKEY = 0x0001;
        private const int SW_RESTORE = 9;
        // 放映软件 COM 自动化兜底：枚举运行对象表 + 按窗口句柄取原生自动化对象
        [DllImport("ole32.dll", PreserveSig = false)]
        private static extern void GetRunningObjectTable(int reserved, out ComTypes.IRunningObjectTable pprot);
        [DllImport("ole32.dll", PreserveSig = false)]
        private static extern void CreateBindCtx(int reserved, out ComTypes.IBindCtx ppbc);
        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint dwId, ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out object ppvObject);
        private static readonly Guid IID_IDispatch = new Guid("00020400-0000-0000-C000-000000000046");
        private const uint OBJID_NATIVEOM = 0xFFFFFFF0;
        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        private const uint SWP_NOSIZE = 0x0001;
        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_SHOWWINDOW = 0x0040;
        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left; public int Top; public int Right; public int Bottom; }

        // 全屏判定用实时显示器矩形：切分辨率后 Screen 缓存可能还是旧值
        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromWindow(IntPtr hWnd, uint flags);
        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);
        private const uint MONITOR_DEFAULTTONEAREST = 2;
        [StructLayout(LayoutKind.Sequential)]
        private struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public uint dwFlags;
        }

        // 检测日志用：DPI 感知、每台显示器 DPI
        [DllImport("user32.dll")]
        private static extern IntPtr GetThreadDpiAwarenessContext();
        [DllImport("user32.dll")]
        private static extern int GetAwarenessFromDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromPoint(POINT pt, uint flags);
        [DllImport("shcore.dll")]
        private static extern int GetDpiForMonitor(IntPtr hmonitor, int dpiType, out uint dpiX, out uint dpiY);
        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X; public int Y; }

        // 分层窗口：内容绘制到 32 位 ARGB 位图后整块提交，边缘抗锯齿且背景可透明
        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr GetDC(IntPtr hWnd);
        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);
        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hdc);
        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hdc);
        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hdc, IntPtr hgdiobj);
        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr hObject);
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, IntPtr pptDst,
            ref Size psize, IntPtr hdcSrc, ref Point pprSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);
        [DllImport("user32.dll")]
        private static extern int GetWindowLong(IntPtr hWnd, int nIndex);
        [DllImport("user32.dll")]
        private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);
        private const int GWL_EXSTYLE = -20;
        private const int WS_EX_LAYERED = 0x80000;
        private const int ULW_ALPHA = 2;
        private const byte AC_SRC_OVER = 0;
        private const byte AC_SRC_ALPHA = 1;
        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        private struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }
        public Form1()
        {
            webPort = LoadWebPort();
            RegisterUrlAcl(webPort);
            AddFirewallRule(webPort);
            InitializeComponent();
            this.DoubleBuffered = true;
            this.TopMost = true;
            // 界面改由分层窗口整块自绘，Label 只用于保存文字、字体和测量
            centerLabel.Visible = false;
            SetStyle(ControlStyles.StandardClick | ControlStyles.StandardDoubleClick, true);
            UpdateDisplay();
            this.MouseDoubleClick += CenterLabel_MouseDoubleClick;
            this.MouseEnter += (s, e) => { mouseInsideWindow = true; UpdateSlideToolTip(); };
            this.MouseLeave += (s, e) => { mouseInsideWindow = false; };
            this.MouseDown += Form_MouseDown;
            this.MouseMove += Form_MouseMove;
            this.MouseUp += Form_MouseUp;
            this.MouseUp += Form1_MouseUp;
            timer1.Tick += Timer1_Tick;
            // 右键菜单事件
            resetMenuItem.Click += ResetMenuItem_Click;
            topCenterMenuItem.Click += TopCenterMenuItem_Click;
            topRightMenuItem.Click += TopRightMenuItem_Click;
            closeMenuItem.Click += CloseMenuItem_Click;
            settingsMenuItem.Click += SettingsMenuItem_Click;
            // 启动Web控制服务器
            webServer = new WebControlServer(this, webPort);
            webServer.Start();
            // PPT全屏检测定时器
            pptTimer = new System.Windows.Forms.Timer(components);
            pptTimer.Interval = 500;
            pptTimer.Tick += PptTimer_Tick;
            // 其他置顶窗口可能把倒计时压下去，每 30 秒重新确认一次置顶
            backgroundTimer = new System.Windows.Forms.Timer(components);
            backgroundTimer.Tick += BackgroundTimer_Tick;
            topMostTimer = new System.Windows.Forms.Timer(components);
            topMostTimer.Interval = 30000;
            topMostTimer.Tick += (s, e) =>
            {
                if (!timerVisible || !IsHandleCreated || !Visible) return;
                if (contextMenuStrip1.Visible) return; // 别把弹出的右键菜单压到窗口后面
                RestoreTopMost();
            };
            topMostTimer.Start();
            CreateTrayIcon();
            Microsoft.Win32.SystemEvents.DisplaySettingsChanged += OnDisplaySettingsChanged;
            this.FormClosing += Form1_FormClosing;
        }

        // 切换分辨率/插拔显示器后：重置全屏判定状态，并把窗口拉回可见区域
        private void OnDisplaySettingsChanged(object sender, EventArgs e)
        {
            settledFullscreen = null;
            fullscreenMismatchCount = 0;
            if (!IsHandleCreated || IsDisposed) return;
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed) return;
                    if (timerVisible) EnsureWindowOnScreen();
                    RedrawLayered();
                }));
            }
            catch { }
        }

        // 托盘图标：窗口隐藏或跑到屏幕外时靠它找回，并提供排障入口
        private void CreateTrayIcon()
        {
            trayMenu = new ContextMenuStrip();

            trayShowItem = new ToolStripMenuItem();
            trayShowItem.Click += (s, e) => ToggleTimerVisible();
            trayPauseItem = new ToolStripMenuItem();
            trayPauseItem.Click += (s, e) => ToggleCountdown();
            var resetItem = new ToolStripMenuItem("重置计时");
            resetItem.Click += (s, e) =>
            {
                timer1.Stop();
                isCountingDown = false;
                ManualReset();
            };
            var settingsItem = new ToolStripMenuItem("设置");
            settingsItem.Click += (s, e) => SettingsMenuItem_Click(s, EventArgs.Empty);

            var forceShowItem = new ToolStripMenuItem("强制显示倒计时");
            forceShowItem.Click += (s, e) => ForceShowTimer();
            trayLogItem = new ToolStripMenuItem();
            trayLogItem.Click += (s, e) => ToggleDetectionLogFromTray();

            var exitItem = new ToolStripMenuItem("退出程序");
            exitItem.Click += (s, e) => Application.Exit();

            trayMenu.Items.AddRange(new ToolStripItem[]
            {
                trayShowItem, trayPauseItem, resetItem,
                new ToolStripSeparator(),
                settingsItem,
                new ToolStripSeparator(),
                forceShowItem, trayLogItem,
                new ToolStripSeparator(),
                exitItem
            });
            trayMenu.Opening += (s, e) => UpdateTrayMenuState();
            UpdateTrayMenuState();

            trayIcon = new NotifyIcon
            {
                Icon = this.Icon ?? SystemIcons.Application,
                Text = "801倒计时",
                Visible = true,
                ContextMenuStrip = trayMenu
            };
            trayIcon.DoubleClick += (s, e) => ForceShowTimer();
        }

        private void UpdateTrayMenuState()
        {
            if (trayShowItem != null) trayShowItem.Text = timerVisible ? "隐藏倒计时" : "显示倒计时";
            if (trayPauseItem != null) trayPauseItem.Text = isCountingDown ? "暂停计时" : "继续计时";
            if (trayLogItem != null) trayLogItem.Text = detectLogTimer != null ? "停止收集日志" : "开始收集日志（30秒）";
        }

        // 排障：把窗口拉回可见区域并置顶，不改计时状态
        public void ForceShowTimer()
        {
            timerVisible = true;
            EnsureWindowOnScreen();
            this.Visible = true;
            RestoreTopMost();
            RedrawLayered();
            UpdateTrayMenuState();
        }

        private void ToggleDetectionLogFromTray()
        {
            if (detectLogTimer != null)
            {
                StopDetectionLog();
                return;
            }
            if (!StartDetectionLog())
            {
                trayIcon?.ShowBalloonTip(3000, "801倒计时", "日志文件无法写入", ToolTipIcon.Warning);
            }
            UpdateTrayMenuState();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            int exStyle = GetWindowLong(Handle, GWL_EXSTYLE);
            SetWindowLong(Handle, GWL_EXSTYLE,
                captureMode ? (exStyle & ~WS_EX_LAYERED) : (exStyle | WS_EX_LAYERED));
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible) RedrawLayered();
        }

        private static int LoadWebPort()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1"))
                {
                    if (key?.GetValue("WebPort") is int port && port >= 1 && port <= 65535)
                        return port;
                }
            }
            catch { }
            return 9051;
        }

        private void RestartWebServer(int port)
        {
            webServer?.Stop();
            webServer = null;
            webPort = port;
            RegisterUrlAcl(port);
            AddFirewallRule(port);
            var server = new WebControlServer(this, port);
            if (!server.Start())
            {
                MessageBox.Show(
                    $"网页控制器端口 {port} 启动失败，可能已被占用或没有监听权限。\r\n错误信息：{server.LastError}",
                    "远控启动失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            webServer = server;
        }

        private void RegisterUrlAcl(int port)
        {
            try
            {
                string url = $"http://+:{port}/";
                string user = "Everyone";
                if (!IsUrlAclExists(url))
                {
                    var psi = new System.Diagnostics.ProcessStartInfo("netsh", $"http add urlacl url={url} user={user}")
                    {
                        Verb = "runas",
                        CreateNoWindow = true,
                        UseShellExecute = true
                    };
                    var proc = System.Diagnostics.Process.Start(psi);
                    proc.WaitForExit();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"注册URL ACL失败，请用管理员身份运行或手动执行：\r\nnetsh http add urlacl url=http://+:{port}/ user=Everyone\r\n错误信息：" + ex.Message, "端口权限错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private bool IsUrlAclExists(string url)
        {
            try
            {
                var psi = new System.Diagnostics.ProcessStartInfo("netsh", "http show urlacl")
                {
                    RedirectStandardOutput = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                var proc = System.Diagnostics.Process.Start(psi);
                string output = proc.StandardOutput.ReadToEnd();
                proc.WaitForExit();
                return output.Contains(url);
            }
            catch { return false; }
        }

        private void AddFirewallRule(int port)
        {
            try
            {
                string ruleName = "801CountdownApp1_" + port;
                string arguments = $"advfirewall firewall show rule name={ruleName}";
                var psi = new System.Diagnostics.ProcessStartInfo("netsh", arguments)
                {
                    RedirectStandardOutput = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                var proc = System.Diagnostics.Process.Start(psi);
                string output = proc.StandardOutput.ReadToEnd();
                proc.WaitForExit();
                if (!output.Contains(ruleName))
                {
                    // 添加规则
                    string addArgs = $"advfirewall firewall add rule name={ruleName} dir=in action=allow protocol=TCP localport={port}";
                    var addPsi = new System.Diagnostics.ProcessStartInfo("netsh", addArgs)
                    {
                        Verb = "runas",
                        CreateNoWindow = true,
                        UseShellExecute = true
                    };
                    var addProc = System.Diagnostics.Process.Start(addPsi);
                    addProc.WaitForExit();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"添加防火墙规则失败，请用管理员身份运行或手动执行：\r\nnetsh advfirewall firewall add rule name=801CountdownApp1_{port} dir=in action=allow protocol=TCP localport={port}\r\n错误信息：" + ex.Message, "防火墙规则错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void CenterLabel_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                if (!isCountingDown)
                {
                    // 手动启动：重新允许全屏智能计时接管
                    manualOverride = false;
                    isCountingDown = true;
                    timer1.Start();
                }
                else
                {
                    // 手动暂停：以手动操作为准，全屏变化不再自动启动或重置
                    manualOverride = true;
                    isCountingDown = false;
                    timer1.Stop();
                }
            }
        }

        private async void Timer1_Tick(object sender, EventArgs e)
        {
            int before = remainingSeconds;
            if (remainingSeconds > 0 || allowNegative)
            {
                remainingSeconds--;
                UpdateDisplay();
                if (mouseInsideWindow) UpdateSlideToolTip();
            }

            // 结束前提醒：跨过阈值的那一秒触发一次，起步时已低于阈值则不补触发
            if (preAlertEnabled && !preAlertTriggered && remainingSeconds > 0
                && before > preAlertSeconds && remainingSeconds <= preAlertSeconds)
            {
                preAlertTriggered = true;
                // 结束前提醒是独立开关，勾选即响，不受「提示音」总开关影响
                PlayEndSound(force: true);
                if (flash3Enabled) await FlashWindowOnceAsync();
            }

            // 归零时触发提示音和闪烁（仅一次）
            if (remainingSeconds <= 0 && !alarmTriggered)
            {
                alarmTriggered = true;
                PlayEndSound();
                if (flash3Enabled)
                {
                    await FlashWindowAsync();
                }
            }

            // 非负数模式：归零后停止计时
            if (!allowNegative && remainingSeconds <= 0 && isCountingDown)
            {
                timer1.Stop();
                isCountingDown = false;
            }
        }

        private async Task FlashWindowOnceAsync()
        {
            Color origBack = this.BackColor;
            Color origFore = centerLabel.ForeColor;
            this.BackColor = Color.White;
            centerLabel.ForeColor = Color.Red;
            RedrawLayered();
            await Task.Delay(300);
            this.BackColor = origBack;
            centerLabel.ForeColor = origFore;
            RedrawLayered();
            await Task.Delay(300);
        }

        public async Task FlashWindowAsync()
        {
            Color origBack = this.BackColor;
            Color origFore = centerLabel.ForeColor;
            for (int i = 0; i < 3; i++)
            {
                this.BackColor = Color.White;
                centerLabel.ForeColor = Color.Red;
                RedrawLayered();
                await Task.Delay(300);
                this.BackColor = origBack;
                centerLabel.ForeColor = origFore;
                RedrawLayered();
                await Task.Delay(300);
            }
        }

        private string FormatTime(int totalSeconds)
        {
            bool neg = totalSeconds < 0;
            if (neg) totalSeconds = -totalSeconds;
            int minutes = totalSeconds / 60;
            int seconds = totalSeconds % 60;
            return (neg ? "-" : "") + string.Format("{0:D2}:{1:D2}", minutes, seconds);
        }

        private void Form_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                mouseOffset = new Point(-e.X, -e.Y);
                isMouseDown = true;
            }
        }

        private void Form_MouseMove(object sender, MouseEventArgs e)
        {
            if (isMouseDown)
            {
                Point mousePos = Control.MousePosition;
                mousePos.Offset(mouseOffset.X, mouseOffset.Y);
                this.Location = mousePos;
                SaveWindowLocation();
            }
        }

        private void Form_MouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                isMouseDown = false;
            }
        }

        private void SaveWindowLocation()
        {
            RegistryKey key = Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("Left", this.Left);
            key.SetValue("Top", this.Top);
            key.Close();
        }

        private void LoadWindowLocation()
        {
            RegistryKey key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
            if (key != null)
            {
                object left = key.GetValue("Left");
                object top = key.GetValue("Top");
                if (left != null && top != null)
                {
                    this.Left = (int)left;
                    this.Top = (int)top;
                }
                key.Close();
            }
            EnsureWindowOnScreen();
        }

        private bool IsWindowOnScreen()
        {
            var rect = new Rectangle(this.Left, this.Top,
                Math.Max(this.Width, 130), Math.Max(this.Height, 70));
            foreach (Screen screen in Screen.AllScreens)
            {
                Rectangle overlap = Rectangle.Intersect(rect, screen.WorkingArea);
                if (overlap.Width >= 40 && overlap.Height >= 30) return true;
            }
            return false;
        }

        // 上次的坐标可能落在已拔掉的显示器上（换电脑、投影断开），拉回主屏可见区域
        private void EnsureWindowOnScreen()
        {
            if (IsWindowOnScreen()) return;
            Rectangle area = Screen.PrimaryScreen.WorkingArea;
            this.Left = area.Left + 50;
            this.Top = area.Top + 50;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            LoadWindowLocation();
            ApplyConfigFromRegistry();
            LoadSwitchStates();
            // 透明度 / 字号快捷子菜单
            opacityMenuItem = BuildQuickMenuItem("透明度",
                new[] { "100%", "80%", "60%", "40%" },
                new[] { 250, 200, 150, 100 },
                SetOpacity);
            fontSizeMenuItem = BuildQuickMenuItem("字号",
                new[] { "16", "24", "32", "48" },
                new[] { 16, 24, 32, 48 },
                SetFontSize);
            contextMenuStrip1.Items.Insert(2, opacityMenuItem);
            contextMenuStrip1.Items.Insert(3, fontSizeMenuItem);
            // 多屏切换菜单项（每次打开右键菜单时检测屏幕数量）
            screenMenuItem = new ToolStripMenuItem("切换屏幕");
            screenMenuItem.Click += ScreenMenuItem_Click;
            contextMenuStrip1.Items.Insert(contextMenuStrip1.Items.Count - 2, screenMenuItem);
            contextMenuStrip1.Opening += (_, __) =>
            {
                UpdateScreenMenuItemVisibility();
                UpdateQuickMenuItemChecks();
            };
        }

        private static ToolStripMenuItem BuildQuickMenuItem(string title, string[] labels, int[] values, Action<int> apply)
        {
            var root = new ToolStripMenuItem(title);
            for (int i = 0; i < labels.Length; i++)
            {
                int value = values[i];
                var item = new ToolStripMenuItem(labels[i]) { Tag = value };
                item.Click += (s, args) => apply(value);
                root.DropDownItems.Add(item);
            }
            return root;
        }

        private void UpdateQuickMenuItemChecks()
        {
            if (opacityMenuItem == null || fontSizeMenuItem == null) return;
            int currentOpacity = GetOpacityValue();
            foreach (ToolStripItem item in opacityMenuItem.DropDownItems)
            {
                if (item is ToolStripMenuItem mi && mi.Tag is int v) mi.Checked = v == currentOpacity;
            }
            int currentFontSize = GetFontSize();
            foreach (ToolStripItem item in fontSizeMenuItem.DropDownItems)
            {
                if (item is ToolStripMenuItem mi && mi.Tag is int v) mi.Checked = v == currentFontSize;
            }
        }

        private void ScreenMenuItem_Click(object sender, EventArgs e)
        {
            CycleScreen();
        }

        public void CycleScreen()
        {
            var screens = Screen.AllScreens;
            if (screens.Length < 2) return;
            var current = Screen.FromControl(this);
            int idx = Array.IndexOf(screens, current);
            var next = screens[(idx + 1) % screens.Length];
            this.Location = new Point(next.WorkingArea.Left + 50, next.WorkingArea.Top + 50);
        }

        private void UpdateScreenMenuItemVisibility()
        {
            if (screenMenuItem != null)
                screenMenuItem.Visible = Screen.AllScreens.Length > 1;
        }

        private void ResetMenuItem_Click(object sender, EventArgs e)
        {
            // 重置表示重新准备计时，不阻止全屏自动计时接管
            manualOverride = false;
            timer1.Stop();
            isCountingDown = false;
            ResetTimeFromRegistry();
        }

        // 远控网页的手动重置：与窗口内重置同等对待
        public void ManualReset()
        {
            manualOverride = false;
            ResetTimeFromRegistry();
        }

        public void ResetTimeFromRegistry()
        {
            alarmTriggered = false;
            preAlertTriggered = false;
            var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
            if (key != null)
            {
                object totalTime = key.GetValue("TotalTime");
                object timeUnit = key.GetValue("TimeUnit");
                if (totalTime != null && timeUnit != null)
                {
                    int value = 0;
                    int.TryParse(totalTime.ToString(), out value);
                    int unit = (int)timeUnit;
                    if (unit == 0) // 分
                        remainingSeconds = value > int.MaxValue / 60 ? int.MaxValue : value * 60;
                    else // 秒
                        remainingSeconds = value;
                    totalSeconds = remainingSeconds;
                }
                key.Close();
            }
            UpdateDisplay();
            UpdateSlideToolTip();
            timer1.Stop();
            isCountingDown = false;
        }

        private void TopCenterMenuItem_Click(object sender, EventArgs e)
        {
            MoveToTopCenter();
        }

        private void TopRightMenuItem_Click(object sender, EventArgs e)
        {
            MoveToRightTop();
        }

        private void Form1_MouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                contextMenuStrip1.Show(this, e.Location);
            }
        }

        private void CloseMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            shuttingDown = true;
            Microsoft.Win32.SystemEvents.DisplaySettingsChanged -= OnDisplaySettingsChanged;
            pptTimer?.Stop();
            backgroundTimer?.Stop();
            StopDetectionLog();
            if (trayIcon != null)
            {
                trayIcon.Visible = false;
                trayIcon.Dispose();
                trayIcon = null;
            }
            webServer?.Stop();
            slideToolTip.Dispose();
            ClearCustomBackground();
        }

        private void SettingsMenuItem_Click(object sender, EventArgs e)
        {
            foreach (Form f in Application.OpenForms)
            {
                if (f is Form2) { f.BringToFront(); return; }
            }
            var form2 = new Form2();
            form2.CurrentLabelFont = centerLabel.Font;
            form2.FontSelected += (s, font) =>
            {
                centerLabel.Font = font;
                originalFontSize = font.Size;
                AutoSizeForm();
                RedrawLayered();
            };
            form2.OpacityChanged += (s, value) =>
            {
                layerOpacity = value / 250.0;
                RedrawLayered();
            };
            form2.FontSizeChanged += (size) =>
            {
                originalFontSize = size;
                centerLabel.Font = new Font(centerLabel.Font.FontFamily, size, centerLabel.Font.Style);
                AutoSizeForm();
                RedrawLayered();
            };
            form2.PaddingValueChanged += SetPadding;
            form2.ColorChanged += (fore, back) =>
            {
                centerLabel.ForeColor = fore;
                this.BackColor = back;
                RedrawLayered();
            };
            form2.CountdownStyleChanged += style => ApplyStyle(style);
            form2.ImageModeChanged += SetBackgroundImageMode;
            form2.FormClosed += (s, args) =>
            {
                ApplyConfigFromRegistry(false);
            };
            form2.Show();
        }

        private void ApplyConfigFromRegistry(bool applyTime = true)
        {
            var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
            if (key != null)
            {
                object totalTime = key.GetValue("TotalTime");
                object timeUnit = key.GetValue("TimeUnit");
                object opacity = key.GetValue("Opacity");
                object foreColor = key.GetValue("ForeColor");
                object backColor = key.GetValue("BackColor");
                object fontFamily = key.GetValue("FontFamily");
                object fontSize = key.GetValue("FontSize");
                object fontStyle = key.GetValue("FontStyle");
                object fontSizeSliderVal = key.GetValue("FontSizeSlider");
                object paddingVal = key.GetValue("Padding");
                object styleVal = key.GetValue("Style");
                if (applyTime && totalTime != null && timeUnit != null)
                {
                    int value = 0;
                    int.TryParse(totalTime.ToString(), out value);
                    int unit = (int)timeUnit;
                    if (unit == 0) // 分
                        remainingSeconds = value > int.MaxValue / 60 ? int.MaxValue : value * 60;
                    else // 秒
                        remainingSeconds = value;
                    totalSeconds = remainingSeconds;
                    alarmTriggered = false;
                    preAlertTriggered = false;
                    UpdateDisplay();
                    timer1.Stop();
                    isCountingDown = false;
                }
                if (opacity != null)
                {
                    // 低于 40% 窗口几乎看不见，按 40% 下限处理
                    int op = Math.Max(100, Math.Min(250, (int)opacity));
                    layerOpacity = op / 250.0;
                }
                if (foreColor != null)
                {
                    centerLabel.ForeColor = Color.FromArgb((int)foreColor);
                }
                else
                {
                    centerLabel.ForeColor = Color.White;
                }
                if (backColor != null)
                {
                    this.BackColor = Color.FromArgb((int)backColor);
                }
                else
                {
                    this.BackColor = Color.Black;
                }
                if (fontFamily != null && fontSize != null && fontStyle != null)
                {
                    try
                    {
                        float fs = float.Parse(fontSize.ToString());
                        centerLabel.Font = new Font(fontFamily.ToString(), fs, (FontStyle)(int)fontStyle);
                        originalFontSize = fs;
                    }
                    catch { }
                }
                if (fontSizeSliderVal != null)
                {
                    int fs = (int)fontSizeSliderVal;
                    centerLabel.Font = new Font(centerLabel.Font.FontFamily, fs, centerLabel.Font.Style);
                    originalFontSize = fs;
                }
                paddingValue = paddingVal != null
                    ? Math.Max(0, Math.Min(20, (int)paddingVal))
                    : 16;
                // 显示在任务栏（供录屏/捕捉类软件在窗口列表中选择）
                object showTaskbarVal = key.GetValue("ShowInTaskbar");
                bool showInTaskbar = showTaskbarVal != null && (int)showTaskbarVal == 1;
                captureMode = showInTaskbar;
                if (this.ShowInTaskbar != showInTaskbar)
                    this.ShowInTaskbar = showInTaskbar;
                ApplyCaptureMode();
                // PPT/WPS 全屏自动计时
                object pptAuto = key.GetValue("PPTAuto");
                pptAutoEnabled = pptAuto != null && (int)pptAuto == 1;
                object smartTiming = key.GetValue("SmartPptTiming");
                smartPptTiming = smartTiming == null || (int)smartTiming == 1;
                object showSlide = key.GetValue("ShowSlideInfo");
                showSlideInfoEnabled = showSlide != null && (int)showSlide == 1;
                // 读取纯PPT页数模式（需在 pptTimer 条件前）
                object pureSlide = key.GetValue("PureSlideMode");
                pureSlideMode = pureSlide != null && (int)pureSlide == 1;
                if (pptAutoEnabled || showSlideInfoEnabled || pureSlideMode) pptTimer.Start(); else pptTimer.Stop();
                // 读取负数超时设置
                object allowNeg = key.GetValue("AllowNegative");
                allowNegative = allowNeg != null && (int)allowNeg == 1;
                // 结束前提醒
                object preAlert = key.GetValue("PreAlert");
                preAlertEnabled = preAlert != null && (int)preAlert == 1;
                object preAlertSec = key.GetValue("PreAlertSeconds");
                preAlertSeconds = preAlertSec != null ? Math.Max(1, Math.Min(3600, (int)preAlertSec)) : 60;
                // 鼠标悬浮提示
                object showToolTip = key.GetValue("ShowToolTip");
                tooltipEnabled = showToolTip == null || (int)showToolTip == 1;
                // 远控端口（与当前不同则重建监听）
                object webPortVal = key.GetValue("WebPort");
                int wantedPort = webPortVal != null ? (int)webPortVal : 9051;
                if (wantedPort < 1 || wantedPort > 65535) wantedPort = 9051;
                // 图片背景显示模式
                object bgModeVal = key.GetValue("CustomBgMode");
                backgroundImageMode = ClampImageMode(bgModeVal is int bgMode ? bgMode : (int)BackgroundImageMode.Fit);
                key.Close();
                if (wantedPort != webPort) RestartWebServer(wantedPort);
                int styleValue = styleVal != null ? (int)styleVal : 0;
                if (styleValue < 0 || styleValue >= CountdownStyles.All.Length) styleValue = 0;
                ApplyStyle((CountdownStyleKind)styleValue);
                UpdateDisplay();
                UpdateSlideToolTip();
            }
            else
            {
                centerLabel.ForeColor = Color.White;
                this.BackColor = Color.Black;
                paddingValue = 16;
                ApplyStyle(CountdownStyleKind.Default);
                UpdateSlideToolTip();
            }
        }

        private void PlayEndSound(bool force = false)
        {
            if (!force)
            {
                var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
                bool soundEnabled = key != null && key.GetValue("Sound") is int s && s == 1;
                key?.Close();
                if (!soundEnabled) return;
            }

            try
            {
                string fileName = "微波炉.mp3";
                var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
                string savedName = key?.GetValue("SoundFile") as string;
                key?.Close();
                if (!string.IsNullOrEmpty(savedName)
                    && savedName.IndexOfAny(new[] { '\\', '/', ':' }) < 0
                    && savedName.EndsWith(".mp3", StringComparison.OrdinalIgnoreCase))
                {
                    fileName = savedName;
                }
                string path = System.IO.Path.Combine(Application.StartupPath, "src", fileName);
                if (!System.IO.File.Exists(path))
                    path = System.IO.Path.Combine(Application.StartupPath, "src", "微波炉.mp3");
                if (System.IO.File.Exists(path))
                {
                    if (endSoundPlayer != null)
                    {
                        endSoundPlayer.Stop();
                        endSoundPlayer.Close();
                    }
                    endSoundPlayer = new MediaPlayer();
                    endSoundPlayer.MediaEnded += (s_, e_) => endSoundPlayer.Close();
                    endSoundPlayer.Open(new Uri(path, UriKind.Absolute));
                    endSoundPlayer.Play();
                }
            }
            catch { }
        }

        // PPT/WPS 全屏自动检测 + 页数显示
        private void PptTimer_Tick(object sender, EventArgs e)
        {
            if (this.IsDisposed) return;
            if (!pptAutoEnabled && !showSlideInfoEnabled && !pureSlideMode) return;

            FullscreenKind kind = DetectFullscreenKind(out IntPtr fullscreenHwnd);
            bool isPptFullscreen = kind != FullscreenKind.None;
            bool smartActive = pptAutoEnabled && smartPptTiming;

            // 智能计时：全屏状态要连续两次检测一致才认定切换，
            // 避免切投影、锁屏时一瞬间丢全屏被误判成退出放映
            if (smartActive && !ConfirmStableFullscreen(isPptFullscreen))
            {
                pptTimer.Interval = 500;
                return;
            }

            if (isPptFullscreen)
            {
                // 智能计时：全屏的是另一个文档时，重新开始计时
                if (smartActive && TrackSmartDocument(kind, fullscreenHwnd))
                {
                    // 手动暂停/重置后以手动操作为准
                    if (!manualOverride)
                    {
                        ResetTimeFromRegistry();
                        isCountingDown = true;
                        timer1.Start();
                    }
                }

                if (pptAutoEnabled && !manualOverride && !isCountingDown && remainingSeconds > 0)
                {
                    isCountingDown = true;
                    timer1.Start();
                }
                // 非全屏 → 全屏切换时清除页数缓存和 COM 降载状态
                if (!pptWasFullscreen)
                {
                    cachedTotalSlides = null;
                    ResetComSampleState();
                }
                if (kind == FullscreenKind.SlideShow)
                {
                    string pageInfo = null;
                    // 预览导出期间不再额外调用 COM；页数每秒最多读一次，失败后退避，避免干扰放映软件
                    bool lockTaken = false;
                    try
                    {
                        lockTaken = System.Threading.Monitor.TryEnter(previewExportLock);
                        if (lockTaken) pageInfo = ReadPageInfoThrottled(fullscreenHwnd);
                    }
                    finally
                    {
                        if (lockTaken) System.Threading.Monitor.Exit(previewExportLock);
                    }
                    if (pageInfo != null)
                    {
                        lastPageInfoTime = DateTime.UtcNow;
                        int slash = pageInfo.IndexOf('/');
                        int parsed;
                        if (slash > 0 && int.TryParse(pageInfo.Substring(0, slash), out parsed)) lastSlideIndex = parsed;
                    }
                    if (pageInfo != null && pageInfo != lastSlideInfo)
                    {
                        lastSlideInfo = pageInfo;
                        UpdateSlideToolTip();
                        UpdateDisplay();
                    }
                    else if (pageInfo == null
                        && !string.IsNullOrEmpty(lastSlideInfo)
                        && (DateTime.UtcNow - lastPageInfoTime).TotalSeconds >= 2)
                    {
                        // 两秒读不到页数就先隐藏，别让用户看到 0；读到再显示
                        ClearSlideInfo();
                        UpdateDisplay();
                    }
                }
                else if (lastSlideInfo != null)
                {
                    // 非放映类全屏：清掉上一次残留的页数
                    ClearSlideInfo();
                    UpdateDisplay();
                }
                pptWasFullscreen = true;
                pptTimer.Interval = 500; // 放映中：高频更新
            }
            else
            {
                if (pptWasFullscreen)
                {
                    pptWasFullscreen = false;
                    cachedTotalSlides = null;
                    ResetComSampleState();
                    // 退出放映即本次放映结束：重新允许下一场全屏自动计时
                    manualOverride = false;
                    // 智能计时：退出全屏可能只是误触，继续计时不重置
                    if (pptAutoEnabled && !smartActive) StopAndResetTimer();
                }
                // 智能计时：当前文档所在的程序被关掉 → 停止并重置
                if (smartActive && smartDocKey != null && smartDocProcessId != 0 && !IsProcessAlive(smartDocProcessId))
                {
                    smartDocKey = null;
                    smartDocProcessId = 0;
                    // 手动暂停/重置后以手动操作为准，不覆盖用户当前的计时进度
                    if (!manualOverride) StopAndResetTimer();
                }
                if (lastSlideInfo != null)
                {
                    ClearSlideInfo();
                    UpdateDisplay();
                }
                pptTimer.Interval = 2000; // 空闲中：低频轮询
            }
        }

        // 全屏检测结果：None=无全屏；Playing=全屏播放（触发自动计时，但读不到页数）；SlideShow=放映中且可通过 COM 读页数
        private enum FullscreenKind { None, Playing, SlideShow }

        // 可通过 PowerPoint/WPS COM 读取页数的放映进程
        private static readonly string[] SlideReadableProcs = { "powerpnt", "wpp" };
        // 其余全屏播放类（不读页数，仅触发自动计时）
        private static readonly string[] OtherPlaybackProcs = { "soffice", "focusky" };
        private static readonly string[] PdfViewerProcs = { "msedge", "chrome", "acroRd32", "foxitreader", "sumatrapdf", "nitropdf", "pdfxedit" };
        private static readonly string[] MediaPlayerProcs = { "vlc", "potplayermini", "mpc-hc", "mpc-be" };

        // 枚举所有窗口，检测各类全屏展示；fullscreenHwnd 返回命中全屏窗口的句柄
        private FullscreenKind DetectFullscreenKind(out IntPtr fullscreenHwnd)
        {
            fullscreenHwnd = IntPtr.Zero;
            // 1. 快速路径：检查前台窗口
            IntPtr fgHwnd = GetForegroundWindow();
            if (fgHwnd != IntPtr.Zero)
            {
                GetWindowThreadProcessId(fgHwnd, out uint fgPid);
                string fgProcName = null;
                try { using (var p = System.Diagnostics.Process.GetProcessById((int)fgPid)) fgProcName = p.ProcessName; } catch { }
                if (fgProcName != null && IsWindowVisible(fgHwnd) && IsWindowFullscreen(fgHwnd))
                {
                    if (MatchesAny(fgProcName, SlideReadableProcs)) { fullscreenHwnd = fgHwnd; return FullscreenKind.SlideShow; }
                    if (MatchesAny(fgProcName, OtherPlaybackProcs) || MatchesAny(fgProcName, MediaPlayerProcs)) { fullscreenHwnd = fgHwnd; return FullscreenKind.Playing; }
                    // PDF 查看器需标题确认，浏览器全屏看网页时继续走后台枚举，避免漏判其它屏幕上的放映
                    if (MatchesAny(fgProcName, PdfViewerProcs) && IsWindowTitlePdf(fgHwnd)) { fullscreenHwnd = fgHwnd; return FullscreenKind.Playing; }
                }
            }

            // 2. 后台路径：收集所有目标进程 PID
            var slidePids = new HashSet<uint>();
            var otherPids = new HashSet<uint>();
            var pdfPids = new HashSet<uint>();
            foreach (var name in SlideReadableProcs) CollectPids(name, slidePids);
            foreach (var name in OtherPlaybackProcs) CollectPids(name, otherPids);
            foreach (var name in MediaPlayerProcs) CollectPids(name, otherPids);
            foreach (var name in PdfViewerProcs) CollectPids(name, pdfPids);
            if (slidePids.Count == 0 && otherPids.Count == 0 && pdfPids.Count == 0) return FullscreenKind.None;

            // 3. 枚举窗口
            FullscreenKind found = FullscreenKind.None;
            IntPtr foundHwnd = IntPtr.Zero;
            EnumWindows((hWnd, lParam) =>
            {
                GetWindowThreadProcessId(hWnd, out uint pid);
                bool fullscreen = IsWindowCoveringMonitor(hWnd);
                if (!fullscreen || !IsWindowVisible(hWnd)) return true;

                // 找到可读页数的放映优先，继续枚举以免被其它全屏窗口（PDF/视频）抢先
                if (slidePids.Contains(pid)) { found = FullscreenKind.SlideShow; foundHwnd = hWnd; return false; }
                if (found == FullscreenKind.None)
                {
                    if (otherPids.Contains(pid)) { found = FullscreenKind.Playing; foundHwnd = hWnd; }
                    else if (pdfPids.Contains(pid) && IsWindowTitlePdf(hWnd)) { found = FullscreenKind.Playing; foundHwnd = hWnd; }
                }
                return true;
            }, IntPtr.Zero);

            fullscreenHwnd = foundHwnd;
            return found;
        }

        private static bool IsWindowFullscreen(IntPtr hWnd)
        {
            return IsWindowCoveringMonitor(hWnd);
        }

        // 用 MonitorFromWindow + GetMonitorInfo 取实时显示器矩形。
        // Screen.Bounds 是带缓存的，切换分辨率后可能仍是旧值，导致 1080p 全屏被误判
        private static bool IsWindowCoveringMonitor(IntPtr hWnd)
        {
            IntPtr monitor = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST);
            if (monitor == IntPtr.Zero) return false;
            var info = new MONITORINFO { cbSize = Marshal.SizeOf(typeof(MONITORINFO)) };
            if (!GetMonitorInfo(monitor, ref info)) return false;
            GetWindowRect(hWnd, out RECT rect);
            return rect.Left <= info.rcMonitor.Left + 5
                && rect.Top <= info.rcMonitor.Top + 5
                && rect.Right >= info.rcMonitor.Right - 5
                && rect.Bottom >= info.rcMonitor.Bottom - 5;
        }

        private static bool IsWindowTitlePdf(IntPtr hWnd)
        {
            var sb = new System.Text.StringBuilder(512);
            return GetWindowText(hWnd, sb, sb.Capacity) > 0
                && sb.ToString().IndexOf(".pdf", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool MatchesAny(string procName, string[] names)
        {
            foreach (var n in names)
                if (procName.Equals(n, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static void CollectPids(string procName, HashSet<uint> set)
        {
            try
            {
                foreach (var p in System.Diagnostics.Process.GetProcessesByName(procName))
                    set.Add((uint)p.Id);
            }
            catch { }
        }

        private void StopAndResetTimer()
        {
            timer1.Stop();
            isCountingDown = false;
            ResetTimeFromRegistry();
        }

        // 智能计时：返回 false 表示全屏状态刚变、还没确认，本次不做任何处理
        private bool ConfirmStableFullscreen(bool isFullscreen)
        {
            if (!settledFullscreen.HasValue)
            {
                settledFullscreen = isFullscreen;
                return true;
            }
            if (settledFullscreen.Value == isFullscreen)
            {
                fullscreenMismatchCount = 0;
                return true;
            }
            if (++fullscreenMismatchCount < 2)
                return false;
            settledFullscreen = isFullscreen;
            fullscreenMismatchCount = 0;
            return true;
        }

        // 设置页「生成检测日志」：连续记录约 90 秒，排查个别电脑检测不生效
        public bool StartDetectionLog()
        {
            if (detectLogTimer != null) return false;
            string path = System.IO.Path.Combine(Application.StartupPath, "检测日志.txt");
            try
            {
                detectLogWriter = new System.IO.StreamWriter(path, false, System.Text.Encoding.UTF8);
            }
            catch
            {
                detectLogWriter = null;
                return false;
            }
            detectLogTicks = 0;
            WriteDetectionHeader();
            WriteDetectionSample();
            detectLogTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            detectLogTimer.Tick += DetectLogTimer_Tick;
            detectLogTimer.Start();
            return true;
        }

        private void DetectLogTimer_Tick(object sender, EventArgs e)
        {
            WriteDetectionSample();
            if (++detectLogTicks >= 30) StopDetectionLog();
        }

        public void StopDetectionLog()
        {
            bool wasRunning = detectLogTimer != null;
            if (detectLogTimer != null)
            {
                detectLogTimer.Stop();
                detectLogTimer.Dispose();
                detectLogTimer = null;
            }
            if (detectLogWriter != null)
            {
                try
                {
                    detectLogWriter.WriteLine("=== 记录结束 " + DateTime.Now.ToString("HH:mm:ss") + " ===");
                    detectLogWriter.Dispose();
                }
                catch { }
                detectLogWriter = null;
            }
            if (wasRunning && !shuttingDown)
            {
                string path = System.IO.Path.Combine(Application.StartupPath, "检测日志.txt");
                try
                {
                    var psi = new System.Diagnostics.ProcessStartInfo("explorer.exe",
                        "/select,\"" + path + "\"") { UseShellExecute = true };
                    System.Diagnostics.Process.Start(psi);
                }
                catch
                {
                    try
                    {
                        trayIcon?.ShowBalloonTip(4000, "801倒计时",
                            "检测日志已保存到 " + path, ToolTipIcon.Info);
                    }
                    catch { }
                }
            }
            UpdateTrayMenuState();
        }

        private static string ReadVersionText()
        {
            try
            {
                string path = System.IO.Path.Combine(Application.StartupPath, "version.txt");
                if (System.IO.File.Exists(path))
                    return System.IO.File.ReadAllText(path).Trim();
            }
            catch { }
            return System.Reflection.Assembly.GetExecutingAssembly().GetName().Version.ToString();
        }

        private void WriteDetectionHeader()
        {
            try
            {
                detectLogWriter.WriteLine("=== 801倒计时 检测日志 ===");
                detectLogWriter.WriteLine("生成时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                detectLogWriter.WriteLine("程序版本：" + ReadVersionText());
                detectLogWriter.WriteLine("系统：" + Environment.OSVersion.VersionString
                    + "  " + (Environment.Is64BitOperatingSystem ? "64位系统" : "32位系统")
                    + "  进程：" + (Environment.Is64BitProcess ? "64位" : "32位")
                    + "  运行时：" + Environment.Version);
                string awarenessText = "未知";
                try
                {
                    int awareness = GetAwarenessFromDpiAwarenessContext(GetThreadDpiAwarenessContext());
                    awarenessText = awareness == 0 ? "不感知DPI" : awareness == 1 ? "系统DPI感知" : "每显示器DPI感知";
                }
                catch { }
                detectLogWriter.WriteLine("DPI感知：" + awarenessText);
                detectLogWriter.WriteLine("开关：全屏自动计时=" + (pptAutoEnabled ? 1 : 0)
                    + " 显示页数=" + (showSlideInfoEnabled ? 1 : 0)
                    + " 智能计时=" + (smartPptTiming ? 1 : 0)
                    + " 纯页数模式=" + (pureSlideMode ? 1 : 0)
                    + " 手动优先=" + (manualOverride ? 1 : 0));
                detectLogWriter.WriteLine("虚拟屏幕：" + SystemInformation.VirtualScreen);
                foreach (Screen s in Screen.AllScreens)
                {
                    string dpiText = "";
                    try
                    {
                        IntPtr mon = MonitorFromPoint(new POINT { X = s.Bounds.Left, Y = s.Bounds.Top }, 2);
                        uint dx = 0, dy = 0;
                        if (GetDpiForMonitor(mon, 0, out dx, out dy) == 0)
                            dpiText = " dpi=" + dx;
                    }
                    catch { }
                    detectLogWriter.WriteLine("屏幕：" + s.DeviceName + " bounds=" + s.Bounds
                        + " work=" + s.WorkingArea + " primary=" + s.Primary + dpiText);
                }
                detectLogWriter.WriteLine();
            }
            catch { }
        }

        private void WriteDetectionSample()
        {
            var writer = detectLogWriter;
            if (writer == null) return;
            try
            {
                writer.WriteLine("--- " + DateTime.Now.ToString("HH:mm:ss.fff") + " ---");
                writer.WriteLine("状态：运行中=" + isCountingDown + " 手动优先=" + manualOverride
                    + " 剩余=" + remainingSeconds + " 页数=" + (lastSlideInfo ?? "-"));
                IntPtr fg = GetForegroundWindow();
                if (fg != IntPtr.Zero)
                    writer.WriteLine("前台：" + DescribeWindow(fg));
                foreach (string procName in new[] { "powerpnt", "wpp", "wps", "soffice" })
                    WriteProcessWindows(writer, procName);
                FullscreenKind kind = DetectFullscreenKind(out IntPtr fullscreenHwnd);
                writer.WriteLine("检测结果：" + kind
                    + (fullscreenHwnd != IntPtr.Zero ? " hwnd=0x" + fullscreenHwnd.ToString("X") : ""));
                if (ProcessExists("powerpnt"))
                    writer.WriteLine("PowerPoint COM：" + ProbePowerPointCom());
                if (ProcessExists("wpp") || ProcessExists("wps"))
                    writer.WriteLine("WPS COM：" + ProbeWpsCom());
                writer.Flush();
            }
            catch { }
        }

        private static string DescribeWindow(IntPtr hwnd)
        {
            GetWindowThreadProcessId(hwnd, out uint pid);
            string procName = "";
            try
            {
                using (var p = System.Diagnostics.Process.GetProcessById((int)pid))
                    procName = p.ProcessName;
            }
            catch { }
            var cls = new System.Text.StringBuilder(256);
            GetClassName(hwnd, cls, cls.Capacity);
            var title = new System.Text.StringBuilder(512);
            GetWindowText(hwnd, title, title.Capacity);
            GetWindowRect(hwnd, out RECT rect);
            string monitorText = "显示器=?";
            IntPtr monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
            if (monitor != IntPtr.Zero)
            {
                var info = new MONITORINFO { cbSize = Marshal.SizeOf(typeof(MONITORINFO)) };
                if (GetMonitorInfo(monitor, ref info))
                    monitorText = "显示器=(" + info.rcMonitor.Left + "," + info.rcMonitor.Top
                        + "," + info.rcMonitor.Right + "," + info.rcMonitor.Bottom + ")";
            }
            return "hwnd=0x" + hwnd.ToString("X")
                + " pid=" + pid
                + " 进程=" + procName
                + " 类名=" + cls
                + " 标题=\"" + title + "\""
                + " 可见=" + IsWindowVisible(hwnd)
                + " rect=(" + rect.Left + "," + rect.Top + "," + rect.Right + "," + rect.Bottom + ")"
                + " " + monitorText
                + " 判全屏=" + IsWindowFullscreen(hwnd);
        }

        private void WriteProcessWindows(System.IO.TextWriter writer, string procName)
        {
            System.Diagnostics.Process[] procs;
            try { procs = System.Diagnostics.Process.GetProcessesByName(procName); }
            catch { return; }
            foreach (var p in procs)
            {
                int pid = p.Id;
                string title = "";
                try { title = p.MainWindowTitle; } catch { }
                p.Dispose();
                writer.WriteLine("进程 " + procName + " pid=" + pid + " 主窗口标题=\"" + title + "\"");
                EnumWindows((h, lParam) =>
                {
                    GetWindowThreadProcessId(h, out uint windowPid);
                    if (windowPid == (uint)pid)
                        writer.WriteLine("  " + DescribeWindow(h));
                    return true;
                }, IntPtr.Zero);
            }
        }

        private static bool ProcessExists(string name)
        {
            try { return System.Diagnostics.Process.GetProcessesByName(name).Length > 0; }
            catch { return false; }
        }

        private static string DescribeComError(Exception ex)
        {
            return ex.GetType().Name + " 0x" + ex.HResult.ToString("X8") + " " + ex.Message;
        }

        private static string ProbePowerPointCom()
        {
            object app = null;
            try { app = Marshal.GetActiveObject("PowerPoint.Application"); }
            catch (Exception ex) { return "连接失败 " + DescribeComError(ex); }
            try
            {
                dynamic d = app;
                int count = (int)d.SlideShowWindows.Count;
                string detail = "";
                if (count > 0)
                {
                    object win = d.SlideShowWindows[1];
                    try
                    {
                        try { detail += " 文档=" + (string)((dynamic)win).Presentation.FullName; }
                        catch (Exception ex) { detail += " 取文档失败=" + DescribeComError(ex); }
                        try { detail += " 放映窗口=0x" + ((IntPtr)((dynamic)win).HWND).ToString("X"); }
                        catch { }
                        // 取页数各步骤单独记录，便于定位是哪一步失败
                        object view = null, slide = null, presentation = null;
                        try
                        {
                            try
                            {
                                view = ((dynamic)win).View;
                                detail += " View=OK";
                            }
                            catch (Exception ex) { detail += " 取View失败=" + DescribeComError(ex); }
                            if (view != null)
                            {
                                try { detail += " 当前页=" + (int)((dynamic)view).CurrentShowPosition; }
                                catch (Exception ex) { detail += " 取当前页失败=" + DescribeComError(ex); }
                                try
                                {
                                    slide = ((dynamic)view).Slide;
                                    detail += " Slide.SlideIndex=" + (int)((dynamic)slide).SlideIndex;
                                }
                                catch (Exception ex) { detail += " 取Slide失败=" + DescribeComError(ex); }
                            }
                            try
                            {
                                presentation = ((dynamic)win).Presentation;
                                detail += " 总页数=" + (int)((dynamic)presentation).Slides.Count;
                            }
                            catch (Exception ex) { detail += " 取总页数失败=" + DescribeComError(ex); }
                        }
                        finally
                        {
                            ReleaseComObject(slide);
                            ReleaseComObject(presentation);
                            ReleaseComObject(view);
                        }
                    }
                    finally { ReleaseComObject(win); }
                }
                return "连接成功 SlideShowWindows.Count=" + count + detail;
            }
            catch (Exception ex) { return "读取失败 " + DescribeComError(ex); }
            finally { ReleaseComObject(app); }
        }

        private static string ProbeWpsCom()
        {
            foreach (string progId in new[] { "KWPP.Application", "WPP.Application" })
            {
                object app = null;
                try { app = Marshal.GetActiveObject(progId); }
                catch { continue; }
                try
                {
                    dynamic d = app;
                    int count = (int)d.SlideShowWindows.Count;
                    return progId + " 连接成功 SlideShowWindows.Count=" + count;
                }
                catch (Exception ex) { return progId + " 读取失败 " + DescribeComError(ex); }
                finally { ReleaseComObject(app); }
            }
            return "连接失败";
        }

        // 智能计时：识别当前全屏的文档；返回 true 表示换成了另一个文档，需要重置计时
        private bool TrackSmartDocument(FullscreenKind kind, IntPtr hwnd)
        {
            int pid = 0;
            if (hwnd != IntPtr.Zero)
            {
                GetWindowThreadProcessId(hwnd, out uint windowPid);
                pid = (int)windowPid;
            }

            string key = null;
            // 放映类每次都读文档全名：同一进程里换文档时进程号不变，只能靠文档名区分
            bool needName = kind == FullscreenKind.SlideShow;
            if (needName)
            {
                string name = TryGetSlideShowPresentationName();
                if (!string.IsNullOrEmpty(name))
                    key = "ppt:" + name.ToLowerInvariant();
            }
            if (key == null && pid != 0) key = "pid:" + pid;
            if (key == null) return false;

            bool newDocument = false;
            if (smartDocKey == null)
            {
                smartDocKey = key;
            }
            else if (!string.Equals(smartDocKey, key, StringComparison.OrdinalIgnoreCase))
            {
                bool oldIsPid = smartDocKey.StartsWith("pid:", StringComparison.Ordinal);
                bool newIsPid = key.StartsWith("pid:", StringComparison.Ordinal);
                // 任一方只有进程信息时按进程比较，都是文档名时按全名比较
                newDocument = (oldIsPid || newIsPid)
                    ? pid != 0 && smartDocProcessId != 0 && pid != smartDocProcessId
                    : true;
                smartDocKey = key;
            }
            if (pid != 0) smartDocProcessId = pid;
            return newDocument;
        }

        private static bool IsProcessAlive(int pid)
        {
            try
            {
                using (var p = System.Diagnostics.Process.GetProcessById(pid))
                    return !p.HasExited;
            }
            catch { return false; }
        }

        private string TryGetSlideShowPresentationName()
        {
            DateTime now = DateTime.UtcNow;
            if (now < nameBackoffUntil) return cachedPresentationName;
            if ((now - lastNameSampleTime).TotalMilliseconds < 1000) return cachedPresentationName;

            // 与预览导出/页数读取串行，避免同时向放映软件发起 COM 调用
            if (!System.Threading.Monitor.TryEnter(previewExportLock)) return cachedPresentationName;
            try
            {
                lastNameSampleTime = now;
                // 强类型 PIA 在某台机器上每次都失败，失败一次后直接走动态通道
                string name = pptStrongUnreliable ? null : TryGetPptPresentationFullName();
                if (string.IsNullOrEmpty(name))
                {
                    name = TryGetPptPresentationFullNameDynamic();
                    if (!string.IsNullOrEmpty(name)) pptStrongUnreliable = true;
                }
                if (string.IsNullOrEmpty(name)) name = TryGetWpsPresentationFullName("KWPP.Application");
                if (string.IsNullOrEmpty(name)) name = TryGetWpsPresentationFullName("WPP.Application");
                if (string.IsNullOrEmpty(name))
                {
                    nameFailCount++;
                    if (nameFailCount >= 3) nameBackoffUntil = DateTime.UtcNow.AddSeconds(3);
                    return cachedPresentationName;
                }
                nameFailCount = 0;
                cachedPresentationName = name;
                return name;
            }
            finally
            {
                System.Threading.Monitor.Exit(previewExportLock);
            }
        }

        private string TryGetPptPresentationFullName()
        {
            Ppt.Application pptApp = null;
            Ppt.SlideShowWindows ssWindows = null;
            Ppt.SlideShowWindow ssWindow = null;
            Ppt.Presentation presentation = null;
            try
            {
                pptApp = Marshal.GetActiveObject("PowerPoint.Application") as Ppt.Application;
                if (pptApp == null) return null;
                ssWindows = pptApp.SlideShowWindows;
                if (ssWindows == null || ssWindows.Count < 1) return null;
                ssWindow = ssWindows[1];
                presentation = ssWindow.Presentation;
                return presentation?.FullName;
            }
            catch { return null; }
            finally
            {
                if (presentation != null) Marshal.ReleaseComObject(presentation);
                if (ssWindow != null) Marshal.ReleaseComObject(ssWindow);
                if (ssWindows != null) Marshal.ReleaseComObject(ssWindows);
                if (pptApp != null) Marshal.ReleaseComObject(pptApp);
            }
        }

        private string TryGetPptPresentationFullNameDynamic()
        {
            object app = null, ssWindows = null, ssWindow = null, presentation = null;
            try
            {
                try { app = Marshal.GetActiveObject("PowerPoint.Application"); }
                catch { }
                if (app == null) return null;
                ssWindows = ((dynamic)app).SlideShowWindows;
                if (ssWindows == null || (int)((dynamic)ssWindows).Count < 1) return null;
                ssWindow = ((dynamic)ssWindows)[1];
                presentation = ((dynamic)ssWindow).Presentation;
                return (string)((dynamic)presentation).FullName;
            }
            catch { return null; }
            finally
            {
                ReleaseComObject(presentation);
                ReleaseComObject(ssWindow);
                ReleaseComObject(ssWindows);
                ReleaseComObject(app);
            }
        }

        private string TryGetWpsPresentationFullName(string progId)
        {
            object app = null, ssWindows = null, ssWindow = null, presentation = null;
            try
            {
                try { app = Marshal.GetActiveObject(progId); }
                catch { }
                if (app == null) return null;
                ssWindows = ((dynamic)app).SlideShowWindows;
                if (ssWindows == null || (int)((dynamic)ssWindows).Count < 1) return null;
                ssWindow = ((dynamic)ssWindows)[1];
                presentation = ((dynamic)ssWindow).Presentation;
                return (string)((dynamic)presentation).FullName;
            }
            catch { return null; }
            finally
            {
                ReleaseComObject(presentation);
                ReleaseComObject(ssWindow);
                ReleaseComObject(ssWindows);
                ReleaseComObject(app);
            }
        }

        // 进入/退出放映时清掉 COM 降载状态
        private void ResetComSampleState()
        {
            lastPageSampleTime = DateTime.MinValue;
            lastNameSampleTime = DateTime.MinValue;
            pageBackoffUntil = DateTime.MinValue;
            pageFailCount = 0;
            lastPageInfoTime = DateTime.MinValue;
            nameBackoffUntil = DateTime.MinValue;
            nameFailCount = 0;
            cachedPresentationName = null;
            pptStrongUnreliable = false;
        }

        // 页数每秒最多采样一次；连续失败后暂停 3 秒再试，不反复打扰放映软件
        private string ReadPageInfoThrottled(IntPtr fullscreenHwnd)
        {
            DateTime now = DateTime.UtcNow;
            if (now < pageBackoffUntil) return null;
            if ((now - lastPageSampleTime).TotalMilliseconds < 1000) return null;
            lastPageSampleTime = now;
            string info = GetSlidePageInfo(fullscreenHwnd);
            // 放映软件忙（RPC_E_CALL_REJECTED）时等一小会儿再试一次，别把这一秒白白浪费
            if (info == null && comCallRejected)
            {
                System.Threading.Thread.Sleep(120);
                comCallRejected = false;
                info = GetSlidePageInfo(fullscreenHwnd);
            }
            if (info == null)
            {
                pageFailCount++;
                if (pageFailCount >= 3) pageBackoffUntil = DateTime.UtcNow.AddSeconds(3);
            }
            else
            {
                pageFailCount = 0;
            }
            return info;
        }

        // 通过 COM 获取幻灯片当前页/总页数（缓存总页数）
        // 多条通道依次兜底：强类型 PIA → 动态 COM → 按全屏窗口句柄直取 → 枚举 ROT 全部实例
        private string GetSlidePageInfo(IntPtr fullscreenHwnd)
        {
            comCallRejected = false;
            string procName = GetWindowProcessName(fullscreenHwnd);
            // 按放映软件选通道顺序，避免每次先抛一串必然失败的异常
            return procName == "wpp"
                ? GetWpsSlideInfoRobust(fullscreenHwnd)
                : GetPptSlideInfoRobust(fullscreenHwnd);
        }

        private string GetPptSlideInfoRobust(IntPtr fullscreenHwnd)
        {
            // 1. 强类型 PIA 常规通道（绝大多数机器一次就成）
            string r = pptStrongUnreliable ? null : TryGetPptSlideInfoStrong();
            if (r != null) return r;

            // 2. 动态 COM 常规通道（部分 Office 安装上强类型 PIA 会抛异常，动态调用却正常）
            r = TryGetPptSlideInfoDynamic();
            if (r != null) { pptStrongUnreliable = true; return r; }

            // 3. 按全屏窗口句柄直取原生自动化对象（绕开 ROT，多开 PowerPoint 时最准）
            r = TryGetSlideInfoByAccessible(fullscreenHwnd);
            if (r != null) { pptStrongUnreliable = true; return r; }

            // 4. 枚举 ROT 里的全部 PowerPoint 实例，挑正在放映的那一个
            r = TryGetPptSlideInfoFromRot(fullscreenHwnd);
            if (r != null) { pptStrongUnreliable = true; return r; }
            return null;
        }

        private string GetWpsSlideInfoRobust(IntPtr fullscreenHwnd)
        {
            // WPS 演示：KWPP.Application（旧版本注册名为 WPP.Application）
            string r = TryGetWpsSlideInfo("KWPP.Application");
            if (r != null) return r;
            r = TryGetWpsSlideInfo("WPP.Application");
            if (r != null) return r;
            return TryGetWpsSlideInfoFromRot(fullscreenHwnd);
        }

        private static string GetWindowProcessName(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return null;
            try
            {
                GetWindowThreadProcessId(hwnd, out uint pid);
                using (var p = Process.GetProcessById((int)pid)) return p.ProcessName;
            }
            catch { return null; }
        }

        // 从放映窗口对象（SlideShowWindow）读当前页/总页数；Transition/黑屏期间 View.Slide 可能为 null，用 CurrentShowPosition 兜底
        private string ReadPageFromSlideShowWindow(object ssWindow)
        {
            object view = null, slide = null, presentation = null;
            try
            {
                view = ((dynamic)ssWindow).View;
                int current = 0;
                try { current = (int)((dynamic)view).CurrentShowPosition; } catch { }
                if (current <= 0)
                {
                    try
                    {
                        slide = ((dynamic)view).Slide;
                        current = (int)((dynamic)slide).SlideIndex;
                    }
                    catch { }
                }
                if (current <= 0) return null;
                if (cachedTotalSlides == null)
                {
                    try
                    {
                        presentation = ((dynamic)ssWindow).Presentation;
                        cachedTotalSlides = (int)((dynamic)presentation).Slides.Count;
                    }
                    catch { }
                }
                return cachedTotalSlides != null ? $"{current}/{cachedTotalSlides}" : $"{current}";
            }
            catch (Exception ex)
            {
                if (IsRetryableComError(ex)) comCallRejected = true;
                return null;
            }
            finally
            {
                ReleaseComObject(slide);
                ReleaseComObject(presentation);
                ReleaseComObject(view);
            }
        }

        // 用 UI 自动化的原生对象接口直接从窗口句柄取放映对象（不经 ROT）
        private string TryGetSlideInfoByAccessible(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return null;
            object native = null;
            try
            {
                Guid iid = IID_IDispatch;
                if (AccessibleObjectFromWindow(hwnd, OBJID_NATIVEOM, ref iid, out native) != 0 || native == null) return null;
                return ReadPageFromSlideShowWindow(native);
            }
            catch (Exception ex)
            {
                if (IsRetryableComError(ex)) comCallRejected = true;
                return null;
            }
            finally
            {
                ReleaseComObject(native);
            }
        }

        private string TryGetPptSlideInfoFromRot(IntPtr fullscreenHwnd)
        {
            List<object> apps = GetRunningComObjects("powerpoint.application");
            try
            {
                foreach (var app in apps)
                {
                    string info = ReadPageFromAppWindows(app, fullscreenHwnd);
                    if (info != null) return info;
                }
            }
            finally
            {
                foreach (var app in apps) ReleaseComObject(app);
            }
            return null;
        }

        private string TryGetWpsSlideInfoFromRot(IntPtr fullscreenHwnd)
        {
            List<object> apps = GetRunningComObjects("wpp.application");
            apps.AddRange(GetRunningComObjects("kwpp.application"));
            try
            {
                foreach (var app in apps)
                {
                    string info = ReadPageFromAppWindows(app, fullscreenHwnd);
                    if (info != null) return info;
                }
            }
            finally
            {
                foreach (var app in apps) ReleaseComObject(app);
            }
            return null;
        }

        // 在一个放映软件实例的所有放映窗口里找正在全屏的那个
        private string ReadPageFromAppWindows(object app, IntPtr fullscreenHwnd)
        {
            object ssWindows = null;
            try
            {
                ssWindows = ((dynamic)app).SlideShowWindows;
                int count = (int)((dynamic)ssWindows).Count;
                for (int i = 1; i <= count; i++)
                {
                    object ssWindow = null;
                    try
                    {
                        ssWindow = ((dynamic)ssWindows)[i];
                        if (fullscreenHwnd != IntPtr.Zero)
                        {
                            int hwnd = 0;
                            try { hwnd = (int)((dynamic)ssWindow).HWND; } catch { }
                            // 拿得到句柄就只认正在全屏的那个放映窗口
                            if (hwnd != 0 && new IntPtr(hwnd) != fullscreenHwnd) continue;
                        }
                        string info = ReadPageFromSlideShowWindow(ssWindow);
                        if (info != null) return info;
                    }
                    catch (Exception ex)
                    {
                        if (IsRetryableComError(ex)) comCallRejected = true;
                    }
                    finally
                    {
                        ReleaseComObject(ssWindow);
                    }
                }
            }
            catch (Exception ex)
            {
                if (IsRetryableComError(ex)) comCallRejected = true;
            }
            finally
            {
                ReleaseComObject(ssWindows);
            }
            return null;
        }

        // 枚举运行对象表中名字包含指定片段的所有 COM 实例（GetActiveObject 只返回第一个，多开时会认错实例）
        private static List<object> GetRunningComObjects(string monikerNamePart)
        {
            var list = new List<object>();
            ComTypes.IRunningObjectTable rot = null;
            ComTypes.IEnumMoniker enumMoniker = null;
            ComTypes.IBindCtx bindCtx = null;
            try
            {
                GetRunningObjectTable(0, out rot);
                CreateBindCtx(0, out bindCtx);
                rot.EnumRunning(out enumMoniker);
                var monikers = new ComTypes.IMoniker[1];
                while (enumMoniker.Next(1, monikers, IntPtr.Zero) == 0)
                {
                    var moniker = monikers[0];
                    try
                    {
                        string displayName = null;
                        try { moniker.GetDisplayName(bindCtx, null, out displayName); } catch { }
                        if (displayName == null || displayName.IndexOf(monikerNamePart, StringComparison.OrdinalIgnoreCase) < 0) continue;
                        object obj = null;
                        try { rot.GetObject(moniker, out obj); } catch { }
                        if (obj != null) list.Add(obj);
                    }
                    finally
                    {
                        ReleaseComObject(moniker);
                    }
                }
            }
            catch { }
            finally
            {
                ReleaseComObject(enumMoniker);
                ReleaseComObject(bindCtx);
                ReleaseComObject(rot);
            }
            return list;
        }

        // RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER：放映软件忙，稍后重试即可
        private static bool IsRetryableComError(Exception ex)
        {
            var ce = ex as COMException;
            return ce != null
                && (ce.HResult == unchecked((int)0x80010001) || ce.HResult == unchecked((int)0x8001010A));
        }

        private void UpdateSlideToolTip()
        {
            if (!tooltipEnabled)
            {
                slideToolTip.SetToolTip(this, null);
                return;
            }
            var sb = new System.Text.StringBuilder();
            sb.Append("状态：").Append(isCountingDown ? "运行中" : "已暂停");
            sb.Append("\n剩余：").Append(FormatTime(remainingSeconds))
              .Append(" / 总时长：").Append(FormatTime(totalSeconds));
            if (totalSeconds > 0)
            {
                int percent = (int)Math.Round(Math.Max(0, remainingSeconds) * 100.0 / totalSeconds);
                sb.Append("（").Append(percent).Append("%）");
            }
            if (!string.IsNullOrEmpty(lastSlideInfo))
            {
                sb.Append("\n\n页数：").Append(lastSlideInfo);
                string[] parts = lastSlideInfo.Split('/');
                if (parts.Length == 2
                    && int.TryParse(parts[0], out int current)
                    && int.TryParse(parts[1], out int total)
                    && total > 0)
                {
                    sb.Append("（").Append(Math.Round(current * 100.0 / total)).Append("%）");
                }
            }
            slideToolTip.SetToolTip(this, sb.ToString());
        }

        private void ClearSlideInfo()
        {
            lastSlideInfo = null;
            lastSlideIndex = 0;
            lastPageInfoTime = DateTime.MinValue;
            UpdateSlideToolTip();
        }

        // 强类型 Microsoft.Office.Interop.PowerPoint
        private string TryGetPptSlideInfoStrong()
        {
            Ppt.Application pptApp = null;
            Ppt.SlideShowWindows ssWindows = null;
            Ppt.SlideShowWindow ssWindow = null;
            Ppt.SlideShowView view = null;
            Ppt.Slide slide = null;
            Ppt.Presentation presentation = null;
            try
            {
                pptApp = Marshal.GetActiveObject("PowerPoint.Application") as Ppt.Application;
                if (pptApp == null) return null;
                ssWindows = pptApp.SlideShowWindows;
                if (ssWindows == null || ssWindows.Count < 1) return null;

                ssWindow = ssWindows[1];
                view = ssWindow.View;
                // 切换动画/黑屏期间 View.Slide 可能为 null，先用 CurrentShowPosition
                int current = 0;
                try { current = view.CurrentShowPosition; } catch { }
                if (current <= 0)
                {
                    slide = view.Slide;
                    if (slide == null) return null;
                    current = slide.SlideIndex;
                }
                if (current <= 0) return null;

                if (cachedTotalSlides == null)
                {
                    presentation = ssWindow.Presentation;
                    cachedTotalSlides = presentation.Slides.Count;
                }
                return $"{current}/{cachedTotalSlides}";
            }
            catch (Exception ex)
            {
                if (IsRetryableComError(ex)) comCallRejected = true;
                return null;
            }
            finally
            {
                if (presentation != null) Marshal.ReleaseComObject(presentation);
                if (slide != null) Marshal.ReleaseComObject(slide);
                if (view != null) Marshal.ReleaseComObject(view);
                if (ssWindow != null) Marshal.ReleaseComObject(ssWindow);
                if (ssWindows != null) Marshal.ReleaseComObject(ssWindows);
                if (pptApp != null) Marshal.ReleaseComObject(pptApp);
            }
        }

        // Microsoft PowerPoint 动态 COM 兜底：部分 Office 安装上强类型 PIA 取页会抛异常，
        // 动态调用同一套接口却能成功（检测日志里已验证）
        private string TryGetPptSlideInfoDynamic()
        {
            object app = null;
            object ssWindows = null;
            object ssWindow = null;
            object view = null;
            object slide = null;
            object presentation = null;
            try
            {
                try { app = Marshal.GetActiveObject("PowerPoint.Application"); }
                catch { }
                if (app == null) return null;

                ssWindows = ((dynamic)app).SlideShowWindows;
                if (ssWindows == null || (int)((dynamic)ssWindows).Count < 1) return null;

                ssWindow = ((dynamic)ssWindows)[1];
                view = ((dynamic)ssWindow).View;

                int current = 0;
                try { current = (int)((dynamic)view).CurrentShowPosition; }
                catch { }
                if (current <= 0)
                {
                    try
                    {
                        slide = ((dynamic)view).Slide;
                        current = (int)((dynamic)slide).SlideIndex;
                    }
                    catch { }
                }
                if (current <= 0) return null;

                if (cachedTotalSlides == null)
                {
                    presentation = ((dynamic)ssWindow).Presentation;
                    cachedTotalSlides = (int)((dynamic)presentation).Slides.Count;
                }
                return $"{current}/{cachedTotalSlides}";
            }
            catch (Exception ex)
            {
                if (IsRetryableComError(ex)) comCallRejected = true;
                return null;
            }
            finally
            {
                ReleaseComObject(slide);
                ReleaseComObject(presentation);
                ReleaseComObject(view);
                ReleaseComObject(ssWindow);
                ReleaseComObject(ssWindows);
                ReleaseComObject(app);
            }
        }

        // WPS 演示（动态调用，WPS 没有官方 PIA）
        private string TryGetWpsSlideInfo(string progId)
        {
            object app = null;
            object ssWindows = null;
            object ssWindow = null;
            object view = null;
            object slide = null;
            object presentation = null;
            try
            {
                // 只连接已运行的放映实例；此处不能再新建实例，否则每次取页数失败都会拉起一个后台 WPS 进程
                try { app = Marshal.GetActiveObject(progId); }
                catch { }
                if (app == null) return null;

                ssWindows = ((dynamic)app).SlideShowWindows;
                if (ssWindows == null || (int)((dynamic)ssWindows).Count < 1) return null;

                ssWindow = ((dynamic)ssWindows)[1];
                view = ((dynamic)ssWindow).View;
                int current = 0;
                try { current = (int)((dynamic)view).CurrentShowPosition; } catch { }
                if (current <= 0)
                {
                    try
                    {
                        slide = ((dynamic)view).Slide;
                        current = (int)((dynamic)slide).SlideIndex;
                    }
                    catch { }
                }
                if (current <= 0) return null;
                if (cachedTotalSlides == null)
                {
                    presentation = ((dynamic)ssWindow).Presentation;
                    cachedTotalSlides = (int)((dynamic)presentation).Slides.Count;
                }
                return $"{current}/{cachedTotalSlides}";
            }
            catch (Exception ex)
            {
                if (IsRetryableComError(ex)) comCallRejected = true;
                return null;
            }
            finally
            {
                ReleaseComObject(slide);
                ReleaseComObject(view);
                ReleaseComObject(presentation);
                ReleaseComObject(ssWindow);
                ReleaseComObject(ssWindows);
                ReleaseComObject(app);
            }
        }

        private static void ReleaseComObject(object o)
        {
            if (o == null) return;
            try { Marshal.ReleaseComObject(o); } catch { }
        }

        // 合并显示倒计时和幻灯片页数
        private void UpdateDisplay()
        {
            AdjustHeightForSlideInfo();
            if (pureSlideMode)
            {
                string info = !string.IsNullOrEmpty(lastSlideInfo) ? lastSlideInfo : "--";
                centerLabel.Text = "P" + info;
                lastDisplayText = centerLabel.Text;
                AutoSizeForm();
                RedrawLayered();
                return;
            }
            string text = FormatTime(remainingSeconds);
            bool showSlide = showSlideInfoEnabled && !string.IsNullOrEmpty(lastSlideInfo);
            if (showSlide)
                text += "\nP" + lastSlideInfo;
            centerLabel.Text = text;
            lastDisplayText = text;
            AutoSizeForm();
            RedrawLayered();
        }

        // 显示页数时缩小字号，页数隐藏后恢复
        private void AdjustHeightForSlideInfo()
        {
            bool showSlide = showSlideInfoEnabled && !string.IsNullOrEmpty(lastSlideInfo);
            if (showSlide && !slideHeightAdjusted)
            {
                centerLabel.Font = new Font(centerLabel.Font.FontFamily, originalFontSize - 2, centerLabel.Font.Style);
                slideHeightAdjusted = true;
            }
            else if (!showSlide && slideHeightAdjusted)
            {
                centerLabel.Font = new Font(centerLabel.Font.FontFamily, originalFontSize, centerLabel.Font.Style);
                slideHeightAdjusted = false;
            }
        }

        private void AutoSizeForm()
        {
            Padding pad = EffectivePadding();
            int newW, newH;
            using (var ink = RenderTextInk(GetMeasureText(centerLabel.Text)))
            {
                newW = Math.Max(1, ink.Width) + pad.Horizontal;
                newH = Math.Max(1, ink.Height) + pad.Vertical;
            }

            if (this.ClientSize.Width != newW || this.ClientSize.Height != newH)
            {
                this.ClientSize = new Size(newW, newH);
            }
            ApplyCaptureRegion();
        }

        private Font measureFontCache;
        private char widestDigitCache = '8';

        // 量尺寸时把每位数字换成该字体里最宽的字形：1 与 3 的字宽差异
        // 不再让窗口缩放，只有字符数变化（如出现负号、多一行）才改布局
        private string GetMeasureText(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            char widest = GetWidestDigit(centerLabel.Font);
            var chars = new char[text.Length];
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                chars[i] = c >= '0' && c <= '9' ? widest : c;
            }
            return new string(chars);
        }

        private char GetWidestDigit(Font font)
        {
            if (ReferenceEquals(measureFontCache, font)) return widestDigitCache;
            int side = Math.Max(16, (int)Math.Ceiling(font.GetHeight()) + 8);
            int bestW = -1;
            char best = '8';
            for (char c = '0'; c <= '9'; c++)
            {
                using (var bmp = new Bitmap(side, side, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        using (var brush = new SolidBrush(Color.White))
                            g.DrawString(c.ToString(), font, brush, 0f, 0f);
                    }
                    Rectangle ink = FindInkBounds(bmp);
                    if (!ink.IsEmpty && ink.Width > bestW)
                    {
                        bestW = ink.Width;
                        best = c;
                    }
                }
            }
            measureFontCache = font;
            widestDigitCache = best;
            return best;
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            RedrawLayered();
        }

        // 上下左右统一的内边距，0 表示文字贴合边缘
        private Padding EffectivePadding()
        {
            return new Padding(Math.Max(0, Math.Min(20, paddingValue)));
        }

        public void SetPadding(int value)
        {
            paddingValue = Math.Max(0, Math.Min(20, value));
            centerLabel.Padding = EffectivePadding();
            AutoSizeForm();
            RedrawLayered();
        }

        private static BackgroundImageMode ClampImageMode(int value)
        {
            if (value < 0 || value >= CountdownStyles.ImageModes.Length) return BackgroundImageMode.Fit;
            return (BackgroundImageMode)value;
        }

        public void SetBackgroundImageMode(BackgroundImageMode mode)
        {
            backgroundImageMode = mode;
            if (styleKind == CountdownStyleKind.CustomImage) RedrawLayered();
        }

        public void ApplyStyle(CountdownStyleKind kind)
        {
            styleKind = kind;
            if (kind == CountdownStyleKind.CustomImage) LoadCustomBackground();
            else ClearCustomBackground(); // 非图片样式不再占用图片资源
            centerLabel.Padding = EffectivePadding();
            AutoSizeForm();
            RedrawLayered();
        }

        // 自定义背景图：读取注册表路径，按原始像素平铺；GIF 逐帧播放
        private void LoadCustomBackground()
        {
            string path = null;
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1"))
                    path = key?.GetValue("CustomBgPath") as string;
            }
            catch { }

            if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path))
            {
                ClearCustomBackground();
                return;
            }
            if (customBackgroundImage != null && string.Equals(path, customBackgroundPath, StringComparison.OrdinalIgnoreCase))
                return;

            ClearCustomBackground();
            Image image;
            System.IO.MemoryStream stream;
            string error;
            if (!BackgroundImageLoader.TryLoad(path, out image, out stream, out error))
                return;
            customBackgroundImage = image;
            customBackgroundStream = stream;
            customBackgroundPath = path;
            StartBackgroundAnimation();
        }

        private void ClearCustomBackground()
        {
            if (backgroundTimer != null) backgroundTimer.Stop();
            backgroundFrameDelays = null;
            backgroundFrameIndex = 0;
            Image old = customBackgroundImage;
            customBackgroundImage = null;
            customBackgroundPath = null;
            old?.Dispose();
            customBackgroundStream?.Dispose();
            customBackgroundStream = null;
        }

        private void StartBackgroundAnimation()
        {
            int frames = 1;
            try { frames = customBackgroundImage.GetFrameCount(System.Drawing.Imaging.FrameDimension.Time); }
            catch { }
            if (frames <= 1) return;

            backgroundFrameDelays = new int[frames];
            try
            {
                var property = customBackgroundImage.GetPropertyItem(0x5100); // FrameDelay，单位 1/100 秒
                int count = property.Value.Length / 4;
                for (int i = 0; i < frames; i++)
                {
                    int delay = i < count ? BitConverter.ToInt32(property.Value, i * 4) : 10;
                    backgroundFrameDelays[i] = Math.Max(20, delay * 10);
                }
            }
            catch
            {
                for (int i = 0; i < frames; i++) backgroundFrameDelays[i] = 100;
            }

            backgroundFrameIndex = 0;
            SelectBackgroundFrame();
            backgroundTimer.Interval = backgroundFrameDelays[0];
            backgroundTimer.Start();
        }

        private void SelectBackgroundFrame()
        {
            try
            {
                customBackgroundImage?.SelectActiveFrame(System.Drawing.Imaging.FrameDimension.Time, backgroundFrameIndex);
            }
            catch { }
        }

        private void BackgroundTimer_Tick(object sender, EventArgs e)
        {
            if (customBackgroundImage == null || backgroundFrameDelays == null || backgroundFrameDelays.Length == 0)
            {
                backgroundTimer.Stop();
                return;
            }
            // 窗口隐藏或切换了样式就别空转
            if (!Visible || styleKind != CountdownStyleKind.CustomImage) return;

            backgroundFrameIndex = (backgroundFrameIndex + 1) % backgroundFrameDelays.Length;
            SelectBackgroundFrame();
            backgroundTimer.Interval = backgroundFrameDelays[backgroundFrameIndex];
            RedrawLayered();
        }

        // 分层窗口走 UpdateLayeredWindow，窗口 DC 里没有绘制内容，
        // 录屏/捕捉软件用 BitBlt 只能抓到全黑。开启「显示在任务栏」时
        // 退回普通窗口的 WM_PAINT 绘制，窗口 DC 才有真实像素可抓
        private void ApplyCaptureMode()
        {
            if (!IsHandleCreated) return;
            int exStyle = GetWindowLong(Handle, GWL_EXSTYLE);
            if (captureMode)
            {
                if ((exStyle & WS_EX_LAYERED) != 0)
                    SetWindowLong(Handle, GWL_EXSTYLE, exStyle & ~WS_EX_LAYERED);
                ApplyCaptureRegion();
                Invalidate();
            }
            else
            {
                if (this.Region != null)
                {
                    Region old = this.Region;
                    this.Region = null;
                    old.Dispose();
                }
                if ((exStyle & WS_EX_LAYERED) == 0)
                    SetWindowLong(Handle, GWL_EXSTYLE, exStyle | WS_EX_LAYERED);
                RedrawLayered();
            }
        }

        // 普通窗口没有逐像素透明，用窗口区域裁出圆角
        private void ApplyCaptureRegion()
        {
            if (!captureMode || !IsHandleCreated) return;
            float radius = CountdownStyles.GetRadius(styleKind, ClientSize);
            Region old = this.Region;
            if (radius <= 0.5f)
            {
                this.Region = null;
            }
            else
            {
                using (var path = CountdownStyles.CreateRoundedPath(
                    new RectangleF(0, 0, ClientSize.Width, ClientSize.Height), radius))
                {
                    this.Region = new Region(path);
                }
            }
            old?.Dispose();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (!captureMode)
            {
                base.OnPaint(e);
                return;
            }

            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            var bounds = new Rectangle(0, 0, ClientSize.Width, ClientSize.Height);
            using (var fill = new SolidBrush(this.BackColor))
                g.FillRectangle(fill, bounds);
            if (styleKind != CountdownStyleKind.Transparent)
                DrawStyleBackground(g, bounds);
            using (var ink = RenderTextInk())
            {
                int textX = (bounds.Width - ink.Width) / 2;
                int textY = (bounds.Height - ink.Height) / 2;
                if (styleKind == CountdownStyleKind.Neon)
                    CountdownStyles.DrawTextGlow(g, ink, textX, textY);
                g.InterpolationMode = InterpolationMode.NearestNeighbor;
                g.DrawImage(ink, textX, textY, ink.Width, ink.Height);
            }
        }

        // 背景绘制兜底：纹理绘制失败（图片损坏/内存不足）时退回纯色，别让重绘把程序带崩
        private void DrawStyleBackground(Graphics g, Rectangle bounds)
        {
            try
            {
                CountdownStyles.DrawBackground(g, bounds, styleKind, centerLabel.ForeColor, this.BackColor, customBackgroundImage, backgroundImageMode);
            }
            catch
            {
                using (var brush = new SolidBrush(this.BackColor))
                    g.FillRectangle(brush, bounds);
            }
        }

        // 整个窗口画进 ARGB 位图再提交给系统，圆角边缘平滑、背景可完全透明
        private void RedrawLayered()
        {
            if (drawingLayered || IsDisposed || !IsHandleCreated) return;
            if (captureMode)
            {
                Invalidate();
                return;
            }
            int width = ClientSize.Width;
            int height = ClientSize.Height;
            if (width <= 0 || height <= 0) return;

            drawingLayered = true;
            try
            {
                using (var bitmap = new Bitmap(width, height, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (var g = Graphics.FromImage(bitmap))
                    {
                        // 透明样式或图片透明区域若是整块 alpha=0，系统会把鼠标放行给下层窗口；
                        // 填一层肉眼不可见的 alpha=1，让整个窗口区域都能接收点击
                        g.Clear(styleKind == CountdownStyleKind.Transparent || styleKind == CountdownStyleKind.CustomImage
                            ? Color.FromArgb(1, 0, 0, 0)
                            : Color.Transparent);
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        var bounds = new Rectangle(0, 0, width, height);
                        DrawStyleBackground(g, bounds);
                        using (var ink = RenderTextInk())
                        {
                            int textX = (width - ink.Width) / 2;
                            int textY = (height - ink.Height) / 2;
                            if (styleKind == CountdownStyleKind.Neon)
                                CountdownStyles.DrawTextGlow(g, ink, textX, textY);
                            g.InterpolationMode = InterpolationMode.NearestNeighbor;
                            g.DrawImage(ink, textX, textY, ink.Width, ink.Height);
                        }
                    }
                    PremultiplyAlpha(bitmap, layerOpacity);
                    UpdateLayer(bitmap);
                }
            }
            finally
            {
                drawingLayered = false;
            }
        }

        // 以与实际绘制一致的字体设置渲染文字，裁剪到真实墨迹范围。
        // 窗口尺寸与文字位置都以墨迹为准，四边可见留白才完全相等
        private Bitmap RenderTextInk()
        {
            return RenderTextInk(centerLabel.Text ?? string.Empty);
        }

        private Font inkBoxFontCache;
        private string inkBoxTextCache;
        private Size inkBoxSizeCache;
        private int inkBoxTopCache;
        private int inkBoxCanvasW;
        private int inkBoxCanvasH;

        // 文字在窗口里的定位按占位文字的墨迹框固定：数字字形墨迹宽窄不一，
        // 按真实文字的紧致墨迹居中会让文字每秒左右跳
        private void GetInkBox(Font font, string measureText,
            out int canvasW, out int canvasH, out Size boxSize, out int boxTop)
        {
            if (ReferenceEquals(inkBoxFontCache, font) && inkBoxTextCache == measureText)
            {
                canvasW = inkBoxCanvasW;
                canvasH = inkBoxCanvasH;
                boxSize = inkBoxSizeCache;
                boxTop = inkBoxTopCache;
                return;
            }

            int cellW = 0, cellH = 0;
            foreach (var line in measureText.Split('\n'))
            {
                var size = TextRenderer.MeasureText(line.Length == 0 ? " " : line, font);
                cellW = Math.Max(cellW, size.Width);
                cellH += size.Height;
            }
            canvasW = Math.Max(1, cellW) + 80;
            canvasH = Math.Max(1, cellH) + 80;

            boxSize = new Size(1, 1);
            boxTop = (canvasH - 1) / 2;
            using (var probe = DrawCenteredText(measureText, font, canvasW, canvasH))
            {
                Rectangle ink = FindInkBounds(probe);
                if (!ink.IsEmpty)
                {
                    boxSize = ink.Size;
                    boxTop = ink.Y;
                }
            }

            inkBoxFontCache = font;
            inkBoxTextCache = measureText;
            inkBoxSizeCache = boxSize;
            inkBoxTopCache = boxTop;
            inkBoxCanvasW = canvasW;
            inkBoxCanvasH = canvasH;
        }

        private Bitmap RenderTextInk(string text)
        {
            Font font = centerLabel.Font;
            if (string.IsNullOrEmpty(text))
                return new Bitmap(1, 1, System.Drawing.Imaging.PixelFormat.Format32bppArgb);

            int canvasW, canvasH, boxTop;
            Size box;
            GetInkBox(font, GetMeasureText(text), out canvasW, out canvasH, out box, out boxTop);

            // 四周各留 1px 余量，避免不同数字的抗锯齿边缘被裁掉；
            // 裁切框始终按占位框居中，所以文字位置不会随数字变化
            int w = Math.Max(1, box.Width) + 2;
            int h = Math.Max(1, box.Height) + 2;
            int top = Math.Max(0, boxTop - 1);
            var rect = new Rectangle(
                Math.Max(0, (canvasW - w) / 2),
                top,
                Math.Min(w, canvasW),
                Math.Min(h, canvasH - top));

            var canvas = DrawCenteredText(text, font, canvasW, canvasH);
            var tight = canvas.Clone(rect, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            canvas.Dispose();
            return tight;
        }

        private Bitmap DrawCenteredText(string text, Font font, int w, int h)
        {
            var canvas = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(canvas))
            {
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                using (var format = new StringFormat
                {
                    Alignment = StringAlignment.Center,
                    LineAlignment = StringAlignment.Center,
                    FormatFlags = StringFormatFlags.NoWrap
                })
                using (var brush = new SolidBrush(centerLabel.ForeColor))
                {
                    g.DrawString(text, font, brush, new RectangleF(0, 0, w, h), format);
                }
            }
            return canvas;
        }

        private static Rectangle FindInkBounds(Bitmap bitmap)
        {
            var rect = new Rectangle(0, 0, bitmap.Width, bitmap.Height);
            var data = bitmap.LockBits(rect,
                System.Drawing.Imaging.ImageLockMode.ReadOnly,
                System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
            {
                int stride = data.Stride;
                var buffer = new byte[stride * bitmap.Height];
                Marshal.Copy(data.Scan0, buffer, 0, buffer.Length);
                int minX = bitmap.Width, minY = bitmap.Height, maxX = -1, maxY = -1;
                for (int y = 0; y < bitmap.Height; y++)
                {
                    int row = y * stride;
                    for (int x = 0; x < bitmap.Width; x++)
                    {
                        if (buffer[row + x * 4 + 3] <= 8) continue;
                        if (x < minX) minX = x;
                        if (x > maxX) maxX = x;
                        if (y < minY) minY = y;
                        if (y > maxY) maxY = y;
                    }
                }
                return maxX < 0 ? Rectangle.Empty : Rectangle.FromLTRB(minX, minY, maxX + 1, maxY + 1);
            }
            finally
            {
                bitmap.UnlockBits(data);
            }
        }

        // UpdateLayeredWindow 要求预乘 alpha，否则半透明边缘会发白。
        // 透明度在这里乘进位图，可见像素即使乘成 0 也至少保留 alpha=1，
        // 否则窗口会在低透明度时整体变成鼠标穿透
        private static void PremultiplyAlpha(Bitmap bitmap, double opacity)
        {
            int opacity255 = Math.Max(0, Math.Min(255, (int)Math.Round(opacity * 255)));
            var rect = new Rectangle(0, 0, bitmap.Width, bitmap.Height);
            var data = bitmap.LockBits(rect,
                System.Drawing.Imaging.ImageLockMode.ReadWrite,
                System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
            {
                int bytes = Math.Abs(data.Stride) * data.Height;
                byte[] buffer = new byte[bytes];
                Marshal.Copy(data.Scan0, buffer, 0, bytes);
                for (int i = 0; i < bytes; i += 4)
                {
                    byte alpha = buffer[i + 3];
                    if (alpha == 0)
                    {
                        buffer[i] = 0;
                        buffer[i + 1] = 0;
                        buffer[i + 2] = 0;
                        continue;
                    }
                    int finalAlpha = alpha * opacity255 / 255;
                    if (finalAlpha == 0) finalAlpha = 1;
                    buffer[i + 3] = (byte)finalAlpha;
                    if (finalAlpha == 255) continue;
                    buffer[i] = (byte)(buffer[i] * finalAlpha / 255);
                    buffer[i + 1] = (byte)(buffer[i + 1] * finalAlpha / 255);
                    buffer[i + 2] = (byte)(buffer[i + 2] * finalAlpha / 255);
                }
                Marshal.Copy(buffer, 0, data.Scan0, bytes);
            }
            finally
            {
                bitmap.UnlockBits(data);
            }
        }

        private void UpdateLayer(Bitmap bitmap)
        {
            // 窗口显示或属性变化后，WinForms 会按 CreateParams 重写扩展样式，这里每帧补回
            int exStyle = GetWindowLong(Handle, GWL_EXSTYLE);
            if ((exStyle & WS_EX_LAYERED) == 0)
                SetWindowLong(Handle, GWL_EXSTYLE, exStyle | WS_EX_LAYERED);

            IntPtr screenDc = GetDC(IntPtr.Zero);
            IntPtr memDc = CreateCompatibleDC(screenDc);
            IntPtr hBitmap = bitmap.GetHbitmap(Color.FromArgb(0));
            IntPtr oldBitmap = SelectObject(memDc, hBitmap);
            try
            {
                var size = new Size(bitmap.Width, bitmap.Height);
                var source = new Point(0, 0);
                var blend = new BLENDFUNCTION
                {
                    BlendOp = AC_SRC_OVER,
                    BlendFlags = 0,
                    SourceConstantAlpha = 255,
                    AlphaFormat = AC_SRC_ALPHA
                };
                UpdateLayeredWindow(Handle, screenDc, IntPtr.Zero, ref size,
                    memDc, ref source, 0, ref blend, ULW_ALPHA);
            }
            finally
            {
                SelectObject(memDc, oldBitmap);
                DeleteObject(hBitmap);
                DeleteDC(memDc);
                ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        // WebControlServer配套方法
        public void ToggleCountdown()
        {
            if (isCountingDown)
            {
                // 手动暂停：以手动操作为准，全屏变化不再自动启动或重置
                manualOverride = true;
                isCountingDown = false;
                timer1.Stop();
            }
            else
            {
                // 手动启动：重新允许全屏智能计时接管
                manualOverride = false;
                alarmTriggered = false;
                preAlertTriggered = false;
                isCountingDown = true;
                timer1.Start();
            }
            UpdateSlideToolTip();
        }
        public void SetRemainingSeconds(int seconds)
        {
            remainingSeconds = seconds;
            UpdateDisplay();
        }
        public string GetCountdownState()
        {
            if (isCountingDown) return "运行中";
            return "已暂停";
        }
        public int GetRemainingSeconds() => remainingSeconds;
        public bool IsCountingDown() => isCountingDown;
        public void MoveToRightTop()
        {
            var screen = Screen.FromControl(this).WorkingArea;
            this.Location = new Point(screen.Right - this.Width - 50, screen.Top + 50);
            SaveWindowLocation();
        }
        public void MoveToLeftTop()
        {
            var screen = Screen.FromControl(this).WorkingArea;
            this.Location = new Point(screen.Left + 50, screen.Top + 50);
            SaveWindowLocation();
        }
        public void MoveToTopCenter()
        {
            var screen = Screen.FromControl(this).WorkingArea;
            int x = (screen.Width - this.Width) / 2 + screen.Left;
            this.Location = new Point(x, screen.Top + 50);
            SaveWindowLocation();
        }
        public void MoveBy(int dx, int dy)
        {
            this.Location = new Point(this.Left + dx, this.Top + dy);
            SaveWindowLocation();
        }
        public bool IsTimerVisible() => timerVisible;
        public void ToggleTimerVisible()
        {
            timerVisible = !timerVisible;
            this.Invoke(new Action(() =>
            {
                if (timerVisible && !IsWindowOnScreen()) EnsureWindowOnScreen();
                this.Visible = timerVisible;
                if (timerVisible) RestoreTopMost();
                UpdateTrayMenuState();
            }));
            SaveSwitchStates();
        }

        // 隐藏后再显示，窗口会丢掉 TopMost 层级，需主动置顶一次（不抢占焦点）
        private void RestoreTopMost()
        {
            if (!IsHandleCreated) return;
            SetWindowPos(this.Handle, HWND_TOPMOST, 0, 0, 0, 0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW);
        }
        public bool IsFlash3Enabled() => flash3Enabled;
        public void ToggleFlash3()
        {
            flash3Enabled = !flash3Enabled;
            SaveSwitchStates();
        }
        public bool IsPptAutoEnabled() => pptAutoEnabled;
        public void TogglePptAuto()
        {
            pptAutoEnabled = !pptAutoEnabled;
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("PPTAuto", pptAutoEnabled ? 1 : 0);
            key.Close();
            if (pptAutoEnabled || showSlideInfoEnabled) pptTimer.Start(); else pptTimer.Stop();
        }
        public bool IsShowSlideInfoEnabled() => showSlideInfoEnabled;
        public void ToggleShowSlideInfo()
        {
            showSlideInfoEnabled = !showSlideInfoEnabled;
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("ShowSlideInfo", showSlideInfoEnabled ? 1 : 0);
            key.Close();
            if (pptAutoEnabled || showSlideInfoEnabled) pptTimer.Start(); else pptTimer.Stop();
        }
        public int GetTotalSeconds() => totalSeconds;
        public bool IsSoundEnabled()
        {
            var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
            bool result = key?.GetValue("Sound") is int s && s == 1;
            key?.Close();
            return result;
        }
        public void TestSound()
        {
            PlayEndSound(force: true);
        }
        public void ToggleSound()
        {
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            bool current = key.GetValue("Sound") is int sv && sv == 1;
            key.SetValue("Sound", current ? 0 : 1);
            key.Close();
        }
        public int GetFontSize() => (int)Math.Round(originalFontSize);
        // 网页「时间监看」用：与主窗口当前显示保持一致
        public string GetDisplayText() => lastDisplayText;
        public int GetDisplayForeColor() => centerLabel.ForeColor.ToArgb();
        public int GetDisplayBackColor() => BackColor.ToArgb();
        public string GetDisplayFontFamily() => centerLabel.Font.FontFamily.Name;
        // 字体按点声明，实际绘制像素随系统 DPI 放大，网页端要用真实像素才与客户端等高
        public int GetDisplayFontSizePx() =>
            Math.Max(1, (int)Math.Round(centerLabel.Font.Size * (IsHandleCreated ? DeviceDpi : 96) / 72.0));
        public int GetDisplayFontStyle() => (int)centerLabel.Font.Style;
        public int GetCountdownStyleKind() => (int)styleKind;
        public int GetPaddingValue() => paddingValue;
        public int GetDisplayWidth() => ClientSize.Width;
        public int GetDisplayHeight() => ClientSize.Height;
        public void SetFontSize(int size)
        {
            size = Math.Max(8, Math.Min(72, size));
            centerLabel.Font = new Font(centerLabel.Font.FontFamily, size, centerLabel.Font.Style);
            originalFontSize = size;
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("FontSizeSlider", size);
            key.SetValue("FontSize", (float)size);
            key.Close();
            AutoSizeForm();
            RedrawLayered();
        }
        public int GetOpacityValue() => (int)Math.Round(layerOpacity * 250);
        public void SetOpacity(int value)
        {
            layerOpacity = value / 250.0;
            RedrawLayered();
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("Opacity", value);
            key.Close();
        }
        private void SaveSwitchStates()
        {
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("Flash", flash3Enabled ? 1 : 0);
            key.Close();
        }
        private void LoadSwitchStates()
        {
            var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
            if (key != null)
            {
                object fl = key.GetValue("Flash");
                flash3Enabled = (fl == null) ? true : ((int)fl == 1);
                key.Close();
            }
            else
            {
                flash3Enabled = true;
            }
            // 隐藏只是运行中的临时操作，不跨启动记忆；否则上次隐藏后重启会变成进程在、界面不见
            timerVisible = true;
            this.Visible = true;
        }
        public bool IsAllowNegativeEnabled() => allowNegative;
        public void ToggleAllowNegative()
        {
            allowNegative = !allowNegative;
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("AllowNegative", allowNegative ? 1 : 0);
            key.Close();
        }
        public bool IsPureSlideModeEnabled() => pureSlideMode;
        public string GetLastSlideInfo() => lastSlideInfo;
        public void TogglePureSlideMode()
        {
            pureSlideMode = !pureSlideMode;
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("PureSlideMode", pureSlideMode ? 1 : 0);
            key.Close();
            if (pureSlideMode) pptTimer.Start();
            else if (!pptAutoEnabled && !showSlideInfoEnabled) pptTimer.Stop();
            ClearSlideInfo();
            UpdateDisplay();
        }
        // 网页端「全屏放映」：target 指定 powerpoint / wps，为空时优先 PowerPoint
        public void StartSlideShow(string target)
        {
            if (target != "wps")
            {
                Ppt.Application pptApp = null;
                try
                {
                    pptApp = Marshal.GetActiveObject("PowerPoint.Application") as Ppt.Application;
                    if (pptApp != null)
                    {
                        pptApp.ActivePresentation.SlideShowSettings.Run();
                        BringSlideShowToFront(pptApp);
                        return;
                    }
                }
                catch { }
                finally
                {
                    ReleaseComObject(pptApp);
                }
            }

            if (target == "powerpoint") return;

            foreach (var progId in new[] { "KWPP.Application", "WPP.Application" })
            {
                object app = null;
                try
                {
                    app = Marshal.GetActiveObject(progId);
                    if (app == null) continue;
                    ((dynamic)app).ActivePresentation.SlideShowSettings.Run();
                    BringSlideShowToFront(app);
                    return;
                }
                catch { }
                finally
                {
                    ReleaseComObject(app);
                }
            }
        }

        // 放映窗口被启动后不一定抢到前台，主动切过去。
        // 倒计时窗口始终置顶，切完前台再把它抬回最上层
        private void BringSlideShowToFront(dynamic app)
        {
            IntPtr hWnd = GetSlideShowWindowHandle(app);
            for (int i = 0; i < 20 && hWnd == IntPtr.Zero; i++)
            {
                System.Threading.Thread.Sleep(50);
                hWnd = GetSlideShowWindowHandle(app);
            }
            if (hWnd == IntPtr.Zero) hWnd = FindSlideShowWindow();
            if (hWnd == IntPtr.Zero) return;

            // 合成一次 Alt 键，绕过前台窗口切换限制
            keybd_event(0x12, 0, KEYEVENTF_EXTENDEDKEY, UIntPtr.Zero);
            keybd_event(0x12, 0, KEYEVENTF_EXTENDEDKEY | KEYEVENTF_KEYUP, UIntPtr.Zero);
            ShowWindow(hWnd, SW_RESTORE);
            SetWindowPos(hWnd, IntPtr.Zero, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
            // 切前台可能被系统拒绝，确认没生效就再试两次
            for (int i = 0; i < 3 && GetForegroundWindow() != hWnd; i++)
            {
                if (i > 0) System.Threading.Thread.Sleep(150);
                SetForegroundWindow(hWnd);
            }
            if (timerVisible) RestoreTopMost();
            ReassertTopMostLater();
        }

        // 放映动画期间窗口层级还会变动，稍后再置顶一次
        private async void ReassertTopMostLater()
        {
            await Task.Delay(1200);
            if (IsDisposed || !IsHandleCreated) return;
            if (timerVisible && Visible) RestoreTopMost();
        }

        private static IntPtr GetSlideShowWindowHandle(dynamic app)
        {
            object windows = null, win = null;
            try
            {
                windows = app.SlideShowWindows;
                if (windows == null || (int)((dynamic)windows).Count < 1) return IntPtr.Zero;
                win = ((dynamic)windows)[1];
                return new IntPtr(Convert.ToInt64(((dynamic)win).HWND));
            }
            catch { return IntPtr.Zero; }
            finally
            {
                ReleaseComObject(win);
                ReleaseComObject(windows);
            }
        }

        // COM 拿不到句柄时，按进程找铺满屏幕的放映窗口（PowerPoint 的类是 screenClass）
        private static IntPtr FindSlideShowWindow()
        {
            var pids = new HashSet<uint>();
            foreach (var name in new[] { "powerpnt", "wpp", "wps" })
            {
                try
                {
                    foreach (var p in Process.GetProcessesByName(name))
                    {
                        try { pids.Add((uint)p.Id); } catch { }
                        finally { p.Dispose(); }
                    }
                }
                catch { }
            }
            if (pids.Count == 0) return IntPtr.Zero;

            IntPtr best = IntPtr.Zero;
            IntPtr fallback = IntPtr.Zero;
            EnumWindows((hWnd, lParam) =>
            {
                if (!IsWindowVisible(hWnd)) return true;
                GetWindowThreadProcessId(hWnd, out uint pid);
                if (!pids.Contains(pid)) return true;
                if (!IsWindowFullscreen(hWnd)) return true;
                var cls = new System.Text.StringBuilder(64);
                GetClassName(hWnd, cls, cls.Capacity);
                if (string.Equals(cls.ToString(), "screenClass", StringComparison.OrdinalIgnoreCase))
                {
                    best = hWnd;
                    return false;
                }
                if (fallback == IntPtr.Zero) fallback = hWnd;
                return true;
            }, IntPtr.Zero);
            return best != IntPtr.Zero ? best : fallback;
        }

        // 网页端「翻页笔」：next/prev/goto/black/white/end
        public bool SlideShowControl(string action, int page, out string error)
        {
            error = null;
            if (LoadPresenterMode() == 1) return SendPresenterKeys(action, page, out error);
            string err = null;
            bool ok = false;
            if (!System.Threading.Monitor.TryEnter(previewExportLock, 1000))
            {
                error = "预览正在生成，请稍后再试";
                return false;
            }
            try
            {
                var thread = new System.Threading.Thread(() =>
                {
                    object app = null, ssWindows = null, ssWindow = null, view = null;
                    try
                    {
                        try { app = Marshal.GetActiveObject("PowerPoint.Application"); } catch { }
                        if (app == null) { try { app = Marshal.GetActiveObject("KWPP.Application"); } catch { } }
                        if (app == null) { try { app = Marshal.GetActiveObject("WPP.Application"); } catch { } }
                        if (app == null) { err = "未检测到正在运行的 PowerPoint 或 WPS 演示"; return; }

                        dynamic dynApp = app;
                        ssWindows = dynApp.SlideShowWindows;
                        if (ssWindows == null || (int)((dynamic)ssWindows).Count < 1) { err = "当前没有全屏放映"; return; }
                        ssWindow = ((dynamic)ssWindows)[1];
                        view = ((dynamic)ssWindow).View;
                        dynamic v = view;
                        switch (action)
                        {
                            case "next": v.Next(); break;
                            case "prev": v.Previous(); break;
                            case "goto":
                                if (page < 1) { err = "页码无效"; return; }
                                v.GotoSlide(page, true);
                                break;
                            case "end":
                                v.Exit();
                                break;
                            default:
                                err = "未知操作";
                                return;
                        }
                        ok = true;
                    }
                    catch (Exception ex) { err = "操作失败：" + ex.Message; }
                    finally
                    {
                        ReleaseComObject(view);
                        ReleaseComObject(ssWindow);
                        ReleaseComObject(ssWindows);
                        ReleaseComObject(app);
                    }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();
            }
            finally
            {
                System.Threading.Monitor.Exit(previewExportLock);
            }
            error = err;
            return ok;
        }

        private static int LoadPresenterMode()
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1"))
                {
                    if (key?.GetValue("PresenterMode") is int mode && mode == 1) return 1;
                }
            }
            catch { }
            return 0;
        }

        public int GetPresenterMode()
        {
            return LoadPresenterMode();
        }

        public int GetPodiumMode()
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1"))
                {
                    if (key?.GetValue("PodiumMode") is int mode && mode == 1) return 1;
                }
            }
            catch { }
            return 0;
        }

        public void SetPodiumMode(int mode)
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1"))
                {
                    key.SetValue("PodiumMode", mode == 1 ? 1 : 0);
                }
            }
            catch { }
        }

        public void SetPresenterMode(int mode)
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1"))
                {
                    key.SetValue("PresenterMode", mode == 1 ? 1 : 0);
                }
            }
            catch { }
        }

        private static void PressVirtualKey(byte vk)
        {
            keybd_event(vk, 0, 0, UIntPtr.Zero);
            System.Threading.Thread.Sleep(20);
            keybd_event(vk, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        }

        // 模拟按键模式：和实体翻页笔一样发 PageUp/PageDown 等按键，放映窗口必须在前台
        private static bool SendPresenterKeys(string action, int page, out string error)
        {
            error = null;
            string procName = "";
            try
            {
                uint pid;
                GetWindowThreadProcessId(GetForegroundWindow(), out pid);
                procName = Process.GetProcessById((int)pid).ProcessName;
            }
            catch { }
            if (!MatchesAny(procName, SlideReadableProcs))
            {
                error = "请先把放映窗口切到前台";
                return false;
            }
            switch (action)
            {
                case "next": PressVirtualKey(0x22); break;   // PageDown
                case "prev": PressVirtualKey(0x21); break;   // PageUp
                case "goto":
                    if (page < 1) { error = "页码无效"; return false; }
                    foreach (char c in page.ToString())
                    {
                        PressVirtualKey((byte)(0x30 + (c - '0')));
                        System.Threading.Thread.Sleep(30);
                    }
                    PressVirtualKey(0x0D);                   // Enter
                    break;
                case "end": PressVirtualKey(0x1B); break;    // Esc
                default: error = "未知操作"; return false;
            }
            return true;
        }

        public class PresentationAppInfo
        {
            public int ProcessId;
            public string Kind;
            public string Name;
            public string Title;
        }

        // 网页「放映」卡片用：当前是否已处于全屏放映
        public bool IsSlideShowPresenting()
        {
            return DetectFullscreenKind(out _) == FullscreenKind.SlideShow;
        }

        // 正在运行的放映软件，供网页端选择放映目标
        public List<PresentationAppInfo> GetPresentationApps()
        {
            var list = new List<PresentationAppInfo>();
            CollectPresentationApps(list, "powerpnt", "powerpoint", "Microsoft PowerPoint", null);
            CollectPresentationApps(list, "wpp", "wps", "WPS 演示", null);
            // WPS 演示在编辑状态由 wps.exe 承载（wpp.exe 只是后台进程），
            // 靠窗口标题里的演示文稿文件名或默认名区分文字、表格
            CollectPresentationApps(list, "wps", "wps", "WPS 演示", TitleLooksLikePresentation);
            return list;
        }

        public bool IsWebServerRunning() => webServer != null && webServer.IsRunning;
        public int GetWebServerPort() => webPort;

        private static readonly string[] presentationExtensions =
            { ".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".ppsm", ".pot", ".potx", ".potm", ".dps", ".dpt" };

        private static bool TitleLooksLikePresentation(string title)
        {
            if (string.IsNullOrEmpty(title)) return false;
            foreach (var ext in presentationExtensions)
            {
                if (title.IndexOf(ext, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return title.IndexOf("演示文稿", StringComparison.Ordinal) >= 0
                || title.IndexOf("幻灯片", StringComparison.Ordinal) >= 0;
        }

        private static void CollectPresentationApps(List<PresentationAppInfo> list,
            string processName, string kind, string displayName, Func<string, bool> titleFilter)
        {
            Process[] processes;
            try { processes = Process.GetProcessesByName(processName); }
            catch { return; }
            foreach (var process in processes)
            {
                try
                {
                    if (process.MainWindowHandle == IntPtr.Zero) continue;
                    string title = process.MainWindowTitle;
                    if (titleFilter != null && !titleFilter(title)) continue;
                    list.Add(new PresentationAppInfo
                    {
                        ProcessId = process.Id,
                        Kind = kind,
                        Name = displayName,
                        Title = string.IsNullOrEmpty(title) ? displayName : title
                    });
                }
                catch { }
                finally { process.Dispose(); }
            }
        }

        // 网页预览轮询用：返回当前放映页，导出进行中或未放映时返回 0
        public int GetCurrentSlideIndex()
        {
            // 页数检测定时器本来就在轮询，优先复用它的结果，少一次 COM 调用
            int known = lastSlideIndex;
            if (known > 0) return known;
            if (!System.Threading.Monitor.TryEnter(previewExportLock)) return 0;
            try
            {
                int result = 0;
                var thread = new System.Threading.Thread(() =>
                {
                    object app = null, ssWindows = null, ssWindow = null, view = null, slide = null;
                    try
                    {
                        try { app = Marshal.GetActiveObject("PowerPoint.Application"); } catch { }
                        if (app == null) { try { app = Marshal.GetActiveObject("KWPP.Application"); } catch { } }
                        if (app == null) { try { app = Marshal.GetActiveObject("WPP.Application"); } catch { } }
                        if (app == null) return;
                        dynamic dynApp = app;
                        ssWindows = dynApp.SlideShowWindows;
                        if (ssWindows == null || (int)((dynamic)ssWindows).Count < 1) return;
                        ssWindow = ((dynamic)ssWindows)[1];
                        view = ((dynamic)ssWindow).View;
                        slide = ((dynamic)view).Slide;
                        result = (int)((dynamic)slide).SlideIndex;
                    }
                    catch { }
                    finally
                    {
                        ReleaseComObject(slide);
                        ReleaseComObject(view);
                        ReleaseComObject(ssWindow);
                        ReleaseComObject(ssWindows);
                        ReleaseComObject(app);
                    }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();
                return result;
            }
            finally
            {
                System.Threading.Monitor.Exit(previewExportLock);
            }
        }

        // 网页端「文档预览」：每导出一页就回调一页；文档未变时直接复用缓存
        public void StreamPresentationPreview(Action<PreviewProgress> onStart, Action<int, string> onPage, Action<string> onError)
        {
            if (System.Threading.Interlocked.CompareExchange(ref previewExportActive, 1, 0) != 0)
            {
                onError?.Invoke("预览正在生成，请稍后再试");
                return;
            }
            try
            {
                var thread = new System.Threading.Thread(() =>
                {
                    try { ExportPresentationSlides(onStart, onPage, onError); }
                    catch (Exception ex) { onError?.Invoke("生成预览失败：" + ex.Message); }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();
            }
            finally
            {
                System.Threading.Volatile.Write(ref previewExportActive, 0);
            }
        }

        private void ExportPresentationSlides(Action<PreviewProgress> onStart, Action<int, string> onPage, Action<string> onError)
        {
            object app = null, presentation = null, slides = null;
            object ssWindows = null, ssWindow = null, view = null, currentSlide = null;
            try
            {
                try { app = Marshal.GetActiveObject("PowerPoint.Application"); } catch { }
                if (app == null) { try { app = Marshal.GetActiveObject("KWPP.Application"); } catch { } }
                if (app == null) { try { app = Marshal.GetActiveObject("WPP.Application"); } catch { } }
                if (app == null)
                {
                    onError?.Invoke("未检测到正在运行的 PowerPoint 或 WPS 演示");
                    return;
                }

                dynamic dynApp = app;
                int current = 0;
                try
                {
                    ssWindows = dynApp.SlideShowWindows;
                    if (ssWindows != null && (int)((dynamic)ssWindows).Count > 0)
                    {
                        ssWindow = ((dynamic)ssWindows)[1];
                        presentation = ((dynamic)ssWindow).Presentation;
                        view = ((dynamic)ssWindow).View;
                        currentSlide = ((dynamic)view).Slide;
                        current = (int)((dynamic)currentSlide).SlideIndex;
                    }
                }
                catch { }
                if (presentation == null)
                {
                    try { presentation = dynApp.ActivePresentation; } catch { }
                }
                if (presentation == null)
                {
                    onError?.Invoke("未找到正在编辑或放映的演示文稿");
                    return;
                }

                slides = ((dynamic)presentation).Slides;
                int total = (int)((dynamic)slides).Count;
                if (total < 1)
                {
                    onError?.Invoke("演示文稿没有页面");
                    return;
                }
                bool presenting = current > 0;
                if (current < 1) current = 1;
                if (current > total) current = total;

                string root = System.IO.Path.Combine(Application.StartupPath, "preview");
                System.IO.Directory.CreateDirectory(root);
                string session = BuildPreviewSessionId((dynamic)presentation, total);
                string dir = System.IO.Path.Combine(root, session);
                System.IO.Directory.CreateDirectory(dir);
                TouchPreviewCache(root, dir);
                int thumbW, thumbH;
                GetSlideExportSize((dynamic)presentation, 640, out thumbW, out thumbH);
                // 记录文档来源，高清下载时校验是不是同一份文档
                try
                {
                    string docName = "";
                    try { docName = ((dynamic)presentation).FullName as string ?? ""; } catch { }
                    System.IO.File.WriteAllText(System.IO.Path.Combine(dir, "meta.txt"), docName + "\n" + total);
                }
                catch { }

                onStart?.Invoke(new PreviewProgress { Total = total, Current = current, Session = session });

                // 当前页优先导出，前端可以边导边显示
                var order = new List<int>();
                for (int i = current; i <= total; i++) order.Add(i);
                for (int i = 1; i < current; i++) order.Add(i);

                int exported = 0;
                foreach (int i in order)
                {
                    string file = System.IO.Path.Combine(dir, i + ".png");
                    if (!System.IO.File.Exists(file))
                    {
                        object slideObj = null;
                        string temp = file + ".tmp";
                        bool lockTaken = false;
                        try
                        {
                            System.Threading.Monitor.Enter(previewExportLock);
                            lockTaken = true;
                            slideObj = ((dynamic)slides)[i];
                            ((dynamic)slideObj).Export(temp, "PNG", thumbW, thumbH);
                            if (System.IO.File.Exists(temp)) System.IO.File.Move(temp, file);
                        }
                        catch
                        {
                            try { if (System.IO.File.Exists(temp)) System.IO.File.Delete(temp); } catch { }
                        }
                        finally
                        {
                            ReleaseComObject(slideObj);
                            if (lockTaken) System.Threading.Monitor.Exit(previewExportLock);
                        }
                        // 放映中导出时留一点空档，让放映软件能及时处理翻页按键
                        if (presenting) System.Threading.Thread.Sleep(60);
                    }
                    if (System.IO.File.Exists(file))
                    {
                        exported++;
                        onPage?.Invoke(i, $"/previewfile/{session}/{i}.png");
                    }
                }
                if (exported == 0) onError?.Invoke("当前放映软件不支持导出页面预览");
            }
            finally
            {
                ReleaseComObject(currentSlide);
                ReleaseComObject(view);
                ReleaseComObject(ssWindow);
                ReleaseComObject(ssWindows);
                ReleaseComObject(slides);
                ReleaseComObject(presentation);
                ReleaseComObject(app);
            }
        }

        // 网页端「下载图片」：按需重新导出这一页的高清图
        public string ExportHighResSlide(string session, int page, out string error)
        {
            error = null;
            if (!IsPreviewSessionId(session) || page < 1)
            {
                error = "参数错误";
                return null;
            }
            lock (previewExportLock)
            {
                string file = null;
                string err = null;
                var thread = new System.Threading.Thread(() =>
                {
                    object app = null, presentation = null, slides = null, slide = null;
                    try
                    {
                        try { app = Marshal.GetActiveObject("PowerPoint.Application"); } catch { }
                        if (app == null) { try { app = Marshal.GetActiveObject("KWPP.Application"); } catch { } }
                        if (app == null) { try { app = Marshal.GetActiveObject("WPP.Application"); } catch { } }
                        if (app == null) { err = "未检测到正在运行的 PowerPoint 或 WPS 演示"; return; }

                        dynamic dynApp = app;
                        object ssWindows = null, ssWindow = null;
                        try
                        {
                            ssWindows = dynApp.SlideShowWindows;
                            if (ssWindows != null && (int)((dynamic)ssWindows).Count > 0)
                            {
                                ssWindow = ((dynamic)ssWindows)[1];
                                presentation = ((dynamic)ssWindow).Presentation;
                            }
                        }
                        catch { }
                        finally
                        {
                            ReleaseComObject(ssWindow);
                            ReleaseComObject(ssWindows);
                        }
                        if (presentation == null)
                        {
                            try { presentation = dynApp.ActivePresentation; } catch { }
                        }
                        if (presentation == null) { err = "未找到正在编辑或放映的演示文稿"; return; }

                        slides = ((dynamic)presentation).Slides;
                        int total = (int)((dynamic)slides).Count;
                        if (page > total) { err = "页码超出范围"; return; }
                        string currentSession = BuildPreviewSessionId((dynamic)presentation, total);
                        if (!string.Equals(currentSession, session, StringComparison.OrdinalIgnoreCase))
                        {
                            err = "文档已变化，请重新打开预览";
                            return;
                        }

                        string dir = System.IO.Path.Combine(Application.StartupPath, "preview", session);
                        System.IO.Directory.CreateDirectory(dir);
                        string target = System.IO.Path.Combine(dir, page + "_hd.png");
                        string temp = target + ".tmp";
                        int hdW, hdH;
                        GetSlideExportSize((dynamic)presentation, 1920, out hdW, out hdH);
                        try
                        {
                            slide = ((dynamic)slides)[page];
                            ((dynamic)slide).Export(temp, "PNG", hdW, hdH);
                            if (!System.IO.File.Exists(temp)) { err = "导出失败"; return; }
                            try { if (System.IO.File.Exists(target)) System.IO.File.Delete(target); } catch { }
                            System.IO.File.Move(temp, target);
                            file = target;
                        }
                        catch (Exception ex) { err = "导出失败：" + ex.Message; }
                        finally
                        {
                            try { if (System.IO.File.Exists(temp)) System.IO.File.Delete(temp); } catch { }
                        }
                    }
                    catch (Exception ex) { err = "导出失败：" + ex.Message; }
                    finally
                    {
                        ReleaseComObject(slide);
                        ReleaseComObject(slides);
                        ReleaseComObject(presentation);
                        ReleaseComObject(app);
                    }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();
                error = err ?? (file == null ? "导出失败" : null);
                return file;
            }
        }

        // 网页端「翻页笔」：当前页低分辨率预览，缓存有就直接读，没有才导出这一页
        public string ExportPresenterSlide(int page, out string error)
        {
            error = null;
            if (page < 1) { error = "参数错误"; return null; }
            if (!System.Threading.Monitor.TryEnter(previewExportLock, 1500))
            {
                error = "预览正在生成，请稍后再试";
                return null;
            }
            try
            {
                string file = null;
                string err = null;
                var thread = new System.Threading.Thread(() =>
                {
                    object app = null, presentation = null, slides = null, slide = null;
                    object ssWindows = null, ssWindow = null;
                    try
                    {
                        try { app = Marshal.GetActiveObject("PowerPoint.Application"); } catch { }
                        if (app == null) { try { app = Marshal.GetActiveObject("KWPP.Application"); } catch { } }
                        if (app == null) { try { app = Marshal.GetActiveObject("WPP.Application"); } catch { } }
                        if (app == null) { err = "未检测到正在运行的 PowerPoint 或 WPS 演示"; return; }

                        dynamic dynApp = app;
                        try
                        {
                            ssWindows = dynApp.SlideShowWindows;
                            if (ssWindows != null && (int)((dynamic)ssWindows).Count > 0)
                            {
                                ssWindow = ((dynamic)ssWindows)[1];
                                presentation = ((dynamic)ssWindow).Presentation;
                            }
                        }
                        catch { }
                        finally
                        {
                            ReleaseComObject(ssWindow);
                            ReleaseComObject(ssWindows);
                        }
                        if (presentation == null)
                        {
                            try { presentation = dynApp.ActivePresentation; } catch { }
                        }
                        if (presentation == null) { err = "未找到正在放映的演示文稿"; return; }

                        slides = ((dynamic)presentation).Slides;
                        int total = (int)((dynamic)slides).Count;
                        if (page > total) { err = "页码超出范围"; return; }

                        string session = BuildPreviewSessionId((dynamic)presentation, total);
                        string root = System.IO.Path.Combine(Application.StartupPath, "preview");
                        string dir = System.IO.Path.Combine(root, session);
                        System.IO.Directory.CreateDirectory(dir);
                        TouchPreviewCache(root, dir);
                        string target = System.IO.Path.Combine(dir, page + ".png");
                        if (!System.IO.File.Exists(target))
                        {
                            string temp = target + ".tmp";
                            int thumbW, thumbH;
                            GetSlideExportSize((dynamic)presentation, 640, out thumbW, out thumbH);
                            try
                            {
                                slide = ((dynamic)slides)[page];
                                ((dynamic)slide).Export(temp, "PNG", thumbW, thumbH);
                                if (System.IO.File.Exists(temp)) System.IO.File.Move(temp, target);
                            }
                            catch { }
                            finally
                            {
                                ReleaseComObject(slide);
                                try { if (System.IO.File.Exists(temp)) System.IO.File.Delete(temp); } catch { }
                            }
                        }
                        if (System.IO.File.Exists(target)) file = target;
                        else err = "导出失败";
                    }
                    catch (Exception ex) { err = "导出失败：" + ex.Message; }
                    finally
                    {
                        ReleaseComObject(slides);
                        ReleaseComObject(presentation);
                        ReleaseComObject(app);
                    }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();
                error = err ?? (file == null ? "导出失败" : null);
                return file;
            }
            finally
            {
                System.Threading.Monitor.Exit(previewExportLock);
            }
        }

        private static bool IsPreviewSessionId(string s)
        {
            if (string.IsNullOrEmpty(s) || s.Length != 16) return false;
            foreach (char c in s)
            {
                bool hex = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
                if (!hex) return false;
            }
            return true;
        }

        // 读取文档页面比例，4:3、A4 等非 16:9 文档保持原比例导出，避免拉伸变形
        private static double GetSlideRatio(dynamic presentation)
        {
            double ratio = 16.0 / 9.0;
            try
            {
                double w = Convert.ToDouble(((dynamic)presentation).PageSetup.SlideWidth);
                double h = Convert.ToDouble(((dynamic)presentation).PageSetup.SlideHeight);
                if (w > 0 && h > 0) ratio = w / h;
            }
            catch { }
            if (ratio < 0.2 || ratio > 5.0) ratio = 16.0 / 9.0;
            return ratio;
        }

        private static void GetSlideExportSize(dynamic presentation, int longSide, out int width, out int height)
        {
            double ratio = GetSlideRatio(presentation);
            if (ratio >= 1.0)
            {
                width = longSide;
                height = Math.Max(1, (int)Math.Round(longSide / ratio));
            }
            else
            {
                height = longSide;
                width = Math.Max(1, (int)Math.Round(longSide * ratio));
            }
        }

        // 缓存键 = 文档路径 + 大小 + 修改时间 + 页数 + 比例；未保存的文档每次生成新缓存
        private static string BuildPreviewSessionId(dynamic presentation, int total)
        {
            string key = null;
            try
            {
                string fullName = ((dynamic)presentation).FullName as string;
                if (!string.IsNullOrEmpty(fullName) && System.IO.File.Exists(fullName))
                {
                    var info = new System.IO.FileInfo(fullName);
                    key = fullName + "|" + info.Length + "|" + info.LastWriteTimeUtc.Ticks + "|" + total + "|thumb640|"
                        + GetSlideRatio(presentation).ToString("F3", System.Globalization.CultureInfo.InvariantCulture);
                }
            }
            catch { }
            if (key == null) key = Guid.NewGuid().ToString("N");
            using (var sha = System.Security.Cryptography.SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(System.Text.Encoding.UTF8.GetBytes(key));
                var sb = new System.Text.StringBuilder(16);
                for (int i = 0; i < 8; i++) sb.Append(hash[i].ToString("x2"));
                return sb.ToString();
            }
        }

        // 保留最近使用的 10 份文档缓存，超出时淘汰最久未使用的一份
        private static void TouchPreviewCache(string root, string current)
        {
            const int maxCaches = 10;
            try { System.IO.Directory.SetLastWriteTimeUtc(current, DateTime.UtcNow); } catch { }
            try
            {
                string[] dirs = System.IO.Directory.GetDirectories(root);
                if (dirs.Length <= maxCaches) return;
                Array.Sort(dirs, (a, b) => System.IO.Directory.GetLastWriteTimeUtc(a)
                    .CompareTo(System.IO.Directory.GetLastWriteTimeUtc(b)));
                int remaining = dirs.Length;
                foreach (string dir in dirs)
                {
                    if (remaining <= maxCaches) break;
                    if (string.Equals(dir, current, StringComparison.OrdinalIgnoreCase)) continue;
                    try
                    {
                        System.IO.Directory.Delete(dir, true);
                        remaining--;
                    }
                    catch { }
                }
            }
            catch { }
        }

        // 网页端「关闭放映软件」：强制结束进程，未保存内容会丢失。
        // WPS 编辑状态的文档挂在 wps.exe 主程序上，只杀 wpp 会留下主程序并弹意外中断
        public void CloseSlideShowApp()
        {
            foreach (var app in GetPresentationApps())
            {
                try
                {
                    Process.GetProcessById(app.ProcessId).Kill();
                }
                catch { }
            }
            foreach (var name in new[] { "powerpnt", "wpp" })
            {
                try
                {
                    foreach (var p in Process.GetProcessesByName(name))
                    {
                        try { p.Kill(); } catch { }
                    }
                }
                catch { }
            }
        }

        public void SetTotalTimeMinutes(int minutes)
        {
            if (minutes < 1) minutes = 1;
            // 只写入注册表，不立即生效，等待下次重置
            var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("TotalTime", minutes.ToString());
            key.SetValue("TimeUnit", 0); // 0=分
            key.Close();
        }
        public string GetForegroundAppInfo()
        {
            IntPtr hWnd = GetForegroundWindow();
            if (hWnd == IntPtr.Zero) return "";
            var sb = new System.Text.StringBuilder(512);
            GetWindowText(hWnd, sb, sb.Capacity);
            string title = sb.ToString().Trim();
            GetWindowThreadProcessId(hWnd, out uint pid);
            string procName = "";
            try { using (var p = System.Diagnostics.Process.GetProcessById((int)pid)) procName = p.ProcessName; } catch { }
            if (string.IsNullOrEmpty(title) && string.IsNullOrEmpty(procName)) return "";
            return $"{procName} | {title}";
        }
    }

    public class PreviewProgress
    {
        public int Total;
        public int Current;
        public string Session = "";
    }
}
