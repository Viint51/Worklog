using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;
using System.Security;

public class WorkLogWidget : Form
{
    [DllImport("user32.dll")] private static extern bool ReleaseCapture();
    [DllImport("user32.dll")] private static extern int SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);
    [DllImport("user32.dll", EntryPoint = "SendMessageW", CharSet = CharSet.Unicode)] private static extern int SendMessageStr(IntPtr hWnd, int msg, int wParam, string lParam);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", EntryPoint = "GetWindowTextW", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hWnd, System.Text.StringBuilder text, int count);
    [DllImport("user32.dll")] private static extern int GetWindowTextLength(IntPtr hWnd);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [StructLayout(LayoutKind.Sequential)]
    private struct LASTINPUTINFO { public uint cbSize; public uint dwTime; }
    [DllImport("user32.dll")] private static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);
    private const int WM_NCLBUTTONDOWN = 0xA1;
    private const int HTCAPTION = 0x2;
    private const int EM_SETCUEBANNER = 0x1501;

    private static readonly string BaseDir = AppDomain.CurrentDomain.BaseDirectory;
    private string RecordsDir { get { return Path.Combine(BaseDir, "工作记录"); } }

    private int startHour = 7;
    private int endHour = 22;

    private DateTime currentDate;
    private string currentFile;
    private Label dateLabel;
    private Panel listPanel;
    private ContextMenuStrip headerMenu;
    private struct SlotInfo { public string Key; public int StartMin; public int EndMin; }
    private readonly List<SlotInfo> slots = new List<SlotInfo>();
    private List<string> slotKeys { get { var r = new List<string>(); foreach (var s in slots) r.Add(s.Key); return r; } }
    private readonly Dictionary<string, TextBox> boxes = new Dictionary<string, TextBox>();
    private readonly Dictionary<string, Label> slotLabels = new Dictionary<string, Label>();
    private readonly Dictionary<string, ComboBox> tagBoxes = new Dictionary<string, ComboBox>();
    private readonly Dictionary<string, Panel> rowPanels = new Dictionary<string, Panel>();
    private readonly Dictionary<string, TextBox> noteBoxes = new Dictionary<string, TextBox>();
    private readonly Dictionary<string, Label> plusButtons = new Dictionary<string, Label>();
    private readonly Dictionary<string, string> notes = new Dictionary<string, string>();
    private readonly List<Panel> separators = new List<Panel>();
    private readonly List<int> separatorPos = new List<int>();
    private bool collapsingNote;
    private readonly List<string> tags = new List<string>();
    private List<DateTime> holidays = new List<DateTime>();
    private bool holidaysLoaded;
    private List<DateTime> workdays = new List<DateTime>();
    private bool workdaysLoaded;
    private string TagsFile { get { return Path.Combine(BaseDir, "tags.txt"); } }
    private System.Windows.Forms.Timer saveTimer;
    private System.Windows.Forms.Timer tickTimer;
    private bool dirty;
    private bool loading;
    private bool minimizeToTrayOnClose = true;
    private Point dragStart;
    private bool isDragging;
    private bool locked;
    private Button lockBtn;
    private bool observeMode;
    private System.Windows.Forms.Timer observeTimer;
    private int noInputCount;
    private Button observeBtn;
    private DateTime lastEditTime = DateTime.Now;
    private DateTime lastRemindTime = DateTime.MinValue;
    private System.Windows.Forms.Timer remindTimer;
    // 底部计时器
    private TextBox timerTaskBox;
    private ComboBox timerTagBox;
    private Button timerBtn;
    private Label timerElapsedLabel;
    private System.Windows.Forms.Timer timerTick;
    private DateTime timerStart;
    private bool timerRunning;
    private string timerTaskName = "";
    private string timerTaskTag = "";

    // 复用字体，避免 GDI 句柄泄漏
    private Font baseFont, headerFont, slotFont, slotFontBold, closeBtnFont, plusFont;

    private NotifyIcon trayIcon;
    private ContextMenuStrip trayMenu;
    private ToolTip toolTip;

    [STAThread]
    public static void Main()
    {
        Application.EnableVisualStyles();
        Application.ThreadException += delegate (object s, System.Threading.ThreadExceptionEventArgs e)
        {
            try { File.AppendAllText(Path.Combine(BaseDir, "crash.log"), DateTime.Now + " UI: " + e.Exception + "\r\n"); }
            catch { }
        };
        AppDomain.CurrentDomain.UnhandledException += delegate (object s, UnhandledExceptionEventArgs e)
        {
            try { File.AppendAllText(Path.Combine(BaseDir, "crash.log"), DateTime.Now + " DOMAIN: " + e.ExceptionObject + "\r\n"); }
            catch { }
        };
        Application.Run(new WorkLogWidget());
    }

    public WorkLogWidget()
    {
        LoadConfig();
        LoadTags();
        BuildSlotList();
        Directory.CreateDirectory(RecordsDir);
        BuildUi();
        LoadDay(DateTime.Now.Date);

        // 窗口失焦（点程序以外区域）时收起所有备注
        this.Deactivate += delegate { CollapseAllNotes(); };

        saveTimer = new System.Windows.Forms.Timer();
        saveTimer.Interval = 2000;
        saveTimer.Tick += delegate { if (dirty) SaveDay(); };
        saveTimer.Start();

        tickTimer = new System.Windows.Forms.Timer();
        tickTimer.Interval = 30000;
        tickTimer.Tick += delegate { RolloverIfNeeded(); HighlightCurrentSlot(); };
        tickTimer.Start();

        // 观察模式：每 5 秒轮询前台窗口
        observeTimer = new System.Windows.Forms.Timer();
        observeTimer.Interval = 30000; // 30 秒采集一次
        observeTimer.Tick += delegate
        {
            observeTimer.Interval = 30000;
            ObserveForeground();
        };

        // 记录提醒：每分钟检查，超过 30 分钟未更新则提醒
        remindTimer = new System.Windows.Forms.Timer();
        remindTimer.Interval = 60000;
        remindTimer.Tick += delegate { CheckReminder(); };
        remindTimer.Start();

        HighlightCurrentSlot();
        ScrollToCurrentSlot();

        // 启动时后台同步今年节假日安排（含调休）
        SyncHolidays();
    }

    // ---------- 配置 ----------
    private void LoadConfig()
    {
        string cfg = Path.Combine(BaseDir, "config.txt");
        if (!File.Exists(cfg)) return;
        foreach (string raw in File.ReadAllLines(cfg, Encoding.UTF8))
        {
            string[] kv = raw.Trim().Split('=');
            if (kv.Length != 2) continue;
            int v;
            if (!int.TryParse(kv[1].Trim(), out v)) continue;
            if (kv[0].Trim().Equals("start", StringComparison.OrdinalIgnoreCase) && v >= 0 && v < 24) startHour = v;
            if (kv[0].Trim().Equals("end", StringComparison.OrdinalIgnoreCase) && v > 0 && v <= 24) endHour = v;
        }
        if (endHour <= startHour) { startHour = 7; endHour = 22; }
    }

    private void LoadTags()
    {
        tags.Clear();
        // 标签存于 tags.txt，便于多机同步与备份
        bool fromFile = false;
        if (File.Exists(TagsFile))
        {
            try
            {
                foreach (string raw in File.ReadAllLines(TagsFile, Encoding.UTF8))
                {
                    string t = raw.Trim();
                    if (t.Length > 0 && !tags.Contains(t)) tags.Add(t);
                }
                fromFile = tags.Count > 0;
            }
            catch { }
        }
        // 兼容旧版本：从 exe 内嵌块迁移一次（随后不再写 exe）
        if (!fromFile) TryReadEmbeddedTags(tags);
        if (tags.Count == 0)
        {
            tags.Add("工作");
            tags.Add("会议");
            tags.Add("学习");
            tags.Add("休息");
        }
        if (!fromFile) SaveTags();
    }

    private void SaveTags()
    {
        try
        {
            File.WriteAllLines(TagsFile, tags.ToArray(), new UTF8Encoding(true));
        }
        catch { }
    }

    // ---------- 兼容旧版本：读取 exe 内嵌标签块（仅迁移用） ----------
    private const string TagMarkStart = "###WLOGTAGS###";
    private const string TagMarkEnd = "###ENDTAGS###";

    // 在 exe 末尾定位标签块并解析
    private static bool TryReadEmbeddedTags(List<string> outList)
    {
        try
        {
            byte[] data = File.ReadAllBytes(Application.ExecutablePath);
            int tailLen = Math.Min(8192, data.Length);
            string tail = Encoding.UTF8.GetString(data, data.Length - tailLen, tailLen);
            int s = tail.LastIndexOf(TagMarkStart, StringComparison.Ordinal);
            if (s < 0) return false;
            int e = tail.IndexOf(TagMarkEnd, s, StringComparison.Ordinal);
            if (e < 0) return false;
            string body = tail.Substring(s + TagMarkStart.Length, e - s - TagMarkStart.Length);
            foreach (string raw in body.Split('\n'))
            {
                string t = raw.Trim('\r', ' ', '\t');
                if (t.Length > 0 && !outList.Contains(t)) outList.Add(t);
            }
            return outList.Count > 0;
        }
        catch { return false; }
    }

    // 生成程序图标：蓝色色块 + 白色大写 W（视觉居中）
    private Icon CreateAppIcon()
    {
        const int size = 32;
        using (Bitmap bmp = new Bitmap(size, size))
        {
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
                g.Clear(Color.FromArgb(70, 130, 200));
                using (Font f = new Font("Arial", 20F, FontStyle.Bold))
                {
                    TextFormatFlags flags = TextFormatFlags.HorizontalCenter
                        | TextFormatFlags.VerticalCenter
                        | TextFormatFlags.NoPadding;
                    TextRenderer.DrawText(g, "W", f, new Rectangle(0, 1, size, size), Color.White, flags);
                }
            }
            IntPtr hicon = bmp.GetHicon();
            Icon ic = Icon.FromHandle(hicon);
            return ic;
        }
    }

    // 自绘锁图标
    private void DrawLockIcon(Graphics g, Rectangle r, bool closed)
    {
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        int s = Math.Min(r.Width, r.Height) - 16;
        if (s < 8) s = 8;
        int cx = r.Left + r.Width / 2;
        int cy = r.Top + r.Height / 2;

        int bodyW = (int)(s * 0.8);
        int bodyH = (int)(s * 0.6);
        int bodyX = cx - bodyW / 2;
        int bodyY = cy - bodyH / 2 + (int)(s * 0.12);

        // 锁体：圆角矩形
        using (GraphicsPath body = new GraphicsPath())
        {
            int rad = 2;
            body.AddArc(bodyX, bodyY, rad * 2, rad * 2, 180, 90);
            body.AddArc(bodyX + bodyW - rad * 2, bodyY, rad * 2, rad * 2, 270, 90);
            body.AddArc(bodyX + bodyW - rad * 2, bodyY + bodyH - rad * 2, rad * 2, rad * 2, 0, 90);
            body.AddArc(bodyX, bodyY + bodyH - rad * 2, rad * 2, rad * 2, 90, 90);
            body.CloseFigure();
            g.FillPath(Brushes.White, body);
        }

        // 锁梁：U 形，位于锁体上方
        int shackleW = (int)(bodyW * 0.6);
        int legLen = (int)(s * 0.30);
        int sx = cx - shackleW / 2;
        int leftX = sx;
        int rightX = sx + shackleW;
        int legTopY = bodyY - legLen;     // 腿的顶端（弧的连接点）
        int legBottomY = bodyY + 1;       // 腿的底端（接入锁体）
        int arcD = shackleW;              // 弧的直径 = 宽度，形成半圆
        int arcX = sx;
        int arcY = legTopY - arcD / 2;    // 弧所在矩形的左上角 y
        int legThick = 2;

        using (Pen pen = new Pen(Color.White, legThick))
        {
            pen.StartCap = LineCap.Round;
            pen.EndCap = LineCap.Round;
            if (closed)
            {
                // 闭口锁：左腿 + 顶部半圆 + 右腿，两端接入锁体
                using (GraphicsPath p = new GraphicsPath())
                {
                    p.AddLine(leftX, legBottomY, leftX, legTopY);
                    p.AddArc(arcX, arcY, arcD, arcD, 180, 180);
                    p.AddLine(rightX, legTopY, rightX, legBottomY);
                    g.DrawPath(pen, p);
                }
            }
            else
            {
                // 开口锁：左腿接入锁体，右侧不画腿，自然悬空打开
                using (GraphicsPath p = new GraphicsPath())
                {
                    p.AddLine(leftX, legBottomY, leftX, legTopY);
                    p.AddArc(arcX, arcY, arcD, arcD, 180, 180);
                    g.DrawPath(pen, p);
                }
            }
        }
    }

    // 自绘眼睛图标
    private void DrawEyeIcon(Graphics g, Rectangle r, bool open)
    {
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        int s = Math.Min(r.Width, r.Height) - 14;
        if (s < 8) s = 8;
        int cx = r.Left + r.Width / 2;
        int cy = r.Top + r.Height / 2;
        int eyeW = s;
        int eyeH = (int)(s * 0.5);
        int eyeX = cx - eyeW / 2;
        int eyeY = cy - eyeH / 2;

        using (Pen pen = new Pen(Color.White, 2))
        {
            pen.StartCap = LineCap.Round;
            pen.EndCap = LineCap.Round;
            if (open)
            {
                // 睁眼：眼睛轮廓（上弧+下弧）+ 瞳孔
                using (GraphicsPath eye = new GraphicsPath())
                {
                    eye.AddArc(eyeX, eyeY, eyeW, eyeH, 180, 180);
                    eye.AddArc(eyeX, eyeY, eyeW, eyeH, 0, 180);
                    eye.CloseFigure();
                    g.DrawPath(pen, eye);
                }
                int pupilR = (int)(s * 0.14);
                g.FillEllipse(Brushes.White, cx - pupilR, cy - pupilR, pupilR * 2, pupilR * 2);
            }
            else
            {
                // 闭眼：一条向上弯的弧线
                using (GraphicsPath eye = new GraphicsPath())
                {
                    eye.AddArc(eyeX, eyeY, eyeW, eyeH, 0, 180);
                    g.DrawPath(pen, eye);
                }
            }
        }
    }

    // 分钟数转 HH:MM
    private string MinToTime(int min)
    {
        int h = min / 60;
        int m = min % 60;
        return string.Format("{0:D2}:{1:D2}", h, m);
    }

    // 根据时段 key 查找开始/结束时间
    private void GetSlotRange(string key, out string start, out string end)
    {
        start = ""; end = "";
        foreach (var si in slots)
        {
            if (si.Key == key)
            {
                start = MinToTime(si.StartMin);
                end = MinToTime(si.EndMin);
                return;
            }
        }
    }

    // ---------- 观察模式 ----------
    private void ToggleObserveMode()
    {
        observeMode = !observeMode;
        if (observeMode)
        {
            noInputCount = 0;
            observeTimer.Interval = 30000;
            observeTimer.Start();
            ShowBalloon("观察模式已开启", "每 30 秒采集一次，15 分钟无输入自动退出");
        }
        else
        {
            observeTimer.Stop();
        }
        if (observeBtn != null)
        {
            observeBtn.Invalidate();
            UpdateObserveTip();
        }
    }

    private void UpdateObserveTip()
    {
        if (toolTip != null && observeBtn != null)
            toolTip.SetToolTip(observeBtn, observeMode ? "自动记录模式" : "手动记录模式");
    }

    // 获取前台窗口的进程名和标题
    private void GetForegroundInfo(out string procName, out string title)
    {
        procName = ""; title = "";
        IntPtr hWnd = GetForegroundWindow();
        if (hWnd == IntPtr.Zero) return;
        // 排除自身窗口
        if (hWnd == this.Handle) return;

        int len = GetWindowTextLength(hWnd);
        if (len > 0)
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder(len + 1);
            GetWindowText(hWnd, sb, sb.Capacity);
            title = sb.ToString();
        }

        uint pid;
        GetWindowThreadProcessId(hWnd, out pid);
        // 排除本程序（含菜单、日历等弹出窗口）
        if (pid == (uint)System.Diagnostics.Process.GetCurrentProcess().Id) return;
        if (pid > 0)
        {
            try
            {
                System.Diagnostics.Process p = System.Diagnostics.Process.GetProcessById((int)pid);
                procName = p.ProcessName;
            }
            catch { }
        }
    }

    // 系统级鼠标键盘空闲毫秒数（整机最后输入时间）
    private static int SystemIdleMs()
    {
        try
        {
            LASTINPUTINFO lii = new LASTINPUTINFO();
            lii.cbSize = (uint)System.Runtime.InteropServices.Marshal.SizeOf(typeof(LASTINPUTINFO));
            if (!GetLastInputInfo(ref lii)) return 0;
            // uint 运算天然处理 TickCount 回绕
            return (int)((uint)Environment.TickCount - lii.dwTime);
        }
        catch { return 0; }
    }

    // 观察模式诊断日志（exe 同目录 observe.log）
    private static void LogObserve(string msg)
    {
        try
        {
            string path = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "observe.log");
            if (File.Exists(path) && new FileInfo(path).Length > 200 * 1024) File.Delete(path);
            File.AppendAllText(path, DateTime.Now.ToString("MM-dd HH:mm:ss") + " " + msg + "\r\n",
                new UTF8Encoding(false));
        }
        catch { }
    }

    // 观察前台窗口变化，自动写入当前时段
    private void ObserveForeground()
    {
        if (!observeMode) return;
        if (locked) { LogObserve("跳过：已锁定"); return; }
        if (loading) { LogObserve("跳过：正在加载"); return; }
        if (currentDate != DateTime.Now.Date) { LogObserve("跳过：当前查看日期非今天 " + currentDate.ToString("yyyy-MM-dd")); return; }

        string procName, title;
        GetForegroundInfo(out procName, out title);
        if (string.IsNullOrEmpty(procName) && string.IsNullOrEmpty(title))
        {
            LogObserve("跳过：前台为本程序或无标题窗口");
            return;
        }

        // 跳过自身和资源管理器桌面等无意义窗口
        if (procName == "explorer" && (string.IsNullOrEmpty(title) || title == "Program Manager"))
        {
            LogObserve("跳过：桌面窗口");
            return;
        }

        string info = "[" + procName + "] " + title;

        // 系统级无输入检测：本周期（30 秒）内无鼠标键盘操作则计数，连续 30 次（15 分钟）自动退出
        int idleMs = SystemIdleMs();
        if (idleMs >= 30000)
        {
            noInputCount++;
            LogObserve("无输入计数 " + noInputCount + "（系统空闲 " + (idleMs / 1000) + " 秒）");
            if (noInputCount >= 30)
            {
                ToggleObserveMode();
                ShowBalloon("观察模式已自动关闭", "15 分钟无鼠标键盘操作");
            }
            return;
        }
        noInputCount = 0;
        LogObserve("采集：" + info);

        string key = GetSlotKeyByTime(DateTime.Now);
        if (!boxes.ContainsKey(key))
        {
            LogObserve("跳过：时段不存在 " + key);
            return;
        }
        TextBox tb = boxes[key];

        // 抓取结果写入该时段备注（去重：同一窗口不重复记），用中文逗号分隔
        string note;
        notes.TryGetValue(key, out note);
        if (note == null) note = "";
        if (note.Contains(info))
        {
            LogObserve("跳过：备注已存在相同记录");
            return;
        }
        note = note.Length > 0 ? note + "；" + info : info;
        notes[key] = note;

        // 备注框正展开时同步显示
        TextBox nb = noteBoxes[key];
        if (nb != null && nb.Visible) nb.Text = note;

        // 内容为空时填入提示语
        if (tb.Text.Trim().Length == 0) tb.Text = "自动记录，查看备注";

        dirty = true;
        LogObserve("写入时段 " + key + " 备注长度 " + note.Length);
    }

    private void ToggleLock()
    {
        if (!locked)
        {
            SaveDay();
            locked = true;
        }
        else
        {
            locked = false;
        }
        SetInputsEnabled(!locked);
        if (lockBtn != null)
        {
            lockBtn.Invalidate();
            UpdateLockTip();
        }
    }

    private void UpdateLockTip()
    {
        if (toolTip != null && lockBtn != null)
            toolTip.SetToolTip(lockBtn, locked ? "已锁定" : "可编辑");
    }

    private void SetInputsEnabled(bool enabled)
    {
        foreach (var kv in boxes) kv.Value.Enabled = enabled;
        foreach (var kv in tagBoxes) kv.Value.Enabled = enabled;
        foreach (var kv in plusButtons) kv.Value.Enabled = enabled;
        foreach (var kv in noteBoxes) kv.Value.Enabled = enabled;
        if (timerTaskBox != null) timerTaskBox.Enabled = enabled;
        if (timerTagBox != null) timerTagBox.Enabled = enabled;
        // 计时进行中保持结束按钮可用
        if (timerBtn != null) timerBtn.Enabled = enabled || timerRunning;
    }

    // 构造时段列表：8点前1个、8-12点每半小时、12-13:30一个、13:30-18点每半小时、18-22点每小时、22点后1个
    private void BuildSlotList()
    {
        slots.Clear();
        slots.Add(new SlotInfo { Key = "08:00前", StartMin = 0, EndMin = 8 * 60 });
        for (int h = 8; h < 12; h++)
        {
            slots.Add(new SlotInfo { Key = Fmt(h, 0, h, 30), StartMin = h * 60, EndMin = h * 60 + 30 });
            slots.Add(new SlotInfo { Key = Fmt(h, 30, h + 1, 0), StartMin = h * 60 + 30, EndMin = (h + 1) * 60 });
        }
        slots.Add(new SlotInfo { Key = "12:00-13:30", StartMin = 12 * 60, EndMin = 13 * 60 + 30 });
        for (int h = 13; h < 18; h++)
        {
            slots.Add(new SlotInfo { Key = Fmt(h, 30, h + 1, 0), StartMin = h * 60 + 30, EndMin = (h + 1) * 60 });
            if (h + 1 < 18)
                slots.Add(new SlotInfo { Key = Fmt(h + 1, 0, h + 1, 30), StartMin = (h + 1) * 60, EndMin = (h + 1) * 60 + 30 });
        }
        // 上面的循环已覆盖 13:30-14:00, 14:00-14:30 ... 17:30-18:00
        for (int h = 18; h < 22; h++)
            slots.Add(new SlotInfo { Key = Fmt(h, 0, h + 1, 0), StartMin = h * 60, EndMin = (h + 1) * 60 });
        slots.Add(new SlotInfo { Key = "22:00后", StartMin = 22 * 60, EndMin = 24 * 60 });
    }

    private string Fmt(int h1, int m1, int h2, int m2)
    {
        return string.Format("{0:D2}:{1:D2}-{2:D2}:{3:D2}", h1, m1, h2, m2);
    }

    private string GetSlotKeyByTime(DateTime dt)
    {
        int mins = dt.Hour * 60 + dt.Minute;
        foreach (var s in slots)
            if (mins >= s.StartMin && mins < s.EndMin) return s.Key;
        // 超过 24:00 归入 22:00后
        return slots.Count > 0 ? slots[slots.Count - 1].Key : "";
    }

    // ---------- Excel 导入导出 ----------
    // 使用 SpreadsheetML XML 格式（.xls），Excel 可直接打开，无需外部库

    private void ExportExcel()
    {
        SaveFileDialog sfd = new SaveFileDialog();
        sfd.Filter = "Excel 文件 (*.xls)|*.xls";
        sfd.FileName = "工作记录_" + DateTime.Now.ToString("yyyyMMdd") + ".xls";
        sfd.InitialDirectory = RecordsDir;
        if (sfd.ShowDialog(this) != DialogResult.OK) return;

        try
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
            sb.AppendLine("<?mso-application progid=\"Excel.Sheet\"?>");
            sb.AppendLine("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"");
            sb.AppendLine(" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">");
            sb.AppendLine(" <Worksheet ss:Name=\"工作记录\">");
            sb.AppendLine("  <Table>");

            // 样式：年/月分组标签行
            sb.AppendLine("  <Styles>");
            sb.AppendLine("   <Style ss:ID=\"YearHdr\"><Font ss:Bold=\"1\" ss:Size=\"12\"/>" +
                "<Interior ss:Color=\"#DCE6F1\" ss:Pattern=\"Solid\"/></Style>");
            sb.AppendLine("   <Style ss:ID=\"MonthHdr\"><Font ss:Bold=\"1\"/>" +
                "<Interior ss:Color=\"#EFF5FB\" ss:Pattern=\"Solid\"/></Style>");
            sb.AppendLine("  </Styles>");

            // 表头
            sb.AppendLine("   <Row>");
            sb.AppendLine(XmlCell("日期"));
            sb.AppendLine(XmlCell("年"));
            sb.AppendLine(XmlCell("月"));
            sb.AppendLine(XmlCell("时段"));
            sb.AppendLine(XmlCell("时段开始时间"));
            sb.AppendLine(XmlCell("时段结束时间"));
            sb.AppendLine(XmlCell("标签"));
            sb.AppendLine(XmlCell("内容"));
            sb.AppendLine(XmlCell("加班"));
            sb.AppendLine(XmlCell("备注"));
            sb.AppendLine("   </Row>");

            // 遍历所有日期记录文件
            string[] files = Directory.GetFiles(RecordsDir, "*.md");
            Array.Sort(files);
            string lastYear = null, lastMonth = null;
            foreach (string f in files)
            {
                string name = Path.GetFileNameWithoutExtension(f);
                DateTime d;
                if (!DateTime.TryParseExact(name, "yyyy-MM-dd", null,
                    System.Globalization.DateTimeStyles.None, out d)) continue;

                Dictionary<string, string> contents = new Dictionary<string, string>();
                Dictionary<string, string> tagMap = new Dictionary<string, string>();
                Dictionary<string, string> noteMap = new Dictionary<string, string>();
                string lastKey = null;
                foreach (string line in File.ReadAllLines(f, Encoding.UTF8))
                {
                    string head = line.TrimStart();
                    if (head.StartsWith("备注：") && lastKey != null)
                    {
                        string nv = head.Substring(3).Trim();
                        if (nv.Length > 0)
                        {
                            noteMap[lastKey] = nv;
                            if (!contents.ContainsKey(lastKey))
                            {
                                contents[lastKey] = "";
                                tagMap[lastKey] = "";
                            }
                        }
                        continue;
                    }

                    string t = line.Trim();
                    if (!t.StartsWith("- ")) continue;
                    string rest = t.Substring(2);
                    int sp = rest.IndexOf(' ');
                    string key = sp > 0 ? rest.Substring(0, sp) : rest;
                    string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
                    lastKey = key;
                    string tag = "";
                    string content = body;
                    if (body.StartsWith("["))
                    {
                        int ci = body.IndexOf(']');
                        if (ci > 0)
                        {
                            tag = body.Substring(1, ci - 1);
                            content = ci + 1 < body.Length ? body.Substring(ci + 1).TrimStart() : "";
                        }
                    }
                    if (content.Length > 0 || tag.Length > 0)
                    {
                        contents[key] = content;
                        tagMap[key] = tag;
                    }
                }

                // 当天没有任何记录则跳过；有记录则导出全天所有时段（空槽留空）
                if (contents.Count == 0) continue;

                // 年/月变化时插入分组标签行（文件按日期排序，天然成组）
                string y = d.Year.ToString();
                string m = d.Month.ToString();
                if (y != lastYear)
                {
                    sb.AppendLine("   <Row>");
                    sb.AppendLine("    <Cell ss:StyleID=\"YearHdr\" ss:MergeAcross=\"9\"><Data ss:Type=\"String\">" + y + "年</Data></Cell>");
                    sb.AppendLine("   </Row>");
                    lastYear = y;
                    lastMonth = null;
                }
                if (y + "-" + m != lastMonth)
                {
                    sb.AppendLine("   <Row>");
                    sb.AppendLine("    <Cell ss:StyleID=\"MonthHdr\" ss:MergeAcross=\"9\"><Data ss:Type=\"String\">" + y + "年" + m + "月</Data></Cell>");
                    sb.AppendLine("   </Row>");
                    lastMonth = y + "-" + m;
                }

                foreach (string key in slotKeys)
                {
                    string sTime, eTime;
                    GetSlotRange(key, out sTime, out eTime);
                    string content = contents.ContainsKey(key) ? contents[key] : "";
                    string tag = tagMap.ContainsKey(key) ? tagMap[key] : "";
                    string note = noteMap.ContainsKey(key) ? noteMap[key] : "";
                    string overtime = (content.Length > 0 || tag.Length > 0 || note.Length > 0) ? OvertimeMark(d, key) : "";

                    sb.AppendLine("   <Row>");
                    sb.AppendLine(XmlCell(d.ToString("yyyy-MM-dd")));
                    sb.AppendLine(XmlCell(y));
                    sb.AppendLine(XmlCell(m));
                    sb.AppendLine(XmlCell(key));
                    sb.AppendLine(XmlCell(sTime));
                    sb.AppendLine(XmlCell(eTime));
                    sb.AppendLine(XmlCell(tag));
                    sb.AppendLine(XmlCell(content));
                    sb.AppendLine(XmlCell(overtime));
                    sb.AppendLine(XmlCell(note));
                    sb.AppendLine("   </Row>");
                }
            }

            sb.AppendLine("  </Table>");
            sb.AppendLine(" </Worksheet>");
            sb.AppendLine("</Workbook>");

            File.WriteAllText(sfd.FileName, sb.ToString(), new UTF8Encoding(true));
            ShowBalloon("导出成功", "已导出到 " + sfd.FileName);
        }
        catch (Exception ex)
        {
            MessageBox.Show("导出失败：" + ex.Message);
        }
    }

    private string XmlCell(string text)
    {
        string safe = SecurityElement.Escape(text ?? "");
        return "    <Cell><Data ss:Type=\"String\">" + safe + "</Data></Cell>";
    }

    // 加班标记：工作日看时段，非工作日看日期；优先级 节假日 > 周末 > 18点后 > 8点前
    private string OvertimeMark(DateTime date, string key)
    {
        string reason = "";
        bool weekend = date.DayOfWeek == DayOfWeek.Saturday || date.DayOfWeek == DayOfWeek.Sunday;
        if (IsHoliday(date))
        {
            reason = "节假日";
        }
        else if (weekend && !IsMakeupWorkday(date))
        {
            // 调休补班的周末按工作日处理
            reason = "周末";
        }
        else
        {
            int startMin = -1;
            foreach (var s in slots)
                if (s.Key == key) { startMin = s.StartMin; break; }
            if (startMin >= 0)
            {
                if (startMin < 8 * 60) reason = "8点前";
                else if (startMin >= 18 * 60) reason = "18点后";
            }
        }
        return reason.Length > 0 ? "是（" + reason + "）" : "";
    }

    private bool IsHoliday(DateTime date)
    {
        if (!holidaysLoaded) LoadHolidays();
        return holidays.Contains(date.Date);
    }

    private bool IsMakeupWorkday(DateTime date)
    {
        if (!workdaysLoaded) LoadWorkdays();
        return workdays.Contains(date.Date);
    }

    // 节假日来源：手动 holidays.txt + 自动同步 holidays_auto.txt
    private void LoadHolidays()
    {
        holidaysLoaded = true;
        holidays.Clear();
        LoadDateFile(Path.Combine(BaseDir, "holidays.txt"), holidays);
        LoadDateFile(Path.Combine(BaseDir, "holidays_auto.txt"), holidays);
    }

    // 调休补班来源：手动 workdays.txt + 自动同步 workdays_auto.txt
    private void LoadWorkdays()
    {
        workdaysLoaded = true;
        workdays.Clear();
        LoadDateFile(Path.Combine(BaseDir, "workdays.txt"), workdays);
        LoadDateFile(Path.Combine(BaseDir, "workdays_auto.txt"), workdays);
    }

    private void LoadDateFile(string file, List<DateTime> target)
    {
        try
        {
            if (!File.Exists(file)) return;
            foreach (string raw in File.ReadAllLines(file, Encoding.UTF8))
            {
                string s = raw.Trim();
                if (s.Length == 0 || s.StartsWith("#")) continue;
                DateTime d;
                if (DateTime.TryParse(s, out d) && !target.Contains(d.Date)) target.Add(d.Date);
            }
        }
        catch { /* 忽略读取失败 */ }
    }

    // 启动时后台同步今年节假日与调休安排；网络不可用时沿用本地缓存
    private void SyncHolidays()
    {
        System.Threading.ThreadPool.QueueUserWorkItem(delegate
        {
            try
            {
                // 同步今年及未来半年所覆盖的年份，提前拿到次年安排
                int y1 = DateTime.Now.Year;
                int y2 = DateTime.Now.AddMonths(6).Year;
                List<string> holidayDates = new List<string>();
                List<string> workDates = new List<string>();
                for (int y = y1; y <= y2; y++)
                {
                    try { FetchHolidayYear(y, holidayDates, workDates); }
                    catch { /* 单年失败不影响其他年份 */ }
                }

                if (holidayDates.Count == 0 && workDates.Count == 0) return;

                // 保留此前已同步的历史日期，避免往年标记丢失
                DateTime limit = DateTime.Now.Date.AddMonths(6);
                MergeExistingDates(Path.Combine(BaseDir, "holidays_auto.txt"), holidayDates, limit);
                MergeExistingDates(Path.Combine(BaseDir, "workdays_auto.txt"), workDates, limit);

                holidayDates.Sort();
                workDates.Sort();
                File.WriteAllLines(Path.Combine(BaseDir, "holidays_auto.txt"), holidayDates.ToArray(), new UTF8Encoding(true));
                File.WriteAllLines(Path.Combine(BaseDir, "workdays_auto.txt"), workDates.ToArray(), new UTF8Encoding(true));

                // 使下次判断重新读取最新数据
                holidaysLoaded = false;
                workdaysLoaded = false;
            }
            catch { /* 网络不可用或接口异常时保留原有缓存 */ }
        });
    }

    // 拉取某一年的放假与调休补班日期（已过去的日期不再写入）
    private void FetchHolidayYear(int year, List<string> holidayDates, List<string> workDates)
    {
        ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; // TLS 1.2
        HttpWebRequest req = (HttpWebRequest)WebRequest.Create("https://timor.tech/api/holiday/year/" + year);
        req.Timeout = 8000;
        req.ReadWriteTimeout = 8000;
        req.UserAgent = "Mozilla/5.0";

        string json;
        using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
        using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
            json = sr.ReadToEnd();

        DateTime today = DateTime.Now.Date;
        DateTime limit = today.AddMonths(6); // 只维护未来半年内的安排
        MatchCollection ms = Regex.Matches(json, "\"(\\d{2})-(\\d{2})\"\\s*:\\s*\\{([^}]*)\\}");
        foreach (Match m in ms)
        {
            string body = m.Groups[3].Value;
            bool isHoliday = Regex.IsMatch(body, "\"holiday\"\\s*:\\s*true");
            Match dm = Regex.Match(body, "\"date\"\\s*:\\s*\"([^\"]+)\"");
            string date = dm.Success
                ? dm.Groups[1].Value
                : string.Format("{0}-{1}-{2}", year, m.Groups[1].Value, m.Groups[2].Value);
            if (date.Length > 10) date = date.Substring(0, 10);

            DateTime d;
            if (!DateTime.TryParse(date, out d)) continue;
            // 已过完的假日和半年以后的安排都不写入
            if (d.Date < today || d.Date > limit) continue;

            if (isHoliday)
            {
                if (!holidayDates.Contains(date)) holidayDates.Add(date);
            }
            else
            {
                if (!workDates.Contains(date)) workDates.Add(date);
            }
        }
    }

    private void MergeExistingDates(string file, List<string> target, DateTime limit)
    {
        try
        {
            if (!File.Exists(file)) return;
            foreach (string raw in File.ReadAllLines(file, Encoding.UTF8))
            {
                string s = raw.Trim();
                if (s.Length == 0 || s.StartsWith("#")) continue;
                DateTime d;
                if (!DateTime.TryParse(s, out d)) continue;
                if (d.Date > limit) continue; // 超出未来半年的旧数据一并剔除
                if (!target.Contains(s)) target.Add(s);
            }
        }
        catch { /* 忽略读取失败 */ }
    }

    private void ImportExcel()
    {
        OpenFileDialog ofd = new OpenFileDialog();
        ofd.Filter = "Excel 文件 (*.xls;*.xml)|*.xls;*.xml";
        ofd.InitialDirectory = RecordsDir;
        if (ofd.ShowDialog(this) != DialogResult.OK) return;

        try
        {
            XmlDocument doc = new XmlDocument();
            doc.Load(ofd.FileName);
            XmlNamespaceManager ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("ss", "urn:schemas-microsoft-com:office:spreadsheet");
            ns.AddNamespace("x", "urn:schemas-microsoft-com:office:spreadsheet");

            XmlNodeList rows = doc.SelectNodes("//x:Worksheet/x:Table/x:Row", ns);
            if (rows == null || rows.Count == 0)
            {
                MessageBox.Show("未找到数据行");
                return;
            }

            // 按日期分组收集数据
            Dictionary<string, Dictionary<string, string[]>> dayData =
                new Dictionary<string, Dictionary<string, string[]>>();
            // dayData[date][slotKey] = [tag, content]

            bool firstRow = true;
            foreach (XmlNode row in rows)
            {
                if (firstRow) { firstRow = false; continue; } // 跳过表头
                XmlNodeList cells = row.SelectNodes("x:Cell", ns);
                if (cells == null || cells.Count < 4) continue;

                string date = GetCellText(cells[0]);
                // 兼容 10 列（日期/年/月/时段/…，含年月列）、8 列（含备注）与旧 4 列格式
                string slot, tag, content, note = "";
                if (cells.Count >= 10)
                {
                    slot = GetCellText(cells[3]);
                    tag = GetCellText(cells[6]);
                    content = GetCellText(cells[7]);
                    note = GetCellText(cells[9]);
                }
                else
                {
                    slot = GetCellText(cells[1]);
                    if (cells.Count >= 6)
                    {
                        tag = GetCellText(cells[4]);
                        content = GetCellText(cells[5]);
                        if (cells.Count >= 8) note = GetCellText(cells[7]);
                    }
                    else
                    {
                        tag = GetCellText(cells[2]);
                        content = GetCellText(cells[3]);
                    }
                }

                if (string.IsNullOrEmpty(date) || string.IsNullOrEmpty(slot)) continue;
                if (!dayData.ContainsKey(date))
                    dayData[date] = new Dictionary<string, string[]>();
                dayData[date][slot] = new string[] { tag, content, note };
            }

            int updated = 0;
            foreach (KeyValuePair<string, Dictionary<string, string[]>> kv in dayData)
            {
                string date = kv.Key;
                string file = Path.Combine(RecordsDir, date + ".md");
                DateTime d;
                if (!DateTime.TryParseExact(date, "yyyy-MM-dd", null,
                    System.Globalization.DateTimeStyles.None, out d)) continue;

                // 读取现有记录（保留导入文件中未涉及的时段）
                Dictionary<string, string> existingContent = new Dictionary<string, string>();
                Dictionary<string, string> existingTag = new Dictionary<string, string>();
                Dictionary<string, string> existingNote = new Dictionary<string, string>();
                if (File.Exists(file))
                {
                    string lastKey = null;
                    foreach (string line in File.ReadAllLines(file, Encoding.UTF8))
                    {
                        string head = line.TrimStart();
                        if (head.StartsWith("备注：") && lastKey != null)
                        {
                            existingNote[lastKey] = head.Substring(3).Trim();
                            continue;
                        }

                        string t = line.Trim();
                        if (!t.StartsWith("- ")) continue;
                        string rest = t.Substring(2);
                        int sp = rest.IndexOf(' ');
                        string key = sp > 0 ? rest.Substring(0, sp) : rest;
                        string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
                        lastKey = key;
                        string tg = "";
                        string ct = body;
                        if (body.StartsWith("["))
                        {
                            int ci = body.IndexOf(']');
                            if (ci > 0)
                            {
                                tg = body.Substring(1, ci - 1);
                                ct = ci + 1 < body.Length ? body.Substring(ci + 1).TrimStart() : "";
                            }
                        }
                        existingContent[key] = ct;
                        existingTag[key] = tg;
                    }
                }

                // 用导入数据覆盖
                foreach (KeyValuePair<string, string[]> slot in kv.Value)
                {
                    existingContent[slot.Key] = slot.Value[1];
                    existingTag[slot.Key] = slot.Value[0];
                    if (slot.Value.Length > 2) existingNote[slot.Key] = slot.Value[2];
                }

                // 重写文件
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("# " + date + " " + WeekdayCn(d) + " 工作记录");
                sb.AppendLine();
                foreach (string key in slotKeys)
                {
                    string text = existingContent.ContainsKey(key) ? existingContent[key].Trim() : "";
                    string tg = existingTag.ContainsKey(key) ? existingTag[key] : "";
                    string nt = existingNote.ContainsKey(key) ? existingNote[key].Trim() : "";
                    bool hasTag = !string.IsNullOrEmpty(tg);
                    if (text.Length > 0 || hasTag || nt.Length > 0)
                    {
                        string tagPart = hasTag ? ("[" + tg + "] ") : "";
                        sb.AppendLine("- " + key + " " + tagPart + text);
                        if (nt.Length > 0) sb.AppendLine("  备注：" + nt);
                    }
                }
                File.WriteAllText(file, sb.ToString(), new UTF8Encoding(true));
                updated++;
            }

            ShowBalloon("导入成功", "已更新 " + updated + " 天的记录");
        }
        catch (Exception ex)
        {
            MessageBox.Show("导入失败：" + ex.Message);
        }
    }

    private string GetCellText(XmlNode cell)
    {
        XmlNode data = cell.SelectSingleNode("*[local-name()='Data']");
        return data != null ? (data.InnerText ?? "") : "";
    }

    private void ShowBalloon(string title, string msg)
    {
        try
        {
            if (trayIcon != null && trayIcon.Visible)
                trayIcon.ShowBalloonTip(3000, title, msg, ToolTipIcon.Info);
        }
        catch { }
    }

    // 后台提醒：超过 30 分钟没有更新记录，每半小时提醒一次
    private void CheckReminder()
    {
        if (locked)
        {
            // 已锁定视为无需提醒，顺延计时
            lastEditTime = DateTime.Now;
            return;
        }
        if (DateTime.Now - lastEditTime < TimeSpan.FromMinutes(30)) return;
        if (lastRemindTime != DateTime.MinValue && DateTime.Now - lastRemindTime < TimeSpan.FromMinutes(30)) return;

        lastRemindTime = DateTime.Now;
        ShowBalloon("工作记录提醒", "已超过 30 分钟没有更新记录，请补充当前时段内容");
    }

    // ---------- 界面 ----------
    private void BuildUi()
    {
        // 初始化复用字体（程序结束时统一释放）
        baseFont = new Font("Microsoft YaHei", 9F);
        headerFont = new Font("Microsoft YaHei", 10F, FontStyle.Bold);
        slotFont = new Font("Microsoft YaHei", 9F, FontStyle.Regular);
        slotFontBold = new Font("Microsoft YaHei", 9F, FontStyle.Bold);
        closeBtnFont = new Font("Microsoft YaHei", 11F, FontStyle.Bold);
        plusFont = new Font("Microsoft YaHei", 9F, FontStyle.Bold);

        this.FormBorderStyle = FormBorderStyle.None;
        this.TopMost = false;
        this.StartPosition = FormStartPosition.Manual;
        this.ShowInTaskbar = true;
        this.Text = "工作记录";
        this.Font = baseFont;
        this.Icon = CreateAppIcon();

        const int width = 400;
        const int rowH = 30;
        const int headerH = 40;
        const int timerH = 40;
        const int copyH = 34;
        const int sepH = 9;
        int sepCount = 4; // "08:00前"下方、12:00-13:30上下、18:00 上方
        int slotCount = slots.Count;
        Rectangle wa = Screen.PrimaryScreen.WorkingArea;
        int desiredH = headerH + 6 + slotCount * rowH + sepCount * sepH + 6 + copyH + timerH;
        int height = Math.Min(desiredH, wa.Height - 80);
        this.Size = new Size(width, height);
        this.Location = new Point(wa.Right - width - 16, wa.Top + 16);
        this.BackColor = Color.FromArgb(235, 245, 255);

        listPanel = new Panel();
        listPanel.Dock = DockStyle.Fill;
        listPanel.AutoScroll = true;
        listPanel.BackColor = this.BackColor;

        int y = 3;
        for (int si = 0; si < slots.Count; si++)
        {
            SlotInfo s = slots[si];
            // 午休时段（12:00-13:30）上下各加一条分隔线
            if (s.Key == "12:00-13:30") y = AddSeparatorLine(listPanel, y, width, si);
            // 18:00 起为下班后时段，上方加分隔线
            if (s.Key == "18:00-19:00") y = AddSeparatorLine(listPanel, y, width, si);
            y = AddSlotRow(listPanel, s.Key, y, rowH, width);
            // 08:00 前时段下方、午休时段下方加分隔线
            if (s.Key == "08:00前" || s.Key == "12:00-13:30") y = AddSeparatorLine(listPanel, y, width, si + 1);
        }

        Panel header = new Panel();
        header.Dock = DockStyle.Top;
        header.Height = headerH;
        header.BackColor = Color.FromArgb(70, 130, 200);
        header.MouseDown += DragStart;

        // 日期显示（点击弹出日历选择）
        dateLabel = new Label();
        dateLabel.Dock = DockStyle.Fill;
        dateLabel.TextAlign = ContentAlignment.MiddleLeft;
        dateLabel.Padding = new Padding(10, 0, 0, 0);
        dateLabel.Font = headerFont;
        dateLabel.ForeColor = Color.White;
        dateLabel.BackColor = Color.Transparent;
        dateLabel.Cursor = Cursors.Hand;
        dateLabel.MouseDown += delegate (object s, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) { dragStart = e.Location; isDragging = false; }
        };
        dateLabel.MouseMove += delegate (object s, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && !isDragging)
            {
                if (Math.Abs(e.X - dragStart.X) > 4 || Math.Abs(e.Y - dragStart.Y) > 4)
                {
                    isDragging = true;
                    DragStart(s, e);
                }
            }
        };
        dateLabel.MouseUp += delegate (object s, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && !isDragging) ShowDatePicker(dateLabel);
        };

        // 关闭按钮
        Button closeBtn = new Button();
        closeBtn.Text = "×";
        closeBtn.Width = 34;
        closeBtn.Dock = DockStyle.Right;
        closeBtn.FlatStyle = FlatStyle.Flat;
        closeBtn.FlatAppearance.BorderSize = 0;
        closeBtn.BackColor = Color.FromArgb(70, 130, 200);
        closeBtn.ForeColor = Color.White;
        closeBtn.Font = closeBtnFont;
        closeBtn.Click += delegate { this.Close(); };

        // 前一天 / 后一天 按钮
        Button prevBtn = new Button();
        prevBtn.Text = "◀";
        prevBtn.Width = 28;
        prevBtn.Dock = DockStyle.Right;
        prevBtn.FlatStyle = FlatStyle.Flat;
        prevBtn.FlatAppearance.BorderSize = 0;
        prevBtn.BackColor = Color.FromArgb(70, 130, 200);
        prevBtn.ForeColor = Color.White;
        prevBtn.Font = slotFontBold;
        prevBtn.Click += delegate { SaveDay(); LoadDay(currentDate.AddDays(-1)); HighlightCurrentSlot(); };

        Button nextBtn = new Button();
        nextBtn.Text = "▶";
        nextBtn.Width = 28;
        nextBtn.Dock = DockStyle.Right;
        nextBtn.FlatStyle = FlatStyle.Flat;
        nextBtn.FlatAppearance.BorderSize = 0;
        nextBtn.BackColor = Color.FromArgb(70, 130, 200);
        nextBtn.ForeColor = Color.White;
        nextBtn.Font = slotFontBold;
        nextBtn.Click += delegate { SaveDay(); LoadDay(currentDate.AddDays(1)); HighlightCurrentSlot(); };

        // 菜单按钮（集中其余功能）
        Button menuBtn = new Button();
        menuBtn.Text = "☰";
        menuBtn.Width = 34;
        menuBtn.Dock = DockStyle.Right;
        menuBtn.FlatStyle = FlatStyle.Flat;
        menuBtn.FlatAppearance.BorderSize = 0;
        menuBtn.BackColor = Color.FromArgb(70, 130, 200);
        menuBtn.ForeColor = Color.White;
        menuBtn.Font = closeBtnFont;
        menuBtn.Click += delegate { headerMenu.Show(menuBtn, new Point(0, menuBtn.Height)); };

        BuildHeaderMenu();

        // 锁定按钮（自绘锁图标）
        lockBtn = new Button();
        lockBtn.Text = "";
        lockBtn.Width = 34;
        lockBtn.Dock = DockStyle.Right;
        lockBtn.FlatStyle = FlatStyle.Flat;
        lockBtn.FlatAppearance.BorderSize = 0;
        lockBtn.BackColor = Color.FromArgb(70, 130, 200);
        lockBtn.Paint += delegate (object s, PaintEventArgs e)
        {
            DrawLockIcon(e.Graphics, lockBtn.ClientRectangle, locked);
        };
        lockBtn.Click += delegate { ToggleLock(); };

        // 观察模式按钮（自绘眼睛图标）
        observeBtn = new Button();
        observeBtn.Text = "";
        observeBtn.Width = 34;
        observeBtn.Dock = DockStyle.Right;
        observeBtn.FlatStyle = FlatStyle.Flat;
        observeBtn.FlatAppearance.BorderSize = 0;
        observeBtn.BackColor = Color.FromArgb(70, 130, 200);
        observeBtn.Paint += delegate (object s, PaintEventArgs e)
        {
            DrawEyeIcon(e.Graphics, observeBtn.ClientRectangle, observeMode);
        };
        observeBtn.Click += delegate { ToggleObserveMode(); };

        // 从右到左依次为 × 🔓 👁 ☰ ▶ ◀
        header.Controls.Add(dateLabel);
        header.Controls.Add(prevBtn);
        header.Controls.Add(nextBtn);
        header.Controls.Add(menuBtn);
        header.Controls.Add(observeBtn);
        header.Controls.Add(lockBtn);
        header.Controls.Add(closeBtn);

        this.Controls.Add(listPanel);
        this.Controls.Add(BuildCopyBar(width));
        this.Controls.Add(BuildTimerBar(width));
        this.Controls.Add(header);

        // 悬停提示
        toolTip = new ToolTip();
        toolTip.InitialDelay = 300;
        UpdateLockTip();
        UpdateObserveTip();
        foreach (var kv in plusButtons) toolTip.SetToolTip(kv.Value, "写备注");

        BuildTray();
        this.KeyPreview = true;
        this.KeyDown += OnKeyDown;
    }

    // 时间槽下方、计时器上方的自动复制条
    private Panel BuildCopyBar(int width)
    {
        Panel bar = new Panel();
        bar.Dock = DockStyle.Bottom;
        bar.Height = 34;
        bar.BackColor = Color.FromArgb(235, 245, 255);

        Button copyBtn = new Button();
        copyBtn.Text = "自动复制";
        copyBtn.Bounds = new Rectangle(10, 5, 90, 24);
        copyBtn.FlatStyle = FlatStyle.Flat;
        copyBtn.FlatAppearance.BorderColor = Color.FromArgb(70, 130, 200);
        copyBtn.BackColor = Color.FromArgb(70, 130, 200);
        copyBtn.ForeColor = Color.White;
        copyBtn.Font = slotFont;
        copyBtn.Click += delegate { AutoCopyForward(); };
        bar.Controls.Add(copyBtn);

        Button reviewBtn = new Button();
        reviewBtn.Text = "复盘";
        reviewBtn.Bounds = new Rectangle(108, 5, 70, 24);
        reviewBtn.FlatStyle = FlatStyle.Flat;
        reviewBtn.FlatAppearance.BorderColor = Color.FromArgb(70, 130, 200);
        reviewBtn.BackColor = Color.FromArgb(70, 130, 200);
        reviewBtn.ForeColor = Color.White;
        reviewBtn.Font = slotFont;
        reviewBtn.Click += delegate { ShowReview(); };
        bar.Controls.Add(reviewBtn);

        return bar;
    }

    // ---------- 复盘分析 ----------
    private void ShowReview()
    {
        Form f = new Form();
        f.Text = "时间分析复盘";
        f.Icon = this.Icon;
        f.ShowIcon = true;
        f.Size = new Size(640, 720);
        f.MinimumSize = new Size(480, 400);
        f.StartPosition = FormStartPosition.CenterParent;
        f.MinimizeBox = false;
        f.BackColor = Color.FromArgb(245, 250, 255);
        f.Font = baseFont;

        Panel rangeBar = new Panel();
        rangeBar.Dock = DockStyle.Top;
        rangeBar.Height = 38;
        rangeBar.BackColor = Color.FromArgb(235, 245, 255);

        FlowLayoutPanel flow = new FlowLayoutPanel();
        flow.Dock = DockStyle.Fill;
        flow.FlowDirection = FlowDirection.LeftToRight;
        flow.WrapContents = false;
        flow.Padding = new Padding(8, 6, 8, 6);
        rangeBar.Controls.Add(flow);

        Panel customBar = new Panel();
        customBar.Dock = DockStyle.Top;
        customBar.Height = 34;
        customBar.BackColor = Color.FromArgb(245, 250, 255);
        customBar.Visible = false;

        DateTime today = DateTime.Now.Date;

        DateTimePicker dtpFrom = new DateTimePicker();
        dtpFrom.Format = DateTimePickerFormat.Custom;
        dtpFrom.CustomFormat = "yyyy-MM-dd";
        dtpFrom.Bounds = new Rectangle(10, 5, 112, 24);
        dtpFrom.Value = today.AddDays(-29);

        Label lbTo = new Label();
        lbTo.Text = "至";
        lbTo.Bounds = new Rectangle(128, 10, 18, 20);

        DateTimePicker dtpTo = new DateTimePicker();
        dtpTo.Format = DateTimePickerFormat.Custom;
        dtpTo.CustomFormat = "yyyy-MM-dd";
        dtpTo.Bounds = new Rectangle(152, 5, 112, 24);
        dtpTo.Value = today;

        customBar.Controls.Add(dtpFrom);
        customBar.Controls.Add(lbTo);
        customBar.Controls.Add(dtpTo);

        RichTextBox rtb = new RichTextBox();
        rtb.Dock = DockStyle.Fill;
        rtb.ReadOnly = true;
        rtb.BackColor = Color.White;
        rtb.BorderStyle = BorderStyle.None;
        rtb.WordWrap = true;

        f.Controls.Add(rtb);
        f.Controls.Add(customBar);
        f.Controls.Add(rangeBar);

        string[] rangeNames = new string[] {
            "近7天", "近30天", "近半年", "近1年",
            "本月内", "本季度内", "半年内", "本年内", "自定义" };
        int sel = 1;
        Button[] btns = new Button[rangeNames.Length];

        Action applyStyle = delegate
        {
            for (int i = 0; i < btns.Length; i++)
            {
                bool on = (i == sel);
                btns[i].BackColor = on ? Color.FromArgb(70, 130, 200) : Color.White;
                btns[i].ForeColor = on ? Color.White : Color.FromArgb(50, 80, 130);
            }
            customBar.Visible = (sel == rangeNames.Length - 1);
        };

        Action render = delegate
        {
            applyStyle();
            DateTime from, to;
            GetReviewRange(sel, dtpFrom.Value, dtpTo.Value, out from, out to);
            BuildReviewReport(rtb, from, to);
        };

        for (int i = 0; i < rangeNames.Length; i++)
        {
            int idx = i;
            Button b = new Button();
            b.Text = rangeNames[i];
            b.Size = new Size(62, 26);
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = Color.FromArgb(70, 130, 200);
            b.FlatAppearance.BorderSize = 1;
            b.Font = slotFont;
            b.Margin = new Padding(0, 0, 4, 0);
            b.Click += delegate { sel = idx; render(); };
            btns[i] = b;
            flow.Controls.Add(b);
        }

        dtpFrom.ValueChanged += delegate { if (sel == rangeNames.Length - 1) render(); };
        dtpTo.ValueChanged += delegate { if (sel == rangeNames.Length - 1) render(); };

        render();

        f.Show(this);
    }

    private void GetReviewRange(int idx, DateTime custFrom, DateTime custTo,
        out DateTime from, out DateTime to)
    {
        DateTime today = DateTime.Now.Date;
        to = today;
        switch (idx)
        {
            case 0: from = today.AddDays(-6); break;
            case 1: from = today.AddDays(-29); break;
            case 2: from = today.AddMonths(-6).AddDays(1); break;
            case 3: from = today.AddYears(-1).AddDays(1); break;
            case 4: from = new DateTime(today.Year, today.Month, 1); break;
            case 5:
                int qm = (today.Month - 1) / 3 * 3 + 1;
                from = new DateTime(today.Year, qm, 1);
                break;
            case 6:
                from = today.Month >= 7
                    ? new DateTime(today.Year, 7, 1)
                    : new DateTime(today.Year, 1, 1);
                break;
            case 7: from = new DateTime(today.Year, 1, 1); break;
            default:
                from = custFrom.Date;
                to = custTo.Date;
                if (to < from) { DateTime tmp = from; from = to; to = tmp; }
                break;
        }
        if (from > to) { DateTime tmp = from; from = to; to = tmp; }
    }

    // 解析单日记录文件为 内容/标签/备注 三个映射
    private void ParseRecordFile(string file,
        Dictionary<string, string> contents,
        Dictionary<string, string> tagMap,
        Dictionary<string, string> noteMap)
    {
        string lastKey = null;
        foreach (string line in File.ReadAllLines(file, Encoding.UTF8))
        {
            string head = line.TrimStart();
            if (head.StartsWith("备注：") && lastKey != null)
            {
                noteMap[lastKey] = head.Substring(3).Trim();
                continue;
            }

            string t = line.Trim();
            if (!t.StartsWith("- ")) continue;
            string rest = t.Substring(2);
            int sp = rest.IndexOf(' ');
            string key = sp > 0 ? rest.Substring(0, sp) : rest;
            string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
            lastKey = key;

            string tag = "";
            string content = body;
            if (body.StartsWith("["))
            {
                int ci = body.IndexOf(']');
                if (ci > 0)
                {
                    tag = body.Substring(1, ci - 1);
                    content = ci + 1 < body.Length ? body.Substring(ci + 1).TrimStart() : "";
                }
            }
            contents[key] = content;
            tagMap[key] = tag;
        }
    }

    private static string FmtDuration(int mins)
    {
        if (mins < 0) mins = 0;
        return (mins / 60) + "小时" + (mins % 60) + "分钟";
    }

    private void AppendReviewLine(RichTextBox rtb, string text, bool bold, float size, Color color)
    {
        rtb.SelectionStart = rtb.TextLength;
        rtb.SelectionLength = 0;
        rtb.SelectionFont = new Font("Microsoft YaHei", size,
            bold ? FontStyle.Bold : FontStyle.Regular);
        rtb.SelectionColor = color;
        rtb.AppendText(text + "\n");
    }

    private void BuildReviewReport(RichTextBox rtb, DateTime from, DateTime to)
    {
        int totalMin = 0;
        int records = 0;
        int activeDays = 0;
        Dictionary<string, int> tagMin = new Dictionary<string, int>();

        for (DateTime d = from; d <= to; d = d.AddDays(1))
        {
            string file = Path.Combine(RecordsDir, d.ToString("yyyy-MM-dd") + ".md");
            if (!File.Exists(file)) continue;

            Dictionary<string, string> contents = new Dictionary<string, string>();
            Dictionary<string, string> tagMap = new Dictionary<string, string>();
            Dictionary<string, string> noteMap = new Dictionary<string, string>();
            try { ParseRecordFile(file, contents, tagMap, noteMap); }
            catch { continue; }

            bool dayHas = false;
            foreach (SlotInfo s in slots)
            {
                string c, t, n;
                contents.TryGetValue(s.Key, out c);
                tagMap.TryGetValue(s.Key, out t);
                noteMap.TryGetValue(s.Key, out n);

                bool has = (c != null && c.Trim().Length > 0)
                        || (t != null && t.Trim().Length > 0)
                        || (n != null && n.Trim().Length > 0);
                if (!has) continue;

                int dur = s.EndMin - s.StartMin;
                // 8点前、22点后为弹性时段，有记录时统一按 2 小时计
                if (s.Key == "08:00前" || s.Key == "22:00后") dur = 120;
                totalMin += dur;
                records++;
                dayHas = true;

                string tag = (t == null || t.Trim().Length == 0) ? "未分类" : t.Trim();
                int cur;
                tagMin.TryGetValue(tag, out cur);
                tagMin[tag] = cur + dur;
            }
            if (dayHas) activeDays++;
        }

        Color titleColor = Color.FromArgb(30, 60, 110);
        Color bodyColor = Color.FromArgb(60, 60, 60);
        const float bodySize = 10.5f;

        rtb.Clear();
        AppendReviewLine(rtb, "时间分析报告 - "
            + from.ToString("yyyy-MM-dd") + " 至 " + to.ToString("yyyy-MM-dd"),
            true, 13.5f, titleColor);
        rtb.AppendText("\n");

        AppendReviewLine(rtb, "总览", true, 12f, titleColor);
        AppendReviewLine(rtb, "- 累计记录：" + FmtDuration(totalMin), false, bodySize, bodyColor);
        AppendReviewLine(rtb, "- 记录条数：" + records + "条", false, bodySize, bodyColor);
        AppendReviewLine(rtb, "- 活跃天数：" + activeDays + " 天", false, bodySize, bodyColor);
        int avg = activeDays > 0 ? (int)Math.Round((double)totalMin / activeDays) : 0;
        AppendReviewLine(rtb, "- 日均投入：" + FmtDuration(avg), false, bodySize, bodyColor);
        rtb.AppendText("\n");

        AppendReviewLine(rtb, "任务投入", true, 12f, titleColor);

        if (records == 0)
        {
            AppendReviewLine(rtb, "- 该时间段内没有记录", false, bodySize, bodyColor);
        }
        else
        {
            List<KeyValuePair<string, int>> list =
                new List<KeyValuePair<string, int>>(tagMin);
            list.Sort(delegate (KeyValuePair<string, int> a, KeyValuePair<string, int> b)
            {
                return b.Value.CompareTo(a.Value);
            });

            foreach (KeyValuePair<string, int> kv in list)
            {
                double pct = totalMin > 0 ? kv.Value * 100.0 / totalMin : 0;
                AppendReviewLine(rtb, "- " + kv.Key + "：合计" + FmtDuration(kv.Value)
                    + "，占比" + pct.ToString("0.#") + "%；",
                    false, bodySize, bodyColor);
            }
        }

        rtb.AppendText("\n");
        AppendReviewLine(rtb, "统计口径：有记录（内容、标签或备注任一非空）的时段按整段时长累加；8点前、22点后时段有记录时按 2 小时计。",
            false, 9f, Color.FromArgb(130, 130, 130));
    }

    // 自动复制：8:30-12:00、13:30-18:00 范围内的空时段沿用上一个时段的内容
    private void AutoCopyForward()
    {
        if (locked)
        {
            MessageBox.Show("已锁定，请先解锁后再自动复制", "自动复制", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        int changed = AutoCopyRange(8 * 60 + 30, 12 * 60) + AutoCopyRange(13 * 60 + 30, 18 * 60);
        if (changed > 0)
        {
            SaveDay();
            if (trayIcon != null && trayIcon.Visible)
                trayIcon.ShowBalloonTip(2000, "自动复制完成", "已填充 " + changed + " 个时段", ToolTipIcon.Info);
        }
        else
        {
            MessageBox.Show("没有可复制的内容", "自动复制", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private int AutoCopyRange(int fromMin, int toMin)
    {
        int changed = 0;
        bool prevLoading = loading;
        loading = true; // 批量填充期间不逐字触发保存
        try
        {
            for (int i = 1; i < slots.Count; i++)
            {
                SlotInfo s = slots[i];
                if (s.StartMin < fromMin || s.EndMin > toMin) continue;

                TextBox tb = boxes[s.Key];
                if (tb == null || tb.Text.Trim().Length > 0) continue;

                SlotInfo prev = slots[i - 1];
                // 午休槽（12:00-13:30）不参与任何操作，也不作为复制源
                if (prev.Key == "12:00-13:30") continue;
                TextBox ptb = boxes[prev.Key];
                if (ptb == null || ptb.Text.Trim().Length == 0) continue; // 前一个槽也没内容则不更新

                tb.Text = ptb.Text;

                ComboBox cb = tagBoxes[s.Key];
                ComboBox pcb = tagBoxes[prev.Key];
                if (cb != null && pcb != null)
                {
                    string curTag = cb.SelectedItem as string;
                    string prevTag = pcb.SelectedItem as string;
                    if (string.IsNullOrEmpty(curTag) && !string.IsNullOrEmpty(prevTag))
                        cb.SelectedItem = prevTag;
                }
                changed++;
            }
        }
        finally
        {
            loading = prevLoading;
        }
        return changed;
    }

    // 底部计时器条
    private Panel BuildTimerBar(int width)
    {
        Panel bar = new Panel();
        bar.Dock = DockStyle.Bottom;
        bar.Height = 40;
        bar.BackColor = Color.FromArgb(235, 245, 255);
        bar.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(Color.FromArgb(70, 130, 200)))
                e.Graphics.DrawLine(p, 0, 0, bar.Width, 0);
        };

        timerTaskBox = new TextBox();
        timerTaskBox.Bounds = new Rectangle(8, 8, 148, 24);
        timerTaskBox.BorderStyle = BorderStyle.FixedSingle;

        timerTagBox = new ComboBox();
        timerTagBox.Bounds = new Rectangle(162, 8, 72, 24);
        timerTagBox.DropDownStyle = ComboBoxStyle.DropDownList;
        timerTagBox.FlatStyle = FlatStyle.Flat;
        timerTagBox.Font = slotFont;
        FillTagCombo(timerTagBox, null);

        timerElapsedLabel = new Label();
        timerElapsedLabel.Bounds = new Rectangle(238, 11, 60, 20);
        timerElapsedLabel.Text = "00:00:00";
        timerElapsedLabel.ForeColor = Color.FromArgb(70, 130, 200);
        timerElapsedLabel.Font = slotFontBold;
        timerElapsedLabel.TextAlign = ContentAlignment.MiddleCenter;

        timerBtn = new Button();
        timerBtn.Text = "开始";
        timerBtn.Bounds = new Rectangle(300, 7, 92, 26);
        timerBtn.FlatStyle = FlatStyle.Flat;
        timerBtn.FlatAppearance.BorderColor = Color.FromArgb(70, 130, 200);
        timerBtn.BackColor = Color.FromArgb(70, 130, 200);
        timerBtn.ForeColor = Color.White;
        timerBtn.Font = slotFont;
        timerBtn.Click += delegate { ToggleTimer(); };

        bar.Controls.Add(timerTaskBox);
        bar.Controls.Add(timerTagBox);
        bar.Controls.Add(timerElapsedLabel);
        bar.Controls.Add(timerBtn);

        string cue = "\u8BA1\u65F6\u4EFB\u52A1\u540D\u79F0\u2026";
        timerTaskBox.HandleCreated += delegate { SendMessageStr(timerTaskBox.Handle, EM_SETCUEBANNER, 0, cue); };
        if (timerTaskBox.IsHandleCreated) SendMessageStr(timerTaskBox.Handle, EM_SETCUEBANNER, 0, cue);

        return bar;
    }

    // ---------- 计时器 ----------
    private void ToggleTimer()
    {
        if (!timerRunning)
        {
            string name = timerTaskBox.Text.Trim();
            if (name.Length == 0)
            {
                MessageBox.Show("请先填写计时任务名称", "计时器", MessageBoxButtons.OK, MessageBoxIcon.Information);
                timerTaskBox.Focus();
                return;
            }
            timerTaskName = name;
            timerTaskTag = (timerTagBox.SelectedItem as string) ?? "";
            timerStart = DateTime.Now;
            timerRunning = true;
            timerBtn.Text = "结束";
            timerBtn.BackColor = Color.FromArgb(200, 80, 60);
            timerElapsedLabel.Text = "00:00:00";

            if (timerTick == null)
            {
                timerTick = new System.Windows.Forms.Timer();
                timerTick.Interval = 1000;
                timerTick.Tick += delegate { UpdateTimerElapsed(); };
            }
            timerTick.Start();
        }
        else
        {
            timerRunning = false;
            if (timerTick != null) timerTick.Stop();
            timerBtn.Text = "开始";
            timerBtn.BackColor = Color.FromArgb(70, 130, 200);
            FinishTimer(DateTime.Now);
            timerTaskBox.Text = "";
        }
    }

    private void UpdateTimerElapsed()
    {
        TimeSpan ts = DateTime.Now - timerStart;
        if (ts.TotalHours >= 1)
            timerElapsedLabel.Text = string.Format("{0:D2}:{1:D2}:{2:D2}", (int)ts.TotalHours, ts.Minutes, ts.Seconds);
        else
            timerElapsedLabel.Text = string.Format("00:{0:D2}:{1:D2}", ts.Minutes, ts.Seconds);
    }

    private void FinishTimer(DateTime end)
    {
        DateTime start = timerStart;
        string name = timerTaskName;
        string tag = timerTaskTag;
        if (end <= start) return;

        if (start.Date == end.Date)
        {
            ApplyTimerRange(start.Date, start.Hour * 60 + start.Minute, end.Hour * 60 + end.Minute, name, tag);
        }
        else
        {
            // 跨天：拆成两段分别写入
            ApplyTimerRange(start.Date, start.Hour * 60 + start.Minute, 24 * 60, name, tag);
            ApplyTimerRange(end.Date, 0, end.Hour * 60 + end.Minute, name, tag);
        }

        if (currentDate == start.Date || currentDate == end.Date)
        {
            dirty = true;
            SaveDay();
        }
        ShowBalloon("计时结束", "已将「" + name + "」写入对应时段");
    }

    // 把计时区间写入与它有交集的所有时段
    private void ApplyTimerRange(DateTime date, int startMin, int endMin, string name, string tag)
    {
        if (endMin <= startMin) return;
        List<string> affected = new List<string>();
        foreach (var s in slots)
            if (s.StartMin < endMin && s.EndMin > startMin) affected.Add(s.Key);
        if (affected.Count == 0) return;

        if (date == currentDate)
        {
            foreach (string key in affected)
            {
                string existing = boxes[key].Text.Trim();
                boxes[key].Text = existing.Length > 0 ? existing + "，" + name : name;
                if (!string.IsNullOrEmpty(tag) && tagBoxes[key].Items.Contains(tag))
                    tagBoxes[key].SelectedItem = tag;
            }
            return;
        }

        // 非当前显示日期：直接更新对应的记录文件
        string file = Path.Combine(RecordsDir, date.ToString("yyyy-MM-dd") + ".md");
        Dictionary<string, string[]> data = new Dictionary<string, string[]>();
        if (File.Exists(file))
        {
            foreach (string line in File.ReadAllLines(file, Encoding.UTF8))
            {
                string t = line.Trim();
                if (!t.StartsWith("- ")) continue;
                string rest = t.Substring(2);
                int sp = rest.IndexOf(' ');
                string key = sp > 0 ? rest.Substring(0, sp) : rest;
                if (!boxes.ContainsKey(key)) continue;
                string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
                string tg = "";
                string content = body;
                if (body.StartsWith("["))
                {
                    int closeIdx = body.IndexOf(']');
                    if (closeIdx > 0)
                    {
                        tg = body.Substring(1, closeIdx - 1);
                        content = closeIdx + 1 < body.Length ? body.Substring(closeIdx + 1).TrimStart() : "";
                    }
                }
                data[key] = new string[] { tg, content };
            }
        }

        foreach (string key in affected)
        {
            string[] cur;
            if (!data.TryGetValue(key, out cur)) cur = new string[] { "", "" };
            string content = cur[1].Length > 0 ? cur[1] + "，" + name : name;
            string tg = string.IsNullOrEmpty(tag) ? cur[0] : tag;
            data[key] = new string[] { tg, content };
        }

        StringBuilder sb = new StringBuilder();
        sb.AppendLine("# " + date.ToString("yyyy-MM-dd") + " " + WeekdayCn(date) + " 工作记录");
        sb.AppendLine();
        foreach (var s in slots)
        {
            string[] cur;
            if (!data.TryGetValue(s.Key, out cur)) continue;
            string tg = cur[0];
            string content = cur[1];
            if (content.Length == 0 && tg.Length == 0) continue;
            sb.AppendLine("- " + s.Key + " " + (tg.Length > 0 ? "[" + tg + "] " : "") + content);
        }
        File.WriteAllText(file, sb.ToString(), new UTF8Encoding(true));
    }

    private void BuildHeaderMenu()
    {
        headerMenu = new ContextMenuStrip();
        headerMenu.Font = baseFont;
        headerMenu.RenderMode = ToolStripRenderMode.Professional;

        ToolStripMenuItem todayItem = new ToolStripMenuItem("回到今天");
        todayItem.Click += delegate { SaveDay(); LoadDay(DateTime.Now.Date); HighlightCurrentSlot(); ScrollToCurrentSlot(); };
        headerMenu.Items.Add(todayItem);

        headerMenu.Items.Add(new ToolStripSeparator());

        ToolStripMenuItem tagItem = new ToolStripMenuItem("标签管理");
        tagItem.Click += delegate { ShowTagManager(); };
        headerMenu.Items.Add(tagItem);

        ToolStripMenuItem exportItem = new ToolStripMenuItem("导出 Excel");
        exportItem.Click += delegate { SaveDay(); ExportExcel(); };
        headerMenu.Items.Add(exportItem);

        ToolStripMenuItem importItem = new ToolStripMenuItem("导入 Excel");
        importItem.Click += delegate { SaveDay(); ImportExcel(); LoadDay(currentDate); };
        headerMenu.Items.Add(importItem);

        headerMenu.Items.Add(new ToolStripSeparator());

        ToolStripMenuItem folderItem = new ToolStripMenuItem("打开记录文件夹");
        folderItem.Click += delegate { System.Diagnostics.Process.Start("explorer.exe", RecordsDir); };
        headerMenu.Items.Add(folderItem);
    }

    private void ShowDatePicker(Control anchor)
    {
        MonthCalendar cal = new MonthCalendar();
        cal.FirstDayOfWeek = Day.Monday;
        cal.MaxSelectionCount = 1;
        cal.SelectionStart = currentDate;
        cal.TodayDate = DateTime.Now.Date;
        cal.ShowToday = true;
        cal.ShowTodayCircle = true;

        ToolStripControlHost host = new ToolStripControlHost(cal);
        host.Margin = Padding.Empty;
        host.Padding = Padding.Empty;
        host.AutoSize = false;
        host.Size = cal.Size;

        ToolStripDropDown dropDown = new ToolStripDropDown();
        dropDown.Padding = Padding.Empty;
        dropDown.Margin = Padding.Empty;
        dropDown.Items.Add(host);

        cal.DateSelected += delegate
        {
            SaveDay();
            LoadDay(cal.SelectionStart.Date);
            HighlightCurrentSlot();
            dropDown.Close();
        };

        // 定位弹出位置：出现在组件左侧
        Point pt = anchor.PointToScreen(new Point(-cal.Width - 4, 0));
        Rectangle wa = Screen.PrimaryScreen.WorkingArea;
        if (pt.X < wa.Left) pt.X = wa.Left + 4;
        if (pt.Y + cal.Height > wa.Bottom) pt.Y = wa.Bottom - cal.Height - 4;
        if (pt.Y < wa.Top) pt.Y = wa.Top + 4;
        dropDown.Show(pt);
    }

    private void BuildTray()
    {
        trayMenu = new ContextMenuStrip();
        trayMenu.Items.Add("显示主窗口", null, delegate { ShowMainWindow(); });
        trayMenu.Items.Add("立即保存", null, delegate { SaveDay(); });
        trayMenu.Items.Add("打开记录文件夹", null, delegate { System.Diagnostics.Process.Start("explorer.exe", RecordsDir); });
        trayMenu.Items.Add("-");
        trayMenu.Items.Add("退出程序", null, delegate { ExitApplication(); });

        trayIcon = new NotifyIcon();
        trayIcon.Text = "工作记录";
        trayIcon.Icon = this.Icon;
        trayIcon.ContextMenuStrip = trayMenu;
        trayIcon.Visible = true;
        trayIcon.DoubleClick += delegate { ShowMainWindow(); };
    }

    private void ShowMainWindow()
    {
        this.Show();
        this.WindowState = FormWindowState.Normal;
        this.Activate();
    }

    private void OnKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Control && e.KeyCode == Keys.S) { SaveDay(); e.Handled = true; }
        else if (e.KeyCode == Keys.Escape) { this.Hide(); e.Handled = true; }
        else if (e.Control && e.KeyCode == Keys.Left) { SaveDay(); LoadDay(currentDate.AddDays(-1)); HighlightCurrentSlot(); e.Handled = true; }
        else if (e.Control && e.KeyCode == Keys.Right) { SaveDay(); LoadDay(currentDate.AddDays(1)); HighlightCurrentSlot(); e.Handled = true; }
    }

    private void ShowTagManager()
    {
        Form dlg = new Form();
        dlg.Text = "标签管理";
        dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
        dlg.StartPosition = FormStartPosition.CenterParent;
        dlg.MaximizeBox = false;
        dlg.MinimizeBox = false;
        dlg.ClientSize = new Size(260, 320);
        dlg.Font = baseFont;

        ListBox lb = new ListBox();
        lb.Bounds = new Rectangle(10, 10, 240, 200);
        foreach (string t in tags) lb.Items.Add(t);

        TextBox tb = new TextBox();
        tb.Bounds = new Rectangle(10, 220, 160, 24);

        Button addBtn = new Button();
        addBtn.Text = "添加";
        addBtn.Bounds = new Rectangle(180, 220, 70, 24);
        addBtn.Click += delegate
        {
            string v = tb.Text.Trim();
            if (v.Length == 0) return;
            if (tags.Contains(v)) { MessageBox.Show("标签已存在"); return; }
            tags.Add(v);
            lb.Items.Add(v);
            tb.Text = "";
            // 立即生效：保存并同步到所有时段与计时器的下拉框
            SaveTags();
            RefreshTagBoxes();
        };

        Button delBtn = new Button();
        delBtn.Text = "删除选中";
        delBtn.Bounds = new Rectangle(10, 256, 100, 24);
        delBtn.Click += delegate
        {
            if (lb.SelectedIndex >= 0)
            {
                string v = (string)lb.SelectedItem;
                tags.Remove(v);
                lb.Items.RemoveAt(lb.SelectedIndex);
                // 立即生效：保存并同步到所有时段与计时器的下拉框
                SaveTags();
                RefreshTagBoxes();
            }
        };

        Button okBtn = new Button();
        okBtn.Text = "确定";
        okBtn.Bounds = new Rectangle(180, 286, 70, 26);
        okBtn.DialogResult = DialogResult.OK;

        dlg.Controls.Add(lb);
        dlg.Controls.Add(tb);
        dlg.Controls.Add(addBtn);
        dlg.Controls.Add(delBtn);
        dlg.Controls.Add(okBtn);
        dlg.AcceptButton = addBtn;

        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            SaveTags();
            RefreshTagBoxes();
        }
        else
        {
            // 即使用右上角关闭，也兜底同步一次
            SaveTags();
            RefreshTagBoxes();
        }
    }

    // 统一填充标签下拉框（手动时段与计时器共用同一套标签）
    private void FillTagCombo(ComboBox cb, string preserve)
    {
        cb.BeginUpdate();
        cb.Items.Clear();
        cb.Items.Add("");
        foreach (string tag in tags) cb.Items.Add(tag);
        // 已被删除但仍在使用中的标签临时保留，避免当前记录标签丢失
        if (!string.IsNullOrEmpty(preserve) && !cb.Items.Contains(preserve))
            cb.Items.Add(preserve);
        if (preserve != null && cb.Items.Contains(preserve)) cb.SelectedItem = preserve;
        else cb.SelectedIndex = 0;
        cb.EndUpdate();
    }

    private void RefreshTagBoxes()
    {
        bool prevLoading = loading;
        loading = true; // 重建下拉项时不触发 dirty，避免保存中间状态
        try
        {
            foreach (ComboBox cb in tagBoxes.Values)
                FillTagCombo(cb, cb.SelectedItem as string);

            if (timerTagBox != null)
                FillTagCombo(timerTagBox, timerTagBox.SelectedItem as string);
        }
        finally
        {
            loading = prevLoading;
        }
    }

    // 时段之间的分隔线（用于区分工作时段与早晚时段）
    private int AddSeparatorLine(Panel parent, int y, int width, int position)
    {
        Panel line = new Panel();
        line.Bounds = new Rectangle(10, y + 4, width - 20, 1);
        line.BackColor = Color.FromArgb(130, 170, 220);
        parent.Controls.Add(line);
        separators.Add(line);
        separatorPos.Add(position);
        return y + 9;
    }

    private int AddSlotRow(Panel parent, string key, int y, int rowH, int width)
    {
        Panel row = new Panel();
        row.Bounds = new Rectangle(0, y, width, rowH);
        row.BackColor = Color.FromArgb(235, 245, 255);

        Label lb = new Label();
        lb.Text = key;
        lb.Bounds = new Rectangle(8, 6, 84, 20);
        lb.ForeColor = Color.FromArgb(50, 80, 130);
        lb.BackColor = Color.Transparent;
        lb.Font = slotFont;

        // 小加号：展开/收起本时段备注（用 Label 避免夺取焦点导致收起后立即重开）
        Label plus = new Label();
        plus.Text = "+";
        plus.Bounds = new Rectangle(92, 6, 18, 18);
        plus.TextAlign = ContentAlignment.MiddleCenter;
        plus.BorderStyle = BorderStyle.FixedSingle;
        plus.BackColor = Color.FromArgb(235, 245, 255);
        plus.ForeColor = Color.FromArgb(70, 130, 200);
        plus.Font = plusFont;
        plus.Cursor = Cursors.Hand;
        string noteKey = key;
        plus.Click += delegate { ToggleNote(noteKey); };

        TextBox nb = new TextBox();
        nb.BorderStyle = BorderStyle.FixedSingle;
        nb.BackColor = Color.White;
        nb.Visible = false;
        nb.Multiline = true;
        nb.ScrollBars = ScrollBars.Vertical;
        nb.Bounds = new Rectangle(112, rowH + 2, width - 128, 44);
        nb.Font = slotFont;
        nb.Leave += delegate { SaveNote(noteKey); };
        nb.KeyDown += delegate (object s, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; SaveNote(noteKey); }
        };
        string noteCue = "\u5907\u6CE8\u2026";
        nb.HandleCreated += delegate { SendMessageStr(nb.Handle, EM_SETCUEBANNER, 0, noteCue); };

        TextBox tb = new TextBox();
        tb.Bounds = new Rectangle(112, 3, width - 194, 24);
        tb.BorderStyle = BorderStyle.FixedSingle;
        tb.BackColor = Color.White;
        tb.TextChanged += delegate { if (!loading) { dirty = true; lastEditTime = DateTime.Now; } };

        ComboBox cb = new ComboBox();
        cb.Bounds = new Rectangle(width - 78, 3, 70, 24);
        cb.DropDownStyle = ComboBoxStyle.DropDownList;
        cb.FlatStyle = FlatStyle.Flat;
        cb.Font = slotFont;
        FillTagCombo(cb, null); // 第一项为"无标签"
        cb.SelectedIndexChanged += delegate { if (!loading) dirty = true; };

        row.Controls.Add(lb);
        row.Controls.Add(plus);
        row.Controls.Add(nb);
        row.Controls.Add(tb);
        row.Controls.Add(cb);
        parent.Controls.Add(row);
        boxes[key] = tb;
        slotLabels[key] = lb;
        tagBoxes[key] = cb;
        rowPanels[key] = row;
        noteBoxes[key] = nb;
        plusButtons[key] = plus;

        // 使用 Unicode 转义序列，避免源文件编码导致占位符乱码
        string cue = "\u8FD9\u534A\u5C0F\u65F6\u505A\u4E86\u4EC0\u4E48\u2026";
        tb.HandleCreated += delegate { SendMessageStr(tb.Handle, EM_SETCUEBANNER, 0, cue); };
        if (tb.IsHandleCreated) SendMessageStr(tb.Handle, EM_SETCUEBANNER, 0, cue);

        return y + rowH;
    }

    // ---------- 时段备注 ----------
    private void ToggleNote(string key)
    {
        if (locked || collapsingNote) return;
        TextBox nb = noteBoxes[key];
        if (nb == null) return;
        if (nb.Visible) SaveNote(key); // 已展开则保存并收起
        else ShowNote(key);
    }

    private void ShowNote(string key)
    {
        if (locked || collapsingNote) return;
        Panel row = rowPanels[key];
        TextBox nb = noteBoxes[key];
        if (row == null || nb == null || nb.Visible) return;

        row.Height += 50;
        string existing;
        nb.Text = notes.TryGetValue(key, out existing) ? existing : "";
        nb.Visible = true;
        nb.BackColor = Color.White;
        Label plus = plusButtons[key];
        if (plus != null) plus.Text = "\u2212"; // 减号
        ShiftRowsBelow(key, 50);
        nb.Focus();
        nb.SelectionStart = nb.Text.Length;
    }

    private void SaveNote(string key)
    {
        if (collapsingNote) return;
        TextBox nb = noteBoxes[key];
        if (nb == null || !nb.Visible) return;

        string v = nb.Text.Trim();
        notes[key] = v;
        CollapseNote(key);

        dirty = true;
        SaveDay();
    }

    private void CollapseNote(string key)
    {
        Panel row = rowPanels[key];
        TextBox nb = noteBoxes[key];
        if (row == null || nb == null || !nb.Visible) return;

        collapsingNote = true;
        try
        {
            nb.Visible = false;
            row.Height -= 50;
            Label plus = plusButtons[key];
            if (plus != null) plus.Text = "+";
            ShiftRowsBelow(key, -50);
        }
        finally
        {
            collapsingNote = false;
        }
    }

    // 收起全部已展开的备注（保存内容）
    private void CollapseAllNotes()
    {
        List<string> keys = new List<string>(noteBoxes.Keys);
        foreach (string key in keys)
        {
            TextBox nb = noteBoxes[key];
            if (nb != null && nb.Visible) SaveNote(key);
        }
    }

    // 展开/收起备注时，同步移动其后的时间槽，避免重叠
    private void ShiftRowsBelow(string key, int delta)
    {
        int idx = -1;
        for (int i = 0; i < slots.Count; i++)
            if (slots[i].Key == key) { idx = i; break; }
        if (idx < 0) return;

        for (int i = idx + 1; i < slots.Count; i++)
        {
            Panel r = rowPanels[slots[i].Key];
            if (r != null) r.Top += delta;
        }
        // 分隔线随其后内容一起移动，避免错位
        for (int j = 0; j < separators.Count; j++)
            if (separatorPos[j] > idx) separators[j].Top += delta;
    }

    private void DragStart(object sender, MouseEventArgs e)
    {
        if (e.Button == MouseButtons.Left)
        {
            ReleaseCapture();
            SendMessage(this.Handle, WM_NCLBUTTONDOWN, HTCAPTION, 0);
        }
    }

    // ---------- 数据 ----------
    private string WeekdayCn(DateTime d)
    {
        string[] names = { "周日", "周一", "周二", "周三", "周四", "周五", "周六" };
        return names[(int)d.DayOfWeek];
    }

    private void LoadDay(DateTime date)
    {
        loading = true;
        currentDate = date;
        currentFile = Path.Combine(RecordsDir, date.ToString("yyyy-MM-dd") + ".md");
        string todayMark = (date == DateTime.Now.Date) ? "（今天）" : "";
        dateLabel.Text = date.ToString("yyyy-MM-dd ") + WeekdayCn(date) + todayMark;
        foreach (TextBox tb in boxes.Values) tb.Text = "";
        foreach (ComboBox cb in tagBoxes.Values) cb.SelectedIndex = 0;
        // 复位备注：全部收起并清空
        foreach (string key in slotKeys) CollapseNote(key);
        foreach (TextBox nb in noteBoxes.Values) nb.Text = "";
        notes.Clear();

        if (File.Exists(currentFile))
        {
            string lastKey = null;
            foreach (string line in File.ReadAllLines(currentFile, Encoding.UTF8))
            {
                string head = line.TrimStart();
                // 备注行：紧跟所属时段行，格式 "  备注：xxx"
                if (head.StartsWith("备注：") && lastKey != null)
                {
                    notes[lastKey] = head.Substring(3).Trim();
                    continue;
                }

                string t = line.Trim();
                if (!t.StartsWith("- ")) continue;
                string rest = t.Substring(2);
                // 以第一个空格分隔 key 与内容（key 长度可变）
                int sp = rest.IndexOf(' ');
                string key = sp > 0 ? rest.Substring(0, sp) : rest;
                if (!boxes.ContainsKey(key)) continue;
                lastKey = key;

                string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
                // 解析标签：格式为 "- KEY [标签] 内容"
                string tag = "";
                string content = body;
                if (body.StartsWith("["))
                {
                    int closeIdx = body.IndexOf(']');
                    if (closeIdx > 0)
                    {
                        tag = body.Substring(1, closeIdx - 1);
                        content = closeIdx + 1 < body.Length ? body.Substring(closeIdx + 1).TrimStart() : "";
                    }
                }
                boxes[key].Text = content;
                if (tag.Length > 0 && tagBoxes[key].Items.Contains(tag))
                    tagBoxes[key].SelectedItem = tag;
            }
        }
        dirty = false;
        loading = false;
        SetInputsEnabled(!locked);
    }

    private void SaveDay()
    {
        try
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("# " + currentDate.ToString("yyyy-MM-dd") + " " + WeekdayCn(currentDate) + " 工作记录");
            sb.AppendLine();
            foreach (string key in slotKeys)
            {
                string text = boxes[key].Text.Trim();
                string tag = tagBoxes[key].SelectedItem as string;
                bool hasTag = !string.IsNullOrEmpty(tag);
                string note;
                bool hasNote = notes.TryGetValue(key, out note) && !string.IsNullOrEmpty(note);
                if (text.Length > 0 || hasTag || hasNote)
                {
                    string tagPart = hasTag ? ("[" + tag + "] ") : "";
                    sb.AppendLine("- " + key + " " + tagPart + text);
                    if (hasNote) sb.AppendLine("  备注：" + note);
                }
            }
            File.WriteAllText(currentFile, sb.ToString(), new UTF8Encoding(true));
            dirty = false;
        }
        catch (Exception ex)
        {
            // 保存失败时 dirty 保持 true，下次定时器继续重试；同时通过托盘提示用户
            try
            {
                if (trayIcon != null && trayIcon.Visible)
                    trayIcon.ShowBalloonTip(3000, "工作记录保存失败", ex.Message, ToolTipIcon.Warning);
            }
            catch { /* 忽略提示失败 */ }
        }
    }

    private void RolloverIfNeeded()
    {
        if (DateTime.Now.Date != currentDate)
        {
            SaveDay();
            LoadDay(DateTime.Now.Date);
            HighlightCurrentSlot();
            ScrollToCurrentSlot();
        }
    }

    private void HighlightCurrentSlot()
    {
        // 非今天的日期不高亮当前时段
        if (currentDate != DateTime.Now.Date)
        {
            foreach (Label lb in slotLabels.Values)
            {
                lb.ForeColor = Color.FromArgb(50, 80, 130);
                lb.Font = slotFont;
            }
            return;
        }

        string key = GetSlotKeyByTime(DateTime.Now);
        foreach (KeyValuePair<string, Label> kv in slotLabels)
        {
            bool isNow = kv.Key == key;
            kv.Value.ForeColor = isNow ? Color.FromArgb(200, 50, 50) : Color.FromArgb(50, 80, 130);
            kv.Value.Font = isNow ? slotFontBold : slotFont;
        }
    }

    private void ScrollToCurrentSlot()
    {
        if (currentDate != DateTime.Now.Date) return;
        string key = GetSlotKeyByTime(DateTime.Now);
        if (slotLabels.ContainsKey(key))
        {
            Label lb = slotLabels[key];
            // 让当前时段滚动到可视区域中间
            int targetY = lb.Top - listPanel.ClientSize.Height / 2 + lb.Height / 2;
            listPanel.AutoScrollPosition = new Point(0, Math.Max(0, targetY));
        }
    }

    // 退出前确认：超过 30 分钟没更新记录则弹窗提醒补充
    private void ExitApplication()
    {
        SaveDay();
        TimeSpan idle = DateTime.Now - lastEditTime;
        if (!locked && idle >= TimeSpan.FromMinutes(30))
        {
            int mins = (int)idle.TotalMinutes;
            DialogResult r = MessageBox.Show(
                "今天的记录已经 " + mins + " 分钟没有更新了。\n\n是否先补充记录再退出？\n\n【是】返回编辑　　【否】直接退出",
                "工作记录",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning,
                MessageBoxDefaultButton.Button1);
            if (r == DialogResult.Yes)
            {
                ShowMainWindow();
                return;
            }
        }
        minimizeToTrayOnClose = false;
        this.Close();
    }

    private const int WM_QUERYENDSESSION = 0x0011;

    // 拦截系统关机：先保存记录，超时未更新则暂停关机并提醒
    protected override void WndProc(ref Message m)
    {
        if (m.Msg == WM_QUERYENDSESSION)
        {
            SaveDay();
            if (!locked && DateTime.Now - lastEditTime >= TimeSpan.FromMinutes(30))
            {
                ShowBalloon("已暂停关机", "今日记录超过 30 分钟未更新，请补充后再关机");
                m.Result = IntPtr.Zero;
                return;
            }
        }
        base.WndProc(ref m);
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (minimizeToTrayOnClose && e.CloseReason == CloseReason.UserClosing)
        {
            e.Cancel = true;
            this.Hide();
            return;
        }
        SaveDay();
        if (trayIcon != null) { trayIcon.Visible = false; trayIcon.Dispose(); }
        DisposeFonts();
        base.OnFormClosing(e);
    }

    private void DisposeFonts()
    {
        if (baseFont != null) baseFont.Dispose();
        if (headerFont != null) headerFont.Dispose();
        if (slotFont != null) slotFont.Dispose();
        if (slotFontBold != null) slotFontBold.Dispose();
        if (closeBtnFont != null) closeBtnFont.Dispose();
    }
}
