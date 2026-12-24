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

    // DPI 感知 P/Invoke
    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetProcessDpiAwarenessContext(IntPtr dpiAwarenessContext);
    private static readonly IntPtr DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = new IntPtr(-4);
    // Win8.1 兜底（shcore）：1 = System，2 = Per-Monitor
    [DllImport("shcore.dll")] private static extern int SetProcessDpiAwareness(int awareness);
    [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);

    // 圆角窗口（Windows 11），交给系统绘制比拼 Region 平滑
    [DllImport("dwmapi.dll")] private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
    private const int DWMWA_WINDOW_CORNER_PREFERENCE = 33;

    private const int WM_NCLBUTTONDOWN = 0xA1;
    private const int HTCAPTION = 0x2;
    private const int EM_SETCUEBANNER = 0x1501;

    private static readonly string BaseDir = AppDomain.CurrentDomain.BaseDirectory;
    private string RecordsDir { get { return Path.Combine(BaseDir, "工作记录"); } }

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
    private readonly Dictionary<string, Panel> tagDots = new Dictionary<string, Panel>();
    private readonly Dictionary<string, ComboBox> projectBoxes = new Dictionary<string, ComboBox>();
    private readonly Dictionary<string, Panel> projDots = new Dictionary<string, Panel>();
    private readonly Dictionary<string, string> notes = new Dictionary<string, string>();
    private readonly List<Panel> separators = new List<Panel>();
    private readonly List<int> separatorPos = new List<int>();
    private bool collapsingNote;
    private bool loadFailed;         // 当天记录文件读取失败时置位，避免空内容把原文件覆盖掉
    private int chromeBase;          // 记录页除列表区以外（表头+复制条+计时条）的基准高度
    private DateTime lastSaveFailNotify = DateTime.MinValue;
    private static readonly int SelfPid = System.Diagnostics.Process.GetCurrentProcess().Id;

    // ---------- DPI 自适应（每屏独立 DPI） ----------
    private int uiDpi = 96;          // 当前所在屏幕的 DPI（96 = 100%）
    private int baseDpi = 96;        // 启动时所在屏幕的 DPI，所有控件尺寸以它为基准
    private bool dpiInit;            // 已读取到启动屏幕 DPI
    private bool dpiReady;           // 首次布局完成，可以响应 WM_DPICHANGED
    private float dsBase = -1f;      // Ds() 的启动基准比例（延迟取一次）
    private const int WM_DPICHANGED = 0x02E0;
    private const int WM_DISPLAYCHANGE = 0x007E;
    private const int WM_MOVE = 0x0003;
    private bool adapting;           // 正在按屏幕适配窗口，避免 WM_MOVE 递归
    private string lastScreenName = "";  // 上一次所在屏幕（同 DPI 但不同分辨率也能感知）
    [StructLayout(LayoutKind.Sequential)]
    private struct DpiRect { public int Left, Top, Right, Bottom; }

    // ---------- 配色（对齐 PowerShell 参考版） ----------
    private static readonly Color C_Accent     = Color.FromArgb(59, 111, 212);
    private static readonly Color C_AccentText = Color.FromArgb(47, 99, 200);
    private static readonly Color C_Win        = Color.White;
    private static readonly Color C_Bar        = Color.FromArgb(251, 252, 253);
    private static readonly Color C_Sub        = Color.FromArgb(247, 248, 250);
    private static readonly Color C_Now        = Color.FromArgb(240, 245, 255);
    private static readonly Color C_Line       = Color.FromArgb(233, 236, 240);
    private static readonly Color C_Text       = Color.FromArgb(31, 35, 41);
    private static readonly Color C_TextSub    = Color.FromArgb(100, 107, 116);
    private static readonly Color C_TimeText   = Color.FromArgb(88, 95, 104);
    private static readonly Color C_Plus       = Color.FromArgb(168, 175, 184);
    private static readonly Color C_Danger     = Color.FromArgb(200, 80, 60);

    // 标签胶囊配色：按标签在列表中的下标 %4 取色（对齐参考版）
    private static readonly Color[] TagBack = new Color[]
    {
        Color.FromArgb(233, 240, 253),
        Color.FromArgb(230, 244, 235),
        Color.FromArgb(253, 241, 226),
        Color.FromArgb(241, 235, 250),
    };
    private static readonly Color[] TagFore = new Color[]
    {
        Color.FromArgb(53, 88, 158),
        Color.FromArgb(42, 110, 74),
        Color.FromArgb(140, 90, 31),
        Color.FromArgb(95, 66, 140),
    };
    private int GetTagColorIndex(string tag)
    {
        if (string.IsNullOrEmpty(tag)) return -1;
        int i = tags.IndexOf(tag);
        if (i < 0) return 0;
        return i % 4;
    }
    private readonly List<string> tags = new List<string>();
    private readonly List<string> projects = new List<string>();
    // 设为"不显示"的项目：仍在项目管理里保留，但不出现在工作记录页的项目下拉里，避免项目多了列表过长
    private readonly List<string> hiddenProjects = new List<string>();
    private List<DateTime> holidays = new List<DateTime>();
    private volatile bool holidaysLoaded;
    private List<DateTime> workdays = new List<DateTime>();
    private volatile bool workdaysLoaded;
    private string TagsFile { get { return Path.Combine(BaseDir, "tags.txt"); } }
    private string ProjectsFile { get { return Path.Combine(BaseDir, "projects.txt"); } }
    private string HiddenProjectsFile { get { return Path.Combine(BaseDir, "hidden_projects.txt"); } }
    private string ProjectMetaFile { get { return Path.Combine(BaseDir, "project_meta.txt"); } }
    private string StageLabelsFile { get { return Path.Combine(BaseDir, "stage_labels.txt"); } }
    private string NodeLabelsFile { get { return Path.Combine(BaseDir, "node_labels.txt"); } }
    private string ConclusionLabelsFile { get { return Path.Combine(BaseDir, "conclusion_labels.txt"); } }

    // 项目管理页：三个"标签"字段各自的可管理候选列表
    private readonly List<string> stageLabels = new List<string>();
    private readonly List<string> nodeLabels = new List<string>();
    private readonly List<string> conclusionLabels = new List<string>();

    // 每个项目的字段数据（键为项目名，与 projects 列表对应）
    private class ProjectMeta
    {
        public string Stage = "";
        public string StageEnd = "";
        public string Node = "";
        public string NodeTime = "";
        public string Conclusion = "";
        public string Created = "";   // 项目创建时间（后台记录，不在卡片展示）
    }
    private readonly Dictionary<string, ProjectMeta> projectMeta = new Dictionary<string, ProjectMeta>();

    // 阶段变更历史（用于后续绘制甘特图）：项目 → 阶段区间
    private class StageEvent
    {
        public string Start = "";   // 开始时间 yyyy-MM-dd HH:mm
        public string End = "";     // 结束时间 yyyy-MM-dd HH:mm（空=进行中）
        public string Stage = "";
        public bool StartLock = false;  // 开始时间是否锁定（勾选）
        public bool EndLock = false;    // 结束时间是否锁定（勾选）
    }
    private readonly Dictionary<string, List<StageEvent>> stageHistory = new Dictionary<string, List<StageEvent>>();

    // 甘特图用的阶段区间
    private class GanttSeg
    {
        public DateTime Start;
        public DateTime End;
        public string Stage = "";
    }

    // 节点事件（阶段内的重要事项点，只有一个时间点）
    private class NodeEvent
    {
        public string Node = "";
        public string Time = "";     // yyyy-MM-dd 或 yyyy-MM-dd HH:mm
        public bool Locked = false;  // 时间是否锁定
    }
    private readonly Dictionary<string, List<NodeEvent>> nodeHistory = new Dictionary<string, List<NodeEvent>>();

    // 甘特图配色：现代、柔和、彼此可区分
    private static readonly Color[] GanttPalette = new Color[]
    {
        Color.FromArgb(98, 132, 224),
        Color.FromArgb(66, 178, 124),
        Color.FromArgb(240, 150, 72),
        Color.FromArgb(148, 120, 224),
        Color.FromArgb(228, 104, 122),
        Color.FromArgb(52, 178, 194),
        Color.FromArgb(226, 168, 66),
        Color.FromArgb(118, 148, 214),
        Color.FromArgb(104, 190, 150),
        Color.FromArgb(204, 128, 172),
        Color.FromArgb(96, 152, 214),
        Color.FromArgb(184, 140, 92),
    };

    // 左侧页面切换（工作记录 / 项目管理）
    private Panel railPanel;
    private Panel logPage;
    private Panel projPage;
    private Label tabLogLabel;
    private Label tabProjLabel;
    private FlowLayoutPanel projFlow;
    private ContextMenuStrip projMenu;
    private ComboBox projYearBox, projStatusBox;
    private bool filterLoading;
    private bool projDirty = true;
    private int currentPage;
    private Panel kanbanPage;
    private Panel kanbanBody;
    private Label tabKanbanLabel;
    private Font kanbanBigFont;
    private Panel timelinePage;
    private Panel timelineBody;
    private Label tabTimelineLabel;
    private ComboBox timelineFilterBox;
    private bool timelineLoading;
    private bool timelineDirty = true;   // 时间线页数据是否已变更，需要重建时才重建
    private System.Windows.Forms.Timer stageSaveTimer;   // 阶段时间改动的写盘防抖
    private bool stageSavePending;
    private string StageHistoryFile { get { return Path.Combine(BaseDir, "stage_history.txt"); } }
    private string NodeHistoryFile { get { return Path.Combine(BaseDir, "node_history.txt"); } }

    private System.Windows.Forms.Timer saveTimer;
    private System.Windows.Forms.Timer tickTimer;
    private System.Windows.Forms.Timer rolloverTimer;
    private DateTime lastKnownToday = DateTime.Now.Date;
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
    private ComboBox timerProjBox;
    private Button timerBtn;
    private Label timerElapsedLabel;
    private System.Windows.Forms.Timer timerTick;
    private DateTime timerStart;
    private bool timerRunning;
    private string timerTaskName = "";
    private string timerTaskTag = "";
    private string timerTaskProject = "";

    // 复用字体，避免 GDI 句柄泄漏
    private Font baseFont, headerFont, slotFont, slotFontMedium, slotFontBold, closeBtnFont, plusFont;

    private NotifyIcon trayIcon;
    private ContextMenuStrip trayMenu;
    private ToolTip toolTip;

    // 每屏独立 DPI（Per-Monitor V2）：窗口跨屏时系统会发 WM_DPICHANGED，由 HandleDpiChanged 重排界面
    private static void EnableDpiAwareness()
    {
        try { if (SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2) != IntPtr.Zero) return; }
        catch { }
        try { if (SetProcessDpiAwareness(2) == 0) return; }
        catch { }
        try { SetProcessDPIAware(); }
        catch { }
    }

    [STAThread]
    public static void Main()
    {
        // 单实例：两个实例同时打开同一天的记录时，各自在内存里保存一份，后保存的会覆盖先保存的，
        // 这里用命名互斥量拦住第二个实例（上一个实例异常退出留下的互斥量会被系统自动释放）
        singleInstanceMutex = new System.Threading.Mutex(false, "Local\\WorkLogWidget_SingleInstance_v1");
        bool owned = false;
        try { owned = singleInstanceMutex.WaitOne(0, false); }
        catch (System.Threading.AbandonedMutexException) { owned = true; }
        if (!owned)
        {
            MessageBox.Show("「工作记录」已经在运行，请在系统托盘中双击图标打开。", "工作记录",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        // 参考 PowerShell 版的做法：先声明 DPI 感知，再加载 WinForms
        // System DPI Aware：跟随主屏 DPI；跨屏时由系统自动位图缩放，稳定可靠
        // Per-Monitor V2（Windows 10 1703+），让 Windows 不把整窗口当位图拉伸
        EnableDpiAwareness();

        Application.EnableVisualStyles();
        // 强制 WinForms 用 GDI TextRenderer（ClearType + GridFit）渲染 Label/Button/TextBox
        // 中文小字边缘锐利，比 GDI+ 清晰得多
        Application.SetCompatibleTextRenderingDefault(false);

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
        try { singleInstanceMutex.ReleaseMutex(); } catch { }
    }

    private static System.Threading.Mutex singleInstanceMutex;

    public WorkLogWidget()
    {
        LoadTags();
        LoadProjects();
        LoadHiddenProjects();
        LoadLabelLists();
        LoadProjectMeta();
        LoadStageHistory();
        LoadNodeHistory();
        RefreshStageLogExcel();
        BuildSlotList();
        Directory.CreateDirectory(RecordsDir);
        SyncProjectsFromLogs();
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
        tickTimer.Tick += delegate { HighlightCurrentSlot(); };
        tickTimer.Start();

        // 跨天检查：每 15 分钟一次，只在真正跨天且当时正看"今天"时才切到新的一天
        rolloverTimer = new System.Windows.Forms.Timer();
        rolloverTimer.Interval = 15 * 60 * 1000;
        rolloverTimer.Tick += delegate { RolloverIfNeeded(); };
        rolloverTimer.Start();

        // 观察模式：30 秒采集一次前台窗口
        observeTimer = new System.Windows.Forms.Timer();
        observeTimer.Interval = 30000;
        observeTimer.Tick += delegate { ObserveForeground(); };

        // 记录提醒：每分钟检查，超过 30 分钟未更新则提醒
        remindTimer = new System.Windows.Forms.Timer();
        remindTimer.Interval = 60000;
        remindTimer.Tick += delegate { CheckReminder(); };
        remindTimer.Start();

        // 阶段时间连点/拖动时，写盘延后 400ms，避免每改一次就重写 txt 与 xls
        stageSaveTimer = new System.Windows.Forms.Timer();
        stageSaveTimer.Interval = 400;
        stageSaveTimer.Tick += delegate { stageSaveTimer.Stop(); FlushStagePersist(); };

        HighlightCurrentSlot();
        ScrollToCurrentSlot();

        // 启动时后台同步今年节假日安排（含调休）
        SyncHolidays();
    }

    private void LoadTags()
    {
        tags.Clear();
        // 标签存于 tags.txt，便于多机同步与备份
        if (File.Exists(TagsFile))
        {
            try
            {
                foreach (string raw in File.ReadAllLines(TagsFile, Encoding.UTF8))
                {
                    string t = raw.Trim();
                    if (t.Length > 0 && !tags.Contains(t)) tags.Add(t);
                }
            }
            catch { }
        }
        if (tags.Count == 0)
        {
            tags.Add("工作");
            tags.Add("会议");
            tags.Add("学习");
            tags.Add("休息");
            SaveTags();
        }
    }

    private void SaveTags()
    {
        try
        {
            WriteAtomicLines(TagsFile, tags.ToArray(), false);
        }
        catch { }
    }

    private void LoadProjects()
    {
        projects.Clear();
        // 项目存于 projects.txt，顺序即配色顺序
        if (File.Exists(ProjectsFile))
        {
            try
            {
                foreach (string raw in File.ReadAllLines(ProjectsFile, Encoding.UTF8))
                {
                    string t = raw.Trim();
                    if (t.Length > 0 && !projects.Contains(t)) projects.Add(t);
                }
            }
            catch { }
        }
    }

    private void SaveProjects()
    {
        timelineDirty = true;
        try
        {
            WriteAtomicLines(ProjectsFile, projects.ToArray(), false);
        }
        catch { }
    }

    // 只影响工作记录页的项目下拉，不改动项目列表本身
    private void LoadHiddenProjects()
    {
        hiddenProjects.Clear();
        if (!File.Exists(HiddenProjectsFile)) return;
        try
        {
            foreach (string raw in File.ReadAllLines(HiddenProjectsFile, Encoding.UTF8))
            {
                string t = raw.Trim();
                if (t.Length > 0 && !hiddenProjects.Contains(t)) hiddenProjects.Add(t);
            }
        }
        catch { }
    }

    private void SaveHiddenProjects()
    {
        try
        {
            WriteAtomicLines(HiddenProjectsFile, hiddenProjects.ToArray(), false);
        }
        catch { }
    }

    private bool IsProjectHidden(string name)
    {
        return !string.IsNullOrEmpty(name) && hiddenProjects.Contains(name);
    }

    // 从全部工作日志中收集 {项目}，自动补齐项目列表；并记录每个项目最早出现的日期作为创建时间
    private void SyncProjectsFromLogs()
    {
        if (!Directory.Exists(RecordsDir)) return;
        string[] files;
        try { files = Directory.GetFiles(RecordsDir, "*.md"); }
        catch { return; }
        List<string> sorted = new List<string>(files);
        sorted.Sort(StringComparer.OrdinalIgnoreCase);

        Dictionary<string, string> earliest = new Dictionary<string, string>();
        List<string> order = new List<string>();

        foreach (string f in sorted)
        {
            string fn = Path.GetFileNameWithoutExtension(f);
            DateTime fd;
            if (!DateTime.TryParseExact(fn, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, out fd)) continue;
            string dateStr = fd.ToString("yyyy-MM-dd");
            string[] lines;
            try { lines = File.ReadAllLines(f, Encoding.UTF8); }
            catch { continue; }
            foreach (string line in lines)
            {
                string t = line.Trim();
                if (!t.StartsWith("- ")) continue;
                string rest = t.Substring(2);
                int sp = rest.IndexOf(' ');
                string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
                string tag, project, content;
                ParseSlotBody(body, out tag, out project, out content);
                if (project.Length == 0) continue;
                if (!earliest.ContainsKey(project))
                {
                    earliest[project] = dateStr;
                    order.Add(project);
                }
            }
        }

        bool changed = false;
        foreach (string p in order)
        {
            if (!projects.Contains(p)) { projects.Add(p); changed = true; }
            ProjectMeta m = GetMeta(p);
            if (m.Created != earliest[p]) { m.Created = earliest[p]; changed = true; }
        }
        if (changed)
        {
            SaveProjects();
            SaveProjectMeta();
        }
    }

    private int GetProjectColorIndex(string project)
    {
        if (string.IsNullOrEmpty(project)) return -1;
        int i = projects.IndexOf(project);
        if (i < 0) return 0;
        return i % 4;
    }

    // 解析时段正文：格式 "- 时段 [标签] {项目} 内容"，标签与项目均可省略（兼容旧格式）
    private static void ParseSlotBody(string body, out string tag, out string project, out string content)
    {
        tag = "";
        project = "";
        content = body ?? "";
        if (content.StartsWith("["))
        {
            int ci = content.IndexOf(']');
            if (ci > 0)
            {
                tag = content.Substring(1, ci - 1);
                content = ci + 1 < content.Length ? content.Substring(ci + 1).TrimStart() : "";
            }
        }
        if (content.StartsWith("{"))
        {
            int ci = content.IndexOf('}');
            if (ci > 0)
            {
                project = content.Substring(1, ci - 1);
                content = ci + 1 < content.Length ? content.Substring(ci + 1).TrimStart() : "";
            }
        }
    }

    // 程序图标：优先取 exe 内嵌的多尺寸 app.ico（16/20/24/32/48/64/128/256），
    // 按需要的像素尺寸挑对应帧，避免系统把 32×32 硬缩成 16×16 导致 W 发虚/显示不全
    private static Icon CreateAppIcon(int size)
    {
        try
        {
            System.Reflection.Assembly asm = System.Reflection.Assembly.GetExecutingAssembly();
            foreach (string name in asm.GetManifestResourceNames())
            {
                if (!name.EndsWith("AppIcon.ico", StringComparison.OrdinalIgnoreCase)) continue;
                using (Stream s = asm.GetManifestResourceStream(name))
                {
                    if (s != null) return new Icon(s, new Size(size, size));
                }
            }
        }
        catch { }
        try
        {
            string p = Path.Combine(BaseDir, "app.ico");
            if (File.Exists(p)) return new Icon(p, new Size(size, size));
        }
        catch { }
        try { return Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
        catch { }
        // 实在不行自绘一个兜底
        using (Bitmap bmp = new Bitmap(size, size))
        {
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                g.Clear(Color.FromArgb(60, 110, 180));
                using (Font f = new Font("Segoe UI", size * 0.58F, FontStyle.Bold))
                {
                    TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter;
                    TextRenderer.DrawText(g, "W", f, new Rectangle(0, 0, size, size), Color.White, flags);
                }
            }
            return (Icon)Icon.FromHandle(bmp.GetHicon()).Clone();
        }
    }

    // 自绘锁图标
    private void DrawLockIcon(Graphics g, Rectangle r, bool closed)
    {
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Color iconColor = closed ? C_Accent : C_TextSub;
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
            using (SolidBrush b = new SolidBrush(iconColor)) g.FillPath(b, body);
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

        using (Pen pen = new Pen(iconColor, legThick))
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
        Color iconColor = open ? C_Accent : C_TextSub;
        int s = Math.Min(r.Width, r.Height) - 14;
        if (s < 8) s = 8;
        int cx = r.Left + r.Width / 2;
        int cy = r.Top + r.Height / 2;
        int eyeW = s;
        int eyeH = (int)(s * 0.5);
        int eyeX = cx - eyeW / 2;
        int eyeY = cy - eyeH / 2;

        using (Pen pen = new Pen(iconColor, 2))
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
                using (SolidBrush pb = new SolidBrush(iconColor))
                    g.FillEllipse(pb, cx - pupilR, cy - pupilR, pupilR * 2, pupilR * 2);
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
        // 排除本程序（含标签管理、复盘、月历等弹出窗口）
        // 注意：标题在上面已经取到了，这里必须一并清空，否则会被当成外部窗口采集下来
        if (pid == (uint)SelfPid)
        {
            procName = ""; title = "";
            return;
        }
        if (pid > 0)
        {
            try
            {
                using (System.Diagnostics.Process p = System.Diagnostics.Process.GetProcessById((int)pid))
                    procName = p.ProcessName;
            }
            catch
            {
                // 取不到进程名（多为系统级窗口）时连标题一起丢弃，避免记下半截信息
                procName = ""; title = "";
            }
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

    // 观察前台窗口变化，自动写入当前时段
    private void ObserveForeground()
    {
        if (!observeMode) return;
        if (locked) return;
        if (loading) return;
        if (currentDate != DateTime.Now.Date) return;

        string procName, title;
        GetForegroundInfo(out procName, out title);
        if (string.IsNullOrEmpty(procName) && string.IsNullOrEmpty(title)) return;

        // 跳过资源管理器桌面等无意义窗口
        if (procName == "explorer" && (string.IsNullOrEmpty(title) || title == "Program Manager")) return;

        string info = "[" + procName + "] " + title;

        // 系统级无输入检测：本周期（30 秒）内无鼠标键盘操作则计数，连续 30 次（15 分钟）自动退出
        int idleMs = SystemIdleMs();
        if (idleMs >= 30000)
        {
            noInputCount++;
            if (noInputCount >= 30)
            {
                ToggleObserveMode();
                ShowBalloon("观察模式已自动关闭", "15 分钟无鼠标键盘操作");
            }
            return;
        }
        noInputCount = 0;

        string key = GetSlotKeyByTime(DateTime.Now);
        if (!boxes.ContainsKey(key)) return;
        TextBox tb = boxes[key];

        // 抓取结果写入该时段备注（去重：同一窗口不重复记），用中文逗号分隔
        string note;
        notes.TryGetValue(key, out note);
        if (note == null) note = "";
        if (note.Contains(info)) return;
        note = note.Length > 0 ? note + "；" + info : info;
        notes[key] = note;

        // 备注框正展开时同步显示
        TextBox nb = noteBoxes[key];
        if (nb != null && nb.Visible) nb.Text = note;

        // 内容为空时填入提示语
        if (tb.Text.Trim().Length == 0) tb.Text = "自动记录，查看备注";

        dirty = true;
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
        foreach (var kv in projectBoxes) kv.Value.Enabled = enabled;
        foreach (var kv in plusButtons) kv.Value.Enabled = enabled;
        foreach (var kv in noteBoxes) kv.Value.Enabled = enabled;
        if (timerTaskBox != null) timerTaskBox.Enabled = enabled;
        if (timerTagBox != null) timerTagBox.Enabled = enabled;
        if (timerProjBox != null) timerProjBox.Enabled = enabled;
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
        string targetPath;
        using (SaveFileDialog sfd = new SaveFileDialog())
        {
            sfd.Filter = "Excel 文件 (*.xls)|*.xls";
            sfd.FileName = "工作记录_" + DateTime.Now.ToString("yyyyMMdd") + ".xls";
            sfd.InitialDirectory = RecordsDir;
            if (sfd.ShowDialog(this) != DialogResult.OK) return;
            targetPath = sfd.FileName;
        }

        try
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
            sb.AppendLine("<?mso-application progid=\"Excel.Sheet\"?>");
            sb.AppendLine("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"");
            sb.AppendLine(" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">");
            // Styles 必须是 Workbook 的直接子节点，且位于 Worksheet 之前，否则 Excel 会报文档损坏
            sb.AppendLine(" <Styles>");
            sb.AppendLine("  <Style ss:ID=\"YearHdr\"><Font ss:Bold=\"1\" ss:Size=\"12\"/>" +
                "<Interior ss:Color=\"#DCE6F1\" ss:Pattern=\"Solid\"/></Style>");
            sb.AppendLine("  <Style ss:ID=\"MonthHdr\"><Font ss:Bold=\"1\"/>" +
                "<Interior ss:Color=\"#EFF5FB\" ss:Pattern=\"Solid\"/></Style>");
            sb.AppendLine(" </Styles>");
            sb.AppendLine(" <Worksheet ss:Name=\"工作记录\">");
            sb.AppendLine("  <Table>");

            // 表头
            sb.AppendLine("   <Row>");
            sb.AppendLine(XmlCell("日期"));
            sb.AppendLine(XmlCell("年"));
            sb.AppendLine(XmlCell("月"));
            sb.AppendLine(XmlCell("时段"));
            sb.AppendLine(XmlCell("时段开始时间"));
            sb.AppendLine(XmlCell("时段结束时间"));
            sb.AppendLine(XmlCell("标签"));
            sb.AppendLine(XmlCell("项目"));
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
                Dictionary<string, string> projMap = new Dictionary<string, string>();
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
                                projMap[lastKey] = "";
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
                    string tag, project, content;
                    ParseSlotBody(body, out tag, out project, out content);
                    if (content.Length > 0 || tag.Length > 0 || project.Length > 0)
                    {
                        contents[key] = content;
                        tagMap[key] = tag;
                        projMap[key] = project;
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
                    sb.AppendLine("    <Cell ss:StyleID=\"YearHdr\" ss:MergeAcross=\"10\"><Data ss:Type=\"String\">" + y + "年</Data></Cell>");
                    sb.AppendLine("   </Row>");
                    lastYear = y;
                    lastMonth = null;
                }
                if (y + "-" + m != lastMonth)
                {
                    sb.AppendLine("   <Row>");
                    sb.AppendLine("    <Cell ss:StyleID=\"MonthHdr\" ss:MergeAcross=\"10\"><Data ss:Type=\"String\">" + y + "年" + m + "月</Data></Cell>");
                    sb.AppendLine("   </Row>");
                    lastMonth = y + "-" + m;
                }

                foreach (string key in slotKeys)
                {
                    string sTime, eTime;
                    GetSlotRange(key, out sTime, out eTime);
                    string content = contents.ContainsKey(key) ? contents[key] : "";
                    string tag = tagMap.ContainsKey(key) ? tagMap[key] : "";
                    string project = projMap.ContainsKey(key) ? projMap[key] : "";
                    string note = noteMap.ContainsKey(key) ? noteMap[key] : "";
                    string overtime = (content.Length > 0 || tag.Length > 0 || project.Length > 0 || note.Length > 0) ? OvertimeMark(d, key) : "";

                    sb.AppendLine("   <Row>");
                    sb.AppendLine(XmlCell(d.ToString("yyyy-MM-dd")));
                    sb.AppendLine(XmlCell(y));
                    sb.AppendLine(XmlCell(m));
                    sb.AppendLine(XmlCell(key));
                    sb.AppendLine(XmlCell(sTime));
                    sb.AppendLine(XmlCell(eTime));
                    sb.AppendLine(XmlCell(tag));
                    sb.AppendLine(XmlCell(project));
                    sb.AppendLine(XmlCell(content));
                    sb.AppendLine(XmlCell(overtime));
                    sb.AppendLine(XmlCell(note));
                    sb.AppendLine("   </Row>");
                }
            }

            sb.AppendLine("  </Table>");
            sb.AppendLine(" </Worksheet>");
            sb.AppendLine("</Workbook>");

            File.WriteAllText(targetPath, sb.ToString(), new UTF8Encoding(true));
            ShowBalloon("导出成功", "已导出到 " + targetPath);
        }
        catch (Exception ex)
        {
            MessageBox.Show("导出失败：" + ex.Message);
        }
    }

    private string XmlCell(string text)
    {
        string safe = SecurityElement.Escape(text ?? "");
        // xml:space="preserve"：保留首尾空格与换行，Excel 打开/再导入时不丢格式
        return "    <Cell><Data ss:Type=\"String\" xml:space=\"preserve\">" + safe + "</Data></Cell>";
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

    // 工作日判定：调休补班的周末算工作日；法定节假日不算
    private bool IsWorkday(DateTime date)
    {
        if (IsHoliday(date)) return false;
        bool weekend = date.DayOfWeek == DayOfWeek.Saturday || date.DayOfWeek == DayOfWeek.Sunday;
        if (weekend && !IsMakeupWorkday(date)) return false;
        return true;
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
                WriteAtomicLines(Path.Combine(BaseDir, "holidays_auto.txt"), holidayDates.ToArray(), false);
                WriteAtomicLines(Path.Combine(BaseDir, "workdays_auto.txt"), workDates.ToArray(), false);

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
        string sourcePath;
        using (OpenFileDialog ofd = new OpenFileDialog())
        {
            ofd.Filter = "Excel 文件 (*.xls;*.xml)|*.xls;*.xml";
            ofd.InitialDirectory = RecordsDir;
            if (ofd.ShowDialog(this) != DialogResult.OK) return;
            sourcePath = ofd.FileName;
        }

        try
        {
            XmlDocument doc = new XmlDocument();
            doc.Load(sourcePath);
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

            // 按表头列名定位字段：Excel 重新保存后空单元格可能被省略（只剩 ss:Index），
            // 不能再用 cells.Count 去猜列数，否则内容/标签/项目全错位
            List<string> header = null;
            bool headerHasSlot = false;
            bool firstRow = true;
            foreach (XmlNode row in rows)
            {
                List<string> cells = GetRowCells(row, ns);
                if (firstRow)
                {
                    firstRow = false;
                    header = cells;
                    headerHasSlot = FindCol(header, "时段", -1) >= 0;
                    if (headerHasSlot) continue; // 跳过表头行
                }

                string date = headerHasSlot ? CellAt(cells, FindCol(header, "日期", 0)) : CellAt(cells, 0);
                string slot, tag = "", project = "", content = "", note = "";
                if (headerHasSlot)
                {
                    slot = CellAt(cells, FindCol(header, "时段", 3));
                    tag = CellAt(cells, FindCol(header, "标签", 6));
                    project = CellAt(cells, FindCol(header, "项目", 7));
                    content = CellAt(cells, FindCol(header, "内容", 8));
                    note = CellAt(cells, FindCol(header, "备注", 10));
                }
                else if (cells.Count >= 11)
                {
                    // 兼容无表头的旧导出（列数判断）
                    slot = CellAt(cells, 3);
                    tag = CellAt(cells, 6);
                    project = CellAt(cells, 7);
                    content = CellAt(cells, 8);
                    note = CellAt(cells, 10);
                }
                else if (cells.Count >= 10)
                {
                    slot = CellAt(cells, 3);
                    tag = CellAt(cells, 6);
                    content = CellAt(cells, 7);
                    note = CellAt(cells, 9);
                }
                else
                {
                    slot = CellAt(cells, 1);
                    if (cells.Count >= 6)
                    {
                        tag = CellAt(cells, 4);
                        content = CellAt(cells, 5);
                        if (cells.Count >= 8) note = CellAt(cells, 7);
                    }
                    else
                    {
                        tag = CellAt(cells, 2);
                        content = CellAt(cells, 3);
                    }
                }

                if (string.IsNullOrEmpty(date) || string.IsNullOrEmpty(slot)) continue;
                if (!dayData.ContainsKey(date))
                    dayData[date] = new Dictionary<string, string[]>();
                dayData[date][slot] = new string[] { tag, content, note, project };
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
                Dictionary<string, string> existingProj = new Dictionary<string, string>();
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
                        string tg, pj, ct;
                        ParseSlotBody(body, out tg, out pj, out ct);
                        existingContent[key] = ct;
                        existingTag[key] = tg;
                        existingProj[key] = pj;
                    }
                }

                // 用导入数据覆盖；导出文件里空白的时段行（导出时会写空占位）不拿来清空现有内容
                foreach (KeyValuePair<string, string[]> slot in kv.Value)
                {
                    string impTag = slot.Value.Length > 0 ? (slot.Value[0] ?? "").Trim() : "";
                    string impContent = slot.Value.Length > 1 ? (slot.Value[1] ?? "").Trim() : "";
                    string impNote = slot.Value.Length > 2 ? (slot.Value[2] ?? "").Trim() : "";
                    string impProj = slot.Value.Length > 3 ? (slot.Value[3] ?? "").Trim() : "";
                    if (impTag.Length == 0 && impContent.Length == 0 && impNote.Length == 0 && impProj.Length == 0)
                        continue;
                    existingContent[slot.Key] = impContent;
                    existingTag[slot.Key] = impTag;
                    if (slot.Value.Length > 2) existingNote[slot.Key] = impNote;
                    if (slot.Value.Length > 3)
                    {
                        existingProj[slot.Key] = impProj;
                        if (impProj.Length > 0 && !projects.Contains(impProj)) projects.Add(impProj);
                    }
                }

                // 重写文件
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("# " + date + " " + WeekdayCn(d) + " 工作记录");
                sb.AppendLine();
                foreach (string key in slotKeys)
                {
                    string text = existingContent.ContainsKey(key) ? existingContent[key].Trim() : "";
                    string tg = existingTag.ContainsKey(key) ? existingTag[key] : "";
                    string pj = existingProj.ContainsKey(key) ? existingProj[key] : "";
                    string nt = existingNote.ContainsKey(key) ? existingNote[key].Trim() : "";
                    bool hasTag = !string.IsNullOrEmpty(tg);
                    bool hasProj = !string.IsNullOrEmpty(pj);
                    if (text.Length > 0 || hasTag || hasProj || nt.Length > 0)
                    {
                        string tagPart = hasTag ? ("[" + tg + "] ") : "";
                        string projPart = hasProj ? ("{" + pj + "} ") : "";
                        sb.AppendLine("- " + key + " " + tagPart + projPart + text);
                        if (nt.Length > 0) sb.AppendLine("  备注：" + nt);
                    }
                }
                WriteAtomic(file, sb.ToString(), true);
                updated++;
            }

            SaveProjects();
            RefreshProjectBoxes();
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

    // 读一行单元格，按 ss:Index 补齐被省略的空单元格，并按 ss:MergeAcross 占位
    private List<string> GetRowCells(XmlNode row, XmlNamespaceManager ns)
    {
        List<string> result = new List<string>();
        XmlNodeList cells = row.SelectNodes("x:Cell", ns);
        if (cells == null) return result;
        foreach (XmlNode cell in cells)
        {
            int idx = AttrInt(cell, "Index");
            if (idx > 0)
                while (result.Count < idx - 1) result.Add("");
            result.Add(GetCellText(cell));
            int merge = AttrInt(cell, "MergeAcross");
            for (int k = 0; k < merge; k++) result.Add("");
        }
        return result;
    }

    private static int AttrInt(XmlNode node, string localName)
    {
        if (node == null || node.Attributes == null) return 0;
        foreach (XmlAttribute a in node.Attributes)
        {
            if (a.LocalName == localName)
            {
                int v;
                if (int.TryParse(a.Value, out v)) return v;
                return 0;
            }
        }
        return 0;
    }

    private static int FindCol(List<string> header, string name, int fallback)
    {
        if (header != null)
            for (int i = 0; i < header.Count; i++)
                if (header[i] != null && header[i].Trim() == name) return i;
        return fallback;
    }

    private static string CellAt(List<string> cells, int idx)
    {
        if (cells == null || idx < 0 || idx >= cells.Count) return "";
        return (cells[idx] ?? "").Trim();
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
        // 完全照 PowerShell 参考脚本的字体配置：
        // Microsoft YaHei UI（专门为 Windows GDI 优化，ClearType 下最锐利的中文字体）
        // 9.5pt 是 GDI TextRenderer 的"甜点"非整数 pt，比整数 pt 更锐利
        const string FONT = "Microsoft YaHei UI";
        baseFont = new Font(FONT, 9.5F, FontStyle.Regular);
        headerFont = new Font(FONT, 10F, FontStyle.Bold);   // 日期
        slotFont = new Font(FONT, 9.5F, FontStyle.Regular); // 主内容
        slotFontMedium = new Font(FONT, 9.5F, FontStyle.Bold);
        slotFontBold = new Font(FONT, 9.5F, FontStyle.Bold);
        closeBtnFont = new Font(FONT, 12F, FontStyle.Regular); // × ◀ ▶ ☰ 箭头用大点字号避免糊
        plusFont = new Font(FONT, 9.5F, FontStyle.Bold);
        kanbanBigFont = new Font(FONT, 22F, FontStyle.Bold);   // 看板数字
        dsBase = baseFont.Height / 17f;   // 之后 Ds() 一直用启动时的这个基准（字体被 DPI 缩放后不能再取 Height）

        this.FormBorderStyle = FormBorderStyle.None;
        this.TopMost = false;
        this.StartPosition = FormStartPosition.Manual;
        this.ShowInTaskbar = true;
        this.Text = "工作记录";
        this.Font = baseFont;
        this.Icon = CreateAppIcon(32);
        this.DoubleBuffered = true;
        this.AutoScaleMode = AutoScaleMode.None;  // 彻底不让 WinForms 自动缩放控件，所有位置尺寸都是最终值

        // 所有高度由字体实际像素高度 + padding 决定
        // width 为内容页（工作记录 / 项目管理）宽度，沿用原值；左侧另外留一条页面切换栏
        const int width = 680;
        int fs = slotFont.Height;          // 内容行字体高度（像素）
        int railW = fs * 2 + Ds(14);       // 最左侧竖排页面标签栏宽度
        int rowH = fs + 8;                 // 时段行：上下各 4px padding
        int headerH = headerFont.Height + 14;  // Header：上下各 7px
        int timerH = fs + 22;              // 计时器条（底部留 8px 呼吸空间）
        int copyH = fs + 12;               // 自动复制条
        int sepH = 8;                      // 分隔线
        int sepCount = 4;
        int slotCount = slots.Count;
        Rectangle wa = Screen.PrimaryScreen.WorkingArea;
        int desiredH = headerH + 6 + slotCount * rowH + sepCount * sepH + 6 + copyH + timerH;
        int height = Math.Min(desiredH, wa.Height - 80);
        this.Size = new Size(width + railW, height);
        this.Location = new Point(wa.Right - width - railW - 16, wa.Top + 80);
        this.BackColor = C_Win;

        listPanel = new Panel();
        listPanel.Dock = DockStyle.Fill;
        listPanel.AutoScroll = true;
        listPanel.HorizontalScroll.Enabled = false;
        listPanel.HorizontalScroll.Visible = false;
        listPanel.BackColor = C_Win;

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

        // 窗体 Load 后，listPanel.ClientSize 才是真正可见宽度（滚动条已占位）
        // 此时重设所有 row 的 Width 和子控件位置，避免滚动条挤掉右侧
        this.Load += delegate
        {
            LayoutRecordRows();
            chromeBase = this.Height - listPanel.Height;   // 记下表头+复制条+计时条的基准高度，之后按 DpiRel 换算
            AdaptToScreen(this.Bounds, false);   // 首次显示时按实际所在屏幕的分辨率/工作区适配一次
        };

        // 窗体首次显示后统一刷新一次：此时窗口尺寸/行宽/DPI 都已定稿，
        // 重新从 md 读取当天内容并重绘，避免启动瞬间布局未完成导致页面空白
        this.Shown += delegate
        {
            this.BeginInvoke((System.Windows.Forms.MethodInvoker)delegate
            {
                loading = true;
                try { LoadDay(currentDate); }
                finally { loading = false; }
                LayoutRecordRows();
                HighlightCurrentSlot();
                ScrollToCurrentSlot();
                this.Invalidate(true);
                this.Update();

                // 预热项目管理页缓存：首次切页前先构建好卡片，切页时直接显示
                if (projDirty)
                {
                    bool wasVisible = projPage.Visible;
                    projPage.Visible = true;   // 让 projFlow 拿到正确宽度
                    try { RefreshProjectPage(); }
                    catch { }
                    finally { projPage.Visible = wasVisible; }
                }
            });
        };

        Panel header = new Panel();
        header.Dock = DockStyle.Top;
        header.Height = headerH;
        header.BackColor = C_Bar;
        header.MouseDown += DragStart;
        header.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, 0, header.Height - 1, header.Width, header.Height - 1);
        };

        // 日期显示（仅日期文字区域可点击弹出日历，顶栏中间空白处不响应）
        dateLabel = new Label();
        dateLabel.Dock = DockStyle.Left;
        dateLabel.AutoSize = false;
        dateLabel.UseCompatibleTextRendering = false;  // 强制 GDI TextRenderer ClearType
        dateLabel.TextAlign = ContentAlignment.MiddleLeft;
        dateLabel.Padding = new Padding(12, 0, 8, 0);
        dateLabel.Font = headerFont;
        dateLabel.ForeColor = C_Text;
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
        closeBtn.BackColor = C_Bar;
        closeBtn.ForeColor = C_TextSub;
        closeBtn.Font = closeBtnFont;
        closeBtn.Click += delegate { this.Close(); };

        // 前一天 / 后一天 按钮
        Button prevBtn = new Button();
        prevBtn.Text = "◀";
        prevBtn.Width = 28;
        prevBtn.Dock = DockStyle.Right;
        prevBtn.FlatStyle = FlatStyle.Flat;
        prevBtn.FlatAppearance.BorderSize = 0;
        prevBtn.BackColor = C_Bar;
        prevBtn.ForeColor = C_TextSub;
        prevBtn.Font = slotFontBold;
        prevBtn.Click += delegate { SaveDay(); LoadDay(currentDate.AddDays(-1)); HighlightCurrentSlot(); };

        Button nextBtn = new Button();
        nextBtn.Text = "▶";
        nextBtn.Width = 28;
        nextBtn.Dock = DockStyle.Right;
        nextBtn.FlatStyle = FlatStyle.Flat;
        nextBtn.FlatAppearance.BorderSize = 0;
        nextBtn.BackColor = C_Bar;
        nextBtn.ForeColor = C_TextSub;
        nextBtn.Font = slotFontBold;
        nextBtn.Click += delegate { SaveDay(); LoadDay(currentDate.AddDays(1)); HighlightCurrentSlot(); };

        // 菜单按钮（集中其余功能）
        Button menuBtn = new Button();
        menuBtn.Text = "☰";
        menuBtn.Width = 34;
        menuBtn.Dock = DockStyle.Right;
        menuBtn.FlatStyle = FlatStyle.Flat;
        menuBtn.FlatAppearance.BorderSize = 0;
        menuBtn.BackColor = C_Bar;
        menuBtn.ForeColor = C_TextSub;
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
        lockBtn.BackColor = C_Bar;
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
        observeBtn.BackColor = C_Bar;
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

        // 工作记录页容器（原主界面内容整体移入，宽度保持 680）
        logPage = new Panel();
        logPage.Dock = DockStyle.Fill;
        logPage.BackColor = C_Win;
        logPage.Controls.Add(listPanel);
        logPage.Controls.Add(BuildCopyBar(width, copyH));
        logPage.Controls.Add(BuildTimerBar(width, timerH));
        logPage.Controls.Add(header);

        // 项目管理页容器
        projPage = new Panel();
        projPage.Dock = DockStyle.Fill;
        projPage.BackColor = C_Sub;
        projPage.Visible = false;
        BuildProjectPage();

        // 看板页容器
        kanbanPage = new Panel();
        kanbanPage.Dock = DockStyle.Fill;
        kanbanPage.BackColor = C_Sub;
        kanbanPage.Visible = false;
        BuildKanbanPage();

        // 时间线编辑页容器
        timelinePage = new Panel();
        timelinePage.Dock = DockStyle.Fill;
        timelinePage.BackColor = C_Sub;
        timelinePage.Visible = false;
        BuildTimelinePage();

        // 最左侧竖排页面切换栏
        railPanel = new Panel();
        railPanel.Dock = DockStyle.Left;
        railPanel.Width = railW;
        railPanel.BackColor = C_Bar;
        railPanel.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, railPanel.Width - 1, 0, railPanel.Width - 1, railPanel.Height);
        };
        BuildRailTabs();

        // 先加填充页、最后加左侧栏，保证 Docked 顺序正确
        this.Controls.Add(timelinePage);
        this.Controls.Add(kanbanPage);
        this.Controls.Add(projPage);
        this.Controls.Add(logPage);
        this.Controls.Add(railPanel);
        SwitchPage(0);

        // 悬停提示
        toolTip = new ToolTip();
        toolTip.InitialDelay = 300;
        UpdateLockTip();
        UpdateObserveTip();
        foreach (var kv in plusButtons) toolTip.SetToolTip(kv.Value, "写备注");

        BuildTray();
        this.KeyPreview = true;
        this.KeyDown += OnKeyDown;
        dpiReady = true;   // 界面构建完成，之后收到 WM_DPICHANGED 才做缩放
    }

    // 按当前行宽重排记录页每一行的右侧列：标签胶囊、项目胶囊、内容框、分隔线
    // （窗体首次显示后、以及跨屏 DPI 变化后都要调用；常量按 DpiRel 缩放）
    private void LayoutRecordRows()
    {
        if (listPanel == null) return;
        float rel = DpiRel;
        int realW = listPanel.ClientSize.Width;
        if (realW <= 0) return;
        int tagW = (int)Math.Round(104 * rel);
        int gap8 = (int)Math.Round(8 * rel);
        int gap6 = (int)Math.Round(6 * rel);
        int gap20 = (int)Math.Round(20 * rel);
        int tagX = realW - tagW - gap8;   // 标签胶囊右边缘距 row 右边 8px
        int projX = tagX - tagW - gap6;   // 项目胶囊在标签左侧
        int minContentW = Math.Max(24, (int)Math.Round(60 * rel));   // 屏幕很窄时内容框保底宽度
        foreach (var kv in rowPanels)
        {
            Panel row = kv.Value;
            row.Width = realW;
            ComboBox cb;
            if (tagBoxes.TryGetValue(kv.Key, out cb))
            {
                cb.Left = tagX;
                cb.Width = tagW;
            }
            Panel tagDot;
            if (tagDots.TryGetValue(kv.Key, out tagDot))
            {
                tagDot.Left = tagX;
                tagDot.Width = tagW;
                tagDot.Invalidate();  // 重绘，让 Paint 事件里的 p.Width 用新值
            }
            ComboBox pcb;
            if (projectBoxes.TryGetValue(kv.Key, out pcb))
            {
                pcb.Left = projX;
                pcb.Width = tagW;
            }
            Panel projDot;
            if (projDots.TryGetValue(kv.Key, out projDot))
            {
                projDot.Left = projX;
                projDot.Width = tagW;
                projDot.Invalidate();
            }
            TextBox tb;
            if (boxes.TryGetValue(kv.Key, out tb))
            {
                int tw = projX - tb.Left - gap6;
                if (tw < minContentW) tw = minContentW;
                tb.Width = tw;
            }
            TextBox nb;
            if (noteBoxes.TryGetValue(kv.Key, out nb))
            {
                int nw = projX - nb.Left - gap6;
                if (nw < minContentW) nw = minContentW;
                nb.Width = nw;
            }
        }
        foreach (var sep in separators)
            sep.Width = realW - gap20;
    }

    // 时间槽下方、计时器上方的自动复制条
    private Panel BuildCopyBar(int width, int barH)
    {
        Panel bar = new Panel();
        bar.Dock = DockStyle.Bottom;
        bar.Height = barH;
        bar.BackColor = C_Bar;
        bar.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, 0, 0, bar.Width, 0);
        };

        int fs = slotFont.Height;
        int btnH = Math.Max(fs + 10, 28);   // 按钮高度：至少 28px 容纳内置 Padding
        int btnY = (barH - btnH) / 2;

        Button copyBtn = new Button();
        copyBtn.Text = "自动复制";
        copyBtn.Bounds = new Rectangle(10, btnY, 120, btnH);
        copyBtn.FlatStyle = FlatStyle.Flat;
        copyBtn.FlatAppearance.BorderColor = C_Accent;
        copyBtn.BackColor = C_Accent;
        copyBtn.ForeColor = Color.White;
        copyBtn.Font = slotFont;
        copyBtn.Click += delegate { AutoCopyForward(); };
        bar.Controls.Add(copyBtn);

        Button reviewBtn = new Button();
        reviewBtn.Text = "复盘";
        reviewBtn.Bounds = new Rectangle(138, btnY, 70, btnH);
        reviewBtn.FlatStyle = FlatStyle.Flat;
        reviewBtn.FlatAppearance.BorderColor = C_Line;
        reviewBtn.BackColor = Color.White;
        reviewBtn.ForeColor = C_TextSub;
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
        f.Size = new Size((int)Math.Round(640 * DpiRel), (int)Math.Round(720 * DpiRel));
        f.MinimumSize = new Size((int)Math.Round(480 * DpiRel), (int)Math.Round(400 * DpiRel));
        f.StartPosition = FormStartPosition.CenterParent;
        f.MinimizeBox = false;
        f.BackColor = Color.FromArgb(245, 250, 255);
        Font reviewDialogFont = new Font("Microsoft YaHei UI", 9f * DpiRel, FontStyle.Regular);  // 比主界面小半级；随所在屏幕 DPI 缩放
        f.Font = reviewDialogFont;
        f.Disposed += delegate { try { reviewDialogFont.Dispose(); } catch { } };
        f.AutoScaleMode = AutoScaleMode.None;  // 阻止 WinForms 自动缩放控件位置/尺寸

        int fs = f.Font.Height;
        int btnH = Math.Max(fs + 10, 28);

        Panel rangeBar = new Panel();
        rangeBar.Dock = DockStyle.Top;
        rangeBar.Height = btnH + 20;   // 给 AutoSize 按钮留点空间，不要卡死高度
        rangeBar.BackColor = Color.FromArgb(235, 245, 255);

        FlowLayoutPanel flow = new FlowLayoutPanel();
        flow.Dock = DockStyle.Fill;
        flow.FlowDirection = FlowDirection.LeftToRight;
        flow.WrapContents = false;
        flow.Padding = new Padding(6, 6, 6, 6);
        flow.AutoSize = false;   // 关键：关掉 AutoSize 让按钮 Size 不被 PreferredSize 覆盖
        rangeBar.Controls.Add(flow);

        Panel customBar = new Panel();
        customBar.Dock = DockStyle.Top;
        customBar.Height = btnH + 16;
        customBar.BackColor = Color.FromArgb(245, 250, 255);
        customBar.Visible = false;

        DateTime today = DateTime.Now.Date;

        DateTimePicker dtpFrom = new DateTimePicker();
        dtpFrom.Format = DateTimePickerFormat.Custom;
        dtpFrom.CustomFormat = "yyyy-MM-dd";
        dtpFrom.Bounds = new Rectangle(10, 5, 120, btnH);
        dtpFrom.Value = today.AddDays(-29);

        Label lbTo = new Label();
        lbTo.Text = "至";
        lbTo.Bounds = new Rectangle(136, 8, 20, btnH - 4);
        lbTo.UseCompatibleTextRendering = false;
        lbTo.TextAlign = ContentAlignment.MiddleCenter;

        DateTimePicker dtpTo = new DateTimePicker();
        dtpTo.Format = DateTimePickerFormat.Custom;
        dtpTo.CustomFormat = "yyyy-MM-dd";
        dtpTo.Bounds = new Rectangle(162, 5, 120, btnH);
        dtpTo.Value = today;

        customBar.Controls.Add(dtpFrom);
        customBar.Controls.Add(lbTo);
        customBar.Controls.Add(dtpTo);

        Panel projBar = new Panel();
        projBar.Dock = DockStyle.Top;
        projBar.Height = 42;
        projBar.BackColor = Color.FromArgb(235, 245, 255);

        Label lbProj = new Label();
        lbProj.Text = "项目：";
        lbProj.AutoSize = true;
        lbProj.UseCompatibleTextRendering = false;
        lbProj.TextAlign = ContentAlignment.MiddleLeft;

        ComboBox cbProj = new ComboBox();
        cbProj.DropDownStyle = ComboBoxStyle.DropDownList;
        cbProj.Width = 200;
        cbProj.Items.Add("全部项目");
        foreach (string pr in projects) cbProj.Items.Add(pr);
        cbProj.SelectedIndex = 0;
        int projComboH = cbProj.PreferredHeight;
        lbProj.Location = new Point(10, (projBar.Height - lbProj.PreferredHeight) / 2);
        cbProj.Location = new Point(lbProj.Right + 6, (projBar.Height - projComboH) / 2);

        projBar.Controls.Add(lbProj);
        projBar.Controls.Add(cbProj);

        RichTextBox rtb = new RichTextBox();
        rtb.Dock = DockStyle.Fill;
        rtb.ReadOnly = true;
        rtb.BackColor = Color.White;
        rtb.BorderStyle = BorderStyle.None;
        rtb.WordWrap = true;

        f.Controls.Add(rtb);
        f.Controls.Add(customBar);
        f.Controls.Add(rangeBar);
        f.Controls.Add(projBar);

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
            string pf = cbProj.SelectedItem as string;
            BuildReviewReport(rtb, from, to, (pf == null || pf == "全部项目") ? null : pf);
        };

        for (int i = 0; i < rangeNames.Length; i++)
        {
            int idx = i;
            Button b = new Button();
            b.Text = rangeNames[i];
            b.AutoSize = true;          // 按内容自适应宽度，保证 3-4 字都能显示完整
            b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = Color.FromArgb(70, 130, 200);
            b.FlatAppearance.BorderSize = 1;
            b.Font = f.Font;
            b.Margin = new Padding(0, 0, 6, 0);   // 间距稍宽点，更透气
            b.Padding = new Padding(6, 2, 6, 2);  // 左右内边距，避免字贴边
            b.Click += delegate { sel = idx; render(); };
            btns[i] = b;
            flow.Controls.Add(b);
        }

        dtpFrom.ValueChanged += delegate { if (sel == rangeNames.Length - 1) render(); };
        dtpTo.ValueChanged += delegate { if (sel == rangeNames.Length - 1) render(); };
        cbProj.SelectedIndexChanged += delegate { render(); };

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

        // 复盘不含今日：今日可能还没过完，统计结束日最晚取到昨天
        DateTime yest = DateTime.Now.Date.AddDays(-1);
        if (to > yest) to = yest;
    }

    // 单日记录解析结果（复盘/甘特图/阶段统计会反复读同一批文件，必须缓存，否则项目×阶段×天数 重复读盘会卡死界面）
    private class ParsedDay
    {
        public Dictionary<string, string> Contents = new Dictionary<string, string>();
        public Dictionary<string, string> Tag = new Dictionary<string, string>();
        public Dictionary<string, string> Note = new Dictionary<string, string>();
        public Dictionary<string, string> Proj = new Dictionary<string, string>();
    }
    private Dictionary<string, ParsedDay> dayCache;

    private void WithDayCache(Action body)
    {
        Dictionary<string, ParsedDay> prev = dayCache;
        dayCache = new Dictionary<string, ParsedDay>(StringComparer.OrdinalIgnoreCase);
        try { body(); }
        finally { dayCache = prev; }
    }

    private ParsedDay GetParsedDay(string file)
    {
        ParsedDay pd;
        if (dayCache != null && dayCache.TryGetValue(file, out pd)) return pd;
        pd = new ParsedDay();
        string lastKey = null;
        foreach (string line in File.ReadAllLines(file, Encoding.UTF8))
        {
            string head = line.TrimStart();
            if (head.StartsWith("备注：") && lastKey != null)
            {
                pd.Note[lastKey] = head.Substring(3).Trim();
                continue;
            }
            string t = line.Trim();
            if (!t.StartsWith("- ")) continue;
            string rest = t.Substring(2);
            int sp = rest.IndexOf(' ');
            string key = sp > 0 ? rest.Substring(0, sp) : rest;
            string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
            lastKey = key;
            string tag, project, content;
            ParseSlotBody(body, out tag, out project, out content);
            pd.Contents[key] = content;
            pd.Tag[key] = tag;
            pd.Proj[key] = project;
        }
        if (dayCache != null) dayCache[file] = pd;
        return pd;
    }

    // 解析单日记录文件为 内容/标签/备注 三个映射
    private void ParseRecordFile(string file,
        Dictionary<string, string> contents,
        Dictionary<string, string> tagMap,
        Dictionary<string, string> noteMap,
        Dictionary<string, string> projMap)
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

            string tag, project, content;
            ParseSlotBody(body, out tag, out project, out content);
            contents[key] = content;
            tagMap[key] = tag;
            projMap[key] = project;
        }
    }

    private static string FmtDuration(int mins)
    {
        if (mins < 0) mins = 0;
        return (mins / 60) + "小时" + (mins % 60) + "分钟";
    }

    // 复盘报告用到的字号有限，缓存 Font 复用，避免每行 new 一个造成 GDI 句柄泄漏
    private readonly Dictionary<string, Font> reviewFonts = new Dictionary<string, Font>();

    private void AppendReviewLine(RichTextBox rtb, string text, bool bold, float size, Color color)
    {
        string fk = (bold ? "B" : "R") + size.ToString("0.##") + "@" + DpiRel.ToString("0.##");
        Font f;
        if (!reviewFonts.TryGetValue(fk, out f))
        {
            f = new Font("Microsoft YaHei", Math.Max(1f, size * DpiRel), bold ? FontStyle.Bold : FontStyle.Regular);
            reviewFonts.Add(fk, f);
        }
        rtb.SelectionStart = rtb.TextLength;
        rtb.SelectionLength = 0;
        rtb.SelectionFont = f;
        rtb.SelectionColor = color;
        rtb.AppendText(text + "\n");
    }

    private void BuildReviewReport(RichTextBox rtb, DateTime from, DateTime to, string projectFilter)
    {
        WithDayCache(delegate { BuildReviewReportCore(rtb, from, to, projectFilter); });
    }

    private void BuildReviewReportCore(RichTextBox rtb, DateTime from, DateTime to, string projectFilter)
    {
        int totalMin = 0;
        int records = 0;
        int activeDays = 0;
        // 有记录的工作日天数（工作日当天没记录的不计入分母）
        int workdayDays = 0;
        Dictionary<string, int> tagMin = new Dictionary<string, int>();
        Dictionary<string, int> projMin = new Dictionary<string, int>();
        // 项目 → 标签 → 分钟（项目内部再按类型标签细分）
        Dictionary<string, Dictionary<string, int>> projTagMin = new Dictionary<string, Dictionary<string, int>>();

        for (DateTime d = from; d <= to; d = d.AddDays(1))
        {
            string file = Path.Combine(RecordsDir, d.ToString("yyyy-MM-dd") + ".md");
            if (!File.Exists(file)) continue;

            ParsedDay pd;
            try { pd = GetParsedDay(file); }
            catch { continue; }
            Dictionary<string, string> contents = pd.Contents;
            Dictionary<string, string> tagMap = pd.Tag;
            Dictionary<string, string> noteMap = pd.Note;
            Dictionary<string, string> projMap = pd.Proj;

            bool dayHas = false;
            foreach (SlotInfo s in slots)
            {
                string c, t, n, pj;
                contents.TryGetValue(s.Key, out c);
                tagMap.TryGetValue(s.Key, out t);
                noteMap.TryGetValue(s.Key, out n);
                projMap.TryGetValue(s.Key, out pj);

                bool has = (c != null && c.Trim().Length > 0)
                        || (t != null && t.Trim().Length > 0)
                        || (n != null && n.Trim().Length > 0)
                        || (pj != null && pj.Trim().Length > 0);
                if (!has) continue;

                string proj = (pj == null || pj.Trim().Length == 0) ? "未分项目" : pj.Trim();
                if (!string.IsNullOrEmpty(projectFilter) && proj != projectFilter) continue;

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

                projMin.TryGetValue(proj, out cur);
                projMin[proj] = cur + dur;

                Dictionary<string, int> inner;
                if (!projTagMin.TryGetValue(proj, out inner))
                {
                    inner = new Dictionary<string, int>();
                    projTagMin[proj] = inner;
                }
                inner.TryGetValue(tag, out cur);
                inner[tag] = cur + dur;
            }
            if (dayHas)
            {
                activeDays++;
                if (IsWorkday(d)) workdayDays++;
            }
        }

        Color titleColor = Color.FromArgb(30, 60, 110);
        Color bodyColor = Color.FromArgb(60, 60, 60);
        const float bodySize = 7.5f;

        rtb.Clear();
        AppendReviewLine(rtb, "时间分析报告 - "
            + from.ToString("yyyy-MM-dd") + " 至 " + to.ToString("yyyy-MM-dd")
            + (string.IsNullOrEmpty(projectFilter) ? "" : "（" + projectFilter + "）"),
            true, 9.5f, titleColor);
        rtb.AppendText("\n");

        AppendReviewLine(rtb, "总览", true, 9f, titleColor);
        AppendReviewLine(rtb, "- 累计记录：" + FmtDuration(totalMin), false, bodySize, bodyColor);
        AppendReviewLine(rtb, "- 记录条数：" + records + "条", false, bodySize, bodyColor);
        AppendReviewLine(rtb, "- 活跃天数：" + activeDays + " 天", false, bodySize, bodyColor);
        int avg = activeDays > 0 ? (int)Math.Round((double)totalMin / activeDays) : 0;
        AppendReviewLine(rtb, "- 日均投入：" + FmtDuration(avg), false, bodySize, bodyColor);
        int wavg = workdayDays > 0 ? (int)Math.Round((double)totalMin / workdayDays) : 0;
        AppendReviewLine(rtb, "- 工作日日均投入：" + (workdayDays > 0 ? FmtDuration(wavg) : "暂无工作日记录")
            + (workdayDays > 0 ? "（" + workdayDays + " 个工作日）" : ""),
            false, bodySize, bodyColor);
        rtb.AppendText("\n");

        AppendReviewLine(rtb, "任务投入", true, 9f, titleColor);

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
        AppendReviewLine(rtb, "项目投入", true, 9f, titleColor);

        if (records == 0)
        {
            AppendReviewLine(rtb, "- 该时间段内没有记录", false, bodySize, bodyColor);
        }
        else
        {
            List<KeyValuePair<string, int>> plist =
                new List<KeyValuePair<string, int>>(projMin);
            plist.Sort(delegate (KeyValuePair<string, int> a, KeyValuePair<string, int> b)
            {
                return b.Value.CompareTo(a.Value);
            });

            foreach (KeyValuePair<string, int> kv in plist)
            {
                double pct = totalMin > 0 ? kv.Value * 100.0 / totalMin : 0;
                AppendReviewLine(rtb, "- " + kv.Key + "：合计" + FmtDuration(kv.Value)
                    + "，占比" + pct.ToString("0.#") + "%；",
                    false, bodySize, bodyColor);

                // 项目内部按类型标签细分
                Dictionary<string, int> inner = projTagMin[kv.Key];
                List<KeyValuePair<string, int>> ilist =
                    new List<KeyValuePair<string, int>>(inner);
                ilist.Sort(delegate (KeyValuePair<string, int> a, KeyValuePair<string, int> b)
                {
                    return b.Value.CompareTo(a.Value);
                });
                foreach (KeyValuePair<string, int> ikv in ilist)
                {
                    // 项目内部的占比以本项目合计为分母
                    double ipct = kv.Value > 0 ? ikv.Value * 100.0 / kv.Value : 0;
                    AppendReviewLine(rtb, "    · " + ikv.Key + "：" + FmtDuration(ikv.Value)
                        + "，占比" + ipct.ToString("0.#") + "%",
                        false, bodySize, Color.FromArgb(110, 110, 110));
                }
            }
        }

        rtb.AppendText("\n");
        AppendReviewLine(rtb, "统计口径：有记录（内容、标签、项目或备注任一非空）的时段按整段时长累加；8点前、22点后时段有记录时按 2 小时计。",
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
                // 项目标签同样沿用上一个时段（下拉末尾的"＋ 新建项目…"不是真实项目，排除）
                ComboBox jb = projectBoxes[s.Key];
                ComboBox pjb = projectBoxes[prev.Key];
                if (jb != null && pjb != null)
                {
                    string curProj = jb.SelectedItem as string;
                    string prevProj = pjb.SelectedItem as string;
                    if (string.IsNullOrEmpty(curProj) && !string.IsNullOrEmpty(prevProj) && prevProj != NewProjectItem)
                        jb.SelectedItem = prevProj;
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
    private Panel BuildTimerBar(int width, int barH)
    {
        Panel bar = new Panel();
        bar.Dock = DockStyle.Bottom;
        bar.Height = barH;
        bar.BackColor = C_Bar;
        bar.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, 0, 0, bar.Width, 0);
        };

        int fs = slotFont.Height;
        int midY = (barH - fs) / 2;
        int ctrlH = fs + 2;
        int btnH = Math.Max(fs + 10, 28);

        // 计时任务名输入框
        timerTaskBox = new TextBox();
        timerTaskBox.Bounds = new Rectangle(8, midY, 150, ctrlH);
        timerTaskBox.BorderStyle = BorderStyle.FixedSingle;
        timerTaskBox.BackColor = Color.White;
        timerTaskBox.ForeColor = C_Text;
        timerTaskBox.Multiline = false;
        timerTaskBox.WordWrap = false;
        timerTaskBox.ScrollBars = ScrollBars.None;
        timerTaskBox.KeyDown += delegate (object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) e.SuppressKeyPress = true; };

        // 标签选择（FlatStyle.System 自带原生边框，跟无边框的输入框区分开）
        timerTagBox = new ComboBox();
        timerTagBox.Bounds = new Rectangle(164, midY, 80, ctrlH);
        timerTagBox.DropDownStyle = ComboBoxStyle.DropDownList;
        timerTagBox.FlatStyle = FlatStyle.System;
        timerTagBox.Font = slotFont;
        timerTagBox.BackColor = Color.White;
        timerTagBox.ForeColor = C_TextSub;
        FillTagCombo(timerTagBox, null);

        // 项目选择（与时段行的项目胶囊同源，可在此直接新建）
        timerProjBox = new ComboBox();
        timerProjBox.Bounds = new Rectangle(248, midY, 104, ctrlH);
        timerProjBox.DropDownStyle = ComboBoxStyle.DropDownList;
        timerProjBox.FlatStyle = FlatStyle.System;
        timerProjBox.Font = slotFont;
        timerProjBox.BackColor = Color.White;
        timerProjBox.ForeColor = C_TextSub;
        FillProjectCombo(timerProjBox, null);
        timerProjBox.SelectedIndexChanged += delegate
        {
            if (loading) return;
            if ((timerProjBox.SelectedItem as string) == NewProjectItem) { AddProjectInline(timerProjBox); return; }
            dirty = true;
        };

        // 计时显示
        timerElapsedLabel = new Label();
        timerElapsedLabel.AutoSize = true;
        timerElapsedLabel.Text = "00:00:00";
        timerElapsedLabel.UseCompatibleTextRendering = false;
        timerElapsedLabel.ForeColor = C_Text;
        timerElapsedLabel.Font = slotFontBold;
        timerElapsedLabel.Location = new Point(360, midY);

        // 开始/结束按钮
        timerBtn = new Button();
        timerBtn.Text = "开始";
        timerBtn.Bounds = new Rectangle(width - 96, (barH - btnH) / 2, 88, btnH);
        timerBtn.FlatStyle = FlatStyle.Flat;
        timerBtn.FlatAppearance.BorderColor = C_Accent;
        timerBtn.BackColor = C_Accent;
        timerBtn.ForeColor = Color.White;
        timerBtn.Font = slotFont;
        timerBtn.Click += delegate { ToggleTimer(); };

        bar.Controls.Add(timerTaskBox);
        bar.Controls.Add(timerTagBox);
        bar.Controls.Add(timerProjBox);
        bar.Controls.Add(timerElapsedLabel);
        bar.Controls.Add(timerBtn);

        SetupPlaceholder(timerTaskBox, "\u8BA1\u65F6\u4EFB\u52A1\u540D\u79F0\u2026");

        return bar;
    }

    // ---------- 计时器 ----------
    private void ToggleTimer()
    {
        if (!timerRunning)
        {
            string name = GetCleanText(timerTaskBox);
            if (name.Length == 0)
            {
                MessageBox.Show("请先填写计时任务名称", "计时器", MessageBoxButtons.OK, MessageBoxIcon.Information);
                timerTaskBox.Focus();
                return;
            }
            timerTaskName = name;
            timerTaskTag = (timerTagBox.SelectedItem as string) ?? "";
            timerTaskProject = (timerProjBox.SelectedItem as string) ?? "";
            if (timerTaskProject == NewProjectItem) timerTaskProject = "";
            timerStart = DateTime.Now;
            timerRunning = true;
            timerBtn.Text = "结束";
            timerBtn.BackColor = C_Danger;
            timerBtn.FlatAppearance.BorderColor = C_Danger;
            timerElapsedLabel.Text = "00:00:00";
            timerElapsedLabel.ForeColor = C_AccentText;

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
            timerBtn.BackColor = C_Accent;
            timerBtn.FlatAppearance.BorderColor = C_Accent;
            timerElapsedLabel.ForeColor = C_Text;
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
        try
        {
            DateTime start = timerStart;
            string name = timerTaskName;
            string tag = timerTaskTag;
            string project = timerTaskProject;

            if (end <= start) return;

            // 用秒级精度计算分钟区间：起始分钟截掉秒，结束分钟向上取整
            int startMin = start.Hour * 60 + start.Minute;
            int endMin = end.Hour * 60 + end.Minute;
            if (end.Second > 0) endMin++;   // 结束秒>0 则多算 1 分钟
            if (endMin <= startMin) endMin = startMin + 1; // 至少覆盖 1 个分钟

            if (start.Date == end.Date)
            {
                ApplyTimerRange(start.Date, startMin, endMin, name, tag, project);
            }
            else
            {
                ApplyTimerRange(start.Date, startMin, 24 * 60, name, tag, project);
                ApplyTimerRange(end.Date, 0, endMin, name, tag, project);
            }

            if (currentDate == start.Date || currentDate == end.Date)
            {
                dirty = true;
                SaveDay();
            }
            ShowBalloon("计时结束", "已将「" + name + "」写入对应时段");
        }
        catch (Exception ex)
        {
            try { File.AppendAllText(Path.Combine(BaseDir, "crash.log"), DateTime.Now + " TIMER: " + ex + "\r\n"); }
            catch { }
            // 以前写入失败只留日志，界面上什么都不提示，用户以为已经记上了
            ShowBalloon("计时写入失败", "本次计时未能写入记录：" + ex.Message);
        }
    }

    // 把计时区间写入与它有交集的所有时段
    private void ApplyTimerRange(DateTime date, int startMin, int endMin, string name, string tag, string project)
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
                string existing = GetCleanText(boxes[key]);
                boxes[key].Text = existing.Length > 0 ? existing + "，" + name : name;
                if (!string.IsNullOrEmpty(tag) && tagBoxes[key].Items.Contains(tag))
                    tagBoxes[key].SelectedItem = tag;
                else if (string.IsNullOrEmpty(tag))
                    tagBoxes[key].SelectedIndex = 0;
                RefreshTagDot(key);
                if (!string.IsNullOrEmpty(project) && projectBoxes[key].Items.Contains(project))
                    projectBoxes[key].SelectedItem = project;
                else if (string.IsNullOrEmpty(project))
                    projectBoxes[key].SelectedIndex = 0;
                RefreshProjDot(key);
            }
            dirty = true;
            SaveDay();
            return;
        }

        // 非当前显示日期：直接更新对应的记录文件（必须保留原文件的备注行，不能重写时丢掉）
        string file = Path.Combine(RecordsDir, date.ToString("yyyy-MM-dd") + ".md");
        Dictionary<string, string[]> data = new Dictionary<string, string[]>();
        Dictionary<string, string> noteMap = new Dictionary<string, string>();
        if (File.Exists(file))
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
                if (!boxes.ContainsKey(key)) continue;
                lastKey = key;
                string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";
                string tg, pj, content;
                ParseSlotBody(body, out tg, out pj, out content);
                data[key] = new string[] { tg, content, pj };
            }
        }

        foreach (string key in affected)
        {
            string[] cur;
            if (!data.TryGetValue(key, out cur)) cur = new string[] { "", "", "" };
            string content = cur[1].Length > 0 ? cur[1] + "，" + name : name;
            string tg = string.IsNullOrEmpty(tag) ? cur[0] : tag;
            string pj = string.IsNullOrEmpty(project) ? cur[2] : project;
            data[key] = new string[] { tg, content, pj };
        }

        StringBuilder sb = new StringBuilder();
        sb.AppendLine("# " + date.ToString("yyyy-MM-dd") + " " + WeekdayCn(date) + " 工作记录");
        sb.AppendLine();
        foreach (var s in slots)
        {
            string[] cur;
            bool hasData = data.TryGetValue(s.Key, out cur);
            string note;
            bool hasNote = noteMap.TryGetValue(s.Key, out note) && !string.IsNullOrEmpty(note);
            if (!hasData && !hasNote) continue;
            string tg = hasData ? cur[0] : "";
            string content = hasData ? cur[1] : "";
            string pj = hasData ? cur[2] : "";
            if (content.Length == 0 && tg.Length == 0 && pj.Length == 0 && !hasNote) continue;
            string tagPart = tg.Length > 0 ? "[" + tg + "] " : "";
            string projPart = pj.Length > 0 ? "{" + pj + "} " : "";
            sb.AppendLine("- " + s.Key + " " + tagPart + projPart + content);
            if (hasNote) sb.AppendLine("  备注：" + note);
        }
        WriteAtomic(file, sb.ToString(), true);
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

        ToolStripMenuItem projItem = new ToolStripMenuItem("项目名称管理");
        projItem.Click += delegate { ShowProjectManager(); if (currentPage == 1) RefreshProjectPage(); };
        headerMenu.Items.Add(projItem);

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

        // 每次点击日期的弹出日历用完即释放，避免反复点日期累积窗口/GDI 句柄
        dropDown.Closed += delegate
        {
            try
            {
                if (this.IsHandleCreated)
                    this.BeginInvoke((System.Windows.Forms.MethodInvoker)delegate { try { dropDown.Dispose(); } catch { } });
            }
            catch { }
        };

        // 定位弹出位置：出现在组件左侧（按窗口所在屏幕的工作区判断边界，
        // 原来固定用 PrimaryScreen，窗口挪到扩展屏后日历会跑到主屏或出屏外）
        Point pt = anchor.PointToScreen(new Point(-cal.Width - 4, 0));
        Rectangle wa = Screen.FromControl(anchor).WorkingArea;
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
        // 托盘按系统小图标尺寸取帧（16/20/24 视 DPI），不用 32×32 硬缩
        trayIcon.Icon = CreateAppIcon(SystemInformation.SmallIconSize.Width);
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

    // 统计当前显示日期中正在使用某标签的时段数（含底部计时器）
    private int CountTagUsage(string tag)
    {
        int n = 0;
        foreach (ComboBox cb in tagBoxes.Values)
            if (string.Equals(cb.SelectedItem as string, tag, StringComparison.Ordinal)) n++;
        if (timerTagBox != null && string.Equals(timerTagBox.SelectedItem as string, tag, StringComparison.Ordinal)) n++;
        return n;
    }

    // 删除标签时，把当前显示日期里用到它的时段清空并立即落盘
    // 必须在 RefreshTagBoxes 之前执行，否则会被下拉框的"保留已删项"逻辑又塞回来
    private void ClearTagFromRecords(string tag)
    {
        bool hit = false;
        foreach (var kv in tagBoxes)
        {
            if (!string.Equals(kv.Value.SelectedItem as string, tag, StringComparison.Ordinal)) continue;
            kv.Value.SelectedIndex = 0;
            RefreshTagDot(kv.Key);
            hit = true;
        }
        if (timerTagBox != null && string.Equals(timerTagBox.SelectedItem as string, tag, StringComparison.Ordinal))
        {
            timerTagBox.SelectedIndex = 0;
            hit = true;
        }
        // 正在计时的任务若用的就是这个标签，一并取消，避免停止计时后又写回记录
        if (timerRunning && string.Equals(timerTaskTag, tag, StringComparison.Ordinal))
        {
            timerTaskTag = "";
            hit = true;
        }
        if (hit) { dirty = true; SaveDay(); }
    }

    // 统计当前显示日期中正在使用某项目的时段数
    private int CountProjectUsage(string project)
    {
        int n = 0;
        foreach (ComboBox cb in projectBoxes.Values)
            if (string.Equals(cb.SelectedItem as string, project, StringComparison.Ordinal)) n++;
        return n;
    }

    // 删除项目时，把当前显示日期里用到它的时段清空并立即落盘
    private void ClearProjectFromRecords(string project)
    {
        bool hit = false;
        foreach (var kv in projectBoxes)
        {
            if (!string.Equals(kv.Value.SelectedItem as string, project, StringComparison.Ordinal)) continue;
            kv.Value.SelectedIndex = 0;
            RefreshProjDot(kv.Key);
            hit = true;
        }
        if (timerProjBox != null && string.Equals(timerProjBox.SelectedItem as string, project, StringComparison.Ordinal))
        {
            timerProjBox.SelectedIndex = 0;
            hit = true;
        }
        // 正在计时的任务若用的就是这个项目，一并取消，避免停止计时后又写回记录
        if (timerRunning && string.Equals(timerTaskProject, project, StringComparison.Ordinal))
        {
            timerTaskProject = "";
            hit = true;
        }
        if (hit) { dirty = true; SaveDay(); }
    }

    // 对话框坐标基准：9.5pt @96dpi 时字体约 17px 高；高 DPI（如 150%）下字体约 26px 高，
    // 写死的 24px 按钮就装不下文字了，所以管理窗内所有写死坐标统一按字体比例缩放
    // （跨屏 DPI 变化后还要再乘 DpiRel，见 DpiRel 属性）
    private int Ds(int v)
    {
        if (dsBase < 0f) dsBase = (baseFont != null ? baseFont.Height : 17f) / 17f;
        return (int)Math.Round(v * dsBase * DpiRel);
    }

    // 当前屏幕 DPI 相对启动时所在屏幕 DPI 的倍率（跨屏移动时累计变化）
    private float DpiRel
    {
        get { return (baseDpi > 0 && uiDpi > 0) ? uiDpi / (float)baseDpi : 1f; }
    }

    // 备注展开时给行增加的高度（设计值 50px，按 DPI 缩放）
    private int NoteExtraHeight
    {
        get { return (int)Math.Round(50 * DpiRel); }
    }

    // 遍历"工作记录"目录下所有 md：kind 为 "tag"/"project"，
    // 把 oldValue 替换为 newValue（newValue 为 null 表示清除）。
    // apply=false 时只统计受影响的文件（天）数，不写盘。
    private int RewriteAllRecords(string kind, string oldValue, string newValue, bool apply)
    {
        int files = 0;
        string[] list;
        try { list = Directory.GetFiles(RecordsDir, "*.md"); }
        catch { return 0; }

        foreach (string file in list)
        {
            string[] lines;
            try { lines = File.ReadAllLines(file, Encoding.UTF8); }
            catch { continue; }

            bool changed = false;
            for (int i = 0; i < lines.Length; i++)
            {
                string t = lines[i].Trim();
                if (!t.StartsWith("- ")) continue;
                string rest = t.Substring(2);
                int sp = rest.IndexOf(' ');
                string key = sp > 0 ? rest.Substring(0, sp) : rest;
                string body = sp > 0 ? rest.Substring(sp + 1).TrimStart() : "";

                string tag, project, content;
                ParseSlotBody(body, out tag, out project, out content);
                if (kind == "tag")
                {
                    if (!string.Equals(tag, oldValue, StringComparison.Ordinal)) continue;
                    tag = newValue == null ? "" : newValue;
                }
                else
                {
                    if (!string.Equals(project, oldValue, StringComparison.Ordinal)) continue;
                    project = newValue == null ? "" : newValue;
                }

                changed = true;
                if (apply)
                {
                    string tagPart = tag.Length > 0 ? ("[" + tag + "] ") : "";
                    string projPart = project.Length > 0 ? ("{" + project + "} ") : "";
                    lines[i] = "- " + key + " " + tagPart + projPart + content;
                }
            }

            if (changed)
            {
                files++;
                if (apply)
                {
                    try { WriteAtomicLines(file, lines, true); }
                    catch { }
                }
            }
        }
        return files;
    }

    // 重命名标签：更新标签表 → 当前日期记录 → 全部历史 md（一步到位，不留旧名）
    private void RenameTagEverywhere(string oldName, string newName)
    {
        // 先刷新下拉项让新名字进入候选，再把当前选中旧名的时段改成新名，最后再刷一次去掉旧名残留
        RefreshTagBoxes();
        bool hit = false;
        foreach (var kv in tagBoxes)
        {
            if (!string.Equals(kv.Value.SelectedItem as string, oldName, StringComparison.Ordinal)) continue;
            kv.Value.SelectedItem = newName;
            RefreshTagDot(kv.Key);
            hit = true;
        }
        if (timerTagBox != null && string.Equals(timerTagBox.SelectedItem as string, oldName, StringComparison.Ordinal))
        {
            timerTagBox.SelectedItem = newName;
            hit = true;
        }
        // 正在计时的任务若用的就是这个标签，一并改名，避免停止计时后又写回旧名
        if (timerRunning && string.Equals(timerTaskTag, oldName, StringComparison.Ordinal)) timerTaskTag = newName;
        if (hit) dirty = true;
        if (dirty) SaveDay();       // 先落盘当前日期，避免与下面的全量重写互相覆盖
        RefreshTagBoxes();
        RewriteAllRecords("tag", oldName, newName, true);
    }

    // 重命名项目：同标签，作用于当前日期记录 + 全部历史 md
    private void RenameProjectEverywhere(string oldName, string newName)
    {
        // 隐藏标记要跟着项目名走，否则改名后该项目会在记录页"复活"
        int hidIdx = hiddenProjects.IndexOf(oldName);
        if (hidIdx >= 0) { hiddenProjects[hidIdx] = newName; SaveHiddenProjects(); }
        RefreshProjectBoxes();
        bool hit = false;
        foreach (var kv in projectBoxes)
        {
            if (!string.Equals(kv.Value.SelectedItem as string, oldName, StringComparison.Ordinal)) continue;
            kv.Value.SelectedItem = newName;
            RefreshProjDot(kv.Key);
            hit = true;
        }
        if (timerProjBox != null && string.Equals(timerProjBox.SelectedItem as string, oldName, StringComparison.Ordinal))
        {
            timerProjBox.SelectedItem = newName;
            hit = true;
        }
        if (timerRunning && string.Equals(timerTaskProject, oldName, StringComparison.Ordinal)) timerTaskProject = newName;
        if (hit) dirty = true;
        if (dirty) SaveDay();
        RefreshProjectBoxes();
        RewriteAllRecords("project", oldName, newName, true);

        // 项目字段数据一并改名（键为项目名）
        ProjectMeta meta;
        if (projectMeta.TryGetValue(oldName, out meta))
        {
            projectMeta.Remove(oldName);
            projectMeta[newName] = meta;
            SaveProjectMeta();
        }

        // 阶段历史 / 节点历史同样以项目名为键，不改名的话改名后甘特图、时间线里的阶段记录会全部"消失"（留在旧键下）
        List<StageEvent> sh;
        if (stageHistory.TryGetValue(oldName, out sh))
        {
            stageHistory.Remove(oldName);
            stageHistory[newName] = sh;
            SaveStageHistory();
        }
        List<NodeEvent> nh;
        if (nodeHistory.TryGetValue(oldName, out nh))
        {
            nodeHistory.Remove(oldName);
            nodeHistory[newName] = nh;
            SaveNodeHistory();
        }
        RefreshStageLogExcel();

        projDirty = true;
        if (currentPage == 1) RefreshProjectPage();
        else if (currentPage == 2) RefreshTimelinePage();
    }

    // 三选一对话框：返回 0=第一个按钮，1=第二个按钮，-1=取消/关闭
    private int AskThreeOptions(string title, string message, string b1, string b2)
    {
        Form dlg = new Form();
        dlg.Text = title;
        dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
        dlg.StartPosition = FormStartPosition.CenterParent;
        dlg.MaximizeBox = false;
        dlg.MinimizeBox = false;
        dlg.AutoScaleMode = AutoScaleMode.None;
        dlg.Font = baseFont;
        dlg.ClientSize = new Size(Ds(430), Ds(182));

        Label lb = new Label();
        lb.Text = message;
        lb.Font = baseFont;
        lb.UseCompatibleTextRendering = false;
        lb.Bounds = new Rectangle(Ds(14), Ds(14), Ds(402), Ds(106));

        int result = -1;
        Button bA = new Button();
        bA.Text = b1;
        bA.Bounds = new Rectangle(Ds(46), Ds(134), Ds(122), Ds(30));
        bA.Click += delegate { result = 0; dlg.Close(); };

        Button bB = new Button();
        bB.Text = b2;
        bB.Bounds = new Rectangle(Ds(176), Ds(134), Ds(122), Ds(30));
        bB.Click += delegate { result = 1; dlg.Close(); };

        Button bC = new Button();
        bC.Text = "取消";
        bC.Bounds = new Rectangle(Ds(306), Ds(134), Ds(122), Ds(30));
        bC.Click += delegate { result = -1; dlg.Close(); };

        dlg.Controls.Add(lb);
        dlg.Controls.Add(bA);
        dlg.Controls.Add(bB);
        dlg.Controls.Add(bC);
        dlg.CancelButton = bC;
        try { dlg.ShowDialog(this); }
        finally { dlg.Dispose(); }
        return result;
    }

    private void ShowTagManager()
    {
        int ctrlH = Ds(24);
        int btnH = Ds(26);

        Form dlg = new Form();
        dlg.Text = "标签管理";
        dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
        dlg.StartPosition = FormStartPosition.CenterParent;
        dlg.MaximizeBox = false;
        dlg.MinimizeBox = false;
        dlg.AutoScaleMode = AutoScaleMode.None;   // 不让 WinForms 二次缩放，坐标按字体比例自己算
        dlg.Font = baseFont;
        dlg.ClientSize = new Size(Ds(260), Ds(330));

        ListBox lb = new ListBox();
        lb.Bounds = new Rectangle(Ds(10), Ds(10), Ds(240), Ds(200));
        lb.Font = slotFont;
        foreach (string t in tags) lb.Items.Add(t);

        TextBox tb = new TextBox();
        tb.Bounds = new Rectangle(Ds(10), Ds(218), Ds(160), ctrlH);
        tb.BorderStyle = BorderStyle.FixedSingle;
        tb.Font = slotFont;
        tb.Multiline = false;
        tb.WordWrap = false;
        tb.ScrollBars = ScrollBars.None;
        tb.KeyDown += delegate (object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) e.SuppressKeyPress = true; };

        Button addBtn = new Button();
        addBtn.Text = "添加";
        addBtn.Bounds = new Rectangle(Ds(180), Ds(218), Ds(70), ctrlH);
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

        // 重命名选中项：连带把当前日期与全部历史记录中的旧标签一起替换
        Button renameBtn = new Button();
        renameBtn.Text = "重命名";
        renameBtn.Bounds = new Rectangle(Ds(129), Ds(252), Ds(115), btnH);
        renameBtn.Click += delegate
        {
            if (lb.SelectedIndex < 0) { MessageBox.Show("请先选中要重命名的标签"); return; }
            string oldName = (string)lb.SelectedItem;
            string v = PromptInput("重命名标签", "新的标签名称：", oldName);
            if (v == null) return;
            v = v.Trim();
            if (v.Length == 0 || v == oldName) return;
            if (tags.Contains(v)) { MessageBox.Show("标签已存在"); return; }
            int idx = lb.SelectedIndex;
            tags[idx] = v;
            lb.Items[idx] = v;
            SaveTags();
            RenameTagEverywhere(oldName, v);
        };

        Button delBtn = new Button();
        delBtn.Text = "删除选中";
        delBtn.Bounds = new Rectangle(Ds(10), Ds(252), Ds(115), btnH);
        delBtn.Click += delegate
        {
            if (lb.SelectedIndex < 0) { MessageBox.Show("请先选中要删除的标签"); return; }
            string v = (string)lb.SelectedItem;
            int usedCur = CountTagUsage(v);
            int usedHist = RewriteAllRecords("tag", v, v, false);   // 先统计涉及的历史天数
            int opt = AskThreeOptions("删除标签",
                "「" + v + "」当前在 " + usedCur + " 个时段中使用，历史记录涉及 " + usedHist + " 天。\r\n\r\n请选择处理方式：\r\n· 清除所有：把这些记录里的该标签一并清空\r\n· 仅删除：只从标签列表移除，记录内容保持不变",
                "清除所有", "仅删除");
            if (opt < 0) return;
            if (opt == 0 && MessageBox.Show(
                    "将从全部历史记录（" + usedHist + " 天）与当前记录中清除标签「" + v + "」，该操作不可撤销。\r\n是否继续？",
                    "清除所有", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;

            tags.Remove(v);
            lb.Items.RemoveAt(lb.SelectedIndex);
            SaveTags();
            if (opt == 0)
            {
                // 先清空记录中正在使用它的时段，再刷新下拉框，否则会被"保留已删项"逻辑塞回来
                ClearTagFromRecords(v);
                RefreshTagBoxes();
                RewriteAllRecords("tag", v, null, true);
            }
            else
            {
                RefreshTagBoxes();
            }
        };

        Button okBtn = new Button();
        okBtn.Text = "确定";
        okBtn.Bounds = new Rectangle(Ds(180), Ds(292), Ds(70), btnH);
        okBtn.DialogResult = DialogResult.OK;

        dlg.Controls.Add(lb);
        dlg.Controls.Add(tb);
        dlg.Controls.Add(addBtn);
        dlg.Controls.Add(renameBtn);
        dlg.Controls.Add(delBtn);
        dlg.Controls.Add(okBtn);
        dlg.AcceptButton = addBtn;

        // 对话框必须在关闭后显式释放，否则控件树与字体要等 GC 才回收
        try { dlg.ShowDialog(this); }
        finally { dlg.Dispose(); }
        // 即使用右上角关闭，也兜底同步一次
        SaveTags();
        RefreshTagBoxes();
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

    // 项目下拉框里的"即时新增"入口
    private const string NewProjectItem = "＋ 新建项目…";

    // 统一填充项目下拉框（第一项为"无项目"）
    private void FillProjectCombo(ComboBox cb, string preserve)
    {
        cb.BeginUpdate();
        cb.Items.Clear();
        cb.Items.Add("");
        // 设为"不显示"的项目不进下拉框；但当前记录/计时器已选中的项目要保留，避免内容丢失
        foreach (string pr in projects)
        {
            if (IsProjectHidden(pr) && pr != preserve) continue;
            cb.Items.Add(pr);
        }
        cb.Items.Add(NewProjectItem);
        // 已被删除但仍在使用中的项目临时保留，避免当前记录项目丢失
        if (!string.IsNullOrEmpty(preserve) && !cb.Items.Contains(preserve))
            cb.Items.Insert(cb.Items.Count - 1, preserve);
        if (preserve != null && cb.Items.Contains(preserve)) cb.SelectedItem = preserve;
        else cb.SelectedIndex = 0;
        cb.EndUpdate();
    }

    private void RefreshProjectBoxes()
    {
        bool prevLoading = loading;
        loading = true; // 重建下拉项时不触发 dirty
        try
        {
            foreach (ComboBox cb in projectBoxes.Values)
            {
                string sel = cb.SelectedItem as string;
                if (sel == NewProjectItem) sel = null;
                FillProjectCombo(cb, sel);
            }
            // 底部计时器的项目下拉同步刷新
            if (timerProjBox != null)
            {
                string tsel = timerProjBox.SelectedItem as string;
                if (tsel == NewProjectItem) tsel = null;
                FillProjectCombo(timerProjBox, tsel);
            }
        }
        finally
        {
            loading = prevLoading;
        }
        foreach (Panel p in projDots.Values) p.Invalidate();
    }

    // 行内即时新增项目：弹窗输入后写入列表并选中
    private void AddProjectInline(ComboBox cb)
    {
        string v = PromptInput("新建项目", "项目名称：", "");
        if (!string.IsNullOrEmpty(v))
        {
            v = v.Trim();
            if (v.Length > 0 && !projects.Contains(v))
            {
                projects.Add(v);
                RecordCreated(v);
                SaveProjects();
                projDirty = true;
            }
        }
        bool prevLoading = loading;
        loading = true;
        try { RefreshProjectBoxes(); }
        finally { loading = prevLoading; }

        if (!string.IsNullOrEmpty(v) && cb.Items.Contains(v))
        {
            cb.SelectedItem = v;
            dirty = true;
        }
        else
        {
            cb.SelectedIndex = 0;
        }
        if (cb.Parent != null) cb.Parent.Invalidate();
    }

    // 简易文本输入弹窗
    private string PromptInput(string title, string label, string def)
    {
        Form dlg = new Form();
        dlg.Text = title;
        dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
        dlg.StartPosition = FormStartPosition.CenterParent;
        dlg.MaximizeBox = false;
        dlg.MinimizeBox = false;
        dlg.AutoScaleMode = AutoScaleMode.None;
        dlg.ClientSize = new Size(Ds(300), Ds(112));
        dlg.Font = baseFont;

        Label lb = new Label();
        lb.Text = label;
        lb.Bounds = new Rectangle(Ds(12), Ds(14), Ds(276), Ds(22));
        lb.UseCompatibleTextRendering = false;

        TextBox tb = new TextBox();
        tb.Bounds = new Rectangle(Ds(12), Ds(38), Ds(276), Ds(25));
        tb.BorderStyle = BorderStyle.FixedSingle;
        tb.Font = slotFont;
        tb.Text = def ?? "";
        tb.SelectAll();

        Button ok = new Button();
        ok.Text = "确定";
        ok.Bounds = new Rectangle(Ds(138), Ds(72), Ds(70), Ds(28));
        ok.DialogResult = DialogResult.OK;

        Button cancel = new Button();
        cancel.Text = "取消";
        cancel.Bounds = new Rectangle(Ds(218), Ds(72), Ds(70), Ds(28));
        cancel.DialogResult = DialogResult.Cancel;

        dlg.Controls.Add(lb);
        dlg.Controls.Add(tb);
        dlg.Controls.Add(ok);
        dlg.Controls.Add(cancel);
        dlg.AcceptButton = ok;
        dlg.CancelButton = cancel;

        // 先取值再释放，Dispose 之后子控件不可再访问
        string text = null;
        try { if (dlg.ShowDialog(this) == DialogResult.OK) text = tb.Text; }
        finally { dlg.Dispose(); }
        return text;
    }

    // 项目管理：新增 / 重命名 / 删除 / 排序（顺序决定配色）
    private void ShowProjectManager()
    {
        int ctrlH = Ds(24);
        int btnH = Ds(26);

        Form dlg = new Form();
        dlg.Text = "项目管理";
        dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
        dlg.StartPosition = FormStartPosition.CenterParent;
        dlg.MaximizeBox = false;
        dlg.MinimizeBox = false;
        dlg.AutoScaleMode = AutoScaleMode.None;
        dlg.Font = baseFont;
        dlg.ClientSize = new Size(Ds(344), Ds(360));

        ListBox lb = new ListBox();
        lb.Bounds = new Rectangle(Ds(10), Ds(10), Ds(324), Ds(220));
        lb.DrawMode = DrawMode.OwnerDrawFixed;
        lb.ItemHeight = Ds(24);
        lb.BorderStyle = BorderStyle.FixedSingle;
        for (int i = 0; i < projects.Count; i++) lb.Items.Add(projects[i]);

        // "是否显示"：只控制该项目选不选进工作记录页的项目下拉，项目本身仍保留在这个列表里。
        // 用"设为不显示/恢复显示"的动作按钮而不是勾选框，避免"勾选=显示"被点反。
        Label stateLb = new Label();
        stateLb.Bounds = new Rectangle(Ds(108), Ds(313), Ds(140), Ds(20));
        stateLb.Font = slotFont;
        stateLb.BackColor = Color.Transparent;
        stateLb.TextAlign = ContentAlignment.MiddleLeft;
        stateLb.UseCompatibleTextRendering = false;

        Action syncVis = null;   // 选中项或隐藏状态变化后，刷新底部状态文字与按钮动作

        Button toggleBtn = new Button();
        toggleBtn.Bounds = new Rectangle(Ds(10), Ds(310), Ds(94), btnH);
        toggleBtn.Text = "设为不显示";
        toggleBtn.Enabled = false;   // 未选中项目时不可点
        toggleBtn.Click += delegate
        {
            int i = lb.SelectedIndex;
            if (i < 0 || i >= projects.Count) return;
            string name = projects[i];
            if (IsProjectHidden(name))
            {
                hiddenProjects.Remove(name);
            }
            else
            {
                // 今天已经用到它的时段会继续保留该项目（不能静默清空已写内容），先说明再确认
                int used = CountProjectUsage(name);
                if (used > 0 && MessageBox.Show(
                        "今天有 " + used + " 个时段用了项目「" + name + "」。\r\n"
                        + "设为不显示后它只会从下拉选项里消失，这些时段仍保留该项目，记录内容不受影响。\r\n\r\n是否继续？",
                        "设为不显示", MessageBoxButtons.OKCancel, MessageBoxIcon.Information) != DialogResult.OK) return;
                if (!hiddenProjects.Contains(name)) hiddenProjects.Add(name);
            }
            SaveHiddenProjects();
            RefreshProjectBoxes();
            lb.Invalidate();
            syncVis();
        };

        Action syncVis = delegate
        {
            int i = lb.SelectedIndex;
            if (i < 0 || i >= projects.Count)
            {
                stateLb.Text = "未选中项目";
                stateLb.ForeColor = C_TextSub;
                toggleBtn.Enabled = false;
                toggleBtn.Text = "设为不显示";
                return;
            }
            toggleBtn.Enabled = true;
            if (IsProjectHidden(projects[i]))
            {
                stateLb.Text = "状态：已隐藏";
                stateLb.ForeColor = C_Danger;
                toggleBtn.Text = "恢复显示";
            }
            else
            {
                stateLb.Text = "状态：显示中";
                stateLb.ForeColor = C_TextSub;
                toggleBtn.Text = "设为不显示";
            }
        };

        // 自绘：左侧柔和色块 + 项目名，直观反映配色
        lb.DrawItem += delegate (object s, DrawItemEventArgs e)
        {
            e.DrawBackground();
            if (e.Index >= 0 && e.Index < lb.Items.Count)
            {
                string name = (string)lb.Items[e.Index];
                bool hid = IsProjectHidden(name);
                int ci = e.Index % 4;
                Rectangle sw = new Rectangle(e.Bounds.X + 4, e.Bounds.Y + 4, Ds(36), e.Bounds.Height - 8);
                using (GraphicsPath gp = RoundedRect(sw.X, sw.Y, sw.Width, sw.Height, 8))
                using (SolidBrush b = new SolidBrush(TagBack[ci]))
                    e.Graphics.FillPath(b, gp);
                // 不显示的项目加后缀，一眼能看出哪些不会出现在工作记录页
                string disp = hid ? name + "（不显示）" : name;
                TextRenderer.DrawText(e.Graphics, disp, slotFont,
                    new Rectangle(sw.Right + 8, e.Bounds.Y, e.Bounds.Width - sw.Width - 16, e.Bounds.Height),
                    (e.State & DrawItemState.Selected) == DrawItemState.Selected ? SystemColors.HighlightText : (hid ? C_TextSub : C_Text),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
            }
        };

        TextBox tb = new TextBox();
        tb.Bounds = new Rectangle(Ds(10), Ds(240), Ds(236), ctrlH);
        tb.BorderStyle = BorderStyle.FixedSingle;
        tb.Font = slotFont;
        tb.KeyDown += delegate (object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) e.SuppressKeyPress = true; };

        // 重命名选中项（输入框填好后点"重命名"），当前日期与历史记录里的旧项目名一并替换
        Button renameBtn = new Button();
        renameBtn.Text = "重命名";
        renameBtn.Bounds = new Rectangle(Ds(256), Ds(240), Ds(78), ctrlH);
        renameBtn.Click += delegate
        {
            if (lb.SelectedIndex < 0) return;
            string oldName = projects[lb.SelectedIndex];
            string v = tb.Text.Trim();
            if (v.Length == 0) return;
            if (projects.Contains(v) && oldName != v) { MessageBox.Show("项目已存在"); return; }
            if (oldName == v) return;
            int idx = lb.SelectedIndex;
            projects[idx] = v;
            lb.Items[idx] = v;
            tb.Text = "";
            SaveProjects();
            RenameProjectEverywhere(oldName, v);
        };

        Button addBtn = new Button();
        addBtn.Text = "添加";
        addBtn.Bounds = new Rectangle(Ds(10), Ds(272), Ds(72), btnH);
        addBtn.Click += delegate
        {
            string v = tb.Text.Trim();
            if (v.Length == 0) return;
            if (projects.Contains(v)) { MessageBox.Show("项目已存在"); return; }
            projects.Add(v);
            RecordCreated(v);
            lb.Items.Add(v);
            tb.Text = "";
            SaveProjects();
            RefreshProjectBoxes();
        };

        Button delBtn = new Button();
        delBtn.Text = "删除选中";
        delBtn.Bounds = new Rectangle(Ds(88), Ds(272), Ds(96), btnH);
        delBtn.Click += delegate
        {
            if (lb.SelectedIndex < 0) return;
            string v = projects[lb.SelectedIndex];
            int usedCur = CountProjectUsage(v);
            int usedHist = RewriteAllRecords("project", v, v, false);   // 先统计涉及的历史天数
            int opt = AskThreeOptions("删除项目",
                "「" + v + "」当前在 " + usedCur + " 个时段中使用，历史记录涉及 " + usedHist + " 天。\r\n\r\n请选择处理方式：\r\n· 清除所有：把这些记录里的该项目一并清空\r\n· 仅删除：只从项目列表移除，记录内容保持不变",
                "清除所有", "仅删除");
            if (opt < 0) return;
            if (opt == 0 && MessageBox.Show(
                    "将从全部历史记录（" + usedHist + " 天）与当前记录中清除项目「" + v + "」，该操作不可撤销。\r\n是否继续？",
                    "清除所有", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;

            projects.RemoveAt(lb.SelectedIndex);
            lb.Items.RemoveAt(lb.SelectedIndex);
            if (hiddenProjects.Remove(v)) SaveHiddenProjects();
            SaveProjects();
            projDirty = true;
            if (opt == 0)
            {
                // 先清空记录中正在使用它的时段，再刷新下拉框，否则会被"保留已删项"逻辑塞回来
                ClearProjectFromRecords(v);
                RefreshProjectBoxes();
                RewriteAllRecords("project", v, null, true);
                // 阶段/节点历史与项目元数据一并清掉，避免以后新建同名项目时把旧数据"复活"
                projectMeta.Remove(v);
                stageHistory.Remove(v);
                nodeHistory.Remove(v);
                SaveProjectMeta();
                SaveStageHistory();
                SaveNodeHistory();
                RefreshStageLogExcel();
                projDirty = true;
            }
            else
            {
                RefreshProjectBoxes();
            }
        };

        Button upBtn = new Button();
        upBtn.Text = "上移";
        upBtn.Bounds = new Rectangle(Ds(192), Ds(272), Ds(64), btnH);
        upBtn.Click += delegate
        {
            int i = lb.SelectedIndex;
            if (i <= 0) return;
            string v = projects[i];
            projects.RemoveAt(i);
            projects.Insert(i - 1, v);
            lb.Items.RemoveAt(i);
            lb.Items.Insert(i - 1, v);
            lb.SelectedIndex = i - 1;
            SaveProjects();
            projDirty = true;
            lb.Invalidate();
            RefreshProjectBoxes();
        };

        Button downBtn = new Button();
        downBtn.Text = "下移";
        downBtn.Bounds = new Rectangle(Ds(262), Ds(272), Ds(64), btnH);
        downBtn.Click += delegate
        {
            int i = lb.SelectedIndex;
            if (i < 0 || i >= projects.Count - 1) return;
            string v = projects[i];
            projects.RemoveAt(i);
            projects.Insert(i + 1, v);
            lb.Items.RemoveAt(i);
            lb.Items.Insert(i + 1, v);
            lb.SelectedIndex = i + 1;
            SaveProjects();
            projDirty = true;
            lb.Invalidate();
            RefreshProjectBoxes();
        };

        lb.SelectedIndexChanged += delegate
        {
            if (lb.SelectedIndex >= 0) tb.Text = (string)lb.SelectedItem;
            syncVis();
        };

        Button okBtn = new Button();
        okBtn.Text = "关闭";
        okBtn.Bounds = new Rectangle(Ds(256), Ds(310), Ds(78), btnH);
        okBtn.DialogResult = DialogResult.OK;

        dlg.Controls.Add(lb);
        dlg.Controls.Add(tb);
        dlg.Controls.Add(renameBtn);
        dlg.Controls.Add(addBtn);
        dlg.Controls.Add(delBtn);
        dlg.Controls.Add(upBtn);
        dlg.Controls.Add(downBtn);
        dlg.Controls.Add(toggleBtn);
        dlg.Controls.Add(stateLb);
        dlg.Controls.Add(okBtn);
        dlg.CancelButton = okBtn;

        try { dlg.ShowDialog(this); }
        finally { dlg.Dispose(); }
        SaveProjects();
        RefreshProjectBoxes();
    }

    // ==================== 左侧页面切换栏 ====================
    private void BuildRailTabs()
    {
        tabLogLabel = MakeRailTab("工作记录", 0);
        tabProjLabel = MakeRailTab("项目管理", 1);
        tabTimelineLabel = MakeRailTab("时间线", 2);
        tabKanbanLabel = MakeRailTab("看板", 3);
        // Dock=Top：后添加的排在最上
        railPanel.Controls.Add(tabKanbanLabel);
        railPanel.Controls.Add(tabTimelineLabel);
        railPanel.Controls.Add(tabProjLabel);
        railPanel.Controls.Add(tabLogLabel);
    }

    private Label MakeRailTab(string text, int pageIndex)
    {
        Label lb = new Label();
        // 竖栏较窄，超过两字的标签按两字一行折行显示
        lb.Text = text.Length <= 2 ? text : text.Substring(0, 2) + "\n" + text.Substring(2);
        lb.Dock = DockStyle.Top;
        lb.Height = slotFont.Height * 2 + Ds(18);
        lb.Font = slotFontMedium;
        lb.TextAlign = ContentAlignment.MiddleCenter;
        lb.UseCompatibleTextRendering = false;
        lb.Cursor = Cursors.Hand;
        lb.Margin = Padding.Empty;
        int idx = pageIndex;
        lb.Click += delegate { SwitchPage(idx); };
        return lb;
    }

    private void SwitchPage(int idx)
    {
        currentPage = idx;
        if (logPage != null) logPage.Visible = (idx == 0);
        if (projPage != null) projPage.Visible = (idx == 1);
        if (timelinePage != null) timelinePage.Visible = (idx == 2);
        if (kanbanPage != null) kanbanPage.Visible = (idx == 3);
        StyleRailTab(tabLogLabel, idx == 0);
        StyleRailTab(tabProjLabel, idx == 1);
        StyleRailTab(tabTimelineLabel, idx == 2);
        StyleRailTab(tabKanbanLabel, idx == 3);
        if (idx == 1 && projDirty) RefreshProjectPage();
        if (idx == 3) RefreshKanbanPage();
        if (idx == 2 && timelineDirty) RefreshTimelinePage();
    }

    private void StyleRailTab(Label lb, bool active)
    {
        if (lb == null) return;
        lb.BackColor = active ? C_Accent : C_Bar;
        lb.ForeColor = active ? Color.White : C_TextSub;
    }

    // ==================== 项目管理页 ====================
    private void BuildProjectPage()
    {
        int barH = headerFont.Height + 14;

        Panel topBar = new Panel();
        topBar.Dock = DockStyle.Top;
        topBar.Height = barH;
        topBar.BackColor = C_Bar;
        topBar.MouseDown += DragStart;
        topBar.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, 0, topBar.Height - 1, topBar.Width, topBar.Height - 1);
        };

        Label title = new Label();
        title.Text = "项目管理";
        title.Font = headerFont;
        title.ForeColor = C_Text;
        title.BackColor = Color.Transparent;
        title.UseCompatibleTextRendering = false;
        title.TextAlign = ContentAlignment.MiddleLeft;
        title.Dock = DockStyle.Left;
        title.Width = TextRenderer.MeasureText(title.Text, headerFont).Width + Ds(30);
        title.Padding = new Padding(Ds(14), 0, 0, 0);
        topBar.Controls.Add(title);

        // 右侧沿用工作记录页样式：× 关闭、☰ 菜单
        Button closeBtn = new Button();
        closeBtn.Text = "×";
        closeBtn.Width = 34;
        closeBtn.Dock = DockStyle.Right;
        closeBtn.FlatStyle = FlatStyle.Flat;
        closeBtn.FlatAppearance.BorderSize = 0;
        closeBtn.BackColor = C_Bar;
        closeBtn.ForeColor = C_TextSub;
        closeBtn.Font = closeBtnFont;
        closeBtn.Click += delegate { this.Close(); };

        Button menuBtn = new Button();
        menuBtn.Text = "☰";
        menuBtn.Width = 34;
        menuBtn.Dock = DockStyle.Right;
        menuBtn.FlatStyle = FlatStyle.Flat;
        menuBtn.FlatAppearance.BorderSize = 0;
        menuBtn.BackColor = C_Bar;
        menuBtn.ForeColor = C_TextSub;
        menuBtn.Font = closeBtnFont;
        BuildProjectMenu();
        menuBtn.Click += delegate { projMenu.Show(menuBtn, new Point(0, menuBtn.Height)); };

        topBar.Controls.Add(menuBtn);
        topBar.Controls.Add(closeBtn);

        // 筛选栏：年份 / 结题状态
        int fh = slotFont.Height;
        int ctrlH = Math.Max(fh + 6, 26);
        Panel filterBar = new Panel();
        filterBar.Dock = DockStyle.Top;
        filterBar.Height = ctrlH + Ds(16);
        filterBar.BackColor = C_Win;
        filterBar.MouseDown += DragStart;
        filterBar.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, 0, filterBar.Height - 1, filterBar.Width, filterBar.Height - 1);
        };

        Label fLb = new Label();
        fLb.Text = "筛选";
        fLb.Font = slotFont;
        fLb.ForeColor = C_TextSub;
        fLb.BackColor = Color.Transparent;
        fLb.UseCompatibleTextRendering = false;
        fLb.TextAlign = ContentAlignment.MiddleLeft;
        fLb.Bounds = new Rectangle(Ds(12), 0, Ds(40), filterBar.Height);
        filterBar.Controls.Add(fLb);

        int fy = (filterBar.Height - ctrlH) / 2;
        int fx = Ds(12) + Ds(40) + Ds(6);

        projYearBox = MakeFilterCombo(fx, fy, Ds(88), ctrlH);
        projYearBox.Items.Add("全部年份");
        projYearBox.SelectedIndex = 0;
        projYearBox.SelectedIndexChanged += delegate { if (!filterLoading) RefreshProjectPage(); };
        filterBar.Controls.Add(projYearBox);
        fx += Ds(88) + Ds(8);

        projStatusBox = MakeFilterCombo(fx, fy, Ds(88), ctrlH);
        projStatusBox.Items.Add("未结题");
        projStatusBox.Items.Add("已结题");
        projStatusBox.Items.Add("全部");
        projStatusBox.SelectedIndex = 0;
        projStatusBox.SelectedIndexChanged += delegate { if (!filterLoading) RefreshProjectPage(); };
        filterBar.Controls.Add(projStatusBox);

        projFlow = new FlowLayoutPanel();
        projFlow.Dock = DockStyle.Fill;
        projFlow.FlowDirection = FlowDirection.TopDown;
        projFlow.WrapContents = false;
        projFlow.AutoScroll = true;
        projFlow.BackColor = C_Sub;
        projFlow.Padding = new Padding(Ds(10), Ds(8), Ds(10), Ds(8));

        projPage.Controls.Add(projFlow);
        projPage.Controls.Add(filterBar);
        projPage.Controls.Add(topBar);
    }

    private void BuildProjectMenu()
    {
        projMenu = new ContextMenuStrip();
        projMenu.Font = baseFont;
        projMenu.RenderMode = ToolStripRenderMode.Professional;

        ToolStripMenuItem newItem = new ToolStripMenuItem("新建项目");
        newItem.Click += delegate { AddProjectFromPage(); };
        projMenu.Items.Add(newItem);

        projMenu.Items.Add(new ToolStripSeparator());

        ToolStripMenuItem stageItem = new ToolStripMenuItem("阶段标签管理");
        stageItem.Click += delegate { ManageLabels("阶段标签管理", stageLabels, StageLabelsFile); };
        projMenu.Items.Add(stageItem);

        ToolStripMenuItem nodeItem = new ToolStripMenuItem("节点标签管理");
        nodeItem.Click += delegate { ManageLabels("节点标签管理", nodeLabels, NodeLabelsFile); };
        projMenu.Items.Add(nodeItem);

        ToolStripMenuItem conclItem = new ToolStripMenuItem("状态标签管理");
        conclItem.Click += delegate { ManageLabels("状态标签管理", conclusionLabels, ConclusionLabelsFile); };
        projMenu.Items.Add(conclItem);

        projMenu.Items.Add(new ToolStripSeparator());

        ToolStripMenuItem exportItem = new ToolStripMenuItem("导出 Excel");
        exportItem.Click += delegate { ExportProjectMeta(); };
        projMenu.Items.Add(exportItem);

        ToolStripMenuItem importItem = new ToolStripMenuItem("导入 Excel");
        importItem.Click += delegate { ImportProjectMeta(); };
        projMenu.Items.Add(importItem);
    }

    private void ExportProjectMeta()
    {
        string targetPath;
        using (SaveFileDialog sfd = new SaveFileDialog())
        {
            sfd.Filter = "Excel 文件 (*.xls)|*.xls";
            sfd.FileName = "项目管理_" + DateTime.Now.ToString("yyyyMMdd") + ".xls";
            if (sfd.ShowDialog(this) != DialogResult.OK) return;
            targetPath = sfd.FileName;
        }

        try
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
            sb.AppendLine("<?mso-application progid=\"Excel.Sheet\"?>");
            sb.AppendLine("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"");
            sb.AppendLine(" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">");
            sb.AppendLine(" <Worksheet ss:Name=\"项目管理\">");
            sb.AppendLine("  <Table>");
            sb.AppendLine("   <Row>");
            sb.AppendLine(XmlCell("项目名称"));
            sb.AppendLine(XmlCell("阶段"));
            sb.AppendLine(XmlCell("开始时间"));
            sb.AppendLine(XmlCell("结束时间"));
            sb.AppendLine(XmlCell("下个节点名称"));
            sb.AppendLine(XmlCell("下个节点时间"));
            sb.AppendLine(XmlCell("结题情况"));
            sb.AppendLine(XmlCell("创建时间"));
            sb.AppendLine("   </Row>");

            // 每个项目按阶段历史展开为多行；无阶段记录的项目也输出一行
            foreach (string pr in projects)
            {
                ProjectMeta m = GetMeta(pr);
                List<StageEvent> hist;
                if (stageHistory.TryGetValue(pr, out hist) && hist.Count > 0)
                {
                    List<StageEvent> sorted = new List<StageEvent>(hist);
                    sorted.Sort(delegate (StageEvent a, StageEvent b) { return String.CompareOrdinal(a.Start, b.Start); });
                    foreach (StageEvent e in sorted)
                    {
                        sb.AppendLine("   <Row>");
                        sb.AppendLine(XmlCell(pr));
                        sb.AppendLine(XmlCell(e.Stage));
                        sb.AppendLine(XmlCell(e.Start));
                        sb.AppendLine(XmlCell(e.End));
                        sb.AppendLine(XmlCell(m.Node));
                        sb.AppendLine(XmlCell(m.NodeTime));
                        sb.AppendLine(XmlCell(m.Conclusion));
                        sb.AppendLine(XmlCell(m.Created));
                        sb.AppendLine("   </Row>");
                    }
                }
                else
                {
                    sb.AppendLine("   <Row>");
                    sb.AppendLine(XmlCell(pr));
                    sb.AppendLine(XmlCell(""));
                    sb.AppendLine(XmlCell(""));
                    sb.AppendLine(XmlCell(""));
                    sb.AppendLine(XmlCell(m.Node));
                    sb.AppendLine(XmlCell(m.NodeTime));
                    sb.AppendLine(XmlCell(m.Conclusion));
                    sb.AppendLine(XmlCell(m.Created));
                    sb.AppendLine("   </Row>");
                }
            }

            sb.AppendLine("  </Table>");
            sb.AppendLine(" </Worksheet>");

            sb.AppendLine("</Workbook>");
            File.WriteAllText(targetPath, sb.ToString(), new UTF8Encoding(true));
            MessageBox.Show("已导出 " + projects.Count + " 个项目（含全部阶段历史）。", "导出", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show("导出失败：" + ex.Message, "导出", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void ImportProjectMeta()
    {
        string sourcePath;
        using (OpenFileDialog ofd = new OpenFileDialog())
        {
            ofd.Filter = "Excel 文件 (*.xls;*.xml)|*.xls;*.xml";
            if (ofd.ShowDialog(this) != DialogResult.OK) return;
            sourcePath = ofd.FileName;
        }

        try
        {
            XmlDocument doc = new XmlDocument();
            doc.Load(sourcePath);
            XmlNamespaceManager ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("x", "urn:schemas-microsoft-com:office:spreadsheet");
            XmlNodeList rows = doc.SelectNodes("//x:Worksheet/x:Table/x:Row", ns);
            if (rows == null || rows.Count == 0)
            {
                MessageBox.Show("未找到数据行");
                return;
            }

            int added = 0, updated = 0;
            List<string> header = null;
            bool first = true;
            HashSet<string> resetStage = new HashSet<string>();
            Dictionary<string, List<StageEvent>> oldHist = new Dictionary<string, List<StageEvent>>();
            foreach (XmlNode row in rows)
            {
                List<string> cells = GetRowCells(row, ns);
                if (first)
                {
                    first = false;
                    header = cells;
                    if (FindCol(header, "项目名称", -1) >= 0) continue; // 跳过表头
                    header = null;
                }
                string name = CellAt(cells, FindCol(header, "项目名称", 0));
                if (name.Length == 0) continue;

                string stage = CellAt(cells, FindCol(header, "阶段", 1));
                string start = CellAt(cells, FindCol(header, "开始时间", 2));
                string end = CellAt(cells, FindCol(header, "结束时间", 3));
                string node = CellAt(cells, FindCol(header, "下个节点名称", 4));
                string nodeTime = CellAt(cells, FindCol(header, "下个节点时间", 5));
                string concl = CellAt(cells, FindCol(header, "结题情况", 6));
                string created = CellAt(cells, FindCol(header, "创建时间", 7));

                if (!projects.Contains(name)) { projects.Add(name); added++; }
                ProjectMeta m = GetMeta(name);
                m.Stage = stage;
                m.Conclusion = concl;
                m.StageEnd = IsArchived(m) ? end : "";
                m.Node = node;
                m.NodeTime = nodeTime;
                if (!string.IsNullOrEmpty(created)) m.Created = created;
                updated++;

                // 导出文件里同一个项目有多行时就是它的完整阶段历史，按导入内容重建（保留同名同开始事件的锁定标记）
                if (stage.Length > 0)
                {
                    List<StageEvent> hist;
                    if (!stageHistory.TryGetValue(name, out hist))
                    {
                        hist = new List<StageEvent>();
                        stageHistory[name] = hist;
                    }
                    List<StageEvent> old;
                    if (resetStage.Add(name))
                    {
                        old = new List<StageEvent>(hist);
                        oldHist[name] = old;
                        hist.Clear();
                    }
                    else
                    {
                        oldHist.TryGetValue(name, out old);
                    }
                    StageEvent ev = new StageEvent { Stage = stage, Start = start, End = end };
                    if (old != null)
                    {
                        foreach (StageEvent oe in old)
                        {
                            if (oe.Stage == stage && oe.Start == start)
                            {
                                ev.StartLock = oe.StartLock;
                                ev.EndLock = oe.EndLock;
                                break;
                            }
                        }
                    }
                    hist.Add(ev);
                }
            }

            SaveProjects();
            SaveProjectMeta();
            SaveStageHistory();
            RefreshStageLogExcel();
            RefreshProjectBoxes();
            projDirty = true;
            if (currentPage == 1) RefreshProjectPage();
            MessageBox.Show("导入完成：新增 " + added + " 个项目，更新 " + updated + " 个项目。", "导入",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show("导入失败：" + ex.Message, "导入", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private ComboBox MakeFilterCombo(int x, int y, int w, int h)
    {
        ComboBox cb = new ComboBox();
        cb.Bounds = new Rectangle(x, y, w, h);
        cb.DropDownStyle = ComboBoxStyle.DropDownList;
        cb.FlatStyle = FlatStyle.Flat;
        cb.Font = slotFont;
        cb.BackColor = Color.White;
        cb.ForeColor = C_Text;
        return cb;
    }

    // ==================== 看板页 ====================
    private void BuildKanbanPage()
    {
        int barH = headerFont.Height + 14;

        Panel topBar = new Panel();
        topBar.Dock = DockStyle.Top;
        topBar.Height = barH;
        topBar.BackColor = C_Bar;
        topBar.MouseDown += DragStart;
        topBar.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, 0, topBar.Height - 1, topBar.Width, topBar.Height - 1);
        };

        Label title = new Label();
        title.Text = "看板";
        title.Font = headerFont;
        title.ForeColor = C_Text;
        title.BackColor = Color.Transparent;
        title.UseCompatibleTextRendering = false;
        title.TextAlign = ContentAlignment.MiddleLeft;
        title.Dock = DockStyle.Left;
        title.Width = TextRenderer.MeasureText(title.Text, headerFont).Width + Ds(30);
        title.Padding = new Padding(Ds(14), 0, 0, 0);
        topBar.Controls.Add(title);

        Button reviewBtn = new Button();
        reviewBtn.Text = "复盘";
        reviewBtn.Width = Ds(64);
        reviewBtn.Dock = DockStyle.Right;
        reviewBtn.FlatStyle = FlatStyle.Flat;
        reviewBtn.FlatAppearance.BorderSize = 0;
        reviewBtn.BackColor = C_Bar;
        reviewBtn.ForeColor = C_AccentText;
        reviewBtn.Font = slotFontBold;
        reviewBtn.Click += delegate { ShowStageReview(); };

        Button ganttBtn = new Button();
        ganttBtn.Text = "甘特图";
        ganttBtn.Width = Ds(64);
        ganttBtn.Dock = DockStyle.Right;
        ganttBtn.FlatStyle = FlatStyle.Flat;
        ganttBtn.FlatAppearance.BorderSize = 0;
        ganttBtn.BackColor = C_Bar;
        ganttBtn.ForeColor = C_AccentText;
        ganttBtn.Font = slotFontBold;
        ganttBtn.Click += delegate { GenerateGantt(); };

        Button closeBtn = new Button();
        closeBtn.Text = "×";
        closeBtn.Width = 34;
        closeBtn.Dock = DockStyle.Right;
        closeBtn.FlatStyle = FlatStyle.Flat;
        closeBtn.FlatAppearance.BorderSize = 0;
        closeBtn.BackColor = C_Bar;
        closeBtn.ForeColor = C_TextSub;
        closeBtn.Font = closeBtnFont;
        closeBtn.Click += delegate { this.Close(); };

        topBar.Controls.Add(reviewBtn);
        topBar.Controls.Add(ganttBtn);
        topBar.Controls.Add(closeBtn);

        kanbanBody = new Panel();
        kanbanBody.Dock = DockStyle.Fill;
        kanbanBody.AutoScroll = true;
        kanbanBody.BackColor = C_Sub;

        kanbanPage.Controls.Add(kanbanBody);
        kanbanPage.Controls.Add(topBar);
    }

    // 释放并移除全部子控件。
    // Controls.Clear() 只是解除引用，控件的窗口句柄、字体等 GDI 资源要等 GC 终结才归还，
    // 频繁重建页面（切页、改筛选、删除阶段）会不断累积句柄，最终表现为越用越卡。
    private static void DisposeChildren(Control parent)
    {
        if (parent == null) return;
        int n = parent.Controls.Count;
        if (n == 0) return;
        Control[] kids = new Control[n];
        for (int i = 0; i < n; i++) kids[i] = parent.Controls[i];
        parent.Controls.Clear();
        for (int i = 0; i < kids.Length; i++)
        {
            try { kids[i].Dispose(); }
            catch { }
        }
    }

    private void RefreshKanbanPage()
    {
        if (kanbanBody == null) return;
        kanbanBody.PerformLayout();
        DisposeChildren(kanbanBody);

        int contentW = kanbanBody.ClientSize.Width - 32;
        if (contentW < 300) contentW = 300;
        int half = (contentW - 12) / 2;
        int x0 = 16;
        int y = 10;

        DateTime today = DateTime.Now.Date;
        DateTime weekEnd = today.AddDays(7);
        DateTime monthEnd = today.AddDays(30);
        int thisYear = today.Year;

        int active = 0, thisYearCnt = 0, weekCnt = 0, monthCnt = 0;
        List<string> weekList = new List<string>();
        List<string> monthList = new List<string>();

        foreach (string pr in projects)
        {
            ProjectMeta m = GetMeta(pr);
            if (!IsArchived(m)) active++;

            DateTime cd;
            if (!string.IsNullOrEmpty(m.Created) && DateTime.TryParse(m.Created, out cd) && cd.Year == thisYear)
                thisYearCnt++;

            DateTime nd;
            if (!string.IsNullOrEmpty(m.NodeTime) && DateTime.TryParse(m.NodeTime, out nd))
            {
                if (nd.Date >= today && nd.Date <= weekEnd) { weekCnt++; weekList.Add(pr + " · " + nd.ToString("MM-dd")); }
                if (nd.Date >= today && nd.Date <= monthEnd) { monthCnt++; monthList.Add(pr + " · " + nd.ToString("MM-dd")); }
            }
        }

        kanbanBody.Controls.Add(MakeStatCard(x0, y, half, "进行中项目", active.ToString(), null));
        kanbanBody.Controls.Add(MakeStatCard(x0 + half + 12, y, half, "今年项目", thisYearCnt.ToString(), null));
        y += 12 + MakeStatCardHeight(null);
        kanbanBody.Controls.Add(MakeStatCard(x0, y, half, "下一周节点", weekCnt.ToString(), weekList));
        kanbanBody.Controls.Add(MakeStatCard(x0 + half + 12, y, half, "下一个月节点", monthCnt.ToString(), monthList));
    }

    private int MakeStatCardHeight(List<string> details)
    {
        int pad = 16;
        int bigH = kanbanBigFont.Height + 8;
        int labelH = slotFont.Height + 6;
        int detailH = slotFont.Height + 4;
        int h = pad + bigH + 4 + labelH + pad;
        if (details != null && details.Count > 0) h += 6 + details.Count * detailH;
        return h;
    }

    private Panel MakeStatCard(int x, int y, int w, string label, string big, List<string> details)
    {
        int pad = 16;
        int bigH = kanbanBigFont.Height + 8;
        int labelH = slotFont.Height + 6;
        int detailH = slotFont.Height + 4;
        int h = MakeStatCardHeight(details);

        Panel card = new Panel();
        card.Bounds = new Rectangle(x, y, w, h);
        card.BackColor = Color.White;
        card.Paint += delegate (object s, PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (Pen p = new Pen(C_Line))
            using (GraphicsPath gp = RoundedRect(0, 0, card.Width - 1, card.Height - 1, 8))
                e.Graphics.DrawPath(p, gp);
        };

        Label bigLb = new Label();
        bigLb.Text = big;
        bigLb.Font = kanbanBigFont;
        bigLb.ForeColor = C_Accent;
        bigLb.BackColor = Color.Transparent;
        bigLb.UseCompatibleTextRendering = false;
        bigLb.TextAlign = ContentAlignment.MiddleLeft;
        bigLb.Bounds = new Rectangle(pad, pad, w - pad * 2, bigH);
        card.Controls.Add(bigLb);

        Label lbl = new Label();
        lbl.Text = label;
        lbl.Font = slotFont;
        lbl.ForeColor = C_TextSub;
        lbl.BackColor = Color.Transparent;
        lbl.UseCompatibleTextRendering = false;
        lbl.TextAlign = ContentAlignment.MiddleLeft;
        lbl.Bounds = new Rectangle(pad, pad + bigH + 4, w - pad * 2, labelH);
        card.Controls.Add(lbl);

        if (details != null)
        {
            int dy = pad + bigH + 4 + labelH + 6;
            foreach (string d in details)
            {
                Label dl = new Label();
                dl.Text = d;
                dl.Font = slotFont;
                dl.ForeColor = C_Text;
                dl.BackColor = Color.Transparent;
                dl.UseCompatibleTextRendering = false;
                dl.TextAlign = ContentAlignment.MiddleLeft;
                dl.Bounds = new Rectangle(pad, dy, w - pad * 2, detailH);
                card.Controls.Add(dl);
                dy += detailH;
            }
        }
        return card;
    }

    // ==================== 时间线编辑页 ====================
    private void BuildTimelinePage()
    {
        int barH = headerFont.Height + 14;

        Panel topBar = new Panel();
        topBar.Dock = DockStyle.Top;
        topBar.Height = barH;
        topBar.BackColor = C_Bar;
        topBar.MouseDown += DragStart;
        topBar.Paint += delegate (object s, PaintEventArgs e)
        {
            using (Pen p = new Pen(C_Line))
                e.Graphics.DrawLine(p, 0, topBar.Height - 1, topBar.Width, topBar.Height - 1);
        };

        Label title = new Label();
        title.Text = "时间线编辑";
        title.Font = headerFont;
        title.ForeColor = C_Text;
        title.BackColor = Color.Transparent;
        title.UseCompatibleTextRendering = false;
        title.TextAlign = ContentAlignment.MiddleLeft;
        title.Dock = DockStyle.Left;
        title.Width = TextRenderer.MeasureText(title.Text, headerFont).Width + Ds(30);
        title.Padding = new Padding(Ds(14), 0, 0, 0);
        topBar.Controls.Add(title);

        Button closeBtn = new Button();
        closeBtn.Text = "×";
        closeBtn.Width = 34;
        closeBtn.Dock = DockStyle.Right;
        closeBtn.FlatStyle = FlatStyle.Flat;
        closeBtn.FlatAppearance.BorderSize = 0;
        closeBtn.BackColor = C_Bar;
        closeBtn.ForeColor = C_TextSub;
        closeBtn.Font = closeBtnFont;
        closeBtn.Click += delegate { this.Close(); };

        timelineFilterBox = new ComboBox();
        timelineFilterBox.DropDownStyle = ComboBoxStyle.DropDownList;
        timelineFilterBox.FlatStyle = FlatStyle.Flat;
        timelineFilterBox.Font = slotFont;
        timelineFilterBox.Width = Ds(150);
        timelineFilterBox.Dock = DockStyle.Right;
        timelineFilterBox.SelectedIndexChanged += delegate { RefreshTimelinePage(); };

        topBar.Controls.Add(title);
        topBar.Controls.Add(timelineFilterBox);
        topBar.Controls.Add(closeBtn);

        timelineBody = new Panel();
        timelineBody.Dock = DockStyle.Fill;
        timelineBody.AutoScroll = true;
        timelineBody.BackColor = C_Sub;

        timelinePage.Controls.Add(timelineBody);
        timelinePage.Controls.Add(topBar);
    }

    // 在控件自身的事件回调里直接重建页面，会把正在派发消息的那个控件 Dispose 掉，
    // 后续 WinForms 内部的鼠标/键盘处理就会访问已释放对象。改为消息循环下一轮再重建。
    private void BeginRefreshTimeline()
    {
        if (IsDisposed || !IsHandleCreated) return;
        try
        {
            this.BeginInvoke((MethodInvoker)delegate
            {
                if (!IsDisposed) RefreshTimelinePage();
            });
        }
        catch { }
    }

    private void RefreshTimelinePage()
    {
        if (timelineBody == null || timelineFilterBox == null) return;
        if (timelineLoading) return;
        timelineLoading = true;
        timelineDirty = false;   // 本次已按最新数据重建
        try
        {
            DisposeChildren(timelineBody);

            string cur = timelineFilterBox.SelectedItem as string;
            timelineFilterBox.Items.Clear();
            foreach (string pr in projects) timelineFilterBox.Items.Add(pr);
            // 默认选中第一个项目，保留上次选中
            if (cur != null && timelineFilterBox.Items.Contains(cur))
                timelineFilterBox.SelectedItem = cur;
            else if (timelineFilterBox.Items.Count > 0)
                timelineFilterBox.SelectedIndex = 0;

            string filter = timelineFilterBox.SelectedItem as string;
            if (string.IsNullOrEmpty(filter)) { timelineLoading = false; return; }

            int ctrlH = slotFont.Height + 8;
            int rowGap = 8;
            int x0 = 16;
            int stageColX = x0;
            int stageColW = 210;
            int startColX = stageColX + stageColW + 12;
            int startColW = 175;
            int endColX = startColX + startColW + 12;
            int endColW = 175;
            int y = 8;

            Label hint = new Label();
            hint.Text = "编辑各阶段起止时间，改动会同步到甘特图与导出。";
            hint.Font = slotFont;
            hint.ForeColor = C_TextSub;
            hint.BackColor = Color.Transparent;
            hint.UseCompatibleTextRendering = false;
            hint.TextAlign = ContentAlignment.MiddleLeft;
            hint.Bounds = new Rectangle(x0, y, 600, ctrlH);
            timelineBody.Controls.Add(hint);
            y += ctrlH + 6;

            Label hStage = MakeFieldLabel("阶段", stageColX, y, stageColW, ctrlH);
            Label hStart = MakeFieldLabel("开始时间", startColX, y, startColW, ctrlH);
            Label hEnd = MakeFieldLabel("结束时间", endColX, y, endColW, ctrlH);
            timelineBody.Controls.Add(hStage);
            timelineBody.Controls.Add(hStart);
            timelineBody.Controls.Add(hEnd);
            y += ctrlH + 6;

            bool any = false;
            foreach (string pr in projects)
            {
                if (filter != null && pr != filter) continue;
                List<StageEvent> hist;
                bool hasStage = stageHistory.TryGetValue(pr, out hist) && hist.Count > 0;
                List<NodeEvent> nodes;
                bool hasNode = nodeHistory.TryGetValue(pr, out nodes) && nodes.Count > 0;
                if (!hasStage && !hasNode) continue;
                any = true;

                Label prLb = new Label();
                prLb.Text = "▍" + pr;
                prLb.Font = slotFontBold;
                prLb.ForeColor = C_AccentText;
                prLb.BackColor = Color.Transparent;
                prLb.UseCompatibleTextRendering = false;
                prLb.TextAlign = ContentAlignment.MiddleLeft;
                prLb.Bounds = new Rectangle(x0, y, 600, ctrlH + 4);
                timelineBody.Controls.Add(prLb);
                y += ctrlH + 10;

                // 阶段
                if (hasStage)
                {
                    List<StageEvent> sorted = new List<StageEvent>(hist);
                    sorted.Sort(delegate (StageEvent a, StageEvent b) { return String.CompareOrdinal(a.Start, b.Start); });
                    foreach (StageEvent ev in sorted)
                    {
                        StageEvent captured = ev;
                        Label stLb = MakeFieldLabel(string.IsNullOrEmpty(ev.Stage) ? "(未命名)" : ev.Stage, stageColX, y, stageColW, ctrlH);
                        stLb.ForeColor = C_Text;
                        DateTimePicker sDp = MakeDateTimePicker(startColX, y, startColW, ctrlH, ev.Start,
                            delegate (string v) { captured.Start = v; ScheduleStagePersist(); });
                        DateTimePicker eDp = MakeDateTimePicker(endColX, y, endColW, ctrlH, ev.End,
                            delegate (string v) { captured.End = v; ScheduleStagePersist(); });
                        // 删除阶段
                        Button stDel = new Button();
                        stDel.Text = "✕";
                        stDel.Bounds = new Rectangle(endColX + endColW + 8, y, 28, ctrlH);
                        stDel.FlatStyle = FlatStyle.Flat;
                        stDel.FlatAppearance.BorderSize = 0;
                        stDel.BackColor = Color.Transparent;
                        stDel.ForeColor = C_TextSub;
                        stDel.Font = closeBtnFont;
                        stDel.TextAlign = ContentAlignment.MiddleCenter;
                        stDel.UseCompatibleTextRendering = true;
                        string capturedPrDel = pr;
                        stDel.Click += delegate
                        {
                            List<StageEvent> sh;
                            if (stageHistory.TryGetValue(capturedPrDel, out sh))
                            {
                                sh.Remove(captured);
                                if (sh.Count == 0) stageHistory.Remove(capturedPrDel);
                            }
                            SaveStageHistory();
                            RefreshStageLogExcel();
                            BeginRefreshTimeline();
                        };
                        timelineBody.Controls.Add(stLb);
                        timelineBody.Controls.Add(sDp);
                        timelineBody.Controls.Add(eDp);
                        timelineBody.Controls.Add(stDel);
                        y += ctrlH + rowGap;
                    }
                }

                // 节点
                if (hasNode)
                {
                    y += 4;
                    Label nHdr = new Label();
                    nHdr.Text = "  节点事项";
                    nHdr.Font = slotFont;
                    nHdr.ForeColor = C_TextSub;
                    nHdr.BackColor = Color.Transparent;
                    nHdr.UseCompatibleTextRendering = false;
                    nHdr.TextAlign = ContentAlignment.MiddleLeft;
                    nHdr.Bounds = new Rectangle(stageColX, y, stageColW, ctrlH);
                    timelineBody.Controls.Add(nHdr);
                    y += ctrlH + 4;

                    int nodeNameW = stageColW;
                    int nodeTimeW = startColW;
                    int nodeDelW = 28;

                    List<NodeEvent> nodeList = new List<NodeEvent>(nodes);
                    nodeList.Sort(delegate (NodeEvent a, NodeEvent b)
                    {
                        DateTime da = DateTime.MinValue, db = DateTime.MinValue;
                        bool pa = !string.IsNullOrEmpty(a.Time) && DateTime.TryParse(a.Time, out da);
                        bool pb = !string.IsNullOrEmpty(b.Time) && DateTime.TryParse(b.Time, out db);
                        if (pa && pb) return da.CompareTo(db);
                        if (!pa && !pb) return 0;
                        return pa ? -1 : 1; // 有时间在前
                    });
                    foreach (NodeEvent ne in nodeList)
                    {
                        NodeEvent captured = ne;
                        ComboBox nCb = new ComboBox();
                        nCb.Bounds = new Rectangle(stageColX, y, nodeNameW, ctrlH);
                        nCb.DropDownStyle = ComboBoxStyle.DropDown;
                        nCb.FlatStyle = FlatStyle.Flat;
                        nCb.Font = slotFont;
                        nCb.BackColor = Color.White;
                        nCb.ForeColor = C_Text;
                        nCb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                        nCb.AutoCompleteSource = AutoCompleteSource.ListItems;
                        RefreshNodeComboItems(nCb, ne.Node);
                        nCb.SelectedIndexChanged += delegate
                        {
                            string v = nCb.Text.Trim();
                            captured.Node = v;
                            SaveNodeHistory();
                        };
                        nCb.Leave += delegate
                        {
                            string v = nCb.Text.Trim();
                            if (v.Length > 0 && !nodeLabels.Contains(v))
                            {
                                nodeLabels.Add(v);
                                SaveOneLabelList(NodeLabelsFile, nodeLabels);
                                RefreshNodeComboItems(nCb, v);
                            }
                            captured.Node = v;
                            SaveNodeHistory();
                        };

                        DateTimePicker nDp = MakeDateTimePicker(startColX, y, nodeTimeW, ctrlH, ne.Time,
                            delegate (string v) { captured.Time = v; SaveNodeHistory(); });

                        // 锁定图标（自绘，点击切换）
                        int lockW = 20;
                        Panel lockPanel = new Panel();
                        lockPanel.Bounds = new Rectangle(startColX + nodeTimeW + 8, y + (ctrlH - lockW) / 2, lockW, lockW);
                        lockPanel.BackColor = Color.Transparent;
                        lockPanel.Cursor = Cursors.Hand;
                        bool nodeLocked = ne.Locked;
                        lockPanel.Paint += delegate (object ps, PaintEventArgs pe)
                        {
                            pe.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                            int w = lockPanel.Width, h = lockPanel.Height;
                            Color c = nodeLocked ? C_Accent : C_TextSub;
                            using (Pen p = new Pen(c, 1.5f))
                            using (SolidBrush b = new SolidBrush(nodeLocked ? c : Color.Transparent))
                            {
                                // 锁体（下方矩形，圆角）
                                int bx = 3, by = 8, bw = w - 6, bh = h - 8;
                                Rectangle body = new Rectangle(bx, by, bw, bh);
                                using (GraphicsPath gp = RoundedRect(bx, by, bw, bh, 3))
                                    pe.Graphics.FillPath(b, gp);
                                using (GraphicsPath gp = RoundedRect(bx, by, bw, bh, 3))
                                    pe.Graphics.DrawPath(p, gp);
                                // 锁环（上方弧形）
                                pe.Graphics.DrawArc(p, bx + 1, 3, bw - 2, 12, 180, 180);
                                // 钥匙孔
                                if (!nodeLocked)
                                {
                                    using (Pen kp = new Pen(c, 1f))
                                    {
                                        pe.Graphics.DrawEllipse(kp, bx + bw / 2 - 2, by + 3, 4, 4);
                                        pe.Graphics.DrawLine(kp, bx + bw / 2, by + 7, bx + bw / 2, by + bh - 3);
                                    }
                                }
                            }
                        };
                        lockPanel.Click += delegate
                        {
                            nodeLocked = !nodeLocked;
                            captured.Locked = nodeLocked;
                            nDp.Enabled = !nodeLocked;
                            lockPanel.Invalidate();
                            SaveNodeHistory();
                        };
                        nDp.Enabled = !ne.Locked;

                        // 删除
                        Button nDel = new Button();
                        nDel.Text = "✕";
                        nDel.Bounds = new Rectangle(lockPanel.Bounds.Right + 4, y, nodeDelW, ctrlH);
                        nDel.FlatStyle = FlatStyle.Flat;
                        nDel.FlatAppearance.BorderSize = 0;
                        nDel.BackColor = Color.Transparent;
                        nDel.ForeColor = C_TextSub;
                        nDel.Font = closeBtnFont;
                        nDel.TextAlign = ContentAlignment.MiddleCenter;
                        nDel.UseCompatibleTextRendering = true;
                        string capturedPr = pr;
                        nDel.Click += delegate
                        {
                            List<NodeEvent> nds;
                            if (nodeHistory.TryGetValue(capturedPr, out nds))
                            {
                                nds.Remove(captured);
                                if (nds.Count == 0) nodeHistory.Remove(capturedPr);
                            }
                            SaveNodeHistory();
                            BeginRefreshTimeline();
                        };

                        timelineBody.Controls.Add(nCb);
                        timelineBody.Controls.Add(nDp);
                        timelineBody.Controls.Add(lockPanel);
                        timelineBody.Controls.Add(nDel);
                        y += ctrlH + rowGap;
                    }
                }

                // 添加节点按钮
                {
                    Button addNodeBtn = new Button();
                    addNodeBtn.Text = "+ 添加节点";
                    addNodeBtn.FlatStyle = FlatStyle.Flat;
                    addNodeBtn.FlatAppearance.BorderSize = 0;
                    addNodeBtn.BackColor = C_Accent;
                    addNodeBtn.ForeColor = Color.White;
                    addNodeBtn.Font = slotFont;
                    addNodeBtn.TextAlign = ContentAlignment.MiddleCenter;
                    addNodeBtn.UseCompatibleTextRendering = true;
                    addNodeBtn.AutoSize = true;
                    addNodeBtn.Bounds = new Rectangle(stageColX, y, 110, ctrlH);
                    string capturedPr = pr;
                    addNodeBtn.Click += delegate
                    {
                        List<NodeEvent> nds;
                        if (!nodeHistory.TryGetValue(capturedPr, out nds))
                        {
                            nds = new List<NodeEvent>();
                            nodeHistory[capturedPr] = nds;
                        }
                        nds.Add(new NodeEvent { Node = "", Time = DateTime.Now.ToString("yyyy-MM-dd HH:mm") });
                        SaveNodeHistory();
                        BeginRefreshTimeline();
                    };
                    timelineBody.Controls.Add(addNodeBtn);
                    y += ctrlH + 8;
                }
                y += 8;
            }

            if (!any)
            {
                Label empty = new Label();
                empty.Text = "暂无时间线数据。请先在「项目管理」中切换阶段以生成时间线。";
                empty.Font = slotFont;
                empty.ForeColor = C_TextSub;
                empty.BackColor = Color.Transparent;
                empty.UseCompatibleTextRendering = false;
                empty.TextAlign = ContentAlignment.MiddleLeft;
                empty.Bounds = new Rectangle(x0, y, 600, ctrlH);
                timelineBody.Controls.Add(empty);
            }
        }
        finally { timelineLoading = false; }
    }

    // ---------- 甘特图生成 ----------
    private static DateTime ParseDateSafe(string s, DateTime fallback)
    {
        DateTime d;
        if (!string.IsNullOrEmpty(s) && DateTime.TryParse(s, out d)) return d.Date;
        return fallback;
    }

    private void GenerateGantt()
    {
        WithDayCache(delegate { GenerateGanttCore(); });
    }

    private void GenerateGanttCore()
    {
        DateTime today = DateTime.Now.Date;
        List<string> rowProjects = new List<string>();
        List<List<GanttSeg>> rowSegs = new List<List<GanttSeg>>();
        List<List<NodeEvent>> rowNodes = new List<List<NodeEvent>>();

        foreach (string pr in projects)
        {
            ProjectMeta meta = GetMeta(pr);
            List<GanttSeg> segs = new List<GanttSeg>();

            List<StageEvent> hist;
            if (stageHistory.TryGetValue(pr, out hist) && hist.Count > 0)
            {
                List<StageEvent> sorted = new List<StageEvent>(hist);
                sorted.Sort(delegate (StageEvent a, StageEvent b) { return String.CompareOrdinal(a.Start, b.Start); });
                for (int i = 0; i < sorted.Count; i++)
                {
                    DateTime s = ParseDateSafe(sorted[i].Start, today);
                    DateTime e;
                    if (!string.IsNullOrEmpty(sorted[i].End))
                        e = ParseDateSafe(sorted[i].End, today);
                    else if (i + 1 < sorted.Count)
                        e = ParseDateSafe(sorted[i + 1].Start, today);
                    else
                        e = today;
                    if (e < s) e = s;
                    segs.Add(new GanttSeg { Start = s, End = e, Stage = sorted[i].Stage });
                }
            }
            else if (!string.IsNullOrEmpty(meta.Stage))
            {
                DateTime s = ParseDateSafe(meta.Created, today);
                if (s > today) s = today;
                segs.Add(new GanttSeg { Start = s, End = today, Stage = meta.Stage });
            }

            if (segs.Count == 0) continue;
            rowProjects.Add(pr);
            rowSegs.Add(segs);
            List<NodeEvent> rn;
            if (!nodeHistory.TryGetValue(pr, out rn)) rn = new List<NodeEvent>();
            rowNodes.Add(rn);
        }

        if (rowProjects.Count == 0)
        {
            MessageBox.Show("暂无可绘制的项目阶段数据。请先在「项目管理」中设置项目阶段。", "甘特图",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        DateTime minD = DateTime.MaxValue, maxD = DateTime.MinValue;
        foreach (List<GanttSeg> segs in rowSegs)
            foreach (GanttSeg seg in segs)
            {
                if (seg.Start < minD) minD = seg.Start;
                if (seg.End > maxD) maxD = seg.End;
            }
        if (maxD < minD) maxD = minD;
        minD = minD.AddDays(-3);
        maxD = maxD.AddDays(3);
        int days = (maxD - minD).Days + 1;

        int leftW = 150;
        int rowH = 46;
        if (rowProjects.Count > 50) rowH = Math.Max(18, 2300 / rowProjects.Count);   // 项目很多时压缩行高，避免位图过大
        int padX = 16;
        int chartX0 = padX + leftW;

        // 刻度间隔：保证相邻刻度之间至少约 48px，避免日期标签互相重叠
        int labelStep;
        if (days <= 12) labelStep = 1;
        else if (days <= 30) labelStep = 2;
        else if (days <= 90) labelStep = 7;
        else if (days <= 240) labelStep = 14;
        else labelStep = 30;

        int dayW = 48 / labelStep;
        if (dayW < 4) dayW = 4;

        int chartW = days * dayW;
        // 年份跨度很大时限制总宽度，避免创建上百 MB 的位图导致卡顿/OOM
        const int MaxChartW = 8000;
        if (chartW > MaxChartW)
        {
            chartW = MaxChartW;
            dayW = Math.Max(1, chartW / Math.Max(1, days));
            int needStep = (int)Math.Ceiling(50.0 / Math.Max(0.05, (double)chartW / Math.Max(1, days)));
            if (needStep > labelStep) labelStep = needStep;
        }
        double pxPerDay = (double)chartW / Math.Max(1, days);
        int width = padX + leftW + chartW + padX;

        // 阶段 → 颜色（按首次出现顺序）；图例按「阶段」而非「项目」
        List<string> stageOrder = new List<string>();
        Dictionary<string, Color> stageColor = new Dictionary<string, Color>();
        int si = 0;
        foreach (List<GanttSeg> segs in rowSegs)
            foreach (GanttSeg seg in segs)
                if (!string.IsNullOrEmpty(seg.Stage) && !stageColor.ContainsKey(seg.Stage))
                {
                    stageColor[seg.Stage] = GanttPalette[si % GanttPalette.Length];
                    stageOrder.Add(seg.Stage);
                    si++;
                }

        using (Font tf = new Font("Microsoft YaHei UI", 13f, FontStyle.Bold))
        using (Font sf = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular))
        using (Font bf = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold))
        using (Font mf = new Font("Microsoft YaHei UI", 7f, FontStyle.Regular))
        {
            // 按字体实际行高排布，保证标题/副标题/日期刻度互不重叠
            int titleY = 8;
            int subY = titleY + tf.Height + 8;
            int labelY = subY + sf.Height + 10;
            int axisY = labelY + sf.Height + 8;
            int chartBottom = axisY + rowProjects.Count * rowH;

            // 图例换行布局（按阶段）
            List<float> lgX = new List<float>();
            List<float> lgY = new List<float>();
            float lx = padX;
            float ly = 0;
            float lRowH = 22f;
            for (int r = 0; r < stageOrder.Count; r++)
            {
                float itemW = 14 + 8 + TextRenderer.MeasureText(stageOrder[r], sf).Width;
                if (lx + itemW > width - padX && lx > padX) { lx = padX; ly += lRowH; }
                lgX.Add(lx);
                lgY.Add(ly);
                lx += itemW + 26;
            }
            int height = chartBottom + 52 + (int)(ly + lRowH) + 14;

            using (Bitmap bmp = new Bitmap(width, height))
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                g.Clear(Color.White);

                using (SolidBrush textBrush = new SolidBrush(Color.FromArgb(40, 44, 52)))
                using (SolidBrush subBrush = new SolidBrush(Color.FromArgb(150, 155, 162)))
                using (SolidBrush altBrush = new SolidBrush(Color.FromArgb(250, 251, 252)))
                using (SolidBrush todayBrush = new SolidBrush(Color.FromArgb(232, 92, 108)))
                using (Pen gridPen = new Pen(Color.FromArgb(238, 241, 244)))
                using (Pen axisPen = new Pen(Color.FromArgb(222, 226, 232)))
                using (Pen todayPen = new Pen(Color.FromArgb(232, 92, 108)))
                {
                    todayPen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dash;

                    g.DrawString("项目阶段甘特图", tf, textBrush, padX, titleY);
                    g.DrawString(minD.ToString("yyyy-MM-dd") + " ~ " + maxD.ToString("yyyy-MM-dd"), sf, subBrush, padX, subY);

                    // 日期刻度
                    for (int d = 0; d <= days; d++)
                    {
                        int x = chartX0 + (int)Math.Round(d * pxPerDay);
                        if (d % labelStep == 0)
                        {
                            g.DrawLine(gridPen, x, axisY, x, chartBottom);
                            g.DrawString(minD.AddDays(d).ToString("MM-dd"), sf, subBrush, x - 15, labelY);
                        }
                    }
                    g.DrawLine(axisPen, chartX0, axisY, chartX0 + chartW, axisY);

                    // 今日竖线（标签放图表下方，避免与标题/时间轴重叠）
                    if (today >= minD && today <= maxD)
                    {
                        int tx = chartX0 + (int)Math.Round((today - minD).TotalDays * pxPerDay);
                        g.DrawLine(todayPen, tx, axisY, tx, chartBottom);
                        g.DrawString("今天", sf, todayBrush, tx - 12, chartBottom + 2);
                    }

                    // 行
                    Dictionary<string, int> segTagMin = new Dictionary<string, int>();
                    for (int r = 0; r < rowProjects.Count; r++)
                    {
                        int y = axisY + r * rowH;
                        if (r % 2 == 0)
                            g.FillRectangle(altBrush, chartX0, y, chartW, rowH);

                        g.DrawString(rowProjects[r], bf, textBrush, padX, y + (rowH - 20) / 2);

                        foreach (GanttSeg seg in rowSegs[r])
                        {
                            Color c;
                            if (!stageColor.TryGetValue(seg.Stage, out c)) continue;
                            int x1 = chartX0 + (int)Math.Round((seg.Start - minD).TotalDays * pxPerDay);
                            int x2 = chartX0 + (int)Math.Round((seg.End - minD).TotalDays * pxPerDay);
                            if (x2 <= x1) x2 = x1 + Math.Max(2, (int)Math.Round(pxPerDay));
                            int w = x2 - x1;
                            Rectangle rect = new Rectangle(x1, y + 6, w, 18);
                            using (GraphicsPath gp = RoundedRect(rect.X, rect.Y, rect.Width, rect.Height, 6))
                            using (SolidBrush fb = new SolidBrush(c))
                                g.FillPath(fb, gp);

                            // 色块下方居中标注该阶段实际投入总时长（随色块长度居中）
                            int segMin, segRec, segDays;
                            CollectWorkInRange(seg.Start, seg.End, rowProjects[r],
                                out segMin, out segRec, out segDays, segTagMin);
                            string segLbl = FmtShortDuration(segMin);
                            SizeF segLblSz = g.MeasureString(segLbl, mf);
                            float segLblX = x1 + (w - segLblSz.Width) / 2f;
                            if (segLblX < x1) segLblX = x1;
                            g.DrawString(segLbl, mf, Brushes.Black, segLblX, y + 27);
                        }

                        // 节点：空心圆点
                        List<NodeEvent> rn = rowNodes[r];
                        if (rn.Count > 0)
                        {
                            using (Pen nodePen = new Pen(Color.FromArgb(80, 80, 80), 2f))
                            {
                                foreach (NodeEvent ne in rn)
                                {
                                    DateTime nt;
                                    if (string.IsNullOrEmpty(ne.Time) || !DateTime.TryParse(ne.Time, out nt)) continue;
                                    int nx = chartX0 + (int)Math.Round((nt - minD).TotalDays * pxPerDay);
                                    if (nx < chartX0 - 3 || nx > chartX0 + chartW + 3) continue;
                                    int nr = 5;
                                    g.DrawEllipse(nodePen, nx - nr, y + 12, nr * 2, nr * 2);
                                }
                            }
                        }

                        g.DrawLine(gridPen, padX, y + rowH, width - padX, y + rowH);
                    }

                    // 项目列与图表区分隔线
                    g.DrawLine(axisPen, chartX0, axisY, chartX0, chartBottom);

                    // 图例（阶段 → 颜色）
                    int lgTitleY = chartBottom + 28;
                    g.DrawString("图例", bf, subBrush, padX, lgTitleY);
                    int lgBaseY = lgTitleY + 24;
                    for (int r = 0; r < stageOrder.Count; r++)
                    {
                        float x = lgX[r];
                        float y = lgBaseY + lgY[r];
                        Color c = stageColor[stageOrder[r]];
                        using (GraphicsPath gp = RoundedRect((int)x, (int)y, 14, 14, 3))
                        using (SolidBrush fb = new SolidBrush(c))
                            g.FillPath(fb, gp);
                        g.DrawString(stageOrder[r], sf, textBrush, x + 20, y - 1);
                    }

                    string path = Path.Combine(BaseDir, "甘特图_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".png");
                    bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                    try { System.Diagnostics.Process.Start(path); } catch { }
                    ShowBalloon("甘特图已生成", path);
                }
            }
        }
    }

    // ---------- 阶段复盘（甘特图 × 工作记录联合分析） ----------

    // 获取项目各阶段的时间区间（与甘特图同一套口径）
    private List<GanttSeg> GetStageSegs(string pr)
    {
        DateTime today = DateTime.Now.Date;
        ProjectMeta meta = GetMeta(pr);
        List<GanttSeg> segs = new List<GanttSeg>();
        List<StageEvent> hist;
        if (stageHistory.TryGetValue(pr, out hist) && hist.Count > 0)
        {
            List<StageEvent> sorted = new List<StageEvent>(hist);
            sorted.Sort(delegate (StageEvent a, StageEvent b) { return String.CompareOrdinal(a.Start, b.Start); });
            for (int i = 0; i < sorted.Count; i++)
            {
                DateTime s = ParseDateSafe(sorted[i].Start, today);
                DateTime e;
                if (!string.IsNullOrEmpty(sorted[i].End))
                    e = ParseDateSafe(sorted[i].End, today);
                else if (i + 1 < sorted.Count)
                    e = ParseDateSafe(sorted[i + 1].Start, today);
                else
                    e = today;
                if (e < s) e = s;
                segs.Add(new GanttSeg { Start = s, End = e, Stage = sorted[i].Stage });
            }
        }
        else if (!string.IsNullOrEmpty(meta.Stage))
        {
            DateTime s = ParseDateSafe(meta.Created, today);
            if (s > today) s = today;
            segs.Add(new GanttSeg { Start = s, End = today, Stage = meta.Stage });
        }
        return segs;
    }

    // 统计某时间段内指定项目投入的工作时间（含按任务标签细分）
    private void CollectWorkInRange(DateTime from, DateTime to, string projFilter,
        out int totalMin, out int records, out int activeDays, Dictionary<string, int> tagMin)
    {
        totalMin = 0; records = 0; activeDays = 0;
        if (tagMin == null) tagMin = new Dictionary<string, int>(); else tagMin.Clear();

        for (DateTime d = from.Date; d <= to.Date; d = d.AddDays(1))
        {
            string file = Path.Combine(RecordsDir, d.ToString("yyyy-MM-dd") + ".md");
            if (!File.Exists(file)) continue;

            ParsedDay pd;
            try { pd = GetParsedDay(file); } catch { continue; }
            Dictionary<string, string> contents = pd.Contents;
            Dictionary<string, string> tMap = pd.Tag;
            Dictionary<string, string> nMap = pd.Note;
            Dictionary<string, string> pMap = pd.Proj;

            bool dayHas = false;
            foreach (SlotInfo s in slots)
            {
                string c, t, n, pj;
                contents.TryGetValue(s.Key, out c);
                tMap.TryGetValue(s.Key, out t);
                nMap.TryGetValue(s.Key, out n);
                pMap.TryGetValue(s.Key, out pj);

                bool has = (c != null && c.Trim().Length > 0)
                        || (t != null && t.Trim().Length > 0)
                        || (n != null && n.Trim().Length > 0)
                        || (pj != null && pj.Trim().Length > 0);
                if (!has) continue;

                string proj = (pj == null || pj.Trim().Length == 0) ? "" : pj.Trim();
                if (!string.IsNullOrEmpty(projFilter) && proj != projFilter) continue;

                int dur = s.EndMin - s.StartMin;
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
    }

    private static string FmtShortDuration(int mins)
    {
        if (mins < 0) mins = 0;
        if (mins < 60) return mins + "m";
        int h = mins / 60, m = mins % 60;
        return m == 0 ? h + "h" : h + "h" + m + "m";
    }

    // 输出单个项目的阶段复盘段落
    private void BuildProjectStageSection(RichTextBox rtb, string pr)
    {
        Color titleColor = Color.FromArgb(30, 60, 110);
        Color bodyColor = Color.FromArgb(60, 60, 60);
        Color subColor = Color.FromArgb(110, 110, 110);
        const float bodySize = 7.5f;

        List<GanttSeg> segs = GetStageSegs(pr);
        if (segs.Count == 0) return;

        AppendReviewLine(rtb, "【" + pr + "】", true, 9f, titleColor);

        int projTotal = 0;
        foreach (GanttSeg seg in segs)
        {
            Dictionary<string, int> tagMin = new Dictionary<string, int>();
            int totalMin, records, activeDays;
            CollectWorkInRange(seg.Start, seg.End, pr, out totalMin, out records, out activeDays, tagMin);
            projTotal += totalMin;

            AppendReviewLine(rtb, "  ▸ " + seg.Stage
                + "（" + seg.Start.ToString("yyyy-MM-dd") + " ~ " + seg.End.ToString("yyyy-MM-dd") + "）",
                true, 8f, bodyColor);
            AppendReviewLine(rtb, "    实际投入：" + FmtDuration(totalMin)
                + "（" + records + " 条记录 / " + activeDays + " 活跃天）",
                false, bodySize, bodyColor);

            if (records == 0)
            {
                AppendReviewLine(rtb, "    该阶段无对应项目的工作记录。", false, bodySize, subColor);
            }
            else
            {
                List<KeyValuePair<string, int>> list = new List<KeyValuePair<string, int>>(tagMin);
                list.Sort(delegate (KeyValuePair<string, int> a, KeyValuePair<string, int> b) { return b.Value.CompareTo(a.Value); });
                foreach (KeyValuePair<string, int> kv in list)
                {
                    double pct = totalMin > 0 ? kv.Value * 100.0 / totalMin : 0;
                    AppendReviewLine(rtb, "    · " + kv.Key + "：" + FmtDuration(kv.Value)
                        + "，占比" + pct.ToString("0.#") + "%",
                        false, bodySize, subColor);
                }
            }
        }

        AppendReviewLine(rtb, "  项目合计：" + FmtDuration(projTotal), false, bodySize, titleColor);
        rtb.AppendText("\n");
    }

    private void BuildStageReviewReport(RichTextBox rtb, string project)
    {
        Color titleColor = Color.FromArgb(30, 60, 110);
        Color subColor = Color.FromArgb(130, 130, 130);

        rtb.Clear();
        if (projects.Count == 0)
        {
            AppendReviewLine(rtb, "暂无项目。请先在「项目管理」或工作记录中创建项目。", true, 9.5f, titleColor);
            return;
        }

        AppendReviewLine(rtb, "项目阶段复盘"
            + (string.IsNullOrEmpty(project) ? "（全部项目）" : "（" + project + "）"),
            true, 10f, titleColor);
        AppendReviewLine(rtb, "口径：按项目阶段时间区间，统计工作日志中该项目的投入；8点前、22点后时段按 2 小时计。",
            false, 9f, subColor);
        rtb.AppendText("\n");

        if (string.IsNullOrEmpty(project))
        {
            foreach (string pr in projects) BuildProjectStageSection(rtb, pr);
        }
        else
        {
            BuildProjectStageSection(rtb, project);
        }
    }

    // 阶段复盘窗口：按项目切换，展示每个阶段的时间区间与实际投入
    private void ShowStageReview()
    {
        Form f = new Form();
        f.Text = "项目阶段复盘";
        f.Icon = this.Icon;
        f.ShowIcon = true;
        f.Size = new Size((int)Math.Round(680 * DpiRel), (int)Math.Round(760 * DpiRel));
        f.MinimumSize = new Size((int)Math.Round(480 * DpiRel), (int)Math.Round(420 * DpiRel));
        f.StartPosition = FormStartPosition.CenterParent;
        f.MinimizeBox = false;
        f.BackColor = Color.FromArgb(245, 250, 255);
        Font stageDialogFont = new Font("Microsoft YaHei UI", 9f * DpiRel, FontStyle.Regular);
        f.Font = stageDialogFont;
        f.Disposed += delegate { try { stageDialogFont.Dispose(); } catch { } };
        f.AutoScaleMode = AutoScaleMode.None;

        int fs = f.Font.Height;

        Panel top = new Panel();
        top.Dock = DockStyle.Top;
        top.Height = 42;
        top.BackColor = Color.FromArgb(235, 245, 255);

        Label lb = new Label();
        lb.Text = "项目：";
        lb.AutoSize = true;
        lb.UseCompatibleTextRendering = false;
        lb.TextAlign = ContentAlignment.MiddleLeft;

        ComboBox cb = new ComboBox();
        cb.DropDownStyle = ComboBoxStyle.DropDownList;
        cb.Width = 240;
        cb.Items.Add("全部项目");
        foreach (string pr in projects) cb.Items.Add(pr);
        cb.SelectedIndex = 0;
        // DropDownList 高度固定，按 PreferredHeight 垂直居中
        int comboH = cb.PreferredHeight;
        lb.Location = new Point(10, (top.Height - lb.PreferredHeight) / 2);
        cb.Location = new Point(lb.Right + 6, (top.Height - comboH) / 2);
        top.Controls.Add(lb);
        top.Controls.Add(cb);

        Dictionary<string, int> pieData = null;
        int pieTotalMin = 0;

        RichTextBox rtb = new RichTextBox();
        rtb.Dock = DockStyle.Fill;
        rtb.ReadOnly = true;
        rtb.BackColor = Color.White;
        rtb.BorderStyle = BorderStyle.None;
        rtb.WordWrap = true;

        Panel piePanel = new Panel();
        piePanel.Dock = DockStyle.Bottom;
        piePanel.Height = 240;
        piePanel.BackColor = Color.White;
        piePanel.Visible = false;
        piePanel.Paint += delegate (object s, PaintEventArgs e)
        {
            if (pieData == null) return;
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            DrawStagePie(e.Graphics, (Panel)s, pieData, pieTotalMin);
        };

        f.Controls.Add(rtb);
        f.Controls.Add(piePanel);
        f.Controls.Add(top);

        Action render = delegate
        {
            WithDayCache(delegate
            {
            string sel = cb.SelectedItem as string;
            string proj = (sel == null || sel == "全部项目") ? null : sel;
            BuildStageReviewReport(rtb, proj);

            if (string.IsNullOrEmpty(proj))
            {
                pieData = null;
                pieTotalMin = 0;
                piePanel.Visible = false;
            }
            else
            {
                Dictionary<string, int> totalTag = new Dictionary<string, int>();
                int totalMin = 0;
                foreach (GanttSeg seg in GetStageSegs(proj))
                {
                    Dictionary<string, int> t = new Dictionary<string, int>();
                    int m, rec, days;
                    CollectWorkInRange(seg.Start, seg.End, proj, out m, out rec, out days, t);
                    foreach (KeyValuePair<string, int> kv in t)
                    {
                        int c;
                        totalTag.TryGetValue(kv.Key, out c);
                        totalTag[kv.Key] = c + kv.Value;
                    }
                    totalMin += m;
                }
                pieData = totalTag;
                pieTotalMin = totalMin;
                piePanel.Visible = true;
                piePanel.Invalidate();
            }
            });
        };

        cb.SelectedIndexChanged += delegate { render(); };
        render();
        f.Show(this);
    }

    // 绘制阶段复盘饼图（按任务标签占比）
    private void DrawStagePie(Graphics g, Panel p, Dictionary<string, int> tagMin, int totalMin)
    {
        g.Clear(Color.White);
        List<KeyValuePair<string, int>> list = new List<KeyValuePair<string, int>>(tagMin);
        list.Sort(delegate (KeyValuePair<string, int> a, KeyValuePair<string, int> b) { return b.Value.CompareTo(a.Value); });

        int pad = 16;
        int titleH = 26;

        using (Font bf = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold))
        using (Font lf = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular))
        {
            g.DrawString("阶段投入分布（按任务标签）", bf, Brushes.Black, pad, 8);

            if (list.Count == 0 || totalMin <= 0)
            {
                g.DrawString("该阶段暂无按任务标签的数据。", lf, Brushes.Black, pad, pad + titleH);
                return;
            }

            int pieSize = Math.Min(p.Height - pad - titleH - 8, 200);
            if (pieSize < 60) pieSize = 60;
            Rectangle pieRect = new Rectangle(pad, pad + titleH, pieSize, pieSize);

            float startAngle = -90f;
            for (int i = 0; i < list.Count; i++)
            {
                double frac = list[i].Value * 360.0 / totalMin;
                float sweep = (float)frac;
                if (sweep <= 0) continue;
                Color c = GanttPalette[i % GanttPalette.Length];
                using (SolidBrush b = new SolidBrush(c))
                    g.FillPie(b, pieRect, startAngle, sweep);
                startAngle += sweep;
            }

            // 图例
            int lx = pieRect.Right + 24;
            int ly = pad + titleH;
            int legendW = 0;
            foreach (KeyValuePair<string, int> kv in list)
                legendW = Math.Max(legendW, (int)g.MeasureString(kv.Key + "  " + FmtDuration(kv.Value) + "（0.0%）", lf).Width);
            // 若右侧放不下图例，改到饼图下方
            if (lx + legendW + 20 > p.Width)
            {
                lx = pad;
                ly = pieRect.Bottom + 12;
            }

            for (int i = 0; i < list.Count; i++)
            {
                KeyValuePair<string, int> kv = list[i];
                Color c = GanttPalette[i % GanttPalette.Length];
                using (SolidBrush b = new SolidBrush(c))
                    g.FillRectangle(b, lx, ly, 12, 12);
                double pct = totalMin > 0 ? kv.Value * 100.0 / totalMin : 0;
                string txt = kv.Key + "  " + FmtDuration(kv.Value) + "（" + pct.ToString("0.#") + "%）";
                g.DrawString(txt, lf, Brushes.Black, lx + 18, ly - 1);
                ly += 20;
            }
        }
    }

    private void AddProjectFromPage()
    {
        string v = PromptInput("新建项目", "项目名称：", "");
        if (!string.IsNullOrEmpty(v))
        {
            v = v.Trim();
            if (v.Length > 0 && !projects.Contains(v))
            {
                projects.Add(v);
                RecordCreated(v);
                SaveProjects();
                RefreshProjectBoxes();   // 同步"工作记录"页的项目下拉
            }
        }
        RefreshProjectPage();
    }

    private ProjectMeta GetMeta(string name)
    {
        ProjectMeta m;
        if (!projectMeta.TryGetValue(name, out m))
        {
            m = new ProjectMeta();
            projectMeta[name] = m;
        }
        return m;
    }

    // 项目创建时间：后台记录，不在卡片展示
    private void RecordCreated(string name)
    {
        ProjectMeta m = GetMeta(name);
        if (string.IsNullOrEmpty(m.Created))
        {
            m.Created = DateTime.Now.ToString("yyyy-MM-dd");
            SaveProjectMeta();
        }
    }

    // 结题/归档判定：结题情况为「已结题」「已归档」（或含"归档"）即视为归档
    private bool IsArchived(ProjectMeta m)
    {
        if (m == null) return false;
        string c = (m.Conclusion ?? "").Trim();
        if (c.Length == 0) return false;
        return c == "已结题" || c == "已归档" || c.Contains("归档");
    }

    private void RefreshProjectPage()
    {
        if (projFlow == null) return;
        if (projPage != null) projPage.PerformLayout();
        projFlow.PerformLayout();
        RefreshFilterOptions();
        projFlow.SuspendLayout();
        DisposeChildren(projFlow);

        List<string> visible = new List<string>();
        foreach (string pr in projects)
            if (ProjectMatchesFilter(pr)) visible.Add(pr);

        if (visible.Count == 0)
        {
            Label empty = new Label();
            empty.Text = projects.Count == 0
                ? "还没有项目，点右上角 ☰ 菜单里的「新建项目」添加。"
                : "没有符合筛选条件的项目。";
            empty.AutoSize = true;
            empty.ForeColor = C_TextSub;
            empty.Font = slotFont;
            empty.UseCompatibleTextRendering = false;
            empty.Margin = new Padding(Ds(8), Ds(8), 0, 0);
            projFlow.Controls.Add(empty);
            projFlow.ResumeLayout();
            projDirty = false;
            return;
        }

        // 预留左右内边距 + 卡片外边距 + 纵向滚动条宽度，避免出现横向滚动条
        int cardW = projFlow.ClientSize.Width - Ds(48);
        if (cardW < Ds(320)) cardW = Ds(320);
        foreach (string pr in visible)
            projFlow.Controls.Add(BuildProjectCard(pr, cardW));
        projFlow.ResumeLayout();
        projDirty = false;
    }

    private void RefreshFilterOptions()
    {
        if (projYearBox == null) return;
        filterLoading = true;
        try
        {
            string selYear = projYearBox.SelectedItem as string;
            SortedSet<int> years = new SortedSet<int>();
            foreach (string pr in projects)
            {
                ProjectMeta m = GetMeta(pr);
                DateTime d;
                if (!string.IsNullOrEmpty(m.StageEnd) && DateTime.TryParse(m.StageEnd, out d)) years.Add(d.Year);
                if (!string.IsNullOrEmpty(m.NodeTime) && DateTime.TryParse(m.NodeTime, out d)) years.Add(d.Year);
            }
            projYearBox.BeginUpdate();
            projYearBox.Items.Clear();
            projYearBox.Items.Add("全部年份");
            foreach (int y in years) projYearBox.Items.Add(y.ToString());
            projYearBox.EndUpdate();
            if (selYear != null && projYearBox.Items.Contains(selYear)) projYearBox.SelectedItem = selYear;
            else projYearBox.SelectedIndex = 0;
        }
        finally { filterLoading = false; }
    }

    private bool ProjectMatchesFilter(string name)
    {
        ProjectMeta m = GetMeta(name);

        string st = projStatusBox != null ? (projStatusBox.SelectedItem as string) : "未结题";
        bool arch = IsArchived(m);
        if (st == "未结题" && arch) return false;
        if (st == "已结题" && !arch) return false;

        int year = -1;
        if (projYearBox != null && projYearBox.SelectedIndex > 0)
        {
            int y; if (int.TryParse(projYearBox.SelectedItem as string, out y)) year = y;
        }
        if (year < 0) return true;   // 未按年份筛选

        return DateMatchesFilter(m.StageEnd, year) || DateMatchesFilter(m.NodeTime, year);
    }

    private bool DateMatchesFilter(string ds, int year)
    {
        DateTime d;
        if (string.IsNullOrEmpty(ds) || !DateTime.TryParse(ds, out d)) return false;
        if (year >= 0 && d.Year != year) return false;
        return true;
    }

    private Panel BuildProjectCard(string name, int cardW)
    {
        int fh = slotFont.Height;               // 以字体高度为基准，随 DPI 自适应
        int ctrlH = fh + 6;
        int rowGap = 6;
        int headH = fh + 14;
        int padX = 16;
        int labelW = fh * 4;                    // 4 个中文字的字段名
        int gap = 8;
        int colGap = 12;

        // 两列等宽，保证日期时间框放得下 yyyy-MM-dd HH:mm
        int usableW = cardW - padX * 2;
        int colW = (usableW - colGap) / 2;
        int ctrlW = colW - labelW - gap;
        int col1LabelX = padX;
        int col1CtrlX = padX + labelW + gap;
        int col2LabelX = padX + colW + colGap;
        int col2CtrlX = col2LabelX + labelW + gap;
        int leftCtrlW = ctrlW;
        int rightCtrlW = ctrlW;

        // 阶段开始/结束用 2 字标签，让日期时间框更宽（放得下 yyyy-MM-dd HH:mm）
        int labelW2 = fh * 2 + 8;
        int row2CtrlW = colW - labelW2 - gap;
        int row2Col1LabelX = padX;
        int row2Col1CtrlX = padX + labelW2 + gap;
        int row2Col2LabelX = padX + colW + colGap;
        int row2Col2CtrlX = row2Col2LabelX + labelW2 + gap;

        ProjectMeta meta = GetMeta(name);

        Panel card = new Panel();
        card.Width = cardW;
        card.BackColor = Color.White;
        card.Margin = new Padding(Ds(6), Ds(3), Ds(6), Ds(3));
        card.Paint += delegate (object s, PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (Pen p = new Pen(C_Line))
            using (GraphicsPath gp = RoundedRect(0, 0, card.Width - 1, card.Height - 1, 8))
                e.Graphics.DrawPath(p, gp);
        };

        // 标题行：色块 + 项目名 + 上移/下移按钮
        int ci = projects.IndexOf(name);
        if (ci < 0) ci = 0;
        Panel dot = new Panel();
        dot.Bounds = new Rectangle(padX, (headH - 10) / 2, 10, 10);
        dot.BackColor = TagFore[ci % 4];

        int btnW = fh + 2;
        int btnH = fh;
        int btnY = (headH - btnH) / 2;
        int downX = cardW - padX - btnW;         // ▼ 最右
        int upX = downX - btnW - 4;              // ▲
        int topX = upX - btnW - 4;               // 置顶

        Label nameLb = new Label();
        nameLb.Text = name;
        nameLb.Font = slotFontBold;
        nameLb.ForeColor = C_Text;
        nameLb.BackColor = Color.Transparent;
        nameLb.UseCompatibleTextRendering = false;
        nameLb.TextAlign = ContentAlignment.MiddleLeft;
        nameLb.Bounds = new Rectangle(padX + 18, 0, topX - padX - 26, headH);

        Panel topBtn = MakeArrowBtn(topX, btnY, btnW, btnH, 0, "置顶", delegate { MoveProjectToTop(name); });
        Panel upBtn = MakeArrowBtn(upX, btnY, btnW, btnH, 1, "上移", delegate { MoveProject(name, -1); });
        Panel downBtn = MakeArrowBtn(downX, btnY, btnW, btnH, 2, "下移", delegate { MoveProject(name, 1); });

        card.Controls.Add(dot);
        card.Controls.Add(nameLb);
        card.Controls.Add(topBtn);
        card.Controls.Add(upBtn);
        card.Controls.Add(downBtn);

        // 当前阶段的最新事件（用于开始/结束时间回显），并确保与 meta.Stage 一致
        StageEvent curEv = EnsureStageEvent(name);
        bool updatingDtp = false;
        DateTimePicker startDp = null;
        DateTimePicker endDp = null;
        CheckBox startLock = null;
        CheckBox endLock = null;

        // 第一行：当前阶段 | 结题情况
        int ry = headH + 2;
        Label sLabel = MakeFieldLabel("当前阶段", col1LabelX, ry, labelW, ctrlH);
        ComboBox stageCb = MakeLabelCombo(col1CtrlX, ry, leftCtrlW, ctrlH, stageLabels, meta.Stage,
            delegate (string v)
            {
                string oldStage = meta.Stage;
                meta.Stage = v;
                SaveProjectMeta();
                RecordStageChange(name, oldStage, v);
                StageEvent ev = GetLatestStageEvent(name);
                updatingDtp = true;
                ApplyDtpValue(startDp, ev != null ? ev.Start : "");
                ApplyDtpValue(endDp, ev != null ? ev.End : "");
                updatingDtp = false;
                // 切换阶段后按该阶段记录恢复锁定状态（新阶段默认未锁定）
                if (startLock != null) { startLock.Checked = (ev != null && ev.StartLock); startDp.Enabled = !startLock.Checked; }
                if (endLock != null) { endLock.Checked = (ev != null && ev.EndLock); endDp.Enabled = !endLock.Checked; }
            });
        Label cLabel = MakeFieldLabel("结题情况", col2LabelX, ry, labelW, ctrlH);
        ComboBox conclCb = MakeLabelCombo(col2CtrlX, ry, rightCtrlW, ctrlH,
            conclusionLabels, meta.Conclusion,
            delegate (string v)
            {
                meta.Conclusion = v;
                // 结题时把当前日期记为结束时间；解除结题则清空
                meta.StageEnd = IsArchived(meta) ? DateTime.Now.ToString("yyyy-MM-dd") : "";
                SaveProjectMeta();
            });
        card.Controls.Add(sLabel); card.Controls.Add(stageCb);
        card.Controls.Add(cLabel); card.Controls.Add(conclCb);
        ry += ctrlH + rowGap;

        // 第二行：开始 | 结束（阶段起止时间，带锁定勾选）
        int lockW = 18;
        int lockGap = 4;
        int startLockX = row2Col1CtrlX;
        int startDpX = row2Col1CtrlX + lockW + lockGap;
        int startDpW = row2CtrlW - lockW - lockGap;
        int endLockX = row2Col2CtrlX;
        int endDpX = row2Col2CtrlX + lockW + lockGap;
        int endDpW = row2CtrlW - lockW - lockGap;

        Label stLabel = MakeFieldLabel("开始", row2Col1LabelX, ry, labelW2, ctrlH);
        startLock = MakeLockBox(startLockX, ry, ctrlH);
        startLock.Checked = (curEv != null && curEv.StartLock);
        startDp = MakeDateTimePicker(startDpX, ry, startDpW, ctrlH, curEv != null ? curEv.Start : "",
            delegate (string v) { if (updatingDtp) return; UpdateStageTime(name, true, v); });
        startDp.Enabled = !startLock.Checked;
        startLock.CheckedChanged += delegate { startDp.Enabled = !startLock.Checked; SetStageLock(name, true, startLock.Checked); };

        Label seLabel = MakeFieldLabel("结束", row2Col2LabelX, ry, labelW2, ctrlH);
        endLock = MakeLockBox(endLockX, ry, ctrlH);
        endLock.Checked = (curEv != null && curEv.EndLock);
        endDp = MakeDateTimePicker(endDpX, ry, endDpW, ctrlH, curEv != null ? curEv.End : "",
            delegate (string v) { if (updatingDtp) return; UpdateStageTime(name, false, v); });
        endDp.Enabled = !endLock.Checked;
        endLock.CheckedChanged += delegate { endDp.Enabled = !endLock.Checked; SetStageLock(name, false, endLock.Checked); };

        card.Controls.Add(stLabel); card.Controls.Add(startLock); card.Controls.Add(startDp);
        card.Controls.Add(seLabel); card.Controls.Add(endLock); card.Controls.Add(endDp);
        ry += ctrlH + rowGap;

        // 第三行：节点录入 | 节点时间（勾选后记录到节点历史）
        Label nLabel = MakeFieldLabel("节点录入", col1LabelX, ry, labelW, ctrlH);
        int nodeBtnW = Ds(24);
        int nodeCbW = leftCtrlW - nodeBtnW - 4;
        ComboBox nodeCb = new ComboBox();
        nodeCb.Bounds = new Rectangle(col1CtrlX, ry, nodeCbW, ctrlH);
        nodeCb.DropDownStyle = ComboBoxStyle.DropDown;
        nodeCb.FlatStyle = FlatStyle.Flat;
        nodeCb.Font = slotFont;
        nodeCb.BackColor = Color.White;
        nodeCb.ForeColor = C_Text;
        nodeCb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
        nodeCb.AutoCompleteSource = AutoCompleteSource.ListItems;
        RefreshNodeComboItems(nodeCb, meta.Node);
        nodeCb.SelectedIndexChanged += delegate
        {
            string v = nodeCb.Text.Trim();
            meta.Node = v;
            SaveProjectMeta();
        };
        nodeCb.Leave += delegate
        {
            string v = nodeCb.Text.Trim();
            if (v.Length > 0 && !nodeLabels.Contains(v))
            {
                nodeLabels.Add(v);
                SaveOneLabelList(NodeLabelsFile, nodeLabels);
                RefreshNodeComboItems(nodeCb, v);
            }
            meta.Node = v;
            SaveProjectMeta();
        };
        Button nodeAddBtn = new Button();
        nodeAddBtn.Text = "+";
        nodeAddBtn.Bounds = new Rectangle(col1CtrlX + nodeCbW + 4, ry, nodeBtnW, ctrlH);
        nodeAddBtn.FlatStyle = FlatStyle.Flat;
        nodeAddBtn.FlatAppearance.BorderSize = 0;
        nodeAddBtn.BackColor = C_Accent;
        nodeAddBtn.ForeColor = Color.White;
        nodeAddBtn.Font = closeBtnFont;
        nodeAddBtn.TextAlign = ContentAlignment.MiddleCenter;
        nodeAddBtn.UseCompatibleTextRendering = true;
        nodeAddBtn.Click += delegate
        {
            string v = nodeCb.Text.Trim();
            if (v.Length > 0 && !nodeLabels.Contains(v))
            {
                nodeLabels.Add(v);
                SaveOneLabelList(NodeLabelsFile, nodeLabels);
                RefreshNodeComboItems(nodeCb, v);
            }
        };

        Label tLabel = MakeFieldLabel("节点时间", col2LabelX, ry, labelW, ctrlH);
        CheckBox nodeLock = MakeLockBox(col2CtrlX, ry, ctrlH);
        DateTimePicker nodeDp = MakeDatePicker(col2CtrlX + lockW + lockGap, ry, rightCtrlW - lockW - lockGap, ctrlH, meta.NodeTime,
            delegate (string v)
            {
                meta.NodeTime = v;
                SaveProjectMeta();
                // 节点已勾选记入时间线时，改节点时间要同步进节点历史，否则甘特图/时间线上的节点时间不会跟着变
                string nName = nodeCb.Text.Trim();
                if (nodeLock.Checked && nName.Length > 0)
                    AddOrUpdateNodeEvent(name, nName, v);
            });
        // 初始化勾选状态：检查是否已有该节点的记录且时间匹配（先置初值再挂事件，避免渲染卡片时就触发一次写入）
        nodeLock.Checked = HasNodeRecord(name, meta.Node, meta.NodeTime);
        // 复选框勾选时记录/更新节点，取消勾选时删除节点记录
        nodeLock.CheckedChanged += delegate
        {
            if (nodeLock.Checked)
            {
                string nodeName = nodeCb.Text.Trim();
                if (nodeName.Length == 0) { nodeLock.Checked = false; return; }
                string nodeTime = meta.NodeTime;
                if (string.IsNullOrEmpty(nodeTime)) nodeTime = DateTime.Now.ToString("yyyy-MM-dd");
                AddOrUpdateNodeEvent(name, nodeName, nodeTime);
            }
            else
            {
                RemoveNodeEvent(name, nodeCb.Text.Trim());
            }
        };

        card.Controls.Add(nLabel); card.Controls.Add(nodeCb); card.Controls.Add(nodeAddBtn);
        card.Controls.Add(tLabel); card.Controls.Add(nodeLock); card.Controls.Add(nodeDp);

        card.Height = ry + ctrlH + 10;

        // 归档状态：整体变灰，除"结题情况"外全部锁定
        Label[] fieldLabels = new Label[] { sLabel, tLabel, stLabel, seLabel, nLabel, cLabel };
        Action applyArchive = delegate
        {
            bool arch = IsArchived(meta);
            card.BackColor = arch ? Color.FromArgb(241, 242, 244) : Color.White;
            nameLb.ForeColor = arch ? C_TextSub : C_Text;
            dot.BackColor = arch ? Color.FromArgb(201, 204, 209) : TagFore[ci % 4];
            foreach (Label lb in fieldLabels) lb.ForeColor = arch ? Color.FromArgb(178, 182, 188) : C_TextSub;
            stageCb.Enabled = !arch;
            nodeCb.Enabled = !arch;
            nodeAddBtn.Enabled = !arch;
            nodeLock.Enabled = !arch;
            nodeDp.Enabled = !arch && !nodeLock.Checked;
            // 锁定的日期框始终保持不可编辑（之前这里无条件放开，锁了也会被重新启用）
            startDp.Enabled = !arch && !startLock.Checked;
            endDp.Enabled = !arch && !endLock.Checked;
        };
        conclCb.SelectedIndexChanged += delegate { applyArchive(); };
        applyArchive();

        return card;
    }

    // 调整项目显示顺序（delta=-1 上移，+1 下移）
    private void MoveProject(string name, int delta)
    {
        int i = projects.IndexOf(name);
        int j = i + delta;
        if (i < 0 || j < 0 || j >= projects.Count) return;
        string tmp = projects[i];
        projects[i] = projects[j];
        projects[j] = tmp;
        SaveProjects();
        RefreshProjectBoxes();
        projDirty = true;
        this.BeginInvoke((System.Windows.Forms.MethodInvoker)delegate { RefreshProjectPage(); });
    }

    // 置顶：把项目移到列表最前面
    private void MoveProjectToTop(string name)
    {
        int i = projects.IndexOf(name);
        if (i <= 0) return;
        projects.RemoveAt(i);
        projects.Insert(0, name);
        SaveProjects();
        RefreshProjectBoxes();
        projDirty = true;
        this.BeginInvoke((System.Windows.Forms.MethodInvoker)delegate { RefreshProjectPage(); });
    }

    // 自绘三角箭头按钮（保证 ▲▼ 大小一致）：kind 0=置顶(顶横线+上三角) 1=上移 2=下移
    private Panel MakeArrowBtn(int x, int y, int w, int h, int kind, string tip, Action onClick)
    {
        Panel p = new Panel();
        p.Bounds = new Rectangle(x, y, w, h);
        p.BackColor = Color.White;
        p.Cursor = Cursors.Hand;
        p.Paint += delegate (object s, PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            float cx = w / 2f;
            float tw = w * 0.5f;       // 三角底边宽
            float th = h * 0.44f;      // 三角高
            float cy = h / 2f;
            using (SolidBrush b = new SolidBrush(C_TextSub))
            {
                if (kind == 0)
                {
                    // 置顶：顶部横线 + 上三角
                    float barY = h * 0.16f;
                    e.Graphics.FillRectangle(b, cx - tw / 2f, barY, tw, 3f);
                    float ty = barY + 4f;
                    float t2 = h * 0.32f;
                    PointF[] pts = new PointF[]
                    {
                        new PointF(cx, ty),
                        new PointF(cx - tw / 2f, ty + t2),
                        new PointF(cx + tw / 2f, ty + t2)
                    };
                    e.Graphics.FillPolygon(b, pts);
                }
                else if (kind == 2)
                {
                    // 下三角
                    PointF[] pts = new PointF[]
                    {
                        new PointF(cx - tw / 2f, cy - th / 2f),
                        new PointF(cx + tw / 2f, cy - th / 2f),
                        new PointF(cx, cy + th / 2f)
                    };
                    e.Graphics.FillPolygon(b, pts);
                }
                else
                {
                    // 上三角
                    PointF[] pts = new PointF[]
                    {
                        new PointF(cx, cy - th / 2f),
                        new PointF(cx - tw / 2f, cy + th / 2f),
                        new PointF(cx + tw / 2f, cy + th / 2f)
                    };
                    e.Graphics.FillPolygon(b, pts);
                }
            }
        };
        p.Click += delegate { onClick(); };
        if (toolTip != null)
        {
            toolTip.SetToolTip(p, tip);
            p.Disposed += delegate { try { toolTip.SetToolTip(p, null); } catch { } };
        }
        return p;
    }

    private Label MakeFieldLabel(string text, int x, int y, int w, int h)
    {
        Label lb = new Label();
        lb.Text = text;
        lb.Font = slotFont;
        lb.ForeColor = C_TextSub;
        lb.BackColor = Color.Transparent;
        lb.UseCompatibleTextRendering = false;
        lb.TextAlign = ContentAlignment.MiddleLeft;
        lb.Bounds = new Rectangle(x, y, w, h);
        return lb;
    }

    // 标签下拉：首项为"未设置"，候选来自可管理的标签列表
    private ComboBox MakeLabelCombo(int x, int y, int w, int h, List<string> options, string value, Action<string> onChange)
    {
        ComboBox cb = new ComboBox();
        cb.Bounds = new Rectangle(x, y, w, h);
        cb.DropDownStyle = ComboBoxStyle.DropDownList;
        cb.FlatStyle = FlatStyle.Flat;
        cb.Font = slotFont;
        cb.BackColor = Color.White;
        cb.ForeColor = C_Text;
        cb.BeginUpdate();
        cb.Items.Add("");
        foreach (string o in options) if (!cb.Items.Contains(o)) cb.Items.Add(o);
        if (value != null && value.Length > 0)
        {
            if (!cb.Items.Contains(value)) cb.Items.Add(value);
            cb.SelectedItem = value;
        }
        else
        {
            cb.SelectedIndex = 0;
        }
        cb.EndUpdate();
        cb.SelectedIndexChanged += delegate
        {
            string v = cb.SelectedItem as string;
            onChange(v == null ? "" : v);
        };
        return cb;
    }

    // 时间选择：带勾选框，不勾选表示"未设置"
    private DateTimePicker MakeDatePicker(int x, int y, int w, int h, string value, Action<string> onChange)
    {
        DateTimePicker dp = new DateTimePicker();
        dp.Format = DateTimePickerFormat.Custom;
        dp.CustomFormat = "yyyy-MM-dd";
        dp.Bounds = new Rectangle(x, y, w, h);
        dp.Font = slotFont;

        DateTime dv = DateTime.Now.Date;
        DateTime parsed;
        if (!string.IsNullOrEmpty(value) && DateTime.TryParse(value, out parsed))
        {
            dv = parsed;
        }
        dp.Value = dv;
        dp.ValueChanged += delegate
        {
            onChange(dp.Value.ToString("yyyy-MM-dd"));
        };
        return dp;
    }

    // 日期时间选择（yyyy-MM-dd HH:mm）
    private DateTimePicker MakeDateTimePicker(int x, int y, int w, int h, string value, Action<string> onChange)
    {
        DateTimePicker dp = new DateTimePicker();
        dp.Format = DateTimePickerFormat.Custom;
        dp.CustomFormat = "yyyy-MM-dd HH:mm";
        dp.Bounds = new Rectangle(x, y, w, h);
        dp.Font = slotFont;
        DateTime dv = DateTime.Now;
        DateTime parsed;
        if (!string.IsNullOrEmpty(value) && DateTime.TryParse(value, out parsed)) dv = parsed;
        dp.Value = dv;
        dp.ValueChanged += delegate { onChange(dp.Value.ToString("yyyy-MM-dd HH:mm")); };
        return dp;
    }

    // 锁定勾选框：勾选=锁定（禁用日期框），取消=可编辑
    private CheckBox MakeLockBox(int x, int y, int h)
    {
        CheckBox cb = new CheckBox();
        cb.AutoSize = false;
        int s = 18;
        cb.Bounds = new Rectangle(x, y + (h - s) / 2, s, s);
        cb.CheckAlign = ContentAlignment.MiddleCenter;
        cb.FlatStyle = FlatStyle.Flat;
        cb.BackColor = Color.Transparent;
        return cb;
    }

    // ---------- 标签候选列表：读写 ----------
    private void LoadLabelLists()
    {
        LoadOneLabelList(StageLabelsFile, stageLabels,
            new string[] { "需求调研", "方案设计", "开发中", "联调测试", "上线验收", "已结题" });
        LoadOneLabelList(NodeLabelsFile, nodeLabels,
            new string[] { "需求评审", "方案评审", "开发完成", "提测", "验收评审", "交付上线" });
        LoadOneLabelList(ConclusionLabelsFile, conclusionLabels,
            new string[] { "进行中", "待结题", "已结题", "已归档" });
    }

    private void LoadOneLabelList(string file, List<string> list, string[] defaults)
    {
        list.Clear();
        if (File.Exists(file))
        {
            try
            {
                foreach (string raw in File.ReadAllLines(file, Encoding.UTF8))
                {
                    string t = raw.Trim();
                    if (t.Length > 0 && !list.Contains(t)) list.Add(t);
                }
            }
            catch { }
        }
        if (list.Count == 0)
        {
            foreach (string d in defaults) list.Add(d);
            SaveOneLabelList(file, list);
        }
    }

    private void SaveOneLabelList(string file, List<string> list)
    {
        try { WriteAtomicLines(file, list.ToArray(), false); }
        catch { }
    }

    private void ManageLabels(string title, List<string> list, string file)
    {
        int ctrlH = Ds(24);
        int btnH = Ds(26);

        Form dlg = new Form();
        dlg.Text = title;
        dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
        dlg.StartPosition = FormStartPosition.CenterParent;
        dlg.MaximizeBox = false;
        dlg.MinimizeBox = false;
        dlg.AutoScaleMode = AutoScaleMode.None;
        dlg.Font = baseFont;
        dlg.ClientSize = new Size(Ds(344), Ds(300));

        ListBox lb = new ListBox();
        lb.Bounds = new Rectangle(Ds(10), Ds(10), Ds(324), Ds(180));
        lb.BorderStyle = BorderStyle.FixedSingle;
        lb.Font = slotFont;
        for (int i = 0; i < list.Count; i++) lb.Items.Add(list[i]);

        TextBox tb = new TextBox();
        tb.Bounds = new Rectangle(Ds(10), Ds(198), Ds(236), ctrlH);
        tb.BorderStyle = BorderStyle.FixedSingle;
        tb.Font = slotFont;
        tb.KeyDown += delegate (object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) e.SuppressKeyPress = true; };

        Button addBtn = new Button();
        addBtn.Text = "添加";
        addBtn.Bounds = new Rectangle(Ds(10), Ds(232), Ds(72), btnH);
        addBtn.Click += delegate
        {
            string v = tb.Text.Trim();
            if (v.Length == 0) return;
            if (list.Contains(v)) { MessageBox.Show("已存在"); return; }
            list.Add(v);
            lb.Items.Add(v);
            tb.Text = "";
            SaveOneLabelList(file, list);
        };

        Button renameBtn = new Button();
        renameBtn.Text = "重命名";
        renameBtn.Bounds = new Rectangle(Ds(88), Ds(232), Ds(84), btnH);
        renameBtn.Click += delegate
        {
            if (lb.SelectedIndex < 0) return;
            string v = tb.Text.Trim();
            if (v.Length == 0) return;
            if (v == list[lb.SelectedIndex]) return;
            if (list.Contains(v)) { MessageBox.Show("已存在"); return; }
            list[lb.SelectedIndex] = v;
            lb.Items[lb.SelectedIndex] = v;
            tb.Text = "";
            SaveOneLabelList(file, list);
        };

        Button delBtn = new Button();
        delBtn.Text = "删除选中";
        delBtn.Bounds = new Rectangle(Ds(178), Ds(232), Ds(84), btnH);
        delBtn.Click += delegate
        {
            if (lb.SelectedIndex < 0) return;
            list.RemoveAt(lb.SelectedIndex);
            lb.Items.RemoveAt(lb.SelectedIndex);
            SaveOneLabelList(file, list);
        };

        Button okBtn = new Button();
        okBtn.Text = "关闭";
        okBtn.Bounds = new Rectangle(Ds(268), Ds(232), Ds(66), btnH);
        okBtn.DialogResult = DialogResult.OK;

        lb.SelectedIndexChanged += delegate { if (lb.SelectedIndex >= 0) tb.Text = (string)lb.SelectedItem; };

        dlg.Controls.Add(lb);
        dlg.Controls.Add(tb);
        dlg.Controls.Add(addBtn);
        dlg.Controls.Add(renameBtn);
        dlg.Controls.Add(delBtn);
        dlg.Controls.Add(okBtn);
        dlg.CancelButton = okBtn;

        try { dlg.ShowDialog(this); }
        finally { dlg.Dispose(); }
        SaveOneLabelList(file, list);
        RefreshProjectPage();
    }

    // ---------- 项目字段数据：读写 ----------
    private void LoadProjectMeta()
    {
        projectMeta.Clear();
        if (!File.Exists(ProjectMetaFile)) return;
        try
        {
            foreach (string raw in File.ReadAllLines(ProjectMetaFile, Encoding.UTF8))
            {
                if (raw.Length == 0) continue;
                string[] p = raw.Split('\t');
                if (p.Length < 1 || p[0].Length == 0) continue;
                ProjectMeta m = new ProjectMeta();
                if (p.Length > 1) m.Stage = p[1];
                if (p.Length > 2) m.StageEnd = p[2];
                if (p.Length > 3) m.Node = p[3];
                if (p.Length > 4) m.NodeTime = p[4];
                if (p.Length > 5) m.Conclusion = p[5];
                if (p.Length > 6) m.Created = p[6];
                projectMeta[p[0]] = m;
            }
        }
        catch { }
    }

    private void SaveProjectMeta()
    {
        try
        {
            StringBuilder sb = new StringBuilder();
            foreach (string pr in projects)
            {
                ProjectMeta m = GetMeta(pr);
                sb.Append(SanitizeField(pr)).Append('\t')
                  .Append(SanitizeField(m.Stage)).Append('\t')
                  .Append(SanitizeField(m.StageEnd)).Append('\t')
                  .Append(SanitizeField(m.Node)).Append('\t')
                  .Append(SanitizeField(m.NodeTime)).Append('\t')
                  .Append(SanitizeField(m.Conclusion)).Append('\t')
                  .Append(SanitizeField(m.Created)).Append("\r\n");
            }
            WriteAtomic(ProjectMetaFile, sb.ToString(), false);
        }
        catch { }
    }

    private static string SanitizeField(string s)
    {
        if (s == null) return "";
        return s.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
    }

    // ---------- 阶段变更历史（供后续甘特图使用） ----------
    private void LoadStageHistory()
    {
        stageHistory.Clear();
        if (!File.Exists(StageHistoryFile)) return;
        try
        {
            foreach (string raw in File.ReadAllLines(StageHistoryFile, Encoding.UTF8))
            {
                if (raw.Length == 0) continue;
                string[] p = raw.Split('\t');
                if (p.Length < 3 || p[0].Length == 0) continue;
                List<StageEvent> list;
                if (!stageHistory.TryGetValue(p[0], out list))
                {
                    list = new List<StageEvent>();
                    stageHistory[p[0]] = list;
                }
                // 兼容旧格式（名称/日期/阶段）、4 列（名称/开始/结束/阶段）与新 6 列（+开始锁定/结束锁定）
                string start = p[1];
                string end = p.Length >= 4 ? p[2] : "";
                string stage = p.Length >= 4 ? p[3] : p[2];
                bool sLock = p.Length >= 6 && p[4] == "1";
                bool eLock = p.Length >= 6 && p[5] == "1";
                list.Add(new StageEvent { Start = start, End = end, Stage = stage, StartLock = sLock, EndLock = eLock });
            }
        }
        catch { }
    }

    private void SaveStageHistory()
    {
        timelineDirty = true;
        try
        {
            StringBuilder sb = new StringBuilder();
            foreach (KeyValuePair<string, List<StageEvent>> kv in stageHistory)
            {
                foreach (StageEvent e in kv.Value)
                    sb.Append(SanitizeField(kv.Key)).Append('\t')
                      .Append(SanitizeField(e.Start)).Append('\t')
                      .Append(SanitizeField(e.End)).Append('\t')
                      .Append(SanitizeField(e.Stage)).Append('\t')
                      .Append(e.StartLock ? "1" : "0").Append('\t')
                      .Append(e.EndLock ? "1" : "0").Append("\r\n");
            }
            WriteAtomic(StageHistoryFile, sb.ToString(), false);
        }
        catch { }
    }

    // 阶段时间只能一个个点/滚，每次都整份重写 txt 和 xls 太浪费：
    // 先置脏并重启防抖计时器，安静 400ms 后统一落盘一次。
    private void ScheduleStagePersist()
    {
        stageSavePending = true;
        if (stageSaveTimer == null) { FlushStagePersist(); return; }
        stageSaveTimer.Stop();
        stageSaveTimer.Start();
    }

    private void FlushStagePersist()
    {
        if (!stageSavePending) return;
        stageSavePending = false;
        SaveStageHistory();
        RefreshStageLogExcel();
    }

    // ---------- 节点历史：读写 ----------
    private void LoadNodeHistory()
    {
        nodeHistory.Clear();
        if (!File.Exists(NodeHistoryFile)) return;
        try
        {
            foreach (string raw in File.ReadAllLines(NodeHistoryFile, Encoding.UTF8))
            {
                if (raw.Length == 0) continue;
                string[] p = raw.Split('\t');
                if (p.Length < 2 || p[0].Length == 0) continue;
                List<NodeEvent> list;
                if (!nodeHistory.TryGetValue(p[0], out list))
                {
                    list = new List<NodeEvent>();
                    nodeHistory[p[0]] = list;
                }
                string nodeName = p.Length >= 2 ? p[1] : "";
                string time = p.Length >= 3 ? p[2] : "";
                bool locked = p.Length >= 4 && p[3] == "1";
                list.Add(new NodeEvent { Node = nodeName, Time = time, Locked = locked });
            }
        }
        catch { }
    }

    private void SaveNodeHistory()
    {
        timelineDirty = true;
        try
        {
            StringBuilder sb = new StringBuilder();
            foreach (KeyValuePair<string, List<NodeEvent>> kv in nodeHistory)
            {
                foreach (NodeEvent e in kv.Value)
                    sb.Append(SanitizeField(kv.Key)).Append('\t')
                      .Append(SanitizeField(e.Node)).Append('\t')
                      .Append(SanitizeField(e.Time)).Append('\t')
                      .Append(e.Locked ? "1" : "0").Append("\r\n");
            }
            WriteAtomic(NodeHistoryFile, sb.ToString(), false);
        }
        catch { }
    }

    // 刷新节点下拉列表项
    private void RefreshNodeComboItems(ComboBox cb, string selected)
    {
        cb.BeginUpdate();
        cb.Items.Clear();
        cb.Items.Add("");
        foreach (string o in nodeLabels) if (!cb.Items.Contains(o)) cb.Items.Add(o);
        if (selected != null && selected.Length > 0)
        {
            if (!cb.Items.Contains(selected)) cb.Items.Add(selected);
            cb.SelectedItem = selected;
        }
        else cb.SelectedIndex = 0;
        cb.EndUpdate();
    }

    // 添加或更新节点事件记录
    private void AddOrUpdateNodeEvent(string name, string nodeName, string nodeTime)
    {
        List<NodeEvent> list;
        if (!nodeHistory.TryGetValue(name, out list))
        {
            list = new List<NodeEvent>();
            nodeHistory[name] = list;
        }
        // 查找同名节点
        NodeEvent existing = null;
        foreach (NodeEvent ne in list)
        {
            if (ne.Node == nodeName) { existing = ne; break; }
        }
        if (existing != null)
        {
            existing.Time = nodeTime;
        }
        else
        {
            list.Add(new NodeEvent { Node = nodeName, Time = nodeTime });
        }
        SaveNodeHistory();
    }

    // 移除节点事件记录
    private void RemoveNodeEvent(string name, string nodeName)
    {
        List<NodeEvent> list;
        if (!nodeHistory.TryGetValue(name, out list)) return;
        list.RemoveAll(ne => ne.Node == nodeName);
        if (list.Count == 0) nodeHistory.Remove(name);
        SaveNodeHistory();
    }

    // 检查是否存在匹配的节点记录
    private bool HasNodeRecord(string name, string node, string time)
    {
        if (string.IsNullOrEmpty(node)) return false;
        List<NodeEvent> list;
        if (!nodeHistory.TryGetValue(name, out list)) return false;
        foreach (NodeEvent ne in list)
        {
            if (ne.Node == node) return true;
        }
        return false;
    }

    // 阶段更新时记录变更：结束旧阶段（记当前时间为结束时间），新增新阶段（记当前时间为开始时间）
    private void RecordStageChange(string name, string oldStage, string newStage)
    {
        List<StageEvent> list;
        if (!stageHistory.TryGetValue(name, out list))
        {
            list = new List<StageEvent>();
            stageHistory[name] = list;
        }
        string now = DateTime.Now.ToString("yyyy-MM-dd HH:mm");

        // 结束旧阶段（进行中的），并记录其结束时间作为新阶段的开始默认值
        string prevEnd = now;  // 无前序阶段时，用现在作为默认
        for (int i = list.Count - 1; i >= 0; i--)
        {
            if (list[i].Stage == oldStage)
            {
                if (string.IsNullOrEmpty(list[i].End)) list[i].End = now;
                prevEnd = list[i].End;
                break;
            }
        }

        if (string.IsNullOrEmpty(newStage))
        {
            SaveStageHistory();
            RefreshStageLogExcel();
            return;
        }

        // 最新事件已是该阶段且未结束，则不重复添加
        if (list.Count > 0 && list[list.Count - 1].Stage == newStage && string.IsNullOrEmpty(list[list.Count - 1].End))
        {
            SaveStageHistory();
            return;
        }

        // 若历史里已有该阶段记录：直接复用并移到末尾成为当前（保留其时间，供修改），不新增
        int foundIdx = -1;
        for (int i = list.Count - 1; i >= 0; i--)
        {
            if (list[i].Stage == newStage) { foundIdx = i; break; }
        }
        if (foundIdx >= 0)
        {
            StageEvent ev = list[foundIdx];
            list.RemoveAt(foundIdx);
            list.Add(ev);
            SaveStageHistory();
            RefreshStageLogExcel();
            return;
        }

        // 全新阶段：新增记录（开始=前序结束或现在，结束=今天）
        string today = DateTime.Now.ToString("yyyy-MM-dd HH:mm");
        list.Add(new StageEvent { Start = prevEnd, End = today, Stage = newStage });
        SaveStageHistory();
        RefreshStageLogExcel();
    }

    // 获取项目最新的阶段事件（无则返回 null）
    private StageEvent GetLatestStageEvent(string name)
    {
        List<StageEvent> list;
        if (stageHistory.TryGetValue(name, out list) && list.Count > 0)
            return list[list.Count - 1];
        return null;
    }

    // 确保历史里最新事件与当前阶段 meta.Stage 一致（不一致则补一条进行中的当前阶段）
    private StageEvent EnsureStageEvent(string name)
    {
        ProjectMeta meta = GetMeta(name);
        List<StageEvent> list;
        if (!stageHistory.TryGetValue(name, out list))
        {
            list = new List<StageEvent>();
            stageHistory[name] = list;
        }
        if (!string.IsNullOrEmpty(meta.Stage))
        {
            if (list.Count == 0 || list[list.Count - 1].Stage != meta.Stage)
            {
                list.Add(new StageEvent { Start = DateTime.Now.ToString("yyyy-MM-dd HH:mm"), End = "", Stage = meta.Stage });
                SaveStageHistory();
            }
        }
        return list.Count > 0 ? list[list.Count - 1] : null;
    }

    // 重建持久 Excel 阶段日志：始终包含全部阶段历史（不只最新一条）
    private void RefreshStageLogExcel()
    {
        try
        {
            string file = Path.Combine(BaseDir, "项目阶段记录.xls");
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
            sb.AppendLine("<?mso-application progid=\"Excel.Sheet\"?>");
            sb.AppendLine("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"");
            sb.AppendLine(" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">");
            sb.AppendLine(" <Worksheet ss:Name=\"阶段记录\">");
            sb.AppendLine("  <Table>");
            sb.AppendLine("   <Row>");
            sb.AppendLine(XmlCell("项目名称"));
            sb.AppendLine(XmlCell("阶段"));
            sb.AppendLine(XmlCell("开始时间"));
            sb.AppendLine(XmlCell("结束时间"));
            sb.AppendLine("   </Row>");

            List<string> names = new List<string>(stageHistory.Keys);
            names.Sort(StringComparer.Ordinal);
            foreach (string pr in names)
            {
                List<StageEvent> hist = stageHistory[pr];
                List<StageEvent> sorted = new List<StageEvent>(hist);
                sorted.Sort(delegate (StageEvent a, StageEvent b) { return String.CompareOrdinal(a.Start, b.Start); });
                foreach (StageEvent e in sorted)
                {
                    sb.AppendLine("   <Row>");
                    sb.AppendLine(XmlCell(pr));
                    sb.AppendLine(XmlCell(e.Stage));
                    sb.AppendLine(XmlCell(e.Start));
                    sb.AppendLine(XmlCell(e.End));
                    sb.AppendLine("   </Row>");
                }
            }

            sb.AppendLine("  </Table>");
            sb.AppendLine(" </Worksheet>");
            sb.AppendLine("</Workbook>");
            WriteAtomic(file, sb.ToString(), false);
        }
        catch { }
    }

    // 手动调整当前阶段的开始/结束时间
    private void UpdateStageTime(string name, bool isStart, string value)
    {
        List<StageEvent> list;
        if (!stageHistory.TryGetValue(name, out list))
        {
            list = new List<StageEvent>();
            stageHistory[name] = list;
        }
        StageEvent ev;
        if (list.Count == 0)
        {
            ev = new StageEvent { Start = "", End = "", Stage = GetMeta(name).Stage };
            list.Add(ev);
        }
        else
        {
            ev = list[list.Count - 1];
        }
        if (isStart) ev.Start = value; else ev.End = value;
        SaveStageHistory();
        RefreshStageLogExcel();
    }

    // 更新当前阶段开始/结束时间的锁定状态（勾选=锁定），并持久化
    private void SetStageLock(string name, bool isStart, bool locked)
    {
        List<StageEvent> list;
        if (!stageHistory.TryGetValue(name, out list) || list.Count == 0) return;
        StageEvent ev = list[list.Count - 1];
        if (isStart) ev.StartLock = locked; else ev.EndLock = locked;
        SaveStageHistory();
        RefreshStageLogExcel();
    }

    // 程序化设置日期时间选择器，不触发回写（由 updatingDtp 守卫）
    private void ApplyDtpValue(DateTimePicker dp, string value)
    {
        if (dp == null) return;
        DateTime dv = DateTime.Now;
        DateTime parsed;
        if (!string.IsNullOrEmpty(value) && DateTime.TryParse(value, out parsed)) dv = parsed;
        dp.Value = dv;
    }

    // 时段之间的分隔线（用于区分工作时段与早晚时段）
    private int AddSeparatorLine(Panel parent, int y, int width, int position)
    {
        Panel line = new Panel();
        line.Bounds = new Rectangle(10, y + 4, width - 20, 1);
        line.BackColor = C_Line;
        parent.Controls.Add(line);
        separators.Add(line);
        separatorPos.Add(position);
        return y + 9;
    }

    private int AddSlotRow(Panel parent, string key, int y, int rowH, int width)
    {
        int fs = slotFont.Height;
        int midY = (rowH - fs) / 2;   // 垂直居中 Y
        int ctrlH = fs + 3;           // TextBox / 胶囊 高度

        Panel row = new Panel();
        row.Bounds = new Rectangle(0, y, width, rowH);
        row.BackColor = C_Win;

        // 时间 Label：加宽到 130px 确保 "12:00-13:30" 完整显示
        Label lb = new Label();
        lb.Text = key;
        lb.Bounds = new Rectangle(8, midY, 130, fs);
        lb.Font = slotFont;
        lb.ForeColor = C_TimeText;
        lb.BackColor = Color.Transparent;
        lb.TextAlign = ContentAlignment.MiddleLeft;
        lb.UseCompatibleTextRendering = false;

        // 小加号
        Label plus = new Label();
        plus.Text = "+";
        plus.Bounds = new Rectangle(142, midY - 1, 18, fs + 2);
        plus.TextAlign = ContentAlignment.MiddleCenter;
        plus.BackColor = Color.Transparent;
        plus.ForeColor = C_Plus;
        plus.Font = plusFont;
        plus.Cursor = Cursors.Hand;
        plus.UseCompatibleTextRendering = false;
        string noteKey = key;
        plus.Click += delegate { ToggleNote(noteKey); };

        // 内容起始 X（固定）；右侧并排两个胶囊：标签（最右）+ 项目
        int contentX = 184;
        int tagW = 104;
        int tagX = width - tagW - 8;
        int projX = tagX - tagW - 6;
        int contentW = projX - contentX - 6;

        // 备注框（宽度限制在内容区域，不要覆盖右侧标签胶囊）
        TextBox nb = new TextBox();
        nb.BorderStyle = BorderStyle.FixedSingle;
        nb.BackColor = C_Sub;
        nb.ForeColor = C_Text;
        nb.Visible = false;
        nb.Multiline = true;
        nb.WordWrap = true;
        nb.ScrollBars = ScrollBars.Vertical;
        nb.Bounds = new Rectangle(contentX, rowH + 2, contentW, fs * 2 + 8);
        nb.Font = slotFont;
        nb.Leave += delegate { SaveNote(noteKey); };
        nb.TextChanged += delegate
        {
            if (loading || collapsingNote) return;
            string curNote;
            if (!notes.TryGetValue(noteKey, out curNote)) curNote = "";
            if ((nb.Text ?? "") != curNote) { dirty = true; lastEditTime = DateTime.Now; }
        };
        nb.KeyDown += delegate (object s, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter && !e.Control) { e.SuppressKeyPress = true; SaveNote(noteKey); }
        };

        // 内容框
        TextBox tb = new TextBox();
        tb.Bounds = new Rectangle(contentX, midY, contentW, ctrlH);
        tb.BorderStyle = BorderStyle.None;
        tb.BackColor = Color.White;
        tb.ForeColor = C_Text;
        tb.Font = slotFont;
        tb.Multiline = false;
        tb.WordWrap = false;
        tb.ScrollBars = ScrollBars.None;
        tb.TextChanged += delegate { if (!loading) { dirty = true; lastEditTime = DateTime.Now; } };
        tb.KeyDown += delegate (object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) e.SuppressKeyPress = true; };

        // 隐藏的原生 ComboBox（标签）
        ComboBox cb = new ComboBox();
        cb.Bounds = new Rectangle(tagX, midY, tagW, ctrlH);
        cb.DropDownStyle = ComboBoxStyle.DropDownList;
        cb.FlatStyle = FlatStyle.Flat;
        cb.Font = slotFont;
        cb.BackColor = Color.White;
        cb.ForeColor = C_TextSub;
        cb.Visible = false;
        FillTagCombo(cb, null);
        cb.SelectedIndexChanged += delegate
        {
            if (!loading) dirty = true;
            RefreshTagDot(key);
        };

        // 胶囊标签
        Panel tagDot = CreateDotPanel(tagX, midY, tagW, ctrlH, cb, false);

        // 隐藏的原生 ComboBox（项目）
        ComboBox pcb = new ComboBox();
        pcb.Bounds = new Rectangle(projX, midY, tagW, ctrlH);
        pcb.DropDownStyle = ComboBoxStyle.DropDownList;
        pcb.FlatStyle = FlatStyle.Flat;
        pcb.Font = slotFont;
        pcb.BackColor = Color.White;
        pcb.ForeColor = C_TextSub;
        pcb.Visible = false;
        FillProjectCombo(pcb, null);
        pcb.SelectedIndexChanged += delegate
        {
            if (!loading)
            {
                string pv = pcb.SelectedItem as string;
                if (pv == NewProjectItem) { AddProjectInline(pcb); return; }
                dirty = true;
            }
            RefreshProjDot(key);
        };

        // 胶囊项目
        Panel projDot = CreateDotPanel(projX, midY, tagW, ctrlH, pcb, true);

        row.Controls.Add(lb);
        row.Controls.Add(plus);
        row.Controls.Add(nb);
        row.Controls.Add(tb);
        row.Controls.Add(cb);
        row.Controls.Add(tagDot);
        row.Controls.Add(pcb);
        row.Controls.Add(projDot);
        parent.Controls.Add(row);
        boxes[key] = tb;
        slotLabels[key] = lb;
        tagBoxes[key] = cb;
        projectBoxes[key] = pcb;
        rowPanels[key] = row;
        noteBoxes[key] = nb;
        plusButtons[key] = plus;
        tagDots[key] = tagDot;
        projDots[key] = projDot;

        SetupPlaceholder(tb, "\u8FD9\u534A\u5C0F\u65F6\u505A\u4E86\u4EC0\u4E48\u2026");
        SetupPlaceholder(nb, "\u5907\u6CE8\u2026");

        return y + rowH;
    }

    // TextBox 原生 placeholder（EM_SETCUEBANNER，RichEdit 不支持所以之前手动模拟）
    // TextBox.Text 不会包含 cue banner 文字，保存时直接读 Text 就行
    private void SetupPlaceholder(TextBox tb, string placeholder)
    {
        SendMessageStr(tb.Handle, EM_SETCUEBANNER, 0, placeholder);
    }

    // 读取 TextBox 的干净文本
    private string GetCleanText(TextBox tb)
    {
        if (tb == null) return "";
        return tb.Text ?? "";
    }

    // 创建胶囊面板（标签/项目通用：柔和底色 + 居中文字），点击弹出隐藏的 ComboBox
    private Panel CreateDotPanel(int x, int y, int w, int h, ComboBox hiddenCb, bool isProject)
    {
        Panel p = new Panel();
        p.Bounds = new Rectangle(x, y, w, h);
        p.Cursor = Cursors.Hand;
        p.Click += delegate { hiddenCb.Select(); hiddenCb.DroppedDown = true; };

        p.Paint += delegate (object s, PaintEventArgs e)
        {
            string sel = hiddenCb.SelectedItem as string;
            if (sel == NewProjectItem) sel = null;
            bool none = sel == null || sel.Length == 0;
            int ci = isProject ? GetProjectColorIndex(none ? null : sel) : GetTagColorIndex(none ? null : sel);

            string txt = none ? (isProject ? "无项目" : "无标签") : sel;
            if (txt.Length > 6) txt = txt.Substring(0, 6);

            // 圆角胶囊背景（有值才画底色，无值仅文字，对齐参考版）
            if (!none)
            {
                using (GraphicsPath gpath = RoundedRect(0, 0, p.Width - 1, p.Height - 1, 9))
                using (SolidBrush b = new SolidBrush(TagBack[ci < 0 ? 0 : ci]))
                    e.Graphics.FillPath(b, gpath);
            }

            Color fg = none ? C_TextSub : TagFore[ci < 0 ? 0 : ci];
            TextRenderer.DrawText(e.Graphics, txt, slotFont,
                new Rectangle(0, 0, p.Width, p.Height),
                fg, TextFormatFlags.SingleLine | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        };
        return p;
    }

    private GraphicsPath RoundedRect(int x, int y, int w, int h, int r)
    {
        GraphicsPath gp = new GraphicsPath();
        gp.AddArc(x, y, r, r, 180, 90);
        gp.AddArc(x + w - r, y, r, r, 270, 90);
        gp.AddArc(x + w - r, y + h - r, r, r, 0, 90);
        gp.AddArc(x, y + h - r, r, r, 90, 90);
        gp.CloseFigure();
        return gp;
    }

    private void RefreshTagDot(string key)
    {
        Label lb; Panel row; Panel tagDot; ComboBox cb;
        if (!slotLabels.TryGetValue(key, out lb)) return;
        if (!rowPanels.TryGetValue(key, out row)) return;
        if (!tagDots.TryGetValue(key, out tagDot)) return;
        if (!tagBoxes.TryGetValue(key, out cb)) return;
        tagDot.Invalidate();
    }

    private void RefreshProjDot(string key)
    {
        Panel p;
        if (projDots.TryGetValue(key, out p)) p.Invalidate();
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

        // 保存滚动位置，避免 AutoScroll 自动调整导致整体偏移
        Point savedScroll = listPanel.AutoScrollPosition;

        row.Height += NoteExtraHeight;
        string existing;
        nb.Text = notes.TryGetValue(key, out existing) ? existing : "";
        nb.Visible = true;
        nb.BackColor = Color.White;
        Label plus = plusButtons[key];
        if (plus != null) plus.Text = "\u2212"; // 减号
        ShiftRowsBelow(key, NoteExtraHeight);

        // 恢复滚动位置：AutoScrollPosition 的 getter 返回的是负值，而 setter 要的是正值（绝对值），
        // 直接回赋会把滚动条重置回顶部，展开备注时界面"跳"到最上面
        listPanel.AutoScrollPosition = new Point(-savedScroll.X, -savedScroll.Y);

        nb.Focus();
        nb.SelectionStart = nb.Text.Length;
    }

    private void SaveNote(string key)
    {
        if (collapsingNote) return;
        TextBox nb = noteBoxes[key];
        if (nb == null || !nb.Visible) return;

        string v = GetCleanText(nb);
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
            Point savedScroll = listPanel.AutoScrollPosition;
            nb.Visible = false;
            row.Height -= NoteExtraHeight;
            Label plus = plusButtons[key];
            if (plus != null) plus.Text = "+";
            ShiftRowsBelow(key, -NoteExtraHeight);
            listPanel.AutoScrollPosition = new Point(-savedScroll.X, -savedScroll.Y);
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

    // ---------- 原子写入 / 控件释放 公共工具 ----------
    // 先写同目录临时文件再整体替换，避免断电/崩溃时把原文件写坏成空文件或半截文件
    private static void WriteAtomic(string path, string content, bool keepBackup)
    {
        string dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
        string tmp = path + ".tmp";
        File.WriteAllText(tmp, content, new UTF8Encoding(true));
        try
        {
            if (File.Exists(path))
            {
                if (keepBackup)
                    File.Replace(tmp, path, path + ".bak");
                else
                    File.Replace(tmp, path, null);
            }
            else
            {
                File.Move(tmp, path);
            }
        }
        catch
        {
            // 极端情况下（目标被占用/跨卷）退回覆盖写，至少保证内容写入；最后清理临时文件
            File.Copy(tmp, path, true);
            try { File.Delete(tmp); } catch { }
        }
    }

    private static void WriteAtomicLines(string path, IEnumerable<string> lines, bool keepBackup)
    {
        StringBuilder sb = new StringBuilder();
        foreach (string l in lines) sb.Append(l).Append("\r\n");
        WriteAtomic(path, sb.ToString(), keepBackup);
    }

    // 日期标签宽度只包住日期文字本身，顶栏中间空白区域不再触发日历弹窗
    private void FitDateLabelWidth()
    {
        if (dateLabel == null) return;
        string txt = dateLabel.Text ?? "";
        Size sz = TextRenderer.MeasureText(txt, dateLabel.Font,
            new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
        int w = sz.Width + dateLabel.Padding.Left + dateLabel.Padding.Right + 2;
        if (dateLabel.Width != w) dateLabel.Width = w;
    }

    private void LoadDay(DateTime date)
    {
        // 切日期前先保证当前日期已经落盘；保存失败就取消切换，避免把没保存的修改直接丢掉
        if (!string.IsNullOrEmpty(currentFile) && dirty)
        {
            SaveDay();
            if (dirty)
            {
                ShowBalloon("切换日期已取消", "当前日期保存失败，请检查文件是否被占用或磁盘空间");
                return;
            }
        }

        loading = true;
        currentDate = date;
        currentFile = Path.Combine(RecordsDir, date.ToString("yyyy-MM-dd") + ".md");
        loadFailed = false;
        string todayMark = (date == DateTime.Now.Date) ? "（今天）" : "";
        dateLabel.Text = date.ToString("yyyy-MM-dd ") + WeekdayCn(date) + todayMark;
        FitDateLabelWidth();
        foreach (TextBox tb in boxes.Values) tb.Text = "";
        foreach (ComboBox cb in tagBoxes.Values) cb.SelectedIndex = 0;
        foreach (ComboBox pcb in projectBoxes.Values) pcb.SelectedIndex = 0;
        // 复位备注：全部收起并清空
        foreach (string key in slotKeys) CollapseNote(key);
        foreach (TextBox nb in noteBoxes.Values) nb.Text = "";
        notes.Clear();

        if (File.Exists(currentFile))
        {
            string[] lines = null;
            try
            {
                lines = File.ReadAllLines(currentFile, Encoding.UTF8);
            }
            catch (Exception ex)
            {
                loadFailed = true;   // 读不到时绝不能用空界面覆盖它
                try { File.AppendAllText(Path.Combine(BaseDir, "crash.log"), DateTime.Now + " LOAD: " + currentFile + " " + ex + "\r\n"); }
                catch { }
                ShowBalloon("读取记录失败", "文件可能被其他程序占用，已暂停自动保存以保护原文件");
            }
            if (lines != null)
            {
            string lastKey = null;
            foreach (string line in lines)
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
                // 解析标签与项目：格式为 "- KEY [标签] {项目} 内容"
                string tag, project, content;
                ParseSlotBody(body, out tag, out project, out content);
                boxes[key].Text = content;
                // 记录里的标签/项目若已从列表删除（例如删除时选择"仅删除"），这里仍原样保留显示，避免误丢内容
                if (tag.Length > 0)
                {
                    if (!tagBoxes[key].Items.Contains(tag)) tagBoxes[key].Items.Add(tag);
                    tagBoxes[key].SelectedItem = tag;
                }
                if (project.Length > 0)
                {
                    // 插在末尾的"＋ 新建项目…"之前
                    if (!projectBoxes[key].Items.Contains(project))
                        projectBoxes[key].Items.Insert(projectBoxes[key].Items.Count - 1, project);
                    projectBoxes[key].SelectedItem = project;
                }
            }
            }
        }
        dirty = false;
        loading = false;
        SetInputsEnabled(!locked);
        // 刷新胶囊标签显示（从文件加载后）
        foreach (var kv in tagBoxes) RefreshTagDot(kv.Key);
        foreach (var kv in projectBoxes) RefreshProjDot(kv.Key);
        HighlightCurrentSlot();
    }

    private void SaveDay()
    {
        if (string.IsNullOrEmpty(currentFile)) return;
        if (loadFailed)
        {
            dirty = false;   // 原文件读取失败过，不拿空界面覆盖，等重新载入成功后再恢复保存
            return;
        }
        try
        {
            // 正在展开编辑的备注框内容不在 notes 里，先同步进来，避免 Ctrl+S / 自动保存时漏掉
            foreach (var kv in noteBoxes)
            {
                if (kv.Value != null && kv.Value.Visible)
                    notes[kv.Key] = kv.Value.Text ?? "";
            }
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("# " + currentDate.ToString("yyyy-MM-dd") + " " + WeekdayCn(currentDate) + " 工作记录");
            sb.AppendLine();
            foreach (string key in slotKeys)
            {
                string text = GetCleanText(boxes[key]);
                string tag = tagBoxes[key].SelectedItem as string;
                bool hasTag = !string.IsNullOrEmpty(tag);
                string proj = projectBoxes.ContainsKey(key) ? projectBoxes[key].SelectedItem as string : null;
                if (proj == NewProjectItem) proj = null;
                bool hasProj = !string.IsNullOrEmpty(proj);
                string note;
                bool hasNote = notes.TryGetValue(key, out note) && !string.IsNullOrEmpty(note);
                if (text.Length > 0 || hasTag || hasProj || hasNote)
                {
                    string tagPart = hasTag ? ("[" + tag + "] ") : "";
                    string projPart = hasProj ? ("{" + proj + "} ") : "";
                    sb.AppendLine("- " + key + " " + tagPart + projPart + text);
                    if (hasNote) sb.AppendLine("  备注：" + note);
                }
            }
            WriteAtomic(currentFile, sb.ToString(), true);   // 原子写入并保留同日 .bak
            dirty = false;
        }
        catch (Exception ex)
        {
            // 保存失败时 dirty 保持 true，下次定时器继续重试；托盘提示限频，避免每 2 秒弹一次
            try
            {
                if (DateTime.Now - lastSaveFailNotify > TimeSpan.FromSeconds(30))
                {
                    lastSaveFailNotify = DateTime.Now;
                    if (trayIcon != null && trayIcon.Visible)
                        trayIcon.ShowBalloonTip(3000, "工作记录保存失败", ex.Message, ToolTipIcon.Warning);
                }
            }
            catch { /* 忽略提示失败 */ }
        }
    }

    private void RolloverIfNeeded()
    {
        DateTime today = DateTime.Now.Date;
        if (today == lastKnownToday) return;
        // 只有"原来的今天"已经变成历史、且用户正停留在那一页时，才自动翻到新的一天
        bool wasViewingToday = (currentDate == lastKnownToday);
        lastKnownToday = today;
        if (!wasViewingToday) return;
        SaveDay();
        LoadDay(today);
        HighlightCurrentSlot();
        ScrollToCurrentSlot();
    }

    private void HighlightCurrentSlot()
    {
        string keyNow = GetSlotKeyByTime(DateTime.Now);
        bool isToday = (currentDate == DateTime.Now.Date);

        foreach (KeyValuePair<string, Label> kv in slotLabels)
        {
            string k = kv.Key;
            bool isNow = isToday && k == keyNow;

            // 时间文字：当前时段用强调色加粗（对齐参考版）
            kv.Value.ForeColor = isNow ? C_AccentText : C_TimeText;
            kv.Value.Font = isNow ? slotFontBold : slotFont;

            // 行背景 + 输入框底色（仅当前时段，且只在今天）
            Panel row;
            if (rowPanels.TryGetValue(k, out row))
                row.BackColor = isNow ? C_Now : C_Win;
            TextBox tb;
            if (boxes.TryGetValue(k, out tb))
                tb.BackColor = isNow ? C_Now : Color.White;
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

    // ==================== DPI 自适应（每屏独立 DPI） ====================
    // 界面全部按 96 DPI 的像素坐标手工排版。启动时记下所在屏幕的 DPI（baseDpi）；
    // 窗口拖到另一个缩放比例的屏幕时，系统会发 WM_DPICHANGED 并附带建议窗口矩形。
    // 处理步骤：① 窗口挪到系统建议的矩形；② 按 新DPI/旧DPI 的比例把整棵控件树的
    // 位置、尺寸、内边距和字体缩放一遍；③ 重排记录页右侧列宽。
    // 这样在 100% / 125% / 150% / 200% 的屏幕之间来回拖动，界面都保持清晰、比例一致。

    private void InitDpi()
    {
        if (dpiInit) return;
        int d = 96;
        try
        {
            uint v = GetDpiForWindow(this.Handle);
            if (v >= 48 && v <= 960) d = (int)v;
        }
        catch
        {
            try { using (Graphics g = this.CreateGraphics()) d = (int)Math.Round(g.DpiX); }
            catch { }
        }
        uiDpi = d;
        baseDpi = d;
        dpiInit = true;
        try { lastScreenName = Screen.FromHandle(this.Handle).DeviceName; } catch { }
    }

    private bool HandleDpiChanged(Message m)
    {
        int newDpi = (int)((m.WParam.ToInt64() >> 16) & 0xFFFF);
        if (newDpi < 48 || newDpi > 960) return false;

        DpiRect r = (DpiRect)Marshal.PtrToStructure(m.LParam, typeof(DpiRect));
        int w = r.Right - r.Left, h = r.Bottom - r.Top;
        if (w <= 0 || h <= 0) return false;

        // 保证建议矩形不超出目标屏工作区（跨到更小的屏幕时窗口不至于盖出屏幕外）
        Rectangle target = new Rectangle(r.Left, r.Top, w, h);
        Rectangle wa = Screen.FromRectangle(target).WorkingArea;
        if (target.Width > wa.Width) target.Width = wa.Width;
        if (target.Height > wa.Height) target.Height = wa.Height;
        if (target.Bottom > wa.Bottom) target.Y = Math.Max(wa.Top, wa.Bottom - target.Height);
        if (target.Right > wa.Right) target.X = Math.Max(wa.Left, wa.Right - target.Width);

        int oldDpi = uiDpi > 0 ? uiDpi : 96;
        float ratio = newDpi / (float)oldDpi;
        bool sameScale = Math.Abs(ratio - 1f) < 0.0001f;

        uiDpi = newDpi;
        if (!sameScale)
        {
            this.SuspendLayout();
            try
            {
                ScaleChildBounds(this, ratio);
                ApplyFontScale(DpiRel);
                FitDateLabelWidth();
            }
            finally
            {
                this.ResumeLayout(true);
            }
            HighlightCurrentSlot(); // 当前时段的加粗字体要换成新比例下的字段字体
        }
        // 位置沿用系统建议矩形的锚点，大小和边界再按目标屏分辨率（工作区）与内容自然高度适配一次
        AdaptToScreen(target, false);
        this.Invalidate(true);
        this.Update();
        return true;
    }

    // 按当前所在屏幕的可用区域（分辨率减去任务栏等）动态适配窗口：
    // 宽度取记录页设计宽度（随 DPI 缩放）+ 左侧栏；高度取内容自然高度；
    // 二者都不超过工作区，放不下时记录页内部出现滚动条。位置超出工作区时夹回屏内。
    private void AdaptToScreen(Rectangle proposed, bool recenter)
    {
        if (adapting || !dpiReady || !dpiInit) return;
        if (railPanel == null || listPanel == null || rowPanels.Count == 0) return;

        Rectangle wa = Screen.FromRectangle(proposed).WorkingArea;
        if (wa.Width < 100 || wa.Height < 100) return;
        float rel = DpiRel;
        int pad = Math.Max(8, (int)Math.Round(16 * rel));

        // 内容自然高度 = 记录列表各行/分隔线的最下沿（listPanel 内坐标为绝对定位）
        int contentBottom = 0;
        foreach (Control c in listPanel.Controls)
            if (c.Bottom > contentBottom) contentBottom = c.Bottom;

        // 表头 + 自动复制条 + 计时器条 占用的高度（Dock 布局）
        // 用首次显示的基准高度乘 DPI 比例，避免当前停留在其它页面时 listPanel 尚未布局导致高度算错
        int chromeH = chromeBase > 0 ? (int)Math.Round(chromeBase * rel) : (this.Height - listPanel.Height);
        if (chromeH < 0) chromeH = 0;
        int desiredH = chromeH + contentBottom + (int)Math.Round(8 * rel);
        int desiredW = (int)Math.Round(680 * rel) + railPanel.Width;

        int maxW = Math.Max(100, wa.Width - pad);
        int maxH = Math.Max(100, wa.Height - pad);
        int minW = Math.Min((int)Math.Round(560 * rel), maxW);
        int minH = Math.Min((int)Math.Round(320 * rel), maxH);

        int w = Math.Min(desiredW, maxW);
        int h = Math.Min(desiredH, maxH);
        if (w < minW) w = minW;
        if (h < minH) h = minH;

        int x = proposed.X, y = proposed.Y;
        if (recenter)
        {
            x = proposed.X + (proposed.Width - w) / 2;
            y = proposed.Y + (proposed.Height - h) / 2;
        }
        if (x + w > wa.Right) x = wa.Right - w;
        if (x < wa.Left) x = wa.Left;
        if (y + h > wa.Bottom) y = wa.Bottom - h;
        if (y < wa.Top) y = wa.Top;

        Rectangle want = new Rectangle(x, y, w, h);
        adapting = true;
        try
        {
            if (this.Bounds != want)
            {
                this.SuspendLayout();
                this.SetBounds(x, y, w, h);
                this.ResumeLayout(true);
            }
            try { lastScreenName = Screen.FromRectangle(want).DeviceName; } catch { }
        }
        finally
        {
            adapting = false;
        }

        LayoutRecordRows();   // 行宽变了，右侧胶囊/文本框列宽跟着重排
        this.Invalidate(true);
    }

    // 窗口挪动时检查是否换了屏幕：同为 100% 但分辨率不同（如 1920×1080 → 1366×768）时
    // 系统不会发 WM_DPICHANGED，这里按新屏工作区再适配一次
    private void CheckScreenChanged()
    {
        if (adapting) return;
        try
        {
            Screen s = Screen.FromHandle(this.Handle);
            if (s == null) return;
            if (s.DeviceName == lastScreenName) return;
            lastScreenName = s.DeviceName;
            // 延迟到本轮移动消息处理完再改尺寸，避免拖动中连续触发布局
            this.BeginInvoke((System.Windows.Forms.MethodInvoker)delegate
            {
                AdaptToScreen(this.Bounds, false);
            });
        }
        catch { }
    }

    // 把控件的位置/尺寸/内边距按比例缩放，并递归处理子控件
    private void ScaleChildBounds(Control parent, float ratio)
    {
        foreach (Control c in parent.Controls)
        {
            Rectangle b = c.Bounds;
            int nx = (int)Math.Round(b.X * ratio);
            int ny = (int)Math.Round(b.Y * ratio);
            int nw = Math.Max(1, (int)Math.Round(b.Width * ratio));
            int nh = Math.Max(1, (int)Math.Round(b.Height * ratio));
            c.Bounds = new Rectangle(nx, ny, nw, nh);

            if (!c.MinimumSize.IsEmpty)
                c.MinimumSize = new Size(
                    Math.Max(1, (int)Math.Round(c.MinimumSize.Width * ratio)),
                    Math.Max(1, (int)Math.Round(c.MinimumSize.Height * ratio)));

            Padding pd = c.Padding;
            if (pd != Padding.Empty)
                c.Padding = new Padding(
                    (int)Math.Round(pd.Left * ratio), (int)Math.Round(pd.Top * ratio),
                    (int)Math.Round(pd.Right * ratio), (int)Math.Round(pd.Bottom * ratio));

            Padding mg = c.Margin;
            if (mg != Padding.Empty)
                c.Margin = new Padding(
                    (int)Math.Round(mg.Left * ratio), (int)Math.Round(mg.Top * ratio),
                    (int)Math.Round(mg.Right * ratio), (int)Math.Round(mg.Bottom * ratio));

            DataGridView dgv = c as DataGridView;
            if (dgv != null) ScaleGridMetrics(dgv, ratio);

            ScaleChildBounds(c, ratio);
        }
    }

    private void ScaleGridMetrics(DataGridView dgv, float ratio)
    {
        try
        {
            dgv.ColumnHeadersHeight = Math.Max(1, (int)Math.Round(dgv.ColumnHeadersHeight * ratio));
            dgv.RowTemplate.Height = Math.Max(1, (int)Math.Round(dgv.RowTemplate.Height * ratio));
            foreach (DataGridViewRow row in dgv.Rows)
                if (row.Height > 0) row.Height = Math.Max(1, (int)Math.Round(row.Height * ratio));
            foreach (DataGridViewColumn col in dgv.Columns)
                if (col.Width > 0) col.Width = Math.Max(1, (int)Math.Round(col.Width * ratio));
        }
        catch { }
    }

    // 按 rel（当前 DPI / 启动 DPI）重建字段字体。
    // 设计基准：9.5 / 10 / 12 / 22 pt；Object 通过引用比较跟踪"已生成"字体，避免继承来的 Font 被重复缩放
    private void ApplyFontScale(float rel)
    {
        if (rel <= 0f) return;
        const string fam = "Microsoft YaHei UI";
        Font fBase, fHeader, fSlot, fSlotBold, fClose, fKb;
        try
        {
            fBase = new Font(fam, 9.5f * rel, FontStyle.Regular);
            fHeader = new Font(fam, 10f * rel, FontStyle.Bold);
            fSlot = new Font(fam, 9.5f * rel, FontStyle.Regular);
            fSlotBold = new Font(fam, 9.5f * rel, FontStyle.Bold);
            fClose = new Font(fam, 12f * rel, FontStyle.Regular);
            fKb = new Font(fam, 22f * rel, FontStyle.Bold);
        }
        catch { return; }

        Dictionary<Font, Font> map = new Dictionary<Font, Font>();
        if (baseFont != null) map[baseFont] = fBase;
        if (headerFont != null) map[headerFont] = fHeader;
        if (slotFont != null) map[slotFont] = fSlot;
        if (slotFontMedium != null) map[slotFontMedium] = fSlotBold;
        if (slotFontBold != null) map[slotFontBold] = fSlotBold;
        if (closeBtnFont != null) map[closeBtnFont] = fClose;
        if (plusFont != null) map[plusFont] = fSlotBold;
        if (kanbanBigFont != null) map[kanbanBigFont] = fKb;

        List<Font> produced = new List<Font>();
        produced.Add(fBase); produced.Add(fHeader); produced.Add(fSlot);
        produced.Add(fSlotBold); produced.Add(fClose); produced.Add(fKb);

        this.Font = fBase;
        ApplyFontMap(this, map, rel, produced);

        baseFont = fBase;
        headerFont = fHeader;
        slotFont = fSlot;
        slotFontMedium = fSlotBold;
        slotFontBold = fSlotBold;
        closeBtnFont = fClose;
        plusFont = fSlotBold;
        kanbanBigFont = fKb;

        if (headerMenu != null) headerMenu.Font = fBase;
        if (projMenu != null) projMenu.Font = fBase;
        if (trayMenu != null) trayMenu.Font = fBase;
        // 旧字段字体不再释放：可能有 DataGridView 单元格样式等未遍历到的引用，量小（每次换屏几个对象），退出时统一随进程回收
    }

    private static bool FontRefIn(List<Font> list, Font f)
    {
        for (int i = 0; i < list.Count; i++)
            if (object.ReferenceEquals(list[i], f)) return true;
        return false;
    }

    private void ApplyFontMap(Control parent, Dictionary<Font, Font> map, float rel, List<Font> produced)
    {
        foreach (Control c in parent.Controls)
        {
            Font f = c.Font;
            if (f != null && !FontRefIn(produced, f))
            {
                Font nf;
                if (map.TryGetValue(f, out nf))
                {
                    c.Font = nf;
                }
                else
                {
                    try
                    {
                        nf = new Font(f.FontFamily, Math.Max(1f, f.SizeInPoints * rel), f.Style);
                        map[f] = nf;
                        produced.Add(nf);
                        c.Font = nf;
                    }
                    catch { }
                }
            }

            DataGridView dgv = c as DataGridView;
            if (dgv != null)
            {
                try
                {
                    dgv.DefaultCellStyle.Font = FitFont(dgv.DefaultCellStyle.Font, rel, map, produced);
                    dgv.ColumnHeadersDefaultCellStyle.Font = FitFont(dgv.ColumnHeadersDefaultCellStyle.Font, rel, map, produced);
                }
                catch { }
            }

            ApplyFontMap(c, map, rel, produced);
        }
    }

    // 返回按比例缩放后的字体；入参为 null 或已经是新生成的字体时原样返回
    private Font FitFont(Font old, float rel, Dictionary<Font, Font> map, List<Font> produced)
    {
        if (old == null) return null;
        if (FontRefIn(produced, old)) return old;
        Font nf;
        if (map.TryGetValue(old, out nf)) return nf;
        try
        {
            nf = new Font(old.FontFamily, Math.Max(1f, old.SizeInPoints * rel), old.Style);
            map[old] = nf;
            produced.Add(nf);
            return nf;
        }
        catch { return old; }
    }

    private const int WM_QUERYENDSESSION = 0x0011;

    // 窗口圆角由系统绘制（Windows 11），比拼 Region 平滑
    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        try
        {
            int pref = 2; // DWMWCP_ROUND
            DwmSetWindowAttribute(this.Handle, DWMWA_WINDOW_CORNER_PREFERENCE, ref pref, sizeof(int));
        }
        catch { }
        InitDpi();
    }

    // 拦截系统关机 + DPI 变更自适应
    protected override void WndProc(ref Message m)
    {
        if (m.Msg == WM_DPICHANGED && dpiInit && dpiReady)
        {
            bool ok = false;
            try { ok = HandleDpiChanged(m); }
            catch { ok = false; }
            if (ok) { m.Result = IntPtr.Zero; return; }
        }
        if (m.Msg == WM_QUERYENDSESSION)
        {
            // 关机/注销时只负责把当前记录落盘，不再拦截系统关机
            // （以前空闲超过 30 分钟就返回 0 阻止关机，而且只弹一个托盘气泡，用户往往看不到，表现为“关不机/卡住”）
            SaveDay();
        }
        bool displayChanged = (m.Msg == WM_DISPLAYCHANGE && dpiInit && dpiReady);
        base.WndProc(ref m);
        if (m.Msg == WM_MOVE && dpiInit && dpiReady)
            CheckScreenChanged();
        else if (displayChanged)
            AdaptToScreen(this.Bounds, false);   // 分辨率/缩放调整后重新适配窗口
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
        StopTimers();
        if (trayIcon != null) { trayIcon.Visible = false; trayIcon.Dispose(); trayIcon = null; }
        if (toolTip != null) { toolTip.Dispose(); toolTip = null; }
        if (headerMenu != null) { headerMenu.Dispose(); headerMenu = null; }
        if (projMenu != null) { projMenu.Dispose(); projMenu = null; }
        DisposeFonts();
        base.OnFormClosing(e);
    }

    // 退出时停掉所有定时器，避免句柄和回调随进程残留
    private void StopTimers()
    {
        // 退出前把还没落盘的阶段时间改动立即写完
        FlushStagePersist();
        System.Windows.Forms.Timer[] ts = new System.Windows.Forms.Timer[]
        {
            saveTimer, tickTimer, rolloverTimer, observeTimer, remindTimer, timerTick, stageSaveTimer
        };
        for (int i = 0; i < ts.Length; i++)
        {
            if (ts[i] == null) continue;
            try { ts[i].Stop(); ts[i].Dispose(); } catch { }
        }
        saveTimer = null; tickTimer = null; rolloverTimer = null;
        observeTimer = null; remindTimer = null; timerTick = null; stageSaveTimer = null;
    }

    private void DisposeFonts()
    {
        foreach (KeyValuePair<string, Font> kv in reviewFonts)
        {
            try { kv.Value.Dispose(); } catch { }
        }
        reviewFonts.Clear();
        if (baseFont != null) baseFont.Dispose();
        if (headerFont != null) headerFont.Dispose();
        if (slotFont != null) slotFont.Dispose();
        if (slotFontMedium != null) slotFontMedium.Dispose();
        if (slotFontBold != null) slotFontBold.Dispose();
        if (closeBtnFont != null) closeBtnFont.Dispose();
        if (plusFont != null) plusFont.Dispose();
        if (kanbanBigFont != null) kanbanBigFont.Dispose();
    }
}
