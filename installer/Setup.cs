// VbaCode Add-in 설치 프로그램 (WinForms, .NET Framework 4)
// 애드인 복사 · 엑셀 추가 기능 등록 · 신뢰할 수 있는 위치 · 리본 적용 / 업데이트 · 제거
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

static class Theme
{
    public static readonly Color Green = Color.FromArgb(16, 124, 65);
    public static readonly Color GreenDark = Color.FromArgb(11, 92, 48);
    public static readonly Color GreenLight = Color.FromArgb(24, 160, 88);
    public static readonly Color GreenSoft = Color.FromArgb(232, 245, 237);
    public static readonly Color Bg = Color.FromArgb(248, 249, 250);
    public static readonly Color Card = Color.White;
    public static readonly Color Border = Color.FromArgb(226, 230, 234);
    public static readonly Color Text = Color.FromArgb(32, 37, 43);
    public static readonly Color Sub = Color.FromArgb(104, 112, 122);
    public static readonly Color Red = Color.FromArgb(200, 55, 55);
    public static readonly Color RedSoft = Color.FromArgb(253, 236, 236);
    public static float S = 1f; // DPI 배율
    public static int P(float v) { return (int)Math.Round(v * S); }
    public const string FontName = "Malgun Gothic";
    public static Font F(float pt, FontStyle st = FontStyle.Regular) { return new Font(FontName, pt, st); }

    public static GraphicsPath Round(RectangleF r, float rad)
    {
        var p = new GraphicsPath();
        float d = rad * 2;
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }

    public static void Hq(Graphics g)
    {
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
    }

    public static void Check(Graphics g, RectangleF r, Color c, float w)
    {
        using (var pen = new Pen(c, w) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            g.DrawLines(pen, new[] {
                new PointF(r.X + r.Width * 0.27f, r.Y + r.Height * 0.52f),
                new PointF(r.X + r.Width * 0.44f, r.Y + r.Height * 0.68f),
                new PointF(r.X + r.Width * 0.74f, r.Y + r.Height * 0.36f) });
    }
}

// ───────────── 공통 컨트롤 ─────────────

enum BtnKind { Primary, Secondary, Danger }

class FlatButton : Control
{
    public BtnKind Kind;
    bool hover, down;
    public FlatButton(string text, BtnKind kind)
    {
        Text = text; Kind = kind;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent;
        Font = Theme.F(10f, kind == BtnKind.Secondary ? FontStyle.Regular : FontStyle.Bold);
        Cursor = Cursors.Hand;
        var sz = TextRenderer.MeasureText(text, Font);
        Size = new Size(Math.Max(Theme.P(104), sz.Width + Theme.P(40)), Theme.P(40));
    }
    protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { hover = false; down = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
    protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; Theme.Hq(g);
        var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
        Color fill, fore, border;
        switch (Kind)
        {
            case BtnKind.Primary:
                fill = down ? Theme.GreenDark : hover ? Theme.GreenLight : Theme.Green; fore = Color.White; border = fill; break;
            case BtnKind.Danger:
                fill = down ? Color.FromArgb(160, 40, 40) : hover ? Color.FromArgb(220, 70, 70) : Theme.Red; fore = Color.White; border = fill; break;
            default:
                fill = down ? Color.FromArgb(232, 235, 238) : hover ? Color.FromArgb(241, 243, 245) : Color.White; fore = Theme.Text; border = Theme.Border; break;
        }
        if (!Enabled) { fill = Color.FromArgb(220, 223, 226); fore = Color.FromArgb(150, 155, 160); border = fill; }
        using (var p = Theme.Round(r, Theme.P(8)))
        using (var b = new SolidBrush(fill))
        using (var pen = new Pen(border))
        { g.FillPath(b, p); g.DrawPath(pen, p); }
        TextRenderer.DrawText(g, Text, Font, Rectangle.Round(r), fore, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }
}

// 업데이트 / 제거 선택 카드
class OptionCard : Control
{
    public string Title, Desc, Badge;
    public Color Accent, AccentSoft;
    bool hover;
    public OptionCard(string title, string desc, string badge, Color accent, Color soft, int width)
    {
        Title = title; Desc = desc; Badge = badge; Accent = accent; AccentSoft = soft;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent; Cursor = Cursors.Hand;
        var descFont = Theme.F(9f);
        int textW = width - Theme.P(100);
        var dh = TextRenderer.MeasureText(desc, descFont, new Size(textW, 1000), TextFormatFlags.WordBreak).Height;
        Size = new Size(width, Math.Max(Theme.P(84), Theme.P(46) + dh + Theme.P(16)));
    }
    protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; Theme.Hq(g);
        var r = new RectangleF(1, 1, Width - 3, Height - 3);
        using (var p = Theme.Round(r, Theme.P(10)))
        {
            using (var b = new SolidBrush(hover ? AccentSoft : Theme.Card)) g.FillPath(b, p);
            using (var pen = new Pen(hover ? Accent : Theme.Border, hover ? 2f : 1f)) g.DrawPath(pen, p);
        }
        // 아이콘 원
        float d = Theme.P(44);
        var ic = new RectangleF(Theme.P(18), Theme.P(18), d, d);
        using (var b = new SolidBrush(AccentSoft)) g.FillEllipse(b, ic);
        using (var f = Theme.F(14f, FontStyle.Bold))
            TextRenderer.DrawText(g, Badge, f, Rectangle.Round(ic), Accent, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        int x = Theme.P(78);
        using (var f = Theme.F(11.5f, FontStyle.Bold))
            TextRenderer.DrawText(g, Title, f, new Point(x, Theme.P(16)), Theme.Text);
        using (var f = Theme.F(9f))
            TextRenderer.DrawText(g, Desc, f, new Rectangle(x, Theme.P(44), Width - x - Theme.P(40), Height - Theme.P(48)), Theme.Sub, TextFormatFlags.WordBreak);
        // 화살표
        using (var pen = new Pen(hover ? Accent : Theme.Border, Theme.P(2)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
        {
            float ax = Width - Theme.P(26), ay = Height / 2f;
            g.DrawLines(pen, new[] { new PointF(ax - Theme.P(5), ay - Theme.P(7)), new PointF(ax + Theme.P(2), ay), new PointF(ax - Theme.P(5), ay + Theme.P(7)) });
        }
    }
}

enum StepState { Pending, Running, Done, Fail }

class StepRow : Control
{
    StepState state = StepState.Pending;
    int tick;
    public StepState State { get { return state; } set { state = value; Invalidate(); } }
    public StepRow(string text, int width)
    {
        Text = text;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent;
        Font = Theme.F(10f);
        Size = new Size(width, Theme.P(40));
    }
    public void Spin() { tick++; if (state == StepState.Running) Invalidate(); }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; Theme.Hq(g);
        float d = Theme.P(24);
        var c = new RectangleF(Theme.P(2), (Height - d) / 2f, d, d);
        switch (state)
        {
            case StepState.Pending:
                using (var pen = new Pen(Theme.Border, 2f)) g.DrawEllipse(pen, c); break;
            case StepState.Running:
                using (var pen = new Pen(Theme.GreenSoft, Theme.P(3))) g.DrawEllipse(pen, c);
                using (var pen = new Pen(Theme.Green, Theme.P(3)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    g.DrawArc(pen, c, (tick * 30) % 360, 100);
                break;
            case StepState.Done:
                using (var b = new SolidBrush(Theme.Green)) g.FillEllipse(b, c);
                Theme.Check(g, c, Color.White, Theme.P(2.2f)); break;
            case StepState.Fail:
                using (var b = new SolidBrush(Theme.Red)) g.FillEllipse(b, c);
                using (var f = Theme.F(10f, FontStyle.Bold))
                    TextRenderer.DrawText(g, "!", f, Rectangle.Round(c), Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                break;
        }
        var col = state == StepState.Pending ? Theme.Sub : Theme.Text;
        using (var f = Theme.F(10f, state == StepState.Running ? FontStyle.Bold : FontStyle.Regular))
            TextRenderer.DrawText(g, Text, f, new Rectangle(Theme.P(38), 0, Width - Theme.P(38), Height), col, TextFormatFlags.VerticalCenter);
    }
}

// ───────────── 설치 로직 ─────────────

static class Installer
{
    public const string Version = "v1.1";
    public const string InstallDir = @"C:\excel";
    public const string XlamName = "vbacode.xlam";
    public const string TrustDesc = "VbaCode Add-in";
    public static string XlamPath { get { return Path.Combine(InstallDir, XlamName); } }
    public static string OfficeUIPath
    {
        get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Microsoft\Office\Excel.officeUI"); }
    }

    static byte[] Res(string name)
    {
        using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
        using (var m = new MemoryStream()) { s.CopyTo(m); return m.ToArray(); }
    }
    static byte[] xlam, ribbon;
    public static byte[] Xlam { get { return xlam ?? (xlam = Res("vbacode.xlam")); } }
    public static byte[] Ribbon { get { return ribbon ?? (ribbon = Res("ribbon.officeUI")); } }

    public static List<string> OfficeVersions()
    {
        var list = new List<string>();
        using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office"))
            if (k != null)
                foreach (var v in k.GetSubKeyNames())
                    if (Regex.IsMatch(v, @"^\d+\.0$"))
                        using (var ex = k.OpenSubKey(v + @"\Excel")) if (ex != null) list.Add(v);
        if (list.Count == 0) list.Add("16.0");
        return list;
    }
    static string OptKey(string v) { return @"Software\Microsoft\Office\" + v + @"\Excel\Options"; }
    static string TrustKey(string v) { return @"Software\Microsoft\Office\" + v + @"\Excel\Security\Trusted Locations"; }

    static bool IsOurOpen(RegistryKey k, string name)
    {
        if (!Regex.IsMatch(name, @"^OPEN\d*$", RegexOptions.IgnoreCase)) return false;
        var val = k.GetValue(name) as string;
        return val != null && val.IndexOf(XlamName, StringComparison.OrdinalIgnoreCase) >= 0;
    }

    public static bool IsInstalled()
    {
        if (File.Exists(XlamPath)) return true;
        foreach (var v in OfficeVersions())
            using (var k = Registry.CurrentUser.OpenSubKey(OptKey(v)))
                if (k != null && k.GetValueNames().Any(n => IsOurOpen(k, n))) return true;
        return false;
    }

    public static bool ExcelRunning() { return Process.GetProcessesByName("EXCEL").Length > 0; }

    // 설치 단계
    public static void CopyXlam()
    {
        Directory.CreateDirectory(InstallDir);
        File.WriteAllBytes(XlamPath, Xlam);
    }

    public static void RegisterAddin()
    {
        foreach (var v in OfficeVersions())
            using (var k = Registry.CurrentUser.CreateSubKey(OptKey(v)))
            {
                var names = k.GetValueNames();
                if (names.Any(n => IsOurOpen(k, n))) continue;
                var used = new HashSet<string>(names.Select(n => n.ToUpperInvariant()));
                string name = "OPEN";
                for (int i = 1; used.Contains(name); i++) name = "OPEN" + i;
                k.SetValue(name, "\"" + XlamPath + "\"", RegistryValueKind.String);
            }
    }

    static IEnumerable<string> OurTrustKeys(RegistryKey tk)
    {
        foreach (var sub in tk.GetSubKeyNames())
            using (var s = tk.OpenSubKey(sub))
            {
                var p = s == null ? null : s.GetValue("Path") as string;
                if (p != null && string.Equals(p.TrimEnd(new[] { '\\' }), InstallDir, StringComparison.OrdinalIgnoreCase))
                    yield return sub;
            }
    }

    public static void AddTrustedLocation()
    {
        foreach (var v in OfficeVersions())
            using (var tk = Registry.CurrentUser.CreateSubKey(TrustKey(v)))
            {
                if (OurTrustKeys(tk).Any()) continue;
                var existing = new HashSet<string>(tk.GetSubKeyNames().Select(n => n.ToLowerInvariant()));
                int i = 0; while (existing.Contains("location" + i)) i++;
                using (var s = tk.CreateSubKey("Location" + i))
                {
                    s.SetValue("Path", InstallDir + @"\", RegistryValueKind.String);
                    s.SetValue("AllowSubfolders", 1, RegistryValueKind.DWord);
                    s.SetValue("Description", TrustDesc, RegistryValueKind.String);
                }
            }
    }

    // 반환: 백업 파일 경로 (없으면 null)
    public static string ApplyRibbon()
    {
        var p = OfficeUIPath;
        Directory.CreateDirectory(Path.GetDirectoryName(p));
        string backup = null;
        if (File.Exists(p))
        {
            var old = File.ReadAllBytes(p);
            if (!old.SequenceEqual(Ribbon))
            {
                backup = p + ".backup-" + DateTime.Now.ToString("yyyyMMdd-HHmmss");
                File.WriteAllBytes(backup, old);
            }
        }
        File.WriteAllBytes(p, Ribbon);
        return backup;
    }

    // 제거 단계
    public static void UnregisterAddin()
    {
        foreach (var v in OfficeVersions())
            using (var k = Registry.CurrentUser.OpenSubKey(OptKey(v), true))
                if (k != null)
                    foreach (var n in k.GetValueNames().Where(n => IsOurOpen(k, n)).ToList()) k.DeleteValue(n, false);
    }

    public static void RemoveTrustedLocation()
    {
        foreach (var v in OfficeVersions())
            using (var tk = Registry.CurrentUser.OpenSubKey(TrustKey(v), true))
                if (tk != null)
                    foreach (var sub in OurTrustKeys(tk).ToList())
                    {
                        string desc;
                        using (var s = tk.OpenSubKey(sub)) desc = s.GetValue("Description") as string;
                        if (desc == TrustDesc) tk.DeleteSubKeyTree(sub, false);
                    }
    }

    // 반환: 결과 설명 (리본을 그대로 뒀으면 null)
    public static string RemoveRibbon()
    {
        var p = OfficeUIPath;
        if (!File.Exists(p) || !File.ReadAllBytes(p).SequenceEqual(Ribbon)) return null;
        var dir = Path.GetDirectoryName(p);
        var backups = Directory.GetFiles(dir, "Excel.officeUI.backup-*").OrderBy(x => x).ToList();
        if (backups.Count > 0)
        {
            File.Copy(backups.Last(), p, true);
            return "설치 전에 쓰던 리본 설정을 되돌렸습니다.";
        }
        File.Delete(p);
        return "CustomFunction 리본 탭을 지웠습니다.";
    }

    public static void DeleteXlam()
    {
        if (File.Exists(XlamPath)) File.Delete(XlamPath);
    }
}

// ───────────── 메인 창 ─────────────

class MainForm : Form
{
    const int W = 580, H = 520, HeaderH = 112;
    Panel body;
    Label closeBtn;
    System.Windows.Forms.Timer spinTimer;
    List<StepRow> rows = new List<StepRow>();
    Point dragStart;

    public MainForm()
    {
        Text = "VbaCode Add-in " + Installer.Version + " 설치";
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(Theme.P(W), Theme.P(H));
        BackColor = Theme.Bg;
        Font = Theme.F(10f);
        DoubleBuffered = true;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        // 헤더 드래그
        MouseDown += (s, e) => { if (e.Button == MouseButtons.Left) dragStart = e.Location; };
        MouseMove += (s, e) => { if (e.Button == MouseButtons.Left && e.Y < Theme.P(HeaderH)) Location = new Point(Location.X + e.X - dragStart.X, Location.Y + e.Y - dragStart.Y); };

        closeBtn = new Label
        {
            Text = "×", Font = Theme.F(16f), ForeColor = Color.FromArgb(220, 255, 255, 255), BackColor = Color.Transparent,
            Size = new Size(Theme.P(40), Theme.P(36)), TextAlign = ContentAlignment.MiddleCenter, Cursor = Cursors.Hand,
            Location = new Point(Theme.P(W) - Theme.P(44), Theme.P(6))
        };
        closeBtn.MouseEnter += (s, e) => closeBtn.ForeColor = Color.White;
        closeBtn.MouseLeave += (s, e) => closeBtn.ForeColor = Color.FromArgb(220, 255, 255, 255);
        closeBtn.Click += (s, e) => Close();
        Controls.Add(closeBtn);

        body = new Panel { Location = new Point(0, Theme.P(HeaderH)), Size = new Size(Theme.P(W), Theme.P(H - HeaderH)), BackColor = Theme.Bg };
        Controls.Add(body);

        spinTimer = new System.Windows.Forms.Timer { Interval = 40 };
        spinTimer.Tick += (s, e) => { foreach (var r in rows) r.Spin(); };
        spinTimer.Start();

        var pv = Environment.GetEnvironmentVariable("VBACODE_PREVIEW");
        if (pv != null) { Preview(pv); return; }
        if (Installer.IsInstalled()) ShowManage(); else ShowWelcome();
    }

    // 화면 확인용 (환경 변수 VBACODE_PREVIEW)
    void Preview(string page)
    {
        switch (page)
        {
            case "manage": ShowManage(); break;
            case "confirm": ShowConfirmRemove(); break;
            case "wait":
                NewPage(); AddHeading("엑셀을 닫아 주세요", "엑셀이 켜져 있으면 애드인 파일과 리본 설정을 바꿀 수 없습니다.");
                { var row = new StepRow("열려 있는 문서를 저장하고 엑셀을 닫으면 자동으로 계속합니다…", ContentW) { Location = new Point(Left0, y), State = StepState.Running }; rows.Add(row); body.Controls.Add(row); y += row.Height + Theme.P(14); }
                AddNote("엑셀 창이 여러 개면 모두 닫아야 합니다. 작업 표시줄에 엑셀 아이콘이 남아 있는지 확인해 주세요.");
                AddButtons(Btn("취소", BtnKind.Secondary, Close)); break;
            case "progress":
                NewPage(); closeBtn.Visible = false; AddHeading("설치하는 중…", "잠시만 기다려 주세요.");
                { var names = new[] { @"애드인 파일 복사 (C:\excel\vbacode.xlam)", "엑셀 추가 기능 등록", "신뢰할 수 있는 위치 등록", "리본 메뉴 적용" };
                  var st = new[] { StepState.Done, StepState.Done, StepState.Running, StepState.Pending };
                  for (int i = 0; i < 4; i++) { var r = new StepRow(names[i], ContentW) { Location = new Point(Left0, y), State = st[i] }; rows.Add(r); body.Controls.Add(r); y += r.Height + Theme.P(4); } }
                break;
            case "done": ShowInstallDone(@"C:\Users\teacher\AppData\Local\Microsoft\Office\Excel.officeUI.backup-20261212-082800"); break;
            case "removed": ShowRemoveDone(null); break;
            case "error": ShowError("리본 메뉴 적용", new IOException("다른 프로세스가 파일을 사용 중이므로 접근할 수 없습니다."), true); break;
            default: ShowWelcome(); break;
        }
    }

    protected override CreateParams CreateParams
    {
        get { var cp = base.CreateParams; cp.ClassStyle |= 0x20000; /* CS_DROPSHADOW */ return cp; }
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; Theme.Hq(g);
        var hr = new Rectangle(0, 0, ClientSize.Width, Theme.P(HeaderH));
        using (var b = new LinearGradientBrush(hr, Theme.GreenDark, Theme.GreenLight, 20f)) g.FillRectangle(b, hr);
        // 장식 원
        using (var b = new SolidBrush(Color.FromArgb(18, 255, 255, 255)))
        {
            g.FillEllipse(b, ClientSize.Width - Theme.P(150), -Theme.P(70), Theme.P(220), Theme.P(220));
            g.FillEllipse(b, ClientSize.Width - Theme.P(260), Theme.P(50), Theme.P(120), Theme.P(120));
        }
        // 로고
        var logo = new RectangleF(Theme.P(28), Theme.P(30), Theme.P(52), Theme.P(52));
        using (var p = Theme.Round(logo, Theme.P(12)))
        using (var b = new SolidBrush(Color.White)) g.FillPath(b, p);
        using (var f = Theme.F(20f, FontStyle.Bold))
            TextRenderer.DrawText(g, "V", f, Rectangle.Round(logo), Theme.Green, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        // 제목
        int tx = Theme.P(96);
        using (var f = Theme.F(17f, FontStyle.Bold))
        {
            TextRenderer.DrawText(g, "VbaCode Add-in", f, new Point(tx, Theme.P(26)), Color.White);
            var tw = TextRenderer.MeasureText("VbaCode Add-in", f).Width;
            var chip = new RectangleF(tx + tw + Theme.P(4), Theme.P(35), Theme.P(44), Theme.P(22));
            using (var p = Theme.Round(chip, Theme.P(11)))
            using (var b = new SolidBrush(Color.FromArgb(50, 255, 255, 255))) g.FillPath(b, p);
            using (var cf = Theme.F(8.5f, FontStyle.Bold))
                TextRenderer.DrawText(g, Installer.Version, cf, Rectangle.Round(chip), Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }
        using (var f = Theme.F(9.5f))
            TextRenderer.DrawText(g, "교무업무를 빠르게 해 주는 엑셀 도구 모음", f, new Point(tx, Theme.P(64)), Color.FromArgb(225, 255, 255, 255));
        // 테두리
        using (var pen = new Pen(Color.FromArgb(190, 196, 202))) g.DrawRectangle(pen, 0, 0, ClientSize.Width - 1, ClientSize.Height - 1);
    }

    // ── 페이지 도우미 ──
    int y;
    int Left0 { get { return Theme.P(32); } }
    int ContentW { get { return Theme.P(W - 64); } }

    void NewPage()
    {
        body.SuspendLayout();
        foreach (Control c in body.Controls.Cast<Control>().ToList()) { body.Controls.Remove(c); c.Dispose(); }
        rows.Clear();
        y = Theme.P(26);
        body.ResumeLayout();
        closeBtn.Visible = true;
    }

    Label AddText(string text, Font font, Color color, int gapAfter, int indent = 0)
    {
        var l = new Label
        {
            Text = text, Font = font, ForeColor = color, BackColor = Color.Transparent, AutoSize = true,
            MaximumSize = new Size(ContentW - indent, 0), Location = new Point(Left0 + indent, y)
        };
        body.Controls.Add(l);
        y += l.PreferredHeight + gapAfter;
        return l;
    }

    void AddHeading(string title, string sub)
    {
        AddText(title, Theme.F(14f, FontStyle.Bold), Theme.Text, Theme.P(6));
        if (sub != null) AddText(sub, Theme.F(9.5f), Theme.Sub, Theme.P(18));
    }

    // 번호 붙은 항목
    void AddItem(string num, string title, string desc)
    {
        var top = y;
        var badge = new Badge(num) { Location = new Point(Left0, top + Theme.P(1)) };
        body.Controls.Add(badge);
        int indent = Theme.P(38);
        AddText(title, Theme.F(10f, FontStyle.Bold), Theme.Text, Theme.P(2), indent);
        if (desc != null) AddText(desc, Theme.F(9f), Theme.Sub, Theme.P(12), indent);
        else y += Theme.P(10);
    }

    void AddNote(string text, bool warn = false)
    {
        var n = new NoteBox(text, ContentW, warn) { Location = new Point(Left0, y) };
        body.Controls.Add(n);
        y += n.Height + Theme.P(12);
    }

    void AddButtons(params FlatButton[] btns)
    {
        int x = Theme.P(W) - Theme.P(32);
        int by = body.Height - Theme.P(40) - Theme.P(24);
        foreach (var b in btns.Reverse())
        {
            x -= b.Width;
            b.Location = new Point(x, by);
            body.Controls.Add(b);
            x -= Theme.P(10);
        }
        // 구분선
        var line = new Panel { BackColor = Theme.Border, Location = new Point(0, by - Theme.P(20)), Size = new Size(body.Width, 1) };
        body.Controls.Add(line);
    }

    // ── 페이지들 ──

    void ShowWelcome()
    {
        NewPage();
        AddHeading("설치를 시작할까요?", "행 삭제·셀 병합·조사 연결·자리배치표 등 교무업무 도구를\n엑셀 리본에 추가합니다.");
        AddItem("1", "애드인 파일 복사", @"C:\excel 폴더를 만들고 vbacode.xlam을 넣습니다.");
        AddItem("2", "엑셀 추가 기능 등록", "엑셀을 켤 때마다 자동으로 불러옵니다.");
        AddItem("3", "신뢰할 수 있는 위치 등록", @"C:\excel 폴더의 매크로가 경고 없이 실행됩니다.");
        AddItem("4", "리본에 [CustomFunction] 탭 추가", "지금 쓰는 리본·빠른 실행 도구 모음 설정은 먼저 백업합니다.");
        AddButtons(Btn("취소", BtnKind.Secondary, Close), Btn("설치하기", BtnKind.Primary, () => WaitExcel(() => RunSteps(true))));
        AddFootnote("관리자 권한 없이 지금 사용자에게만 설치됩니다.");
    }

    void ShowManage()
    {
        NewPage();
        string when = "";
        try { if (File.Exists(Installer.XlamPath)) when = "  ·  " + File.GetLastWriteTime(Installer.XlamPath).ToString("yyyy-MM-dd HH:mm") + " 설치"; } catch { }
        AddHeading("이미 설치되어 있습니다", Installer.XlamPath + when);
        y -= Theme.P(4);
        var up = new OptionCard("업데이트", "애드인 파일과 리본 메뉴를 " + Installer.Version + "로 바꿉니다. 엑셀 문서와 다른 설정은 그대로 둡니다.",
            "↑", Theme.Green, Theme.GreenSoft, ContentW) { Location = new Point(Left0, y) };
        up.Click += (s, e) => WaitExcel(() => RunSteps(true));
        body.Controls.Add(up); y += up.Height + Theme.P(12);
        var rm = new OptionCard("제거", "애드인 파일, 추가 기능 등록, 신뢰할 수 있는 위치, [CustomFunction] 탭을 지웁니다. 백업해 둔 이전 리본이 있으면 되돌립니다.",
            "×", Theme.Red, Theme.RedSoft, ContentW) { Location = new Point(Left0, y) };
        rm.Click += (s, e) => ShowConfirmRemove();
        body.Controls.Add(rm); y += rm.Height + Theme.P(12);
        AddButtons(Btn("닫기", BtnKind.Secondary, Close));
        AddFootnote("원하는 작업을 눌러 주세요.");
    }

    void ShowConfirmRemove()
    {
        NewPage();
        AddHeading("정말 제거할까요?", "아래 항목을 지웁니다. 엑셀 문서는 건드리지 않습니다.");
        AddItem("1", "엑셀 추가 기능 등록 해제", null);
        AddItem("2", @"신뢰할 수 있는 위치에서 C:\excel 제거", null);
        AddItem("3", "[CustomFunction] 리본 탭 제거", "백업해 둔 이전 리본 설정이 있으면 되돌립니다.");
        AddItem("4", Installer.XlamPath + " 삭제", null);
        AddButtons(Btn("뒤로", BtnKind.Secondary, ShowManage), Btn("제거하기", BtnKind.Danger, () => WaitExcel(() => RunSteps(false))));
    }

    void AddFootnote(string text)
    {
        var by = body.Height - Theme.P(40) - Theme.P(24);
        var l = new Label
        {
            Text = text, Font = Theme.F(8.5f), ForeColor = Theme.Sub, BackColor = Color.Transparent, AutoSize = true,
            Location = new Point(Left0, by + Theme.P(11))
        };
        body.Controls.Add(l);
    }

    // 엑셀이 켜져 있으면 닫힐 때까지 기다렸다가 자동으로 계속
    void WaitExcel(Action next)
    {
        if (!Installer.ExcelRunning()) { next(); return; }
        NewPage();
        AddHeading("엑셀을 닫아 주세요", "엑셀이 켜져 있으면 애드인 파일과 리본 설정을 바꿀 수 없습니다.");
        var row = new StepRow("열려 있는 문서를 저장하고 엑셀을 닫으면 자동으로 계속합니다…", ContentW) { Location = new Point(Left0, y) };
        row.State = StepState.Running;
        rows.Add(row); body.Controls.Add(row); y += row.Height + Theme.P(14);
        AddNote("엑셀 창이 여러 개면 모두 닫아야 합니다. 작업 표시줄에 엑셀 아이콘이 남아 있는지 확인해 주세요.");
        var timer = new System.Windows.Forms.Timer { Interval = 800 };
        Action cancel = () => { timer.Stop(); timer.Dispose(); if (Installer.IsInstalled()) ShowManage(); else ShowWelcome(); };
        timer.Tick += (s, e) =>
        {
            if (Installer.ExcelRunning()) return;
            timer.Stop(); timer.Dispose(); next();
        };
        AddButtons(Btn("취소", BtnKind.Secondary, cancel));
        timer.Start();
    }

    void RunSteps(bool install)
    {
        NewPage();
        closeBtn.Visible = false;
        AddHeading(install ? "설치하는 중…" : "제거하는 중…", "잠시만 기다려 주세요.");
        var steps = install
            ? new List<KeyValuePair<string, Func<string>>> {
                Step(@"애드인 파일 복사 (C:\excel\vbacode.xlam)", () => { Installer.CopyXlam(); return null; }),
                Step("엑셀 추가 기능 등록", () => { Installer.RegisterAddin(); return null; }),
                Step("신뢰할 수 있는 위치 등록", () => { Installer.AddTrustedLocation(); return null; }),
                Step("리본 메뉴 적용", Installer.ApplyRibbon) }
            : new List<KeyValuePair<string, Func<string>>> {
                Step("엑셀 추가 기능 등록 해제", () => { Installer.UnregisterAddin(); return null; }),
                Step("신뢰할 수 있는 위치 제거", () => { Installer.RemoveTrustedLocation(); return null; }),
                Step("리본 메뉴 정리", Installer.RemoveRibbon),
                Step("애드인 파일 삭제", () => { Installer.DeleteXlam(); return null; }) };
        foreach (var s in steps)
        {
            var r = new StepRow(s.Key, ContentW) { Location = new Point(Left0, y) };
            rows.Add(r); body.Controls.Add(r); y += r.Height + Theme.P(4);
        }
        var stepRows = rows.ToList();
        string lastResult = null;
        var t = new Thread(() =>
        {
            for (int i = 0; i < steps.Count; i++)
            {
                int idx = i;
                SafeInvoke((Action)(() => stepRows[idx].State = StepState.Running));
                Thread.Sleep(350);
                try
                {
                    var res = steps[idx].Value();
                    if (idx == 3 || (!install && idx == 2)) lastResult = res ?? lastResult;
                    SafeInvoke((Action)(() => stepRows[idx].State = StepState.Done));
                }
                catch (Exception ex)
                {
                    SafeInvoke((Action)(() => { stepRows[idx].State = StepState.Fail; ShowError(steps[idx].Key, ex, install); }));
                    return;
                }
            }
            Thread.Sleep(300);
            SafeInvoke((Action)(() => { if (install) ShowInstallDone(lastResult); else ShowRemoveDone(lastResult); }));
        }) { IsBackground = true };
        t.Start();
    }

    void SafeInvoke(Action a) { try { if (!IsDisposed) Invoke(a); } catch { } }

    static KeyValuePair<string, Func<string>> Step(string name, Func<string> f) { return new KeyValuePair<string, Func<string>>(name, f); }

    void AddBigCheck(bool ok)
    {
        var c = new BigMark(ok) { Location = new Point(Left0, y) };
        body.Controls.Add(c);
    }

    void ShowInstallDone(string backup)
    {
        NewPage();
        AddBigCheck(true);
        int saveY = y; y += Theme.P(2);
        var t = AddText("설치가 끝났습니다", Theme.F(14f, FontStyle.Bold), Theme.Text, Theme.P(4), Theme.P(62));
        AddText("엑셀을 실행하면 리본 오른쪽에 [CustomFunction] 탭이 생깁니다.", Theme.F(9.5f), Theme.Sub, Theme.P(22), Theme.P(62));
        AddItem("✓", @"애드인 파일: C:\excel\vbacode.xlam", null);
        AddItem("✓", "엑셀 추가 기능 등록 · 신뢰할 수 있는 위치 등록", null);
        AddItem("✓", "리본 메뉴 적용", null);
        if (backup != null)
            AddNote("기존 리본 설정을 백업했습니다. 나중에 제거하면 자동으로 되돌아갑니다.\n" +
                "백업 파일: " + Path.GetFileName(backup) + "\n" +
                "위치: %LOCALAPPDATA%\\Microsoft\\Office");
        AddButtons(Btn("닫기", BtnKind.Secondary, Close), Btn("엑셀 열기", BtnKind.Primary, () =>
        {
            try { Process.Start("excel.exe"); } catch { }
            Close();
        }));
        AddFootnote("업데이트·제거는 이 파일을 다시 실행하세요.");
    }

    void ShowRemoveDone(string ribbonMsg)
    {
        NewPage();
        AddBigCheck(true);
        y += Theme.P(2);
        AddText("제거가 끝났습니다", Theme.F(14f, FontStyle.Bold), Theme.Text, Theme.P(4), Theme.P(62));
        AddText("엑셀을 다시 실행하면 반영됩니다.", Theme.F(9.5f), Theme.Sub, Theme.P(22), Theme.P(62));
        AddItem("✓", "엑셀 추가 기능 등록 해제", null);
        AddItem("✓", @"신뢰할 수 있는 위치에서 C:\excel 제거", null);
        AddItem("✓", "애드인 파일 삭제", null);
        if (ribbonMsg != null) AddItem("✓", ribbonMsg, null);
        else AddNote("리본 설정은 설치 후 직접 바꾸신 것으로 보여 그대로 두었습니다. [CustomFunction] 탭은 엑셀 옵션 → 리본 사용자 지정에서 지울 수 있습니다.", true);
        AddButtons(Btn("닫기", BtnKind.Primary, Close));
    }

    void ShowError(string step, Exception ex, bool install)
    {
        NewPage();
        AddHeading(install ? "설치하지 못했습니다" : "제거하지 못했습니다", "바뀐 내용이 일부 남아 있을 수 있습니다. 원인을 해결한 뒤 다시 실행하면 이어서 처리합니다.");
        var note = new NoteBox("「" + step + "」 단계에서 문제가 생겼습니다.\n" + ex.Message +
            "\n\n엑셀이 완전히 닫혔는지 확인한 뒤 다시 실행해 주세요.", ContentW, true) { Location = new Point(Left0, y) };
        body.Controls.Add(note);
        AddButtons(Btn("닫기", BtnKind.Secondary, Close));
    }

    FlatButton Btn(string text, BtnKind kind, Action onClick)
    {
        var b = new FlatButton(text, kind);
        b.Click += (s, e) => onClick();
        return b;
    }
}

// 번호 배지
class Badge : Control
{
    public Badge(string t)
    {
        Text = t;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent;
        Size = new Size(Theme.P(24), Theme.P(24));
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; Theme.Hq(g);
        var r = new RectangleF(0, 0, Width - 1, Height - 1);
        using (var b = new SolidBrush(Theme.GreenSoft)) g.FillEllipse(b, r);
        if (Text == "✓") { Theme.Check(g, r, Theme.Green, Theme.P(2f)); return; }
        using (var f = Theme.F(9f, FontStyle.Bold))
            TextRenderer.DrawText(g, Text, f, Rectangle.Round(r), Theme.Green, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }
}

// 안내 상자
class NoteBox : Control
{
    bool warn;
    public NoteBox(string text, int width, bool warn)
    {
        Text = text; this.warn = warn;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent;
        Font = Theme.F(9f);
        var h = TextRenderer.MeasureText(text, Font, new Size(width - Theme.P(32), 1000), TextFormatFlags.WordBreak).Height;
        Size = new Size(width, h + Theme.P(24));
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; Theme.Hq(g);
        var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
        var accent = warn ? Color.FromArgb(214, 130, 20) : Theme.Green;
        var fill = warn ? Color.FromArgb(255, 247, 234) : Theme.GreenSoft;
        using (var p = Theme.Round(r, Theme.P(8)))
        using (var b = new SolidBrush(fill)) g.FillPath(b, p);
        using (var b = new SolidBrush(accent)) g.FillRectangle(b, 0, Theme.P(8), Theme.P(3), Height - Theme.P(16));
        TextRenderer.DrawText(g, Text, Font, new Rectangle(Theme.P(16), Theme.P(12), Width - Theme.P(32), Height - Theme.P(20)), Theme.Text, TextFormatFlags.WordBreak);
    }
}

// 완료 표시
class BigMark : Control
{
    bool ok;
    public BigMark(bool ok)
    {
        this.ok = ok;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent;
        Size = new Size(Theme.P(48), Theme.P(48));
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; Theme.Hq(g);
        var r = new RectangleF(1, 1, Width - 3, Height - 3);
        using (var b = new SolidBrush(ok ? Theme.Green : Theme.Red)) g.FillEllipse(b, r);
        Theme.Check(g, r, Color.White, Theme.P(3.5f));
    }
}

static class Program
{
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();

    [STAThread]
    static void Main()
    {
        try { SetProcessDPIAware(); } catch { }
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        using (var g = Graphics.FromHwnd(IntPtr.Zero)) Theme.S = g.DpiX / 96f;
        Application.Run(new MainForm());
    }
}
