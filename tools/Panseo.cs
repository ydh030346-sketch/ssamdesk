using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace Panseo
{
    static class Program
    {
        [DllImport("user32.dll")]
        static extern bool SetProcessDPIAware();

        [STAThread]
        static void Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string initImage = null;
            bool autoBoard = false;
            if (args != null)
            {
                for (int i = 0; i < args.Length; i++)
                {
                    if (args[i] == "--image" && i + 1 < args.Length)
                    {
                        initImage = args[i + 1];
                        i++;
                    }
                    else if (args[i] == "--board")
                    {
                        autoBoard = true;
                    }
                }
            }

            Settings s = Settings.Load();
            string rtf, id;
            bool full;
            using (InputForm f = new InputForm(null, null, s))
            {
                if (!string.IsNullOrEmpty(initImage) && File.Exists(initImage))
                {
                    f.SetInitialImage(initImage, autoBoard);
                }
                if (f.ShowDialog() != DialogResult.OK) return;
                rtf = f.ResultRtf;
                id = f.ResultNoteId;
                full = f.ResultFullscreen;
            }
            Application.Run(new BoardForm(rtf, id, s, full));
        }
    }

    static class Native
    {
        public const int WM_SETREDRAW = 0x0B, WM_SETFOCUS = 0x07, WM_NCHITTEST = 0x84, HTTRANSPARENT = -1;
        public const int EM_REQUESTRESIZE = 0x441, EM_SETZOOM = 0x4E1;

        [DllImport("user32.dll")]
        public static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        public static void SetZoom(RichTextBox box, float zoom)
        {
            zoom = Math.Max(1f / 60f, Math.Min(60f, zoom));
            SendMessage(box.Handle, EM_SETZOOM, (IntPtr)(int)Math.Round(zoom * 1000f), (IntPtr)1000);
        }

        public static void SetRedraw(Control c, bool on)
        {
            SendMessage(c.Handle, WM_SETREDRAW, (IntPtr)(on ? 1 : 0), IntPtr.Zero);
            if (on) c.Invalidate();
        }

        // 화면 꺼짐 / 절전 막기 (영상 재생 프로그램이 쓰는 방법과 같다)
        const uint ES_CONTINUOUS = 0x80000000, ES_SYSTEM_REQUIRED = 0x00000001, ES_DISPLAY_REQUIRED = 0x00000002;

        [DllImport("kernel32.dll")]
        static extern uint SetThreadExecutionState(uint flags);

        public static bool KeepDisplayOn(bool on)
        {
            uint flags = on ? (ES_CONTINUOUS | ES_DISPLAY_REQUIRED | ES_SYSTEM_REQUIRED) : ES_CONTINUOUS;
            try { return SetThreadExecutionState(flags) != 0; }
            catch { return false; }
        }

        // 화면 보호기는 위 방법으로 막히지 않는다. 마우스를 0만큼 움직여서
        // "사람이 쓰고 있는 중"으로 만들면 화면 보호기와 자동 잠금이 미뤄진다.
        const uint MOUSEEVENTF_MOVE = 0x0001;

        [DllImport("user32.dll")]
        static extern void mouse_event(uint flags, int dx, int dy, uint data, UIntPtr extra);

        public static void PokeIdleTimer()
        {
            try { mouse_event(MOUSEEVENTF_MOVE, 0, 0, 0, UIntPtr.Zero); }
            catch { }
        }
    }

    static class AppPaths
    {
        public static string Root
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Panseo"); }
        }
        public static string Notes { get { return Path.Combine(Root, "notes"); } }
    }

    class Settings
    {
        public float FontSize = 40f;      // 새 글자의 기본 크기
        public int Style = 0;
        public bool TopMost = true;
        public bool KeepAwake = true;         // 판서가 떠 있는 동안 화면이 꺼지지 않게
        public bool BlockScreenSaver = false; // 화면 보호기와 자동 잠금까지 막을지
        public bool Bold = true;          // 새 글자의 기본 굵기
        public bool Center = false;
        public int ForeArgb = 0;          // 0 = 스타일 기본 글자색
        public int Opacity = 100;
        public string FontName = "맑은 고딕";

        static string FilePath { get { return Path.Combine(AppPaths.Root, "settings.txt"); } }

        public BoardStyle BoardStyle { get { return BoardStyle.All[Style]; } }

        // "기본색"으로 표시되는 글자의 실제 색
        public Color AutoFore { get { return ForeArgb != 0 ? Color.FromArgb(ForeArgb) : BoardStyle.Fore; } }

        public Font DefaultFont { get { return new Font(FontName, FontSize, Bold ? FontStyle.Bold : FontStyle.Regular); } }

        public static Settings Load()
        {
            Settings s = new Settings();
            try
            {
                if (!File.Exists(FilePath)) return s;
                foreach (string line in File.ReadAllLines(FilePath))
                {
                    int i = line.IndexOf('=');
                    if (i < 0) continue;
                    string k = line.Substring(0, i), v = line.Substring(i + 1);
                    switch (k)
                    {
                        case "FontSize": s.FontSize = float.Parse(v, CultureInfo.InvariantCulture); break;
                        case "Style": s.Style = int.Parse(v); break;
                        case "TopMost": s.TopMost = bool.Parse(v); break;
                        case "KeepAwake": s.KeepAwake = bool.Parse(v); break;
                        case "BlockScreenSaver": s.BlockScreenSaver = bool.Parse(v); break;
                        case "Bold": s.Bold = bool.Parse(v); break;
                        case "Center": s.Center = bool.Parse(v); break;
                        case "ForeArgb": s.ForeArgb = int.Parse(v); break;
                        case "Opacity": s.Opacity = int.Parse(v); break;
                        case "FontName": s.FontName = v; break;
                    }
                }
                if (s.Style < 0 || s.Style >= BoardStyle.All.Length) s.Style = 0;
                s.FontSize = Math.Max(8f, Math.Min(300f, s.FontSize));
                s.Opacity = Math.Max(30, Math.Min(100, s.Opacity));
            }
            catch { }
            return s;
        }

        public void Save()
        {
            try
            {
                Directory.CreateDirectory(AppPaths.Root);
                File.WriteAllLines(FilePath, new string[] {
                    "FontSize=" + FontSize.ToString(CultureInfo.InvariantCulture),
                    "Style=" + Style,
                    "TopMost=" + TopMost,
                    "KeepAwake=" + KeepAwake,
                    "BlockScreenSaver=" + BlockScreenSaver,
                    "Bold=" + Bold,
                    "Center=" + Center,
                    "ForeArgb=" + ForeArgb,
                    "Opacity=" + Opacity,
                    "FontName=" + FontName
                });
            }
            catch { }
        }
    }

    // 저장할 때는 "기본색" 글자를 특수 색(1,2,3)으로 바꿔 두고, 보여줄 때 스타일의 글자색으로 되돌린다.
    // 그래서 스타일을 바꾸면 기본색 글자만 따라 바뀌고, 직접 칠한 색은 그대로 남는다.
    static class NoteFormat
    {
        const string AutoKey = "\\red1\\green2\\blue3;";

        static string Key(Color c) { return "\\red" + c.R + "\\green" + c.G + "\\blue" + c.B + ";"; }

        public static string ToStored(string rtf, Color autoFore) { return rtf.Replace(Key(autoFore), AutoKey); }

        public static string FromStored(string rtf, Color autoFore) { return rtf.Replace(AutoKey, Key(autoFore)); }

        // 서식 있는 판서(rtf) 또는 예전 일반 텍스트 판서를 상자에 채운다
        public static void Load(RichTextBox box, string storedRtf, string plain, Settings s)
        {
            bool wasRo = box.ReadOnly;
            if (wasRo) box.ReadOnly = false;
            try
            {
                box.ForeColor = s.AutoFore;
                box.Font = s.DefaultFont;
                if (!string.IsNullOrEmpty(storedRtf))
                {
                    try { box.Rtf = FromStored(storedRtf, s.AutoFore); return; } catch { }
                }
                box.Text = plain ?? "";
                box.SelectAll();
                box.SelectionFont = s.DefaultFont;
                box.SelectionColor = s.AutoFore;
                box.Select(box.TextLength, 0);
            }
            finally
            {
                if (wasRo) box.ReadOnly = true;
            }
        }

        public static void ApplyAlignment(RichTextBox box, bool center)
        {
            bool wasRo = box.ReadOnly;
            if (wasRo) box.ReadOnly = false;
            try
            {
                int start = box.SelectionStart, len = box.SelectionLength;
                box.SelectAll();
                box.SelectionAlignment = center ? HorizontalAlignment.Center : HorizontalAlignment.Left;
                box.Select(start, len);
            }
            finally
            {
                if (wasRo) box.ReadOnly = true;
            }
        }

        public static int MaxImageWidthPx(string rtf)
        {
            if (string.IsNullOrEmpty(rtf)) return 0;
            int maxTwips = 0;
            foreach (System.Text.RegularExpressions.Match m in System.Text.RegularExpressions.Regex.Matches(rtf, @"\\picwgoal(\d+)"))
            {
                int v;
                if (int.TryParse(m.Groups[1].Value, out v) && v > maxTwips) maxTwips = v;
            }
            return maxTwips > 0 ? (int)Math.Ceiling(maxTwips / 15.0) : 0;
        }
    }

    class Note
    {
        public string Id;
        public string Plain;
        public string Rtf;     // 예전 txt 판서면 null
        public DateTime Used;

        public string Title
        {
            get
            {
                foreach (string line in Plain.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                    if (line.Trim().Length > 0) return line.Trim();
                if (!string.IsNullOrEmpty(Rtf) && Rtf.IndexOf("\\pict", StringComparison.Ordinal) >= 0)
                    return "(이미지 판서)";
                return "(빈 판서)";
            }
        }
    }

    // 판서 하나 = notes 폴더의 파일 하나(.rtf, 예전 것은 .txt). 파일 수정 시각 = 마지막 사용 시각.
    static class NoteStore
    {
        static RichTextBox converter;

        static string PathOf(string id, string ext) { return Path.Combine(AppPaths.Notes, id + ext); }

        public static string PlainOf(string rtf)
        {
            try
            {
                if (converter == null) { converter = new RichEdit50(); IntPtr h = converter.Handle; }
                converter.Rtf = rtf;
                return converter.Text;
            }
            catch { return ""; }
        }

        public static List<Note> All()
        {
            List<Note> list = new List<Note>();
            try
            {
                if (!Directory.Exists(AppPaths.Notes)) return list;
                foreach (string file in Directory.GetFiles(AppPaths.Notes))
                {
                    string ext = Path.GetExtension(file).ToLowerInvariant();
                    if (ext != ".rtf" && ext != ".txt") continue;
                    Note n = new Note();
                    n.Id = Path.GetFileNameWithoutExtension(file);
                    if (ext == ".txt" && File.Exists(PathOf(n.Id, ".rtf"))) continue;
                    string content = File.ReadAllText(file, Encoding.UTF8);
                    if (ext == ".rtf") { n.Rtf = content; n.Plain = PlainOf(content); }
                    else n.Plain = content;
                    n.Used = File.GetLastWriteTime(file);
                    list.Add(n);
                }
            }
            catch { }
            list.Sort(delegate(Note a, Note b) { return b.Used.CompareTo(a.Used); });
            return list;
        }

        // 저장하고 id를 돌려준다. 같은 내용의 판서가 이미 있으면 그걸 다시 쓴다.
        public static string Save(string id, string storedRtf)
        {
            try
            {
                Directory.CreateDirectory(AppPaths.Notes);
                if (id == null)
                {
                    foreach (Note n in All())
                        if (n.Rtf == storedRtf) { id = n.Id; break; }
                }
                if (id == null) id = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff");

                string path = PathOf(id, ".rtf");
                if (File.Exists(path) && File.ReadAllText(path, Encoding.UTF8) == storedRtf)
                    File.SetLastWriteTime(path, DateTime.Now);
                else
                    File.WriteAllText(path, storedRtf, Encoding.UTF8);

                string old = PathOf(id, ".txt");
                if (File.Exists(old)) File.Delete(old);
            }
            catch { }
            return id;
        }

        public static void Delete(string id)
        {
            foreach (string ext in new string[] { ".rtf", ".txt" })
            {
                try
                {
                    string p = PathOf(id, ext);
                    if (!File.Exists(p)) continue;
                    Microsoft.VisualBasic.FileIO.FileSystem.DeleteFile(p,
                        Microsoft.VisualBasic.FileIO.UIOption.OnlyErrorDialogs,
                        Microsoft.VisualBasic.FileIO.RecycleOption.SendToRecycleBin);
                }
                catch { }
            }
        }
    }

    class BoardStyle
    {
        public string Name;
        public Color Back, Fore, Edge;
        public int FrameWidth;

        public BoardStyle(string name, Color back, Color fore, Color edge, int frame)
        {
            Name = name; Back = back; Fore = fore; Edge = edge; FrameWidth = frame;
        }

        public static readonly BoardStyle[] All = new BoardStyle[] {
            new BoardStyle("칠판", Color.FromArgb(36, 68, 50), Color.FromArgb(245, 245, 235), Color.FromArgb(125, 88, 52), 12),
            new BoardStyle("화이트보드", Color.White, Color.FromArgb(25, 25, 25), Color.FromArgb(175, 175, 180), 6),
            new BoardStyle("포스트잇", Color.FromArgb(255, 238, 140), Color.FromArgb(40, 40, 40), Color.FromArgb(225, 200, 95), 2),
            new BoardStyle("검정", Color.FromArgb(22, 22, 22), Color.FromArgb(255, 228, 80), Color.FromArgb(70, 70, 70), 2),
        };
    }

    class InputForm : Form
    {
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        const float EditorZoom = 0.5f;   // 입력 칸에서는 실제 크기의 절반으로 보여준다
        static readonly float[] SizeSteps = { 8, 10, 12, 14, 16, 20, 24, 28, 32, 40, 48, 56, 64, 72, 80, 96, 120, 150, 200, 250, 300 };

        static readonly object[][] Palette = {
            new object[] { "흰색", Color.White },
            new object[] { "노랑", Color.FromArgb(255, 225, 60) },
            new object[] { "분홍", Color.FromArgb(255, 120, 150) },
            new object[] { "빨강", Color.FromArgb(230, 30, 30) },
            new object[] { "주황", Color.FromArgb(255, 150, 40) },
            new object[] { "연두", Color.FromArgb(140, 225, 90) },
            new object[] { "하늘", Color.FromArgb(100, 195, 255) },
            new object[] { "파랑", Color.FromArgb(30, 80, 220) },
            new object[] { "보라", Color.FromArgb(175, 120, 255) },
            new object[] { "검정", Color.FromArgb(20, 20, 20) },
        };

        RichTextBox box;
        TextBox search;
        ListView list;
        SplitContainer split;
        ToolStripComboBox sizeCombo, imgSizeCombo;
        ToolStripButton boldBtn, centerBtn, autoColorBtn;
        ComboBox styleBox;
        CheckBox topBox;
        Settings s;
        float dpi = 1f;
        List<Note> notes = new List<Note>();
        string currentId;
        string loadedPlain, loadedRtf;
        bool refreshing, updatingToolbar;

        public string ResultRtf { get; private set; }
        public string ResultNoteId { get; private set; }
        public bool ResultFullscreen { get; private set; }

        string pendingInitImage;
        bool pendingAutoBoard;

        public void SetInitialImage(string path, bool openBoardImmediately)
        {
            pendingInitImage = path;
            pendingAutoBoard = openBoardImmediately;
        }

        public InputForm(string storedRtf, string noteId, Settings settings)
        {
            s = settings;
            currentId = noteId;
            using (Graphics g = CreateGraphics()) dpi = g.DpiX / 96f;

            SuspendLayout();
            AutoScaleDimensions = new SizeF(96f, 96f);
            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "판서 - 내용 입력";
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(1000, 580);
            MinimumSize = new Size(760, 400);
            KeyPreview = true;
            TopMost = true;
            Font = new Font("맑은 고딕", 10f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            // ---- 왼쪽: 저장된 판서 목록 ----
            Label listTitle = new Label();
            listTitle.Text = "저장된 판서";
            listTitle.Font = new Font("맑은 고딕", 10f, FontStyle.Bold);
            listTitle.Dock = DockStyle.Top;
            listTitle.Height = 26;
            listTitle.TextAlign = ContentAlignment.MiddleLeft;

            search = new TextBox();
            search.Dock = DockStyle.Top;
            search.TextChanged += delegate { RefreshList(); };
            search.HandleCreated += delegate { SendMessage(search.Handle, 0x1501, (IntPtr)1, "검색"); };

            list = new ListView();
            list.View = View.Details;
            list.FullRowSelect = true;
            list.HideSelection = false;
            list.MultiSelect = false;
            list.ShowItemToolTips = true;
            list.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            list.Dock = DockStyle.Fill;
            list.Columns.Add("내용", 190);
            list.Columns.Add("최근 사용", 100);
            list.ItemSelectionChanged += OnListSelect;
            list.DoubleClick += delegate { if (list.SelectedItems.Count > 0) Submit(false); };
            list.KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Delete) DeleteSelected(); };

            FlowLayoutPanel listBtns = new FlowLayoutPanel();
            listBtns.Dock = DockStyle.Bottom;
            listBtns.AutoSize = true;
            Button newBtn = MakeButton("새로 쓰기");
            newBtn.Click += delegate { NewNote(); };
            Button delBtn = MakeButton("삭제");
            delBtn.Click += delegate { DeleteSelected(); };
            listBtns.Controls.Add(newBtn);
            listBtns.Controls.Add(delBtn);

            // ---- 오른쪽: 서식 도구 + 내용 ----
            box = new RichEdit50();
            box.Dock = DockStyle.Fill;
            box.AcceptsTab = true;
            box.DetectUrls = false;
            box.HideSelection = false;
            box.ScrollBars = RichTextBoxScrollBars.ForcedVertical;
            box.BorderStyle = BorderStyle.None;
            box.AllowDrop = true;
            box.DragEnter += OnBoxDragEnter;
            box.DragDrop += OnBoxDragDrop;
            box.SelectionChanged += delegate { UpdateToolbar(); };

            ToolStrip tools = BuildToolbar();

            Panel editorFrame = new Panel();
            editorFrame.Dock = DockStyle.Fill;
            editorFrame.Padding = new Padding(8);
            editorFrame.Controls.Add(box);

            split = new SplitContainer();
            split.Dock = DockStyle.Fill;
            split.FixedPanel = FixedPanel.Panel1;
            split.Panel1.Padding = new Padding(6, 4, 2, 4);
            split.Panel2.Padding = new Padding(2, 4, 6, 4);
            split.Panel1.Controls.Add(list);
            split.Panel1.Controls.Add(search);
            split.Panel1.Controls.Add(listTitle);
            split.Panel1.Controls.Add(listBtns);
            split.Panel2.Controls.Add(editorFrame);
            split.Panel2.Controls.Add(tools);

            // ---- 아래: 옵션과 버튼 ----
            FlowLayoutPanel bar = new FlowLayoutPanel();
            bar.Dock = DockStyle.Bottom;
            bar.AutoSize = true;
            bar.Padding = new Padding(8);
            bar.WrapContents = true;

            bar.Controls.Add(MakeLabel("스타일"));
            styleBox = new ComboBox();
            styleBox.DropDownStyle = ComboBoxStyle.DropDownList;
            styleBox.Width = 110;
            foreach (BoardStyle st in BoardStyle.All) styleBox.Items.Add(st.Name);
            styleBox.SelectedIndex = s.Style;
            styleBox.Margin = new Padding(3, 6, 12, 3);
            styleBox.SelectedIndexChanged += delegate { ChangeStyle(styleBox.SelectedIndex); };
            bar.Controls.Add(styleBox);

            topBox = new CheckBox();
            topBox.Text = "항상 위에";
            topBox.AutoSize = true;
            topBox.Checked = s.TopMost;
            topBox.Margin = new Padding(3, 9, 16, 3);
            bar.Controls.Add(topBox);

            Button ok = MakeButton("띄우기 (Ctrl+Enter)");
            ok.Click += delegate { Submit(false); };
            bar.Controls.Add(ok);

            Button full = MakeButton("전체 화면으로 띄우기 (F11)");
            full.Click += delegate { Submit(true); };
            bar.Controls.Add(full);

            Button cancel = MakeButton("취소");
            cancel.DialogResult = DialogResult.Cancel;
            bar.Controls.Add(cancel);
            CancelButton = cancel;

            Controls.Add(split);
            Controls.Add(bar);
            ResumeLayout(true);

            LoadIntoEditor(storedRtf, "");
            loadedPlain = box.Text;
            loadedRtf = box.Rtf;
            RefreshList();
        }

        ToolStrip BuildToolbar()
        {
            ToolStrip t = new ToolStrip();
            t.Dock = DockStyle.Top;
            t.GripStyle = ToolStripGripStyle.Hidden;
            t.Font = new Font("맑은 고딕", 10f);
            t.Padding = new Padding(6, 2, 6, 2);
            t.ImageScalingSize = new Size((int)(18 * dpi), (int)(18 * dpi));
            t.LayoutStyle = ToolStripLayoutStyle.Flow;   // 창이 좁으면 다음 줄로 넘어간다

            t.Items.Add(new ToolStripLabel("크기"));
            sizeCombo = new ToolStripComboBox();
            sizeCombo.DropDownStyle = ComboBoxStyle.DropDown;
            sizeCombo.AutoSize = false;
            sizeCombo.Width = (int)(64 * dpi);
            foreach (float f in SizeSteps) sizeCombo.Items.Add(f.ToString(CultureInfo.InvariantCulture));
            sizeCombo.ToolTipText = "선택한 글자의 크기";
            sizeCombo.SelectedIndexChanged += delegate { if (!updatingToolbar) ApplySizeFromCombo(); };
            sizeCombo.KeyDown += delegate(object o, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; ApplySizeFromCombo(); }
            };
            t.Items.Add(sizeCombo);

            t.Items.Add(MakeTool("가+", "글자 크게 (Ctrl+])", delegate { StepSize(1); }));
            t.Items.Add(MakeTool("가-", "글자 작게 (Ctrl+[)", delegate { StepSize(-1); }));
            boldBtn = MakeTool("굵게", "굵게 (Ctrl+B)", delegate { ToggleBold(); });
            boldBtn.Font = new Font("맑은 고딕", 10f, FontStyle.Bold);
            t.Items.Add(boldBtn);
            t.Items.Add(new ToolStripSeparator());

            autoColorBtn = MakeTool("기본색", "스타일의 기본 글자색 (스타일을 바꾸면 따라 바뀜)", delegate { SetColor(s.AutoFore); });
            autoColorBtn.DisplayStyle = ToolStripItemDisplayStyle.ImageAndText;
            t.Items.Add(autoColorBtn);
            foreach (object[] p in Palette)
            {
                Color c = (Color)p[1];
                ToolStripButton b = MakeTool("", (string)p[0], delegate { SetColor(c); });
                b.DisplayStyle = ToolStripItemDisplayStyle.Image;
                b.Image = Swatch(c);
                t.Items.Add(b);
            }
            t.Items.Add(MakeTool("다른 색…", "색 직접 고르기", delegate
            {
                using (ColorDialog cd = new ColorDialog())
                {
                    cd.FullOpen = true;
                    if (box.SelectionColor != Color.Empty) cd.Color = box.SelectionColor;
                    if (cd.ShowDialog(this) == DialogResult.OK) SetColor(cd.Color);
                }
            }));
            t.Items.Add(new ToolStripSeparator());

            centerBtn = MakeTool("가운데 정렬", "전체 가운데 정렬", delegate
            {
                s.Center = !s.Center;
                centerBtn.Checked = s.Center;
                NoteFormat.ApplyAlignment(box, s.Center);
                box.Focus();
            });
            centerBtn.Checked = s.Center;
            t.Items.Add(centerBtn);
            t.Items.Add(MakeTool("서식 지우기", "선택한 글자를 기본 크기·기본색으로", delegate { ClearFormat(); }));
            t.Items.Add(new ToolStripSeparator());
            t.Items.Add(MakeTool("그림 넣기", "이미지 파일(PNG·JPG 등)을 판서에 삽입 (드래그 앤 드롭도 가능)", delegate { InsertImageFromFile(); }));
            t.Items.Add(MakeTool("그림 붙여넣기", "클립보드 이미지 붙여넣기 (Ctrl+V)", delegate { PasteImageFromClipboard(); }));
            imgSizeCombo = new ToolStripComboBox();
            imgSizeCombo.DropDownStyle = ComboBoxStyle.DropDownList;
            imgSizeCombo.AutoSize = false;
            imgSizeCombo.Width = (int)(86 * dpi);
            imgSizeCombo.Items.AddRange(new object[] { "작게", "보통", "크게", "원본" });
            imgSizeCombo.SelectedIndex = 3;
            imgSizeCombo.ToolTipText = "삽입할 그림 표시 너비 (작게 600 / 보통 1000 / 크게 1400 / 원본 · 화질은 항상 원본 PNG 유지)";
            t.Items.Add(imgSizeCombo);

            UpdateAutoSwatch();
            return t;
        }

        static ToolStripButton MakeTool(string text, string tip, EventHandler onClick)
        {
            ToolStripButton b = new ToolStripButton(text);
            b.ToolTipText = tip;
            b.DisplayStyle = ToolStripItemDisplayStyle.Text;
            b.Click += onClick;
            return b;
        }

        Bitmap Swatch(Color c)
        {
            int sz = (int)(18 * dpi);
            Bitmap bmp = new Bitmap(sz, sz);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                using (SolidBrush br = new SolidBrush(c)) g.FillRectangle(br, 1, 1, sz - 2, sz - 2);
                g.DrawRectangle(Pens.DimGray, 1, 1, sz - 3, sz - 3);
            }
            return bmp;
        }

        void UpdateAutoSwatch()
        {
            if (autoColorBtn.Image != null) autoColorBtn.Image.Dispose();
            autoColorBtn.Image = Swatch(s.AutoFore);
        }

        static Label MakeLabel(string t)
        {
            Label l = new Label();
            l.Text = t;
            l.AutoSize = true;
            l.Margin = new Padding(3, 10, 3, 3);
            return l;
        }

        static Button MakeButton(string t)
        {
            Button b = new Button();
            b.Text = t;
            b.AutoSize = true;
            b.Margin = new Padding(3, 4, 3, 3);
            return b;
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            split.SplitterDistance = (int)(300 * dpi);
            list.Columns[0].Width = (int)(180 * dpi);
            list.Columns[1].Width = (int)(95 * dpi);
            Native.SetZoom(box, EditorZoom);
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Activate();
            box.Focus();
            box.Select(box.TextLength, 0);
            UpdateToolbar();
            if (!string.IsNullOrEmpty(pendingInitImage))
            {
                string path = pendingInitImage;
                bool openBoard = pendingAutoBoard;
                pendingInitImage = null;
                pendingAutoBoard = false;
                BeginInvoke(new Action(delegate
                {
                    if (File.Exists(path))
                    {
                        InsertImageFile(path);
                        box.Select(box.TextLength, 0);
                        if (openBoard)
                        {
                            Submit(false);
                        }
                    }
                }));
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            bool handled = true;
            if (e.Control && e.KeyCode == Keys.Enter) Submit(false);
            else if (e.KeyCode == Keys.F11) Submit(true);
            else if (e.Control && e.KeyCode == Keys.N) NewNote();
            else if (e.Control && e.KeyCode == Keys.F) search.Focus();
            else if (e.Control && e.KeyCode == Keys.B) ToggleBold();
            else if (e.Control && e.KeyCode == Keys.OemCloseBrackets) StepSize(1);
            else if (e.Control && e.KeyCode == Keys.OemOpenBrackets) StepSize(-1);
            else if (e.Control && e.KeyCode == Keys.V && box.Focused && Clipboard.ContainsImage()) PasteImageFromClipboard();
            else handled = false;
            if (handled) { e.Handled = true; e.SuppressKeyPress = true; }
        }

        // ---------- 편집기 ----------

        void LoadIntoEditor(string storedRtf, string plain)
        {
            box.BackColor = s.BoardStyle.Back;
            NoteFormat.Load(box, storedRtf, plain, s);
            NoteFormat.ApplyAlignment(box, s.Center);
            if (box.IsHandleCreated) Native.SetZoom(box, EditorZoom);
            box.ClearUndo();
            UpdateToolbar();
        }

        void ChangeStyle(int style)
        {
            if (style == s.Style) return;
            string stored = NoteFormat.ToStored(box.Rtf, s.AutoFore);
            int start = box.SelectionStart, len = box.SelectionLength;
            s.Style = style;
            LoadIntoEditor(stored, "");
            box.Select(start, len);
            UpdateAutoSwatch();
        }

        void UpdateToolbar()
        {
            updatingToolbar = true;
            Font f = box.SelectionFont;
            sizeCombo.Text = f != null ? f.SizeInPoints.ToString("0.#", CultureInfo.InvariantCulture) : "";
            boldBtn.Checked = f != null && f.Bold;
            updatingToolbar = false;
        }

        // 선택 영역의 글꼴을 바꾼다. 서로 다른 글꼴이 섞여 있으면 같은 글꼴끼리 묶어서 하나씩 바꾼다.
        void ChangeSelectionFont(Func<Font, Font> change)
        {
            int start = box.SelectionStart, len = box.SelectionLength;
            try
            {
                Font whole = box.SelectionFont;
                if (whole != null || len == 0)
                {
                    box.SelectionFont = change(whole ?? s.DefaultFont);
                }
                else
                {
                    Native.SetRedraw(box, false);
                    int i = start, end = start + len;
                    while (i < end)
                    {
                        box.Select(i, 1);
                        Font f = box.SelectionFont;
                        int j = i + 1;
                        while (j < end)
                        {
                            box.Select(j, 1);
                            Font g = box.SelectionFont;
                            if (g == null || !g.Equals(f)) break;
                            j++;
                        }
                        box.Select(i, j - i);
                        box.SelectionFont = change(f);
                        i = j;
                    }
                    box.Select(start, len);
                    Native.SetRedraw(box, true);
                }
            }
            catch { Native.SetRedraw(box, true); }
            box.Focus();
            UpdateToolbar();
        }

        void ApplySize(float size)
        {
            size = Math.Max(8f, Math.Min(300f, size));
            s.FontSize = size;
            ChangeSelectionFont(f => new Font(f.FontFamily, size, f.Style));
        }

        void ApplySizeFromCombo()
        {
            float v;
            if (float.TryParse(sizeCombo.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) ApplySize(v);
        }

        void StepSize(int dir)
        {
            ChangeSelectionFont(f =>
            {
                float cur = f.SizeInPoints, next = cur;
                if (dir > 0) { foreach (float st in SizeSteps) if (st > cur + 0.1f) { next = st; break; } }
                else { for (int k = SizeSteps.Length - 1; k >= 0; k--) if (SizeSteps[k] < cur - 0.1f) { next = SizeSteps[k]; break; } }
                return new Font(f.FontFamily, next, f.Style);
            });
        }

        void ToggleBold()
        {
            Font sel = box.SelectionFont;
            bool makeBold = !(sel != null && sel.Bold);
            if (box.SelectionLength == 0) s.Bold = makeBold;
            ChangeSelectionFont(f => new Font(f.FontFamily, f.Size, makeBold ? (f.Style | FontStyle.Bold) : (f.Style & ~FontStyle.Bold)));
        }

        void SetColor(Color c)
        {
            box.SelectionColor = c;
            box.Focus();
        }

        void ClearFormat()
        {
            Font d = s.DefaultFont;
            ChangeSelectionFont(f => d);
            box.SelectionColor = s.AutoFore;
        }

        // ---------- 그림 삽입 (파일 / 클립보드 Ctrl+V / 드래그 앤 드롭) ----------

        int TargetImageMaxWidth()
        {
            if (imgSizeCombo == null) return 0;
            switch (imgSizeCombo.SelectedIndex)
            {
                case 0: return 600;
                case 1: return 1000;
                case 2: return 1400;
                default: return 0; // 원본
            }
        }

        void InsertImageFromFile()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "판서에 넣을 이미지 선택";
                ofd.Filter = "이미지 파일|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff|모든 파일|*.*";
                ofd.Multiselect = true;
                if (ofd.ShowDialog(this) != DialogResult.OK) return;
                foreach (string path in ofd.FileNames)
                    InsertImageFile(path);
            }
        }

        void InsertImageFile(string path)
        {
            try
            {
                byte[] raw = File.ReadAllBytes(path);
                using (MemoryStream ms = new MemoryStream(raw))
                using (Image img = Image.FromStream(ms))
                {
                    InsertImageObject(img);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "이미지를 불러올 수 없습니다.\n" + ex.Message, "판서", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        void PasteImageFromClipboard()
        {
            try
            {
                if (Clipboard.ContainsImage())
                {
                    using (Image img = Clipboard.GetImage())
                    {
                        if (img != null) InsertImageObject(img);
                    }
                    return;
                }
                if (Clipboard.ContainsFileDropList())
                {
                    var files = Clipboard.GetFileDropList();
                    foreach (string f in files)
                        if (IsImagePath(f)) InsertImageFile(f);
                    return;
                }
                MessageBox.Show(this, "클립보드에 복사된 이미지가 없습니다.\n(캡처 도구 Win+Shift+S 후 Ctrl+V로 바로 붙여넣을 수 있습니다)", "판서", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch { }
        }

        void InsertImageObject(Image src)
        {
            if (src == null) return;
            // 1. 픽셀 해상도는 최대 2400px까지 원본 화질 그대로 보존 (캡처·학습지 100% 무손실)
            int pixW = src.Width, pixH = src.Height;
            const int MaxStorePx = 2400;
            if (pixW > MaxStorePx)
            {
                pixH = Math.Max(1, (int)Math.Round(pixH * (double)MaxStorePx / pixW));
                pixW = MaxStorePx;
            }
            // 2. 화면 표시 크기(twips)만 콤보박스 설정에 따라 조절 (칠판에서 확대해도 원본 픽셀 유지!)
            int maxGoalW = TargetImageMaxWidth();
            int goalW = pixW, goalH = pixH;
            if (maxGoalW > 0 && goalW > maxGoalW)
            {
                goalH = Math.Max(1, (int)Math.Round(goalH * (double)maxGoalW / goalW));
                goalW = maxGoalW;
            }

            byte[] pngBytes;
            using (Bitmap bmp = new Bitmap(pixW, pixH, PixelFormat.Format32bppArgb))
            {
                bmp.SetResolution(96f, 96f);
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.Clear(s.BoardStyle.Back);
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.SmoothingMode = SmoothingMode.HighQuality;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.DrawImage(src, 0, 0, pixW, pixH);
                }
                using (MemoryStream ms = new MemoryStream())
                {
                    bmp.Save(ms, ImageFormat.Png);
                    pngBytes = ms.ToArray();
                }
            }

            // 3. RichEdit50W 무손실 \pngblip으로 직접 삽입 (클립보드 보존 + 칠판 확대 시 초고화질 유지)
            int picw = (int)Math.Round(pixW * 2540.0 / 96.0);
            int pich = (int)Math.Round(pixH * 2540.0 / 96.0);
            int picwgoal = goalW * 15;
            int pichgoal = goalH * 15;
            StringBuilder sb = new StringBuilder(pngBytes.Length * 2 + 128);
            sb.Append(@"{\rtf1\ansi\deff0{\pict\pngblip\picw");
            sb.Append(picw);
            sb.Append(@"\pich");
            sb.Append(pich);
            sb.Append(@"\picwgoal");
            sb.Append(picwgoal);
            sb.Append(@"\pichgoal");
            sb.Append(pichgoal);
            sb.Append(' ');
            const string hexChars = "0123456789abcdef";
            for (int i = 0; i < pngBytes.Length; i++)
            {
                byte b = pngBytes[i];
                sb.Append(hexChars[b >> 4]);
                sb.Append(hexChars[b & 0x0F]);
            }
            sb.Append("}}");

            box.Focus();
            box.SelectedRtf = sb.ToString();
            Native.SetZoom(box, EditorZoom);
        }

        static bool IsImagePath(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".png" || ext == ".jpg" || ext == ".jpeg" || ext == ".bmp" || ext == ".gif" || ext == ".tif" || ext == ".tiff";
        }

        void OnBoxDragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null)
                {
                    foreach (string f in files)
                        if (IsImagePath(f)) { e.Effect = DragDropEffects.Copy; return; }
                }
            }
            e.Effect = DragDropEffects.None;
        }

        void OnBoxDragDrop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return;
            string[] files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files == null) return;
            foreach (string f in files)
                if (IsImagePath(f)) InsertImageFile(f);
        }

        // ---------- 목록 ----------

        void RefreshList()
        {
            refreshing = true;
            notes = NoteStore.All();
            string q = search.Text.Trim();
            list.BeginUpdate();
            list.Items.Clear();
            foreach (Note n in notes)
            {
                if (q.Length > 0 && n.Plain.IndexOf(q, StringComparison.CurrentCultureIgnoreCase) < 0) continue;
                ListViewItem it = new ListViewItem(n.Title);
                it.SubItems.Add(FormatDate(n.Used));
                it.Tag = n;
                it.ToolTipText = n.Plain.Length > 300 ? n.Plain.Substring(0, 300) + "…" : n.Plain;
                list.Items.Add(it);
                if (n.Id == currentId) it.Selected = true;
            }
            list.EndUpdate();
            refreshing = false;
        }

        static string FormatDate(DateTime d)
        {
            if (d.Date == DateTime.Today) return "오늘 " + d.ToString("HH:mm");
            if (d.Date == DateTime.Today.AddDays(-1)) return "어제 " + d.ToString("HH:mm");
            if (d.Year == DateTime.Today.Year) return d.ToString("M/d HH:mm");
            return d.ToString("yyyy-M-d");
        }

        bool HasEditorContent
        {
            get { return box.Text.Trim().Length > 0 || box.Rtf.IndexOf("\\pict", StringComparison.Ordinal) >= 0; }
        }

        bool IsDirty { get { return (box.Text != loadedPlain || box.Rtf != loadedRtf) && HasEditorContent; } }

        void OnListSelect(object sender, ListViewItemSelectionChangedEventArgs e)
        {
            if (refreshing || !e.IsSelected) return;
            Note n = (Note)e.Item.Tag;
            if (n.Id == currentId) return;
            if (IsDirty && MessageBox.Show(this, "작성 중인 내용이 사라집니다. 선택한 판서를 불러올까요?", "판서",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
            currentId = n.Id;
            LoadIntoEditor(n.Rtf, n.Plain);
            loadedPlain = box.Text;
            loadedRtf = box.Rtf;
        }

        void NewNote()
        {
            if (IsDirty && MessageBox.Show(this, "작성 중인 내용이 사라집니다. 새로 쓸까요?", "판서",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
            currentId = null;
            LoadIntoEditor(null, "");
            loadedPlain = box.Text;
            loadedRtf = box.Rtf;
            list.SelectedItems.Clear();
            box.Focus();
        }

        void DeleteSelected()
        {
            if (list.SelectedItems.Count == 0) return;
            Note n = (Note)list.SelectedItems[0].Tag;
            if (MessageBox.Show(this, "\"" + n.Title + "\" 판서를 삭제할까요?\n(휴지통으로 이동합니다)", "판서",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
            NoteStore.Delete(n.Id);
            if (n.Id == currentId) { currentId = null; loadedPlain = ""; loadedRtf = ""; }
            RefreshList();
        }

        void Submit(bool fullscreen)
        {
            if (!HasEditorContent) { box.Focus(); return; }
            s.TopMost = topBox.Checked;
            s.Save();
            ResultRtf = NoteFormat.ToStored(box.Rtf, s.AutoFore);
            ResultNoteId = NoteStore.Save(currentId, ResultRtf);
            ResultFullscreen = fullscreen;
            DialogResult = DialogResult.OK;
        }
    }

    // 판서 글자를 보여주기만 하는 상자. 마우스는 뒤의 창으로 통과시키고 커서도 안 보이게 한다.
    class RichEdit50 : RichTextBox
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Auto)]
        static extern IntPtr LoadLibrary(string lpFileName);

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                if (LoadLibrary("msftedit.dll") != IntPtr.Zero)
                    cp.ClassName = "RICHEDIT50W";
                return cp;
            }
        }
    }

    class DisplayBox : RichEdit50
    {
        public int RequestedHeight = -1;

        public DisplayBox()
        {
            SetStyle(ControlStyles.Selectable, false);
            TabStop = false;
            ReadOnly = true;
            BorderStyle = BorderStyle.None;
            ScrollBars = RichTextBoxScrollBars.None;
            WordWrap = true;
            DetectUrls = false;
            ShortcutsEnabled = false;
            ContentsResized += delegate(object o, ContentsResizedEventArgs e) { RequestedHeight = e.NewRectangle.Height; };
        }

        // 이 너비일 때 글 전체 높이
        public int MeasureHeight(int width)
        {
            Width = Math.Max(1, width);
            RequestedHeight = -1;
            Native.SendMessage(Handle, Native.EM_REQUESTRESIZE, IntPtr.Zero, IntPtr.Zero);
            return RequestedHeight;
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == Native.WM_NCHITTEST) { m.Result = (IntPtr)Native.HTTRANSPARENT; return; }
            if (m.Msg == Native.WM_SETFOCUS) return;
            base.WndProc(ref m);
        }
    }

    class CloseButton : Control
    {
        public CloseButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.Selectable, false);
            Cursor = Cursors.Hand;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(BackColor);
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (SolidBrush b = new SolidBrush(Color.FromArgb(210, 200, 60, 60))) g.FillEllipse(b, r);
            using (Pen p = new Pen(Color.White, Math.Max(2f, Width / 11f)))
            {
                int k = Width / 3;
                g.DrawLine(p, k, k, Width - 1 - k, Height - 1 - k);
                g.DrawLine(p, Width - 1 - k, k, k, Height - 1 - k);
            }
        }
    }

    class BoardForm : Form
    {
        const int WM_NCHITTEST = 0x84, WM_NCLBUTTONDOWN = 0xA1;
        const int HTCLIENT = 1, HTCAPTION = 2, HTLEFT = 10, HTRIGHT = 11, HTTOP = 12, HTTOPLEFT = 13,
                  HTTOPRIGHT = 14, HTBOTTOM = 15, HTBOTTOMLEFT = 16, HTBOTTOMRIGHT = 17;

        [DllImport("user32.dll")] static extern bool ReleaseCapture();

        string rtf, noteId;
        Settings s;
        DisplayBox view;
        CloseButton closeBtn;
        float dpi = 1f;
        bool mouseInside, fullscreen, layingOut;
        float normalZoom = 1f, fullZoom = 1f;   // Ctrl+휠 배율 (전체 화면은 자동 맞춤 크기에 곱함)
        Rectangle normalBounds;
        Timer hideTimer;
        DateTime lastDown = DateTime.MinValue;
        Point lastDownPos;
        ContextMenuStrip menu;
        ToolStripMenuItem miTop, miCenter, miStyle, miOpacity, miFull, miAwake, miSaver;
        Timer awakeTimer;

        public BoardForm(string storedRtf, string noteId, Settings settings, bool startFullscreen)
        {
            rtf = storedRtf;
            this.noteId = noteId;
            s = settings;
            using (Graphics g = CreateGraphics()) dpi = g.DpiX / 96f;

            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = true;
            KeyPreview = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            MinimumSize = new Size((int)(160 * dpi), (int)(80 * dpi));
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            closeBtn = new CloseButton();
            closeBtn.Visible = false;
            closeBtn.Click += delegate { Close(); };
            closeBtn.MouseMove += delegate { KeepControlsVisible(); };
            view = new DisplayBox();
            Controls.Add(closeBtn);
            Controls.Add(view);
            IntPtr force = view.Handle;

            hideTimer = new Timer();
            hideTimer.Interval = 2500;
            hideTimer.Tick += delegate
            {
                hideTimer.Stop();
                if (closeBtn.ClientRectangle.Contains(closeBtn.PointToClient(Cursor.Position))) return;
                SetMouseInside(false);
            };

            // 윈도우가 화면을 끄지 않도록 주기적으로 알려 준다
            awakeTimer = new Timer();
            awakeTimer.Interval = 30000;
            awakeTimer.Tick += delegate
            {
                if (s.KeepAwake) Native.KeepDisplayOn(true);
                if (s.BlockScreenSaver) Native.PokeIdleTimer();
            };

            BuildMenu();
            ApplySettings();
            ApplyKeepAwake();
            FitToText();

            Rectangle wa = Screen.FromPoint(Cursor.Position).WorkingArea;
            Location = new Point(wa.Left + (wa.Width - Width) / 2, wa.Top + (wa.Height - Height) / 2);

            if (startFullscreen) EnterFullscreen();
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= 0x20000; // CS_DROPSHADOW
                return cp;
            }
        }

        BoardStyle Style { get { return s.BoardStyle; } }
        int Frame { get { return (int)(Style.FrameWidth * dpi * (fullscreen ? 2 : 1)); } }
        int Grip { get { return (int)(8 * dpi); } }

        int Pad
        {
            get
            {
                if (fullscreen) return (int)(Math.Min(ClientSize.Width, ClientSize.Height) * 0.06);
                return (int)(Math.Max(14f, 20f * normalZoom) * dpi);
            }
        }

        Rectangle TextRect
        {
            get
            {
                int f = Frame, p = Pad;
                return new Rectangle(f + p, f + p, Math.Max(1, ClientSize.Width - 2 * (f + p)), Math.Max(1, ClientSize.Height - 2 * (f + p)));
            }
        }

        Rectangle CloseRect
        {
            get
            {
                int sz = (int)((fullscreen ? 40 : 28) * dpi);
                int m = Frame + (int)(6 * dpi);
                return new Rectangle(ClientSize.Width - m - sz, m, sz, sz);
            }
        }

        void ApplySettings()
        {
            TopMost = fullscreen || s.TopMost;
            Opacity = s.Opacity / 100.0;
            view.BackColor = Style.Back;
            closeBtn.BackColor = Style.Back;
            NoteFormat.Load(view, rtf, "", s);
            NoteFormat.ApplyAlignment(view, s.Center);
            view.Select(0, 0);

            string first = "";
            foreach (string line in view.Text.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                if (line.Trim().Length > 0) { first = line.Trim(); break; }
            Text = "판서 - " + (first.Length > 30 ? first.Substring(0, 30) + "…" : first);

            LayoutText();
            Invalidate();
        }

        void LayoutText()
        {
            if (layingOut || view == null) return;
            layingOut = true;
            try
            {
                Rectangle tr = TextRect;
                if (fullscreen)
                {
                    Native.SetZoom(view, AutoFitZoom(tr) * fullZoom);
                    int h = Math.Min(tr.Height, Math.Max(1, view.MeasureHeight(tr.Width)));
                    view.Bounds = new Rectangle(tr.X, tr.Y + (tr.Height - h) / 2, tr.Width, h);
                }
                else
                {
                    Native.SetZoom(view, normalZoom);
                    view.Bounds = tr;
                }
                closeBtn.Bounds = CloseRect;
                closeBtn.BringToFront();
            }
            finally { layingOut = false; }
        }

        // 전체 화면에서 글 전체가 화면에 들어가는 가장 큰 배율
        float AutoFitZoom(Rectangle tr)
        {
            float lo = 1f / 60f, hi = 60f;
            for (int i = 0; i < 18; i++)
            {
                float mid = (float)Math.Sqrt(lo * hi);
                Native.SetZoom(view, mid);
                int h = view.MeasureHeight(tr.Width);
                if (h >= 0 && h <= tr.Height) lo = mid; else hi = mid;
            }
            return lo;
        }

        void FitToText()
        {
            if (fullscreen) return;
            layingOut = true;
            int w, h;
            try
            {
                Rectangle wa = Visible ? Screen.FromControl(this).WorkingArea : Screen.FromPoint(Cursor.Position).WorkingArea;
                int extra = 2 * (Pad + Frame);
                Native.SetZoom(view, normalZoom);
                int maxW = Math.Max(100, (int)(wa.Width * 0.9) - extra);
                int hMax = view.MeasureHeight(maxW);
                // 줄 수가 늘어나지 않는 가장 좁은 너비를 찾는다 (이미지가 있으면 이미지 너비 이상 보장)
                int imgMinW = (int)Math.Ceiling(NoteFormat.MaxImageWidthPx(rtf) * normalZoom * dpi);
                int lo = Math.Min(maxW, Math.Max((int)(40 * dpi), imgMinW)), hi = maxW;
                if (view.MeasureHeight(lo) <= hMax) hi = lo;
                while (hi - lo > 3)
                {
                    int mid = (lo + hi) / 2;
                    if (view.MeasureHeight(mid) <= hMax) hi = mid; else lo = mid;
                }
                w = Math.Min(wa.Width, Math.Max(MinimumSize.Width, hi + extra + (int)(6 * dpi)));
                h = Math.Min(wa.Height, Math.Max(MinimumSize.Height, hMax + extra));
                if (Visible)
                {
                    int x = Math.Max(wa.Left, Math.Min(Left, wa.Right - w));
                    int y = Math.Max(wa.Top, Math.Min(Top, wa.Bottom - h));
                    Bounds = new Rectangle(x, y, w, h);
                }
                else Size = new Size(w, h);
            }
            finally { layingOut = false; }
            LayoutText();
        }

        void ApplyKeepAwake()
        {
            Native.KeepDisplayOn(s.KeepAwake);
            if (s.BlockScreenSaver) Native.PokeIdleTimer();
            if (s.KeepAwake || s.BlockScreenSaver) awakeTimer.Start(); else awakeTimer.Stop();
        }

        void ToggleBlockScreenSaver()
        {
            if (!s.BlockScreenSaver)
            {
                if (MessageBox.Show(this,
                        "판서가 떠 있는 동안 화면 보호기가 작동하지 않습니다.\n\n" +
                        "자리를 비워도 컴퓨터가 자동으로 잠기지 않으니,\n" +
                        "교실을 오래 비울 때는 판서를 닫아 주세요.\n\n" +
                        "켤까요?",
                        "화면 보호기도 막기", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                    return;
            }
            s.BlockScreenSaver = !s.BlockScreenSaver;
            ApplyKeepAwake();
            s.Save();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            awakeTimer.Stop();
            Native.KeepDisplayOn(false);   // 판서를 닫으면 원래 절전 설정으로 되돌린다
            base.OnFormClosed(e);
        }

        void EnterFullscreen()
        {
            if (fullscreen) return;
            normalBounds = Bounds;
            Rectangle screen = Screen.FromPoint(new Point(Left + Width / 2, Top + Height / 2)).Bounds;
            fullscreen = true;
            fullZoom = 1f;
            layingOut = true;
            Bounds = screen;
            layingOut = false;
            ApplySettings();
            Activate();
        }

        void ExitFullscreen()
        {
            if (!fullscreen) return;
            fullscreen = false;
            layingOut = true;
            Bounds = normalBounds;
            layingOut = false;
            ApplySettings();
        }

        void ToggleFullscreen()
        {
            if (fullscreen) ExitFullscreen(); else EnterFullscreen();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutText();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            BoardStyle st = Style;
            g.Clear(st.Edge);
            using (SolidBrush b = new SolidBrush(st.Back))
                g.FillRectangle(b, Frame, Frame, ClientSize.Width - 2 * Frame, ClientSize.Height - 2 * Frame);

            if (mouseInside && fullscreen)
            {
                using (Font hf = new Font("맑은 고딕", 11f))
                {
                    Color hc = Color.FromArgb((st.Fore.R + st.Back.R * 2) / 3, (st.Fore.G + st.Back.G * 2) / 3, (st.Fore.B + st.Back.B * 2) / 3);
                    TextRenderer.DrawText(g, "Esc: 전체 화면 끝내기   ·   더블클릭: 수정/목록   ·   Ctrl+휠: 글자 크기   ·   오른쪽 클릭: 메뉴",
                        hf, new Point(Frame + (int)(12 * dpi), ClientSize.Height - Frame - (int)(30 * dpi)), hc);
                }
            }
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == WM_NCHITTEST && !fullscreen && m.Result.ToInt64() == HTCLIENT)
            {
                int lp = unchecked((int)m.LParam.ToInt64());
                Point p = PointToClient(new Point((short)(lp & 0xFFFF), (short)((lp >> 16) & 0xFFFF)));
                int gr = Grip;
                bool l = p.X < gr, r = p.X >= ClientSize.Width - gr;
                bool t = p.Y < gr, b = p.Y >= ClientSize.Height - gr;
                int hit = HTCLIENT;
                if (t && l) hit = HTTOPLEFT;
                else if (t && r) hit = HTTOPRIGHT;
                else if (b && l) hit = HTBOTTOMLEFT;
                else if (b && r) hit = HTBOTTOMRIGHT;
                else if (l) hit = HTLEFT;
                else if (r) hit = HTRIGHT;
                else if (t) hit = HTTOP;
                else if (b) hit = HTBOTTOM;
                m.Result = (IntPtr)hit;
            }
        }

        void SetMouseInside(bool inside)
        {
            if (mouseInside == inside) return;
            mouseInside = inside;
            closeBtn.Visible = inside;
            if (fullscreen) Invalidate();
        }

        void KeepControlsVisible()
        {
            hideTimer.Stop();
            hideTimer.Start();
            SetMouseInside(true);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;

            Size dbl = SystemInformation.DoubleClickSize;
            if ((DateTime.Now - lastDown).TotalMilliseconds <= SystemInformation.DoubleClickTime &&
                Math.Abs(e.X - lastDownPos.X) <= dbl.Width && Math.Abs(e.Y - lastDownPos.Y) <= dbl.Height)
            {
                lastDown = DateTime.MinValue;
                EditText();
                return;
            }
            lastDown = DateTime.Now;
            lastDownPos = e.Location;

            if (fullscreen) return;
            ReleaseCapture();
            Native.SendMessage(Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            KeepControlsVisible();
            Cursor = fullscreen ? Cursors.Default : Cursors.SizeAll;
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (!ClientRectangle.Contains(PointToClient(Cursor.Position))) SetMouseInside(false);
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if ((ModifierKeys & Keys.Control) != 0) ChangeZoom(e.Delta > 0 ? 1 : -1);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.Control && (e.KeyCode == Keys.Oemplus || e.KeyCode == Keys.Add)) ChangeZoom(1);
            else if (e.Control && (e.KeyCode == Keys.OemMinus || e.KeyCode == Keys.Subtract)) ChangeZoom(-1);
            else if (e.Control && e.KeyCode == Keys.N) NewBoard();
            else if (e.KeyCode == Keys.F11) ToggleFullscreen();
            else if (e.KeyCode == Keys.Escape && fullscreen) ExitFullscreen();
            else if (e.KeyCode == Keys.F2 || e.KeyCode == Keys.Enter) EditText();
        }

        void ChangeZoom(int dir)
        {
            float k = dir > 0 ? 1.1f : 1f / 1.1f;
            if (fullscreen)
            {
                fullZoom = Math.Max(0.2f, Math.Min(1.5f, fullZoom * k));
                LayoutText();
            }
            else
            {
                normalZoom = Math.Max(0.2f, Math.Min(6f, normalZoom * k));
                FitToText();
            }
        }

        void EditText()
        {
            bool wantFull;
            using (InputForm f = new InputForm(rtf, noteId, s))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                rtf = f.ResultRtf;
                noteId = f.ResultNoteId;
                wantFull = f.ResultFullscreen;
            }
            if (wantFull)
            {
                fullZoom = 1f;
                if (fullscreen) ApplySettings(); else EnterFullscreen();
            }
            else
            {
                ExitFullscreen();
                ApplySettings();
                FitToText();
            }
        }

        static void NewBoard()
        {
            try { Process.Start(Application.ExecutablePath); } catch { }
        }

        void RefreshLook()
        {
            ApplySettings();
            FitToText();
            s.Save();
        }

        void BuildMenu()
        {
            menu = new ContextMenuStrip();
            menu.Font = new Font("맑은 고딕", 10f);

            menu.Items.Add(new ToolStripMenuItem("내용 수정 · 글자 꾸미기 · 저장된 목록 (더블클릭 / F2)", null, delegate { EditText(); }));
            menu.Items.Add(new ToolStripMenuItem("새 판서 추가 (Ctrl+N)", null, delegate { NewBoard(); }));
            miFull = new ToolStripMenuItem("전체 화면 (F11)", null, delegate { ToggleFullscreen(); });
            menu.Items.Add(miFull);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(new ToolStripMenuItem("전체 글자 크게 (Ctrl + / Ctrl+휠)", null, delegate { ChangeZoom(1); }));
            menu.Items.Add(new ToolStripMenuItem("전체 글자 작게 (Ctrl -)", null, delegate { ChangeZoom(-1); }));

            miCenter = new ToolStripMenuItem("가운데 정렬", null, delegate { s.Center = !s.Center; RefreshLook(); });
            menu.Items.Add(miCenter);

            miStyle = new ToolStripMenuItem("스타일");
            for (int i = 0; i < BoardStyle.All.Length; i++)
            {
                int idx = i;
                miStyle.DropDownItems.Add(new ToolStripMenuItem(BoardStyle.All[i].Name, null, delegate { s.Style = idx; RefreshLook(); }));
            }
            menu.Items.Add(miStyle);

            menu.Items.Add(new ToolStripMenuItem("기본 글자색 바꾸기...", null, delegate
            {
                using (ColorDialog cd = new ColorDialog())
                {
                    cd.Color = s.AutoFore;
                    cd.FullOpen = true;
                    if (cd.ShowDialog(this) == DialogResult.OK) { s.ForeArgb = cd.Color.ToArgb(); RefreshLook(); }
                }
            }));
            menu.Items.Add(new ToolStripMenuItem("기본 글자색 되돌리기", null, delegate { s.ForeArgb = 0; RefreshLook(); }));

            miOpacity = new ToolStripMenuItem("투명도");
            foreach (int v in new int[] { 100, 90, 80, 70, 50 })
            {
                int val = v;
                miOpacity.DropDownItems.Add(new ToolStripMenuItem(v + "%", null, delegate { s.Opacity = val; ApplySettings(); s.Save(); }));
            }
            menu.Items.Add(miOpacity);

            menu.Items.Add(new ToolStripSeparator());
            miTop = new ToolStripMenuItem("항상 위에 표시", null, delegate { s.TopMost = !s.TopMost; ApplySettings(); s.Save(); });
            menu.Items.Add(miTop);
            miAwake = new ToolStripMenuItem("화면 안 꺼지게 하기", null, delegate { s.KeepAwake = !s.KeepAwake; ApplyKeepAwake(); s.Save(); });
            miAwake.ToolTipText = "판서가 떠 있는 동안 화면 꺼짐과 절전을 막습니다. 판서를 닫으면 원래대로 돌아갑니다.";
            menu.Items.Add(miAwake);
            miSaver = new ToolStripMenuItem("화면 보호기도 막기 (자동 잠금 안 됨)", null, delegate { ToggleBlockScreenSaver(); });
            miSaver.ToolTipText = "점심시간처럼 오래 자리를 비울 때 켜세요. 컴퓨터가 잠기지 않으니 주의하세요.";
            menu.Items.Add(miSaver);
            menu.Items.Add(new ToolStripMenuItem("글자에 맞게 크기 조정", null, delegate { FitToText(); }));
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(new ToolStripMenuItem("닫기", null, delegate { Close(); }));

            menu.Opening += delegate
            {
                miFull.Checked = fullscreen;
                miCenter.Checked = s.Center;
                miTop.Checked = s.TopMost;
                miTop.Enabled = !fullscreen;
                miAwake.Checked = s.KeepAwake;
                miSaver.Checked = s.BlockScreenSaver;
                for (int i = 0; i < miStyle.DropDownItems.Count; i++)
                    ((ToolStripMenuItem)miStyle.DropDownItems[i]).Checked = (i == s.Style);
                foreach (ToolStripMenuItem it in miOpacity.DropDownItems)
                    it.Checked = (it.Text == s.Opacity + "%");
            };
            ContextMenuStrip = menu;
        }
    }
}
