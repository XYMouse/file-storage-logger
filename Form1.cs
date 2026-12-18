using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using ClosedXML.Excel;

namespace 视频内容制作与多平台发布进度管理表
{
    public partial class Form1 : Form
    {
        private DataGridView dgv;
        private TabControl bottomTabs;

        private string projectsRoot = "VideoSheetsData";
        private string baseDir = "VideoSheetsData";
        private string orderFile = "sheet_order.txt";

        // ===== 项目选择（列表，默认显示 3 行） =====
        private ListBox lstProjects;
        private ToolTip tipProjects;
        private ToolTip tipFormat;
        private string currentProject = "默认项目";
        private bool suppressProjectChange = false;
        private string ProjectOrderFile => Path.Combine(projectsRoot, "projects_order.txt");

        private const int ProjectVisibleRows = 3;
        private const int ProjectRowHeight = 20;

        // ===== 表头颜色：按「项目（目录）+ 标签页（表名）」独立保存 =====
        private static readonly Color DefaultHeaderBackColor = Color.FromArgb(100, 133, 190);
        private Dictionary<string, Color> sheetHeaderColors = new Dictionary<string, Color>();  // 表名 -> 整条默认色
        private Dictionary<string, Color> colHeaderColors = new Dictionary<string, Color>();    // "表名|列名" -> 单列色
        private string HeaderColorFile => Path.Combine(baseDir, "header_color.txt");            // 行格式：表名|argb
        private string ColHeaderColorsFile => Path.Combine(baseDir, "header_colors.txt");       // 行格式：表名|列名|argb

        // ===== 未保存标记 =====
        private bool isDirty = false;
        private string currentSheetName = null;

        private int dragTabIndex = -1;
        private Point dragStartPoint = Point.Empty;
        private bool isDragging = false;
        private int lastValidTabIndex = 0;
        private bool isLoadingSheet = false;
        private bool suppressTabLoad = false;

        // ===== 列拖动状态 =====
        private int colDragIndex = -1;
        private Point colDragStart = Point.Empty;
        private bool isColDragging = false;

        // ===== 日期弹窗 =====
        private Form datePopup = null;

        // ===== 右键菜单作用的列 / 行 =====
        private int headerMenuCol = -1;
        private int contextRowIndex = -1;

        // ===== 合并单元格（任意矩形） =====
        private class MergeCell
        {
            public int RowStart;
            public int RowEnd;
            public List<string> ColNames;
        }
        private List<MergeCell> mergeCells = new List<MergeCell>();

        // ===== 单元格格式（字体/字号/粗斜下划线/底色/字色） =====
        private class CellFmt
        {
            public string FontName;
            public float? FontSize;
            public bool Bold, Italic, Underline;
            public Color? Back;
            public Color? Fore;
        }
        private Dictionary<string, CellFmt> cellFmts = new Dictionary<string, CellFmt>();

        // ===== 复制整列时附带列名 / 表头颜色 / 列宽 / 行高 / 单元格格式 =====
        private class ColClipSnap
        {
            public string Header;
            public Color? HeaderColor;
            public int Width;
            public List<int> RowHeights = new List<int>();
            public Dictionary<int, CellFmt> Fmts = new Dictionary<int, CellFmt>();
        }
        private ColClipSnap colClip = null;

        // ===== 格式刷（复制列宽 / 行高 / 单元格格式） =====
        private class FmtSnap
        {
            public int Row;
            public string ColName;
            public int DisplayPos;
            public CellFmt Fmt;
        }
        private class SheetLayoutSnap
        {
            public List<int> ColWidths = new List<int>();
            public List<string> Headers = new List<string>();
            public List<int> RowHeights = new List<int>();
            public List<FmtSnap> Fmts = new List<FmtSnap>();
        }
        private SheetLayoutSnap layoutBrush = null;
        private bool formatBrushActive = false;
        private bool skipNextCellClick = false;

        // ===== 格式工具栏控件 =====
        private ComboBox cboFontName;
        private ComboBox cboFontSize;
        private Button btnBold;
        private Button btnItalic;
        private Button btnUnderline;
        private bool syncingFormatBar = false;

        // ===== 字体收藏 =====
        private const string ItemAddFont = "＋ 添加字体…";
        private string UserFontsFile => Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "user_fonts.txt");

        // ===== 撤销 / 重做（最多 30 步） =====
        private const int MaxUndoSteps = 30;
        private class ColSnap { public string Name, Header; public bool IsCheck; public int Width; }
        private class SheetSnapshot
        {
            public List<ColSnap> Cols = new List<ColSnap>();
            public List<object[]> Rows = new List<object[]>();
            public List<MergeCell> Merges = new List<MergeCell>();
            public Dictionary<string, CellFmt> Fmts = new Dictionary<string, CellFmt>();
        }
        private List<SheetSnapshot> undoStack = new List<SheetSnapshot>();
        private List<SheetSnapshot> redoStack = new List<SheetSnapshot>();

        public Form1()
        {
            InitUI();
        }

        // ===== 命令键处理（不会发出系统提示音） =====
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.S))
            {
                SaveCurrentSheetQuietly();
                return true;
            }
            if (keyData == (Keys.Control | Keys.Z))
            {
                Undo();
                return true;
            }
            if (keyData == (Keys.Control | Keys.Y))
            {
                Redo();
                return true;
            }
            if (keyData == Keys.Escape && formatBrushActive)
            {
                formatBrushActive = false;
                layoutBrush = null;
                dgv.Cursor = Cursors.Default;
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        // ===== 美化 =====
        private Button MakeButton(string text, int width, bool primary = false)
        {
            var b = new Button
            {
                Text = text,
                Width = width,
                Height = 34,
                FlatStyle = FlatStyle.Flat,
                UseVisualStyleBackColor = false,
                BackColor = primary ? Color.FromArgb(74, 128, 245) : Color.White,
                ForeColor = primary ? Color.White : Color.FromArgb(60, 70, 90),
                Font = new Font("微软雅黑", 9F),
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 14, 8, 0),
                TabStop = false
            };
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.BorderColor = primary ? Color.FromArgb(74, 128, 245) : Color.FromArgb(214, 221, 232);
            b.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(96, 145, 250) : Color.FromArgb(240, 246, 255);
            b.FlatAppearance.MouseDownBackColor = primary ? Color.FromArgb(56, 112, 232) : Color.FromArgb(226, 237, 255);
            return b;
        }

        private Button MakeFmtButton(string text, int width, Font font)
        {
            var b = new Button
            {
                Text = text,
                Width = width,
                Height = 30,
                FlatStyle = FlatStyle.Flat,
                UseVisualStyleBackColor = false,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(60, 70, 90),
                Font = font,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 1, 4, 0),
                TabStop = false
            };
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.BorderColor = Color.FromArgb(214, 221, 232);
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(240, 246, 255);
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(226, 237, 255);
            return b;
        }

        private Button MakeProjBtn(string text)
        {
            var b = new Button
            {
                Text = text,
                Width = 24,
                Height = 22,
                FlatStyle = FlatStyle.Flat,
                UseVisualStyleBackColor = false,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(60, 70, 90),
                Font = new Font("Segoe UI Symbol", 10.5F),
                Cursor = Cursors.Hand,
                TabStop = false,
                Margin = new Padding(0),
                Padding = new Padding(0)
            };
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.BorderColor = Color.FromArgb(214, 221, 232);
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(240, 246, 255);
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(226, 237, 255);
            return b;
        }

        private Panel WrapCentered(Control c, int height = 30)
        {
            int w = c.Width;

            if (c is Label)
            {
                w = TextRenderer.MeasureText(c.Text, c.Font).Width + 4;
                c.AutoSize = false;
                c.Width = w;
                c.Height = 20;
            }

            Panel p = new Panel
            {
                Width = w,
                Height = height,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 1, 6, 0)
            };

            int h = c is ComboBox ? ((ComboBox)c).PreferredHeight : c.Height;
            c.Location = new Point(0, Math.Max(0, (height - h) / 2));
            p.Controls.Add(c);
            return p;
        }

        private Label MakeSep()
        {
            return new Label
            {
                Width = 1,
                Height = 22,
                BackColor = Color.FromArgb(228, 233, 242),
                Margin = new Padding(6, 20, 14, 0)
            };
        }

        private Label MakeFmtSep()
        {
            return new Label
            {
                Width = 1,
                Height = 24,
                BackColor = Color.FromArgb(214, 221, 232),
                Margin = new Padding(10, 4, 10, 0)
            };
        }

        private void StyleDangerButton(Button b)
        {
            b.BackColor = Color.FromArgb(220, 60, 60);
            b.ForeColor = Color.White;
            b.FlatAppearance.BorderColor = Color.FromArgb(220, 60, 60);
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(236, 92, 92);
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(190, 45, 45);
        }

        // ===== 表头颜色（按项目 + 标签页独立） =====
        private void LoadHeaderColors()
        {
            sheetHeaderColors.Clear();
            colHeaderColors.Clear();
            try
            {
                if (File.Exists(HeaderColorFile))
                {
                    foreach (var line in File.ReadAllLines(HeaderColorFile, Encoding.UTF8))
                    {
                        var p = line.Split('|');
                        if (p.Length != 2) continue;
                        int argb;
                        if (int.TryParse(p[1], out argb))
                            sheetHeaderColors[p[0]] = Color.FromArgb(argb);
                    }
                }
                if (File.Exists(ColHeaderColorsFile))
                {
                    foreach (var line in File.ReadAllLines(ColHeaderColorsFile, Encoding.UTF8))
                    {
                        var p = line.Split('|');
                        if (p.Length != 3) continue;
                        int argb;
                        if (int.TryParse(p[2], out argb))
                            colHeaderColors[p[0] + "|" + p[1]] = Color.FromArgb(argb);
                    }
                }
            }
            catch { }
        }

        private void SaveHeaderColors()
        {
            try
            {
                if (!Directory.Exists(baseDir)) Directory.CreateDirectory(baseDir);
                File.WriteAllLines(HeaderColorFile,
                    sheetHeaderColors.Select(kv => kv.Key + "|" + kv.Value.ToArgb().ToString()), Encoding.UTF8);
                File.WriteAllLines(ColHeaderColorsFile,
                    colHeaderColors.Select(kv => kv.Key + "|" + kv.Value.ToArgb().ToString()), Encoding.UTF8);
            }
            catch { }
        }

        // 当前标签页的「整条默认色」
        private Color CurrentSheetHeaderColor
        {
            get
            {
                Color c;
                if (!string.IsNullOrEmpty(currentSheetName) && sheetHeaderColors.TryGetValue(currentSheetName, out c))
                    return c;
                return DefaultHeaderBackColor;
            }
        }

        // 当前标签页某一列的颜色（没单独设就取本页整条默认色）
        private Color GetHeaderColor(int colIndex)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return CurrentSheetHeaderColor;
            string cn = dgv.Columns[colIndex].Name;
            Color c;
            if (!string.IsNullOrEmpty(currentSheetName) &&
                colHeaderColors.TryGetValue(currentSheetName + "|" + cn, out c)) return c;
            return CurrentSheetHeaderColor;
        }

        private Color HeaderForeColorFor(Color bg)
        {
            int lum = (int)(0.299 * bg.R + 0.587 * bg.G + 0.114 * bg.B);
            return lum >= 150 ? Color.FromArgb(40, 45, 55) : Color.White;
        }

        private void ApplyHeaderColor()
        {
            Color c = CurrentSheetHeaderColor;
            dgv.ColumnHeadersDefaultCellStyle.BackColor = c;
            dgv.ColumnHeadersDefaultCellStyle.SelectionBackColor = c;
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = HeaderForeColorFor(c);
            dgv.ColumnHeadersDefaultCellStyle.SelectionForeColor = HeaderForeColorFor(c);
            dgv.Invalidate();
        }

        // 更换「整条表头背景色」（只对当前标签页）
        private void PickHeaderBackColor()
        {
            if (string.IsNullOrEmpty(currentSheetName)) return;
            using (var cd = new ColorDialog { FullOpen = true })
            {
                cd.Color = CurrentSheetHeaderColor;
                if (cd.ShowDialog() != DialogResult.OK) return;

                sheetHeaderColors[currentSheetName] = cd.Color;
                SaveHeaderColors();
                ApplyHeaderColor();
            }
        }

        // 更换「此列表头颜色」（只对当前标签页的当前列）
        private void PickColumnHeaderColor()
        {
            if (headerMenuCol < 0 || headerMenuCol >= dgv.Columns.Count) return;
            if (string.IsNullOrEmpty(currentSheetName)) return;
            string cn = dgv.Columns[headerMenuCol].Name;

            using (var cd = new ColorDialog { FullOpen = true })
            {
                cd.Color = GetHeaderColor(headerMenuCol);
                if (cd.ShowDialog() != DialogResult.OK) return;

                colHeaderColors[currentSheetName + "|" + cn] = cd.Color;
                SaveHeaderColors();
                dgv.Invalidate();
            }
        }

        // 恢复「此列表头默认颜色」= 最初的颜色
        private void ResetColumnHeaderColor()
        {
            if (headerMenuCol < 0 || headerMenuCol >= dgv.Columns.Count) return;
            if (string.IsNullOrEmpty(currentSheetName)) return;
            string cn = dgv.Columns[headerMenuCol].Name;

            colHeaderColors[currentSheetName + "|" + cn] = DefaultHeaderBackColor;
            SaveHeaderColors();
            dgv.Invalidate();
        }

        // 恢复「此行默认颜色」= 整条表头回到最初颜色，并清掉本页所有单列颜色
        private void ResetRowHeaderColor()
        {
            if (string.IsNullOrEmpty(currentSheetName)) return;

            sheetHeaderColors.Remove(currentSheetName);
            foreach (var k in colHeaderColors.Keys
                             .Where(k => k.StartsWith(currentSheetName + "|")).ToList())
                colHeaderColors.Remove(k);

            SaveHeaderColors();
            ApplyHeaderColor();
        }

        private void InitUI()
        {
            this.Text = Path.GetFileNameWithoutExtension(Application.ExecutablePath);

            this.Size = new Size(1400, 880);
            this.MinimumSize = new Size(1000, 600);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Font = new Font("微软雅黑", 9F);
            this.BackColor = Color.FromArgb(243, 246, 251);

            // ===== 第一行工具栏 =====
            const int projectListH = ProjectVisibleRows * ProjectRowHeight + 4;   // 3 行可见
            const int projectPanelH = projectListH + 26;                          // 列表 + 小按钮
            int topPanelH = projectPanelH + 12;

            FlowLayoutPanel topPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = topPanelH,
                Padding = new Padding(12, 6, 12, 6),
                BackColor = Color.White,
                WrapContents = false
            };
            topPanel.Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(228, 233, 242)))
                    e.Graphics.DrawLine(p, 0, topPanel.Height - 1, topPanel.Width, topPanel.Height - 1);
            };

            Button btnAddRow = MakeButton("新增行", 80);
            Button btnAddCol = MakeButton("+ 新增平台/列", 112);
            Button btnDelRow = MakeButton("删除选中行", 96);
            Label sep1 = MakeSep();
            Button btnReset = MakeButton("重置当前表", 96);
            Button btnDelSheet = MakeButton("删除当前表", 96);
            Label sep2 = MakeSep();
            Button btnRenameSheet = MakeButton("重命名当前表", 106);
            Button btnRenameCol = MakeButton("修改列名", 86);
            Button btnSave = MakeButton("保存数据", 86, true);
            Button btnExport = MakeButton("导出Excel", 86);
            Button btnImport = MakeButton("导入Excel", 86);
            Label sep3 = MakeSep();

            StyleDangerButton(btnReset);
            StyleDangerButton(btnDelSheet);

            Label lblProject = new Label
            {
                Text = "项目：",
                AutoSize = true,
                ForeColor = Color.FromArgb(60, 70, 90),
                Font = new Font("微软雅黑", 9F),
                Margin = new Padding(6, 8, 2, 0)
            };

            // 项目列表：默认始终显示 3 行
            lstProjects = new ListBox
            {
                Width = 190,
                Height = projectListH,
                Font = new Font("微软雅黑", 9F),
                BorderStyle = BorderStyle.FixedSingle,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = ProjectRowHeight,
                IntegralHeight = false,
                Margin = new Padding(0)
            };
            lstProjects.DrawItem += (s, e) =>
            {
                if (e.Index < 0) return;
                bool sel = (e.State & DrawItemState.Selected) == DrawItemState.Selected;

                using (SolidBrush b = new SolidBrush(sel ? SystemColors.Highlight : lstProjects.BackColor))
                    e.Graphics.FillRectangle(b, e.Bounds);

                string txt = lstProjects.Items[e.Index].ToString();
                Color fc = sel ? SystemColors.HighlightText : lstProjects.ForeColor;
                TextRenderer.DrawText(e.Graphics, txt, lstProjects.Font, e.Bounds, fc,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
            };
            lstProjects.SelectedIndexChanged += (s, e) => ProjectCombo_SelectedIndexChanged();

            // 项目区：上面列表框（3 行），下面一排小按钮（⇤ ↑ ↓ ⇥  ＋ ✎ ✖）
            Panel pnlProject = new Panel
            {
                Width = 190,
                Height = projectPanelH,
                Margin = new Padding(0, 0, 8, 0),
                BackColor = Color.Transparent
            };

            lstProjects.Location = new Point(0, 0);
            pnlProject.Controls.Add(lstProjects);

            Button btnProjFirst = MakeProjBtn("⇤");
            Button btnProjUp = MakeProjBtn("↑");
            Button btnProjDown = MakeProjBtn("↓");
            Button btnProjLast = MakeProjBtn("⇥");
            Button btnProjNew = MakeProjBtn("＋");
            Button btnProjRename = MakeProjBtn("✎");
            Button btnProjDelete = MakeProjBtn("✖");

            btnProjFirst.Location = new Point(0, projectListH + 4);
            btnProjUp.Location = new Point(26, projectListH + 4);
            btnProjDown.Location = new Point(52, projectListH + 4);
            btnProjLast.Location = new Point(78, projectListH + 4);

            // 项目操作 3 个按钮，和前面 4 个箭头隔开 10px
            btnProjNew.Location = new Point(112, projectListH + 4);
            btnProjRename.Location = new Point(138, projectListH + 4);
            btnProjDelete.Location = new Point(164, projectListH + 4);

            btnProjFirst.Click += (s, e) => MoveProjectTo(true);
            btnProjUp.Click += (s, e) => MoveProject(-1);
            btnProjDown.Click += (s, e) => MoveProject(1);
            btnProjLast.Click += (s, e) => MoveProjectTo(false);
            btnProjNew.Click += (s, e) => CreateNewProject();
            btnProjRename.Click += (s, e) => RenameProject();
            btnProjDelete.Click += (s, e) => DeleteProject();

            tipProjects = new ToolTip();
            tipProjects.SetToolTip(btnProjFirst, "移到最前");
            tipProjects.SetToolTip(btnProjUp, "上移当前项目");
            tipProjects.SetToolTip(btnProjDown, "下移当前项目");
            tipProjects.SetToolTip(btnProjLast, "移到最后");
            tipProjects.SetToolTip(btnProjNew, "新建项目…");
            tipProjects.SetToolTip(btnProjRename, "重命名当前项目…");
            tipProjects.SetToolTip(btnProjDelete, "删除当前项目…");

            pnlProject.Controls.AddRange(new Control[] {
                btnProjFirst, btnProjUp, btnProjDown, btnProjLast,
                btnProjNew, btnProjRename, btnProjDelete
            });

            btnAddRow.Click += (s, e) => AddNewRowsWithPrompt();
            btnAddCol.Click += (s, e) => AddNewColumnsWithPrompt();
            btnDelRow.Click += (s, e) => DeleteSelectedRows();
            btnReset.Click += (s, e) => ResetCurrentTemplate();
            btnDelSheet.Click += (s, e) => DeleteCurrentSheet();
            btnRenameSheet.Click += (s, e) => RenameCurrentSheet();
            btnRenameCol.Click += (s, e) => RenameColumn();
            btnSave.Click += (s, e) => SaveCurrentSheet();
            btnExport.Click += (s, e) => ExportExcel();
            btnImport.Click += (s, e) => ImportExcel();

            topPanel.Controls.AddRange(new Control[] {
                btnAddRow, btnAddCol, btnDelRow, sep1,
                btnRenameSheet, btnRenameCol, btnSave, btnExport, btnImport,
                sep2,
                btnReset, btnDelSheet,
                sep3, lblProject, pnlProject
            });

            // ===== 第二行：格式工具栏（右侧带小太阳按钮） =====
            Panel fmtArea = new Panel
            {
                Dock = DockStyle.Top,
                Height = 44,
                BackColor = Color.FromArgb(250, 251, 254)
            };
            fmtArea.Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(228, 233, 242)))
                    e.Graphics.DrawLine(p, 0, fmtArea.Height - 1, fmtArea.Width, fmtArea.Height - 1);
            };

            FlowLayoutPanel fmtPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 6, 12, 6),
                BackColor = Color.Transparent,
                WrapContents = false
            };

            cboFontName = new ComboBox
            {
                Width = 140,
                DropDownStyle = ComboBoxStyle.DropDown,
                Font = new Font("微软雅黑", 9F),
                Margin = new Padding(0)
            };
            cboFontName.DropDownWidth = 220;
            cboFontName.MaxDropDownItems = 20;
            cboFontName.AutoCompleteMode = AutoCompleteMode.Suggest;
            cboFontName.AutoCompleteSource = AutoCompleteSource.ListItems;
            LoadSystemFontsToCombo();
            cboFontName.Text = "微软雅黑";

            cboFontName.SelectedIndexChanged += (s, e) =>
            {
                if (syncingFormatBar) return;
                if (cboFontName.SelectedIndex < 0) return;

                string item = cboFontName.SelectedItem as string;
                if (item == ItemAddFont) { AddUserFontFromPrompt(); return; }

                ApplyFontNameValue(item);
            };
            cboFontName.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    if (cboFontName.Text == ItemAddFont) AddUserFontFromPrompt();
                    else ApplyFontNameFromBar();
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                }
            };

            cboFontSize = new ComboBox
            {
                Width = 60,
                DropDownStyle = ComboBoxStyle.DropDown,
                Font = new Font("微软雅黑", 9F),
                Margin = new Padding(0)
            };
            cboFontSize.Items.AddRange(new object[] {
                "8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36"
            });
            cboFontSize.Text = "9";
            cboFontSize.SelectedIndexChanged += (s, e) =>
            {
                if (syncingFormatBar) return;
                if (cboFontSize.SelectedIndex < 0) return;

                float sz;
                if (cboFontSize.SelectedItem != null
                    && float.TryParse(cboFontSize.SelectedItem.ToString(), out sz) && sz > 0)
                    ApplyToSelection(f => f.FontSize = sz);
            };
            cboFontSize.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    ApplyFontSizeFromBar();
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                }
            };

            btnBold = MakeFmtButton("B", 34, new Font("微软雅黑", 10F, FontStyle.Bold));
            btnItalic = MakeFmtButton("I", 34, new Font("宋体", 10F, FontStyle.Italic));
            btnUnderline = MakeFmtButton("U", 34, new Font("微软雅黑", 10F, FontStyle.Underline));

            Button btnBackColor = MakeFmtButton("背景色", 66, new Font("微软雅黑", 9F));
            Button btnForeColor = MakeFmtButton("字体颜色", 80, new Font("微软雅黑", 9F));
            Button btnEraseFmt = MakeFmtButton("橡皮擦", 66, new Font("微软雅黑", 9F));

            btnBold.Click += (s, e) => ToggleBold();
            btnItalic.Click += (s, e) => ToggleItalic();
            btnUnderline.Click += (s, e) => ToggleUnderline();
            btnBackColor.Click += (s, e) => PickBackColor();
            btnForeColor.Click += (s, e) => PickForeColor();
            btnEraseFmt.Click += (s, e) => EraseSelectionFormat();

            Label lblFontName = new Label
            {
                Text = "字体",
                AutoSize = true,
                ForeColor = Color.FromArgb(90, 100, 120),
                Font = new Font("微软雅黑", 9F),
                Margin = new Padding(0)
            };
            Label lblFontSize = new Label
            {
                Text = "字号",
                AutoSize = true,
                ForeColor = Color.FromArgb(90, 100, 120),
                Font = new Font("微软雅黑", 9F),
                Margin = new Padding(0)
            };

            btnBold.Margin = new Padding(0, 1, 4, 0);
            btnItalic.Margin = new Padding(0, 1, 4, 0);
            btnUnderline.Margin = new Padding(0, 1, 4, 0);
            btnBackColor.Margin = new Padding(0, 1, 6, 0);
            btnForeColor.Margin = new Padding(0, 1, 6, 0);
            btnEraseFmt.Margin = new Padding(0, 1, 0, 0);

            fmtPanel.Controls.AddRange(new Control[] {
                WrapCentered(lblFontName),
                WrapCentered(cboFontName),
                WrapCentered(lblFontSize),
                WrapCentered(cboFontSize),
                MakeFmtSep(),
                btnBold, btnItalic, btnUnderline,
                btnBackColor, btnForeColor, btnEraseFmt,
                MakeFmtSep()
            });

            // 格式栏最右端的小太阳按钮：生成发布日期列
            Button btnSun = new Button
            {
                Text = "☀",
                Width = 26,
                Height = 26,
                FlatStyle = FlatStyle.Flat,
                UseVisualStyleBackColor = false,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(225, 160, 30),
                Font = new Font("Segoe UI Symbol", 12F),
                Cursor = Cursors.Hand,
                TabStop = false,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnSun.FlatAppearance.BorderSize = 1;
            btnSun.FlatAppearance.BorderColor = Color.FromArgb(214, 221, 232);
            btnSun.FlatAppearance.MouseOverBackColor = Color.FromArgb(240, 246, 255);
            btnSun.FlatAppearance.MouseDownBackColor = Color.FromArgb(226, 237, 255);
            btnSun.Click += (s, e) => AddPublishDateColumn();

            tipFormat = new ToolTip();
            tipFormat.SetToolTip(btnSun, "生成发布日期列（在所有列最后追加）");

            fmtArea.Controls.Add(fmtPanel);
            fmtArea.Controls.Add(btnSun);
            btnSun.BringToFront();

            btnSun.Location = new Point(fmtArea.Width - btnSun.Width - 8, (fmtArea.Height - btnSun.Height) / 2);
            fmtArea.Resize += (s, e) =>
                btnSun.Location = new Point(fmtArea.Width - btnSun.Width - 8, (fmtArea.Height - btnSun.Height) / 2);

            Panel toolArea = new Panel
            {
                Dock = DockStyle.Top,
                Height = topPanelH + 44,
                BackColor = Color.White
            };
            toolArea.Controls.Add(fmtArea);
            toolArea.Controls.Add(topPanel);
            this.Controls.Add(toolArea);

            // ===== 表格 =====
            dgv = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToResizeRows = true,
                AllowUserToOrderColumns = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                MultiSelect = true,
                ColumnHeadersVisible = true,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = 44,
                EnableHeadersVisualStyles = false,
                GridColor = Color.FromArgb(233, 237, 245),
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                BorderStyle = BorderStyle.None,
                RowTemplate = { Height = 36 },
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2,
                ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText
            };

            dgv.ColumnHeadersDefaultCellStyle.BackColor = CurrentSheetHeaderColor;
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = HeaderForeColorFor(CurrentSheetHeaderColor);
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("微软雅黑", 9.5F, FontStyle.Bold);
            dgv.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgv.ColumnHeadersDefaultCellStyle.SelectionBackColor = CurrentSheetHeaderColor;
            dgv.ColumnHeadersDefaultCellStyle.SelectionForeColor = HeaderForeColorFor(CurrentSheetHeaderColor);
            dgv.ColumnHeadersDefaultCellStyle.Padding = new Padding(6, 0, 6, 0);

            dgv.DefaultCellStyle.BackColor = Color.White;
            dgv.DefaultCellStyle.ForeColor = Color.FromArgb(50, 55, 65);
            dgv.DefaultCellStyle.Font = new Font("微软雅黑", 9F);
            dgv.DefaultCellStyle.SelectionBackColor = Color.FromArgb(220, 234, 255);
            dgv.DefaultCellStyle.SelectionForeColor = Color.FromArgb(20, 40, 80);
            dgv.DefaultCellStyle.Padding = new Padding(6, 0, 6, 0);
            dgv.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(249, 251, 255);

            dgv.CellClick += Dgv_CellClick;
            dgv.CellPainting += Dgv_CellPainting;
            dgv.MouseDown += Dgv_MouseDown;
            dgv.MouseMove += Dgv_MouseMove;
            dgv.MouseUp += Dgv_MouseUp;
            dgv.SelectionChanged += (s, e) => UpdateFormatBarFromSelection();

            dgv.CellBeginEdit += (s, e) => PushUndo();

            dgv.KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.V)
                {
                    PasteFromClipboard();
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                }
            };

            // ===== 未保存标记 =====
            dgv.CellValueChanged += (s, e) => MarkDirty();
            dgv.RowsAdded += (s, e) => MarkDirty();
            dgv.RowsRemoved += (s, e) => MarkDirty();

            // ===== 关闭窗口时询问是否保存 =====
            this.FormClosing += (s, e) =>
            {
                if (!isDirty) return;

                var r = MessageBox.Show("当前表格有未保存的修改，关闭前是否保存？", "关闭确认",
                    MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);

                if (r == DialogResult.Cancel) { e.Cancel = true; return; }
                if (r == DialogResult.Yes)
                {
                    if (!SaveCurrentSheetSilently()) e.Cancel = true;
                }
            };

            // ===== 底部标签 =====
            bottomTabs = new TabControl
            {
                Dock = DockStyle.Bottom,
                Height = 40,
                Font = new Font("微软雅黑", 9.5F),
                Padding = new Point(18, 5),
                DrawMode = TabDrawMode.OwnerDrawFixed
            };
            bottomTabs.DrawItem += BottomTabControl_DrawItem;
            bottomTabs.MouseDown += BottomTabControl_MouseDown;
            bottomTabs.MouseMove += BottomTabControl_MouseMove;
            bottomTabs.MouseUp += BottomTabControl_MouseUp;

            bottomTabs.SelectedIndexChanged += (s, e) =>
            {
                if (suppressTabLoad) return;

                if (bottomTabs.SelectedTab != null && bottomTabs.SelectedTab.Tag?.ToString() == "__ADD__")
                {
                    int oldIdx = lastValidTabIndex;
                    if (oldIdx >= 0 && oldIdx < bottomTabs.TabPages.Count && bottomTabs.TabPages[oldIdx].Tag?.ToString() != "__ADD__")
                    {
                        bottomTabs.SelectedIndex = oldIdx;
                        AddNewSheet();
                    }
                }
                else if (bottomTabs.SelectedTab != null)
                {
                    AutoSaveCurrentSheet();
                    lastValidTabIndex = bottomTabs.SelectedIndex;
                    LoadSheetIntoGrid(bottomTabs.SelectedTab.Text);
                    SaveSheetOrder();
                }
            };

            // ===== 底部标签右键菜单 =====
            ContextMenuStrip tabMenu = new ContextMenuStrip();
            ToolStripMenuItem miAdd = new ToolStripMenuItem("添加");
            ToolStripMenuItem miDuplicate = new ToolStripMenuItem("复制副本");
            ToolStripMenuItem miDel = new ToolStripMenuItem("删除");
            ToolStripMenuItem miRename = new ToolStripMenuItem("重命名");

            miAdd.Click += (s, e) => AddNewSheet();
            miDuplicate.Click += (s, e) => DuplicateCurrentSheet();
            miDel.Click += (s, e) => DeleteCurrentSheet();
            miRename.Click += (s, e) => RenameCurrentSheet();

            tabMenu.Items.Add(miAdd);
            tabMenu.Items.Add(miDuplicate);
            tabMenu.Items.Add(miDel);
            tabMenu.Items.Add(miRename);

            bottomTabs.MouseUp += (s, e) =>
            {
                if (e.Button != MouseButtons.Right) return;

                int idx = -1;
                for (int i = 0; i < bottomTabs.TabPages.Count; i++)
                {
                    if (bottomTabs.GetTabRect(i).Contains(e.Location)) { idx = i; break; }
                }
                if (idx < 0) return;

                TabPage page = bottomTabs.TabPages[idx];
                bool isAddTab = page.Tag?.ToString() == "__ADD__";

                if (!isAddTab && bottomTabs.SelectedTab != page)
                    bottomTabs.SelectedTab = page;

                miAdd.Visible = true;
                miDuplicate.Visible = !isAddTab;
                miDuplicate.Enabled = !isAddTab;
                miDel.Visible = !isAddTab;
                miRename.Visible = !isAddTab;
                miDel.Enabled = !isAddTab && bottomTabs.TabPages.Count > 2;
                miRename.Enabled = !isAddTab;

                tabMenu.Show(bottomTabs, e.Location);
            };

            // ===== 单元格右键菜单 =====
            ContextMenuStrip cellMenu = new ContextMenuStrip();
            ToolStripMenuItem miInsertRowAbove = new ToolStripMenuItem("在上方插入一行");
            ToolStripMenuItem miInsertRowBelow = new ToolStripMenuItem("在下方插入一行");
            ToolStripSeparator sepRow = new ToolStripSeparator();

            ToolStripMenuItem miUndo = new ToolStripMenuItem("撤销(&U)");
            miUndo.ShortcutKeyDisplayString = "Ctrl+Z";
            ToolStripMenuItem miRedo = new ToolStripMenuItem("重做(&R)");
            miRedo.ShortcutKeyDisplayString = "Ctrl+Y";
            ToolStripSeparator sepUndo = new ToolStripSeparator();

            ToolStripMenuItem miCheckAll = new ToolStripMenuItem("全部打钩（所有勾选列）");
            ToolStripMenuItem miUncheckAll = new ToolStripMenuItem("全部取消（所有勾选列）");
            ToolStripSeparator sepCell = new ToolStripSeparator();
            ToolStripMenuItem miCopyCells = new ToolStripMenuItem("复制");
            ToolStripMenuItem miPasteCells = new ToolStripMenuItem("粘贴");
            ToolStripMenuItem miLayoutBrush = new ToolStripMenuItem("格式刷（复制列宽/行高/格式）");
            ToolStripSeparator sepCopy = new ToolStripSeparator();
            ToolStripMenuItem miMergeCells = new ToolStripMenuItem("合并单元格");
            ToolStripMenuItem miSplitCells = new ToolStripMenuItem("拆分单元格");
            ToolStripSeparator sepMerge = new ToolStripSeparator();
            ToolStripMenuItem miDelRows = new ToolStripMenuItem("删除选中行");
            ToolStripMenuItem miClearCells = new ToolStripMenuItem("清除内容");

            miInsertRowAbove.Click += (s, e) => InsertRowAt(contextRowIndex, true);
            miInsertRowBelow.Click += (s, e) => InsertRowAt(contextRowIndex, false);

            miUndo.Click += (s, e) => Undo();
            miRedo.Click += (s, e) => Redo();
            miCheckAll.Click += (s, e) => SetCheckForSelection(true, true);
            miUncheckAll.Click += (s, e) => SetCheckForSelection(false, true);
            miCopyCells.Click += (s, e) => CopySelectedCells();
            miPasteCells.Click += (s, e) => PasteFromClipboard();
            miLayoutBrush.Click += (s, e) => StartLayoutBrush();
            miMergeCells.Click += (s, e) => MergeSelectedCells();
            miSplitCells.Click += (s, e) => SplitSelectedCells();
            miDelRows.Click += (s, e) => DeleteSelectedRows();
            miClearCells.Click += (s, e) => ClearSelectedCells();

            cellMenu.Items.Add(miInsertRowAbove);
            cellMenu.Items.Add(miInsertRowBelow);
            cellMenu.Items.Add(sepRow);
            cellMenu.Items.Add(miUndo);
            cellMenu.Items.Add(miRedo);
            cellMenu.Items.Add(sepUndo);
            cellMenu.Items.Add(miCheckAll);
            cellMenu.Items.Add(miUncheckAll);
            cellMenu.Items.Add(sepCell);
            cellMenu.Items.Add(miCopyCells);
            cellMenu.Items.Add(miPasteCells);
            cellMenu.Items.Add(miLayoutBrush);
            cellMenu.Items.Add(sepCopy);
            cellMenu.Items.Add(miMergeCells);
            cellMenu.Items.Add(miSplitCells);
            cellMenu.Items.Add(sepMerge);
            cellMenu.Items.Add(miDelRows);
            cellMenu.Items.Add(miClearCells);

            dgv.CellMouseDown += (s, e) =>
            {
                if (e.Button != MouseButtons.Right || e.RowIndex < 0 || e.ColumnIndex < 0) return;

                contextRowIndex = e.RowIndex;

                bool isCheckCol = dgv.Columns[e.ColumnIndex] is DataGridViewCheckBoxColumn;

                MergeCell rcMerge = FindMerge(e.ColumnIndex, e.RowIndex);
                if (rcMerge != null)
                {
                    SelectMergeRegion(rcMerge);
                }
                else
                {
                    DataGridViewCell clicked = dgv.Rows[e.RowIndex].Cells[e.ColumnIndex];
                    if (!clicked.Selected)
                    {
                        dgv.ClearSelection();
                        clicked.Selected = true;
                        dgv.CurrentCell = clicked;
                    }
                }

                miUndo.Enabled = undoStack.Count > 0;
                miRedo.Enabled = redoStack.Count > 0;

                miCheckAll.Visible = isCheckCol;
                miUncheckAll.Visible = isCheckCol;
                sepCell.Visible = isCheckCol;

                // 复制 / 粘贴只在可输入的文字列显示
                miCopyCells.Visible = !isCheckCol;
                miPasteCells.Visible = !isCheckCol;

                miMergeCells.Visible = !isCheckCol;
                miSplitCells.Visible = !isCheckCol;
                sepCopy.Visible = !isCheckCol;
                sepMerge.Visible = !isCheckCol;

                cellMenu.Show(dgv, dgv.PointToClient(Cursor.Position));
            };

            // ===== 表头右键菜单 =====
            ContextMenuStrip headerMenu = new ContextMenuStrip();
            ToolStripMenuItem miCopyColH = new ToolStripMenuItem("复制整列");
            ToolStripMenuItem miPasteColH = new ToolStripMenuItem("粘贴整列");
            ToolStripMenuItem miPasteColBefore = new ToolStripMenuItem("粘贴在前");
            ToolStripMenuItem miPasteColAfter = new ToolStripMenuItem("粘贴在后");
            ToolStripMenuItem miAsc = new ToolStripMenuItem("递增(&A)");
            ToolStripMenuItem miDesc = new ToolStripMenuItem("递减(&D)");
            ToolStripMenuItem miRenameColH = new ToolStripMenuItem("重命名此列");
            ToolStripMenuItem miLayoutBrushH = new ToolStripMenuItem("格式刷（复制列宽/行高/格式）");
            ToolStripMenuItem miInsBefore = new ToolStripMenuItem("在此列前插入列");
            ToolStripMenuItem miInsAfter = new ToolStripMenuItem("在此列后插入列");
            ToolStripMenuItem miDelCol = new ToolStripMenuItem("删除此列");
            ToolStripMenuItem miDelRowsH = new ToolStripMenuItem("删除选中行");
            ToolStripMenuItem miHeaderColorAll = new ToolStripMenuItem("更换整条表头背景色…");
            ToolStripMenuItem miHeaderColorCol = new ToolStripMenuItem("更换此列表头颜色…");
            ToolStripMenuItem miHeaderColorReset = new ToolStripMenuItem("恢复此列表头默认颜色");
            ToolStripMenuItem miHeaderColorResetRow = new ToolStripMenuItem("恢复此行默认颜色");

            miCopyColH.Click += (s, e) => CopyColumn(headerMenuCol);
            miPasteColH.Click += (s, e) => PasteColumn(headerMenuCol);
            miPasteColBefore.Click += (s, e) => PasteColumnAsNew(headerMenuCol, true);
            miPasteColAfter.Click += (s, e) => PasteColumnAsNew(headerMenuCol, false);
            miAsc.Click += (s, e) => SortByColumn(headerMenuCol, true);
            miDesc.Click += (s, e) => SortByColumn(headerMenuCol, false);
            miRenameColH.Click += (s, e) => RenameColumnAt(headerMenuCol);
            miLayoutBrushH.Click += (s, e) => StartLayoutBrush();
            miInsBefore.Click += (s, e) => InsertColumnAt(headerMenuCol, true);
            miInsAfter.Click += (s, e) => InsertColumnAt(headerMenuCol, false);
            miDelCol.Click += (s, e) => DeleteColumn(headerMenuCol);
            miDelRowsH.Click += (s, e) => DeleteSelectedRows();
            miHeaderColorAll.Click += (s, e) => PickHeaderBackColor();
            miHeaderColorCol.Click += (s, e) => PickColumnHeaderColor();
            miHeaderColorReset.Click += (s, e) => ResetColumnHeaderColor();
            miHeaderColorResetRow.Click += (s, e) => ResetRowHeaderColor();

            headerMenu.Items.Add(miCopyColH);
            headerMenu.Items.Add(miPasteColH);
            headerMenu.Items.Add(miPasteColBefore);
            headerMenu.Items.Add(miPasteColAfter);
            headerMenu.Items.Add(new ToolStripSeparator());
            headerMenu.Items.Add(miAsc);
            headerMenu.Items.Add(miDesc);
            headerMenu.Items.Add(new ToolStripSeparator());
            headerMenu.Items.Add(miInsBefore);
            headerMenu.Items.Add(miInsAfter);
            headerMenu.Items.Add(miRenameColH);
            headerMenu.Items.Add(miLayoutBrushH);
            headerMenu.Items.Add(new ToolStripSeparator());
            headerMenu.Items.Add(miDelCol);
            headerMenu.Items.Add(miDelRowsH);
            headerMenu.Items.Add(new ToolStripSeparator());
            headerMenu.Items.Add(miHeaderColorAll);
            headerMenu.Items.Add(miHeaderColorCol);
            headerMenu.Items.Add(miHeaderColorReset);
            headerMenu.Items.Add(miHeaderColorResetRow);

            dgv.CellMouseDown += (s, e) =>
            {
                if (e.Button != MouseButtons.Right || e.RowIndex != -1 || e.ColumnIndex < 0) return;

                headerMenuCol = e.ColumnIndex;
                bool isCheckCol = dgv.Columns[e.ColumnIndex] is DataGridViewCheckBoxColumn;

                // 勾选列也支持复制整列 / 粘贴整列
                miCopyColH.Visible = true;
                miPasteColH.Visible = true;
                miPasteColBefore.Visible = true;
                miPasteColAfter.Visible = true;

                miAsc.Enabled = !isCheckCol;
                miDesc.Enabled = !isCheckCol;
                miDelCol.Enabled = dgv.Columns.Count > 1;

                headerMenu.Show(dgv, dgv.PointToClient(Cursor.Position));
            };

            // ===== 左键：点合并区选中整块 =====
            dgv.MouseDown += (s, e) =>
            {
                if (e.Button != MouseButtons.Left) return;

                DataGridView.HitTestInfo hit = dgv.HitTest(e.X, e.Y);
                if (hit.Type != DataGridViewHitTestType.Cell || hit.RowIndex < 0 || hit.ColumnIndex < 0) return;

                MergeCell mc = FindMerge(hit.ColumnIndex, hit.RowIndex);
                if (mc != null)
                {
                    BeginInvoke((Action)(() => SelectMergeRegion(mc)));
                }
            };

            // ===== 勾选框点击：只改这一个格子，拍快照供撤销 =====
            dgv.CellContentClick += (s, e) =>
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
                if (!(dgv.Columns[e.ColumnIndex] is DataGridViewCheckBoxColumn)) return;

                PushUndo();
            };

            // ===== 布局 =====
            Panel gridWrap = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(1),
                BackColor = Color.FromArgb(224, 230, 240)
            };
            gridWrap.Controls.Add(dgv);

            Panel mainContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 8, 12, 8),
                BackColor = Color.FromArgb(243, 246, 251)
            };
            mainContainer.Controls.Add(gridWrap);
            mainContainer.Controls.Add(bottomTabs);

            this.Controls.Add(mainContainer);
            mainContainer.BringToFront();

            LoadProjects();
        }

        // ===== 字体列表（系统字体 + 收藏 + 添加字体） =====
        private void LoadSystemFontsToCombo()
        {
            cboFontName.BeginUpdate();
            cboFontName.Items.Clear();

            string[] common = {
                "微软雅黑", "宋体", "黑体", "楷体", "等线", "仿宋",
                "Arial", "Calibri", "Times New Roman", "Verdana", "Tahoma", "Segoe UI"
            };

            var installed = new InstalledFontCollection();
            var all = installed.Families
                               .Select(f => f.Name)
                               .OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase)
                               .ToList();

            foreach (var c in common)
                if (all.Contains(c) && !cboFontName.Items.Contains(c))
                    cboFontName.Items.Add(c);

            foreach (var uf in LoadUserFonts())
                if (!cboFontName.Items.Contains(uf))
                    cboFontName.Items.Add(uf);

            foreach (var n in all)
                if (!cboFontName.Items.Contains(n))
                    cboFontName.Items.Add(n);

            cboFontName.Items.Add(ItemAddFont);

            cboFontName.EndUpdate();
        }

        private List<string> LoadUserFonts()
        {
            try
            {
                if (File.Exists(UserFontsFile))
                    return File.ReadAllLines(UserFontsFile, Encoding.UTF8)
                               .Where(x => !string.IsNullOrWhiteSpace(x)).ToList();
            }
            catch { }
            return new List<string>();
        }

        private void SaveUserFonts(List<string> list)
        {
            try { File.WriteAllLines(UserFontsFile, list, Encoding.UTF8); } catch { }
        }

        private string FindInstalledFontName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return null;

            var installed = new InstalledFontCollection();

            foreach (var f in installed.Families)
                if (string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase))
                    return f.Name;

            foreach (var f in installed.Families)
                if (f.Name.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0)
                    return f.Name;

            return null;
        }

        private bool IsInstalledFont(string name)
        {
            return FindInstalledFontName(name) != null;
        }

        private void AddUserFontFromPrompt()
        {
            string name = Prompt("请输入字体名称（必须是系统已安装的字体）：", "添加字体");
            if (string.IsNullOrWhiteSpace(name))
            {
                UpdateFormatBarFromSelection();
                return;
            }

            name = name.Trim();

            string realName = FindInstalledFontName(name);
            if (realName == null)
            {
                MessageBox.Show(
                    $"系统里没有找到字体【{name}】。\n\n" +
                    "只能添加系统已安装的字体：\n" +
                    "请先双击字体文件（.ttf/.otf）→ 点“安装”，\n" +
                    "或右键 →“为所有用户安装”，\n" +
                    "装好后再回到这里添加。",
                    "字体未安装", MessageBoxButtons.OK, MessageBoxIcon.Information);

                UpdateFormatBarFromSelection();
                return;
            }

            var list = LoadUserFonts();
            if (!list.Contains(realName))
            {
                list.Add(realName);
                SaveUserFonts(list);
            }

            int addIdx = cboFontName.Items.IndexOf(ItemAddFont);
            if (!cboFontName.Items.Contains(realName))
            {
                if (addIdx >= 0) cboFontName.Items.Insert(addIdx, realName);
                else cboFontName.Items.Add(realName);
            }

            syncingFormatBar = true;
            cboFontName.SelectedItem = realName;
            syncingFormatBar = false;

            ApplyToSelection(f => f.FontName = realName);
        }

        // ===== 单元格格式相关 =====
        private string FmtKey(int row, string colName) => row + "|" + colName;

        private CellFmt GetCellFmt(int rowIndex, int colIndex)
        {
            if (rowIndex < 0 || colIndex < 0 || colIndex >= dgv.Columns.Count) return null;
            CellFmt f;
            cellFmts.TryGetValue(FmtKey(rowIndex, dgv.Columns[colIndex].Name), out f);
            return f;
        }

        private void SetCellFmt(int rowIndex, int colIndex, CellFmt f)
        {
            string k = FmtKey(rowIndex, dgv.Columns[colIndex].Name);
            if (f == null || (f.FontName == null && f.FontSize == null && !f.Bold && !f.Italic && !f.Underline
                              && f.Back == null && f.Fore == null))
                cellFmts.Remove(k);
            else
                cellFmts[k] = f;
        }

        private CellFmt CloneFmt(CellFmt f)
        {
            if (f == null) return new CellFmt();
            return new CellFmt
            {
                FontName = f.FontName,
                FontSize = f.FontSize,
                Bold = f.Bold,
                Italic = f.Italic,
                Underline = f.Underline,
                Back = f.Back,
                Fore = f.Fore
            };
        }

        private List<DataGridViewCell> GetSelectedCellList()
        {
            var list = dgv.SelectedCells.Cast<DataGridViewCell>()
                          .Where(c => c.RowIndex >= 0 && c.ColumnIndex >= 0).ToList();
            if (list.Count == 0 && dgv.CurrentCell != null && dgv.CurrentCell.RowIndex >= 0)
                list.Add(dgv.CurrentCell);
            return list;
        }

        private CellFmt GetFirstSelectedFmt()
        {
            var cells = GetSelectedCellList();
            if (cells.Count == 0) return new CellFmt();
            return CloneFmt(GetCellFmt(cells[0].RowIndex, cells[0].ColumnIndex));
        }

        private void ApplyToSelection(Action<CellFmt> mutate)
        {
            var cells = GetSelectedCellList();
            if (cells.Count == 0) return;

            PushUndo();
            foreach (var c in cells)
            {
                CellFmt f = CloneFmt(GetCellFmt(c.RowIndex, c.ColumnIndex));
                mutate(f);
                SetCellFmt(c.RowIndex, c.ColumnIndex, f);
            }

            MarkDirty();
            dgv.Invalidate();
            UpdateFormatBarFromSelection();
        }

        private void ApplyFontNameValue(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return;
            name = name.Trim();

            string realName = FindInstalledFontName(name);
            if (realName == null) { UpdateFormatBarFromSelection(); return; }

            syncingFormatBar = true;
            cboFontName.Text = realName;
            syncingFormatBar = false;

            ApplyToSelection(f => f.FontName = realName);
        }

        private void ApplyFontNameFromBar()
        {
            if (syncingFormatBar) return;

            string name = (cboFontName.Text ?? "").Trim();
            if (name.Length == 0) return;

            string realName = FindInstalledFontName(name);
            if (realName == null)
            {
                MessageBox.Show(
                    $"系统里没有安装字体【{name}】，无法使用。\n请先安装该字体到 C:\\Windows\\Fonts 再选。",
                    "字体不可用", MessageBoxButtons.OK, MessageBoxIcon.Information);
                UpdateFormatBarFromSelection();
                return;
            }

            ApplyFontNameValue(realName);
        }

        private void ApplyFontSizeFromBar()
        {
            if (syncingFormatBar) return;
            float sz;
            if (!float.TryParse((cboFontSize.Text ?? "").Trim(), out sz) || sz <= 0) return;
            ApplyToSelection(f => f.FontSize = sz);
        }

        private void ToggleBold()
        {
            bool target = !GetFirstSelectedFmt().Bold;
            ApplyToSelection(f => f.Bold = target);
        }

        private void ToggleItalic()
        {
            bool target = !GetFirstSelectedFmt().Italic;
            ApplyToSelection(f => f.Italic = target);
        }

        private void ToggleUnderline()
        {
            bool target = !GetFirstSelectedFmt().Underline;
            ApplyToSelection(f => f.Underline = target);
        }

        private void PickBackColor()
        {
            using (var cd = new ColorDialog { FullOpen = true })
            {
                CellFmt f0 = GetFirstSelectedFmt();
                if (f0.Back.HasValue) cd.Color = f0.Back.Value;
                if (cd.ShowDialog() != DialogResult.OK) return;

                Color c = cd.Color;
                ApplyToSelection(f => f.Back = c);
            }
        }

        private void PickForeColor()
        {
            using (var cd = new ColorDialog { FullOpen = true })
            {
                CellFmt f0 = GetFirstSelectedFmt();
                if (f0.Fore.HasValue) cd.Color = f0.Fore.Value;
                if (cd.ShowDialog() != DialogResult.OK) return;

                Color c = cd.Color;
                ApplyToSelection(f => f.Fore = c);
            }
        }

        private void EraseSelectionFormat()
        {
            var cells = GetSelectedCellList();
            if (cells.Count == 0) return;

            PushUndo();
            foreach (var c in cells)
                cellFmts.Remove(FmtKey(c.RowIndex, dgv.Columns[c.ColumnIndex].Name));

            MarkDirty();
            dgv.Invalidate();
            UpdateFormatBarFromSelection();
        }

        private void UpdateFormatBarFromSelection()
        {
            if (cboFontName == null || cboFontSize == null || btnBold == null) return;

            syncingFormatBar = true;
            try
            {
                CellFmt f = GetFirstSelectedFmt();

                cboFontName.Text = f.FontName ?? "微软雅黑";

                string sz = (f.FontSize ?? 9f).ToString("0.#");
                if (!cboFontSize.Items.Contains(sz)) cboFontSize.Items.Add(sz);
                cboFontSize.Text = sz;

                btnBold.BackColor = f.Bold ? Color.FromArgb(220, 234, 255) : Color.White;
                btnItalic.BackColor = f.Italic ? Color.FromArgb(220, 234, 255) : Color.White;
                btnUnderline.BackColor = f.Underline ? Color.FromArgb(220, 234, 255) : Color.White;
            }
            finally { syncingFormatBar = false; }
        }

        // ===== 格式刷（复制列宽 / 行高 / 单元格格式） =====
        private void StartLayoutBrush()
        {
            var cols = ColumnsInDisplayOrder().ToList();
            layoutBrush = new SheetLayoutSnap();

            foreach (var c in cols)
            {
                layoutBrush.ColWidths.Add(c.Width);
                layoutBrush.Headers.Add(c.HeaderText);
            }

            foreach (DataGridViewRow r in dgv.Rows)
                if (!r.IsNewRow) layoutBrush.RowHeights.Add(r.Height);

            foreach (var kv in cellFmts)
            {
                string[] parts = kv.Key.Split('|');
                int rowIdx;
                if (parts.Length != 2 || !int.TryParse(parts[0], out rowIdx)) continue;

                DataGridViewColumn col = dgv.Columns[parts[1]];
                if (col == null) continue;

                layoutBrush.Fmts.Add(new FmtSnap
                {
                    Row = rowIdx,
                    ColName = col.Name,
                    DisplayPos = col.DisplayIndex,
                    Fmt = CloneFmt(kv.Value)
                });
            }

            formatBrushActive = true;
            dgv.Cursor = Cursors.Cross;
        }

        private void ApplyLayoutBrush()
        {
            if (layoutBrush == null) return;

            PushUndo();

            for (int i = 0; i < dgv.Columns.Count; i++)
            {
                int w = -1;

                int idx = layoutBrush.Headers.IndexOf(dgv.Columns[i].HeaderText);
                if (idx >= 0 && idx < layoutBrush.ColWidths.Count)
                    w = layoutBrush.ColWidths[idx];
                else if (i < layoutBrush.ColWidths.Count)
                    w = layoutBrush.ColWidths[i];

                if (w > 0)
                    dgv.Columns[i].Width = Math.Max(dgv.Columns[i].MinimumWidth, w);
            }

            for (int r = 0; r < dgv.Rows.Count && r < layoutBrush.RowHeights.Count; r++)
                if (layoutBrush.RowHeights[r] > 0)
                    dgv.Rows[r].Height = layoutBrush.RowHeights[r];

            foreach (var fs in layoutBrush.Fmts)
            {
                if (fs.Row < 0 || fs.Row >= dgv.Rows.Count) continue;

                DataGridViewColumn tc = dgv.Columns[fs.ColName];
                if (tc == null && fs.DisplayPos >= 0 && fs.DisplayPos < dgv.Columns.Count)
                    tc = ColumnAtDisplayIndex(fs.DisplayPos);
                if (tc == null) continue;

                cellFmts[FmtKey(fs.Row, tc.Name)] = CloneFmt(fs.Fmt);
            }

            MarkDirty();
            dgv.Invalidate();
            UpdateFormatBarFromSelection();

            formatBrushActive = false;
            dgv.Cursor = Cursors.Default;
            skipNextCellClick = true;
        }

        // ===== 撤销 / 重做（最多 30 步） =====
        private SheetSnapshot CaptureSnapshot()
        {
            var s = new SheetSnapshot();
            var cols = ColumnsInDisplayOrder().ToList();

            foreach (var c in cols)
                s.Cols.Add(new ColSnap
                {
                    Name = c.Name,
                    Header = c.HeaderText,
                    IsCheck = c is DataGridViewCheckBoxColumn,
                    Width = c.Width
                });

            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (r.IsNewRow) continue;
                object[] vals = new object[cols.Count];
                for (int i = 0; i < cols.Count; i++)
                {
                    var col = cols[i];
                    object v = r.Cells[col.Index].Value;
                    if (col is DataGridViewCheckBoxColumn) vals[i] = Convert.ToBoolean(v ?? false);
                    else vals[i] = Convert.ToString(v) ?? "";
                }
                s.Rows.Add(vals);
            }

            foreach (var m in mergeCells)
                s.Merges.Add(new MergeCell
                {
                    RowStart = m.RowStart,
                    RowEnd = m.RowEnd,
                    ColNames = new List<string>(m.ColNames)
                });

            foreach (var kv in cellFmts)
                s.Fmts[kv.Key] = CloneFmt(kv.Value);

            return s;
        }

        private void ApplySnapshot(SheetSnapshot s)
        {
            if (s == null) return;
            bool oldLoading = isLoadingSheet;
            isLoadingSheet = true;
            try
            {
                mergeCells.Clear();
                cellFmts.Clear();

                dgv.Columns.Clear();
                foreach (var cs in s.Cols)
                    AddColDef(cs.Name, cs.Header, cs.IsCheck, cs.Width);

                dgv.Rows.Clear();
                foreach (var row in s.Rows)
                {
                    List<object> vals = new List<object>();
                    for (int i = 0; i < dgv.Columns.Count; i++)
                        vals.Add(i < row.Length ? row[i] : "");
                    dgv.Rows.Add(vals.ToArray());
                }

                foreach (var m in s.Merges)
                    mergeCells.Add(new MergeCell
                    {
                        RowStart = m.RowStart,
                        RowEnd = m.RowEnd,
                        ColNames = new List<string>(m.ColNames)
                    });

                foreach (var kv in s.Fmts)
                    cellFmts[kv.Key] = CloneFmt(kv.Value);

                dgv.Invalidate();
            }
            finally { isLoadingSheet = oldLoading; }
        }

        private void PushUndo()
        {
            if (isLoadingSheet) return;
            undoStack.Add(CaptureSnapshot());
            while (undoStack.Count > MaxUndoSteps)
                undoStack.RemoveAt(0);
            redoStack.Clear();
        }

        private void Undo()
        {
            if (undoStack.Count == 0) return;
            try { dgv.EndEdit(); } catch { }
            redoStack.Add(CaptureSnapshot());
            SheetSnapshot snap = undoStack[undoStack.Count - 1];
            undoStack.RemoveAt(undoStack.Count - 1);
            ApplySnapshot(snap);
            MarkDirty();
        }

        private void Redo()
        {
            if (redoStack.Count == 0) return;
            try { dgv.EndEdit(); } catch { }
            undoStack.Add(CaptureSnapshot());
            SheetSnapshot snap = redoStack[redoStack.Count - 1];
            redoStack.RemoveAt(redoStack.Count - 1);
            ApplySnapshot(snap);
            MarkDirty();
        }

        // ===== 合并单元格（任意矩形） =====
        private MergeCell FindMerge(int colIndex, int rowIndex)
        {
            if (rowIndex < 0 || colIndex < 0 || colIndex >= dgv.Columns.Count) return null;
            string cn = dgv.Columns[colIndex].Name;
            foreach (var m in mergeCells)
                if (rowIndex >= m.RowStart && rowIndex <= m.RowEnd && m.ColNames.Contains(cn)) return m;
            return null;
        }

        private void SelectMergeRegion(MergeCell mc)
        {
            if (mc == null) return;
            if (mc.RowStart < 0 || mc.RowStart >= dgv.Rows.Count) return;

            int topCi = dgv.Columns[mc.ColNames[0]].Index;
            dgv.CurrentCell = dgv.Rows[mc.RowStart].Cells[topCi];
            dgv.ClearSelection();

            for (int r = mc.RowStart; r <= mc.RowEnd && r < dgv.Rows.Count; r++)
            {
                foreach (string cn in mc.ColNames)
                {
                    DataGridViewColumn col = dgv.Columns[cn];
                    if (col != null) dgv.Rows[r].Cells[col.Index].Selected = true;
                }
            }
        }

        private List<int> GetSelectedRows()
        {
            var set = new SortedSet<int>();
            foreach (DataGridViewCell c in dgv.SelectedCells)
                if (c.RowIndex >= 0) set.Add(c.RowIndex);
            if (set.Count == 0 && dgv.CurrentCell != null && dgv.CurrentCell.RowIndex >= 0)
                set.Add(dgv.CurrentCell.RowIndex);
            return set.ToList();
        }

        private void MergeSelectedCells()
        {
            var cells = dgv.SelectedCells.Cast<DataGridViewCell>()
                            .Where(c => c.RowIndex >= 0 && c.ColumnIndex >= 0).ToList();
            if (cells.Count < 2)
            {
                MessageBox.Show("请先用鼠标框选要合并的单元格（至少 2 个）。");
                return;
            }

            int r1 = cells.Min(c => c.RowIndex), r2 = cells.Max(c => c.RowIndex);
            int d1 = cells.Min(c => dgv.Columns[c.ColumnIndex].DisplayIndex);
            int d2 = cells.Max(c => dgv.Columns[c.ColumnIndex].DisplayIndex);

            List<string> colNames = new List<string>();
            for (int d = d1; d <= d2; d++)
            {
                DataGridViewColumn col = ColumnAtDisplayIndex(d);
                if (col == null) continue;
                if (col is DataGridViewCheckBoxColumn)
                {
                    MessageBox.Show("勾选列不支持合并。");
                    return;
                }
                colNames.Add(col.Name);
            }
            if (colNames.Count == 0) return;

            PushUndo();

            mergeCells.RemoveAll(m => !(m.RowEnd < r1 || m.RowStart > r2)
                                      && m.ColNames.Any(n => colNames.Contains(n)));

            string val = "";
            for (int r = r1; r <= r2 && val == ""; r++)
            {
                foreach (string cn in colNames)
                {
                    int ci = dgv.Columns[cn].Index;
                    string s = Convert.ToString(dgv.Rows[r].Cells[ci].Value) ?? "";
                    if (!string.IsNullOrWhiteSpace(s)) { val = s; break; }
                }
            }

            dgv.EndEdit();
            for (int r = r1; r <= r2; r++)
                foreach (string cn in colNames)
                {
                    int ci = dgv.Columns[cn].Index;
                    dgv.Rows[r].Cells[ci].Value = "";
                }

            int topCi = dgv.Columns[colNames[0]].Index;
            if (r1 >= 0 && r1 < dgv.Rows.Count)
                dgv.Rows[r1].Cells[topCi].Value = val;

            mergeCells.Add(new MergeCell { RowStart = r1, RowEnd = r2, ColNames = colNames });

            MarkDirty();
            dgv.Invalidate();
        }

        private void SplitSelectedCells()
        {
            var selCells = dgv.SelectedCells.Cast<DataGridViewCell>()
                                .Where(c => c.RowIndex >= 0 && c.ColumnIndex >= 0).ToList();

            int sRow1 = selCells.Count > 0 ? selCells.Min(c => c.RowIndex) : -1;
            int sRow2 = selCells.Count > 0 ? selCells.Max(c => c.RowIndex) : -1;
            int sDisp1 = selCells.Count > 0 ? selCells.Min(c => dgv.Columns[c.ColumnIndex].DisplayIndex) : -1;
            int sDisp2 = selCells.Count > 0 ? selCells.Max(c => dgv.Columns[c.ColumnIndex].DisplayIndex) : -1;

            List<string> selColNames = new List<string>();
            if (selCells.Count > 0)
                for (int d = sDisp1; d <= sDisp2; d++)
                {
                    var c = ColumnAtDisplayIndex(d);
                    if (c != null) selColNames.Add(c.Name);
                }

            var targets = new List<MergeCell>();
            foreach (var m in mergeCells)
                if (sRow1 >= 0 && !(m.RowEnd < sRow1 || m.RowStart > sRow2)
                    && m.ColNames.Any(n => selColNames.Contains(n)))
                    targets.Add(m);

            if (targets.Count == 0 && dgv.CurrentCell != null)
            {
                MergeCell m = FindMerge(dgv.CurrentCell.ColumnIndex, dgv.CurrentCell.RowIndex);
                if (m != null) targets.Add(m);
            }

            if (targets.Count == 0)
            {
                MessageBox.Show("请先在已合并的大格子里选中要拆出来的区域，再点拆分。");
                return;
            }

            PushUndo();

            foreach (var m in targets)
            {
                int ir1 = Math.Max(m.RowStart, sRow1);
                int ir2 = Math.Min(m.RowEnd, sRow2);
                var interCols = m.ColNames.Where(n => selColNames.Contains(n)).ToList();

                if (ir1 > ir2 || interCols.Count == 0) continue;

                bool wholeRows = (ir1 == m.RowStart && ir2 == m.RowEnd);
                bool wholeCols = (interCols.Count == m.ColNames.Count);

                mergeCells.Remove(m);

                if (wholeRows && wholeCols)
                {
                }
                else if (wholeCols)
                {
                    if (ir1 > m.RowStart)
                        mergeCells.Add(new MergeCell { RowStart = m.RowStart, RowEnd = ir1 - 1, ColNames = new List<string>(m.ColNames) });
                    if (ir2 < m.RowEnd)
                        mergeCells.Add(new MergeCell { RowStart = ir2 + 1, RowEnd = m.RowEnd, ColNames = new List<string>(m.ColNames) });
                }
                else if (wholeRows)
                {
                    int first = m.ColNames.IndexOf(interCols[0]);
                    int last = m.ColNames.IndexOf(interCols[interCols.Count - 1]);
                    if (first > 0)
                        mergeCells.Add(new MergeCell { RowStart = m.RowStart, RowEnd = m.RowEnd, ColNames = m.ColNames.GetRange(0, first) });
                    if (last < m.ColNames.Count - 1)
                        mergeCells.Add(new MergeCell { RowStart = m.RowStart, RowEnd = m.RowEnd, ColNames = m.ColNames.GetRange(last + 1, m.ColNames.Count - last - 1) });
                }
            }

            MarkDirty();
            dgv.Invalidate();
        }

        private void ClearSelectedCells()
        {
            if (dgv.SelectedCells.Count == 0 && dgv.CurrentCell == null) return;

            List<DataGridViewCell> cells = new List<DataGridViewCell>();
            foreach (DataGridViewCell c in dgv.SelectedCells)
                if (c.RowIndex >= 0) cells.Add(c);
            if (cells.Count == 0 && dgv.CurrentCell != null)
                cells.Add(dgv.CurrentCell);

            PushUndo();
            dgv.EndEdit();

            foreach (var c in cells)
            {
                if (c.OwningColumn is DataGridViewCheckBoxColumn)
                    c.Value = false;
                else
                    c.Value = "";
            }

            MarkDirty();
            dgv.Invalidate();
        }

        private void CopySelectedCells()
        {
            var cells = dgv.SelectedCells.Cast<DataGridViewCell>()
                            .Where(c => c.RowIndex >= 0 && c.ColumnIndex >= 0).ToList();
            if (cells.Count == 0 && dgv.CurrentCell != null)
                cells.Add(dgv.CurrentCell);
            if (cells.Count == 0) return;

            int r1 = cells.Min(c => c.RowIndex), r2 = cells.Max(c => c.RowIndex);
            int d1 = cells.Min(c => dgv.Columns[c.ColumnIndex].DisplayIndex);
            int d2 = cells.Max(c => dgv.Columns[c.ColumnIndex].DisplayIndex);

            StringBuilder sb = new StringBuilder();
            for (int r = r1; r <= r2; r++)
            {
                for (int d = d1; d <= d2; d++)
                {
                    DataGridViewColumn col = ColumnAtDisplayIndex(d);
                    if (col == null) continue;

                    DataGridViewCell cell = dgv.Rows[r].Cells[col.Index];
                    string v;
                    if (col is DataGridViewCheckBoxColumn)
                        v = Convert.ToBoolean(cell.Value ?? false) ? "TRUE" : "FALSE";
                    else
                        v = Convert.ToString(cell.Value) ?? "";

                    sb.Append(v);
                    if (d < d2) sb.Append('\t');
                }
                sb.AppendLine();
            }

            try { Clipboard.SetText(sb.ToString()); } catch { }
        }

        // 复制整列：第一行是列名，后面是数据；同时记录表头色 / 列宽 / 行高 / 单元格格式
        private void CopyColumn(int colIndex)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return;
            DataGridViewColumn col = dgv.Columns[colIndex];

            colClip = new ColClipSnap
            {
                Header = col.HeaderText,
                HeaderColor = GetHeaderColor(colIndex),
                Width = col.Width
            };

            int rowNo = 0;
            foreach (DataGridViewRow row in dgv.Rows)
            {
                if (row.IsNewRow) continue;
                colClip.RowHeights.Add(row.Height);

                CellFmt f;
                if (cellFmts.TryGetValue(FmtKey(row.Index, col.Name), out f) && f != null)
                    colClip.Fmts[rowNo] = CloneFmt(f);

                rowNo++;
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine(col.HeaderText);        // 第一行：列名

            foreach (DataGridViewRow row in dgv.Rows)
            {
                if (row.IsNewRow) continue;

                if (col is DataGridViewCheckBoxColumn)
                    sb.Append(Convert.ToBoolean(row.Cells[col.Index].Value ?? false) ? "TRUE" : "FALSE");
                else
                    sb.Append(Convert.ToString(row.Cells[col.Index].Value) ?? "");

                sb.AppendLine();
            }

            try { Clipboard.SetText(sb.ToString()); } catch { }
        }

        // 把 colClip 里的列宽 / 行高 / 单元格格式应用到目标列的 [startRow, startRow+count)
        private void ApplyColClipToColumn(DataGridViewColumn targetCol, int startRow, int count)
        {
            if (colClip == null || targetCol == null) return;

            if (colClip.Width > 0)
                targetCol.Width = Math.Max(targetCol.MinimumWidth, colClip.Width);

            for (int i = 0; i < count; i++)
            {
                int r = startRow + i;
                if (r < 0 || r >= dgv.Rows.Count) break;

                if (i < colClip.RowHeights.Count && colClip.RowHeights[i] > 0)
                    dgv.Rows[r].Height = colClip.RowHeights[i];

                string tk = FmtKey(r, targetCol.Name);
                CellFmt f;
                if (colClip.Fmts.TryGetValue(i, out f) && f != null)
                    cellFmts[tk] = CloneFmt(f);
                else
                    cellFmts.Remove(tk);
            }
        }

        // 粘贴整列（从选区最上面那行开始向下铺；行不够自动补行）
        // 首行若是刚复制的列名则去掉并还原列名；勾选列识别 TRUE/1/√/✓/☑/是
        private void PasteColumn(int colIndex)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return;
            DataGridViewColumn col = dgv.Columns[colIndex];

            string text = "";
            try { text = Clipboard.GetText(); } catch { }
            if (string.IsNullOrEmpty(text))
            {
                MessageBox.Show("剪贴板里没有文本内容。");
                return;
            }

            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            if (lines.Length > 0 && lines[lines.Length - 1] == "")
                lines = lines.Take(lines.Length - 1).ToArray();

            // 首行是复制的列名 → 去掉，并还原列名 / 表头色
            if (colClip != null && !string.IsNullOrEmpty(colClip.Header)
                && lines.Length > 0 && lines[0] == colClip.Header)
            {
                lines = lines.Skip(1).ToArray();
                col.HeaderText = colClip.Header;

                if (colClip.HeaderColor.HasValue && !string.IsNullOrEmpty(currentSheetName))
                {
                    colHeaderColors[currentSheetName + "|" + col.Name] = colClip.HeaderColor.Value;
                    SaveHeaderColors();
                }
            }

            int startRow = 0;
            var sel = dgv.SelectedCells.Cast<DataGridViewCell>().Where(c => c.RowIndex >= 0).ToList();
            if (sel.Count > 0) startRow = sel.Min(c => c.RowIndex);

            PushUndo();
            dgv.EndEdit();

            while (dgv.Rows.Count < startRow + lines.Length)
                AddNewRow();

            string cn = col.Name;
            int endRow = startRow + lines.Length - 1;

            mergeCells.RemoveAll(m => m.ColNames.Contains(cn) && !(m.RowEnd < startRow || m.RowStart > endRow));

            bool isCheck = col is DataGridViewCheckBoxColumn;

            for (int i = 0; i < lines.Length; i++)
            {
                int r = startRow + i;

                if (isCheck)
                {
                    string v = lines[i].Trim();
                    bool b = v == "1"
                             || v.Equals("true", StringComparison.OrdinalIgnoreCase)
                             || v == "√" || v == "✓" || v == "☑" || v == "是";
                    dgv.Rows[r].Cells[col.Index].Value = b;
                }
                else
                {
                    dgv.Rows[r].Cells[col.Index].Value = lines[i];
                }
            }

            ApplyColClipToColumn(col, startRow, lines.Length);

            MarkDirty();
            dgv.Invalidate();
        }

        // 把剪贴板里的整列数据粘成新列，插在当前列前 / 后
        private void PasteColumnAsNew(int colIndex, bool before)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return;

            string text = "";
            try { text = Clipboard.GetText(); } catch { }
            if (string.IsNullOrEmpty(text))
            {
                MessageBox.Show("剪贴板里没有文本内容。");
                return;
            }

            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            if (lines.Length > 0 && lines[lines.Length - 1] == "")
                lines = lines.Take(lines.Length - 1).ToArray();

            // 首行是复制的列名 → 去掉
            if (colClip != null && !string.IsNullOrEmpty(colClip.Header)
                && lines.Length > 0 && lines[0] == colClip.Header)
                lines = lines.Skip(1).ToArray();

            if (lines.Length == 0)
            {
                MessageBox.Show("剪贴板里没有文本内容。");
                return;
            }

            // 只有「至少有一个非空值，且所有非空值都是勾选值」才当作勾选列
            var nonEmpty = lines.Select(l => l.Trim()).Where(v => v != "").ToList();
            bool allCheck = nonEmpty.Count > 0 && nonEmpty.All(v =>
                v == "0" || v == "1"
                || v.Equals("TRUE", StringComparison.OrdinalIgnoreCase)
                || v.Equals("FALSE", StringComparison.OrdinalIgnoreCase)
                || v == "√" || v == "✓" || v == "☑" || v == "是");

            // 直接沿用复制的列名，不再自动加 序号2 / 序号3
            string header = (colClip != null && !string.IsNullOrEmpty(colClip.Header))
                            ? colClip.Header
                            : "粘贴列";

            PushUndo();
            dgv.EndEdit();

            string internalName = "Col_" + DateTime.Now.Ticks;
            AddColDef(internalName, header, allCheck, allCheck ? 70 : 110);

            // 表头颜色：沿用源列颜色；没有则用当前标签页的整条默认色
            if (!string.IsNullOrEmpty(currentSheetName))
            {
                colHeaderColors[currentSheetName + "|" + internalName] =
                    (colClip != null && colClip.HeaderColor.HasValue)
                        ? colClip.HeaderColor.Value
                        : CurrentSheetHeaderColor;
                SaveHeaderColors();
            }

            DataGridViewColumn newCol = dgv.Columns[internalName];
            int target = dgv.Columns[colIndex].DisplayIndex + (before ? 0 : 1);
            newCol.DisplayIndex = Math.Max(0, Math.Min(dgv.Columns.Count - 1, target));

            while (dgv.Rows.Count < lines.Length)
                AddNewRow();

            for (int i = 0; i < dgv.Rows.Count; i++)
            {
                string raw = i < lines.Length ? lines[i] : "";

                if (allCheck)
                {
                    string v = raw.Trim();
                    bool b = v == "1"
                             || v.Equals("true", StringComparison.OrdinalIgnoreCase)
                             || v == "√" || v == "✓" || v == "☑" || v == "是";
                    dgv.Rows[i].Cells[internalName].Value = b;
                }
                else
                {
                    dgv.Rows[i].Cells[internalName].Value = raw;
                }
            }

            ApplyColClipToColumn(newCol, 0, lines.Length);

            MarkDirty();
            dgv.Invalidate();
        }

        private void PasteFromClipboard()
        {
            string text = "";
            try { text = Clipboard.GetText(); } catch { }
            if (string.IsNullOrEmpty(text))
            {
                MessageBox.Show("剪贴板里没有文本内容。");
                return;
            }

            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            if (lines.Length > 0 && lines[lines.Length - 1] == "")
                lines = lines.Take(lines.Length - 1).ToArray();

            int startRow = dgv.CurrentCell != null ? dgv.CurrentCell.RowIndex : 0;
            int startCol = dgv.CurrentCell != null ? dgv.CurrentCell.ColumnIndex : 0;

            int maxCols = lines.Max(l => l.Split('\t').Length);
            if (maxCols > dgv.Columns.Count - startCol)
            {
                MessageBox.Show("列数不够：请先用「+ 新增平台/列」增加列后再粘贴（超出部分已忽略）。");
                maxCols = dgv.Columns.Count - startCol;
                if (maxCols <= 0) return;
            }

            PushUndo();
            dgv.EndEdit();

            while (dgv.Rows.Count < startRow + lines.Length)
                AddNewRow();

            int endRow = startRow + lines.Length - 1;
            int endCol = startCol + maxCols - 1;
            mergeCells.RemoveAll(m =>
                !(m.RowEnd < startRow || m.RowStart > endRow) &&
                m.ColNames.Any(cn =>
                {
                    var col = dgv.Columns[cn];
                    return col != null && col.Index >= startCol && col.Index <= endCol;
                }));

            for (int i = 0; i < lines.Length; i++)
            {
                string[] parts = lines[i].Split('\t');
                for (int j = 0; j < parts.Length && j < maxCols; j++)
                {
                    int r = startRow + i;
                    int c = startCol + j;
                    DataGridViewColumn col = dgv.Columns[c];
                    DataGridViewCell cell = dgv.Rows[r].Cells[c];

                    if (col is DataGridViewCheckBoxColumn)
                    {
                        string v = parts[j].Trim();
                        bool b = v == "1"
                                 || v.Equals("true", StringComparison.OrdinalIgnoreCase)
                                 || v == "√" || v == "✓" || v == "☑" || v == "是";
                        cell.Value = b;
                    }
                    else
                    {
                        cell.Value = parts[j];
                    }
                }
            }

            MarkDirty();
            dgv.Invalidate();
        }

        // ===== 未保存标记 / 保存 =====
        private void MarkDirty()
        {
            if (isLoadingSheet) return;
            if (isDirty) return;
            isDirty = true;
            UpdateTitle();
        }

        private void UpdateTitle()
        {
            string t = Path.GetFileNameWithoutExtension(Application.ExecutablePath);
            this.Text = isDirty ? t + " *" : t;
        }

        private bool SaveCurrentSheetSilently()
        {
            try
            {
                if (string.IsNullOrEmpty(currentSheetName)) return true;
                WriteSheetXlsx(GetSheetFile(currentSheetName));
                isDirty = false;
                UpdateTitle();
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("保存失败：" + ex.Message);
                return false;
            }
        }

        private void SaveCurrentSheetQuietly()
        {
            string name = bottomTabs.SelectedTab?.Text ?? currentSheetName;
            if (string.IsNullOrWhiteSpace(name)) return;

            try
            {
                WriteSheetXlsx(GetSheetFile(name));
                currentSheetName = name;
                isDirty = false;
                UpdateTitle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("保存失败：" + ex.Message);
            }
        }

        private void AutoSaveCurrentSheet()
        {
            if (isDirty) SaveCurrentSheetSilently();
        }

        private bool TrySaveBeforeLeave(string actionName)
        {
            if (!isDirty) return true;

            var r = MessageBox.Show(
                $"当前表格有未保存的修改，是否先保存？\n（{actionName}）",
                "保存确认", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);

            if (r == DialogResult.Cancel) return false;
            if (r == DialogResult.Yes) return SaveCurrentSheetSilently();
            return true;
        }

        // ===== 项目相关（列表默认 3 行；按钮：⇤ ↑ ↓ ⇥  ＋ ✎ ✖） =====
        private void LoadProjects()
        {
            if (!Directory.Exists(projectsRoot)) Directory.CreateDirectory(projectsRoot);

            // 老版本目录兼容：把根目录下的表挪进「默认项目」
            var rootFiles = Directory.GetFiles(projectsRoot)
                .Where(f => f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
                            || Path.GetFileName(f) == "sheet_order.txt")
                .ToList();
            if (rootFiles.Count > 0)
            {
                string legacy = Path.Combine(projectsRoot, "默认项目");
                Directory.CreateDirectory(legacy);
                foreach (var f in rootFiles)
                {
                    string dest = Path.Combine(legacy, Path.GetFileName(f));
                    if (!File.Exists(dest)) File.Move(f, dest);
                }
            }

            // 自动识别所有项目文件夹（含更新软件后新增 / 手动复制进来的，只要不是默认项目也算）
            var dirs = Directory.GetDirectories(projectsRoot)
                                .Select(Path.GetFileName)
                                .Where(x => !string.IsNullOrWhiteSpace(x) && !x.StartsWith("."))
                                .Distinct()
                                .ToList();

            var savedOrder = LoadProjectOrder();
            dirs = dirs
                .OrderBy(d => { int i = savedOrder.IndexOf(d); return i < 0 ? int.MaxValue : i; })
                .ThenBy(d => d, StringComparer.CurrentCultureIgnoreCase)
                .ToList();

            if (dirs.Count == 0)
            {
                Directory.CreateDirectory(Path.Combine(projectsRoot, "默认项目"));
                dirs.Add("默认项目");
            }

            // 把新识别到的项目写回 projects_order.txt，下次顺序保持一致
            SaveProjectOrder(dirs);

            suppressProjectChange = true;
            lstProjects.Items.Clear();
            foreach (var d in dirs) lstProjects.Items.Add(d);
            lstProjects.SelectedItem = dirs.Contains(currentProject) ? currentProject : dirs[0];
            suppressProjectChange = false;

            SwitchProject(lstProjects.SelectedItem.ToString());
        }

        private void ProjectCombo_SelectedIndexChanged()
        {
            if (suppressProjectChange) return;

            string sel = lstProjects.SelectedItem?.ToString();
            if (string.IsNullOrEmpty(sel)) return;
            if (sel == currentProject) return;

            if (!TrySaveBeforeLeave("切换项目"))
            {
                RestoreProjectSelection();
                return;
            }

            SwitchProject(sel);
        }

        private void RestoreProjectSelection()
        {
            suppressProjectChange = true;
            lstProjects.SelectedItem = currentProject;
            suppressProjectChange = false;
        }

        private List<string> GetRealProjectItems()
        {
            return lstProjects.Items.Cast<object>().Select(o => o.ToString()).ToList();
        }

        private void RebuildProjectCombo(List<string> real)
        {
            suppressProjectChange = true;
            lstProjects.Items.Clear();
            foreach (var r in real) lstProjects.Items.Add(r);
            lstProjects.SelectedItem = currentProject;
            suppressProjectChange = false;
        }

        private void MoveProject(int delta)
        {
            var real = GetRealProjectItems();
            int idx = real.IndexOf(currentProject);
            int ni = idx + delta;
            if (idx < 0 || ni < 0 || ni >= real.Count) return;

            string tmp = real[idx];
            real[idx] = real[ni];
            real[ni] = tmp;

            RebuildProjectCombo(real);
            SaveProjectOrder(real);
        }

        private void MoveProjectTo(bool first)
        {
            var real = GetRealProjectItems();
            int idx = real.IndexOf(currentProject);
            if (idx < 0) return;

            real.RemoveAt(idx);
            if (first) real.Insert(0, currentProject);
            else real.Add(currentProject);

            RebuildProjectCombo(real);
            SaveProjectOrder(real);
        }

        private List<string> LoadProjectOrder()
        {
            try
            {
                if (File.Exists(ProjectOrderFile))
                    return File.ReadAllLines(ProjectOrderFile, Encoding.UTF8)
                               .Where(x => !string.IsNullOrWhiteSpace(x)).ToList();
            }
            catch { }
            return new List<string>();
        }

        private void SaveProjectOrder(List<string> order)
        {
            try { File.WriteAllLines(ProjectOrderFile, order, Encoding.UTF8); } catch { }
        }

        private void CreateNewProject()
        {
            string name = Prompt("请输入新项目名称：", "新建项目");
            if (string.IsNullOrWhiteSpace(name)) { RestoreProjectSelection(); return; }
            name = name.Trim();

            if (name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            {
                MessageBox.Show("名称包含非法字符！");
                RestoreProjectSelection();
                return;
            }

            if (Directory.Exists(Path.Combine(projectsRoot, name)))
            {
                MessageBox.Show("已有同名项目！");
                RestoreProjectSelection();
                return;
            }

            Directory.CreateDirectory(Path.Combine(projectsRoot, name));

            suppressProjectChange = true;
            lstProjects.Items.Add(name);
            lstProjects.SelectedItem = name;
            suppressProjectChange = false;

            SaveProjectOrder(GetRealProjectItems());
            SwitchProject(name);
        }

        private void RenameProject()
        {
            string oldName = currentProject;
            string newName = Prompt("请输入新的项目名称：", oldName);
            if (string.IsNullOrWhiteSpace(newName) || newName.Trim() == oldName)
            {
                RestoreProjectSelection();
                return;
            }
            newName = newName.Trim();

            if (newName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            {
                MessageBox.Show("名称包含非法字符！");
                RestoreProjectSelection();
                return;
            }

            string oldDir = Path.Combine(projectsRoot, oldName);
            string newDir = Path.Combine(projectsRoot, newName);

            if (Directory.Exists(newDir))
            {
                MessageBox.Show("已有同名项目！");
                RestoreProjectSelection();
                return;
            }

            try
            {
                Directory.Move(oldDir, newDir);

                suppressProjectChange = true;
                int idx = lstProjects.Items.IndexOf(oldName);
                if (idx >= 0) lstProjects.Items[idx] = newName;
                lstProjects.SelectedItem = newName;
                suppressProjectChange = false;

                currentProject = newName;
                baseDir = newDir;
                orderFile = Path.Combine(baseDir, "sheet_order.txt");

                var order = LoadProjectOrder();
                int oi = order.IndexOf(oldName);
                if (oi >= 0) { order[oi] = newName; SaveProjectOrder(order); }

                // 项目改名后按新目录重新加载该项目的表头颜色
                LoadHeaderColors();
                ApplyHeaderColor();

                MessageBox.Show($"项目已重命名为【{newName}】");
            }
            catch (Exception ex)
            {
                MessageBox.Show("重命名失败：" + ex.Message);
                RestoreProjectSelection();
            }
        }

        private void DeleteProject()
        {
            string name = currentProject;
            if (MessageBox.Show($"确定删除项目【{name}】及其中所有表格数据？\n此操作不可恢复！",
                    "确认删除项目", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
            {
                RestoreProjectSelection();
                return;
            }

            try
            {
                string dir = Path.Combine(projectsRoot, name);
                if (Directory.Exists(dir)) Directory.Delete(dir, true);

                suppressProjectChange = true;
                int idx = lstProjects.Items.IndexOf(name);
                if (idx >= 0) lstProjects.Items.RemoveAt(idx);
                suppressProjectChange = false;

                var order = LoadProjectOrder();
                order.Remove(name);
                SaveProjectOrder(order);

                if (lstProjects.Items.Count == 0)
                {
                    Directory.CreateDirectory(Path.Combine(projectsRoot, "默认项目"));
                    suppressProjectChange = true;
                    lstProjects.Items.Add("默认项目");
                    lstProjects.SelectedItem = "默认项目";
                    suppressProjectChange = false;
                    SwitchProject("默认项目");
                }
                else
                {
                    suppressProjectChange = true;
                    lstProjects.SelectedIndex = 0;
                    suppressProjectChange = false;
                    SwitchProject(lstProjects.SelectedItem.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("删除失败：" + ex.Message);
                RestoreProjectSelection();
            }
        }

        private void SwitchProject(string name)
        {
            currentProject = name;
            baseDir = Path.Combine(projectsRoot, name);
            orderFile = Path.Combine(baseDir, "sheet_order.txt");
            if (!Directory.Exists(baseDir)) Directory.CreateDirectory(baseDir);

            // 表头颜色按项目 + 标签页独立：切换项目时重新加载该项目的颜色
            LoadHeaderColors();
            currentSheetName = null;
            ApplyHeaderColor();

            LoadAllSheets();
        }

        // ===== 按显示位置取列 =====
        private DataGridViewColumn ColumnAtDisplayIndex(int disp)
        {
            foreach (DataGridViewColumn c in dgv.Columns)
                if (c.DisplayIndex == disp) return c;
            return null;
        }

        // ===== 列拖动 =====
        private void Dgv_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;

            DataGridView.HitTestInfo hit = dgv.HitTest(e.X, e.Y);
            if (hit.Type != DataGridViewHitTestType.ColumnHeader || hit.ColumnIndex < 0) return;

            Rectangle hdr = dgv.GetCellDisplayRectangle(hit.ColumnIndex, -1, true);
            if (hdr.Width <= 0) return;
            if (e.X >= hdr.Right - 5 || e.X <= hdr.Left + 3) return;

            colDragIndex = hit.ColumnIndex;
            colDragStart = e.Location;
            isColDragging = false;
        }

        private void Dgv_MouseMove(object sender, MouseEventArgs e)
        {
            if (colDragIndex < 0) return;

            if (e.Button != MouseButtons.Left)
            {
                EndColumnDrag();
                return;
            }

            if (!isColDragging && Math.Abs(e.X - colDragStart.X) >= 5)
                isColDragging = true;

            if (!isColDragging) return;

            DataGridView.HitTestInfo hit = dgv.HitTest(e.X, e.Y);
            if (hit.ColumnIndex >= 0 && hit.Type != DataGridViewHitTestType.None && hit.ColumnIndex != colDragIndex)
            {
                DataGridViewColumn dragCol = dgv.Columns[colDragIndex];
                DataGridViewColumn targetCol = dgv.Columns[hit.ColumnIndex];
                if (dragCol.DisplayIndex != targetCol.DisplayIndex)
                {
                    dragCol.DisplayIndex = targetCol.DisplayIndex;
                    mergeCells.Clear();
                    cellFmts.Clear();
                    MarkDirty();
                    dgv.Invalidate();
                }
            }
        }

        private void Dgv_MouseUp(object sender, MouseEventArgs e)
        {
            if (colDragIndex >= 0) { EndColumnDrag(); return; }

            if (formatBrushActive && e.Button == MouseButtons.Left)
                ApplyLayoutBrush();
        }

        private void EndColumnDrag()
        {
            colDragIndex = -1;
            isColDragging = false;
            dgv.Invalidate();
        }

        // ===== 绘制 =====
        private void Dgv_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (e.ColumnIndex < 0) return;

            // ===== 表头 =====
            if (e.RowIndex == -1)
            {
                bool isDragged = isColDragging && e.ColumnIndex == colDragIndex;

                Color bg = isDragged ? Color.FromArgb(215, 235, 255)
                                     : GetHeaderColor(e.ColumnIndex);
                Color fg = isDragged ? Color.Black
                                     : HeaderForeColorFor(bg);

                using (SolidBrush b = new SolidBrush(bg))
                    e.Graphics.FillRectangle(b, e.CellBounds);

                using (Pen sep = new Pen(Color.FromArgb(165, 190, 228)))
                {
                    e.Graphics.DrawLine(sep, e.CellBounds.Right - 1, e.CellBounds.Top + 8,
                                             e.CellBounds.Right - 1, e.CellBounds.Bottom - 8);
                    e.Graphics.DrawLine(sep, e.CellBounds.Left, e.CellBounds.Bottom - 1,
                                             e.CellBounds.Right, e.CellBounds.Bottom - 1);
                }

                if (isDragged)
                {
                    using (Pen p = new Pen(Color.FromArgb(90, 150, 230), 2))
                        e.Graphics.DrawRectangle(p, e.CellBounds.X + 1, e.CellBounds.Y + 1,
                                                    e.CellBounds.Width - 3, e.CellBounds.Height - 3);

                    Rectangle textRect = new Rectangle(e.CellBounds.X, e.CellBounds.Y,
                                                       Math.Max(0, e.CellBounds.Width - 14), e.CellBounds.Height);
                    TextRenderer.DrawText(e.Graphics, Convert.ToString(e.FormattedValue) ?? "",
                        e.CellStyle.Font, textRect, fg,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);

                    int ax = e.CellBounds.Right - 14;
                    int ay = e.CellBounds.Top + e.CellBounds.Height / 2 - 2;
                    using (SolidBrush ab = new SolidBrush(Color.FromArgb(60, 110, 200)))
                        e.Graphics.FillPolygon(ab, new Point[] {
                            new Point(ax, ay), new Point(ax + 8, ay), new Point(ax + 4, ay + 5)
                        });
                }
                else
                {
                    TextRenderer.DrawText(e.Graphics, Convert.ToString(e.FormattedValue) ?? "",
                        e.CellStyle.Font, e.CellBounds, fg,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                }

                e.Handled = true;
                return;
            }

            // ===== 数据区：合并区域 =====
            MergeCell mc = FindMerge(e.ColumnIndex, e.RowIndex);
            if (mc != null)
            {
                DataGridViewCell curCell = dgv.Rows[e.RowIndex].Cells[e.ColumnIndex];
                bool sel = curCell.Selected;

                bool allSel = true;
                for (int rr = mc.RowStart; rr <= mc.RowEnd && allSel; rr++)
                {
                    foreach (string cn in mc.ColNames)
                    {
                        DataGridViewColumn col = dgv.Columns[cn];
                        if (col == null) continue;
                        if (!dgv.Rows[rr].Cells[col.Index].Selected) { allSel = false; break; }
                    }
                }

                CellFmt mfmt = GetCellFmt(e.RowIndex, e.ColumnIndex);

                Color bg = (allSel || sel)
                    ? Color.FromArgb(220, 234, 255)
                    : (mfmt != null && mfmt.Back.HasValue ? mfmt.Back.Value : Color.White);

                using (SolidBrush b = new SolidBrush(bg))
                    e.Graphics.FillRectangle(b, e.CellBounds);

                bool firstCol = dgv.Columns[e.ColumnIndex].Name == mc.ColNames[0];
                bool lastCol = dgv.Columns[e.ColumnIndex].Name == mc.ColNames[mc.ColNames.Count - 1];

                Color bc = allSel ? Color.FromArgb(70, 130, 220) : Color.FromArgb(185, 195, 215);
                float pw = allSel ? 2f : 1f;

                using (Pen p = new Pen(bc, pw))
                {
                    if (e.RowIndex == mc.RowStart)
                        e.Graphics.DrawLine(p, e.CellBounds.Left, e.CellBounds.Top + 1,
                                               e.CellBounds.Right, e.CellBounds.Top + 1);
                    if (e.RowIndex == mc.RowEnd)
                        e.Graphics.DrawLine(p, e.CellBounds.Left, e.CellBounds.Bottom - 1,
                                               e.CellBounds.Right, e.CellBounds.Bottom - 1);
                    if (firstCol)
                        e.Graphics.DrawLine(p, e.CellBounds.Left + 1, e.CellBounds.Top,
                                               e.CellBounds.Left + 1, e.CellBounds.Bottom);
                    if (lastCol)
                        e.Graphics.DrawLine(p, e.CellBounds.Right - 2, e.CellBounds.Top,
                                               e.CellBounds.Right - 2, e.CellBounds.Bottom);
                }

                int midRow = mc.RowStart + (mc.RowEnd - mc.RowStart) / 2;
                string midColName = mc.ColNames[mc.ColNames.Count / 2];
                int midColIndex = dgv.Columns[midColName].Index;

                if (e.RowIndex == midRow && e.ColumnIndex == midColIndex)
                {
                    int topColIndex = dgv.Columns[mc.ColNames[0]].Index;
                    string txt = Convert.ToString(dgv.Rows[mc.RowStart].Cells[topColIndex].Value) ?? "";

                    Color drawFore = (allSel || sel) ? Color.FromArgb(20, 40, 80) : Color.FromArgb(50, 55, 65);
                    Font drawFont = e.CellStyle.Font;

                    if (mfmt != null)
                    {
                        FontStyle st = FontStyle.Regular;
                        if (mfmt.Bold) st |= FontStyle.Bold;
                        if (mfmt.Italic) st |= FontStyle.Italic;
                        if (mfmt.Underline) st |= FontStyle.Underline;

                        drawFont = new Font(mfmt.FontName ?? e.CellStyle.Font.FontFamily.Name,
                                            mfmt.FontSize ?? e.CellStyle.Font.Size, st);
                        if (!(allSel || sel) && mfmt.Fore.HasValue) drawFore = mfmt.Fore.Value;
                    }

                    Rectangle r = new Rectangle(e.CellBounds.X + 4, e.CellBounds.Y,
                                                Math.Max(0, e.CellBounds.Width - 8), e.CellBounds.Height);
                    TextRenderer.DrawText(e.Graphics, txt, drawFont, r, drawFore,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);

                    if (drawFont != e.CellStyle.Font) drawFont.Dispose();
                }

                e.Handled = true;
                return;
            }

            // ===== 普通单元格 =====
            bool isCheck = dgv.Columns[e.ColumnIndex] is DataGridViewCheckBoxColumn;
            int disp = dgv.Columns[e.ColumnIndex].DisplayIndex;
            DataGridViewColumn nextCol = ColumnAtDisplayIndex(disp + 1);
            bool nextIsText = nextCol != null && !(nextCol is DataGridViewCheckBoxColumn);

            CellFmt fmt = GetCellFmt(e.RowIndex, e.ColumnIndex);
            if (fmt != null)
            {
                DataGridViewCell curCell = dgv.Rows[e.RowIndex].Cells[e.ColumnIndex];
                bool selected = curCell.Selected;

                Color back = selected
                    ? dgv.DefaultCellStyle.SelectionBackColor
                    : (fmt.Back ?? (e.RowIndex % 2 == 0 ? Color.White : dgv.AlternatingRowsDefaultCellStyle.BackColor));

                using (SolidBrush b = new SolidBrush(back))
                    e.Graphics.FillRectangle(b, e.CellBounds);

                if (!isCheck || nextIsText)
                {
                    using (Pen v = new Pen(Color.FromArgb(208, 218, 234)))
                        e.Graphics.DrawLine(v, e.CellBounds.Right - 1, e.CellBounds.Top,
                                               e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
                }

                if (isCheck)
                {
                    e.Paint(e.ClipBounds, DataGridViewPaintParts.ContentForeground
                                          | DataGridViewPaintParts.Focus
                                          | DataGridViewPaintParts.ErrorIcon);
                }
                else
                {
                    Color fore = selected
                        ? dgv.DefaultCellStyle.SelectionForeColor
                        : (fmt.Fore ?? dgv.DefaultCellStyle.ForeColor);

                    FontStyle style = FontStyle.Regular;
                    if (fmt.Bold) style |= FontStyle.Bold;
                    if (fmt.Italic) style |= FontStyle.Italic;
                    if (fmt.Underline) style |= FontStyle.Underline;

                    float fsz = fmt.FontSize ?? e.CellStyle.Font.Size;
                    Font f = new Font(fmt.FontName ?? e.CellStyle.Font.FontFamily.Name, fsz, style);

                    string txt = Convert.ToString(e.FormattedValue) ?? "";
                    Rectangle r = new Rectangle(e.CellBounds.X + 6, e.CellBounds.Y,
                                                Math.Max(0, e.CellBounds.Width - 12), e.CellBounds.Height);

                    TextFormatFlags flags = TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;
                    if (e.CellStyle.Alignment == DataGridViewContentAlignment.MiddleCenter) flags |= TextFormatFlags.HorizontalCenter;
                    else if (e.CellStyle.Alignment == DataGridViewContentAlignment.MiddleRight) flags |= TextFormatFlags.Right;
                    else flags |= TextFormatFlags.Left;

                    TextRenderer.DrawText(e.Graphics, txt, f, r, fore, flags);
                    f.Dispose();
                }

                e.Handled = true;
                return;
            }

            e.Paint(e.ClipBounds, DataGridViewPaintParts.All);

            if (!isCheck || nextIsText)
            {
                using (Pen v = new Pen(Color.FromArgb(208, 218, 234)))
                    e.Graphics.DrawLine(v, e.CellBounds.Right - 1, e.CellBounds.Top,
                                           e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
            }

            e.Handled = true;
        }

        // ===== 底部标签绘制 =====
        private void BottomTabControl_DrawItem(object sender, DrawItemEventArgs e)
        {
            TabPage page = bottomTabs.TabPages[e.Index];
            Rectangle rect = bottomTabs.GetTabRect(e.Index);
            bool isSelected = (bottomTabs.SelectedIndex == e.Index);
            bool isDraggingCurrent = (isDragging && e.Index == dragTabIndex);

            Color back = Color.FromArgb(237, 242, 250);
            Color fore = Color.FromArgb(92, 104, 128);
            if (isSelected) { back = Color.White; fore = Color.FromArgb(50, 110, 235); }
            if (isDraggingCurrent) { back = Color.FromArgb(215, 235, 255); fore = Color.FromArgb(30, 70, 150); }

            using (SolidBrush b = new SolidBrush(back)) e.Graphics.FillRectangle(b, rect);

            using (Pen borderPen = new Pen(
                       isDraggingCurrent ? Color.FromArgb(90, 150, 230) : Color.FromArgb(220, 226, 236),
                       isDraggingCurrent ? 2f : 1f))
                e.Graphics.DrawRectangle(borderPen, rect.X + 1, rect.Y + 1, rect.Width - 3, rect.Height - 3);

            if (isSelected)
            {
                using (SolidBrush accent = new SolidBrush(Color.FromArgb(50, 110, 235)))
                    e.Graphics.FillRectangle(accent, rect.X, rect.Y, rect.Width, 3);
            }

            TextRenderer.DrawText(e.Graphics, page.Text, bottomTabs.Font, rect, fore,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }

        private void Dgv_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (skipNextCellClick) { skipNextCellClick = false; return; }
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            string colName = dgv.Columns[e.ColumnIndex].Name;
            if (colName == "PublishDate" || dgv.Columns[e.ColumnIndex].HeaderText.Contains("日期"))
                ShowDatePicker(e.RowIndex, e.ColumnIndex);
        }

        // ===== 日期弹窗 =====
        private void ShowDatePicker(int rowIndex, int colIndex)
        {
            if (datePopup != null && !datePopup.IsDisposed)
            {
                datePopup.Close();
                datePopup = null;
            }

            PushUndo();

            Rectangle cellRect = dgv.GetCellDisplayRectangle(colIndex, rowIndex, false);
            DateTime currentDate = DateTime.Today;
            string existing = dgv.Rows[rowIndex].Cells[colIndex].Value?.ToString() ?? "";
            if (DateTime.TryParse(existing, out DateTime parsed)) currentDate = parsed;

            Form popup = new Form();
            datePopup = popup;

            popup.FormBorderStyle = FormBorderStyle.None;
            popup.StartPosition = FormStartPosition.Manual;
            popup.ShowInTaskbar = false;
            popup.TopMost = true;
            popup.Size = new Size(230, 190);

            DateTimePicker dtp = new DateTimePicker { Format = DateTimePickerFormat.Short, Value = currentDate, Dock = DockStyle.Top, Font = new Font("微软雅黑", 10F) };
            Button btnClear = new Button { Text = "清空日期", Dock = DockStyle.Bottom, Height = 28 };
            Button btnOk = new Button { Text = "确定选择", Dock = DockStyle.Bottom, Height = 30 };

            btnClear.Click += (s, ev) =>
            {
                dgv.Rows[rowIndex].Cells[colIndex].Value = "";
                MarkDirty();
                popup.Close();
            };
            btnOk.Click += (s, ev) =>
            {
                dgv.Rows[rowIndex].Cells[colIndex].Value = dtp.Value.ToString("yyyy-MM-dd");
                MarkDirty();
                popup.Close();
            };
            dtp.ValueChanged += (s, ev) =>
            {
                dgv.Rows[rowIndex].Cells[colIndex].Value = dtp.Value.ToString("yyyy-MM-dd");
                MarkDirty();
            };

            popup.Controls.Add(btnOk);
            popup.Controls.Add(btnClear);
            popup.Controls.Add(dtp);

            popup.Location = dgv.PointToScreen(new Point(cellRect.Left, cellRect.Bottom));

            popup.Shown += (s, ev) =>
            {
                dtp.Focus();
                SendKeys.Send("{F4}");
            };

            popup.Deactivate += (s, ev) => popup.Close();

            popup.KeyPreview = true;
            popup.KeyDown += (s, ev) => { if (ev.KeyCode == Keys.Escape) popup.Close(); };

            popup.FormClosed += (s, ev) => { if (datePopup == popup) datePopup = null; };

            popup.Show(this);
            popup.Activate();
        }

        private void BottomTabControl_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            for (int i = 0; i < bottomTabs.TabPages.Count; i++)
            {
                if (bottomTabs.TabPages[i].Tag?.ToString() == "__ADD__") continue;
                if (bottomTabs.GetTabRect(i).Contains(e.Location))
                {
                    dragTabIndex = i;
                    dragStartPoint = e.Location;
                    isDragging = false;
                    bottomTabs.Invalidate();
                    break;
                }
            }
        }

        private void BottomTabControl_MouseMove(object sender, MouseEventArgs e)
        {
            if (dragTabIndex < 0 || e.Button != MouseButtons.Left) return;
            if (!isDragging && Math.Abs(e.X - dragStartPoint.X) > 8)
            {
                isDragging = true;
                bottomTabs.Invalidate();
            }
            if (isDragging)
            {
                int targetIndex = -1;
                for (int i = 0; i < bottomTabs.TabPages.Count; i++)
                {
                    if (bottomTabs.TabPages[i].Tag?.ToString() == "__ADD__") continue;
                    if (bottomTabs.GetTabRect(i).Contains(e.Location)) { targetIndex = i; break; }
                }
                if (targetIndex >= 0 && targetIndex != dragTabIndex)
                {
                    TabPage selectedPage = bottomTabs.SelectedTab;
                    TabPage movedPage = bottomTabs.TabPages[dragTabIndex];

                    suppressTabLoad = true;
                    bottomTabs.TabPages.RemoveAt(dragTabIndex);
                    bottomTabs.TabPages.Insert(targetIndex, movedPage);
                    bottomTabs.SelectedTab = selectedPage;
                    suppressTabLoad = false;

                    dragTabIndex = targetIndex;
                    lastValidTabIndex = bottomTabs.SelectedIndex;
                    SaveSheetOrder();
                }
                bottomTabs.Invalidate();
            }
        }

        private void BottomTabControl_MouseUp(object sender, MouseEventArgs e)
        {
            dragTabIndex = -1;
            isDragging = false;
            bottomTabs.Invalidate();
        }

        private void SaveSheetOrder()
        {
            try
            {
                List<string> names = new List<string>();
                foreach (TabPage tp in bottomTabs.TabPages)
                    if (tp.Tag?.ToString() != "__ADD__") names.Add(tp.Text);
                File.WriteAllLines(orderFile, names, Encoding.UTF8);
            }
            catch { }
        }

        // ===== Excel 存取 =====
        private string GetSheetFile(string sheetName)
        {
            if (!Directory.Exists(baseDir)) Directory.CreateDirectory(baseDir);
            return Path.Combine(baseDir, sheetName + ".xlsx");
        }

        private void WriteSheetXlsx(string path)
        {
            dgv.EndEdit();
            var cols = ColumnsInDisplayOrder().ToList();

            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("数据");
                for (int i = 0; i < cols.Count; i++)
                {
                    var hc = ws.Cell(1, i + 1);
                    hc.Value = cols[i].HeaderText;
                    hc.Style.Font.Bold = true;
                }

                int r = 2;
                foreach (DataGridViewRow row in dgv.Rows)
                {
                    if (row.IsNewRow) continue;
                    for (int i = 0; i < cols.Count; i++)
                    {
                        var col = cols[i];
                        if (col is DataGridViewCheckBoxColumn)
                            ws.Cell(r, i + 1).Value = Convert.ToBoolean(row.Cells[col.Name].Value ?? false);
                        else
                            ws.Cell(r, i + 1).Value = row.Cells[col.Name].Value?.ToString() ?? "";
                    }
                    r++;
                }

                foreach (var m in mergeCells)
                {
                    int firstPos = -1, lastPos = -1;
                    for (int i = 0; i < cols.Count; i++)
                    {
                        if (cols[i].Name == m.ColNames[0] && firstPos < 0) firstPos = i;
                        if (cols[i].Name == m.ColNames[m.ColNames.Count - 1]) lastPos = i;
                    }
                    if (firstPos >= 0 && lastPos >= firstPos)
                        ws.Range(m.RowStart + 2, firstPos + 1, m.RowEnd + 2, lastPos + 1).Merge();
                }

                var meta = wb.Worksheets.Add("_meta");
                for (int i = 0; i < cols.Count; i++)
                {
                    meta.Cell(i + 1, 1).Value = cols[i].Name;
                    meta.Cell(i + 1, 2).Value = cols[i].HeaderText;
                    meta.Cell(i + 1, 3).Value = cols[i] is DataGridViewCheckBoxColumn ? 1 : 0;
                    meta.Cell(i + 1, 4).Value = cols[i].Width;
                }
                meta.Visibility = XLWorksheetVisibility.VeryHidden;

                var mg = wb.Worksheets.Add("_merge");
                int mr = 1;
                for (int i = 0; i < mergeCells.Count; i++)
                {
                    var m = mergeCells[i];
                    for (int k = 0; k < m.ColNames.Count; k++)
                    {
                        mg.Cell(mr, 1).Value = i;
                        mg.Cell(mr, 2).Value = m.RowStart;
                        mg.Cell(mr, 3).Value = m.RowEnd;
                        mg.Cell(mr, 4).Value = m.ColNames[k];
                        mr++;
                    }
                }
                mg.Visibility = XLWorksheetVisibility.VeryHidden;

                var fm = wb.Worksheets.Add("_fmt");
                int fr = 1;
                foreach (var kv in cellFmts)
                {
                    string[] parts = kv.Key.Split('|');
                    fm.Cell(fr, 1).Value = parts[0];
                    fm.Cell(fr, 2).Value = parts[1];
                    fm.Cell(fr, 3).Value = kv.Value.FontName ?? "";
                    fm.Cell(fr, 4).Value = kv.Value.FontSize.HasValue ? kv.Value.FontSize.Value.ToString("0.##") : "";
                    fm.Cell(fr, 5).Value = kv.Value.Bold ? 1 : 0;
                    fm.Cell(fr, 6).Value = kv.Value.Italic ? 1 : 0;
                    fm.Cell(fr, 7).Value = kv.Value.Underline ? 1 : 0;
                    fm.Cell(fr, 8).Value = kv.Value.Back.HasValue ? kv.Value.Back.Value.ToArgb().ToString() : "";
                    fm.Cell(fr, 9).Value = kv.Value.Fore.HasValue ? kv.Value.Fore.Value.ToArgb().ToString() : "";
                    fr++;
                }
                fm.Visibility = XLWorksheetVisibility.VeryHidden;

                wb.SaveAs(path);
            }
        }

        private bool ReadSheetXlsx(string path)
        {
            using (var wb = new XLWorkbook(path))
            {
                if (!wb.Worksheets.Contains("数据")) return false;

                var ws = wb.Worksheet("数据");
                dgv.Columns.Clear();
                dgv.Rows.Clear();
                mergeCells.Clear();
                cellFmts.Clear();

                if (wb.Worksheets.Contains("_meta"))
                {
                    var meta = wb.Worksheet("_meta");
                    int r = 1;
                    while (!meta.Cell(r, 1).IsEmpty())
                    {
                        string name = meta.Cell(r, 1).GetString();
                        string header = meta.Cell(r, 2).GetString();
                        bool isCheck = meta.Cell(r, 3).GetValue<int>() == 1;
                        int w = meta.Cell(r, 4).GetValue<int>();
                        AddColDef(name, header, isCheck, w);
                        r++;
                    }
                }

                if (dgv.Columns.Count == 0)
                {
                    int lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
                    for (int c = 1; c <= lastCol; c++)
                    {
                        string header = ws.Cell(1, c).GetString();
                        if (string.IsNullOrWhiteSpace(header)) header = "列" + c;
                        AddColDef("Xls_" + c, header, false, 120);
                    }
                }

                if (dgv.Columns.Count == 0) return false;

                int lastRow = ws.LastRowUsed()?.RowNumber() ?? 1;
                for (int r = 2; r <= lastRow; r++)
                {
                    List<object> vals = new List<object>();
                    for (int c = 0; c < dgv.Columns.Count; c++)
                    {
                        var cell = ws.Cell(r, c + 1);
                        if (dgv.Columns[c] is DataGridViewCheckBoxColumn)
                        {
                            bool b;
                            if (cell.DataType == XLDataType.Boolean) b = cell.GetBoolean();
                            else
                            {
                                string s = (cell.IsEmpty() ? "" : cell.GetFormattedString()).Trim();
                                b = s.Equals("True", StringComparison.OrdinalIgnoreCase) || s == "1" || s == "√" || s == "是";
                            }
                            vals.Add(b);
                        }
                        else
                        {
                            vals.Add(cell.IsEmpty() ? "" : cell.GetFormattedString());
                        }
                    }
                    dgv.Rows.Add(vals.ToArray());
                }

                if (wb.Worksheets.Contains("_merge"))
                {
                    var mg = wb.Worksheet("_merge");
                    var dict = new SortedDictionary<int, MergeCell>();
                    int r = 1;
                    while (!mg.Cell(r, 1).IsEmpty())
                    {
                        int gid = mg.Cell(r, 1).GetValue<int>();
                        MergeCell m;
                        if (!dict.TryGetValue(gid, out m))
                        {
                            m = new MergeCell
                            {
                                RowStart = mg.Cell(r, 2).GetValue<int>(),
                                RowEnd = mg.Cell(r, 3).GetValue<int>(),
                                ColNames = new List<string>()
                            };
                            dict[gid] = m;
                        }
                        m.ColNames.Add(mg.Cell(r, 4).GetString());
                        r++;
                    }
                    mergeCells.AddRange(dict.Values);
                }

                if (wb.Worksheets.Contains("_fmt"))
                {
                    var fm = wb.Worksheet("_fmt");
                    int fr = 1;
                    while (!fm.Cell(fr, 1).IsEmpty())
                    {
                        int rowIdx;
                        if (int.TryParse(fm.Cell(fr, 1).GetFormattedString(), out rowIdx))
                        {
                            string colName = fm.Cell(fr, 2).GetString();
                            var cf = new CellFmt();

                            string fn = fm.Cell(fr, 3).GetString();
                            if (!string.IsNullOrWhiteSpace(fn)) cf.FontName = fn;

                            float fsz;
                            if (float.TryParse(fm.Cell(fr, 4).GetFormattedString(), out fsz)) cf.FontSize = fsz;

                            cf.Bold = fm.Cell(fr, 5).GetFormattedString() == "1";
                            cf.Italic = fm.Cell(fr, 6).GetFormattedString() == "1";
                            cf.Underline = fm.Cell(fr, 7).GetFormattedString() == "1";

                            int argb;
                            if (int.TryParse(fm.Cell(fr, 8).GetFormattedString(), out argb)) cf.Back = Color.FromArgb(argb);
                            if (int.TryParse(fm.Cell(fr, 9).GetFormattedString(), out argb)) cf.Fore = Color.FromArgb(argb);

                            cellFmts[FmtKey(rowIdx, colName)] = cf;
                        }
                        fr++;
                    }
                }

                return true;
            }
        }

        private void LoadAllSheets()
        {
            bottomTabs.TabPages.Clear();

            string[] defaultSheets = { "A", "B", "C", "D", "E" };

            if (!Directory.Exists(baseDir)) Directory.CreateDirectory(baseDir);

            List<string> sheetNames = new List<string>();
            if (File.Exists(orderFile))
                sheetNames = File.ReadAllLines(orderFile, Encoding.UTF8)
                                 .Where(x => !string.IsNullOrWhiteSpace(x))
                                 .Distinct().ToList();

            // 自动识别项目目录里新增 / 手动复制进来的 xlsx
            foreach (var file in Directory.GetFiles(baseDir, "*.xlsx"))
            {
                string name = Path.GetFileNameWithoutExtension(file);
                if (!sheetNames.Contains(name)) sheetNames.Add(name);
            }

            // 既没有记录也没有文件 → 统一给默认 A~E
            if (sheetNames.Count == 0) sheetNames = defaultSheets.ToList();

            foreach (var name in sheetNames) CreateSheetTab(name);

            TabPage addTab = new TabPage("  +  ") { Tag = "__ADD__" };
            bottomTabs.TabPages.Add(addTab);

            // 把识别结果写回 sheet_order.txt（顺序 / 新增页都统一）
            SaveSheetOrder();

            if (bottomTabs.TabPages.Count > 1)
            {
                bottomTabs.SelectedIndex = 0;
                lastValidTabIndex = 0;
                LoadSheetIntoGrid(bottomTabs.TabPages[0].Text);
            }
        }

        private void CreateSheetTab(string name)
        {
            TabPage tp = new TabPage(name) { Tag = "SHEET" };
            int addIdx = bottomTabs.TabPages.Count;
            if (addIdx > 0 && bottomTabs.TabPages[addIdx - 1].Tag?.ToString() == "__ADD__") addIdx--;
            bottomTabs.TabPages.Insert(addIdx, tp);
        }

        private void LoadSheetIntoGrid(string sheetName)
        {
            if (isLoadingSheet) return;
            isLoadingSheet = true;
            currentSheetName = sheetName;

            try
            {
                string path = GetSheetFile(sheetName);
                bool ok = false;
                if (File.Exists(path))
                {
                    try { ok = ReadSheetXlsx(path); }
                    catch { ok = false; }
                }

                if (!ok)
                {
                    mergeCells.Clear();
                    cellFmts.Clear();
                    dgv.Columns.Clear();
                    SetupDefaultColumns();
                    dgv.Rows.Clear();
                    for (int i = 0; i < 30; i++) AddNewRow();
                }
            }
            finally
            {
                isLoadingSheet = false;
                isDirty = false;
                UpdateTitle();
                undoStack.Clear();
                redoStack.Clear();
                UpdateFormatBarFromSelection();

                // 切表后按当前标签页刷新表头颜色
                ApplyHeaderColor();
            }
        }

        private void SaveCurrentSheet()
        {
            string name = bottomTabs.SelectedTab?.Text ?? "默认表";
            string path = GetSheetFile(name);
            try
            {
                WriteSheetXlsx(path);
                isDirty = false;
                UpdateTitle();
                MessageBox.Show($"当前工作表【{name}】保存成功！\n{path}");
            }
            catch (Exception ex) { MessageBox.Show("保存失败：" + ex.Message); }
        }

        private void ExportExcel()
        {
            using (SaveFileDialog sfd = new SaveFileDialog { Filter = "Excel 工作簿|*.xlsx", FileName = (bottomTabs.SelectedTab?.Text ?? "导出") + ".xlsx" })
            {
                if (sfd.ShowDialog() != DialogResult.OK) return;
                try
                {
                    WriteSheetXlsx(sfd.FileName);
                    MessageBox.Show("导出 Excel 成功！");
                }
                catch (Exception ex) { MessageBox.Show("导出失败：" + ex.Message); }
            }
        }

        private void ImportExcel()
        {
            using (OpenFileDialog ofd = new OpenFileDialog { Filter = "Excel 工作簿|*.xlsx", Title = "导入 Excel" })
            {
                if (ofd.ShowDialog() != DialogResult.OK) return;
                try
                {
                    dgv.EndEdit();
                    bool ok = ReadSheetXlsx(ofd.FileName);
                    if (!ok) { MessageBox.Show("这个 Excel 里没有可读的数据表！"); return; }

                    string name = bottomTabs.SelectedTab?.Text;
                    if (!string.IsNullOrEmpty(name)) WriteSheetXlsx(GetSheetFile(name));

                    isDirty = false;
                    UpdateTitle();
                    dgv.Invalidate();
                    UpdateFormatBarFromSelection();
                    MessageBox.Show($"导入完成，共 {dgv.Rows.Count} 行。");
                }
                catch (Exception ex) { MessageBox.Show("导入失败：" + ex.Message); }
            }
        }

        // ===== 默认列（已去掉「分类」） =====
        private void SetupDefaultColumns()
        {
            dgv.Columns.Clear();
            AddColDef("Index", "序号", false, 60);
            AddColDef("VideoName", "视频名称", false, 350);
            AddColDef("IsProduced", "制作完成", true, 75);
            AddColDef("IsPublished", "发布", true, 60);
            AddColDef("XHS", "小红书", true, 65);
            AddColDef("Bili", "B站", true, 60);
            AddColDef("VideoAccount", "视频号", true, 65);
            AddColDef("OfficialAccount", "公众号", true, 65);
            AddColDef("PublishDate", "发布日期", false, 100);
        }

        private void AddColDef(string name, string header, bool isCheckBox, int width)
        {
            DataGridViewColumn col = isCheckBox ? (DataGridViewColumn)new DataGridViewCheckBoxColumn() : new DataGridViewTextBoxColumn();
            col.Name = name;
            col.HeaderText = header;
            col.Width = width;
            col.SortMode = DataGridViewColumnSortMode.NotSortable;
            col.DefaultCellStyle.Font = new Font("微软雅黑", 9F);
            col.DefaultCellStyle.Alignment = (isCheckBox || name == "Index" || name == "PublishDate")
                ? DataGridViewContentAlignment.MiddleCenter : DataGridViewContentAlignment.MiddleLeft;
            dgv.Columns.Add(col);
        }

        private void AddNewColumn()
        {
            string colName = Prompt("请输入新列的标题（例如：抖音）：", "新增列");
            if (string.IsNullOrWhiteSpace(colName)) return;
            var dr = MessageBox.Show("这一列要作为【勾选框】吗？\n是=勾选框\n否=普通文字列", "列类型", MessageBoxButtons.YesNoCancel);
            if (dr == DialogResult.Cancel) return;
            bool isCheck = (dr == DialogResult.Yes);

            PushUndo();

            string internalName = "Col_" + DateTime.Now.Ticks;
            AddColDef(internalName, colName, isCheck, isCheck ? 70 : 110);
            if (!string.IsNullOrEmpty(currentSheetName))
            {
                colHeaderColors[currentSheetName + "|" + internalName] = CurrentSheetHeaderColor;
                SaveHeaderColors();
            }

            foreach (DataGridViewRow row in dgv.Rows)
                row.Cells[internalName].Value = isCheck ? (object)false : "";
            MarkDirty();
        }

        private void RenameColumn()
        {
            if (dgv.CurrentCell == null) { MessageBox.Show("请先点击任意一个单元格选中该列！"); return; }
            int colIndex = dgv.CurrentCell.ColumnIndex;
            string newHeader = Prompt("请输入新的列名：", dgv.Columns[colIndex].HeaderText);
            if (!string.IsNullOrWhiteSpace(newHeader))
            {
                PushUndo();
                dgv.Columns[colIndex].HeaderText = newHeader;
                MarkDirty();
            }
        }

        private void RenameColumnAt(int colIndex)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return;

            string oldHeader = dgv.Columns[colIndex].HeaderText;
            string newHeader = Prompt("请输入新的列名：", oldHeader);
            if (string.IsNullOrWhiteSpace(newHeader) || newHeader == oldHeader) return;

            PushUndo();
            dgv.Columns[colIndex].HeaderText = newHeader;
            MarkDirty();
        }

        // 在所有列最后追加「发布日期」列（日期选择）
        private void AddPublishDateColumn()
        {
            foreach (DataGridViewColumn c in dgv.Columns)
            {
                if (c.Name == "PublishDate" || c.HeaderText == "发布日期")
                {
                    MessageBox.Show("当前表已经有「发布日期」列了。");
                    return;
                }
            }

            PushUndo();

            string internalName = "PublishDate_" + DateTime.Now.Ticks;
            AddColDef(internalName, "发布日期", false, 100);
            if (!string.IsNullOrEmpty(currentSheetName))
            {
                colHeaderColors[currentSheetName + "|" + internalName] = CurrentSheetHeaderColor;
                SaveHeaderColors();
            }

            DataGridViewColumn newCol = dgv.Columns[internalName];
            newCol.DisplayIndex = dgv.Columns.Count - 1;
            newCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            foreach (DataGridViewRow row in dgv.Rows)
                row.Cells[internalName].Value = "";

            MarkDirty();
            dgv.Invalidate();
        }

        private string Prompt(string text, string title)
        {
            return Prompt(text, title, "");
        }

        private string Prompt(string text, string title, string defaultValue)
        {
            using (Form prompt = new Form { Width = 400, Height = 160, Text = title, StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog })
            {
                Label lbl = new Label { Left = 20, Top = 20, Text = text, AutoSize = true };
                TextBox txt = new TextBox { Left = 20, Top = 45, Width = 340, Text = defaultValue ?? "" };
                Button btnOk = new Button { Text = "确定", Left = 200, Width = 80, Top = 80, DialogResult = DialogResult.OK };
                Button btnCancel = new Button { Text = "取消", Left = 280, Width = 80, Top = 80, DialogResult = DialogResult.Cancel };
                prompt.Controls.AddRange(new Control[] { lbl, txt, btnOk, btnCancel });
                prompt.AcceptButton = btnOk; prompt.CancelButton = btnCancel;
                return prompt.ShowDialog() == DialogResult.OK ? txt.Text.Trim() : "";
            }
        }

        private void AddNewRow()
        {
            List<object> values = new List<object>();
            foreach (DataGridViewColumn col in dgv.Columns)
            {
                if (col is DataGridViewCheckBoxColumn) values.Add(false);
                else values.Add("");
            }
            dgv.Rows.Add(values.ToArray());
            MarkDirty();
        }

        // 在指定行的上/下方插入一行
        private void InsertRowAt(int rowIndex, bool above)
        {
            dgv.EndEdit();
            if (rowIndex < 0) rowIndex = 0;

            int at = above ? rowIndex : rowIndex + 1;
            at = Math.Max(0, Math.Min(at, dgv.Rows.Count));

            PushUndo();

            List<object> values = new List<object>();
            foreach (DataGridViewColumn col in dgv.Columns)
                values.Add(col is DataGridViewCheckBoxColumn ? (object)false : "");

            dgv.Rows.Insert(at, values.ToArray());

            foreach (var m in mergeCells)
            {
                if (m.RowStart >= at) { m.RowStart++; m.RowEnd++; }
                else if (m.RowEnd >= at) { m.RowEnd++; }
            }

            var newFmts = new Dictionary<string, CellFmt>();
            foreach (var kv in cellFmts)
            {
                string[] parts = kv.Key.Split('|');
                int r;
                if (parts.Length == 2 && int.TryParse(parts[0], out r))
                {
                    if (r >= at) r++;
                    newFmts[FmtKey(r, parts[1])] = kv.Value;
                }
            }
            cellFmts.Clear();
            foreach (var kv in newFmts) cellFmts[kv.Key] = kv.Value;

            MarkDirty();
            dgv.Invalidate();
        }

        // 工具栏「新增行」：询问数量，默认 1
        private void AddNewRowsWithPrompt()
        {
            string s = Prompt("要新增多少行？（默认 1）", "新增行", "1");
            if (string.IsNullOrWhiteSpace(s)) return;

            int n;
            if (!int.TryParse(s.Trim(), out n) || n <= 0)
            {
                MessageBox.Show("请输入大于 0 的整数。");
                return;
            }
            if (n > 5000) n = 5000;

            PushUndo();
            for (int i = 0; i < n; i++) AddNewRow();
            dgv.Invalidate();
        }

        // 工具栏「+ 新增平台/列」：询问数量（默认 1）+ 类型，自动命名 新列1、新列2…
        private void AddNewColumnsWithPrompt()
        {
            string s = Prompt("要新增多少列？（默认 1）", "新增平台/列", "1");
            if (string.IsNullOrWhiteSpace(s)) return;

            int n;
            if (!int.TryParse(s.Trim(), out n) || n <= 0)
            {
                MessageBox.Show("请输入大于 0 的整数。");
                return;
            }
            if (n > 50) n = 50;

            var dr = MessageBox.Show("新增的列要作为【勾选框】吗？\n是=勾选框\n否=普通文字列",
                "列类型", MessageBoxButtons.YesNoCancel);
            if (dr == DialogResult.Cancel) return;
            bool isCheck = (dr == DialogResult.Yes);

            PushUndo();

            int startNo = 1;
            foreach (DataGridViewColumn c in dgv.Columns)
            {
                string ht = c.HeaderText ?? "";
                if (ht.StartsWith("新列") && int.TryParse(ht.Substring(2), out int no) && no >= startNo)
                    startNo = no + 1;
            }

            for (int i = 0; i < n; i++)
            {
                string header = "新列" + (startNo + i);
                string internalName = "Col_" + DateTime.Now.Ticks + "_" + i;
                AddColDef(internalName, header, isCheck, isCheck ? 70 : 110);

                // 新增列表头颜色 = 当前标签页的整条默认色
                if (!string.IsNullOrEmpty(currentSheetName))
                    colHeaderColors[currentSheetName + "|" + internalName] = CurrentSheetHeaderColor;

                foreach (DataGridViewRow row in dgv.Rows)
                    row.Cells[internalName].Value = isCheck ? (object)false : "";
            }

            SaveHeaderColors();
            MarkDirty();
            dgv.Invalidate();
        }

        private void DeleteSelectedRows()
        {
            var rows = GetSelectedRows();
            if (rows.Count == 0) { MessageBox.Show("请先选中要删除的行！"); return; }

            PushUndo();

            dgv.EndEdit();
            foreach (int r in rows.OrderByDescending(x => x))
            {
                if (r >= 0 && r < dgv.Rows.Count && !dgv.Rows[r].IsNewRow)
                    dgv.Rows.RemoveAt(r);
            }

            mergeCells.Clear();
            cellFmts.Clear();
            MarkDirty();
        }

        // 只对当前选中的单元格打钩/取消（选区里没有勾选列则不动）
        private void SetCheckForSelection(bool value, bool allColumns = false)
        {
            var cells = dgv.SelectedCells.Cast<DataGridViewCell>()
                            .Where(c => c.RowIndex >= 0 && c.ColumnIndex >= 0).ToList();
            if (cells.Count == 0 && dgv.CurrentCell != null && dgv.CurrentCell.RowIndex >= 0)
                cells.Add(dgv.CurrentCell);
            if (cells.Count == 0) return;

            if (!allColumns)
            {
                if (headerMenuCol < 0 || headerMenuCol >= dgv.Columns.Count) return;
                if (!(dgv.Columns[headerMenuCol] is DataGridViewCheckBoxColumn)) return;
            }

            PushUndo();
            dgv.EndEdit();

            foreach (var c in cells)
            {
                // 只处理勾选列
                if (!(dgv.Columns[c.ColumnIndex] is DataGridViewCheckBoxColumn)) continue;
                // 本列模式：只处理指定那一列
                if (!allColumns && c.ColumnIndex != headerMenuCol) continue;

                dgv.Rows[c.RowIndex].Cells[c.ColumnIndex].Value = value;
            }

            MarkDirty();
            dgv.Invalidate();
        }

        private void InsertColumnAt(int colIndex, bool before)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return;

            int targetDisplay = dgv.Columns[colIndex].DisplayIndex + (before ? 0 : 1);

            string colName = Prompt("请输入新列的标题（例如：抖音）：", before ? "在前插入列" : "在后插入列");
            if (string.IsNullOrWhiteSpace(colName)) return;

            var dr = MessageBox.Show("这一列要作为【勾选框】吗？\n是=勾选框\n否=普通文字列", "列类型", MessageBoxButtons.YesNoCancel);
            if (dr == DialogResult.Cancel) return;
            bool isCheck = (dr == DialogResult.Yes);

            PushUndo();

            string internalName = "Col_" + DateTime.Now.Ticks;
            AddColDef(internalName, colName, isCheck, isCheck ? 70 : 110);
            if (!string.IsNullOrEmpty(currentSheetName))
            {
                colHeaderColors[currentSheetName + "|" + internalName] = CurrentSheetHeaderColor;
                SaveHeaderColors();
            }

            DataGridViewColumn newCol = dgv.Columns[internalName];
            int maxIdx = dgv.Columns.Count - 1;
            newCol.DisplayIndex = Math.Max(0, Math.Min(maxIdx, targetDisplay));

            foreach (DataGridViewRow row in dgv.Rows)
                row.Cells[internalName].Value = isCheck ? (object)false : "";

            MarkDirty();
            dgv.Invalidate();
        }

        private void DeleteColumn(int colIndex)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return;
            if (dgv.Columns.Count <= 1) { MessageBox.Show("至少保留一列！"); return; }

            string header = dgv.Columns[colIndex].HeaderText;
            string colName = dgv.Columns[colIndex].Name;

            if (MessageBox.Show($"确定删除列【{header}】？", "确认", MessageBoxButtons.YesNo) != DialogResult.Yes) return;

            PushUndo();

            dgv.EndEdit();
            dgv.Columns.RemoveAt(colIndex);
            mergeCells.RemoveAll(m => m.ColNames.Contains(colName));
            foreach (var k in cellFmts.Keys.Where(k => k.EndsWith("|" + colName)).ToList())
                cellFmts.Remove(k);

            // 同步清掉该列在当前标签页的颜色记录
            if (!string.IsNullOrEmpty(currentSheetName))
            {
                if (colHeaderColors.Remove(currentSheetName + "|" + colName))
                    SaveHeaderColors();
            }

            MarkDirty();
            dgv.Invalidate();
        }

        private void SortByColumn(int colIndex, bool ascending)
        {
            if (colIndex < 0 || colIndex >= dgv.Columns.Count) return;
            if (dgv.Columns[colIndex] is DataGridViewCheckBoxColumn) return;

            dgv.EndEdit();

            int n = dgv.Columns.Count;
            List<object[]> rows = new List<object[]>();
            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (r.IsNewRow) continue;
                object[] vals = new object[n];
                for (int i = 0; i < n; i++)
                    vals[i] = r.Cells[i].Value;
                rows.Add(vals);
            }
            if (rows.Count == 0) return;

            bool allNum = true, allDate = true, hasValue = false;
            foreach (var v in rows)
            {
                string s = (Convert.ToString(v[colIndex]) ?? "").Trim();
                if (s == "") continue;
                hasValue = true;
                double d;
                if (!double.TryParse(s, out d)) allNum = false;
                DateTime t;
                if (!DateTime.TryParse(s, out t)) allDate = false;
            }
            int kind = !hasValue ? 0 : (allNum ? 1 : (allDate ? 2 : 0));

            Func<object[], object> keyOf = v =>
            {
                string s = (Convert.ToString(v[colIndex]) ?? "").Trim();
                if (s == "") return null;
                if (kind == 1) { double d; return double.TryParse(s, out d) ? (object)d : null; }
                if (kind == 2) { DateTime t; return DateTime.TryParse(s, out t) ? (object)t : null; }
                return s;
            };

            Comparer<object> cmp = Comparer<object>.Create((x, y) =>
            {
                if (x == null && y == null) return 0;
                if (x == null) return 1;
                if (y == null) return -1;
                int r = (kind == 0)
                    ? string.Compare(x.ToString(), y.ToString(), StringComparison.CurrentCultureIgnoreCase)
                    : ((IComparable)x).CompareTo(y);
                return ascending ? r : -r;
            });

            var sorted = rows
                .OrderBy(v => keyOf(v) == null ? 1 : 0)
                .ThenBy(v => keyOf(v), cmp)
                .ToList();

            PushUndo();

            dgv.Rows.Clear();
            foreach (var v in sorted) dgv.Rows.Add(v);

            mergeCells.Clear();
            cellFmts.Clear();
            MarkDirty();
            dgv.Invalidate();
        }

        private void ResetCurrentTemplate()
        {
            if (MessageBox.Show("确定要重置当前表吗？\n当前表的所有内容都会被清空为 30 行空白！",
                    "确认重置", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;

            PushUndo();

            mergeCells.Clear();
            cellFmts.Clear();
            SetupDefaultColumns();
            dgv.Rows.Clear();
            for (int i = 0; i < 30; i++) AddNewRow();
            MarkDirty();
            UpdateFormatBarFromSelection();
            MessageBox.Show("已重置当前表为 30 行空白表格，发布日期已留空！");
        }

        private IEnumerable<DataGridViewColumn> ColumnsInDisplayOrder()
            => dgv.Columns.Cast<DataGridViewColumn>().OrderBy(c => c.DisplayIndex);

        private void AddNewSheet()
        {
            string name = Prompt("请输入新工作表名称：", "新建工作表");
            if (string.IsNullOrWhiteSpace(name)) return;
            if (bottomTabs.TabPages.Cast<TabPage>().Any(tp => tp.Text == name)) { MessageBox.Show("已有同名工作表！"); return; }

            if (!SaveCurrentSheetSilently()) return;

            int addIdx = bottomTabs.TabPages.Count - 1;
            TabPage newTab = new TabPage(name) { Tag = "SHEET" };
            bottomTabs.TabPages.Insert(addIdx, newTab);

            bottomTabs.SelectedTab = newTab;
            lastValidTabIndex = bottomTabs.SelectedIndex;
            mergeCells.Clear();
            cellFmts.Clear();
            SetupDefaultColumns();
            dgv.Rows.Clear();
            for (int i = 0; i < 30; i++) AddNewRow();
            isDirty = false;
            UpdateTitle();
            undoStack.Clear();
            redoStack.Clear();
            SaveSheetOrder();
        }

        // 复制当前工作表副本（新标签名：原表名 副本 / 副本2 / 副本3 …）
        private void DuplicateCurrentSheet()
        {
            if (bottomTabs.SelectedTab == null || bottomTabs.SelectedTab.Tag?.ToString() == "__ADD__") return;

            string srcName = bottomTabs.SelectedTab.Text;
            string newName = srcName + " 副本";
            int no = 2;
            while (bottomTabs.TabPages.Cast<TabPage>().Any(tp => tp.Text == newName))
                newName = srcName + " 副本" + (no++);

            try
            {
                // 先把当前表写盘，保证副本数据是最新的
                WriteSheetXlsx(GetSheetFile(srcName));

                string srcFile = GetSheetFile(srcName);
                string dstFile = GetSheetFile(newName);
                if (File.Exists(srcFile))
                    File.Copy(srcFile, dstFile, true);
                else
                    WriteSheetXlsx(dstFile);

                // 表头颜色记录也复制一份给新标签页
                Color sc;
                if (sheetHeaderColors.TryGetValue(srcName, out sc))
                    sheetHeaderColors[newName] = sc;
                foreach (var kv in colHeaderColors.Where(kv => kv.Key.StartsWith(srcName + "|")).ToList())
                    colHeaderColors[newName + "|" + kv.Key.Substring(srcName.Length + 1)] = kv.Value;
                SaveHeaderColors();

                int insertAt = bottomTabs.TabPages.IndexOf(bottomTabs.SelectedTab) + 1;
                TabPage newTab = new TabPage(newName) { Tag = "SHEET" };
                bottomTabs.TabPages.Insert(insertAt, newTab);

                bottomTabs.SelectedTab = newTab;
                lastValidTabIndex = bottomTabs.SelectedIndex;
                LoadSheetIntoGrid(newName);
                SaveSheetOrder();
            }
            catch (Exception ex)
            {
                MessageBox.Show("复制副本失败：" + ex.Message);
            }
        }

        private void RenameCurrentSheet()
        {
            if (bottomTabs.SelectedTab == null || bottomTabs.SelectedTab.Tag?.ToString() == "__ADD__") return;
            string oldName = bottomTabs.SelectedTab.Text;
            string newName = Prompt("请输入新的工作表名称：", oldName);
            if (string.IsNullOrWhiteSpace(newName) || newName == oldName) return;

            try
            {
                WriteSheetXlsx(GetSheetFile(oldName));
                string oldFile = GetSheetFile(oldName), newFile = GetSheetFile(newName);
                if (File.Exists(oldFile) && !File.Exists(newFile)) File.Move(oldFile, newFile);
                bottomTabs.SelectedTab.Text = newName;
                currentSheetName = newName;
                isDirty = false;
                UpdateTitle();

                // 表头颜色记录随表名一起改名
                Color sc;
                if (sheetHeaderColors.TryGetValue(oldName, out sc))
                {
                    sheetHeaderColors.Remove(oldName);
                    sheetHeaderColors[newName] = sc;
                }
                foreach (var kv in colHeaderColors.Where(kv => kv.Key.StartsWith(oldName + "|")).ToList())
                {
                    colHeaderColors.Remove(kv.Key);
                    colHeaderColors[newName + "|" + kv.Key.Substring(oldName.Length + 1)] = kv.Value;
                }
                SaveHeaderColors();

                ApplyHeaderColor();
                SaveSheetOrder();
            }
            catch (Exception ex) { MessageBox.Show("重命名失败：" + ex.Message); }
        }

        private void DeleteCurrentSheet()
        {
            if (bottomTabs.TabPages.Count <= 2) { MessageBox.Show("至少保留一个工作表！"); return; }
            if (bottomTabs.SelectedTab == null || bottomTabs.SelectedTab.Tag?.ToString() == "__ADD__") return;
            string name = bottomTabs.SelectedTab.Text;
            if (MessageBox.Show($"确定删除工作表【{name}】及数据？", "确认", MessageBoxButtons.YesNo) != DialogResult.Yes) return;

            try
            {
                string file = GetSheetFile(name);
                if (File.Exists(file)) File.Delete(file);

                // 清掉该标签页的颜色记录
                sheetHeaderColors.Remove(name);
                foreach (var k in colHeaderColors.Keys.Where(k => k.StartsWith(name + "|")).ToList())
                    colHeaderColors.Remove(k);
                SaveHeaderColors();

                int idx = bottomTabs.SelectedIndex;
                bottomTabs.TabPages.RemoveAt(idx);
                bottomTabs.SelectedIndex = idx > 0 ? idx - 1 : 0;
                lastValidTabIndex = bottomTabs.SelectedIndex;
                isDirty = false;
                UpdateTitle();
                SaveSheetOrder();
            }
            catch (Exception ex) { MessageBox.Show("删除失败：" + ex.Message); }
        }
    }
}