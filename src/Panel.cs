using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace FormatPresets
{
    public sealed class PresetPanel : Form
    {
        readonly Store store;
        PresetFile file;
        readonly object fixedApp;
        readonly ListBox presets = new ListBox();
        readonly ComboBox hosts = new ComboBox();
        readonly ComboBox scope = new ComboBox();
        readonly Label target = new Label();
        readonly Label result = new Label();
        readonly Label defaultLabel = new Label();
        readonly TextBox name = Box(290);
        readonly TextBox fontName = Box(160);
        readonly NumericUpDown fontSize = Number(1, 409, 12);
        readonly NumericUpDown rowHeight = Number(0, 409, 26);
        readonly NumericUpDown columnWidth = Number(0, 255, 16);
        readonly ComboBox horizontal = new ComboBox();
        readonly ComboBox vertical = new ComboBox();
        readonly ComboBox boldMode = new ComboBox();
        readonly ComboBox wrapMode = new ComboBox();
        readonly CheckBox useFont = Check("字体", true);
        readonly CheckBox useSize = Check("字号（磅）", true);
        readonly CheckBox useRow = Check("行高（磅）", true);
        readonly CheckBox useColumn = Check("列宽（字符）", true);
        readonly CheckBox captureLayout = Check("读取时记录各行、各列的不同尺寸", false);
        readonly CheckBox deleteOrphan = Check("删除孤立行（上下都是空行的行块）", false);
        readonly CheckBox deleteBlankRows = Check("同时删除空白行（连空白行一起删，不留空行）", false);
        readonly NumericUpDown maxOrphanRows = Number(1, 100, 3);
        readonly Label layoutLabel = new Label();
        RoundedButton undoButton;
        double[] rowPattern, columnPattern;
        string editingId;
        bool loading;
        readonly Timer timer = new Timer { Interval = 1500 };
        static readonly int[] H = {1, -4131, -4108, -4152, -4130, -4117, 5, 7};
        static readonly int[] V = {-4160, -4108, -4107, -4130, -4117};
        static readonly string[] HNames = { "常规", "靠左", "居中", "靠右", "两端对齐", "分散对齐", "填充", "跨列居中" };
        static readonly string[] VNames = { "靠上", "居中", "靠下", "两端对齐", "分散对齐" };

        public PresetPanel(object app, Store data)
        {
            fixedApp = app; store = data;
            Text = "格式预设设置 · WPS 表格 " + global::ProductVersion.DisplayVersion;
            Font = new Font("Microsoft YaHei UI", 9.5F);
            BackColor = Wps.Window;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(640, 540); MinimumSize = new Size(640, 540);
            AutoScaleMode = AutoScaleMode.Dpi;
            try { file = store.Load(); }
            catch (Exception e) { throw new InvalidDataException("本地预设无法读取。请先备份并检查：\n" + store.PathName + "\n可从同目录 presets.json.bak 恢复。\n" + e.Message, e); }
            Build();
            Bind(file.DefaultId);
            RefreshHosts();
            timer.Tick += delegate { UpdateTarget(); if (undoButton != null) undoButton.Enabled = UndoManager.CanUndo; }; timer.Start();
            FormClosed += delegate { timer.Stop(); timer.Dispose(); };
        }
        static CheckBox Check(string text, bool value) { return new CheckBox { Text = text, Checked = value, AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Wps.Text, Margin = new Padding(2, 6, 3, 3) }; }
        static NumericUpDown Number(decimal min, decimal max, decimal value) { return new NumericUpDown { Minimum = min, Maximum = max, Value = value, DecimalPlaces = 2, Width = 150, BorderStyle = BorderStyle.FixedSingle, ForeColor = Wps.Text }; }
        static TextBox Box(int width) { return new TextBox { Width = width, BorderStyle = BorderStyle.FixedSingle, ForeColor = Wps.Text, BackColor = Wps.Card }; }
        static Label Field(string text) { return new Label { Text = text, AutoSize = true, ForeColor = Wps.Text, Margin = new Padding(2, 7, 3, 3) }; }
        static RoundedButton Button(string text, Action action) { return Button(text, action, false); }
        static RoundedButton Button(string text, Action action, bool primary)
        {
            var b = new RoundedButton { Text = text, Primary = primary, Height = primary ? 36 : 30, AutoSize = false, Margin = new Padding(0, 3, 8, 3), Font = new Font("Microsoft YaHei UI", primary ? 10.5F : 9.5F, primary ? FontStyle.Bold : FontStyle.Regular) };
            b.Width = TextRenderer.MeasureText(text, b.Font).Width + (primary ? 40 : 28);
            b.Click += delegate { try { action(); } catch (Exception e) { MessageBox.Show(e.Message, "表格格式预设", MessageBoxButtons.OK, MessageBoxIcon.Information); } };
            return b;
        }
        static void SetupCombo(ComboBox combo)
        {
            combo.DropDownStyle = ComboBoxStyle.DropDownList; combo.FlatStyle = FlatStyle.Flat;
            combo.BackColor = Wps.Card; combo.ForeColor = Wps.Text;
            combo.DrawMode = DrawMode.OwnerDrawFixed; combo.ItemHeight = 22;
            combo.DrawItem += delegate(object sender, DrawItemEventArgs e) {
                bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
                using (var b = new SolidBrush(selected ? Wps.Hover : Wps.Card)) e.Graphics.FillRectangle(b, e.Bounds);
                string text = e.Index >= 0 ? Convert.ToString(combo.Items[e.Index]) : combo.Text;
                TextRenderer.DrawText(e.Graphics, text, e.Font, e.Bounds, selected ? Wps.Accent : Wps.Text, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            };
        }
        void Build()
        {
            SetupCombo(hosts); SetupCombo(scope); SetupCombo(horizontal); SetupCombo(vertical); SetupCombo(boldMode); SetupCombo(wrapMode);
            ShowIcon = false; Icon = null;
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, BackColor = Wps.Window, Padding = new Padding(18, 14, 18, 14), ColumnCount = 1, RowCount = 4 };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 46));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
            Controls.Add(root);

            var conn = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, BackColor = Wps.Window, Margin = Padding.Empty };
            var connLabel = new Label { Text = "连接表格", AutoSize = true, ForeColor = Wps.Text2, Margin = new Padding(0, 12, 8, 0) };
            var refreshBtn = Button("刷新连接", RefreshHosts);
            var scopeLabel = new Label { Text = "套用范围", AutoSize = true, ForeColor = Wps.Text2, Margin = new Padding(0, 12, 8, 0) };
            hosts.Width = 250;
            scope.Items.AddRange(new object[] { "仅当前选区", "当前工作表已用区域" }); scope.SelectedIndex = 0; scope.Width = 190;
            target.AutoSize = true; target.ForeColor = Wps.Text2; target.AutoEllipsis = true; target.Font = new Font("Microsoft YaHei UI", 9F); target.Margin = new Padding(14, 12, 3, 3);
            conn.Controls.Add(connLabel); conn.Controls.Add(hosts); conn.Controls.Add(refreshBtn); conn.Controls.Add(scopeLabel); conn.Controls.Add(scope); conn.Controls.Add(target);
            if (fixedApp != null) { connLabel.Visible = false; hosts.Visible = false; refreshBtn.Visible = false; }
            root.Controls.Add(conn, 0, 0);

            var tabs = new TabControl { Dock = DockStyle.Fill, Font = new Font("Microsoft YaHei UI", 9.5F), Padding = new Point(18, 5) };
            var tabPreset = new TabPage("预设") { BackColor = Wps.Card, UseVisualStyleBackColor = false };
            var tabFormat = new TabPage("格式") { BackColor = Wps.Card, UseVisualStyleBackColor = false };
            var tabAdv = new TabPage("高级") { BackColor = Wps.Card, UseVisualStyleBackColor = false };
            tabs.TabPages.Add(tabPreset); tabs.TabPages.Add(tabFormat); tabs.TabPages.Add(tabAdv);
            root.Controls.Add(tabs, 0, 1);

            // 预设 tab
            var pt = new TableLayoutPanel { Dock = DockStyle.Fill, BackColor = Wps.Card, ColumnCount = 1, RowCount = 4, Padding = new Padding(16, 14, 16, 14) };
            pt.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); pt.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            pt.RowStyles.Add(new RowStyle(SizeType.Absolute, 44)); pt.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            presets.Dock = DockStyle.Fill; presets.BorderStyle = BorderStyle.FixedSingle; presets.ItemHeight = 30; presets.IntegralHeight = false;
            presets.DrawMode = DrawMode.OwnerDrawFixed; presets.BackColor = Wps.Card; presets.ForeColor = Wps.Text;
            presets.DrawItem += delegate(object s, DrawItemEventArgs e)
            {
                if (e.Index < 0) return; bool sel = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
                using (var b = new SolidBrush(sel ? Wps.AccentSoft : Wps.Card)) e.Graphics.FillRectangle(b, e.Bounds);
                if (sel) using (var ab = new SolidBrush(Wps.Accent)) e.Graphics.FillRectangle(ab, e.Bounds.Left + 2, e.Bounds.Top + 5, 3, e.Bounds.Height - 10);
                var item = file.Presets[e.Index]; string text = item.Name + (item.Id == file.DefaultId ? "   · 默认" : "");
                TextRenderer.DrawText(e.Graphics, text, e.Font, new Rectangle(e.Bounds.X + 12, e.Bounds.Y, e.Bounds.Width - 14, e.Bounds.Height), sel ? Wps.Accent : Wps.Text, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            };
            presets.SelectedIndexChanged += delegate
            {
                if (loading) return;
                try { Commit(); Display(presets.SelectedItem as Preset); }
                catch (Exception e) { loading = true; presets.SelectedItem = file.Presets.FirstOrDefault(p => p.Id == editingId); loading = false; MessageBox.Show(e.Message); }
            };
            pt.Controls.Add(presets, 0, 0);
            var prow1 = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty, BackColor = Wps.Card };
            prow1.Controls.Add(Button("新建", NewPreset)); prow1.Controls.Add(Button("删除", DeletePreset)); prow1.Controls.Add(Button("设为默认预设", SetDefault)); pt.Controls.Add(prow1, 0, 1);
            var prow2 = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty, BackColor = Wps.Card };
            prow2.Controls.Add(Button("导入", Import)); prow2.Controls.Add(Button("导出", Export)); pt.Controls.Add(prow2, 0, 2);
            pt.Controls.Add(new Label { Text = "选中预设后，在\"格式\"\"高级\"里编辑，再点\"保存预设\"。", AutoSize = true, ForeColor = Wps.Text3, Font = new Font("Microsoft YaHei UI", 8.5F), Margin = new Padding(0, 6, 0, 0) }, 0, 3);
            tabPreset.Controls.Add(pt);

            // 格式 tab
            horizontal.Items.AddRange(new object[] { "不设置" }.Concat(HNames).ToArray());
            vertical.Items.AddRange(new object[] { "不设置" }.Concat(VNames).ToArray());
            boldMode.Items.AddRange(new object[] { "不设置（保留原样）", "加粗", "不加粗" });
            wrapMode.Items.AddRange(new object[] { "不设置", "自动换行", "不换行" });
            var f = new TableLayoutPanel { Dock = DockStyle.Fill, BackColor = Wps.Card, ColumnCount = 2, RowCount = 10, Padding = new Padding(20, 14, 20, 12) };
            f.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150)); f.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < 9; i++) f.RowStyles.Add(new RowStyle(SizeType.Absolute, 34)); f.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            fontName.Width = 210; fontSize.Width = 150; rowHeight.Width = 150; columnWidth.Width = 150;
            horizontal.Width = 214; vertical.Width = 214; boldMode.Width = 214; wrapMode.Width = 214; name.Width = 320;
            AddRow(f, 0, Field("预设名称"), name);
            AddRow(f, 1, useFont, fontName); AddRow(f, 2, useSize, fontSize);
            AddRow(f, 3, useRow, rowHeight); AddRow(f, 4, useColumn, columnWidth);
            AddRow(f, 5, Field("水平对齐"), horizontal); AddRow(f, 6, Field("垂直对齐"), vertical);
            AddRow(f, 7, Field("加粗"), boldMode); AddRow(f, 8, Field("自动换行"), wrapMode);
            tabFormat.Controls.Add(f);

            // 高级 tab
            var av = new TableLayoutPanel { Dock = DockStyle.Fill, BackColor = Wps.Card, ColumnCount = 2, RowCount = 6, Padding = new Padding(20, 16, 20, 14) };
            av.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160)); av.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < 7; i++) av.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            av.Controls.Add(captureLayout, 0, 0); av.SetColumnSpan(captureLayout, 2);
            layoutLabel.AutoSize = true; layoutLabel.ForeColor = Wps.Text3; layoutLabel.Font = new Font("Microsoft YaHei UI", 8.5F); layoutLabel.Margin = new Padding(24, 9, 3, 3);
            av.Controls.Add(layoutLabel, 0, 1); av.SetColumnSpan(layoutLabel, 2);
            var dimRow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(20, 2, 0, 0), BackColor = Wps.Card };
            var clearRows = Button("统一行高", delegate { rowPattern = null; UpdateLayoutLabel(); }); clearRows.Height = 28; clearRows.Font = new Font("Microsoft YaHei UI", 8.5F); clearRows.Width = TextRenderer.MeasureText("统一行高", clearRows.Font).Width + 22;
            var clearCols = Button("统一列宽", delegate { columnPattern = null; UpdateLayoutLabel(); }); clearCols.Height = 28; clearCols.Font = clearRows.Font; clearCols.Width = clearRows.Width;
            dimRow.Controls.Add(clearRows); dimRow.Controls.Add(clearCols); av.Controls.Add(dimRow, 0, 2); av.SetColumnSpan(dimRow, 2);
            av.Controls.Add(deleteOrphan, 0, 3); av.SetColumnSpan(deleteOrphan, 2);
            av.Controls.Add(deleteBlankRows, 0, 4); av.SetColumnSpan(deleteBlankRows, 2);
            av.Controls.Add(new Label { Text = "块行数上限：", AutoSize = true, ForeColor = Wps.Text2, Font = new Font("Microsoft YaHei UI", 9F), Margin = new Padding(24, 9, 3, 3) }, 0, 5);
            maxOrphanRows.DecimalPlaces = 0; maxOrphanRows.Width = 90; maxOrphanRows.Anchor = AnchorStyles.Left; av.Controls.Add(maxOrphanRows, 1, 5);
            av.Controls.Add(new Label { Text = "孤立行＝该行有内容、且上一行与下一行都为空；上限 N 越大删得越多，正式大表（块行数>N）自动保留。勾选\"同时删除空白行\"则连空白行一起整行删除，得到紧凑表格。", Dock = DockStyle.Fill, ForeColor = Wps.Text3, Font = new Font("Microsoft YaHei UI", 8.5F), Margin = new Padding(24, 8, 3, 3) }, 0, 6); av.SetColumnSpan(av.GetControlFromPosition(0, 6), 2);
            deleteOrphan.CheckedChanged += delegate { maxOrphanRows.Enabled = deleteOrphan.Checked; deleteBlankRows.Enabled = deleteOrphan.Checked; };
            rowHeight.ValueChanged += delegate { if (!loading) { rowPattern = null; UpdateLayoutLabel(); } };
            columnWidth.ValueChanged += delegate { if (!loading) { columnPattern = null; UpdateLayoutLabel(); } };
            tabAdv.Controls.Add(av);

            // status line
            var status = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty, BackColor = Wps.Window };
            defaultLabel.AutoSize = true; defaultLabel.ForeColor = Wps.Accent; status.Controls.Add(defaultLabel);
            result.AutoSize = true; result.ForeColor = Wps.Success; result.Margin = new Padding(18, 0, 0, 0); status.Controls.Add(result);
            root.Controls.Add(status, 0, 2);

            // actions line
            var btns = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty, RightToLeft = RightToLeft.Yes, BackColor = Wps.Window };
            btns.Controls.Add(Button("一键应用此预设", Apply, true));
            undoButton = Button("撤销上次应用", UndoLast); undoButton.Enabled = false; btns.Controls.Add(undoButton);
            btns.Controls.Add(Button("保存预设", Save)); btns.Controls.Add(Button("读取当前表格格式", CaptureFormat));
            root.Controls.Add(btns, 0, 3);

            hosts.SelectedIndexChanged += delegate { UpdateTarget(); }; scope.SelectedIndexChanged += delegate { UpdateTarget(); };
        }
        void AddRow(TableLayoutPanel table, int row, Control left, Control right)
        {
            table.Controls.Add(left, 0, row); table.Controls.Add(right, 1, row);
            CheckBox cb = left as CheckBox;
            if (cb != null) cb.CheckedChanged += delegate { right.Enabled = cb.Checked; };
        }
        void RefreshHosts()
        {
            if (fixedApp != null) { hosts.Items.Clear(); hosts.Items.Add(new Host { App = fixedApp, Label = "当前加载项所在的表格窗口" }); hosts.SelectedIndex = 0; hosts.Enabled = false; }
            else
            {
                string key = hosts.SelectedItem is Host ? ((Host)hosts.SelectedItem).Key : null;
                hosts.Items.Clear(); foreach (var h in Host.Find()) hosts.Items.Add(h);
                if (hosts.Items.Count > 0) { hosts.SelectedIndex = 0; foreach (Host h in hosts.Items) if (h.Key == key) hosts.SelectedItem = h; }
            }
            UpdateTarget();
        }
        Engine Connected()
        {
            Host h = hosts.SelectedItem as Host;
            if (h == null) throw new InvalidOperationException("尚未连接表格。请打开 WPS 表格和文件，再点击“刷新连接”。\n如果仍无法连接，请让 WPS 和本工具均以普通用户身份运行。");
            return new Engine(h.App);
        }
        void UpdateTarget()
        {
            try { var e = Connected(); target.Text = "当前目标：" + e.Describe(e.Target(scope.SelectedIndex == 1)); }
            catch { target.Text = "尚未连接可用单元格。打开 WPS 文件、选中区域后，点击“刷新连接”。"; }
        }
        void Bind(string selected)
        {
            loading = true; presets.Items.Clear(); foreach (var p in file.Presets) presets.Items.Add(p);
            presets.SelectedItem = file.Presets.FirstOrDefault(p => p.Id == selected) ?? file.Default;
            loading = false; Display((Preset)presets.SelectedItem);
            defaultLabel.Text = "默认预设：" + file.Default.Name;
        }
        void Display(Preset p)
        {
            if (p == null) return; loading = true; editingId = p.Id;
            name.Text = p.Name; useFont.Checked = p.FontName != null; fontName.Text = p.FontName ?? "宋体";
            useSize.Checked = p.FontSize.HasValue; fontSize.Value = (decimal)(p.FontSize ?? 12);
            useRow.Checked = p.RowHeight.HasValue || p.RowHeights != null; rowHeight.Value = (decimal)(p.RowHeight ?? 26);
            useColumn.Checked = p.ColumnWidth.HasValue || p.ColumnWidths != null; columnWidth.Value = (decimal)(p.ColumnWidth ?? 16);
            horizontal.SelectedIndex = p.Horizontal.HasValue ? 1 + Math.Max(0, Array.IndexOf(H, p.Horizontal.Value)) : 0;
            vertical.SelectedIndex = p.Vertical.HasValue ? 1 + Math.Max(0, Array.IndexOf(V, p.Vertical.Value)) : 0;
            boldMode.SelectedIndex = p.Bold.HasValue ? (p.Bold.Value ? 1 : 2) : 0;
            wrapMode.SelectedIndex = p.Wrap.HasValue ? (p.Wrap.Value ? 1 : 2) : 0;
            deleteOrphan.Checked = p.DeleteSingleOrphan || p.DeleteMultiOrphan;
            deleteBlankRows.Checked = p.DeleteBlankRows; deleteBlankRows.Enabled = deleteOrphan.Checked;
            maxOrphanRows.Value = (decimal)Math.Max(1, Math.Min(100, p.MaxOrphanBlockRows)); maxOrphanRows.Enabled = deleteOrphan.Checked;
            rowPattern = p.RowHeights; columnPattern = p.ColumnWidths; UpdateLayoutLabel(); loading = false;
        }
        void UpdateLayoutLabel()
        {
            layoutLabel.Text = (rowPattern == null && columnPattern == null) ? "尺寸模式：统一行高、列宽" : "尺寸模板：" + (rowPattern == null ? "统一行高" : rowPattern.Length + " 行") + " / " + (columnPattern == null ? "统一列宽" : columnPattern.Length + " 列") + "；超出模板的部分保留原尺寸";
        }
        void Commit()
        {
            if (editingId == null) return;
            var p = new Preset { Id = editingId, Name = name.Text.Trim(), FontName = useFont.Checked ? fontName.Text.Trim() : null,
                FontSize = useSize.Checked ? (double?)fontSize.Value : null, RowHeight = useRow.Checked ? (double?)rowHeight.Value : null,
                ColumnWidth = useColumn.Checked ? (double?)columnWidth.Value : null,
                Horizontal = horizontal.SelectedIndex > 0 ? (int?)H[horizontal.SelectedIndex - 1] : null, Vertical = vertical.SelectedIndex > 0 ? (int?)V[vertical.SelectedIndex - 1] : null,
                Bold = boldMode.SelectedIndex > 0 ? (bool?)(boldMode.SelectedIndex == 1) : null, Wrap = wrapMode.SelectedIndex > 0 ? (bool?)(wrapMode.SelectedIndex == 1) : null,
                DeleteSingleOrphan = deleteOrphan.Checked, DeleteMultiOrphan = deleteOrphan.Checked && (int)maxOrphanRows.Value >= 2, DeleteBlankRows = deleteOrphan.Checked && deleteBlankRows.Checked, MaxOrphanBlockRows = (int)maxOrphanRows.Value,
                RowHeights = useRow.Checked ? rowPattern : null, ColumnWidths = useColumn.Checked ? columnPattern : null };
            p.Validate(); int at = file.Presets.FindIndex(x => x.Id == editingId); file.Presets[at] = p;
        }
        void Save() { Commit(); store.Save(file); Bind(editingId); result.Text = "已保存，下次打开表格时可直接套用。"; }
        void NewPreset()
        {
            Commit(); var p = new Preset { Name = "新预设 " + (file.Presets.Count + 1) }; file.Presets.Add(p); store.Save(file); Bind(p.Id);
        }
        void DeletePreset()
        {
            if (file.Presets.Count == 1) throw new InvalidOperationException("至少保留一套预设。");
            var old = editingId; file.Presets.RemoveAll(p => p.Id == old); if (file.DefaultId == old) file.DefaultId = file.Presets[0].Id;
            store.Save(file); editingId = null; Bind(file.DefaultId); result.Text = "已删除；上一次保存的预设备份保留在 presets.json.bak。";
        }
        void SetDefault() { Commit(); file.DefaultId = editingId; store.Save(file); Bind(editingId); result.Text = "已设为默认预设，点击“预设”按钮时使用这套格式。"; }
        void CaptureFormat()
        {
            Commit(); var e = Connected(); var p = e.Capture(e.Target(false), captureLayout.Checked);
            p.Name = "读取的格式 " + DateTime.Now.ToString("MM-dd HH:mm:ss"); file.Presets.Add(p); store.Save(file); Bind(p.Id);
            result.Text = "已读取并保存。可修改名称，再点击“设为默认预设”。";
        }
        void Apply()
        {
            Commit(); store.Save(file); var p = file.Presets.First(x => x.Id == editingId); var e = Connected();
            object area = e.Target(scope.SelectedIndex == 1); string description = e.Describe(area);
            try { e.Apply(p, area); }
            catch (SnapshotLimitException) { throw; }
            catch (Exception ex) { throw new InvalidOperationException("应用未完成，部分格式可能已改变。可点\"撤销上次应用\"恢复，再检查目标区域后重试。\n" + ex.Message, ex); }
            result.Text = "已应用“" + p.Name + "” → " + description + "；可点\"撤销上次应用\"恢复。";
            undoButton.Enabled = UndoManager.CanUndo; UpdateTarget();
        }
        void UndoLast()
        {
            UndoManager.UndoLast();
            result.Text = "已撤销，恢复到上次应用前的格式。";
            undoButton.Enabled = UndoManager.CanUndo; UpdateTarget();
        }
        void Import()
        {
            using (var d = new OpenFileDialog { Filter = "格式预设 (*.json)|*.json", Title = "导入预设（添加到现有预设中）" })
            {
                if (d.ShowDialog(this) != DialogResult.OK) return;
                var incoming = Store.Import(d.FileName); Commit();
                if (incoming.Presets.Count + file.Presets.Count > 200) throw new InvalidOperationException("最多保存 200 套预设。");
                string first = null;
                foreach (var p in incoming.Presets) { p.Id = Guid.NewGuid().ToString("N"); if (first == null) first = p.Id; file.Presets.Add(p); }
                store.Save(file); Bind(first); result.Text = "已导入 " + incoming.Presets.Count + " 套预设。";
            }
        }
        void Export()
        {
            Commit(); store.Save(file);
            using (var d = new SaveFileDialog { Filter = "格式预设 (*.json)|*.json", FileName = "我的表格格式预设.json" })
                if (d.ShowDialog(this) == DialogResult.OK) { File.WriteAllBytes(d.FileName, Json.Bytes(file)); result.Text = "已导出全部预设。"; }
        }
    }

    static class Wps
    {
        public static readonly Color Window = Color.FromArgb(240, 242, 245);
        public static readonly Color Card = Color.White;
        public static readonly Color Border = Color.FromArgb(226, 230, 236);
        public static readonly Color BorderStrong = Color.FromArgb(205, 212, 222);
        public static readonly Color Text = Color.FromArgb(31, 41, 55);
        public static readonly Color Text2 = Color.FromArgb(100, 108, 120);
        public static readonly Color Text3 = Color.FromArgb(150, 158, 170);
        public static readonly Color Accent = Color.FromArgb(37, 99, 235);
        public static readonly Color AccentHover = Color.FromArgb(29, 78, 216);
        public static readonly Color AccentSoft = Color.FromArgb(232, 240, 254);
        public static readonly Color Hover = Color.FromArgb(246, 248, 251);
        public static readonly Color Success = Color.FromArgb(22, 163, 74);

        public static GraphicsPath Round(Rectangle r, int radius)
        {
            var p = new GraphicsPath();
            if (r.Width <= 0 || r.Height <= 0) { p.AddRectangle(r); return p; }
            int d = Math.Min(radius * 2, Math.Min(r.Width, r.Height));
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure(); return p;
        }
        public static void ApplyRound(Control c, int radius)
        {
            var rect = new Rectangle(0, 0, Math.Max(1, c.Width), Math.Max(1, c.Height));
            using (var p = Round(rect, radius)) { var old = c.Region; c.Region = new Region(p); if (old != null) old.Dispose(); }
        }
    }

    sealed class RoundedButton : Button
    {
        public bool Primary;
        bool hot, pressed;
        const int Radius = 6;
        public RoundedButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat; FlatAppearance.BorderSize = 0; Cursor = Cursors.Hand;
        }
        protected override void OnResize(EventArgs e) { base.OnResize(e); Wps.ApplyRound(this, Radius); }
        protected override void OnMouseEnter(EventArgs e) { hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hot = false; pressed = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { pressed = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { pressed = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnPaint(PaintEventArgs pe)
        {
            var g = pe.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Wps.Window);
            var rect = new Rectangle(0, 0, Math.Max(1, Width - 1), Math.Max(1, Height - 1));
            Color fill, border, txt;
            if (Primary)
            {
                fill = !Enabled ? Color.FromArgb(190, 205, 235) : (pressed || hot ? Wps.AccentHover : Wps.Accent);
                border = fill; txt = Color.White;
            }
            else
            {
                fill = !Enabled ? Color.FromArgb(244, 245, 247) : (pressed || hot ? Wps.Hover : Wps.Card);
                border = hot || pressed ? Wps.Accent : Wps.BorderStrong; txt = Enabled ? Wps.Text : Wps.Text3;
            }
            using (var path = Wps.Round(rect, Radius))
            {
                using (var b = new SolidBrush(fill)) g.FillPath(b, path);
                using (var pen = new Pen(border, 1)) g.DrawPath(pen, path);
            }
            TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 0, Width, Height), txt, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }
    }
}
