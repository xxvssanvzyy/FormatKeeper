using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;

namespace FormatPresets
{
    public static class PresetArtwork
    {
        public static Image Load()
        {
            using (var stream = typeof(PresetArtwork).Assembly.GetManifestResourceStream("FormatPresets.PresetIcon.jpg"))
            {
                if (stream == null) throw new InvalidOperationException("缺少预设图标资源。");
                using (var original = Image.FromStream(stream)) return new Bitmap(original);
            }
        }
    }

    // Shared preset actions; the floating host supplies a strictly matched WPS instance.
    public sealed class PresetIconActions : IDisposable
    {
        readonly Func<object> application;
        readonly Store store;
        readonly Action<object, Store> settingsPresenter;
        PresetPanel settings;
        object settingsApplication;
        public Func<IWin32Window> SettingsOwner { get; set; }
        public PresetIconActions(Func<object> getApplication, Store data, Action<object, Store> showSettings)
        {
            if (getApplication == null) throw new ArgumentNullException("getApplication");
            if (data == null) throw new ArgumentNullException("data");
            application = getApplication; store = data; settingsPresenter = showSettings;
        }
        public PresetIconActions(Func<object> getApplication, Store data) : this(getApplication, data, null) { }

        // Reload on every click so a changed default takes effect immediately.
        // With no saved preset, first open Settings rather than silently applying sample values.
        public Preset ApplyDefault()
        {
            if (!File.Exists(store.PathName)) { OpenSettings(); return null; }
            var saved = store.Load();
            object app = application();
            if (app == null) throw new InvalidOperationException("请先打开 WPS 表格并选中单元格。");
            var engine = new Engine(app);
            engine.Apply(saved.Default, engine.Target(false));
            return saved.Default;
        }
        public void UndoLast() { UndoManager.UndoLast(); }
        public void OpenSettings()
        {
            object app = application();
            if (settingsPresenter != null) { settingsPresenter(app, store); return; }
            if (settings != null && !settings.IsDisposed && !Object.ReferenceEquals(settingsApplication, app)) settings.Dispose();
            if (settings == null || settings.IsDisposed) { settings = new PresetPanel(app, store); settingsApplication = app; }
            if (!settings.Visible)
            {
                var owner = SettingsOwner == null ? null : SettingsOwner();
                if (owner == null) settings.Show(); else settings.Show(owner);
            }
            settings.BringToFront();
        }
        public void Dispose()
        {
            if (settings != null) { settings.Dispose(); settings = null; }
        }
    }

    public sealed class PresetIconErrorEventArgs : EventArgs
    {
        public readonly Exception Error;
        public PresetIconErrorEventArgs(Exception error) { Error = error; }
    }

    public sealed class IconDragEventArgs : EventArgs
    {
        public readonly Point Delta;
        public IconDragEventArgs(Point delta) { Delta = delta; }
    }

    public class PresetIconControl : Control
    {
        readonly PresetIconActions actions;
        readonly Image artwork;
        readonly ContextMenuStrip settingsMenu;
        readonly ToolTip tip;
        bool hovered;
        bool tracking, dragging;
        Point dragStart;
        public bool AllowDrag { get; set; }
        public event EventHandler DragStarted;
        public event EventHandler<IconDragEventArgs> DragMoved;
        public event EventHandler DragCompleted;
        public event EventHandler<PresetIconErrorEventArgs> ActionFailed;
        public event EventHandler DefaultApplied;
        public ContextMenuStrip SettingsMenu { get { return settingsMenu; } }
        public void PreserveHostFocus() { SetStyle(ControlStyles.Selectable, false); TabStop = false; }

        public PresetIconControl(PresetIconActions iconActions)
        {
            if (iconActions == null) throw new ArgumentNullException("iconActions");
            actions = iconActions; artwork = PresetArtwork.Load();
            Size = new Size(48, 48); MinimumSize = new Size(24, 24);
            Cursor = Cursors.Hand; BackColor = Color.White;
            AccessibleName = "格式预设"; AccessibleRole = AccessibleRole.PushButton;
            AccessibleDescription = "左键套用默认预设；右键在图标下方打开设置菜单。";
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.Selectable, true);
            settingsMenu = new ContextMenuStrip();
            settingsMenu.Items.Add(new ToolStripMenuItem("设置", null, delegate { Execute(actions.OpenSettings); }));
            var undoItem = new ToolStripMenuItem("撤销上次应用", null, delegate { Execute(actions.UndoLast); });
            undoItem.Enabled = false;
            settingsMenu.Items.Add(undoItem);
            settingsMenu.Opening += delegate { undoItem.Enabled = UndoManager.CanUndo; };
            tip = new ToolTip(); tip.SetToolTip(this, "左键：套用默认预设\n右键：设置 / 撤销上次应用");
        }
        protected override void OnMouseEnter(EventArgs e) { hovered = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hovered = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (Enabled && AllowDrag && e.Button == MouseButtons.Left)
            {
                dragStart = PointToScreen(e.Location); tracking = true; dragging = false; Capture = true;
            }
        }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!tracking || !AllowDrag) return;
            var current = PointToScreen(e.Location); var delta = new Point(current.X - dragStart.X, current.Y - dragStart.Y);
            if (!dragging && (Math.Abs(delta.X) >= SystemInformation.DragSize.Width || Math.Abs(delta.Y) >= SystemInformation.DragSize.Height))
            {
                dragging = true; var started = DragStarted; if (started != null) started(this, EventArgs.Empty);
            }
            if (dragging) { var moved = DragMoved; if (moved != null) moved(this, new IconDragEventArgs(delta)); }
        }
        public void CancelDrag() { tracking = false; dragging = false; if (Capture) Capture = false; }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.Clear(BackColor);
            e.Graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
            var bounds = new Rectangle(2, 2, Math.Max(1, Width - 4), Math.Max(1, Height - 4));
            e.Graphics.DrawImage(artwork, bounds);
            if (hovered || Focused) using (var border = new Pen(Color.FromArgb(50, 110, 210))) e.Graphics.DrawRectangle(border, 0, 0, Width - 1, Height - 1);
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (e.Button == MouseButtons.Left)
            {
                bool didDrag = dragging; CancelDrag();
                if (didDrag) { var completed = DragCompleted; if (completed != null) completed(this, EventArgs.Empty); return; }
            }
            if (!Enabled || !ClientRectangle.Contains(e.Location)) return;
            if (e.Button == MouseButtons.Left) Apply();
            else if (e.Button == MouseButtons.Right) settingsMenu.Show(this, new Point(0, Height), ToolStripDropDownDirection.BelowRight);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space) { e.Handled = true; e.SuppressKeyPress = true; Apply(); }
            else if (e.KeyCode == Keys.Apps || (e.Shift && e.KeyCode == Keys.F10))
            {
                e.Handled = true; e.SuppressKeyPress = true;
                settingsMenu.Show(this, new Point(0, Height), ToolStripDropDownDirection.BelowRight);
            }
        }
        void Apply()
        {
            Execute(delegate {
                if (actions.ApplyDefault() != null)
                {
                    var handler = DefaultApplied;
                    if (handler != null) handler(this, EventArgs.Empty);
                }
            });
        }
        void Execute(Action action)
        {
            try { action(); }
            catch (Exception e)
            {
                var handler = ActionFailed;
                if (handler != null) handler(this, new PresetIconErrorEventArgs(e));
                else MessageBox.Show(e.Message, "格式预设", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) { settingsMenu.Dispose(); tip.Dispose(); artwork.Dispose(); }
            base.Dispose(disposing);
        }
    }
}
