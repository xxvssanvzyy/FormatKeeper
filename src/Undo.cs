using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace FormatPresets
{
    internal sealed class SnapshotLimitException : InvalidOperationException
    {
        public SnapshotLimitException(string message) : base(message) { }
    }

    // WPS/Excel clears the Ctrl+Z undo stack when an external program writes
    // through the automation interface, so the plugin keeps its own one-level
    // snapshot of everything it is about to change and restores it on demand.
    public sealed class UndoSnapshot
    {
        internal sealed class PropDef
        {
            public readonly string Name;
            public readonly Func<dynamic, object> Get;
            public readonly Action<dynamic, object> Set;
            public readonly bool RequiresCellValue;
            public PropDef(string name, Func<dynamic, object> get, Action<dynamic, object> set, bool requiresCellValue = false)
            {
                Name = name; Get = get; Set = set; RequiresCellValue = requiresCellValue;
            }
        }
        internal sealed class SliceState { public object Value; public object[] Cells; }
        internal sealed class PropState
        {
            public PropDef Def;
            public object Value;
            public bool ByColumn;
            public SliceState[] Slices;
        }
        sealed class DimState { public int Index; public double? Size; public bool? Hidden; }
        sealed class AreaState
        {
            public dynamic Range;
            public string Address;
            public readonly List<PropState> Props = new List<PropState>();
            public readonly List<DimState> RowDims = new List<DimState>(), ColDims = new List<DimState>();
        }
        enum BorderEdge { DiagonalDown = 5, DiagonalUp, Left, Top, Bottom, Right }
        const int NoBorder = -4142;
        const int AutomaticColor = -4105;
        static readonly BorderEdge[] BorderEdges =
        {
            BorderEdge.Left, BorderEdge.Top, BorderEdge.Bottom, BorderEdge.Right,
            BorderEdge.DiagonalDown, BorderEdge.DiagonalUp
        };
        internal sealed class BorderState
        {
            public int Style;
            public int? Weight, Color;
            public bool Automatic;
        }
        static readonly BorderState NoLine = new BorderState { Style = NoBorder };
        public sealed class DeletedRowState
        {
            public int Index;
            public int FirstCol = 1, ColCount;
            public dynamic Sheet;
            internal object[] Contents;
            internal bool[] HasFormula;
            internal BorderState[,] Borders;
            public double? Height; public bool? Hidden;
            internal readonly List<PropState> Props = new List<PropState>();
            internal readonly List<int[]> Merges = new List<int[]>();
            public bool Deleted;
            internal bool Inserted, Restored;
        }

        static readonly PropDef FontNameDef = new PropDef("字体", r => r.Font.Name, (r, v) => { r.Font.Name = (dynamic)v; });
        static readonly PropDef FontSizeDef = new PropDef("字号", r => r.Font.Size, (r, v) => { r.Font.Size = (dynamic)v; });
        static readonly PropDef FontBoldDef = new PropDef("字体加粗", r => r.Font.Bold, (r, v) => { r.Font.Bold = (dynamic)v; });
        static readonly PropDef HorizontalDef = new PropDef("水平对齐", r => ReadAlignment((object)r.HorizontalAlignment, Preset.IsHorizontalAlignment),
            (r, v) => { r.HorizontalAlignment = (int)v; }, true);
        static readonly PropDef VerticalDef = new PropDef("垂直对齐", r => ReadAlignment((object)r.VerticalAlignment, Preset.IsVerticalAlignment),
            (r, v) => { r.VerticalAlignment = (int)v; }, true);
        static readonly PropDef WrapDef = new PropDef("自动换行", r => r.WrapText, (r, v) => { r.WrapText = (dynamic)v; });
        static readonly PropDef[] DeletedRowProps =
        {
            new PropDef("数字格式", r => r.NumberFormat, (r, v) => { r.NumberFormat = (dynamic)v; }),
            FontNameDef, FontSizeDef, FontBoldDef,
            new PropDef("斜体", r => r.Font.Italic, (r, v) => { r.Font.Italic = (dynamic)v; }),
            new PropDef("下划线", r => r.Font.Underline, (r, v) => { r.Font.Underline = (dynamic)v; }),
            new PropDef("删除线", r => r.Font.Strikethrough, (r, v) => { r.Font.Strikethrough = (dynamic)v; }),
            new PropDef("字体颜色", r => r.Font.ColorIndex, (r, v) => { r.Font.ColorIndex = (dynamic)v; }),
            HorizontalDef, VerticalDef, WrapDef,
            new PropDef("填充颜色", r => r.Interior.ColorIndex, (r, v) => { r.Interior.ColorIndex = (dynamic)v; }),
            new PropDef("填充图案", r => r.Interior.Pattern, (r, v) => { r.Interior.Pattern = (dynamic)v; })
        };

        readonly dynamic application, workbook, worksheet;
        const int MaxScannedCells = 250000;
        const int MaxFormattedCells = 1000000;
        const int MaxSnapshotWork = 150000;
        readonly Stopwatch captureTime = Stopwatch.StartNew();
        readonly int captureTimeLimit;
        long formattedCells;
        long remainingWork = MaxSnapshotWork;
        readonly List<AreaState> areas = new List<AreaState>();
        public readonly List<DeletedRowState> DeletedRows = new List<DeletedRowState>();
        public string Description;

        public static UndoSnapshot Capture(object app, object target, Preset p) { return new UndoSnapshot(app, target, p); }

        UndoSnapshot(object app, object target, Preset p)
        {
            application = app;
            // The ribbon runs on WPS's UI thread. The standalone helper can
            // allow more time because the COM calls cross a process boundary.
            captureTimeLimit = NativeUndo.IsInProcess(app) ? 4000 : 8000;
            workbook = TryGet((object)application, a => a.ActiveWorkbook);
            dynamic range = target;
            worksheet = range.Worksheet;
            Description = Text(TryGet((object)workbook, w => w.Name)) + " / " + Text(TryGet((object)range, r => r.Worksheet.Name)) + " / " + Text(TryGet((object)range, r => r.Address)) + " · " + p.Name;
            int count = Convert.ToInt32(range.Areas.Count);
            for (int n = 1; n <= count; n++) areas.Add(CaptureArea(range.Areas[n], p));
            if (p.DeleteSingleOrphan || p.DeleteMultiOrphan) PlanDeletions(range, p);
            CheckCaptureBudget(0);
            captureTime.Stop();
        }

        AreaState CaptureArea(dynamic area, Preset p)
        {
            var state = new AreaState { Range = area, Address = TryGet((object)area, a => a.Address) as string };
            int rows = Convert.ToInt32(TryGet((object)area, a => a.Rows.Count) ?? 0);
            int cols = Convert.ToInt32(TryGet((object)area, a => a.Columns.Count) ?? 0);
            if (p.FontName != null || p.FontSize.HasValue || p.Bold.HasValue || p.Horizontal.HasValue || p.Vertical.HasValue || p.Wrap.HasValue)
            {
                formattedCells += (long)rows * cols;
                if (formattedCells > MaxFormattedCells) throw SnapshotTooLarge();
            }
            if (p.FontName != null) state.Props.Add(CaptureProp(area, rows, cols, FontNameDef));
            if (p.FontSize.HasValue) state.Props.Add(CaptureProp(area, rows, cols, FontSizeDef));
            if (p.Bold.HasValue) state.Props.Add(CaptureProp(area, rows, cols, FontBoldDef));
            if (p.Horizontal.HasValue) state.Props.Add(CaptureProp(area, rows, cols, HorizontalDef));
            if (p.Vertical.HasValue) state.Props.Add(CaptureProp(area, rows, cols, VerticalDef));
            if (p.Wrap.HasValue) state.Props.Add(CaptureProp(area, rows, cols, WrapDef));
            int touchedRows = p.RowHeights != null ? Math.Min(p.RowHeights.Length, rows) : (p.RowHeight.HasValue ? rows : 0);
            int touchedCols = p.ColumnWidths != null ? Math.Min(p.ColumnWidths.Length, cols) : (p.ColumnWidth.HasValue ? cols : 0);
            CheckCaptureBudget((long)touchedRows + touchedCols);
            object rowRanges = touchedRows > 0 ? TryGet((object)area, a => a.Rows) : null;
            for (int i = 0; i < touchedRows; i++)
            {
                if (i % 64 == 0) CheckCaptureBudget(0);
                object row = TryGet(rowRanges, r => r[i + 1]);
                state.RowDims.Add(new DimState { Index = i, Size = ToDouble(TryGet(row, r => r.RowHeight)), Hidden = ToBool(TryGet(row, r => r.Hidden)) });
            }
            object columnRanges = touchedCols > 0 ? TryGet((object)area, a => a.Columns) : null;
            for (int i = 0; i < touchedCols; i++)
            {
                if (i % 64 == 0) CheckCaptureBudget(0);
                object col = TryGet(columnRanges, c => c[i + 1]);
                state.ColDims.Add(new DimState { Index = i, Size = ToDouble(TryGet(col, c => c.ColumnWidth)), Hidden = ToBool(TryGet(col, c => c.Hidden)) });
            }
            return state;
        }

        // A tall table often repeats one format within each column. Look at the
        // shorter axis first and read individual cells only inside mixed slices.
        PropState CaptureProp(object area, int rows, int cols, PropDef def)
        {
            var s = new PropState { Def = def };
            s.Value = TryGet(area, def.Get);
            if (s.Value != null) return s;
            s.ByColumn = cols < rows;
            int sliceCount = s.ByColumn ? cols : rows;
            int sliceLength = s.ByColumn ? rows : cols;
            CheckCaptureBudget(sliceCount);
            s.Slices = new SliceState[sliceCount];
            object slices = GetSlices(area, s.ByColumn);
            object cells = null;
            for (int i = 0; i < sliceCount; i++)
            {
                CheckCaptureBudget(0);
                var state = new SliceState();
                s.Slices[i] = state;
                if (sliceCount > 1) state.Value = TryGet(TryGet(slices, r => r[i + 1]), def.Get);
                if (state.Value != null) continue;
                state.Cells = new object[sliceLength];
                if (cells == null) cells = TryGet(area, a => a.Cells);
                CaptureSlice(cells, def, s.ByColumn, i, state.Cells, 0, sliceLength, Marshal.IsComObject(area), false);
            }
            return s;
        }

        void CaptureSlice(object cells, PropDef def, bool byColumn, int slice, object[] values,
            int first, int count, bool canBatch, bool probeBlock)
        {
            if (canBatch && probeBlock && count >= 8)
            {
                CheckCaptureBudget(1);
                object value = TryGet(GetSliceBlock(cells, byColumn, slice, first, first + count - 1), def.Get);
                if (value != null)
                {
                    for (int i = first; i < first + count; i++) values[i] = value;
                    return;
                }
            }
            if (canBatch && count >= 16)
            {
                int half = count / 2;
                CaptureSlice(cells, def, byColumn, slice, values, first, half, true, true);
                CaptureSlice(cells, def, byColumn, slice, values, first + half, count - half, true, true);
                return;
            }
            CheckCaptureBudget(count);
            for (int i = first; i < first + count; i++)
            {
                if (i % 64 == 0) CheckCaptureBudget(0);
                object cell = GetSliceCell(cells, byColumn, slice, i);
                values[i] = TryGet(cell, def.Get);
                if (def.RequiresCellValue && values[i] == null)
                    throw new InvalidOperationException(Text(TryGet(cell, c => c.Address)) + " 的" + def.Name + "无法读取，预设尚未套用。");
            }
        }

        object GetSliceBlock(object cells, bool byColumn, int slice, int first, int last)
        {
            object from = GetSliceCell(cells, byColumn, slice, first);
            object to = GetSliceCell(cells, byColumn, slice, last);
            return from == null || to == null ? null : TryGet((object)worksheet, w => w.Range[from, to]);
        }

        static object GetSlices(object area, bool byColumn)
        {
            return byColumn ? TryGet(area, a => a.Columns) : TryGet(area, a => a.Rows);
        }

        static object GetSliceCell(object cells, bool byColumn, int slice, int offset)
        {
            return byColumn ? TryGet(cells, c => c[offset + 1, slice + 1]) : TryGet(cells, c => c[slice + 1, offset + 1]);
        }

        void CheckCaptureBudget(long work)
        {
            remainingWork -= work;
            if (remainingWork < 0 || captureTime.ElapsedMilliseconds >= captureTimeLimit) throw SnapshotTooLarge();
        }

        static SnapshotLimitException SnapshotTooLarge()
        {
            return new SnapshotLimitException("选区过大或格式差异较多，已停止准备撤销记录。表格尚未修改，请缩小选区后重试。");
        }

        static object ReadAlignment(object raw, Func<int, bool> valid)
        {
            if (!(raw is int) && !(raw is short)) return null;
            int value = Convert.ToInt32(raw);
            // A range can report a non-null mixed-alignment marker. Only actual
            // alignment codes can be replayed; otherwise inspect smaller ranges.
            return valid(value) ? (object)value : null;
        }

        void PlanDeletions(dynamic range, Preset p)
        {
            dynamic sheet = range.Worksheet;
            int firstRow = Convert.ToInt32(range.Row), rows = Convert.ToInt32(range.Rows.Count), cols = Convert.ToInt32(range.Columns.Count);
            if (rows > 5000) throw new SnapshotLimitException("删除孤立行最多支持 5000 行。表格尚未修改，请缩小选区后重试。");
            if ((long)rows * cols > MaxScannedCells) throw SnapshotTooLarge();
            bool[] empty = ReadBlankRows((object)range, rows, cols);
            int effectiveMax = p.MaxOrphanBlockRows < 1 ? 1 : p.MaxOrphanBlockRows;
            var delete = new List<int>();
            int cur = 0;
            while (cur < rows)
            {
                if (empty[cur]) { cur++; continue; }
                int start = cur;
                while (cur < rows && !empty[cur]) cur++;
                int size = cur - start;
                if (size == 1 && p.DeleteSingleOrphan) delete.Add(start);
                else if (size >= 2 && p.DeleteMultiOrphan && size <= effectiveMax)
                    for (int k = start; k < cur; k++) delete.Add(k);
            }
            if (p.DeleteBlankRows) for (int r = 0; r < rows; r++) if (empty[r]) delete.Add(r);
            if (delete.Count == 0) return;
            object rc = TryGet((object)range, r => r.Column);
            int firstCol = rc == null ? 1 : Convert.ToInt32(rc);
            int lastCol = firstCol + cols - 1;
            object used = TryGet((object)sheet, s => s.UsedRange);
            object uc = TryGet(used, u => u.Column), un = TryGet(used, u => u.Columns.Count);
            if (uc != null && un != null)
            {
                firstCol = Math.Min(firstCol, Convert.ToInt32(uc));
                lastCol = Math.Max(lastCol, Convert.ToInt32(uc) + Convert.ToInt32(un) - 1);
            }
            // Deleting a row also removes cells outside the selection. Account
            // for all used columns before reading each cell's six border edges.
            CheckCaptureBudget((long)delete.Count * (lastCol - firstCol + 1) * (BorderEdges.Length + 2));
            delete.Sort();
            foreach (int rel in delete) DeletedRows.Add(CaptureDeletedRow(sheet, firstRow + rel, firstCol, lastCol));
        }

        DeletedRowState CaptureDeletedRow(dynamic sheet, int index, int firstCol, int lastCol)
        {
            CheckCaptureBudget(0);
            var d = new DeletedRowState { Index = index, Sheet = sheet, FirstCol = firstCol, ColCount = lastCol - firstCol + 1 };
            object rowObj = TryGet((object)sheet, s => s.Rows[index]);
            d.Height = ToDouble(TryGet(rowObj, r => r.RowHeight));
            d.Hidden = ToBool(TryGet(rowObj, r => r.Hidden));
            object span = RowSpan(sheet, index, firstCol, lastCol);
            if (span == null) return d;
            d.Contents = new object[d.ColCount];
            d.HasFormula = new bool[d.ColCount];
            d.Borders = new BorderState[d.ColCount, BorderEdges.Length];
            bool? uniformFormulas = TryGet(span, r => r.HasFormula) as bool?;
            object[,] values = uniformFormulas != true ? ReadRowArray(span, d.ColCount, r => r.Value2) : null;
            object[,] formulas = uniformFormulas != false ? ReadRowArray(span, d.ColCount, r => r.Formula) : null;
            bool[] noLines = AbsentBorderTypes(span, d.ColCount);
            dynamic cells = ((dynamic)span).Cells;
            for (int j = 0; j < d.ColCount; j++)
            {
                if (j % 64 == 0) CheckCaptureBudget(0);
                dynamic cell = cells[1, j + 1];
                bool hasFormula = uniformFormulas ?? Convert.ToBoolean(cell.HasFormula);
                d.HasFormula[j] = hasFormula;
                object[,] grid = hasFormula ? formulas : values;
                object value = grid == null ? (hasFormula ? cell.Formula : cell.Value2)
                    : grid[grid.GetLowerBound(0), grid.GetLowerBound(1) + j];
                d.Contents[j] = value is DBNull ? null : value;
                object borders = TryGet((object)cell, c => c.Borders);
                for (int edge = 0; edge < BorderEdges.Length; edge++)
                    d.Borders[j, edge] = noLines[edge] ? NoLine : CaptureBorder(borders, BorderEdges[edge]);
            }
            foreach (PropDef def in DeletedRowProps) d.Props.Add(CaptureProp(span, 1, d.ColCount, def));
            CaptureMerges(span, index, firstCol, d);
            return d;
        }

        static bool[] AbsentBorderTypes(object span, int columns)
        {
            var absent = new bool[BorderEdges.Length];
            if (columns < 2 || (TryGet(span, r => r.MergeCells) as bool?) != false) return absent;
            object borders = TryGet(span, r => r.Borders);
            for (int index = 0; index < BorderEdges.Length; index++)
            {
                BorderEdge edge = BorderEdges[index];
                // WPS's single-row top, bottom and diagonal summaries cover the
                // cells in the row. Its left/right summaries omit internal edges.
                if (edge == BorderEdge.Left || edge == BorderEdge.Right) continue;
                absent[index] = ToInt(TryGet(borders, b => b[(int)edge].LineStyle)) == NoBorder;
            }
            return absent;
        }

        static BorderState CaptureBorder(object borders, BorderEdge edge)
        {
            object border = TryGet(borders, b => b[(int)edge]);
            int? style = ToInt(TryGet(border, b => b.LineStyle));
            if (!style.HasValue) return null;
            if (style == NoBorder) return NoLine;
            bool automatic = ToInt(TryGet(border, b => b.ColorIndex)) == AutomaticColor;
            return new BorderState
            {
                Style = style.Value,
                Weight = ToInt(TryGet(border, b => b.Weight)),
                Automatic = automatic,
                Color = automatic ? null : ToInt(TryGet(border, b => b.Color))
            };
        }

        void CaptureMerges(dynamic span, int index, int firstCol, DeletedRowState d)
        {
            object all = TryGet((object)span, r => r.MergeCells);
            if (all != null && !Convert.ToBoolean(all)) return;
            for (int j = 0; j < d.ColCount; j++)
            {
                object cell = TryGet((object)span, r => r.Cells[1, j + 1]);
                object merged = TryGet(cell, c => c.MergeCells);
                if (merged == null || !Convert.ToBoolean(merged)) continue;
                object ma = TryGet(cell, c => c.MergeArea);
                object mr = TryGet(ma, a => a.Row), mc = TryGet(ma, a => a.Column), mn = TryGet(ma, a => a.Columns.Count), mrows = TryGet(ma, a => a.Rows.Count);
                if (mr == null || mc == null || mn == null || mrows == null) continue;
                if (Convert.ToInt32(mrows) != 1 || Convert.ToInt32(mr) != index) continue;
                int offset = Convert.ToInt32(mc) - firstCol, width = Convert.ToInt32(mn);
                if (offset < 0) continue;
                d.Merges.Add(new[] { offset, width });
                j += Math.Max(0, width - 1);
            }
        }

        internal void EnsureRestorable()
        {
            if (TryGet((object)workbook, w => w.Name) == null) throw new InvalidOperationException("原工作簿已关闭，无法撤销。");
            if (!IsOriginalWorkbook(TryGet((object)application, a => a.ActiveWorkbook)))
                throw new InvalidOperationException("请切回原工作簿后再撤销。\n" + Description);
            if (Convert.ToBoolean(worksheet.ProtectContents))
                throw new InvalidOperationException("工作表已保护，请先取消保护后再撤销。");
        }

        bool IsOriginalWorkbook(object active)
        {
            object original = workbook;
            if (Object.ReferenceEquals(original, active)) return true;
            if (active == null || !Marshal.IsComObject(active) || !Marshal.IsComObject(original)) return false;
            // WPS can create a second COM wrapper for the same workbook inside an XLL command.
            string originalPath = TryGet(original, w => w.FullName) as string;
            string activePath = TryGet(active, w => w.FullName) as string;
            return !String.IsNullOrEmpty(originalPath) && String.Equals(originalPath, activePath, StringComparison.OrdinalIgnoreCase);
        }

        public void Restore()
        {
            EnsureRestorable();
            RestoreChanges();
        }

        internal void RestoreChanges()
        {
            using (var edit = new WorksheetEditScope((object)application, DeletedRows.Exists(row => row.Deleted)))
            {
                bool rowsRestored = false;
                // Insert every row before restoring formulas at their original coordinates.
                foreach (DeletedRowState d in DeletedRows)
                {
                    if (!d.Deleted) continue;
                    rowsRestored = true;
                    if (d.Inserted) continue;
                    d.Sheet.Rows[d.Index].Insert();
                    d.Inserted = true;
                }
                foreach (DeletedRowState d in DeletedRows)
                {
                    if (!d.Deleted || d.Restored) continue;
                    RestoreRow(d);
                    d.Restored = true;
                }
                // Adjacent cells share an edge. Clear inherited lines before restoring original visible edges.
                foreach (DeletedRowState d in DeletedRows) if (d.Deleted) RestoreRowBorders(d, false);
                foreach (DeletedRowState d in DeletedRows) if (d.Deleted) RestoreRowBorders(d, true);
                foreach (AreaState area in areas)
                {
                    // WPS can shift or invalidate the original Range after a row deletion.
                    dynamic range = rowsRestored && area.Address != null ? worksheet.Range[area.Address] : area.Range;
                    foreach (PropState s in area.Props) RestoreProp((object)range, s);
                    RestoreDimensions((object)range, area.ColDims, true);
                    RestoreDimensions((object)range, area.RowDims, false);
                }
            }
            try { application.StatusBar = "已撤销上次格式应用。"; } catch { }
        }

        void RestoreDimensions(object area, List<DimState> dimensions, bool byColumn)
        {
            if (dimensions.Count == 0) return;
            object slices = GetSlices(area, byColumn);
            object cells = null;
            int next = 0;
            while (next < dimensions.Count)
            {
                int first = next++;
                DimState dim = dimensions[first];
                while (next < dimensions.Count && dimensions[next].Size == dim.Size && dimensions[next].Hidden == dim.Hidden) next++;
                if (!dim.Size.HasValue && !dim.Hidden.HasValue) continue;
                if (next - first >= 4)
                {
                    if (cells == null) cells = TryGet(area, a => a.Cells);
                    object from = GetSliceCell(cells, byColumn, dim.Index, 0);
                    object to = GetSliceCell(cells, byColumn, dimensions[next - 1].Index, 0);
                    object block = TryGet((object)worksheet, w => w.Range[from, to]);
                    object entire = byColumn ? TryGet(block, b => b.EntireColumn) : TryGet(block, b => b.EntireRow);
                    if (TryRestoreDimensions(entire, dim, byColumn)) continue;
                }
                for (int i = first; i < next; i++)
                {
                    object slice = TryGet(slices, s => s[dimensions[i].Index + 1]);
                    if (slice != null) SetDimensions(slice, dim, byColumn);
                }
            }
        }

        static bool TryRestoreDimensions(object range, DimState dim, bool byColumn)
        {
            if (range == null) return false;
            try { SetDimensions(range, dim, byColumn); return true; }
            catch (ArgumentException) { return false; }
            catch (COMException) { return false; }
        }

        static void SetDimensions(dynamic range, DimState dim, bool byColumn)
        {
            if (dim.Size.HasValue)
            {
                if (byColumn) range.ColumnWidth = dim.Size.Value;
                else range.RowHeight = dim.Size.Value;
            }
            if (dim.Hidden.HasValue) range.Hidden = dim.Hidden.Value;
        }

        void RestoreRow(DeletedRowState d)
        {
            dynamic sheet = d.Sheet;
            dynamic rowObj = sheet.Rows[d.Index];
            if (d.Height.HasValue) rowObj.RowHeight = d.Height.Value;
            if (d.Hidden.HasValue) rowObj.Hidden = d.Hidden.Value;
            dynamic span = RowSpan(sheet, d.Index, d.FirstCol, d.FirstCol + d.ColCount - 1);
            if (span == null) return;
            foreach (PropState s in d.Props) RestoreProp((object)span, s);
            if (d.Contents != null)
            {
                bool? uniformFormulas = TryGet((object)span, r => r.HasFormula) as bool?;
                object[,] values = uniformFormulas == false ? ReadRowArray((object)span, d.ColCount, r => r.Value2) : null;
                dynamic cells = span.Cells;
                for (int j = 0; j < d.ColCount; j++)
                {
                    object value = d.Contents[j];
                    if (values != null && !d.HasFormula[j] && SameValue(values[values.GetLowerBound(0), values.GetLowerBound(1) + j], value)) continue;
                    dynamic cell = cells[1, j + 1];
                    if (values == null)
                    {
                        bool currentHasFormula = Convert.ToBoolean(cell.HasFormula);
                        object currentValue = currentHasFormula ? cell.Formula : cell.Value2;
                        if (currentHasFormula == d.HasFormula[j] && SameValue(currentValue, value)) continue;
                    }
                    if (d.HasFormula[j]) cell.Formula = value;
                    else if (value is string) cell.Value2 = "'" + (string)value;
                    else cell.Value2 = value;
                }
            }
            foreach (int[] merge in d.Merges)
            {
                int first = d.FirstCol + merge[0], last = first + merge[1] - 1;
                dynamic target = TryGet((object)sheet, s => s.Range[s.Cells[d.Index, first], s.Cells[d.Index, last]]);
                if (target != null && ToBool(TryGet((object)target, r => r.MergeCells)) != true) target.Merge();
            }
        }

        static object[,] ReadRowArray(object range, int width, Func<dynamic, object> read)
        {
            if (width == 1) return null;
            var grid = TryGet(range, read) as object[,];
            return grid != null && grid.GetLength(0) == 1 && grid.GetLength(1) == width ? grid : null;
        }

        static bool SameValue(object current, object saved)
        {
            return Object.Equals(current is DBNull ? null : current, saved);
        }

        void RestoreProp(object area, PropState s)
        {
            if (s.Value != null) { RestoreValue(area, s.Def, s.Value); return; }
            object slices = GetSlices(area, s.ByColumn);
            object cells = null;
            for (int i = 0; i < s.Slices.Length; i++)
            {
                SliceState slice = s.Slices[i];
                if (slice.Value != null)
                {
                    object target = TryGet(slices, r => r[i + 1]);
                    if (target != null) RestoreValue(target, s.Def, slice.Value);
                }
                else
                {
                    if (cells == null) cells = TryGet(area, a => a.Cells);
                    RestoreSlice(cells, s, i, slice.Cells);
                }
            }
        }

        void RestoreSlice(object cells, PropState state, int slice, object[] values)
        {
            int offset = 0;
            while (offset < values.Length)
            {
                int first = offset++;
                object value = values[first];
                while (offset < values.Length && Object.Equals(value, values[offset])) offset++;
                if (value == null) continue;
                if (offset - first >= 4)
                {
                    object block = GetSliceBlock(cells, state.ByColumn, slice, first, offset - 1);
                    if (TryRestoreBlock(block, state.Def, value)) continue;
                }
                for (int i = first; i < offset; i++)
                {
                    object cell = GetSliceCell(cells, state.ByColumn, slice, i);
                    if (cell != null) RestoreValue(cell, state.Def, value);
                }
            }
        }

        static bool TryRestoreBlock(object range, PropDef def, object value)
        {
            if (range == null) return false;
            try { def.Set(range, value); return true; }
            catch (ArgumentException) { return false; }
            catch (COMException) { return false; }
        }

        static void RestoreValue(object range, PropDef def, object value)
        {
            try { def.Set(range, value); }
            catch (Exception e)
            {
                string address = Text(TryGet(range, r => r.Address));
                throw new InvalidOperationException(address + " 恢复" + def.Name + "失败。\n" + e.Message, e);
            }
        }

        static void RestoreRowBorders(DeletedRowState row, bool visible)
        {
            if (row.Borders == null) return;
            dynamic span = RowSpan(row.Sheet, row.Index, row.FirstCol, row.FirstCol + row.ColCount - 1);
            if (span == null) throw new InvalidOperationException("无法定位第 " + row.Index + " 行以恢复边框。");
            bool[] alreadyAbsent = visible ? null : AbsentBorderTypes((object)span, row.ColCount);
            dynamic cells = span.Cells;
            for (int column = 0; column < row.ColCount; column++)
            {
                object cell = null;
                object borders = null;
                for (int edge = 0; edge < BorderEdges.Length; edge++)
                {
                    BorderState state = row.Borders[column, edge];
                    if (state == null || (state.Style != NoBorder) != visible) continue;
                    if (!visible && alreadyAbsent[edge]) continue;
                    if (cell == null)
                    {
                        cell = cells[1, column + 1];
                        borders = ((dynamic)cell).Borders;
                    }
                    RestoreBorder(cell, borders, BorderEdges[edge], state);
                }
            }
        }

        static void RestoreBorder(object cell, object borders, BorderEdge edge, BorderState state)
        {
            try
            {
                object handle = ((dynamic)borders)[(int)edge];
                dynamic border = handle;
                if (state.Style == NoBorder)
                {
                    // Setting Weight or Color on a border without a line makes it visible in WPS.
                    if (ToInt(TryGet(handle, b => b.LineStyle)) != NoBorder) border.LineStyle = NoBorder;
                    return;
                }
                if (state.Weight.HasValue && ToInt(TryGet(handle, b => b.Weight)) != state.Weight.Value)
                    border.Weight = state.Weight.Value;
                if (state.Automatic && ToInt(TryGet(handle, b => b.ColorIndex)) != AutomaticColor)
                    border.ColorIndex = AutomaticColor;
                if (state.Color.HasValue && ToInt(TryGet(handle, b => b.Color)) != state.Color.Value)
                    border.Color = state.Color.Value;
                // Weight and color can change the line style, so apply it last.
                if (ToInt(TryGet(handle, b => b.LineStyle)) != state.Style) border.LineStyle = state.Style;
            }
            catch (Exception e)
            {
                string address = Text(TryGet(cell, r => r.Address));
                throw new InvalidOperationException(address + " 恢复边框失败（边框 " + (int)edge + "，线型 " + state.Style +
                    "，线宽 " + state.Weight + "，颜色 " + state.Color + "）。\n" + e.Message, e);
            }
        }

        static object RowSpan(dynamic sheet, int row, int firstCol, int lastCol)
        {
            return TryGet((object)sheet, s => s.Range[s.Cells[row, firstCol], s.Cells[row, lastCol]]);
        }
        // Receivers are passed as object so the call stays statically bound;
        // a dynamic receiver would make lambda conversion impossible (CS1977).
        static object TryGet(object target, Func<dynamic, object> get)
        {
            try
            {
                if (target == null) return null;
                object value = get(target);
                // WPS returns VT_NULL for mixed format properties, marshaled as DBNull.
                return value is DBNull ? null : value;
            }
            catch { return null; }
        }
        static double? ToDouble(object v) { try { return v == null ? (double?)null : Convert.ToDouble(v); } catch { return null; } }
        static int? ToInt(object v) { try { return v == null ? (int?)null : Convert.ToInt32(v); } catch { return null; } }
        static bool? ToBool(object v) { try { return v == null ? (bool?)null : Convert.ToBoolean(v); } catch { return null; } }
        static string Text(object v) { try { return v == null ? "" : Convert.ToString(v); } catch { return ""; } }
        static bool[] ReadBlankRows(dynamic range, int rows, int cols)
        {
            object raw = range.Value2;
            if (rows == 1 && cols == 1) return new[] { IsBlank(raw) };
            var grid = (object[,])raw;
            var empty = new bool[rows];
            int firstRow = grid.GetLowerBound(0), firstCol = grid.GetLowerBound(1);
            for (int row = 0; row < rows; row++)
            {
                int col = 0;
                while (col < cols && IsBlank(grid[firstRow + row, firstCol + col])) col++;
                empty[row] = col == cols;
            }
            return empty;
        }

        static bool IsBlank(object value)
        {
            return value == null || value is DBNull || (value is string && String.IsNullOrWhiteSpace((string)value));
        }
    }

    public static class UndoManager
    {
        static UndoSnapshot last;
        static bool restoring;
        public static bool CanUndo { get { return last != null && !restoring; } }
        public static string LastDescription { get { return last == null ? null : last.Description; } }
        public static void Register(UndoSnapshot snapshot) { last = snapshot; }
        internal static void ArmNative(object application, UndoSnapshot snapshot)
        {
            NativeUndo.TryArm(application, delegate
            {
                if (!Object.ReferenceEquals(last, snapshot)) return;
                try { UndoLast(); }
                catch (InvalidOperationException e)
                {
                    System.Windows.Forms.MessageBox.Show(e.Message, "表格格式预设");
                }
            });
        }
        public static void UndoLast()
        {
            if (restoring) throw new InvalidOperationException("正在撤销，请等待操作完成。");
            UndoSnapshot snapshot = last;
            if (snapshot == null) throw new InvalidOperationException("没有可撤销的操作。先应用一次预设后，才能撤销。");
            snapshot.EnsureRestorable();
            restoring = true;
            try
            {
                snapshot.RestoreChanges();
                if (Object.ReferenceEquals(last, snapshot))
                {
                    last = null;
                    NativeUndo.Drop();
                }
            }
            catch (Exception e) { throw new InvalidOperationException("撤销未完成，表格可能只恢复了一部分。\n" + e.Message, e); }
            finally { restoring = false; }
        }
    }
}
