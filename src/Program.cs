using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;

namespace OtdrSimulator
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
#if REQUIRE_ACTIVATION
            if (!OfflineActivation.EnsureActivated()) return;
#endif
            Application.Run(new MainForm());
        }
    }

    public class DataGridViewDateTimePickerColumn : DataGridViewColumn
    {
        public DataGridViewDateTimePickerColumn() : base(new DataGridViewDateTimePickerCell())
        {
        }

        public override DataGridViewCell CellTemplate
        {
            get { return base.CellTemplate; }
            set
            {
                if (value != null && !value.GetType().IsAssignableFrom(typeof(DataGridViewDateTimePickerCell)))
                    throw new InvalidCastException("CellTemplate must be a DataGridViewDateTimePickerCell.");
                base.CellTemplate = value;
            }
        }
    }

    public class DataGridViewDateTimePickerCell : DataGridViewTextBoxCell
    {
        public DataGridViewDateTimePickerCell()
        {
            Style.Format = "yyyy-MM-dd HH:mm:ss";
            Style.NullValue = "";
        }

        public override Type EditType { get { return typeof(DataGridViewDateTimePickerEditingControl); } }
        public override Type ValueType { get { return typeof(DateTime); } }
        public override object DefaultNewRowValue { get { return DateTime.Now; } }

        public override void InitializeEditingControl(int rowIndex, object initialFormattedValue, DataGridViewCellStyle dataGridViewCellStyle)
        {
            base.InitializeEditingControl(rowIndex, initialFormattedValue, dataGridViewCellStyle);
            DataGridViewDateTimePickerEditingControl control =
                DataGridView.EditingControl as DataGridViewDateTimePickerEditingControl;
            if (control == null) return;

            DateTime value;
            if (Value is DateTime)
                value = (DateTime)Value;
            else if (!DateTime.TryParse(Convert.ToString(Value), out value))
                value = DateTime.Now;
            control.Value = value;
        }
    }

    public class DataGridViewDateTimePickerEditingControl : DateTimePicker, IDataGridViewEditingControl
    {
        DataGridView owner;
        bool valueChanged;
        int rowIndex;

        public DataGridViewDateTimePickerEditingControl()
        {
            Format = DateTimePickerFormat.Custom;
            CustomFormat = "yyyy-MM-dd HH:mm:ss";
            ShowUpDown = false;
        }

        public object EditingControlFormattedValue
        {
            get { return Value.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture); }
            set
            {
                DateTime parsed;
                if (value is DateTime)
                    Value = (DateTime)value;
                else if (DateTime.TryParseExact(
                    Convert.ToString(value),
                    "yyyy-MM-dd HH:mm:ss",
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.None,
                    out parsed))
                    Value = parsed;
            }
        }

        public object GetEditingControlFormattedValue(DataGridViewDataErrorContexts context)
        {
            return EditingControlFormattedValue;
        }

        public void ApplyCellStyleToEditingControl(DataGridViewCellStyle style)
        {
            Font = style.Font;
            CalendarForeColor = style.ForeColor;
            CalendarMonthBackground = style.BackColor;
        }

        public bool EditingControlWantsInputKey(Keys keyData, bool dataGridViewWantsInputKey)
        {
            switch (keyData & Keys.KeyCode)
            {
                case Keys.Tab:
                    return false;
                case Keys.Left:
                case Keys.Up:
                case Keys.Down:
                case Keys.Right:
                case Keys.Home:
                case Keys.End:
                case Keys.PageDown:
                case Keys.PageUp:
                    return true;
                default:
                    return !dataGridViewWantsInputKey;
            }
        }

        public void PrepareEditingControlForEdit(bool selectAll)
        {
        }

        public DataGridView EditingControlDataGridView
        {
            get { return owner; }
            set { owner = value; }
        }

        public bool EditingControlValueChanged
        {
            get { return valueChanged; }
            set { valueChanged = value; }
        }

        public Cursor EditingPanelCursor { get { return base.Cursor; } }
        public bool RepositionEditingControlOnValueChange { get { return false; } }

        public int EditingControlRowIndex
        {
            get { return rowIndex; }
            set { rowIndex = value; }
        }

        protected override void OnValueChanged(EventArgs eventargs)
        {
            valueChanged = true;
            if (owner != null) owner.NotifyCurrentCellDirty(true);
            base.OnValueChanged(eventargs);
        }
    }

    public class MainForm : Form
    {
        DataGridView grid;
        TextBox outputBox, startBox, endBox, logBox;
        NumericUpDown avgLossMinBox, avgLossMaxBox, lengthPctMinBox, lengthPctMaxBox;
        ComboBox wavelengthBox, ghostRuleBox, intervalBox, pdfLayoutBox, reportDirectionBox, pdfTemplateBox;
        CheckBox generateSorBox, generateReportBox, generateChannelReportBox, generatePdfBox,
            generateReportExcelBox, generateReportPdfBox, includeSupervisorBox, showMobileMeasurementTimeBox;
        TextBox iorBox;
        Random rng = new Random();

        public MainForm()
        {
            Text = T("\u6a21\u62df OTDR \u5b66\u4e60\u5668\uff08\u5f00\u6e90\u7248\uff09");
            try { Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch { }
            Width = 1320;
            Height = 820;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Microsoft YaHei UI", 9F);
            BuildUi();
            AddRows(8);
        }

        void BuildUi()
        {
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2 };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 260));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 145));
            Controls.Add(root);

            var center = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 2, ColumnCount = 1 };
            center.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            center.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.Controls.Add(center, 0, 0);

            var toolbar = new FlowLayoutPanel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(225, 225, 225), Padding = new Padding(4, 3, 0, 0) };
            center.Controls.Add(toolbar, 0, 0);
            AddTool(toolbar, T("\u6279\u91cf\u884c"), delegate { AddRows(4); });
            AddTool(toolbar, "+ 1 " + T("\u884c"), delegate { AddRows(1); });
            AddTool(toolbar, T("\u5220\u9664\u884c"), delegate { DeleteSelectedRows(); });
            AddTool(toolbar, T("\u6e05\u7a7a"), delegate { grid.Rows.Clear(); RefreshRowNumbers(); });
            AddTool(toolbar, T("\u5bfc\u5165\u8868\u683c"), delegate { ImportTable(); });
            AddTool(toolbar, T("\u5bfc\u51fa\u6a21\u677f"), delegate { ExportImportTemplate(); });
            AddTool(toolbar, T("\u6307\u5b9a\u76ee\u5f55"), delegate { PickFolder(outputBox); });
            AddTool(toolbar, T("\u542f\u52a8\u5236\u4f5c"), delegate { GenerateAll(); });

            grid = new DataGridView { Dock = DockStyle.Fill, AllowUserToAddRows = false, RowHeadersWidth = 38, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill };
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.Columns.Add("no", T("\u5e8f\u53f7"));
            grid.Columns.Add("status", T("\u8fdb\u5ea6"));
            grid.Columns.Add("folder", T("\u6587\u4ef6\u5939\u540d\u79f0"));
            grid.Columns.Add("project", T("\u6587\u4ef6\u540d\u79f0"));
            grid.Columns.Add("cable", T("\u5149\u7f06\u540d\u79f0"));
            grid.Columns.Add("start", T("\u8d77\u70b9"));
            grid.Columns.Add("end", T("\u7ec8\u70b9"));
            grid.Columns.Add("length", T("\u957f\u5ea6 km"));
            grid.Columns.Add("events", T("\u4e8b\u4ef6(\u63a5\u5934)"));
            grid.Columns.Add("positions", T("\u63a5\u5934\u4f4d\u7f6e km\uff08\u53ef\u7a7a\uff0c\u591a\u4e2a\u7528\u9017\u53f7\uff09"));
            grid.Columns.Add("fiber1", T("\u5f00\u59cb\u82af\u5e8f"));
            grid.Columns.Add("fiber2", T("\u7ed3\u675f\u82af\u5e8f"));
            grid.Columns.Add("tester", T("\u6d4b\u8bd5\u4eba"));
            grid.Columns.Add(new DataGridViewDateTimePickerColumn {
                Name = "time",
                HeaderText = T("\u8d77\u59cb\u65f6\u95f4"),
                ToolTipText = "yyyy-MM-dd HH:mm:ss",
                Width = 185,
                MinimumWidth = 185,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None
            });
            grid.Columns["no"].ReadOnly = true;
            grid.Columns["no"].Width = 54;
            grid.Columns["no"].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            grid.Columns["positions"].ToolTipText = T("\u53ef\u7559\u7a7a\u968f\u673a\u751f\u6210\uff1b\u591a\u4e2a\u4f4d\u7f6e\u7528\u9017\u53f7\u5206\u9694\uff0c\u4f8b\u5982 0.300,0.700");
            grid.Columns["positions"].Width = 210;
            grid.Columns["positions"].MinimumWidth = 180;
            grid.Columns["positions"].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            grid.Columns["cable"].Visible = false;
            grid.CellEndEdit += GridCellEndEdit;
            center.Controls.Add(grid, 0, 1);

            var right = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(238, 238, 238), Padding = new Padding(8), AutoScroll = true };
            root.Controls.Add(right, 1, 0);
            BuildRightPanel(right);

            var bottom = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
            bottom.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            bottom.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.Controls.Add(bottom, 0, 1);
            root.SetColumnSpan(bottom, 2);
            var outputLine = new FlowLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(4) };
            bottom.Controls.Add(outputLine, 0, 0);
            outputLine.Controls.Add(new Label { Text = T("\u521b\u5efa\u7684\u6587\u4ef6\u653e\u5728:"), AutoSize = true, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(0, 6, 0, 0) });
            outputBox = new TextBox { Width = 520, Text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "OTDR-SOR-Simulator") };
            outputLine.Controls.Add(outputBox);
            var pick = new Button { Text = T("\u9009\u62e9"), Width = 70 };
            pick.Click += delegate { PickFolder(outputBox); };
            outputLine.Controls.Add(pick);
            logBox = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical, ReadOnly = true, BackColor = Color.White };
            bottom.Controls.Add(logBox, 0, 1);
        }

        void BuildRightPanel(Control right)
        {
            var p = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2 };
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
            right.Controls.Add(p);
            Header(p, T("\u4e00\u3001\u53c2\u6570\u4fe1\u606f"));
            wavelengthBox = Combo(p, T("\u6d4b\u8bd5\u6ce2\u957f"), new string[] { "850 nm  \u591a\u6a21", "1300 nm  \u591a\u6a21", "1310 nm  \u5355\u6a21", "1550 nm  \u5355\u6a21", "1625 nm  \u5355\u6a21" }, 2);
            avgLossMinBox = Num(p, T("\u5e73\u5747\u635f\u8017\u5c0f dB/km"), 0.190m, 0m, 5m, 3);
            avgLossMaxBox = Num(p, T("\u5e73\u5747\u635f\u8017\u5927 dB/km"), 0.240m, 0m, 5m, 3);
            lengthPctMinBox = Num(p, T("\u6d4b\u8bd5\u957f\u5ea6\u5c0f %"), 99.90m, 50m, 150m, 2);
            lengthPctMaxBox = Num(p, T("\u6d4b\u8bd5\u957f\u5ea6\u5927 %"), 100.10m, 50m, 150m, 2);
            ghostRuleBox = Combo(p, T("\u9b3c\u5f71\u89c4\u5219"), new string[] { T("\u5c0f\u4e8e 10km \u6709\u9b3c\u5f71"), T("\u59cb\u7ec8\u6709\u9b3c\u5f71"), T("\u4e0d\u751f\u6210\u9b3c\u5f71") }, 0);
            p.Controls.Add(new Label { Text = T("\u6298\u5c04\u7387"), Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft });
            iorBox = new TextBox { Text = "1.4685", Dock = DockStyle.Fill };
            p.Controls.Add(iorBox);
            startBox = TextInput(p, T("\u8d77\u70b9"), T("\u7ad9\u70b9A"));
            endBox = TextInput(p, T("\u7ec8\u70b9"), T("\u7ad9\u70b9B"));
            intervalBox = Combo(p, T("\u6587\u4ef6\u95f4\u9694"), new string[] { "45-60 \u79d2\u968f\u673a", "60-120 \u79d2\u968f\u673a", "120-300 \u79d2\u968f\u673a" }, 0);
            generateSorBox = new CheckBox { Text = T("\u751f\u6210 SOR \u6587\u4ef6"), Checked = true, AutoSize = true, Padding = new Padding(0, 6, 0, 2) };
            p.Controls.Add(generateSorBox);
            p.SetColumnSpan(generateSorBox, 2);
            generateReportBox = new CheckBox { Text = T("\u7efc\u5408\u8868\u5305\u542b\uff1a\u5149\u8870\u4e0e\u4e2d\u7ee7"), Checked = true, AutoSize = true, Padding = new Padding(0, 6, 0, 2) };
            p.Controls.Add(generateReportBox);
            p.SetColumnSpan(generateReportBox, 2);
            generateChannelReportBox = new CheckBox { Text = T("\u7efc\u5408\u8868\u5305\u542b\uff1a\u901a\u9053\u8870\u51cf"), Checked = true, AutoSize = true, Padding = new Padding(0, 2, 0, 6) };
            p.Controls.Add(generateChannelReportBox);
            p.SetColumnSpan(generateChannelReportBox, 2);
            reportDirectionBox = Combo(p, T("\u5149\u8870\u6d4b\u8bd5\u65b9\u5411"), new string[] { T("\u53cc\u5411 A-B / B-A"), T("\u5355\u5411 A-B") }, 0);
            includeSupervisorBox = new CheckBox { Text = T("\u62a5\u8868\u663e\u793a\u76d1\u7406"), Checked = false, AutoSize = true, Padding = new Padding(0, 2, 0, 6) };
            p.Controls.Add(includeSupervisorBox);
            p.SetColumnSpan(includeSupervisorBox, 2);
            generateReportExcelBox = new CheckBox { Text = T("\u751f\u6210\u7efc\u5408\u6d4b\u8bd5\u8bb0\u5f55 Excel"), Checked = true, AutoSize = true, Padding = new Padding(0, 2, 0, 2) };
            p.Controls.Add(generateReportExcelBox);
            p.SetColumnSpan(generateReportExcelBox, 2);
            generateReportPdfBox = new CheckBox { Text = T("\u751f\u6210\u7efc\u5408\u6d4b\u8bd5\u8bb0\u5f55 PDF"), Checked = true, AutoSize = true, Padding = new Padding(0, 2, 0, 6) };
            p.Controls.Add(generateReportPdfBox);
            p.SetColumnSpan(generateReportPdfBox, 2);
            generatePdfBox = new CheckBox { Text = T("\u751f\u6210 OTDR \u6d4b\u8bd5\u62a5\u544a PDF"), Checked = false, AutoSize = true, Padding = new Padding(0, 2, 0, 2) };
            p.Controls.Add(generatePdfBox);
            p.SetColumnSpan(generatePdfBox, 2);
            pdfTemplateBox = Combo(p, T("OTDR PDF \u6a21\u677f"), new string[] {
                T("\u8054\u901a\u6a21\u677f"),
                T("\u79fb\u52a8\u6a21\u677f\uff084 \u4e2a / \u9875\uff09")
            }, 0);
            showMobileMeasurementTimeBox = new CheckBox {
                Text = T("\u79fb\u52a8\u6a21\u677f\u663e\u793a\u6d4b\u91cf\u65f6\u95f4"),
                Checked = true,
                Enabled = pdfTemplateBox.SelectedIndex == 1,
                AutoSize = true
            };
            p.Controls.Add(showMobileMeasurementTimeBox);
            p.SetColumnSpan(showMobileMeasurementTimeBox, 2);
            pdfLayoutBox = Combo(p, T("PDF \u6bcf\u9875 SOR \u6570\u91cf"), new string[] {
                T("1 \u4e2a / \u9875\uff08\u5b8c\u6574\u62a5\u544a\uff09"),
                T("2 \u4e2a / \u9875"),
                T("4 \u4e2a / \u9875"),
                T("6 \u4e2a / \u9875")
            }, 3);
            pdfTemplateBox.SelectedIndexChanged += delegate {
                bool mobileTemplate = pdfTemplateBox.SelectedIndex == 1;
                showMobileMeasurementTimeBox.Enabled = mobileTemplate;
                if (mobileTemplate) pdfLayoutBox.SelectedIndex = 2;
            };
        }

        void AddTool(FlowLayoutPanel p, string text, EventHandler h) { var b = new Button { Text = text, Width = 86, Height = 26 }; b.Click += h; p.Controls.Add(b); }
        void Header(TableLayoutPanel p, string text) { p.Controls.Add(new Label { Text = text, Font = new Font(Font, FontStyle.Bold), Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter }, 0, p.RowCount); p.SetColumnSpan(p.Controls[p.Controls.Count - 1], 2); }
        NumericUpDown Num(TableLayoutPanel p, string label, decimal value, decimal min, decimal max, int decimals) { p.Controls.Add(new Label { Text = label, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }); var n = new NumericUpDown { Minimum = min, Maximum = max, Value = value, DecimalPlaces = decimals, Increment = decimals == 0 ? 1 : 0.01m, Dock = DockStyle.Fill }; p.Controls.Add(n); return n; }
        TextBox TextInput(TableLayoutPanel p, string label, string value) { p.Controls.Add(new Label { Text = label, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }); var t = new TextBox { Text = value, Dock = DockStyle.Fill }; p.Controls.Add(t); return t; }
        ComboBox Combo(TableLayoutPanel p, string label, string[] items, int selected) { p.Controls.Add(new Label { Text = label, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }); var c = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill }; c.Items.AddRange(items); c.SelectedIndex = selected; p.Controls.Add(c); return c; }

        void AddRows(int count)
        {
            int start = grid == null ? 0 : grid.Rows.Count;
            DateTime firstTime = DateTime.Now.AddMinutes(start);
            for (int i = 0; i < count; i++)
            {
                int n = start + i + 1;
                grid.Rows.Add(n.ToString(), T("\u672a\u5f00\u59cb"), "", "", "",
                    startBox == null ? T("\u7ad9\u70b9A") : startBox.Text,
                    endBox == null ? T("\u7ad9\u70b9B") : endBox.Text,
                    "1.0", "0", "", "1", "24", "", firstTime.AddMinutes(i));
            }
            RefreshRowNumbers();
        }

        static bool TryParseInputTime(string text, out DateTime value)
        {
            value = DateTime.MinValue;
            string input = (text ?? "").Trim();
            string[] formats = new string[] { "yyyy-MM-dd HH:mm:ss", "yyyyMMdd HHmmss", "yyyyMMddHHmmss" };
            if (DateTime.TryParseExact(input, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out value)) return true;
            double serial;
            if (Double.TryParse(input, NumberStyles.Float, CultureInfo.InvariantCulture, out serial) && serial >= 1 && serial <= 2958465)
            {
                try { value = DateTime.FromOADate(serial); return true; }
                catch { }
            }
            return false;
        }

        void ImportTable()
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = T("\u9009\u62e9\u6279\u91cf\u5bfc\u5165\u8868\u683c");
                dialog.Filter = "Excel \u5de5\u4f5c\u7c3f (*.xlsx)|*.xlsx";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    List<BatchImportRow> imported = BatchTableImporter.Read(dialog.FileName);
                    if (imported.Count == 0) throw new InvalidOperationException(T("\u8868\u683c\u4e2d\u6ca1\u6709\u53ef\u5bfc\u5165\u7684\u6570\u636e\u884c\u3002"));
                    List<object[]> prepared = new List<object[]>();
                    foreach (BatchImportRow item in imported)
                    {
                        double length;
                        int events, firstCore, lastCore;
                        DateTime startTime;
                        if (!Double.TryParse(item.LengthKm, NumberStyles.Float, CultureInfo.InvariantCulture, out length) || length <= 0)
                            throw new InvalidOperationException(T("Excel \u7b2c ") + item.SourceRow + T(" \u884c\u7684\u957f\u5ea6\u4e0d\u6b63\u786e\u3002"));
                        if (!Int32.TryParse(item.Events, out events) || events < 0)
                            throw new InvalidOperationException(T("Excel \u7b2c ") + item.SourceRow + T(" \u884c\u7684\u4e8b\u4ef6\uff08\u63a5\u5934\uff09\u4e0d\u6b63\u786e\u3002"));
                        double[] positions = ParseSplicePositions(item.SplicePositions, length, item.SourceRow);
                        if (positions != null) events = positions.Length;
                        if (!Int32.TryParse(item.FiberStart, out firstCore) || !Int32.TryParse(item.FiberEnd, out lastCore) ||
                            firstCore < 1 || lastCore < firstCore || lastCore > 288)
                            throw new InvalidOperationException(T("Excel \u7b2c ") + item.SourceRow + T(" \u884c\u7684\u82af\u5e8f\u5fc5\u987b\u5728 1-288 \u4e4b\u95f4\uff0c\u4e14\u7ed3\u675f\u82af\u5e8f\u4e0d\u80fd\u5c0f\u4e8e\u5f00\u59cb\u82af\u5e8f\u3002"));
                        if (!TryParseInputTime(item.StartTime, out startTime))
                            throw new InvalidOperationException(T("Excel \u7b2c ") + item.SourceRow + T(" \u884c\u7684\u8d77\u59cb\u65f6\u95f4\u4e0d\u6b63\u786e\uff0c\u8bf7\u4f7f\u7528 yyyy-MM-dd HH:mm:ss\u3002"));
                        string start = String.IsNullOrWhiteSpace(item.Start) ? startBox.Text : item.Start.Trim();
                        string end = String.IsNullOrWhiteSpace(item.End) ? endBox.Text : item.End.Trim();
                        prepared.Add(new object[] {
                            "", T("\u672a\u5f00\u59cb"), item.FolderName, item.FileName, "", start, end,
                            length.ToString("0.####", CultureInfo.InvariantCulture), events.ToString(),
                            FormatSplicePositions(positions), firstCore.ToString(), lastCore.ToString(), item.Tester, startTime
                        });
                    }
                    if (grid.Rows.Count > 0 &&
                        MessageBox.Show(this, T("\u5bfc\u5165\u8868\u683c\u5c06\u66ff\u6362\u5f53\u524d\u5217\u8868\uff0c\u662f\u5426\u7ee7\u7eed\uff1f"), T("\u5bfc\u5165\u8868\u683c"), MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                        return;
                    grid.Rows.Clear();
                    foreach (object[] values in prepared) grid.Rows.Add(values);
                    RefreshRowNumbers();
                    Log(T("\u5df2\u4ece\u8868\u683c\u5bfc\u5165 ") + prepared.Count + T(" \u884c\u6570\u636e"));
                    MessageBox.Show(this, T("\u5df2\u6210\u529f\u5bfc\u5165 ") + prepared.Count + T(" \u884c\u3002"), T("\u5bfc\u5165\u5b8c\u6210"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, ex.Message, T("\u5bfc\u5165\u5931\u8d25"), MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        void ExportImportTemplate()
        {
            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Title = T("\u5bfc\u51fa\u6279\u91cf\u5bfc\u5165\u6a21\u677f");
                dialog.Filter = "Excel \u5de5\u4f5c\u7c3f (*.xlsx)|*.xlsx";
                dialog.FileName = T("OTDR\u6279\u91cf\u5bfc\u5165\u6a21\u677f.xlsx");
                dialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    OpticalReportWriter.WriteImportTemplate(dialog.FileName);
                    MessageBox.Show(this, T("\u5bfc\u5165\u6a21\u677f\u5df2\u751f\u6210\u3002"), T("\u5b8c\u6210"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, ex.Message, T("\u6a21\u677f\u751f\u6210\u5931\u8d25"), MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        void DeleteSelectedRows()
        {
            if (grid == null || grid.SelectedRows.Count == 0) return;
            List<DataGridViewRow> rows = new List<DataGridViewRow>();
            foreach (DataGridViewRow row in grid.SelectedRows)
            {
                if (!row.IsNewRow) rows.Add(row);
            }
            rows.Sort(delegate(DataGridViewRow a, DataGridViewRow b) { return b.Index.CompareTo(a.Index); });
            foreach (DataGridViewRow row in rows)
            {
                grid.Rows.Remove(row);
            }
            RefreshRowNumbers();
        }

        void RefreshRowNumbers()
        {
            if (grid == null || !grid.Columns.Contains("no")) return;
            for (int i = 0; i < grid.Rows.Count; i++)
            {
                grid.Rows[i].Cells["no"].Value = (i + 1).ToString();
            }
        }

        class OutputBatch
        {
            public string FolderName;
            public string ReportBaseName;
            public string OutputDirectory;
            public List<GeneratedRecord> Records = new List<GeneratedRecord>();
        }

        OutputBatch GetOutputBatch(string folderName, string projectName, string rootDirectory,
            List<OutputBatch> batches, Dictionary<string, OutputBatch> byBatch)
        {
            string safeFolder = CleanFolderName(folderName);
            string reportBaseName = String.IsNullOrWhiteSpace(safeFolder)
                ? CleanReportBaseName(projectName)
                : safeFolder;
            string key = String.IsNullOrWhiteSpace(safeFolder)
                ? "FILE:" + reportBaseName
                : "FOLDER:" + safeFolder;
            OutputBatch batch;
            if (byBatch.TryGetValue(key, out batch)) return batch;
            batch = new OutputBatch {
                FolderName = safeFolder,
                ReportBaseName = reportBaseName,
                OutputDirectory = String.IsNullOrWhiteSpace(safeFolder)
                    ? rootDirectory
                    : Path.Combine(rootDirectory, safeFolder)
            };
            Directory.CreateDirectory(batch.OutputDirectory);
            byBatch.Add(key, batch);
            batches.Add(batch);
            return batch;
        }

        string CleanReportBaseName(string value)
        {
            string name = (value ?? "").Trim();
            if (name.EndsWith(".sor", StringComparison.OrdinalIgnoreCase))
                name = name.Substring(0, name.Length - 4).TrimEnd();
            name = CleanFolderName(name);
            return String.IsNullOrWhiteSpace(name) ? "OTDR" : name;
        }

        string CleanFolderName(string value)
        {
            string name = (value ?? "").Trim();
            if (name.Length == 0) return "";
            foreach (char invalid in Path.GetInvalidFileNameChars()) name = name.Replace(invalid, '_');
            name = name.TrimEnd(' ', '.');
            if (name.Length > 120) name = name.Substring(0, 120).TrimEnd(' ', '.');
            string upper = name.ToUpperInvariant();
            if (upper == "CON" || upper == "PRN" || upper == "AUX" || upper == "NUL" ||
                upper == "COM1" || upper == "COM2" || upper == "COM3" || upper == "COM4" ||
                upper == "COM5" || upper == "COM6" || upper == "COM7" || upper == "COM8" || upper == "COM9" ||
                upper == "LPT1" || upper == "LPT2" || upper == "LPT3" || upper == "LPT4" ||
                upper == "LPT5" || upper == "LPT6" || upper == "LPT7" || upper == "LPT8" || upper == "LPT9")
                name = "_" + name;
            return name;
        }

        void GenerateAll()
        {
            try
            {
                if (grid.Rows.Count == 0) AddRows(1);
                string rootDirectory = outputBox.Text;
                Directory.CreateDirectory(rootDirectory);
                bool outputSor = generateSorBox == null || generateSorBox.Checked;
                int ok = 0;
                HashSet<int> usedAverageLoss = new HashSet<int>();
                HashSet<int> usedReturnLoss = new HashSet<int>();
                List<OutputBatch> outputBatches = new List<OutputBatch>();
                Dictionary<string, OutputBatch> batchByFolder =
                    new Dictionary<string, OutputBatch>(StringComparer.OrdinalIgnoreCase);
                foreach (DataGridViewRow row in grid.Rows)
                {
                    OtdrJob rowJob = JobFromRow(row);
                    string rowProjectName = String.IsNullOrWhiteSpace(rowJob.Project)
                        ? "OTDR_" + (row.Index + 1).ToString("000")
                        : rowJob.Project;
                    OutputBatch outputBatch = GetOutputBatch(
                        Convert.ToString(row.Cells["folder"].Value), rowProjectName, rootDirectory,
                        outputBatches, batchByFolder);
                    SorWriter.EnsureSplicePositions(rowJob);
                    DateTime nextTime = rowJob.Time;
                    int firstCore, lastCore;
                    GetFiberRange(row, out firstCore, out lastCore);
                    int rowCount = 0;
                    for (int core = firstCore; core <= lastCore; core++)
                    {
                        OtdrJob job = CopyJob(rowJob);
                        job.LengthKm = VaryLengthBySettings(rowJob.LengthKm);
                        if (job.SplicePositionsKm != null && job.SplicePositionsKm.Length > 0)
                            job.LengthKm = Math.Max(job.LengthKm, job.SplicePositionsKm[job.SplicePositionsKm.Length - 1] + 0.001);
                        job.RangeKm = AutoRangeKm(job.LengthKm);
                        job.FiberStart = core.ToString();
                        job.FiberEnd = core.ToString();
                        job.LossDbPerKm = NextAverageLoss(usedAverageLoss);
                        job.InsertLoss = VaryByPercent(job.LengthKm * job.LossDbPerKm, 0.1);
                        job.ReturnLossDb = NextReturnLoss(usedReturnLoss);
                        job.EndReflectanceDb = -Math.Min(60.0, job.ReturnLossDb + NextDouble(6.0, 10.0));
                        job.Time = nextTime;
                        SorWriter.EnsureSpliceLosses(job);
                        string name = Clean(rowProjectName) + "_" + core.ToString("000") + "\u82af.sor";
                        string path = Path.Combine(outputBatch.OutputDirectory, name);
                        if (outputSor)
                        {
                            byte[] sor = SorWriter.Create(job);
                            File.WriteAllBytes(path, sor);
                            File.SetCreationTime(path, job.Time);
                            File.SetLastWriteTime(path, job.Time);
                            File.SetLastAccessTime(path, job.Time);
                        }
                        GeneratedRecord generated = new GeneratedRecord {
                            RowNumber = row.Index + 1, FileName = name, FilePath = path,
                            InputLengthKm = rowJob.LengthKm, Job = job
                        };
                        outputBatch.Records.Add(generated);
                        nextTime = nextTime.AddSeconds(NextIntervalSeconds());
                        rowCount++;
                        ok++;
                    }
                    row.Cells["status"].Value = T("\u5df2\u5b8c\u6210 ") + rowCount + T("\u82af");
                    Log(T("\u7b2c ") + (row.Index + 1) +
                        (outputSor ? T(" \u884c\u5df2\u751f\u6210 ") + rowCount + T(" \u4e2a SOR")
                                   : T(" \u884c\u5df2\u5904\u7406 ") + rowCount + T(" \u82af\uff08\u672a\u751f\u6210 SOR\uff09")));
                }
                bool includeLossRelay = generateReportBox != null && generateReportBox.Checked;
                bool includeChannel = generateChannelReportBox != null && generateChannelReportBox.Checked;
                bool outputReportExcel = generateReportExcelBox != null && generateReportExcelBox.Checked;
                bool outputReportPdf = generateReportPdfBox != null && generateReportPdfBox.Checked;
                int[] layoutCounts = new int[] { 1, 2, 4, 6 };
                int layoutIndex = pdfLayoutBox == null ? 3 : Math.Max(0, Math.Min(3, pdfLayoutBox.SelectedIndex));
                string pdfTemplate = pdfTemplateBox != null && pdfTemplateBox.SelectedIndex == 1
                    ? "\u79fb\u52a8" : "\u8054\u901a";
                foreach (OutputBatch batch in outputBatches)
                {
                    if (batch.Records.Count == 0) continue;
                    string location = String.IsNullOrWhiteSpace(batch.FolderName)
                        ? batch.ReportBaseName : batch.FolderName;
                    if ((includeLossRelay || includeChannel) && (outputReportExcel || outputReportPdf))
                    {
                        ComprehensiveReportResult reportResult = ComprehensiveReportGenerator.Write(
                            batch.OutputDirectory, batch.Records, includeLossRelay, includeChannel,
                            outputReportExcel, outputReportPdf,
                            batch.ReportBaseName + T("(\u5149\u8870\u4e2d\u7ee7\u8868)"));
                        if (reportResult.ExcelWritten)
                            Log(location + " - " + T("\u5df2\u751f\u6210\u7efc\u5408\u6d4b\u8bd5\u8bb0\u5f55\uff1a") + Path.GetFileName(reportResult.ExcelPath));
                        if (reportResult.PdfWritten)
                            Log(location + " - " + T("\u5df2\u751f\u6210\u7efc\u5408\u8868 PDF\uff1a") + Path.GetFileName(reportResult.PdfPath));
                        else if (outputReportPdf)
                            Log(location + " - " + T("\u7efc\u5408\u8868 PDF \u751f\u6210\u5931\u8d25\uff1a") + reportResult.PdfError);
                    }
                    if (generatePdfBox != null && generatePdfBox.Checked)
                    {
                        string pdfPath = Path.Combine(batch.OutputDirectory,
                            batch.ReportBaseName + T("OTDR\u6d4b\u8bd5\u62a5\u544a.pdf"));
                        NordsonPdfWriter.Write(pdfPath, batch.Records, layoutCounts[layoutIndex],
                            pdfTemplate, showMobileMeasurementTimeBox.Checked);
                        Log(location + " - " + T("\u5df2\u751f\u6210 PDF\uff1a") + Path.GetFileName(pdfPath));
                    }
                }
                string completed = outputSor
                    ? T("\u5df2\u751f\u6210 ") + ok + T(" \u4e2a SOR \u6587\u4ef6")
                    : T("\u5df2\u5b8c\u6210 ") + ok + T(" \u82af\uff0c\u672a\u751f\u6210 SOR \u6587\u4ef6");
                MessageBox.Show(this, completed, T("\u5b8c\u6210"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, T("\u751f\u6210\u5931\u8d25"), MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        OtdrJob JobFromRow(DataGridViewRow r)
        {
            DateTime startTime;
            object timeValue = r.Cells["time"].Value;
            if (timeValue is DateTime)
                startTime = (DateTime)timeValue;
            else if (!TryParseInputTime(Convert.ToString(timeValue), out startTime))
                throw new InvalidOperationException(T("\u7b2c ") + (r.Index + 1) + T(" \u884c\u7684\u8d77\u59cb\u65f6\u95f4\u683c\u5f0f\u4e0d\u6b63\u786e\uff0c\u8bf7\u4f7f\u7528 yyyy-MM-dd HH:mm:ss\uff0c\u4f8b\u5982 2026-07-29 18:01:03"));
            double len = ParseD(r.Cells["length"].Value, 1.0);
            int events = (int)ParseD(r.Cells["events"].Value, 1);
            double[] positions = ParseSplicePositions(Convert.ToString(r.Cells["positions"].Value), len, r.Index + 1);
            if (positions != null) events = positions.Length;
            return new OtdrJob {
                Project = Convert.ToString(r.Cells["project"].Value),
                Cable = "",
                Start = Convert.ToString(r.Cells["start"].Value),
                End = Convert.ToString(r.Cells["end"].Value),
                LengthKm = len,
                RangeKm = AutoRangeKm(len),
                EventCount = events,
                SplicePositionsKm = positions,
                FiberStart = Convert.ToString(r.Cells["fiber1"].Value),
                FiberEnd = Convert.ToString(r.Cells["fiber2"].Value),
                Time = startTime,
                Wavelength = WavelengthValue(),
                LossDbPerKm = NextAverageLoss(),
                LossMinDbPerKm = (double)avgLossMinBox.Value,
                LossMaxDbPerKm = (double)avgLossMaxBox.Value,
                LaunchPowerDbm = NextDouble(7.0, 15.0),
                SpliceMin = 0.08,
                SpliceMax = 0.14,
                InsertLoss = 0,
                EventPositionMinPct = 99.5,
                EventPositionMaxPct = 100.5,
                GhostRule = Convert.ToString(ghostRuleBox.SelectedItem),
                Ior = ParseD(iorBox.Text, 1.4685),
                Operator = Convert.ToString(r.Cells["tester"].Value).Trim(),
                Customer = "",
                Device = "Simulated OTDR",
                PulseNs = 50,
                DurationSec = 15,
                LossDirectionCount = reportDirectionBox != null && reportDirectionBox.SelectedIndex == 1 ? 1 : 2,
                IncludeSupervisor = includeSupervisorBox != null && includeSupervisorBox.Checked
            };
        }

        static double[] ParseSplicePositions(string text, double lengthKm, int sourceRow)
        {
            if (String.IsNullOrWhiteSpace(text)) return null;
            string[] parts = text.Split(new char[] { ',', '\uff0c', ';', '\uff1b', '|', ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            List<double> values = new List<double>();
            foreach (string part in parts)
            {
                double value;
                if (!Double.TryParse(part.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out value))
                    throw new InvalidOperationException(T("\u7b2c ") + sourceRow + T(" \u884c\u7684\u63a5\u5934\u4f4d\u7f6e\u4e0d\u6b63\u786e\uff0c\u591a\u4e2a\u4f4d\u7f6e\u8bf7\u7528\u9017\u53f7\u5206\u9694\u3002"));
                if (value <= 0 || value >= lengthKm)
                    throw new InvalidOperationException(T("\u7b2c ") + sourceRow + T(" \u884c\u7684\u63a5\u5934\u4f4d\u7f6e\u5fc5\u987b\u5927\u4e8e 0 \u4e14\u5c0f\u4e8e\u5149\u7f06\u957f\u5ea6\u3002"));
                values.Add(Math.Round(value, 4));
            }
            values.Sort();
            for (int i = 1; i < values.Count; i++)
            {
                if (Math.Abs(values[i] - values[i - 1]) < 0.0001)
                    throw new InvalidOperationException(T("\u7b2c ") + sourceRow + T(" \u884c\u5b58\u5728\u91cd\u590d\u7684\u63a5\u5934\u4f4d\u7f6e\u3002"));
            }
            return values.ToArray();
        }

        static string FormatSplicePositions(double[] positions)
        {
            if (positions == null || positions.Length == 0) return "";
            string[] values = new string[positions.Length];
            for (int i = 0; i < positions.Length; i++)
                values[i] = positions[i].ToString("0.####", CultureInfo.InvariantCulture);
            return String.Join(",", values);
        }

        void GridCellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || grid.Columns[e.ColumnIndex].Name != "positions") return;
            try
            {
                DataGridViewRow row = grid.Rows[e.RowIndex];
                double length = ParseD(row.Cells["length"].Value, 1.0);
                double[] positions = ParseSplicePositions(Convert.ToString(row.Cells["positions"].Value), length, e.RowIndex + 1);
                if (positions == null) return;
                row.Cells["positions"].Value = FormatSplicePositions(positions);
                row.Cells["events"].Value = positions.Length.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, T("\u63a5\u5934\u4f4d\u7f6e\u4e0d\u6b63\u786e"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        int WavelengthValue()
        {
            string s = Convert.ToString(wavelengthBox.SelectedItem);
            if (s.Contains("1310")) return 1310;
            if (s.Contains("1625")) return 1625;
            if (s.Contains("1300")) return 1300;
            if (s.Contains("850")) return 850;
            return 1550;
        }
        double NextAverageLoss()
        {
            return NextAverageLoss(null);
        }
        double NextAverageLoss(HashSet<int> used)
        {
            double min = (double)avgLossMinBox.Value;
            double max = (double)avgLossMaxBox.Value;
            if (max < min) { double t = min; min = max; max = t; }
            int minUnit = (int)Math.Round(min * 1000.0);
            int maxUnit = (int)Math.Round(max * 1000.0);
            if (maxUnit < minUnit) { int t = minUnit; minUnit = maxUnit; maxUnit = t; }
            int span = Math.Max(1, maxUnit - minUnit + 1);
            for (int tries = 0; tries < span * 2; tries++)
            {
                int unit = minUnit + rng.Next(span);
                if (used == null || used.Add(unit)) return unit / 1000.0;
            }
            for (int unit = minUnit; unit <= maxUnit; unit++)
            {
                if (used == null || used.Add(unit)) return unit / 1000.0;
            }
            return (minUnit + rng.Next(span)) / 1000.0;
        }
        double NextReturnLoss(HashSet<int> used)
        {
            const int minUnit = 40000;
            const int maxUnit = 45000;
            int span = maxUnit - minUnit + 1;
            for (int tries = 0; tries < span * 2; tries++)
            {
                int unit = minUnit + rng.Next(span);
                if (used == null || used.Add(unit)) return unit / 1000.0;
            }
            for (int unit = minUnit; unit <= maxUnit; unit++)
            {
                if (used == null || used.Add(unit)) return unit / 1000.0;
            }
            return (minUnit + rng.Next(span)) / 1000.0;
        }
        double AutoRangeKm(double lengthKm)
        {
            if (lengthKm < 0.5) return 1.0;
            if (lengthKm <= 1.0) return 2.0;
            if (lengthKm <= 2.0) return 5.0;
            if (lengthKm <= 5.0) return 10.0;
            if (lengthKm <= 10.0) return 20.0;
            if (lengthKm <= 25.0) return 50.0;
            if (lengthKm <= 50.0) return 100.0;
            return Math.Ceiling(lengthKm / 50.0) * 50.0;
        }
        void GetFiberRange(DataGridViewRow row, out int firstCore, out int lastCore)
        {
            firstCore = ParseInt(row.Cells["fiber1"].Value, 1);
            lastCore = ParseInt(row.Cells["fiber2"].Value, firstCore);
            if (firstCore < 1) firstCore = 1;
            if (lastCore < firstCore) lastCore = firstCore;
            if (lastCore > 288) lastCore = 288;
            if (lastCore - firstCore + 1 > 288) lastCore = firstCore + 287;
        }
        double NextDouble(double a, double b) { if (b < a) { double t = a; a = b; b = t; } return a + rng.NextDouble() * (b - a); }
        double VaryLengthBySettings(double value)
        {
            double min = (double)lengthPctMinBox.Value;
            double max = (double)lengthPctMaxBox.Value;
            return value * NextDouble(min, max) / 100.0;
        }
        int NextIntervalSeconds()
        {
            int selected = intervalBox == null ? 0 : intervalBox.SelectedIndex;
            if (selected == 1) return rng.Next(60, 121);
            if (selected == 2) return rng.Next(120, 301);
            return rng.Next(45, 61);
        }
        double VaryByPercent(double value, double percent)
        {
            if (value == 0) return 0;
            double factor = 1.0 + NextDouble(-percent, percent) / 100.0;
            return value * factor;
        }
        OtdrJob CopyJob(OtdrJob j)
        {
            return new OtdrJob {
                Project = j.Project,
                Cable = j.Cable,
                Start = j.Start,
                End = j.End,
                FiberStart = j.FiberStart,
                FiberEnd = j.FiberEnd,
                Operator = j.Operator,
                Customer = j.Customer,
                Device = j.Device,
                LengthKm = j.LengthKm,
                RangeKm = j.RangeKm,
                LossDbPerKm = j.LossDbPerKm,
                LossMinDbPerKm = j.LossMinDbPerKm,
                LossMaxDbPerKm = j.LossMaxDbPerKm,
                LaunchPowerDbm = j.LaunchPowerDbm,
                SpliceMin = j.SpliceMin,
                SpliceMax = j.SpliceMax,
                InsertLoss = j.InsertLoss,
                ReturnLossDb = j.ReturnLossDb,
                EndReflectanceDb = j.EndReflectanceDb,
                EventPositionMinPct = j.EventPositionMinPct,
                EventPositionMaxPct = j.EventPositionMaxPct,
                Ior = j.Ior,
                EventCount = j.EventCount,
                Wavelength = j.Wavelength,
                PulseNs = j.PulseNs,
                DurationSec = j.DurationSec,
                LossDirectionCount = j.LossDirectionCount,
                IncludeSupervisor = j.IncludeSupervisor,
                GhostRule = j.GhostRule,
                Time = j.Time,
                SpliceLosses = j.SpliceLosses == null ? null : (double[])j.SpliceLosses.Clone(),
                SplicePositionsKm = j.SplicePositionsKm == null ? null : (double[])j.SplicePositionsKm.Clone()
            };
        }
        double ParseD(object v, double d) { double x; return Double.TryParse(Convert.ToString(v), out x) ? x : d; }
        int ParseInt(object v, int d) { int x; return Int32.TryParse(Convert.ToString(v), out x) ? x : d; }
        string Clean(string s) { foreach (char c in Path.GetInvalidFileNameChars()) s = s.Replace(c, '_'); return String.IsNullOrWhiteSpace(s) ? "OTDR" : s.Trim(); }
        void PickFolder(TextBox box) { using (var d = new FolderBrowserDialog()) { if (Directory.Exists(box.Text)) d.SelectedPath = box.Text; if (d.ShowDialog(this) == DialogResult.OK) box.Text = d.SelectedPath; } }
        void Log(string s) { logBox.AppendText(DateTime.Now.ToString("HH:mm:ss ") + s + "\r\n"); }
        static string T(string s) { return s; }
    }

    public class BatchImportRow
    {
        public int SourceRow;
        public string FolderName, FileName, Start, End, LengthKm, Events, SplicePositions,
            FiberStart, FiberEnd, Tester, StartTime;
    }

    public static class BatchTableImporter
    {
        public static List<BatchImportRow> Read(string path)
        {
            using (FileStream file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                List<string> sharedStrings = ReadSharedStrings(zip);
                ZipArchiveEntry sheetEntry = FindFirstSheet(zip);
                if (sheetEntry == null) throw new InvalidOperationException("Excel 文件中没有可读取的工作表。");
                List<SheetRow> rows = ReadSheetRows(sheetEntry, sharedStrings);
                if (rows.Count == 0) return new List<BatchImportRow>();

                int headerIndex = -1;
                Dictionary<int, string> headers = null;
                for (int i = 0; i < rows.Count; i++)
                {
                    Dictionary<int, string> candidate = rows[i].Cells;
                    int matches = 0;
                    if (FindHeader(candidate, "文件名称", "文件名", "工单项目", "项目") >= 0) matches++;
                    if (FindHeader(candidate, "长度km", "长度") >= 0) matches++;
                    if (FindHeader(candidate, "开始芯序", "起始芯序") >= 0) matches++;
                    if (FindHeader(candidate, "结束芯序", "终止芯序") >= 0) matches++;
                    if (FindHeader(candidate, "起始时间", "测量时间", "时间") >= 0 ||
                        (FindHeader(candidate, "年", "年份") >= 0 && FindHeader(candidate, "月", "月份") >= 0 &&
                         FindHeader(candidate, "日", "日期") >= 0)) matches++;
                    if (matches >= 4) { headerIndex = i; headers = candidate; break; }
                }
                if (headerIndex < 0)
                    throw new InvalidOperationException("未找到导入表头。请先使用软件中的“导出模板”生成标准模板。");

                int folderCol = FindHeader(headers, "文件夹名称", "文件夹", "分类");
                int fileCol = FindHeader(headers, "文件名称", "文件名", "工单项目", "项目");
                int startCol = FindHeader(headers, "起点", "始端");
                int endCol = FindHeader(headers, "终点", "末端");
                int lengthCol = FindHeader(headers, "长度km", "长度");
                int eventsCol = FindHeader(headers, "事件接头", "接头数", "事件");
                int positionsCol = FindHeader(headers, "接头位置km", "接头位置", "事件位置");
                int firstCol = FindHeader(headers, "开始芯序", "起始芯序");
                int lastCol = FindHeader(headers, "结束芯序", "终止芯序");
                int testerCol = FindHeader(headers, "测试人", "测试人员", "操作人");
                int timeCol = FindHeader(headers, "起始时间", "测量时间", "时间");
                int yearCol = FindHeader(headers, "年", "年份");
                int monthCol = FindHeader(headers, "月", "月份");
                int dayCol = FindHeader(headers, "日", "日期");
                int hourCol = FindHeader(headers, "时", "小时");
                int minuteCol = FindHeader(headers, "分", "分钟");
                int secondCol = FindHeader(headers, "秒", "秒钟");
                bool hasSplitTime = yearCol >= 0 && monthCol >= 0 && dayCol >= 0 &&
                    hourCol >= 0 && minuteCol >= 0 && secondCol >= 0;
                if (lengthCol < 0 || firstCol < 0 || lastCol < 0 || (timeCol < 0 && !hasSplitTime))
                    throw new InvalidOperationException("模板必须包含：长度 km、开始芯序、结束芯序，以及完整的时间列。");

                List<BatchImportRow> result = new List<BatchImportRow>();
                for (int i = headerIndex + 1; i < rows.Count; i++)
                {
                    SheetRow row = rows[i];
                    if (IsBlank(row.Cells)) continue;
                    BatchImportRow item = new BatchImportRow();
                    item.SourceRow = row.Number;
                    item.FolderName = Get(row.Cells, folderCol);
                    item.FileName = Get(row.Cells, fileCol);
                    item.Start = Get(row.Cells, startCol);
                    item.End = Get(row.Cells, endCol);
                    item.LengthKm = Get(row.Cells, lengthCol);
                    item.Events = Get(row.Cells, eventsCol);
                    item.SplicePositions = Get(row.Cells, positionsCol);
                    item.FiberStart = Get(row.Cells, firstCol);
                    item.FiberEnd = Get(row.Cells, lastCol);
                    item.Tester = Get(row.Cells, testerCol);
                    if (timeCol >= 0)
                    {
                        item.StartTime = Get(row.Cells, timeCol);
                    }
                    else
                    {
                        item.StartTime =
                            Get(row.Cells, yearCol).PadLeft(4, '0') + "-" +
                            Get(row.Cells, monthCol).PadLeft(2, '0') + "-" +
                            Get(row.Cells, dayCol).PadLeft(2, '0') + " " +
                            Get(row.Cells, hourCol).PadLeft(2, '0') + ":" +
                            Get(row.Cells, minuteCol).PadLeft(2, '0') + ":" +
                            Get(row.Cells, secondCol).PadLeft(2, '0');
                    }
                    if (String.IsNullOrWhiteSpace(item.Events)) item.Events = "0";
                    result.Add(item);
                }
                return result;
            }
        }

        static List<string> ReadSharedStrings(ZipArchive zip)
        {
            List<string> result = new List<string>();
            ZipArchiveEntry entry = zip.GetEntry("xl/sharedStrings.xml");
            if (entry == null) return result;
            using (Stream stream = entry.Open())
            {
                XDocument doc = XDocument.Load(stream);
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                foreach (XElement item in doc.Descendants(ns + "si"))
                {
                    StringBuilder text = new StringBuilder();
                    foreach (XElement part in item.Descendants(ns + "t")) text.Append(part.Value);
                    result.Add(text.ToString());
                }
            }
            return result;
        }

        static ZipArchiveEntry FindFirstSheet(ZipArchive zip)
        {
            ZipArchiveEntry workbookEntry = zip.GetEntry("xl/workbook.xml");
            ZipArchiveEntry relsEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
            if (workbookEntry != null && relsEntry != null)
            {
                string relationId = null;
                using (Stream stream = workbookEntry.Open())
                {
                    XDocument doc = XDocument.Load(stream);
                    XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                    XNamespace rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                    XElement first = null;
                    foreach (XElement sheet in doc.Descendants(ns + "sheet")) { first = sheet; break; }
                    if (first != null)
                    {
                        XAttribute id = first.Attribute(rel + "id");
                        if (id != null) relationId = id.Value;
                    }
                }
                if (!String.IsNullOrEmpty(relationId))
                {
                    using (Stream stream = relsEntry.Open())
                    {
                        XDocument doc = XDocument.Load(stream);
                        XNamespace ns = "http://schemas.openxmlformats.org/package/2006/relationships";
                        foreach (XElement relation in doc.Descendants(ns + "Relationship"))
                        {
                            XAttribute id = relation.Attribute("Id");
                            if (id == null || id.Value != relationId) continue;
                            XAttribute targetAttribute = relation.Attribute("Target");
                            string target = targetAttribute == null ? "" : targetAttribute.Value;
                            target = target.Replace('\\', '/').TrimStart('/');
                            if (!target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase)) target = "xl/" + target;
                            ZipArchiveEntry found = zip.GetEntry(target);
                            if (found != null) return found;
                        }
                    }
                }
            }
            return zip.GetEntry("xl/worksheets/sheet1.xml");
        }

        static List<SheetRow> ReadSheetRows(ZipArchiveEntry entry, List<string> sharedStrings)
        {
            List<SheetRow> result = new List<SheetRow>();
            using (Stream stream = entry.Open())
            {
                XDocument doc = XDocument.Load(stream);
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                foreach (XElement rowElement in doc.Descendants(ns + "row"))
                {
                    SheetRow row = new SheetRow();
                    int parsedRow;
                    XAttribute rowAttribute = rowElement.Attribute("r");
                    row.Number = Int32.TryParse(rowAttribute == null ? "" : rowAttribute.Value, out parsedRow) ? parsedRow : result.Count + 1;
                    foreach (XElement cell in rowElement.Elements(ns + "c"))
                    {
                        XAttribute referenceAttribute = cell.Attribute("r");
                        string reference = referenceAttribute == null ? "" : referenceAttribute.Value;
                        int column = ColumnIndex(reference);
                        if (column < 0) continue;
                        row.Cells[column] = CellValue(cell, ns, sharedStrings);
                    }
                    result.Add(row);
                }
            }
            return result;
        }

        static string CellValue(XElement cell, XNamespace ns, List<string> sharedStrings)
        {
            XAttribute typeAttribute = cell.Attribute("t");
            string type = typeAttribute == null ? "" : typeAttribute.Value;
            if (type == "inlineStr")
            {
                StringBuilder text = new StringBuilder();
                foreach (XElement part in cell.Descendants(ns + "t")) text.Append(part.Value);
                return text.ToString();
            }
            XElement value = cell.Element(ns + "v");
            string raw = value == null ? "" : value.Value;
            if (type == "s")
            {
                int index;
                return Int32.TryParse(raw, out index) && index >= 0 && index < sharedStrings.Count ? sharedStrings[index] : "";
            }
            if (type == "b") return raw == "1" ? "TRUE" : "FALSE";
            return raw;
        }

        static int ColumnIndex(string reference)
        {
            int value = 0;
            int count = 0;
            foreach (char c in reference ?? "")
            {
                if (c < 'A' || c > 'Z') break;
                value = value * 26 + (c - 'A' + 1);
                count++;
            }
            return count == 0 ? -1 : value - 1;
        }

        static int FindHeader(Dictionary<int, string> headers, params string[] aliases)
        {
            foreach (KeyValuePair<int, string> pair in headers)
            {
                string header = NormalizeHeader(pair.Value);
                foreach (string alias in aliases)
                {
                    string expected = NormalizeHeader(alias);
                    if (header == expected || header.StartsWith(expected, StringComparison.OrdinalIgnoreCase)) return pair.Key;
                }
            }
            return -1;
        }

        static string NormalizeHeader(string value)
        {
            StringBuilder b = new StringBuilder();
            foreach (char c in value ?? "")
            {
                if (Char.IsWhiteSpace(c) || c == '_' || c == '-' || c == '(' || c == ')' || c == '（' || c == '）') continue;
                b.Append(c);
            }
            return b.ToString();
        }

        static string Get(Dictionary<int, string> cells, int column)
        {
            string value;
            return column >= 0 && cells.TryGetValue(column, out value) ? (value ?? "").Trim() : "";
        }

        static bool IsBlank(Dictionary<int, string> cells)
        {
            foreach (string value in cells.Values) if (!String.IsNullOrWhiteSpace(value)) return false;
            return true;
        }

        class SheetRow
        {
            public int Number;
            public Dictionary<int, string> Cells = new Dictionary<int, string>();
        }
    }

    public class OtdrJob
    {
        public string Project, Cable, Start, End, FiberStart, FiberEnd, Operator, Customer, Device;
        public double LengthKm, RangeKm, LossDbPerKm, LossMinDbPerKm, LossMaxDbPerKm, LaunchPowerDbm, SpliceMin, SpliceMax, InsertLoss, ReturnLossDb, EndReflectanceDb, EventPositionMinPct, EventPositionMaxPct, Ior;
        public int EventCount, Wavelength, PulseNs, DurationSec;
        public int LossDirectionCount;
        public bool IncludeSupervisor;
        public string GhostRule;
        public DateTime Time;
        public double[] SpliceLosses;
        public double[] SplicePositionsKm;
    }

    public static class SorWriter
    {
        static Random rng = new Random();
        const double NordsonDistanceUnitsPerKm = 48970.0;

        public static byte[] Create(OtdrJob j)
        {
            if (j.RangeKm <= 0 || j.RangeKm < j.LengthKm) j.RangeKm = AutoRange(j.LengthKm);
            if (j.Wavelength <= 0) j.Wavelength = 1550;
            if (j.LossDbPerKm <= 0) j.LossDbPerKm = DefaultAttenuation(j.Wavelength);
            if (j.LaunchPowerDbm < 7.0 || j.LaunchPowerDbm > 15.0) j.LaunchPowerDbm = 7.0 + rng.NextDouble() * 8.0;
            EnsureSplicePositions(j);
            EnsureSpliceLosses(j);
            List<Block> blocks = new List<Block>();
            blocks.Add(new Block("GenParams", GenParams(j)));
            blocks.Add(new Block("SupParams", SupParams(j)));
            blocks.Add(new Block("FxdParams", FxdParams(j)));
            blocks.Add(new Block("KeyEvents", KeyEvents(j)));
            blocks.Add(new Block("DataPts", DataPts(j)));
            blocks.Add(new Block("ExfoNewProprietaryBlock 01", Proprietary(j)));
            blocks.Add(new Block("Cksum", CksumBlock(0)));
            byte[] file = BuildFile(blocks, true);
            int cksumStart = file.Length - 8;
            ushort crc = Crc16(file, 0, cksumStart);
            file[file.Length - 2] = (byte)(crc & 255);
            file[file.Length - 1] = (byte)(crc >> 8);
            return file;
        }

        static byte[] BuildFile(List<Block> blocks, bool includeChecksum)
        {
            using (MemoryStream map = new MemoryStream())
            {
                Z(map, "Map"); U16(map, 200); I32(map, 0); I16(map, (short)(blocks.Count + 1));
                foreach (Block b in blocks) { Z(map, b.Name); U16(map, 200); I32(map, b.Size); }
                byte[] mapBytes = map.ToArray();
                WriteI32(mapBytes, 6, mapBytes.Length);
                using (MemoryStream all = new MemoryStream())
                {
                    all.Write(mapBytes, 0, mapBytes.Length);
                    foreach (Block b in blocks) all.Write(b.Bytes, 0, b.Bytes.Length);
                    return all.ToArray();
                }
            }
        }

        static byte[] GenParams(OtdrJob j)
        {
            using (MemoryStream m = new MemoryStream())
            {
                Z(m, "GenParams"); A(m, "EN", 2); Z(m, Safe(j.Cable)); Z(m, Safe(j.FiberStart)); I16(m, 652); I16(m, (short)j.Wavelength);
                Z(m, Safe(j.Start)); Z(m, Safe(j.End)); Z(m, Safe(j.Project)); A(m, "BC", 2); I32(m, 0); I32(m, 0); Z(m, Safe(j.Operator)); Z(m, Safe(j.Customer));
                return m.ToArray();
            }
        }

        static byte[] SupParams(OtdrJob j)
        {
            using (MemoryStream m = new MemoryStream())
            {
                Z(m, "SupParams"); Z(m, "SIM"); Z(m, Safe(j.Device)); Z(m, "SIM-0001"); Z(m, "OTDR-SIM"); Z(m, "MOD-0001"); Z(m, "1.0"); Z(m, "Generated by OTDR simulator");
                return m.ToArray();
            }
        }

        static byte[] Proprietary(OtdrJob j)
        {
            using (MemoryStream m = new MemoryStream())
            {
                Z(m, "ExfoNewProprietaryBlock 01");
                Z(m, "SIMULATED_OTDR");
                Z(m, "IOR=" + j.Ior.ToString("0.0000"));
                Z(m, "RANGE_KM=" + j.RangeKm.ToString("0.0"));
                Z(m, "GHOST=" + (HasGhost(j) ? "YES" : "NO"));
                for (int i = 0; i < 128; i++) m.WriteByte(0);
                return m.ToArray();
            }
        }

        static byte[] CksumBlock(ushort crc)
        {
            using (MemoryStream m = new MemoryStream())
            {
                Z(m, "Cksum");
                U16(m, crc);
                return m.ToArray();
            }
        }

        static byte[] FxdParams(OtdrJob j)
        {
            using (MemoryStream m = new MemoryStream())
            {
                Z(m, "FxdParams");
                U32(m, Unix(j.Time)); A(m, "mt", 2); I16(m, (short)(j.Wavelength * 10)); I32(m, 0); I32(m, 0);
                I16(m, 1); I16(m, (short)j.PulseNs); I32(m, DataSpacing(j)); I32(m, Points(j));
                I32(m, 146800); I16(m, 800); I32(m, AverageCount(j)); U16(m, (ushort)j.DurationSec);
                I32(m, RawDistance(j.RangeKm)); I32(m, RawDistance(j.RangeKm)); I32(m, 0);
                U16(m, 30000); I16(m, 1000); U16(m, 0); U16(m, 20); U16(m, 65535); U16(m, 5000); A(m, "ST", 2);
                I32(m, 0); I32(m, RawDistance(j.RangeKm)); I32(m, 0); I32(m, 0);
                return m.ToArray();
            }
        }

        static byte[] KeyEvents(OtdrJob j)
        {
            using (MemoryStream m = new MemoryStream())
            {
                Z(m, "KeyEvents");
                int spliceCount = Math.Max(0, j.EventCount);
                int n = 2 + spliceCount;
                I16(m, (short)n);
                Event(m, 1, 0, "1F9999", -21500, 0, false, " ");
                int no = 2;
                for (int i = 0; i < spliceCount; i++)
                {
                    int pos = RawDistance(j.SplicePositionsKm[i]);
                    Event(m, no++, pos, "0F9999", 0, (short)Math.Round(j.SpliceLosses[i] * 1000.0), false, " ");
                }
                int endReflectance = (int)Math.Round((j.EndReflectanceDb < 0 ? j.EndReflectanceDb : -48.0) * 1000.0);
                Event(m, no, RawDistance(j.LengthKm), "1E9999", endReflectance, (short)(j.InsertLoss * 1000), true, " ");
                return m.ToArray();
            }
        }

        public static void EnsureSpliceLosses(OtdrJob j)
        {
            int count = Math.Max(0, j.EventCount);
            if (j.SpliceLosses != null && j.SpliceLosses.Length == count) return;
            double min = j.SpliceMin;
            double max = j.SpliceMax;
            if (max < min) { double t = min; min = max; max = t; }
            j.SpliceLosses = new double[count];
            for (int i = 0; i < count; i++)
                j.SpliceLosses[i] = Math.Round(min + rng.NextDouble() * (max - min), 3);
        }

        public static void EnsureSplicePositions(OtdrJob j)
        {
            int count = Math.Max(0, j.EventCount);
            if (count == 0)
            {
                j.SplicePositionsKm = new double[0];
                return;
            }

            if (j.SplicePositionsKm != null && j.SplicePositionsKm.Length == count)
            {
                double[] supplied = (double[])j.SplicePositionsKm.Clone();
                Array.Sort(supplied);
                bool valid = true;
                for (int i = 0; i < supplied.Length; i++)
                {
                    if (supplied[i] <= 0 || supplied[i] >= j.LengthKm ||
                        (i > 0 && supplied[i] - supplied[i - 1] < 0.0001))
                    {
                        valid = false;
                        break;
                    }
                }
                if (valid)
                {
                    j.SplicePositionsKm = supplied;
                    return;
                }
            }

            j.SplicePositionsKm = new double[count];
            double spacing = j.LengthKm / (count + 1.0);
            double minGap = Math.Max(0.001, spacing * 0.30);
            double previous = 0;
            for (int i = 0; i < count; i++)
            {
                double center = spacing * (i + 1);
                double position = center + (rng.NextDouble() - 0.5) * spacing * 0.50;
                double minimum = previous + minGap;
                double maximum = j.LengthKm - (count - i) * minGap;
                if (maximum < minimum) maximum = minimum;
                position = Math.Max(minimum, Math.Min(maximum, position));
                position = Math.Round(position, 4);
                j.SplicePositionsKm[i] = position;
                previous = position;
            }
        }

        static void Event(MemoryStream m, int no, int pos, string code, int refl, short loss, bool last, string comment)
        {
            I16(m, (short)no); I32(m, pos); I16(m, 0); I16(m, loss); I32(m, refl); A(m, code, 6); A(m, "LS", 2);
            I32(m, Math.Max(0, pos - 40)); I32(m, pos); I32(m, pos + 40); I32(m, pos + 80); I32(m, pos + 120); Z(m, comment);
            if (last) { I32(m, loss); I32(m, 0); I32(m, pos); U16(m, 24516); I32(m, 0); I32(m, pos); }
        }

        static byte[] DataPts(OtdrJob j)
        {
            int pts = Points(j);
            using (MemoryStream m = new MemoryStream())
            {
                Z(m, "DataPts"); I32(m, pts); I16(m, 1); I32(m, pts); I16(m, 1000);
                List<ushort> trace = new List<ushort>(pts);
                double launchDbm = j.LaunchPowerDbm;
                double alpha = j.LossDbPerKm <= 0 ? DefaultAttenuation(j.Wavelength) : j.LossDbPerKm;
                bool ghost = HasGhost(j);
                int endPoint = PositionToPoint(j.LengthKm, j, pts);
                int ghostPoint = ghost ? PositionToPoint(GhostKm(j), j, pts) : -1;
                double dbScale = 1820.0 + rng.NextDouble() * 160.0;
                double launchLevel = 47500.0 + rng.NextDouble() * 900.0;
                double startPeakDb = -5.0 + rng.NextDouble() * 10.0;
                double plateauDb = -5.0 + rng.NextDouble() * 8.0;
                double endBaseDb = plateauDb - alpha * j.LengthKm;
                double tailNegativeLossDb = 6.0 + rng.NextDouble() * 2.0;
                double tailAfterLossDb = 2.0 + rng.NextDouble() * 7.0;
                double tailPeakDb = endBaseDb + tailNegativeLossDb;
                if (j.LengthKm <= 1.0)
                {
                    if (tailPeakDb < 3.0) tailPeakDb = 3.0 + rng.NextDouble() * 0.35;
                    if (tailPeakDb > 8.0) tailPeakDb = 8.0 - rng.NextDouble() * 0.35;
                }
                double firstDropDb = tailPeakDb - tailAfterLossDb;
                double floorDb = firstDropDb - (5.5 + rng.NextDouble() * 3.0);
                double startPeak = launchLevel + startPeakDb * dbScale;
                double plateauLevel = launchLevel + plateauDb * dbScale;
                double startPeakUpper = launchLevel + 5.0 * dbScale;
                double startPeakLower = launchLevel - 5.0 * dbScale;
                double preEndLevel = launchLevel + endBaseDb * dbScale;
                double endPeak = launchLevel + tailPeakDb * dbScale;
                double firstDropLevel = launchLevel + firstDropDb * dbScale;
                double floorLevel = launchLevel + floorDb * dbScale;
                double ghostPeakLevel = Math.Min(endPeak - 180.0, floorLevel + (5.8 + rng.NextDouble() * 1.8) * dbScale);
                double startPeakSamples = Math.Max(8.0, Math.Min(24.0, pts * 0.0016));
                double startDropSamples = Math.Max(12.0, Math.Min(55.0, pts * 0.0035));
                double tailDropSamples = Math.Max(16.0, Math.Min(70.0, pts * 0.0045));
                double settleSamples = Math.Max(230.0, Math.Min(760.0, pts * 0.040));
                double previousNonPeak = plateauLevel;
                for (int i = 0; i < pts; i++)
                {
                    double y;
                    if (i < startPeakSamples)
                    {
                        double wave = Math.Sin((i / Math.Max(1.0, startPeakSamples - 1.0)) * Math.PI);
                        y = plateauLevel + (startPeak - plateauLevel) * wave + (rng.NextDouble() - 0.5) * 42.0;
                        if (y > startPeakUpper) y = startPeakUpper - rng.NextDouble() * 16.0;
                        if (y < startPeakLower) y = startPeakLower + rng.NextDouble() * 16.0;
                    }
                    else if (i < startPeakSamples + startDropSamples)
                    {
                        double t = (i - startPeakSamples) / startDropSamples;
                        y = startPeak * (1.0 - t) + plateauLevel * t - rng.NextDouble() * 34.0;
                    }
                    else if (i < endPoint - 3)
                    {
                        double km = j.RangeKm * i / Math.Max(1, pts - 1);
                        double db = plateauDb - alpha * Math.Min(km, j.LengthKm);
                        double ideal = launchLevel + db * dbScale;
                        y = ideal - rng.NextDouble() * 46.0;
                        if (y > previousNonPeak + 8.0) y = previousNonPeak + 8.0 - rng.NextDouble() * 16.0;
                        previousNonPeak = y;
                    }
                    else if (i <= endPoint + 3)
                    {
                        int d = Math.Abs(i - endPoint);
                        y = endPeak - d * (950.0 + rng.NextDouble() * 180.0);
                    }
                    else
                    {
                        int drop = i - endPoint;
                        double fast = Math.Min(1.0, drop / tailDropSamples);
                        double slow = Math.Min(1.0, Math.Max(0, drop - tailDropSamples) / settleSamples);
                        y = endPeak * (1.0 - fast) + firstDropLevel * fast;
                        y = y * (1.0 - slow) + floorLevel * slow;
                        y -= rng.NextDouble() * (260.0 + slow * 1550.0);
                        y += (rng.NextDouble() - 0.5) * (360.0 + slow * 1650.0);
                        if (ghostPoint >= 0)
                        {
                            int fStart = endPoint + (int)Math.Round(tailDropSamples);
                            int nEnd = Math.Min(pts - 1, ghostPoint + Math.Max(ghostPoint - endPoint, 40));
                            if (i >= fStart && i <= nEnd)
                            {
                                double fProgress = (i - fStart) / (double)Math.Max(1, nEnd - fStart);
                                double fAmp = 1850.0 + fProgress * 2900.0 + Math.Abs(preEndLevel - floorLevel) * (0.18 + fProgress * 0.28);
                                y += (rng.NextDouble() - 0.5) * fAmp;
                                if (rng.NextDouble() < 0.20 + fProgress * 0.18)
                                {
                                    y += (rng.NextDouble() - 0.5) * fAmp * 1.10;
                                }
                                if (Math.Abs(i - ghostPoint) > 8)
                                {
                                    double cap = ghostPeakLevel - 260.0 - Math.Min(2600.0, Math.Abs(i - ghostPoint) * 5.0);
                                    if (y > cap) y = cap - rng.NextDouble() * 160.0;
                                }
                            }
                            double ghostWindow = Math.Max(80.0, endPoint * 0.16);
                            double nearGhost = Math.Max(0.0, 1.0 - Math.Abs(i - ghostPoint) / ghostWindow);
                            double ghostWaveFactor = 3.0 + rng.NextDouble() * 2.0;
                            y += (rng.NextDouble() - 0.5) * nearGhost * (950.0 + Math.Abs(preEndLevel - floorLevel) * 0.18) * ghostWaveFactor;
                        }
                    }
                    if (ghostPoint >= 0)
                    {
                        int gd = Math.Abs(i - ghostPoint);
                        if (gd < 10)
                        {
                            y = Math.Max(y, ghostPeakLevel - gd * (300.0 + rng.NextDouble() * 120.0));
                        }
                        if (i > ghostPoint + 10) y -= Math.Min(1600, (i - ghostPoint) * 1.1) + (rng.NextDouble() - 0.5) * 700;
                    }
                    if (Math.Abs(i - endPoint) > 3 && y >= endPeak - 120.0) y = endPeak - 120.0 - Math.Abs(i - endPoint) * 3.0;
                    if (y < 1000) y = 1000;
                    if (y > 65000) y = 65000;
                    trace.Add((ushort)y);
                }
                List<ushort> outputTrace = new List<ushort>(trace.Count);
                for (int i = 0; i < trace.Count; i++)
                {
                    outputTrace.Add(trace[i]);
                }
                if (ghostPoint >= 0)
                {
                    int d2Point = Math.Min(outputTrace.Count - 1, endPoint + (int)Math.Round(tailDropSamples));
                    int nEnd = Math.Min(outputTrace.Count - 1, ghostPoint + Math.Max(ghostPoint - endPoint, 40));
                    if (d2Point < nEnd)
                    {
                        for (int i = d2Point + 1; i <= nEnd; i++)
                        {
                            double randomDb = -3.0 + rng.NextDouble() * 6.0;
                            double value = outputTrace[i] + randomDb * dbScale;
                            if (value < 1000.0) value = 1000.0 + rng.NextDouble() * 120.0;
                            if (value > 65000.0) value = 65000.0 - rng.NextDouble() * 120.0;
                            outputTrace[i] = (ushort)value;
                        }
                        int gRadius = Math.Max(16, Math.Min(34, endPoint / 90));
                        int gStart = Math.Max(d2Point, ghostPoint - gRadius);
                        int gEnd = Math.Min(nEnd, ghostPoint + gRadius);
                        int localMax = 0;
                        for (int i = gStart; i <= gEnd; i++)
                        {
                            int v = outputTrace[i];
                            if (v > localMax) localMax = v;
                        }
                        int ghostTop = Math.Min(65000, Math.Max(localMax + 1200, outputTrace[ghostPoint] + 3200));
                        for (int i = gStart; i <= gEnd; i++)
                        {
                            int gd = Math.Abs(i - ghostPoint);
                            double t = gd / (double)Math.Max(1, gRadius);
                            double shaped = outputTrace[i] + (ghostTop - outputTrace[i]) * Math.Pow(1.0 - t, 0.72);
                            shaped += (rng.NextDouble() - 0.5) * 180.0;
                            if (i == ghostPoint) shaped = ghostTop;
                            if (shaped < 1000) shaped = 1000;
                            if (shaped > 65000) shaped = 65000;
                            outputTrace[i] = (ushort)shaped;
                        }
                    }
                }
                if (outputTrace.Count > 0)
                {
                    int allMin = 65535;
                    int allMax = 0;
                    for (int i = 0; i < outputTrace.Count; i++)
                    {
                        int v = outputTrace[i];
                        if (v < allMin) allMin = v;
                        if (v > allMax) allMax = v;
                    }
                    int mirror = allMin + allMax;
                    for (int i = 0; i < outputTrace.Count; i++)
                    {
                        int v = mirror - outputTrace[i];
                        if (v < 1000) v = 1000;
                        if (v > 65000) v = 65000;
                        outputTrace[i] = (ushort)v;
                    }
                }
                for (int i = 0; i < outputTrace.Count; i++)
                {
                    U16(m, outputTrace[i]);
                }
                return m.ToArray();
            }
        }

        static int Points(OtdrJob j)
        {
            if (j.RangeKm <= 5.1) return 15675;
            return Math.Max(1400, Math.Min(60000, (int)(j.RangeKm * 1800) + 900));
        }
        public static double PowerDbmAt(double launchDbm, double alphaDbPerKm, double km)
        {
            return launchDbm - alphaDbPerKm * Math.Max(0.0, km);
        }
        public static double TraceLevelFromDbm(double dbm, double launchDbm)
        {
            return 52000.0 + (launchDbm - 7.0) * 140.0 + (dbm - launchDbm) * 1850.0;
        }
        public static double DefaultAttenuation(int wavelength)
        {
            if (wavelength == 1310) return 0.345;
            if (wavelength == 1550) return 0.200;
            if (wavelength == 1625) return 0.225;
            if (wavelength == 1300) return 0.55;
            if (wavelength == 850) return 3.0;
            return 0.200;
        }
        static int AverageCount(OtdrJob j)
        {
            if (j.PulseNs == 50 && j.DurationSec <= 15) return 125;
            return Math.Max(1, j.DurationSec * 300);
        }
        static double AutoRange(double lengthKm)
        {
            if (lengthKm < 0.5) return 1.0;
            if (lengthKm <= 1.0) return 2.0;
            if (lengthKm <= 2.0) return 5.0;
            if (lengthKm <= 5.0) return 10.0;
            if (lengthKm <= 10.0) return 20.0;
            if (lengthKm <= 25.0) return 50.0;
            if (lengthKm <= 50.0) return 100.0;
            return Math.Ceiling(lengthKm / 50.0) * 50.0;
        }
        static int DataSpacing(OtdrJob j) { return Math.Max(1, RawDistance(j.RangeKm) / Math.Max(1, Points(j))); }
        static int RawDistance(double km) { return (int)Math.Round(km * NordsonDistanceUnitsPerKm); }
        static int PositionToPoint(double km, OtdrJob j, int pts)
        {
            int p = (int)Math.Round(RawDistance(km) / (double)Math.Max(1, RawDistance(j.RangeKm)) * (pts - 1));
            if (p < 0) p = 0;
            if (p >= pts) p = pts - 1;
            return p;
        }
        static bool HasGhost(OtdrJob j)
        {
            if (j.GhostRule != null && j.GhostRule.IndexOf("不", StringComparison.Ordinal) >= 0) return false;
            if (j.GhostRule != null && j.GhostRule.IndexOf("始终", StringComparison.Ordinal) >= 0) return true;
            return j.LengthKm < 10.0;
        }
        static double GhostKm(OtdrJob j)
        {
            double km = j.LengthKm * 2.0;
            if (km > j.RangeKm * 0.96) km = j.RangeKm * 0.96;
            return km;
        }
        static double Factor(OtdrJob j)
        {
            double min = j.EventPositionMinPct <= 0 ? 100.0 : j.EventPositionMinPct;
            double max = j.EventPositionMaxPct <= 0 ? 100.0 : j.EventPositionMaxPct;
            if (max < min) { double t = min; min = max; max = t; }
            return (min + rng.NextDouble() * (max - min)) / 100.0;
        }
        static uint Unix(DateTime t) { return (uint)(t.ToUniversalTime() - new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalSeconds; }
        static string Safe(string s) { if (String.IsNullOrEmpty(s)) return " "; StringBuilder b = new StringBuilder(); foreach (char c in s) b.Append(c < 128 && c != 0 ? c : '_'); return b.ToString(); }
        static void Z(MemoryStream m, string s) { byte[] b = Encoding.ASCII.GetBytes(Safe(s)); m.Write(b, 0, b.Length); m.WriteByte(0); }
        static void A(MemoryStream m, string s, int len) { byte[] b = Encoding.ASCII.GetBytes(Safe(s).PadRight(len)); m.Write(b, 0, len); }
        static byte[] U16(ushort v) { using (MemoryStream m = new MemoryStream()) { U16(m, v); return m.ToArray(); } }
        static void I16(MemoryStream m, short v) { U16(m, (ushort)v); }
        static void U16(MemoryStream m, ushort v) { m.WriteByte((byte)(v & 255)); m.WriteByte((byte)(v >> 8)); }
        static void I32(MemoryStream m, int v) { U32(m, (uint)v); }
        static void U32(MemoryStream m, uint v) { m.WriteByte((byte)(v & 255)); m.WriteByte((byte)((v >> 8) & 255)); m.WriteByte((byte)((v >> 16) & 255)); m.WriteByte((byte)((v >> 24) & 255)); }
        static void WriteI32(byte[] b, int o, int v) { b[o] = (byte)(v & 255); b[o + 1] = (byte)((v >> 8) & 255); b[o + 2] = (byte)((v >> 16) & 255); b[o + 3] = (byte)((v >> 24) & 255); }
        static ushort Crc16(byte[] data, int offset, int count) { ushort crc = 0xFFFF; for (int i = offset; i < offset + count; i++) { crc ^= (ushort)(data[i] << 8); for (int bit = 0; bit < 8; bit++) crc = (ushort)(((crc & 0x8000) != 0) ? ((crc << 1) ^ 0x1021) : (crc << 1)); } return crc; }

        class Block
        {
            public string Name; public byte[] Bytes; public int Size { get { return Bytes.Length; } }
            public Block(string n, byte[] b) { Name = n; Bytes = b; }
        }
    }

    public class GeneratedRecord
    {
        public int RowNumber;
        public string FileName;
        public string FilePath;
        public double InputLengthKm;
        public OtdrJob Job;
        public ChannelMeasurement Channel;
    }

    public class ChannelMeasurement
    {
        public double InputAb, OutputAb, LossAb;
        public double InputBa, OutputBa, LossBa;
        public double AverageLoss, AverageLossPerKm;
    }

    public static class NordsonPdfWriter
    {
        const int PagePixelWidth = 1240;
        const int PagePixelHeight = 1754;
        const float MobileRenderScale = 1.6f;
        const float MobileRenderDpi = 240f;
        const long MobileJpegQuality = 88L;
        const float PageWidth = 595f;
        const float PageHeight = 842f;

        public static void Write(string path, List<GeneratedRecord> records)
        {
            Write(path, records, 6, "\u8054\u901a");
        }

        public static void Write(string path, List<GeneratedRecord> records, int recordsPerPage)
        {
            Write(path, records, recordsPerPage, "\u8054\u901a");
        }

        public static void Write(string path, List<GeneratedRecord> records, int recordsPerPage,
            string templateName)
        {
            Write(path, records, recordsPerPage, templateName, true);
        }

        public static void Write(string path, List<GeneratedRecord> records, int recordsPerPage,
            string templateName, bool showMobileMeasurementTime)
        {
            if (records == null || records.Count == 0) return;
            bool mobileTemplate = !String.IsNullOrWhiteSpace(templateName) &&
                templateName.IndexOf("\u79fb\u52a8", StringComparison.OrdinalIgnoreCase) >= 0;
            if (mobileTemplate) recordsPerPage = 4;
            if (recordsPerPage != 1 && recordsPerPage != 2 && recordsPerPage != 4 && recordsPerPage != 6)
                recordsPerPage = 6;
            List<byte[]> objects = new List<byte[]>();
            objects.Add(null);
            objects.Add(null);
            List<int> pageIds = new List<int>();

            int totalPages = (records.Count + recordsPerPage - 1) / recordsPerPage;
            for (int pageStart = 0; pageStart < records.Count; pageStart += recordsPerPage)
            {
                int count = Math.Min(recordsPerPage, records.Count - pageStart);
                byte[] jpeg;
                int imageWidth;
                int imageHeight;
                using (Bitmap pageBitmap = mobileTemplate
                    ? RenderMobilePage(records, pageStart, count, showMobileMeasurementTime)
                    : RenderPage(records, pageStart, count,
                        pageStart / recordsPerPage + 1, totalPages, recordsPerPage))
                {
                    imageWidth = pageBitmap.Width;
                    imageHeight = pageBitmap.Height;
                    jpeg = EncodeJpeg(pageBitmap, mobileTemplate ? MobileJpegQuality : 92L);
                }
                int imageId = AddObject(objects, ImageObject(jpeg, imageWidth, imageHeight));
                string resources = "<< /XObject << /PageImage " + imageId + " 0 R >> >>";
                string contentText = String.Format(CultureInfo.InvariantCulture,
                    "q {0:0.###} 0 0 {1:0.###} 0 0 cm /PageImage Do Q\n", PageWidth, PageHeight);
                byte[] contentBytes = Encoding.ASCII.GetBytes(contentText);
                int contentId = AddObject(objects, StreamObject("", contentBytes));
                string page = String.Format(CultureInfo.InvariantCulture,
                    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {0:0.##} {1:0.##}] /Resources {2} /Contents {3} 0 R >>",
                    PageWidth, PageHeight, resources, contentId);
                int pageId = AddObject(objects, Encoding.ASCII.GetBytes(page));
                pageIds.Add(pageId);
            }

            StringBuilder kids = new StringBuilder();
            foreach (int id in pageIds) kids.Append(id).Append(" 0 R ");
            objects[0] = Encoding.ASCII.GetBytes("<< /Type /Catalog /Pages 2 0 R >>");
            objects[1] = Encoding.ASCII.GetBytes("<< /Type /Pages /Count " +
                pageIds.Count.ToString(CultureInfo.InvariantCulture) + " /Kids [" + kids + "] >>");
            SavePdf(path, objects);
        }

        static Bitmap RenderPage(List<GeneratedRecord> records, int start, int count, int pageNumber,
            int totalPages, int recordsPerPage)
        {
            Bitmap bitmap = new Bitmap(PagePixelWidth, PagePixelHeight, PixelFormat.Format24bppRgb);
            using (Graphics g = Graphics.FromImage(bitmap))
            using (Font titleFont = new Font("Microsoft YaHei UI", 26f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (Font bodyFont = new Font("SimSun", 20f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (Font smallFont = new Font("SimSun", 18f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (Font footerFont = new Font("SimSun", 20f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (Pen borderPen = new Pen(Color.FromArgb(35, 35, 35), 1.05f))
            using (Pen gridPen = new Pen(Color.FromArgb(145, 145, 145), 0.8f))
            using (Pen curvePen = new Pen(Color.FromArgb(35, 35, 35), 0.75f))
            {
                g.Clear(Color.White);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                g.DrawRectangle(borderPen, 37, 36, 1165, 1667);
                DrawCentered(g, "OTDR \u6d4b\u8bd5\u62a5\u544a", titleFont, Brushes.Black,
                    new RectangleF(350, 62, 540, 62));

                if (recordsPerPage == 1)
                {
                    DrawSinglePanel(g, records[start], new Rectangle(96, 139, 1067, 1470),
                        bodyFont, smallFont, borderPen, gridPen, curvePen);
                }
                else
                {
                    int columns = recordsPerPage == 2 ? 1 : 2;
                    int rows = recordsPerPage / columns;
                    int left = 96;
                    int top = 139;
                    int gapX = 58;
                    int gapY = recordsPerPage == 2 ? 30 : 20;
                    int totalWidth = 1067;
                    int totalHeight = 1490;
                    int panelWidth = (totalWidth - gapX * (columns - 1)) / columns;
                    int panelHeight = (totalHeight - gapY * (rows - 1)) / rows;
                    for (int i = 0; i < count; i++)
                    {
                        int column = i % columns;
                        int row = i / columns;
                        Rectangle panel = new Rectangle(
                            left + column * (panelWidth + gapX),
                            top + row * (panelHeight + gapY),
                            panelWidth,
                            panelHeight);
                        DrawReferencePanel(g, records[start + i], panel, bodyFont, smallFont,
                            borderPen, gridPen, curvePen);
                    }
                }

                string pages = "\u7b2c " + pageNumber.ToString(CultureInfo.InvariantCulture) +
                    " \u9875 / \u5171 " + totalPages.ToString(CultureInfo.InvariantCulture) + " \u9875";
                DrawCentered(g, pages, footerFont, Brushes.Black, new RectangleF(460, 1659, 320, 34));
            }
            return bitmap;
        }

        static Bitmap RenderMobilePage(List<GeneratedRecord> records, int start, int count,
            bool showMeasurementTime)
        {
            Bitmap bitmap = new Bitmap((int)Math.Round(PagePixelWidth * MobileRenderScale),
                (int)Math.Round(PagePixelHeight * MobileRenderScale), PixelFormat.Format24bppRgb);
            bitmap.SetResolution(MobileRenderDpi, MobileRenderDpi);
            using (Graphics g = Graphics.FromImage(bitmap))
            using (Font titleFont = new Font("Microsoft YaHei UI", 25f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (Font smallFont = new Font("SimSun", 11f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (Font microFont = new Font("SimSun", 9f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (Font markerFont = new Font("Arial", 8f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (Pen thin = new Pen(Color.Black, 0.9f))
            using (Pen grid = new Pen(Color.Black, 0.65f))
            using (Pen curve = new Pen(Color.Red, 1.15f))
            {
                g.Clear(Color.White);
                g.ScaleTransform(MobileRenderScale, MobileRenderScale);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality;
                g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                DrawCentered(g, "OTDR \u6d4b\u8bd5\u62a5\u544a", titleFont, Brushes.Black,
                    new RectangleF(390, 76, 460, 38));
                g.DrawLine(thin, 80, 122, 1160, 122);

                const int top = 136;
                const int panelHeight = 265;
                const int gap = 10;
                for (int i = 0; i < count; i++)
                {
                    Rectangle panel = new Rectangle(80, top + i * (panelHeight + gap), 1080, panelHeight);
                    DrawMobileRecord(g, records[start + i], panel, smallFont, microFont,
                        markerFont, thin, grid, curve, showMeasurementTime);
                }
            }
            return bitmap;
        }

        static void DrawMobileRecord(Graphics g, GeneratedRecord record, Rectangle area,
            Font small, Font micro, Font marker, Pen thin, Pen grid, Pen curve, bool showMeasurementTime)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            int leftWidth = 500;
            int rightLeft = area.Left + 514;
            Rectangle left = new Rectangle(area.Left, area.Top, leftWidth, area.Height);
            Rectangle right = new Rectangle(rightLeft, area.Top, area.Right - rightLeft, area.Height);
            g.DrawLine(thin, left.Left, left.Top, left.Right, left.Top);
            g.DrawLine(thin, right.Left, right.Top, right.Right, right.Top);

            string reportFileName = MobileReportFileName(record, job);
            DrawEllipsis(g, "\u6587\u4ef6:" + reportFileName, micro, Brushes.Black,
                new RectangleF(left.Left, left.Top + 5, left.Width, 15));
            g.DrawString("\u5149\u7f06\u7f16\u53f7:", micro, Brushes.Black, left.Left, left.Top + 23);
            if (showMeasurementTime)
            {
                g.DrawString("\u6d4b\u91cf\u65f6\u95f4:" + job.Time.ToString("MM-dd-yyyy HH:mm:ss"),
                    micro, Brushes.Black, left.Left + 275, left.Top + 23);
            }
            g.DrawString("\u5f00\u59cb\u4f4d\u7f6e:" + Safe(job.Start), micro, Brushes.Black,
                left.Left, left.Top + 40);
            g.DrawString("\u7ed3\u675f\u4f4d\u7f6e:" + Safe(job.End), micro, Brushes.Black,
                left.Left + 275, left.Top + 40);
            g.DrawString("\u64cd \u4f5c \u5458:" + Safe(job.Operator), micro, Brushes.Black,
                left.Left, left.Top + 57);
            g.DrawString("\u5149\u7ea4\u7c7b\u578b:\u5e38\u89c4\u5355\u6a21\u5149\u7ea4", micro, Brushes.Black,
                left.Left + 275, left.Top + 57);
            double distancePerDivision = Math.Max(0, job.RangeKm) / 10.0;
            g.DrawString("\u8ff9\u7ebf\u56fe\uff1a" + distancePerDivision.ToString("0.000", CultureInfo.InvariantCulture) +
                " km/Div  5.000 dB/Div", micro, Brushes.Black, left.Left, left.Top + 73);

            Rectangle chart = new Rectangle(left.Left, left.Top + 88, left.Width, 128);
            DrawMobileChart(g, record, chart, micro, marker, grid, curve);

            int metricTop = left.Top + 220;
            string[] labels = new string[] {
                "\u8ddd\u79bb\u8303\u56f4", "\u63d2\u5165\u635f\u8017 #2:", "\u94fe    \u957f:",
                "\u8109\u51b2\u5bbd\u5ea6", "\u7d2f\u8ba1\u635f\u8017 B:", "\u94fe \u635f \u8017:",
                "\u6ce2    \u957f", "A - B:", "\u94fe \u8870 \u51cf:",
                "\u6298 \u5c04 \u7387", "\u4e24\u70b9\u635f\u8017:", "LSA \u8870\u51cf:",
                "\u56de\u6563\u7cfb\u6570", "\u4e24\u70b9\u8870\u51cf:", ""
            };
            string[] values = new string[] {
                job.RangeKm.ToString("0.0", CultureInfo.InvariantCulture) + " km",
                Math.Max(0.020, job.InsertLoss * 0.12).ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture) + " km",
                job.PulseNs + " ns",
                job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                job.Wavelength + " nm",
                job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture) + " km",
                job.LossDbPerKm.ToString("0.0000", CultureInfo.InvariantCulture) + " dB/km",
                job.Ior.ToString("0.0000", CultureInfo.InvariantCulture),
                job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                Math.Max(0.001, job.LossDbPerKm - 0.006).ToString("0.000", CultureInfo.InvariantCulture) + " dB/km",
                    BackscatterCoefficientText(job),
                    job.LossDbPerKm.ToString("0.0000", CultureInfo.InvariantCulture) + " dB/km",
                    ""
            };
            int[] x = new int[] { left.Left, left.Left + 194, left.Left + 345 };
            for (int row = 0; row < 5; row++)
            {
                int y = metricTop + row * 9;
                for (int col = 0; col < 3; col++)
                {
                    int index = row * 3 + col;
                    g.DrawString(labels[index], micro, Brushes.Black, x[col], y);
                    g.DrawString(values[index], micro, Brushes.Black, x[col] + (col == 0 ? 74 : 84), y);
                }
            }

            DrawMobileEventTable(g, record, right, micro, thin);
        }

        static void DrawMobileChart(Graphics g, GeneratedRecord record, Rectangle plot,
            Font micro, Font marker, Pen grid, Pen curve)
        {
            g.DrawRectangle(grid, plot);
            for (int i = 1; i < 10; i++)
            {
                int x = plot.Left + i * plot.Width / 10;
                g.DrawLine(grid, x, plot.Top, x, plot.Bottom);
            }
            for (int i = 1; i < 6; i++)
            {
                int y = plot.Top + i * plot.Height / 6;
                g.DrawLine(grid, plot.Left, y, plot.Right, y);
            }

            OtdrJob job = record.Job ?? new OtdrJob();
            double range = job.RangeKm > 0 ? job.RangeKm : Math.Max(1.0, job.LengthKm * 1.3);
            int endX = Clamp((int)Math.Round(job.LengthKm / Math.Max(0.001, range) * (plot.Width - 1)),
                18, plot.Width - 26);
            int ghostX = Clamp(endX * 2, 0, plot.Width - 1);
            bool hasGhost = job.GhostRule != null &&
                job.GhostRule.IndexOf("\u4e0d\u751f\u6210", StringComparison.Ordinal) < 0 &&
                (job.GhostRule.IndexOf("\u59cb\u7ec8", StringComparison.Ordinal) >= 0 || job.LengthKm < 10.0) &&
                job.LengthKm * 2.0 < range * 0.99;
            int seed = (record.FileName ?? "").GetHashCode() ^ Safe(job.FiberStart).GetHashCode();
            Random random = new Random(seed);
            PointF[] points = new PointF[plot.Width];
            double plateau = plot.Top + plot.Height * 0.48;
            double floor = plot.Top + plot.Height * 0.88;
            double endReflectance = EffectiveEndReflectance(job);
            double reflectionStrength = Math.Max(0.05, Math.Min(0.90, (endReflectance + 58.0) / 18.0));
            double endPeakFraction = 0.43 - reflectionStrength * 0.16;
            double ghostPeakFraction = 0.72 - reflectionStrength * 0.20;
            for (int px = 0; px < plot.Width; px++)
            {
                double y;
                if (px < 5)
                    y = plot.Top + plot.Height * (0.28 + px * 0.055);
                else if (px < endX - 2)
                    y = plateau + px / (double)Math.Max(1, endX) * plot.Height * 0.025 +
                        (random.NextDouble() - 0.5) * 1.4;
                else if (px <= endX + 1)
                    y = plot.Top + plot.Height * endPeakFraction + Math.Abs(px - endX) * 12;
                else
                {
                    double settle = 1.0 - Math.Exp(-(px - endX) / 13.0);
                    y = plateau * (1.0 - settle) + floor * settle +
                        (random.NextDouble() - 0.5) * (3.0 + settle * 10.0);
                    if (hasGhost && Math.Abs(px - ghostX) <= 2)
                        y = plot.Top + plot.Height * ghostPeakFraction + Math.Abs(px - ghostX) * 15;
                }
                y = Math.Max(plot.Top + 3, Math.Min(plot.Bottom - 3, y));
                points[px] = new PointF(plot.Left + px, (float)y);
            }
            g.DrawLines(curve, points);
            g.DrawString("A:0.0000 km", marker, Brushes.Black, plot.Left + 2, plot.Top + 2);
            int markerLeft = Math.Min(plot.Right - 64, plot.Left + endX + 4);
            Rectangle label = new Rectangle(markerLeft, plot.Top + 7, 60, 14);
            g.FillRectangle(Brushes.Blue, label);
            DrawCentered(g, "B " + job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture) + " km",
                marker, Brushes.White, label);
            g.DrawLine(Pens.Black, plot.Left + endX, plot.Top + 3, plot.Left + endX, plot.Bottom - 3);
        }

        static void DrawMobileEventTable(Graphics g, GeneratedRecord record, Rectangle area,
            Font micro, Pen thin)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            string reportFileName = MobileReportFileName(record, job);
            DrawEllipsis(g, reportFileName, micro, Brushes.Black,
                new RectangleF(area.Left, area.Top + 5, area.Width, 14));
            g.DrawLine(thin, area.Left, area.Top + 21, area.Right, area.Top + 21);

            string[] headers = new string[] {
                "\u5e8f\u53f7", "\u4e8b\u4ef6\u7c7b\u578b", "\u4f4d\u7f6e", "\u53cd\u5c04\u503c", "\u63d2\u5165\u635f\u8017",
                "\u8870\u51cf\u7cfb\u6570", "\u7d2f\u8ba1\u635f\u8017", "\u8d77\u59cb\u4e8b\u4ef6", "\u7ed3\u675f\u4e8b\u4ef6", "\u4e8b\u4ef6\u635f\u8017", "\u6ce8\u91ca"
            };
            int[] widths = new int[] { 25, 65, 46, 48, 48, 50, 48, 50, 50, 48, 40 };
            int x = area.Left;
            for (int i = 0; i < headers.Length; i++)
            {
                DrawCentered(g, headers[i], micro, Brushes.Black,
                    new RectangleF(x, area.Top + 24, widths[i], 23));
                x += widths[i];
            }
            g.DrawString("(km)", micro, Brushes.Black, area.Left + 90, area.Top + 43);
            g.DrawString("(dB)", micro, Brushes.Black, area.Left + 137, area.Top + 43);
            g.DrawString("(dB)", micro, Brushes.Black, area.Left + 186, area.Top + 43);
            g.DrawString("(dB/km)", micro, Brushes.Black, area.Left + 230, area.Top + 43);
            g.DrawString("(dB)", micro, Brushes.Black, area.Left + 287, area.Top + 43);
            g.DrawLine(thin, area.Left, area.Top + 58, area.Right, area.Top + 58);

            List<string[]> rows = new List<string[]>();
            int core = MobileCore(job.FiberStart);
            double endReflectance = EffectiveEndReflectance(job);
            double endAttenuation = MobileEndAttenuation(job);
            rows.Add(new string[] {
                "1", "\u5f00\u59cb\u4e8b\u4ef6", "0.0000", (endReflectance - 2.0 - (core % 5) * 0.12).ToString("0.000", CultureInfo.InvariantCulture),
                "--", "--", "--", "0.000", job.LengthKm.ToString("0.000", CultureInfo.InvariantCulture), "--", "--"
            });
            int eventCount = Math.Max(0, job.EventCount);
            for (int i = 0; i < eventCount && i < 3; i++)
            {
                double position = job.SplicePositionsKm != null && i < job.SplicePositionsKm.Length
                    ? job.SplicePositionsKm[i]
                    : job.LengthKm * (i + 1) / (eventCount + 1.0);
                double loss = job.SpliceLosses != null && i < job.SpliceLosses.Length
                    ? job.SpliceLosses[i] : 0.040 + (core + i) % 5 * 0.007;
                double attenuation = MobileEventAttenuation(job, core, i);
                rows.Add(new string[] {
                    (rows.Count + 1).ToString(CultureInfo.InvariantCulture), "\u975e\u53cd\u5c04\u4e8b\u4ef6",
                    position.ToString("0.0000", CultureInfo.InvariantCulture), "--",
                    loss.ToString("0.000", CultureInfo.InvariantCulture),
                    attenuation.ToString("0.000", CultureInfo.InvariantCulture),
                    Math.Max(0, position * attenuation).ToString("0.000", CultureInfo.InvariantCulture),
                    position.ToString("0.000", CultureInfo.InvariantCulture), "0.000",
                    loss.ToString("0.000", CultureInfo.InvariantCulture), "--"
                });
            }
            rows.Add(new string[] {
                (rows.Count + 1).ToString(CultureInfo.InvariantCulture), "\u7ed3\u675f\u4e8b\u4ef6",
                job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture),
                endReflectance.ToString("0.000", CultureInfo.InvariantCulture),
                Math.Max(0.020, job.InsertLoss * 0.12).ToString("0.000", CultureInfo.InvariantCulture),
                endAttenuation.ToString("0.000", CultureInfo.InvariantCulture),
                job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture),
                job.LengthKm.ToString("0.000", CultureInfo.InvariantCulture), "0.000",
                Math.Max(0.020, job.InsertLoss * 0.12).ToString("0.000", CultureInfo.InvariantCulture), "--"
            });
            double displayRange = job.RangeKm > 0 ? job.RangeKm : job.LengthKm * 2.2;
            bool hasGhost = job.GhostRule != null &&
                job.GhostRule.IndexOf("\u4e0d\u751f\u6210", StringComparison.Ordinal) < 0 &&
                (job.GhostRule.IndexOf("\u59cb\u7ec8", StringComparison.Ordinal) >= 0 || job.LengthKm < 10.0) &&
                job.LengthKm * 2.0 < displayRange * 0.99;
            if (hasGhost && rows.Count < 6)
            {
                double ghost = job.LengthKm * 2.0;
                double ghostAttenuation = MobileEventAttenuation(job, core, eventCount + 1);
                rows.Add(new string[] {
                    (rows.Count + 1).ToString(CultureInfo.InvariantCulture), "\u53cd\u5c04\u4e8b\u4ef6",
                    ghost.ToString("0.0000", CultureInfo.InvariantCulture),
                    (endReflectance - 3.0 - (core % 4) * 0.10).ToString("0.000", CultureInfo.InvariantCulture),
                    Math.Max(0.12, job.InsertLoss * 0.6).ToString("0.000", CultureInfo.InvariantCulture),
                    ghostAttenuation.ToString("0.000", CultureInfo.InvariantCulture),
                    (job.InsertLoss + 1.8).ToString("0.000", CultureInfo.InvariantCulture),
                    job.LengthKm.ToString("0.000", CultureInfo.InvariantCulture),
                    job.LengthKm.ToString("0.000", CultureInfo.InvariantCulture),
                    (job.InsertLoss + 1.6).ToString("0.000", CultureInfo.InvariantCulture), "--"
                });
            }

            int rowY = area.Top + 63;
            foreach (string[] values in rows)
            {
                x = area.Left;
                for (int i = 0; i < widths.Length; i++)
                {
                    DrawCentered(g, values[i], micro, Brushes.Black,
                        new RectangleF(x, rowY, widths[i], 15));
                    x += widths[i];
                }
                rowY += 16;
            }
        }

        static int MobileCore(string value)
        {
            int core;
            return Int32.TryParse(value, out core) && core > 0 ? core : 1;
        }

        static double MobileEndAttenuation(OtdrJob job)
        {
            double value = job != null && job.LengthKm > 0.000001 && job.InsertLoss > 0
                ? job.InsertLoss / job.LengthKm
                : (job == null ? 0.200 : job.LossDbPerKm);
            return Math.Round(Math.Max(0.001, value), 3);
        }

        static double MobileEventAttenuation(OtdrJob job, int core, int segmentIndex)
        {
            double baseline = MobileEndAttenuation(job);
            int baselineUnit = (int)Math.Round(baseline * 1000.0);
            int minUnit;
            int maxUnit;
            if (job != null && job.LossMinDbPerKm > 0 && job.LossMaxDbPerKm > 0)
            {
                minUnit = (int)Math.Round(Math.Min(job.LossMinDbPerKm, job.LossMaxDbPerKm) * 1000.0);
                maxUnit = (int)Math.Round(Math.Max(job.LossMinDbPerKm, job.LossMaxDbPerKm) * 1000.0);
            }
            else
            {
                minUnit = Math.Max(1, baselineUnit - 4);
                maxUnit = baselineUnit + 4;
            }

            baselineUnit = Clamp(baselineUnit, minUnit, maxUnit);
            List<int> candidates = new List<int>();
            for (int distance = 1; distance <= Math.Max(4, maxUnit - minUnit); distance++)
            {
                int lower = baselineUnit - distance;
                int upper = baselineUnit + distance;
                if (lower >= minUnit) candidates.Add(lower);
                if (upper <= maxUnit) candidates.Add(upper);
                if (candidates.Count >= 12) break;
            }
            if (candidates.Count == 0) return baselineUnit / 1000.0;
            int index = (Math.Abs(core) + Math.Max(0, segmentIndex)) % candidates.Count;
            return candidates[index] / 1000.0;
        }

        static string MobileReportFileName(GeneratedRecord record, OtdrJob job)
        {
            string name = Path.GetFileName(record == null ? "" : record.FileName ?? "");
            if (String.IsNullOrWhiteSpace(name)) name = job == null ? "" : job.Project ?? "";
            if (!name.EndsWith(".sor", StringComparison.OrdinalIgnoreCase)) name += ".sor";
            return name;
        }

        static void DrawSinglePanel(Graphics g, GeneratedRecord record, Rectangle area, Font body, Font small,
            Pen border, Pen grid, Pen curve)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            int column1 = area.Left;
            int column2 = area.Left + 380;
            int column3 = area.Left + 755;
            int y = area.Top;
            g.DrawLine(border, area.Left, y, area.Right, y);
            string displayFileName = UnicomDisplayFileName(record, job);
            DrawAutoFitText(g, "\u6587\u4ef6\uff1a" + displayFileName, body, Brushes.Black,
                new RectangleF(column1, y + 7, 650, 38), 10f, true);
            DrawAutoFitText(g, "\u6587\u4ef6\u65e5\u671f\uff1a" + job.Time.ToString("yyyy-M-d HH:mm:ss"),
                body, Brushes.Black, new RectangleF(column2 + 300, y + 10,
                area.Right - (column2 + 300), 32), 13f, false);
            g.DrawString("\u5149\u7f06\u53f7\uff1a", body, Brushes.Black, column1, y + 50);
            g.DrawString("\u5f00\u59cb\u4f4d\u7f6e\uff1a" + Safe(job.Start), body, Brushes.Black, column2, y + 50);
            g.DrawString("\u7528\u6237\uff1a" + Safe(job.Customer), body, Brushes.Black, column3, y + 50);
            g.DrawString("\u5149\u7ea4\u53f7\uff1a" + Safe(job.FiberStart), body, Brushes.Black, column1, y + 88);
            g.DrawString("\u7ed3\u675f\u4f4d\u7f6e\uff1a" + Safe(job.End), body, Brushes.Black, column2, y + 88);
            g.DrawString("\u8bbe\u5907\u540d\u79f0\uff1a" + Safe(job.Device), body, Brushes.Black, column3, y + 88);
            g.DrawString("\u64cd\u4f5c\u5458\uff1a" + Safe(job.Operator), body, Brushes.Black, column1, y + 126);
            g.DrawString("\u5149\u7ea4\u7c7b\u578b\uff1a\u901a\u7528\u5355\u6a21\u5149\u7ea4", body, Brushes.Black, column2, y + 126);
            g.DrawString("\u6ce2\u957f\uff1a" + job.Wavelength + " nm", body, Brushes.Black, column1, y + 164);
            g.DrawString("\u91cf\u7a0b\uff1a" + job.RangeKm.ToString("0.0", CultureInfo.InvariantCulture) + " km",
                body, Brushes.Black, column2, y + 164);
            g.DrawString("\u8109\u51b2\u5bbd\u5ea6\uff1a" + job.PulseNs + " ns", body, Brushes.Black, column3, y + 164);
            int averageCount = job.PulseNs == 50 && job.DurationSec <= 15 ? 125 : Math.Max(1, job.DurationSec * 300);
            g.DrawString("\u6d4b\u8bd5\u6a21\u5f0f\uff1a\u5e73\u5747\u6d4b\u8bd5", body, Brushes.Black, column1, y + 202);
            g.DrawString("\u5e73\u5747\u6b21\u6570\uff1a" + averageCount.ToString(CultureInfo.InvariantCulture),
                body, Brushes.Black, column2, y + 202);
            g.DrawString("\u6298\u5c04\u7387\uff1a" + job.Ior.ToString("0.00000", CultureInfo.InvariantCulture),
                body, Brushes.Black, column3, y + 202);
            g.DrawLine(border, area.Left, y + 244, area.Right, y + 244);

            g.DrawString("\u6d4b\u8bd5\u66f2\u7ebf\u56fe", body, Brushes.Black, area.Left, y + 256);
            Rectangle chart = new Rectangle(area.Left, y + 294, area.Width, 625);
            DrawReferenceChart(g, record, chart, body, small, border, grid, curve);

            int infoTop = y + 950;
            int half = area.Width / 2 - 28;
            DrawSingleMetricBlock(g, record, new Rectangle(area.Left + 80, infoTop, half - 45, 250),
                "\u0041-\u0042 \u6bb5\u4fe1\u606f", false, body, small, border);
            DrawSingleMetricBlock(g, record, new Rectangle(area.Left + area.Width / 2 + 30, infoTop, half - 45, 250),
                "\u0041/\u0042 \u70b9\u4fe1\u606f", true, body, small, border);

            int linkTop = y + 1220;
            g.DrawLine(border, area.Left, linkTop, area.Right, linkTop);
            DrawCentered(g, "\u5149\u7ea4\u94fe\u8def\u4fe1\u606f", body, Brushes.Black,
                new RectangleF(area.Left, linkTop + 4, area.Width, 34));
            g.DrawString("\u4e8b\u4ef6\u70b9\u6570\uff1a" + Math.Max(1, job.EventCount + 1),
                body, Brushes.Black, area.Left, linkTop + 45);
            g.DrawString("\u94fe\u8def\u957f\u5ea6\uff1a" + job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture) + " km",
                body, Brushes.Black, area.Left + 310, linkTop + 45);
            g.DrawString("\u94fe\u8def\u635f\u8017\uff1a" + job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                body, Brushes.Black, area.Left + 630, linkTop + 45);
            g.DrawString("\u94fe\u8def\u5e73\u5747\u635f\u8017\uff1a" + job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture) + " dB/km",
                body, Brushes.Black, area.Left + 840, linkTop + 45);
            g.DrawLine(border, area.Left, linkTop + 84, area.Right, linkTop + 84);
            DrawSingleEventTable(g, record, new Rectangle(area.Left, linkTop + 97, area.Width, 128),
                body, small, border);
        }

        static void DrawSingleMetricBlock(Graphics g, GeneratedRecord record, Rectangle area, string title,
            bool pointInfo, Font body, Font small, Pen border)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            DrawCentered(g, title, body, Brushes.Black, new RectangleF(area.Left, area.Top, area.Width, 34));
            g.DrawLine(border, area.Left, area.Top + 36, area.Right, area.Top + 36);
            string[] labels = pointInfo
                ? new string[] { "A \u4f4d\u7f6e", "B \u4f4d\u7f6e", "A \u5149\u529f\u7387", "B \u5149\u529f\u7387" }
                : new string[] { "A-B \u8ddd\u79bb", "A-B \u635f\u8017", "A-B \u5e73\u5747\u635f\u8017", "LSA \u5e73\u5747\u635f\u8017" };
            string[] values = pointInfo
                ? new string[] {
                    "0.00000 km",
                    job.LengthKm.ToString("0.00000", CultureInfo.InvariantCulture) + " km",
                    job.LaunchPowerDbm.ToString("0.000", CultureInfo.InvariantCulture) + " dBm",
                    (job.LaunchPowerDbm - job.InsertLoss).ToString("0.000", CultureInfo.InvariantCulture) + " dBm"
                }
                : new string[] {
                    job.LengthKm.ToString("0.00000", CultureInfo.InvariantCulture) + " km",
                    job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                    job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture) + " dB/km",
                    job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture) + " dB/km"
                };
            for (int i = 0; i < labels.Length; i++)
            {
                int lineY = area.Top + 45 + i * 37;
                g.DrawString(labels[i] + "\uff1a", small, Brushes.Black, area.Left, lineY);
                g.DrawString(values[i], small, Brushes.Black, area.Right - 190, lineY);
            }
            g.DrawLine(border, area.Left, area.Bottom - 6, area.Right, area.Bottom - 6);
        }

        static void DrawSingleEventTable(Graphics g, GeneratedRecord record, Rectangle area, Font body,
            Font small, Pen border)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            DrawCentered(g, "\u4e8b\u4ef6\u8868", body, Brushes.Black,
                new RectangleF(area.Left, area.Top, area.Width, 30));
            string[] headers = new string[] {
                "\u5e8f\u53f7", "\u4e8b\u4ef6\u7c7b\u578b", "\u8ddd\u79bb(km)", "\u5e73\u5747\u635f\u8017(dB/km)",
                "\u4e8b\u4ef6\u635f\u8017(dB)", "\u53cd\u5c04\u635f\u8017(dB)", "\u94fe\u8def\u635f\u8017(dB)"
            };
            int[] widths = new int[] { 75, 175, 145, 205, 170, 170, 127 };
            int x = area.Left;
            int headerY = area.Top + 35;
            for (int i = 0; i < headers.Length; i++)
            {
                g.DrawLine(border, x, headerY, x, area.Bottom);
                DrawCentered(g, headers[i], small, Brushes.Black,
                    new RectangleF(x + 2, headerY, widths[i] - 4, 34));
                string value = i == 0 ? "1" :
                    i == 1 ? "\u5149\u7ea4\u672b\u7aef" :
                    i == 2 ? job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture) :
                    i == 3 ? job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture) :
                    i == 4 ? "0.000" :
                    i == 5 ? "-32.885" :
                    job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture);
                DrawCentered(g, value, small, Brushes.Black,
                    new RectangleF(x + 2, headerY + 39, widths[i] - 4, 34));
                x += widths[i];
            }
            g.DrawLine(border, area.Right, headerY, area.Right, area.Bottom);
            g.DrawLine(border, area.Left, headerY, area.Right, headerY);
            g.DrawLine(border, area.Left, headerY + 36, area.Right, headerY + 36);
            g.DrawLine(border, area.Left, area.Bottom, area.Right, area.Bottom);
        }

        static void DrawReferencePanel(Graphics g, GeneratedRecord record, Rectangle area, Font body, Font small,
            Pen border, Pen grid, Pen curve)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            g.DrawLine(border, area.Left, area.Top, area.Right, area.Top);
            int left = area.Left;
            int rightColumn = area.Left + area.Width / 2 + 2;
            int line2 = area.Top + 43;
            int line3 = area.Top + 75;
            int line4 = area.Top + 107;
            int line5 = area.Top + 139;

            string displayFileName = UnicomDisplayFileName(record, job);
            DrawAutoFitText(g, "\u6587\u4ef6\uff1a" + displayFileName, body, Brushes.Black,
                new RectangleF(left, area.Top + 5, area.Width, 34), 10f, true);
            DrawAutoFitText(g, "\u6ce2\u957f\uff1a" + job.Wavelength + " nm", body, Brushes.Black,
                new RectangleF(left, line2, area.Width / 2 - 4, 28), 12f, false);
            DrawAutoFitText(g, "\u65e5\u671f\uff1a" + job.Time.ToString("yyyy-M-d HH:mm:ss"), body, Brushes.Black,
                new RectangleF(rightColumn, line2, area.Right - rightColumn, 28), 12f, false);
            DrawAutoFitText(g, "\u8109\u51b2\u5bbd\u5ea6\uff1a" + job.PulseNs + " ns", body, Brushes.Black,
                new RectangleF(left, line3, area.Width / 2 - 4, 28), 12f, false);
            DrawAutoFitText(g, "\u91cf\u7a0b\uff1a" + job.RangeKm.ToString("0.0", CultureInfo.InvariantCulture) + " km",
                body, Brushes.Black, new RectangleF(rightColumn, line3, area.Right - rightColumn, 28), 12f, false);
            int averageCount = job.PulseNs == 50 && job.DurationSec <= 15 ? 125 : Math.Max(1, job.DurationSec * 300);
            DrawAutoFitText(g, "\u5e73\u5747\u6b21\u6570\uff1a" + averageCount.ToString(CultureInfo.InvariantCulture),
                body, Brushes.Black, new RectangleF(left, line4, area.Width / 2 - 4, 28), 12f, false);
            DrawAutoFitText(g, "\u6d4b\u8bd5\u6a21\u5f0f\uff1a\u5e73\u5747\u6d4b\u8bd5", body, Brushes.Black,
                new RectangleF(rightColumn, line4, area.Right - rightColumn, 28), 12f, false);
            DrawAutoFitText(g, "\u6298\u5c04\u7387\uff1a" + job.Ior.ToString("0.00000", CultureInfo.InvariantCulture),
                body, Brushes.Black, new RectangleF(rightColumn, line5, area.Right - rightColumn, 28), 12f, false);

            bool detailedMetrics = area.Height >= 650;
            int metricHeight = detailedMetrics ? 154 : 80;
            int chartTop = area.Top + 170;
            int metricLine1 = area.Bottom - 70;
            int metricLine2 = area.Bottom - 34;
            Rectangle chart = new Rectangle(area.Left, chartTop, area.Width,
                Math.Max(150, area.Bottom - metricHeight - chartTop - 8));
            DrawReferenceChart(g, record, chart, body, small, border, grid, curve);

            int metricRight = area.Left + area.Width / 2;
            int eventPoints = Math.Max(1, job.EventCount + 1);
            if (detailedMetrics)
            {
                int metricTop = chart.Bottom + 8;
                int quarter = area.Width / 4;
                DrawCentered(g, "A-B \u6bb5\u4fe1\u606f", small, Brushes.Black,
                    new RectangleF(area.Left, metricTop, area.Width / 2 - 10, 27));
                DrawCentered(g, "\u5149\u7ea4\u94fe\u8def\u4fe1\u606f", small, Brushes.Black,
                    new RectangleF(metricRight + 10, metricTop, area.Width / 2 - 10, 27));
                g.DrawLine(border, area.Left, metricTop + 29, metricRight - 16, metricTop + 29);
                g.DrawLine(border, metricRight + 16, metricTop + 29, area.Right, metricTop + 29);
                string[] leftLabels = new string[] { "A-B \u8ddd\u79bb", "A-B \u635f\u8017", "\u5e73\u5747\u635f\u8017", "" };
                string[] leftValues = new string[] {
                    job.LengthKm.ToString("0.00000", CultureInfo.InvariantCulture) + " km",
                    job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                    job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture) + " dB/km",
                    ""
                };
                string[] rightLabels = new string[] { "\u4e8b\u4ef6\u70b9\u6570", "\u94fe\u8def\u957f\u5ea6", "\u94fe\u8def\u635f\u8017", "\u5e73\u5747\u635f\u8017" };
                string[] rightValues = new string[] {
                    eventPoints.ToString(CultureInfo.InvariantCulture),
                    job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture) + " km",
                    job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                    job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture) + " dB/km"
                };
                for (int i = 0; i < 4; i++)
                {
                    int lineY = metricTop + 34 + i * 28;
                    if (!String.IsNullOrEmpty(leftLabels[i]))
                    {
                        g.DrawString(leftLabels[i] + "\uff1a", small, Brushes.Black, area.Left, lineY);
                        g.DrawString(leftValues[i], small, Brushes.Black, area.Left + quarter + 4, lineY);
                    }
                    g.DrawString(rightLabels[i] + "\uff1a", small, Brushes.Black, metricRight + 16, lineY);
                    g.DrawString(rightValues[i], small, Brushes.Black, metricRight + quarter + 12, lineY);
                }
            }
            else
            {
                g.DrawString("\u4e8b\u4ef6\u70b9\u6570\uff1a " + eventPoints.ToString(CultureInfo.InvariantCulture),
                    body, Brushes.Black, area.Left, metricLine1);
                g.DrawString("\u94fe\u8def\u957f\u5ea6\uff1a " + job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture) + " km",
                    body, Brushes.Black, metricRight, metricLine1);
                g.DrawString("\u94fe\u8def\u635f\u8017\uff1a " + job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture) + " dB",
                    body, Brushes.Black, area.Left, metricLine2);
                g.DrawString("\u5e73\u5747\u635f\u8017\uff1a " + job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture) + " dB/km",
                    body, Brushes.Black, metricRight, metricLine2);
            }
            g.DrawLine(border, area.Left, area.Bottom, area.Right, area.Bottom);
        }

        static string BackscatterCoefficientText(OtdrJob job)
        {
            int wavelength = job == null ? 1550 : job.Wavelength;
            double value = wavelength == 850 ? -70.0 :
                wavelength == 1300 ? -75.0 :
                wavelength == 1310 ? -80.0 :
                wavelength == 1625 ? -82.0 : -81.9;
            return value.ToString("0.000", CultureInfo.InvariantCulture) + " dB";
        }

        static double EffectiveEndReflectance(OtdrJob job)
        {
            return job != null && job.EndReflectanceDb < 0 ? job.EndReflectanceDb : -48.0;
        }

        static void DrawReferenceChart(Graphics g, GeneratedRecord record, Rectangle plot, Font body, Font small,
            Pen border, Pen grid, Pen curve)
        {
            g.DrawRectangle(border, plot);
            for (int i = 1; i < 10; i++)
            {
                int x = plot.Left + i * plot.Width / 10;
                g.DrawLine(grid, x, plot.Top, x, plot.Bottom);
            }
            for (int i = 1; i < 5; i++)
            {
                int y = plot.Top + i * plot.Height / 5;
                g.DrawLine(grid, plot.Left, y, plot.Right, y);
            }

            ushort[] trace = ReadTrace(record);
            if (trace.Length < 2) return;
            OtdrJob job = record.Job ?? new OtdrJob();
            double rangeKm = job.RangeKm > 0 ? job.RangeKm : Math.Max(job.LengthKm, 1.0);
            int endIndex = Clamp((int)Math.Round(job.LengthKm / Math.Max(0.0001, rangeKm) * (trace.Length - 1)),
                0, trace.Length - 1);
            int ghostIndex = Clamp(endIndex * 2, 0, trace.Length - 1);
            bool hasGhost = job.GhostRule != null &&
                job.GhostRule.IndexOf("\u4e0d\u751f\u6210", StringComparison.Ordinal) < 0 &&
                (job.GhostRule.IndexOf("\u59cb\u7ec8", StringComparison.Ordinal) >= 0 || job.LengthKm < 10.0);
            double preMean, preDeviation;
            TraceStats(trace, Math.Max(0, endIndex / 8), Math.Max(1, endIndex - 12), out preMean, out preDeviation);
            double postMean, postDeviation;
            TraceStats(trace, Math.Min(trace.Length - 1, endIndex + 80), trace.Length - 1,
                out postMean, out postDeviation);
            preDeviation = Math.Max(18.0, preDeviation);
            postDeviation = Math.Max(55.0, postDeviation);
            int endPixel = Clamp((int)Math.Round(job.LengthKm / Math.Max(0.0001, rangeKm) * (plot.Width - 1)),
                0, plot.Width - 1);
            int ghostPixel = Clamp(endPixel * 2, 0, plot.Width - 1);
            double plateauY = plot.Top + plot.Height * 0.405;
            double peakY = plot.Top + plot.Height * 0.205;
            double floorY = plot.Top + plot.Height * 0.625;
            double ghostPeakY = plot.Top + plot.Height * 0.285;
            double transitionWidth = Math.Max(11.0, plot.Width * 0.038);
            PointF[] points = new PointF[plot.Width];
            for (int x = 0; x < plot.Width; x++)
            {
                int sample = Clamp((int)Math.Round(x / (double)Math.Max(1, plot.Width - 1) *
                    (trace.Length - 1)), 0, trace.Length - 1);
                double py;
                if (x < endPixel - 2)
                {
                    double progress = x / (double)Math.Max(1, endPixel);
                    double noise = ClampDouble((trace[sample] - preMean) / preDeviation, -2.5, 2.5);
                    py = plateauY + progress * plot.Height * 0.015 + noise * 1.6;
                }
                else
                {
                    int after = x - endPixel;
                    if (after <= 2)
                    {
                        py = peakY + Math.Abs(after) * 14.0;
                    }
                    else
                    {
                        double settle = 1.0 - Math.Exp(-(after - 2) / transitionWidth);
                        double baseline = peakY * (1.0 - settle) + floorY * settle;
                        baseline += Math.Max(0, after) / (double)Math.Max(1, plot.Width - endPixel) *
                            plot.Height * 0.018;
                        double noise = ClampDouble((trace[sample] - postMean) / postDeviation, -3.0, 3.0);
                        py = baseline + noise * (2.0 + settle * 7.5);
                        if (hasGhost)
                        {
                            int distance = Math.Abs(x - ghostPixel);
                            if (distance <= 2)
                                py = Math.Min(py, ghostPeakY + distance * 28.0);
                        }
                    }
                }
                py = Math.Max(plot.Top + 5, Math.Min(plot.Bottom - 5, py));
                points[x] = new PointF(plot.Left + x, (float)py);
            }
            g.DrawLines(curve, points);

            float startY = points[0].Y;
            g.DrawLine(border, plot.Left + 1, plot.Top, plot.Left + 1, plot.Bottom);
            DrawCross(g, plot.Left, startY, grid);
            g.DrawString("A:0.00000 km", body, Brushes.Black, plot.Left, plot.Top + 11);

            float endX = plot.Left + (float)(job.LengthKm / Math.Max(0.0001, rangeKm) * plot.Width);
            endX = Math.Max(plot.Left, Math.Min(plot.Right, endX));
            int endPointPixel = Clamp((int)(endX - plot.Left), 0, points.Length - 1);
            float endY = points[endPointPixel].Y;
            g.DrawLine(border, endX, plot.Top + 4, endX, plot.Bottom - 14);
            DrawTriangle(g, endX, endY - 4);
            int markerNumber = 1;
            if (job.SplicePositionsKm != null)
            {
                for (int i = 0; i < job.SplicePositionsKm.Length; i++)
                {
                    float eventX = plot.Left + (float)(job.SplicePositionsKm[i] / Math.Max(0.0001, rangeKm) * plot.Width);
                    eventX = Math.Max(plot.Left, Math.Min(plot.Right, eventX));
                    int px = Clamp((int)(eventX - plot.Left), 0, points.Length - 1);
                    float eventY = points[px].Y;
                    DrawTriangle(g, eventX, eventY - 3);
                    g.DrawString(markerNumber.ToString(CultureInfo.InvariantCulture), body, Brushes.Black,
                        eventX - 6, eventY + 7);
                    markerNumber++;
                }
            }
            g.DrawString(markerNumber.ToString(CultureInfo.InvariantCulture), body, Brushes.Black,
                endX - 6, Math.Min(plot.Bottom - 30, endY + 8));
            g.DrawString("B:" + job.LengthKm.ToString("0.00000", CultureInfo.InvariantCulture) + " km",
                body, Brushes.Black, Math.Min(plot.Right - 150, endX + 1), plot.Top + 41);
        }

        static void DrawTriangle(Graphics g, float x, float y)
        {
            PointF[] triangle = new PointF[] {
                new PointF(x, y - 9),
                new PointF(x - 7, y + 3),
                new PointF(x + 7, y + 3)
            };
            g.FillPolygon(Brushes.Black, triangle);
        }

        static void DrawCross(Graphics g, float x, float y, Pen pen)
        {
            g.DrawLine(pen, x - 8, y - 8, x + 8, y + 8);
            g.DrawLine(pen, x - 8, y + 8, x + 8, y - 8);
        }

        static void TraceStats(ushort[] trace, int from, int to, out double mean, out double deviation)
        {
            from = Clamp(from, 0, trace.Length - 1);
            to = Clamp(to, from, trace.Length - 1);
            double sum = 0;
            int count = to - from + 1;
            for (int i = from; i <= to; i++) sum += trace[i];
            mean = sum / Math.Max(1, count);
            double variance = 0;
            for (int i = from; i <= to; i++)
            {
                double delta = trace[i] - mean;
                variance += delta * delta;
            }
            deviation = Math.Sqrt(variance / Math.Max(1, count));
        }

        static double ClampDouble(double value, double min, double max)
        {
            return Math.Max(min, Math.Min(max, value));
        }

        static void DrawChart(Graphics g, GeneratedRecord record, Rectangle area, Font body, Font small,
            Pen border, Pen grid, Pen curve, Pen marker)
        {
            g.DrawRectangle(border, area);
            Rectangle plot = new Rectangle(area.Left + 44, area.Top + 24, area.Width - 58, area.Height - 58);
            for (int i = 0; i <= 10; i++)
            {
                int x = plot.Left + i * plot.Width / 10;
                g.DrawLine(grid, x, plot.Top, x, plot.Bottom);
            }
            for (int i = 0; i <= 7; i++)
            {
                int y = plot.Top + i * plot.Height / 7;
                g.DrawLine(grid, plot.Left, y, plot.Right, y);
            }
            g.DrawLine(Pens.Black, plot.Left, plot.Top, plot.Left, plot.Bottom);
            g.DrawLine(Pens.Black, plot.Left, plot.Bottom, plot.Right, plot.Bottom);
            g.DrawString("5.0dB/", small, Brushes.Black, area.Left + 4, area.Top + 3);

            ushort[] trace = ReadTrace(record);
            if (trace.Length > 1)
            {
                int min = 65535;
                int max = 0;
                for (int i = 0; i < trace.Length; i++)
                {
                    if (trace[i] < min) min = trace[i];
                    if (trace[i] > max) max = trace[i];
                }
                double span = Math.Max(1.0, max - min);
                OtdrJob job = record.Job ?? new OtdrJob();
                double rangeKm = job.RangeKm > 0 ? job.RangeKm : Math.Max(job.LengthKm, 1.0);
                int endIndex = Clamp((int)Math.Round(job.LengthKm / Math.Max(0.0001, rangeKm) * (trace.Length - 1)), 0, trace.Length - 1);
                int ghostIndex = Clamp(endIndex * 2, 0, trace.Length - 1);
                bool hasGhost = job.GhostRule != null && job.GhostRule.IndexOf("\u4e0d\u751f\u6210", StringComparison.Ordinal) < 0 &&
                    (job.GhostRule.IndexOf("\u59cb\u7ec8", StringComparison.Ordinal) >= 0 || job.LengthKm < 10.0);

                PointF[] points = new PointF[plot.Width];
                for (int x = 0; x < plot.Width; x++)
                {
                    int from = x * trace.Length / plot.Width;
                    int to = Math.Max(from + 1, (x + 1) * trace.Length / plot.Width);
                    if (to > trace.Length) to = trace.Length;
                    long sum = 0;
                    int localMin = 65535;
                    for (int i = from; i < to; i++)
                    {
                        sum += trace[i];
                        if (trace[i] < localMin) localMin = trace[i];
                    }
                    double value = sum / (double)Math.Max(1, to - from);
                    if ((endIndex >= from && endIndex < to) || (hasGhost && ghostIndex >= from && ghostIndex < to))
                        value = localMin;
                    else
                        value = value * 0.72 + trace[Math.Min(trace.Length - 1, (from + to) / 2)] * 0.28;
                    float py = (float)(plot.Top + 5 + (value - min) / span * (plot.Height - 10));
                    points[x] = new PointF(plot.Left + x, py);
                }
                g.DrawLines(curve, points);

                float endX = plot.Left + (float)(job.LengthKm / Math.Max(0.0001, rangeKm) * plot.Width);
                endX = Math.Max(plot.Left, Math.Min(plot.Right, endX));
                g.DrawLine(marker, endX, plot.Top, endX, plot.Bottom);
                PointF[] triangle = new PointF[] {
                    new PointF(endX, plot.Top + 8),
                    new PointF(endX - 7, plot.Top + 21),
                    new PointF(endX + 7, plot.Top + 21)
                };
                g.FillPolygon(Brushes.Red, triangle);
                g.DrawString("A", body, Brushes.Red, plot.Left - 2, plot.Bottom + 4);
                g.DrawString("B", body, Brushes.Red, endX - 7, plot.Bottom + 4);
            }
            g.DrawString("0.00000 km", small, Brushes.DarkOrange, plot.Left + 8, area.Bottom - 27);
            g.DrawString((record.Job == null ? 0 : record.Job.RangeKm).ToString("0.0", CultureInfo.InvariantCulture) + " km",
                small, Brushes.Black, plot.Right - 68, area.Bottom - 27);
        }

        static void DrawInfo(Graphics g, GeneratedRecord record, Rectangle area, Font section, Font body, Font small, Pen border)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            g.DrawRectangle(border, area);
            int firstBottom = area.Top + 145;
            int secondBottom = area.Top + 249;
            g.DrawLine(border, area.Left, firstBottom, area.Right, firstBottom);
            g.DrawLine(border, area.Left, secondBottom, area.Right, secondBottom);
            g.DrawString("\u6d4b\u8bd5\u6761\u4ef6", section, Brushes.Black, area.Left + 12, area.Top + 8);
            int averageCount = job.PulseNs == 50 && job.DurationSec <= 15 ? 125 : Math.Max(1, job.DurationSec * 300);
            DrawPair(g, "\u6ce2\u957f", job.Wavelength + " nm", area.Left + 14, area.Top + 43, body);
            DrawPair(g, "\u91cf\u7a0b", job.RangeKm.ToString("0.0", CultureInfo.InvariantCulture) + " km", area.Left + 224, area.Top + 43, body);
            DrawPair(g, "\u8109\u5bbd", job.PulseNs + " ns", area.Left + 14, area.Top + 77, body);
            DrawPair(g, "\u5e73\u5747\u6b21\u6570", averageCount.ToString(CultureInfo.InvariantCulture), area.Left + 224, area.Top + 77, body);
            DrawPair(g, "\u6298\u5c04\u7387", job.Ior.ToString("0.0000", CultureInfo.InvariantCulture), area.Left + 14, area.Top + 111, body);
            DrawPair(g, "\u6a21\u5f0f", "\u5e73\u5747\u6d4b\u8bd5", area.Left + 224, area.Top + 111, body);

            g.DrawString("\u5149\u7ea4\u4fe1\u606f", section, Brushes.Black, area.Left + 12, firstBottom + 8);
            DrawPair(g, "\u5149\u7ea4\u53f7", Safe(job.FiberStart), area.Left + 14, firstBottom + 42, body);
            DrawPair(g, "\u5149\u7ea4\u7c7b\u578b", "\u5355\u6a21", area.Left + 224, firstBottom + 42, body);
            DrawPair(g, "\u64cd\u4f5c\u8005", Safe(job.Operator), area.Left + 14, firstBottom + 76, body);

            g.DrawString("\u6587\u4ef6", section, Brushes.Black, area.Left + 12, secondBottom + 8);
            string shortName = Path.GetFileName(record.FileName ?? "");
            DrawEllipsis(g, "\u6587\u4ef6\u540d\uff1a" + shortName, small, Brushes.Black,
                new RectangleF(area.Left + 14, secondBottom + 39, area.Width - 28, 25));
            g.DrawString("\u6587\u4ef6\u65e5\u671f\uff1a" + job.Time.ToString("yyyy-MM-dd HH:mm:ss"),
                small, Brushes.Black, area.Left + 14, secondBottom + 70);
        }

        static void DrawEventTable(Graphics g, GeneratedRecord record, Rectangle area, Font section, Font body, Font small, Pen border)
        {
            OtdrJob job = record.Job ?? new OtdrJob();
            g.DrawRectangle(border, area);
            int[] widths = new int[] { 70, 205, 145, 205, 205, 215, 250 };
            string[] headers = new string[] {
                "\u7f16\u53f7", "\u7c7b\u578b", "\u8ddd\u79bb(km)", "\u5e73\u5747\u635f\u8017(dB/km)",
                "\u4e8b\u4ef6\u8870\u51cf\u635f\u8017(dB)", "\u53cd\u5c04\u8870\u51cf\u635f\u8017(dB)", "\u94fe\u8def\u8870\u51cf\u635f\u8017(dB)"
            };
            int headerHeight = 43;
            int dataHeight = 42;
            int x = area.Left;
            for (int i = 0; i < widths.Length; i++)
            {
                g.DrawRectangle(border, x, area.Top, widths[i], headerHeight);
                DrawCentered(g, headers[i], small, Brushes.Black, new RectangleF(x + 2, area.Top + 2, widths[i] - 4, headerHeight - 4));
                g.DrawRectangle(border, x, area.Top + headerHeight, widths[i], dataHeight);
                string value = "";
                if (i == 0) value = "1";
                else if (i == 1) value = "\u5149\u7ea4\u672b\u7aef";
                else if (i == 2) value = job.LengthKm.ToString("0.0000", CultureInfo.InvariantCulture);
                else if (i == 3) value = job.LossDbPerKm.ToString("0.000", CultureInfo.InvariantCulture);
                else if (i == 4) value = "--";
                else if (i == 5) value = "-32.885";
                else if (i == 6) value = job.InsertLoss.ToString("0.000", CultureInfo.InvariantCulture);
                DrawCentered(g, value, body, Brushes.Black, new RectangleF(x + 2, area.Top + headerHeight + 2, widths[i] - 4, dataHeight - 4));
                x += widths[i];
            }
            string footer = "\u6ce2\u957f: " + job.Wavelength + " nm     \u5149\u7ea4\u53f7: " + Safe(job.FiberStart) +
                "     \u8d77\u70b9: " + Safe(job.Start) + "     \u7ec8\u70b9: " + Safe(job.End) +
                "     \u9879\u76ee: " + Safe(job.Project);
            DrawEllipsis(g, footer, small, Brushes.Black,
                new RectangleF(area.Left + 8, area.Top + headerHeight + dataHeight + 10, area.Width - 16, 28));
        }

        static ushort[] ReadTrace(GeneratedRecord record)
        {
            try
            {
                if (!String.IsNullOrWhiteSpace(record.FilePath) && File.Exists(record.FilePath))
                {
                    byte[] bytes = File.ReadAllBytes(record.FilePath);
                    byte[] name = Encoding.ASCII.GetBytes("DataPts");
                    int offset = Find(bytes, name);
                    if (offset >= 0)
                    {
                        int p = offset + name.Length + 1;
                        int total = BitConverter.ToInt32(bytes, p); p += 4;
                        int scales = BitConverter.ToInt16(bytes, p); p += 2;
                        if (scales > 0)
                        {
                            int points = BitConverter.ToInt32(bytes, p); p += 4;
                            p += 2;
                            points = Math.Min(points, total);
                            if (points > 1 && p + points * 2 <= bytes.Length)
                            {
                                ushort[] trace = new ushort[points];
                                for (int i = 0; i < points; i++)
                                    trace[i] = BitConverter.ToUInt16(bytes, p + i * 2);
                                return trace;
                            }
                        }
                    }
                }
            }
            catch { }
            return FallbackTrace(record.Job);
        }

        static ushort[] FallbackTrace(OtdrJob job)
        {
            int count = 1800;
            ushort[] trace = new ushort[count];
            double range = job != null && job.RangeKm > 0 ? job.RangeKm : 2.0;
            double length = job != null && job.LengthKm > 0 ? job.LengthKm : 1.0;
            int end = Clamp((int)(length / range * (count - 1)), 40, count - 80);
            Random random = new Random((job == null ? 1 : Safe(job.FiberStart).GetHashCode()) ^ 7919);
            for (int i = 0; i < count; i++)
            {
                double value;
                if (i < end - 3) value = 30000 + i * 0.4 + random.NextDouble() * 35;
                else if (i <= end + 3) value = 20500 + Math.Abs(i - end) * 1300;
                else value = 51000 + random.NextDouble() * 4500;
                trace[i] = (ushort)Math.Max(1000, Math.Min(65000, value));
            }
            return trace;
        }

        static int Find(byte[] source, byte[] pattern)
        {
            for (int i = 0; i <= source.Length - pattern.Length; i++)
            {
                bool same = true;
                for (int j = 0; j < pattern.Length; j++)
                {
                    if (source[i + j] != pattern[j]) { same = false; break; }
                }
                if (same) return i;
            }
            return -1;
        }

        static void DrawPair(Graphics g, string label, string value, float x, float y, Font font)
        {
            g.DrawString(label + "\uff1a", font, Brushes.Black, x, y);
            g.DrawString(value ?? "", font, Brushes.Black, x + 88, y);
        }

        static void DrawCentered(Graphics g, string text, Font font, Brush brush, RectangleF rectangle)
        {
            using (StringFormat format = new StringFormat())
            {
                format.Alignment = StringAlignment.Center;
                format.LineAlignment = StringAlignment.Center;
                format.Trimming = StringTrimming.EllipsisCharacter;
                g.DrawString(text ?? "", font, brush, rectangle, format);
            }
        }

        static void DrawEllipsis(Graphics g, string text, Font font, Brush brush, RectangleF rectangle)
        {
            using (StringFormat format = new StringFormat(StringFormatFlags.NoWrap))
            {
                format.Trimming = StringTrimming.EllipsisCharacter;
                format.LineAlignment = StringAlignment.Center;
                g.DrawString(text ?? "", font, brush, rectangle, format);
            }
        }

        static void DrawClipped(Graphics g, string text, Font font, Brush brush, RectangleF rectangle)
        {
            using (StringFormat format = new StringFormat(StringFormatFlags.NoWrap))
            {
                format.Trimming = StringTrimming.None;
                format.LineAlignment = StringAlignment.Center;
                g.DrawString(text ?? "", font, brush, rectangle, format);
            }
        }

        static void DrawAutoFitText(Graphics g, string text, Font font, Brush brush, RectangleF rectangle,
            float minimumFontSize, bool allowTwoLines)
        {
            string value = text ?? "";
            float startSize = Math.Max(minimumFontSize, font.Size);
            float singleLineMinimum = allowTwoLines
                ? Math.Max(minimumFontSize, startSize * 0.72f)
                : minimumFontSize;

            for (float size = startSize; size >= singleLineMinimum; size -= 1f)
            {
                using (Font fitFont = new Font(font.FontFamily, size, font.Style, font.Unit))
                using (StringFormat format = new StringFormat(StringFormatFlags.NoWrap))
                {
                    format.LineAlignment = StringAlignment.Center;
                    SizeF measured = g.MeasureString(value, fitFont, Int32.MaxValue, format);
                    if (measured.Width <= rectangle.Width - 2f)
                    {
                        g.DrawString(value, fitFont, brush, rectangle, format);
                        return;
                    }
                }
            }

            if (allowTwoLines)
            {
                for (float size = startSize; size >= minimumFontSize; size -= 1f)
                {
                    using (Font fitFont = new Font(font.FontFamily, size, font.Style, font.Unit))
                    using (StringFormat format = new StringFormat(StringFormatFlags.LineLimit))
                    {
                        format.LineAlignment = StringAlignment.Center;
                        int charactersFitted;
                        int linesFilled;
                        g.MeasureString(value, fitFont,
                            new SizeF(Math.Max(1f, rectangle.Width - 2f), Math.Max(1f, rectangle.Height - 2f)),
                            format, out charactersFitted, out linesFilled);
                        if (charactersFitted >= value.Length && linesFilled <= 2)
                        {
                            g.DrawString(value, fitFont, brush, rectangle, format);
                            return;
                        }
                    }
                }
            }

            using (Font fitFont = new Font(font.FontFamily, minimumFontSize, font.Style, font.Unit))
            using (StringFormat format = new StringFormat(
                allowTwoLines ? StringFormatFlags.LineLimit : StringFormatFlags.NoWrap))
            {
                format.LineAlignment = StringAlignment.Center;
                format.Trimming = StringTrimming.EllipsisCharacter;
                g.DrawString(value, fitFont, brush, rectangle, format);
            }
        }

        static string UnicomDisplayFileName(GeneratedRecord record, OtdrJob job)
        {
            string fileName = Path.GetFileName(record == null ? "" : record.FileName ?? "");
            if (!String.IsNullOrWhiteSpace(fileName)) return fileName;
            return job == null ? "" : job.Project ?? "";
        }

        static string Safe(string value) { return value ?? ""; }
        static int Clamp(int value, int min, int max) { return Math.Max(min, Math.Min(max, value)); }

        static byte[] EncodeJpeg(Bitmap bitmap, long quality)
        {
            using (MemoryStream stream = new MemoryStream())
            {
                ImageCodecInfo codec = null;
                foreach (ImageCodecInfo candidate in ImageCodecInfo.GetImageEncoders())
                {
                    if (candidate.FormatID == ImageFormat.Jpeg.Guid) { codec = candidate; break; }
                }
                if (codec == null)
                {
                    bitmap.Save(stream, ImageFormat.Jpeg);
                }
                else
                {
                    using (EncoderParameters parameters = new EncoderParameters(1))
                    {
                        parameters.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
                        bitmap.Save(stream, codec, parameters);
                    }
                }
                return stream.ToArray();
            }
        }

        static byte[] ImageObject(byte[] jpeg, int width, int height)
        {
            string dictionary = "/Type /XObject /Subtype /Image /Width " + width +
                " /Height " + height + " /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode";
            return StreamObject(dictionary, jpeg);
        }

        static byte[] StreamObject(string dictionary, byte[] data)
        {
            byte[] start = Encoding.ASCII.GetBytes("<< " + dictionary + " /Length " +
                data.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
            byte[] end = Encoding.ASCII.GetBytes("\nendstream");
            byte[] result = new byte[start.Length + data.Length + end.Length];
            Buffer.BlockCopy(start, 0, result, 0, start.Length);
            Buffer.BlockCopy(data, 0, result, start.Length, data.Length);
            Buffer.BlockCopy(end, 0, result, start.Length + data.Length, end.Length);
            return result;
        }

        static int AddObject(List<byte[]> objects, byte[] bytes)
        {
            objects.Add(bytes);
            return objects.Count;
        }

        static void SavePdf(string path, List<byte[]> objects)
        {
            using (FileStream stream = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteAscii(stream, "%PDF-1.4\n%");
                stream.WriteByte(226); stream.WriteByte(227); stream.WriteByte(207); stream.WriteByte(211);
                WriteAscii(stream, "\n");
                long[] offsets = new long[objects.Count + 1];
                for (int i = 0; i < objects.Count; i++)
                {
                    offsets[i + 1] = stream.Position;
                    WriteAscii(stream, (i + 1).ToString(CultureInfo.InvariantCulture) + " 0 obj\n");
                    stream.Write(objects[i], 0, objects[i].Length);
                    WriteAscii(stream, "\nendobj\n");
                }
                long xref = stream.Position;
                WriteAscii(stream, "xref\n0 " + (objects.Count + 1).ToString(CultureInfo.InvariantCulture) +
                    "\n0000000000 65535 f \n");
                for (int i = 1; i < offsets.Length; i++)
                    WriteAscii(stream, offsets[i].ToString("0000000000", CultureInfo.InvariantCulture) + " 00000 n \n");
                WriteAscii(stream, "trailer\n<< /Size " + (objects.Count + 1).ToString(CultureInfo.InvariantCulture) +
                    " /Root 1 0 R >>\nstartxref\n" + xref.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n");
            }
        }

        static void WriteAscii(Stream stream, string text)
        {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            stream.Write(bytes, 0, bytes.Length);
        }
    }

    public class ComprehensiveReportResult
    {
        public bool ExcelWritten;
        public bool PdfWritten;
        public string ExcelPath;
        public string PdfPath;
        public string PdfError;
    }

    public static class ComprehensiveReportGenerator
    {
        public static ComprehensiveReportResult Write(string outputDirectory, List<GeneratedRecord> records,
            bool includeLossRelay, bool includeChannel, bool outputExcel, bool outputPdf)
        {
            return Write(outputDirectory, records, includeLossRelay, includeChannel,
                outputExcel, outputPdf, "OTDR\u7efc\u5408\u6d4b\u8bd5\u8bb0\u5f55");
        }

        public static ComprehensiveReportResult Write(string outputDirectory, List<GeneratedRecord> records,
            bool includeLossRelay, bool includeChannel, bool outputExcel, bool outputPdf, string outputBaseName)
        {
            ComprehensiveReportResult result = new ComprehensiveReportResult();
            if (records == null || records.Count == 0 || (!includeLossRelay && !includeChannel) ||
                (!outputExcel && !outputPdf))
                return result;

            Directory.CreateDirectory(outputDirectory);
            string safeBaseName = CleanOutputBaseName(outputBaseName);
            string workbookPath = outputExcel
                ? Path.Combine(outputDirectory, safeBaseName + ".xlsx")
                : Path.Combine(Path.GetTempPath(), "OTDR-Report-" + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                OpticalReportWriter.WriteCombined(workbookPath, records, includeLossRelay, includeChannel);
                if (outputExcel)
                {
                    result.ExcelPath = workbookPath;
                    result.ExcelWritten = File.Exists(workbookPath) && new FileInfo(workbookPath).Length > 0;
                }
                if (outputPdf)
                {
                    result.PdfPath = Path.Combine(outputDirectory, safeBaseName + ".pdf");
                    string exportError;
                    result.PdfWritten = ExcelPdfExporter.TryExport(workbookPath, result.PdfPath, out exportError);
                    result.PdfError = exportError;
                }
            }
            finally
            {
                if (!outputExcel)
                {
                    try { if (File.Exists(workbookPath)) File.Delete(workbookPath); }
                    catch { }
                }
            }
            return result;
        }

        public static ComprehensiveReportResult WriteOrderedPdf(string outputDirectory,
            List<List<GeneratedRecord>> groups, bool includeLossRelay, bool includeChannel,
            string outputBaseName)
        {
            ComprehensiveReportResult result = new ComprehensiveReportResult();
            if (groups == null || groups.Count == 0 || (!includeLossRelay && !includeChannel))
                return result;

            Directory.CreateDirectory(outputDirectory);
            string safeBaseName = CleanOutputBaseName(outputBaseName);
            string workbookPath = Path.Combine(
                Path.GetTempPath(), "OTDR-Merged-Report-" + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                OpticalReportWriter.WriteOrderedCombined(
                    workbookPath, groups, includeLossRelay, includeChannel);
                result.PdfPath = Path.Combine(outputDirectory, safeBaseName + ".pdf");
                string exportError;
                result.PdfWritten = ExcelPdfExporter.TryExport(
                    workbookPath, result.PdfPath, out exportError);
                result.PdfError = exportError;
            }
            finally
            {
                try { if (File.Exists(workbookPath)) File.Delete(workbookPath); }
                catch { }
            }
            return result;
        }

        static string CleanOutputBaseName(string value)
        {
            string name = String.IsNullOrWhiteSpace(value)
                ? "OTDR\u7efc\u5408\u6d4b\u8bd5\u8bb0\u5f55"
                : value.Trim();
            foreach (char invalid in Path.GetInvalidFileNameChars())
                name = name.Replace(invalid, '_');
            name = name.TrimEnd(' ', '.');
            if (name.Length > 120) name = name.Substring(0, 120);
            return String.IsNullOrWhiteSpace(name) ? "OTDR\u7efc\u5408\u6d4b\u8bd5\u8bb0\u5f55" : name;
        }
    }

    public static class ExcelPdfExporter
    {
        public static bool TryExport(string workbookPath, string pdfPath, out string error)
        {
            error = "";
            object excel = null;
            object workbooks = null;
            object workbook = null;
            try
            {
                Type excelType = Type.GetTypeFromProgID("Excel.Application");
                if (excelType == null)
                    throw new InvalidOperationException("\u672a\u68c0\u6d4b\u5230 Microsoft Excel\uff0c\u5df2\u4fdd\u7559 xlsx \u6587\u4ef6\u3002");
                excel = Activator.CreateInstance(excelType);
                SetProperty(excel, "Visible", false);
                SetProperty(excel, "DisplayAlerts", false);
                SetProperty(excel, "ScreenUpdating", false);
                workbooks = GetProperty(excel, "Workbooks");
                object missing = System.Reflection.Missing.Value;
                workbook = Invoke(workbooks, "Open", new object[] {
                    Path.GetFullPath(workbookPath), missing, true, missing, missing, missing, true,
                    missing, missing, false, false, missing, false, true, missing
                });
                Invoke(workbook, "ExportAsFixedFormat", new object[] {
                    0, Path.GetFullPath(pdfPath), 0, true, false, missing, missing, false, missing
                });
                if (!File.Exists(pdfPath) || new FileInfo(pdfPath).Length == 0)
                    throw new IOException("\u0045\u0078\u0063\u0065\u006c \u672a\u8f93\u51fa\u6709\u6548\u7684 PDF \u6587\u4ef6\u3002");
                return true;
            }
            catch (Exception ex)
            {
                error = ex.InnerException == null ? ex.Message : ex.InnerException.Message;
                return false;
            }
            finally
            {
                try
                {
                    if (workbook != null)
                        Invoke(workbook, "Close", new object[] { false, System.Reflection.Missing.Value, System.Reflection.Missing.Value });
                }
                catch { }
                try
                {
                    if (excel != null) Invoke(excel, "Quit", new object[0]);
                }
                catch { }
                ReleaseCom(workbook);
                ReleaseCom(workbooks);
                ReleaseCom(excel);
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        static object GetProperty(object target, string name)
        {
            return target.GetType().InvokeMember(name,
                System.Reflection.BindingFlags.GetProperty, null, target, null);
        }

        static void SetProperty(object target, string name, object value)
        {
            target.GetType().InvokeMember(name,
                System.Reflection.BindingFlags.SetProperty, null, target, new object[] { value });
        }

        static object Invoke(object target, string name, object[] arguments)
        {
            return target.GetType().InvokeMember(name,
                System.Reflection.BindingFlags.InvokeMethod, null, target, arguments);
        }

        static void ReleaseCom(object value)
        {
            if (value == null || !System.Runtime.InteropServices.Marshal.IsComObject(value)) return;
            try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(value); }
            catch { }
        }
    }

    public static class OpticalReportWriter
    {
        const string XmlHeader = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
        static readonly Random reportRng = new Random();

        public static void Write(string path, List<GeneratedRecord> records)
        {
            if (records == null || records.Count == 0) return;
            List<ReportSheet> sheets = new List<ReportSheet>();
            sheets.Add(new ReportSheet("光衰", BuildLossSheet(records)));
            if (HasSpliceEvents(records))
            {
                sheets.Add(new ReportSheet("中继(单向)", BuildRelaySheet(records)));
                sheets.Add(new ReportSheet("接头损耗", BuildJointLossSheet(records)));
            }
            WriteSheets(path, sheets);
        }

        public static void WriteChannel(string path, List<GeneratedRecord> records)
        {
            if (records == null || records.Count == 0) return;
            List<ReportSheet> sheets = new List<ReportSheet>();
            sheets.Add(new ReportSheet("光纤通道衰减", BuildChannelSheet(records)));
            WriteSheets(path, sheets);
        }

        public static void WriteCombined(string path, List<GeneratedRecord> records, bool includeLossRelay, bool includeChannel)
        {
            if (records == null || records.Count == 0) return;
            List<ReportSheet> sheets = new List<ReportSheet>();
            if (includeLossRelay)
            {
                sheets.Add(new ReportSheet("光衰", BuildLossSheet(records)));
                if (HasSpliceEvents(records))
                {
                    sheets.Add(new ReportSheet("中继(单向)", BuildRelaySheet(records)));
                    sheets.Add(new ReportSheet("接头损耗", BuildJointLossSheet(records)));
                }
            }
            if (includeChannel)
                sheets.Add(new ReportSheet("光纤通道衰减", BuildChannelSheet(records)));
            WriteSheets(path, sheets);
        }

        public static void WriteOrderedCombined(string path, List<List<GeneratedRecord>> groups,
            bool includeLossRelay, bool includeChannel)
        {
            if (groups == null || groups.Count == 0) return;
            List<ReportSheet> sheets = new List<ReportSheet>();
            for (int i = 0; i < groups.Count; i++)
            {
                List<GeneratedRecord> records = groups[i];
                if (records == null || records.Count == 0) continue;
                string prefix = (i + 1).ToString("000", CultureInfo.InvariantCulture) + "-";
                if (includeLossRelay)
                {
                    sheets.Add(new ReportSheet(prefix + "光衰", BuildLossSheet(records)));
                    if (HasSpliceEvents(records))
                    {
                        sheets.Add(new ReportSheet(prefix + "中继", BuildRelaySheet(records)));
                        sheets.Add(new ReportSheet(prefix + "接头损耗", BuildJointLossSheet(records)));
                    }
                }
                if (includeChannel)
                    sheets.Add(new ReportSheet(prefix + "通道衰减", BuildChannelSheet(records)));
            }
            if (sheets.Count > 0) WriteSheets(path, sheets);
        }

        public static void WriteImportTemplate(string path)
        {
            List<ReportSheet> sheets = new List<ReportSheet>();
            sheets.Add(new ReportSheet("批量导入", BuildImportTemplateSheet()));
            WriteSheets(path, sheets);
        }

        static void WriteSheets(string path, List<ReportSheet> sheets)
        {
            using (FileStream file = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                WriteEntry(zip, "[Content_Types].xml", ContentTypes(sheets.Count));
                WriteEntry(zip, "_rels/.rels", RootRelationships());
                WriteEntry(zip, "xl/workbook.xml", WorkbookXml(sheets));
                WriteEntry(zip, "xl/_rels/workbook.xml.rels", WorkbookRelationships(sheets.Count));
                WriteEntry(zip, "xl/styles.xml", StylesXml());
                for (int i = 0; i < sheets.Count; i++)
                    WriteEntry(zip, "xl/worksheets/sheet" + (i + 1) + ".xml", sheets[i].Xml);
            }
        }

        static string BuildImportTemplateSheet()
        {
            const int cols = 16;
            SheetBuilder s = new SheetBuilder(cols);
            s.Widths = new double[] { 22, 22, 14, 14, 10, 11, 24, 10, 10, 12, 8, 7, 7, 7, 7, 7 };
            string[] headers = new string[] {
                "文件夹名称（可空）", "文件名称", "起点", "终点", "长度 km", "事件(接头)", "接头位置 km（可空，多个用逗号）",
                "开始芯序", "结束芯序", "测试人", "年", "月", "日", "时", "分", "秒"
            };
            s.BeginRow(1, 26);
            for (int c = 0; c < headers.Length; c++) s.Text(1, c + 1, headers[c], 3);
            s.EndRow();
            return s.Build(false);
        }

        static string BuildChannelSheet(List<GeneratedRecord> records)
        {
            const int cols = 14;
            SheetBuilder s = new SheetBuilder(cols);
            s.Widths = new double[] { 7, 7, 10, 10, 10, 10, 11, 7, 7, 10, 10, 10, 10, 11 };
            List<List<GeneratedRecord>> groups = GroupByRow(records);
            int row = 1;
            double usedPageHeight = 0;
            foreach (List<GeneratedRecord> group in groups)
            {
                int pairs = Math.Max(1, (group.Count + 1) / 2);
                if (StartNewPageForBlock(ref usedPageHeight, 110 + pairs * 40) && row > 1)
                    s.AddRowPageBreak(row - 1);
                GeneratedRecord first = group[0];
                s.BeginRow(row, 27);
                s.Text(row, 1, RouteTitle(first.Job, "光纤通道衰减测试记录"), 1);
                s.EndRow();
                s.Merge(row, 1, row, cols);
                row++;

                s.BeginRow(row, 21);
                s.Text(row, 1, "光源：OLS3-3", 2);
                s.Text(row, 4, "光功率计：Anritsu", 2);
                s.Text(row, 7, "波长：" + first.Job.Wavelength + " nm", 2);
                s.Text(row, 10, "纤长：" + first.InputLengthKm.ToString("0.000", CultureInfo.InvariantCulture) + " km", 2);
                s.EndRow();
                s.Merge(row, 1, row, 3);
                s.Merge(row, 4, row, 6);
                s.Merge(row, 7, row, 9);
                s.Merge(row, 10, row, cols);
                row++;

                int header1 = row;
                int header2 = row + 1;
                s.BeginRow(header1, 21);
                AddChannelHeaderTop(s, header1, header2, 1);
                AddChannelHeaderTop(s, header1, header2, 8);
                s.EndRow();
                s.BeginRow(header2, 20);
                AddChannelHeaderBottom(s, header2, 1);
                AddChannelHeaderBottom(s, header2, 8);
                s.EndRow();
                row += 2;

                for (int pair = 0; pair < pairs; pair++)
                {
                    int topRow = row;
                    int bottomRow = row + 1;
                    s.BeginRow(topRow, 20);
                    AddChannelFiberTop(s, topRow, bottomRow, 1, pair * 2 < group.Count ? group[pair * 2] : null);
                    AddChannelFiberTop(s, topRow, bottomRow, 8, pair * 2 + 1 < group.Count ? group[pair * 2 + 1] : null);
                    s.EndRow();
                    s.BeginRow(bottomRow, 20);
                    AddChannelFiberBottom(s, bottomRow, 1, pair * 2 < group.Count ? group[pair * 2] : null);
                    AddChannelFiberBottom(s, bottomRow, 8, pair * 2 + 1 < group.Count ? group[pair * 2 + 1] : null);
                    s.EndRow();
                    row += 2;
                }

                AddReportFooter(s, row, cols, first.Job);
                row++;
            }
            return s.Build(false);
        }

        static void AddChannelHeaderTop(SheetBuilder s, int row, int bottomRow, int startCol)
        {
            s.Text(row, startCol, "光纤序号", 3);
            s.Text(row, startCol + 1, "测向", 3);
            s.Text(row, startCol + 2, "损耗", 3);
            s.Blank(row, startCol + 3, 3);
            s.Blank(row, startCol + 4, 3);
            s.Text(row, startCol + 5, "a平均", 3);
            s.Blank(row, startCol + 6, 3);
            s.Merge(row, startCol, bottomRow, startCol);
            s.Merge(row, startCol + 1, bottomRow, startCol + 1);
            s.Merge(row, startCol + 2, row, startCol + 4);
            s.Merge(row, startCol + 5, row, startCol + 6);
        }

        static void AddChannelHeaderBottom(SheetBuilder s, int row, int startCol)
        {
            s.Blank(row, startCol, 3);
            s.Blank(row, startCol + 1, 3);
            s.Text(row, startCol + 2, "P入", 3);
            s.Text(row, startCol + 3, "P出", 3);
            s.Text(row, startCol + 4, "a", 3);
            s.Text(row, startCol + 5, "dB", 3);
            s.Text(row, startCol + 6, "dB/km", 3);
        }

        static void AddChannelFiberTop(SheetBuilder s, int row, int bottomRow, int startCol, GeneratedRecord record)
        {
            if (record == null)
            {
                for (int c = 0; c < 7; c++) s.Blank(row, startCol + c, c >= 2 ? 5 : 4);
                return;
            }

            ChannelMeasurement m = CreateChannelMeasurement(record.Job);
            record.Channel = m;
            s.Number(row, startCol, ParseCore(record.Job.FiberStart), 4);
            s.Text(row, startCol + 1, "A-B", 4);
            s.Number(row, startCol + 2, m.InputAb, 5);
            s.Number(row, startCol + 3, m.OutputAb, 5);
            s.Formula(row, startCol + 4, CellAddress(row, startCol + 2) + "-" + CellAddress(row, startCol + 3), m.LossAb, 5);
            s.Formula(row, startCol + 5, "AVERAGE(" + CellAddress(row, startCol + 4) + "," + CellAddress(bottomRow, startCol + 4) + ")", m.AverageLoss, 5);
            s.Formula(row, startCol + 6, CellAddress(row, startCol + 5) + "/" + record.Job.LengthKm.ToString("0.###############", CultureInfo.InvariantCulture), m.AverageLossPerKm, 5);
            s.Merge(row, startCol, bottomRow, startCol);
            s.Merge(row, startCol + 5, bottomRow, startCol + 5);
            s.Merge(row, startCol + 6, bottomRow, startCol + 6);
        }

        static void AddChannelFiberBottom(SheetBuilder s, int row, int startCol, GeneratedRecord record)
        {
            if (record == null)
            {
                for (int c = 0; c < 7; c++) s.Blank(row, startCol + c, c >= 2 ? 5 : 4);
                return;
            }

            ChannelMeasurement m = record.Channel;
            s.Blank(row, startCol, 4);
            s.Text(row, startCol + 1, "B-A", 4);
            s.Number(row, startCol + 2, m.InputBa, 5);
            s.Number(row, startCol + 3, m.OutputBa, 5);
            s.Formula(row, startCol + 4, CellAddress(row, startCol + 2) + "-" + CellAddress(row, startCol + 3), m.LossBa, 5);
            s.Blank(row, startCol + 5, 5);
            s.Blank(row, startCol + 6, 5);
        }

        static ChannelMeasurement CreateChannelMeasurement(OtdrJob job)
        {
            int averageUnits = Math.Max(1, (int)(job.InsertLoss * 1000.0));
            int maxDifference = Math.Min(14, Math.Max(0, (averageUnits - 1) * 2));
            int differenceUnits = maxDifference >= 2 ? 2 + reportRng.Next(maxDifference / 2) * 2 : 0;
            if (differenceUnits > maxDifference) differenceUnits = maxDifference - maxDifference % 2;
            int half = differenceUnits / 2;
            int lossAbUnits = averageUnits - half;
            int lossBaUnits = averageUnits + half;
            if (reportRng.Next(2) == 0)
            {
                int t = lossAbUnits;
                lossAbUnits = lossBaUnits;
                lossBaUnits = t;
            }
            int inputAbUnits = -5000 + reportRng.Next(-100, 101);
            int inputBaUnits = -5000 + reportRng.Next(-100, 101);
            ChannelMeasurement m = new ChannelMeasurement();
            m.InputAb = inputAbUnits / 1000.0;
            m.InputBa = inputBaUnits / 1000.0;
            m.LossAb = lossAbUnits / 1000.0;
            m.LossBa = lossBaUnits / 1000.0;
            m.OutputAb = (inputAbUnits - lossAbUnits) / 1000.0;
            m.OutputBa = (inputBaUnits - lossBaUnits) / 1000.0;
            m.AverageLoss = averageUnits / 1000.0;
            m.AverageLossPerKm = job.LengthKm > 0 ? m.AverageLoss / job.LengthKm : 0;
            return m;
        }

        static string BuildLossSheet(List<GeneratedRecord> records)
        {
            SheetBuilder s = new SheetBuilder(12);
            s.Widths = new double[] { 7, 8, 12, 12, 7, 8, 12, 12, 7, 8, 12, 12 };
            List<List<GeneratedRecord>> groups = GroupByRow(records);
            int row = 1;
            double usedPageHeight = 0;
            foreach (List<GeneratedRecord> group in groups)
            {
                GeneratedRecord first = group[0];
                int directions = first.Job.LossDirectionCount == 1 ? 1 : 2;
                int fiberRows = Math.Max(1, (group.Count + 2) / 3);
                int dataRows = fiberRows * directions;
                if (StartNewPageForBlock(ref usedPageHeight, 110 + dataRows * 20) && row > 1)
                    s.AddRowPageBreak(row - 1);
                string title = RouteTitle(first.Job, "光纤衰减测试记录");
                s.BeginRow(row, 27);
                s.Text(row, 1, title, 1);
                s.EndRow();
                s.Merge(row, 1, row, 12);
                row++;

                s.BeginRow(row, 21);
                s.Text(row, 1, "OTDR:SIM-OTDR", 2);
                s.Text(row, 3, "折射率:" + first.Job.Ior.ToString("0.0000", CultureInfo.InvariantCulture), 2);
                s.Text(row, 6, "波长:" + first.Job.Wavelength + " nm", 2);
                s.Text(row, 9, "光缆长度:" + first.InputLengthKm.ToString("0.000", CultureInfo.InvariantCulture) + " km", 2);
                s.EndRow();
                s.Merge(row, 1, row, 2);
                s.Merge(row, 3, row, 5);
                s.Merge(row, 6, row, 8);
                s.Merge(row, 9, row, 12);
                row++;

                int header1 = row;
                int header2 = row + 1;
                s.BeginRow(header1, 21);
                for (int g = 0; g < 3; g++)
                {
                    int c = 1 + g * 4;
                    s.Text(header1, c, "光纤序号", 3);
                    s.Blank(header1, c + 1, 3);
                    s.Text(header1, c + 2, "损耗", 3);
                    s.Blank(header1, c + 3, 3);
                    s.Merge(header1, c, header2, c + 1);
                    s.Merge(header1, c + 2, header1, c + 3);
                }
                s.EndRow();
                s.BeginRow(header2, 20);
                for (int g = 0; g < 3; g++)
                {
                    int c = 1 + g * 4;
                    s.Blank(header2, c, 3);
                    s.Blank(header2, c + 1, 3);
                    s.Text(header2, c + 2, "dB", 3);
                    s.Text(header2, c + 3, "dB/km", 3);
                }
                s.EndRow();
                row += 2;

                for (int fiberRow = 0; fiberRow < fiberRows; fiberRow++)
                {
                    int firstDirectionRow = row;
                    for (int direction = 0; direction < directions; direction++)
                    {
                        s.BeginRow(row, 20);
                        for (int g = 0; g < 3; g++)
                        {
                            int c = 1 + g * 4;
                            int index = fiberRow * 3 + g;
                            if (index < group.Count)
                            {
                                OtdrJob j = group[index].Job;
                                double linkLoss;
                                double averageLoss;
                                GetDirectionalLoss(j, direction == 1, out linkLoss, out averageLoss);
                                if (direction == 0) s.Number(row, c, ParseCore(j.FiberStart), 4);
                                else s.Blank(row, c, 4);
                                s.Text(row, c + 1, direction == 0 ? "A-B" : "B-A", 4);
                                s.Number(row, c + 2, linkLoss, 5);
                                s.Number(row, c + 3, averageLoss, 5);
                            }
                            else
                            {
                                s.Blank(row, c, 4);
                                s.Blank(row, c + 1, 4);
                                s.Blank(row, c + 2, 5);
                                s.Blank(row, c + 3, 5);
                            }
                        }
                        s.EndRow();
                        row++;
                    }
                    if (directions == 2)
                    {
                        for (int g = 0; g < 3; g++)
                        {
                            int index = fiberRow * 3 + g;
                            if (index < group.Count)
                                s.Merge(firstDirectionRow, 1 + g * 4, firstDirectionRow + 1, 1 + g * 4);
                        }
                    }
                }

                AddReportFooter(s, row, 12, first.Job);
                row++;
            }
            return s.Build(false);
        }

        static void GetDirectionalLoss(OtdrJob job, bool reverse,
            out double linkLoss, out double averageLoss)
        {
            if (job.LossDirectionCount == 1)
            {
                linkLoss = Math.Round(job.InsertLoss, 3);
                averageLoss = Math.Round(job.LossDbPerKm, 3);
                return;
            }
            int core = Math.Max(1, ParseCore(job.FiberStart));
            double sign = ((core % 2 == 0) == reverse) ? 1.0 : -1.0;
            double linkOffset = (2 + core % 5) * 0.001;
            double averageOffset = (1 + core % 3) * 0.001;
            linkLoss = Math.Round(Math.Max(0, job.InsertLoss + sign * linkOffset), 3);
            averageLoss = Math.Round(Math.Max(0, job.LossDbPerKm + sign * averageOffset), 3);
        }

        static string BuildRelaySheet(List<GeneratedRecord> records)
        {
            int maxEvents = 6;
            foreach (GeneratedRecord record in records)
                maxEvents = Math.Max(maxEvents, Math.Max(0, record.Job.EventCount));
            int cols = maxEvents + 3;
            SheetBuilder s = new SheetBuilder(cols);
            s.Widths = new double[cols];
            s.Widths[0] = 7;
            s.Widths[1] = 8;
            for (int i = 0; i < maxEvents; i++) s.Widths[i + 2] = 10;
            s.Widths[cols - 1] = 13;

            List<List<GeneratedRecord>> groups = GroupByRow(records);
            int row = 1;
            double usedPageHeight = 0;
            foreach (List<GeneratedRecord> group in groups)
            {
                int eventCount = 0;
                foreach (GeneratedRecord record in group)
                    eventCount = Math.Max(eventCount, Math.Max(0, record.Job.EventCount));
                if (eventCount == 0) continue;

                if (StartNewPageForBlock(ref usedPageHeight, 123 + group.Count * 20) && row > 1)
                    s.AddRowPageBreak(row - 1);
                GeneratedRecord first = group[0];
                s.BeginRow(row, 27);
                s.Text(row, 1, RouteTitle(first.Job, "光纤接头损耗测试记录"), 1);
                s.EndRow();
                s.Merge(row, 1, row, cols);
                row++;

                string info = "OTDR:SIM-OTDR    折射率:" +
                    first.Job.Ior.ToString("0.0000", CultureInfo.InvariantCulture) +
                    "    波长:" + first.Job.Wavelength + " nm    光缆长度:" +
                    first.InputLengthKm.ToString("0.000", CultureInfo.InvariantCulture) + " km";
                s.BeginRow(row, 34);
                s.Text(row, 1, info, 2);
                s.EndRow();
                s.Merge(row, 1, row, cols);
                row++;

                int header1 = row;
                int header2 = row + 1;
                s.BeginRow(header1, 21);
                s.Text(header1, 1, "纤序", 3);
                s.Text(header1, 2, "测向", 3);
                s.Text(header1, 3, "接头编号", 3);
                for (int c = 4; c < cols; c++) s.Blank(header1, c, 3);
                s.Text(header1, cols, "备注", 3);
                s.EndRow();
                s.Merge(header1, 1, header2, 1);
                s.Merge(header1, 2, header2, 2);
                s.Merge(header1, 3, header1, cols - 1);
                s.Merge(header1, cols, header2, cols);

                s.BeginRow(header2, 20);
                s.Blank(header2, 1, 3);
                s.Blank(header2, 2, 3);
                for (int i = 0; i < maxEvents; i++)
                    s.Text(header2, i + 3, "接头" + (i + 1) + "#", 3);
                s.Blank(header2, cols, 3);
                s.EndRow();
                row += 2;

                foreach (GeneratedRecord record in group)
                {
                    OtdrJob j = record.Job;
                    s.BeginRow(row, 20);
                    s.Number(row, 1, ParseCore(j.FiberStart), 4);
                    s.Text(row, 2, "A-B", 4);
                    for (int i = 0; i < maxEvents; i++)
                    {
                        if (j.SpliceLosses != null && i < j.SpliceLosses.Length)
                            s.Number(row, i + 3, j.SpliceLosses[i], 5);
                        else
                            s.Blank(row, i + 3, 5);
                    }
                    s.Blank(row, cols, 4);
                    s.EndRow();
                    row++;
                }

                AddReportFooter(s, row, cols, first.Job);
                row++;
            }
            return s.Build(false);
        }

        static string BuildJointLossSheet(List<GeneratedRecord> records)
        {
            const int cols = 12;
            SheetBuilder s = new SheetBuilder(cols);
            s.Widths = new double[] { 7, 9, 9, 9, 7, 9, 9, 9, 7, 9, 9, 9 };
            List<List<GeneratedRecord>> groups = GroupByRow(records);
            int row = 1;
            double usedPageHeight = 0;
            foreach (List<GeneratedRecord> group in groups)
            {
                GeneratedRecord first = group[0];
                int eventCount = 0;
                foreach (GeneratedRecord record in group)
                    eventCount = Math.Max(eventCount, Math.Max(0, record.Job.EventCount));

                if (eventCount == 0) continue;
                int rowsPerGroup = Math.Max(1, (group.Count + 2) / 3);

                for (int eventIndex = 0; eventIndex < eventCount; eventIndex++)
                {
                    double blockHeight = 129 + rowsPerGroup * 20;
                    if (eventIndex == eventCount - 1) blockHeight += 20;
                    if (StartNewPageForBlock(ref usedPageHeight, blockHeight) && row > 1)
                        s.AddRowPageBreak(row - 1);

                    s.BeginRow(row, 27);
                    s.Text(row, 1, RouteTitle(first.Job, "光纤接头损耗测试记录"), 1);
                    s.EndRow();
                    s.Merge(row, 1, row, cols);
                    row++;

                    int temperature = 13 + ((first.RowNumber + eventIndex) % 4);
                    s.BeginRow(row, 21);
                    s.Text(row, 1, "熔纤机：ALK-80", 2);
                    s.Text(row, 3, "OTDR：SIM-OTDR", 2);
                    s.Text(row, 5, "折射率：" + first.Job.Ior.ToString("0.0000", CultureInfo.InvariantCulture), 2);
                    s.Text(row, 7, "波长：" + first.Job.Wavelength + " nm", 2);
                    s.Text(row, 9, "温度：" + temperature + "℃", 2);
                    s.EndRow();
                    s.Merge(row, 1, row, 2);
                    s.Merge(row, 3, row, 4);
                    s.Merge(row, 5, row, 6);
                    s.Merge(row, 7, row, 8);
                    s.Merge(row, 9, row, cols);
                    row++;

                    s.BeginRow(row, 20);
                    s.Text(row, 1, "接头编号：", 3);
                    for (int c = 2; c <= 4; c++) s.Blank(row, c, 3);
                    s.Text(row, 5, (eventIndex + 1) + "号", 3);
                    for (int c = 6; c <= cols; c++) s.Blank(row, c, 3);
                    s.EndRow();
                    s.Merge(row, 1, row, 4);
                    s.Merge(row, 5, row, cols);
                    row++;

                    double eventPosition = first.Job.SplicePositionsKm != null && eventIndex < first.Job.SplicePositionsKm.Length
                        ? first.Job.SplicePositionsKm[eventIndex]
                        : first.InputLengthKm * (eventIndex + 1) / (eventCount + 1.0);
                    s.BeginRow(row, 20);
                    s.Text(row, 1, "接头位置：(距A端)", 3);
                    for (int c = 2; c <= 4; c++) s.Blank(row, c, 3);
                    s.Text(row, 5, eventPosition.ToString("0.000", CultureInfo.InvariantCulture) + " km", 3);
                    for (int c = 6; c <= cols; c++) s.Blank(row, c, 3);
                    s.EndRow();
                    s.Merge(row, 1, row, 4);
                    s.Merge(row, 5, row, cols);
                    row++;

                    int header1 = row;
                    int header2 = row + 1;
                    s.BeginRow(header1, 21);
                    for (int g = 0; g < 3; g++)
                    {
                        int c = 1 + g * 4;
                        s.Text(header1, c, "纤序", 3);
                        s.Text(header1, c + 1, "衰耗(dB)", 3);
                        s.Blank(header1, c + 2, 3);
                        s.Blank(header1, c + 3, 3);
                        s.Merge(header1, c, header2, c);
                        s.Merge(header1, c + 1, header1, c + 3);
                    }
                    s.EndRow();
                    s.BeginRow(header2, 20);
                    for (int g = 0; g < 3; g++)
                    {
                        int c = 1 + g * 4;
                        s.Blank(header2, c, 3);
                        s.Text(header2, c + 1, "正向", 3);
                        s.Text(header2, c + 2, "反向", 3);
                        s.Text(header2, c + 3, "平均", 3);
                    }
                    s.EndRow();
                    row += 2;

                    for (int dataRow = 0; dataRow < rowsPerGroup; dataRow++)
                    {
                        s.BeginRow(row, 20);
                        for (int g = 0; g < 3; g++)
                        {
                            int c = 1 + g * 4;
                            int index = g * rowsPerGroup + dataRow;
                            if (index < group.Count)
                            {
                                OtdrJob job = group[index].Job;
                                int core = ParseCore(job.FiberStart);
                                double average = job.SpliceLosses != null && eventIndex < job.SpliceLosses.Length
                                    ? job.SpliceLosses[eventIndex]
                                    : (job.SpliceMin + job.SpliceMax) / 2.0;
                                average = Math.Round(average, 3);
                                double delta = 0.003 + ((core + eventIndex * 3) % 8) * 0.001;
                                double forward = Math.Round(average + delta, 3);
                                double reverse = Math.Round(Math.Max(0, average - delta), 3);
                                double measuredAverage = Math.Round((forward + reverse) / 2.0, 3);
                                s.Number(row, c, core, 4);
                                s.Number(row, c + 1, forward, 5);
                                s.Number(row, c + 2, reverse, 5);
                                s.Number(row, c + 3, measuredAverage, 5);
                            }
                            else
                            {
                                s.Blank(row, c, 4);
                                s.Blank(row, c + 1, 5);
                                s.Blank(row, c + 2, 5);
                                s.Blank(row, c + 3, 5);
                            }
                        }
                        s.EndRow();
                        row++;
                    }
                }

                AddReportFooter(s, row, cols, first.Job);
                row++;
            }
            return s.Build(false);
        }

        static void AddReportFooter(SheetBuilder s, int row, int cols, OtdrJob job)
        {
            string tester = "测试人：" + (job == null ? "" : (job.Operator ?? "").Trim());
            string date = "日期：" + (job == null ? "" : job.Time.ToString("yyyy-MM-dd"));
            s.BeginRow(row, 21);
            if (job != null && job.IncludeSupervisor)
            {
                int firstEnd = Math.Max(1, cols / 3);
                int secondStart = firstEnd + 1;
                int secondEnd = Math.Max(secondStart, cols * 2 / 3);
                int thirdStart = Math.Min(cols, secondEnd + 1);
                s.Text(row, 1, tester, 6);
                s.Text(row, secondStart, "监理：", 6);
                s.Text(row, thirdStart, date, 6);
                s.EndRow();
                s.Merge(row, 1, row, firstEnd);
                s.Merge(row, secondStart, row, secondEnd);
                s.Merge(row, thirdStart, row, cols);
            }
            else
            {
                int half = Math.Max(1, cols / 2);
                s.Text(row, 1, tester, 6);
                s.Text(row, half + 1, date, 6);
                s.EndRow();
                s.Merge(row, 1, row, half);
                s.Merge(row, half + 1, row, cols);
            }
        }

        static bool HasSpliceEvents(List<GeneratedRecord> records)
        {
            foreach (GeneratedRecord record in records)
            {
                if (record.Job != null && record.Job.EventCount > 0) return true;
            }
            return false;
        }

        static bool StartNewPageForBlock(ref double usedHeight, double blockHeight)
        {
            const double pageHeight = 760.0;
            bool startNewPage = usedHeight > 0.01 && usedHeight + blockHeight > pageHeight;
            if (startNewPage) usedHeight = 0;
            usedHeight += blockHeight;
            while (usedHeight >= pageHeight) usedHeight -= pageHeight;
            if (usedHeight < 0.01) usedHeight = 0;
            return startNewPage;
        }

        static List<List<GeneratedRecord>> GroupByRow(List<GeneratedRecord> records)
        {
            List<List<GeneratedRecord>> groups = new List<List<GeneratedRecord>>();
            Dictionary<int, List<GeneratedRecord>> map = new Dictionary<int, List<GeneratedRecord>>();
            foreach (GeneratedRecord record in records)
            {
                List<GeneratedRecord> group;
                if (!map.TryGetValue(record.RowNumber, out group))
                {
                    group = new List<GeneratedRecord>();
                    map.Add(record.RowNumber, group);
                    groups.Add(group);
                }
                group.Add(record);
            }
            return groups;
        }

        static string RouteTitle(OtdrJob job, string suffix)
        {
            string fileName = String.IsNullOrWhiteSpace(job.Project) ? "未命名" : job.Project.Trim();
            return fileName + suffix;
        }

        static int ParseCore(string value)
        {
            int core;
            return Int32.TryParse(value, out core) ? core : 0;
        }

        static string CellAddress(int row, int col)
        {
            StringBuilder name = new StringBuilder();
            int value = col;
            while (value > 0)
            {
                value--;
                name.Insert(0, (char)('A' + value % 26));
                value /= 26;
            }
            return name.ToString() + row;
        }

        static double ExcelDate(DateTime value)
        {
            return (value - new DateTime(1899, 12, 30)).TotalDays;
        }

        static void WriteEntry(ZipArchive zip, string name, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using (StreamWriter writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
                writer.Write(content);
        }

        static string ContentTypes(int sheetCount)
        {
            StringBuilder b = new StringBuilder(XmlHeader);
            b.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            b.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            b.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            b.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
            b.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            for (int i = 1; i <= sheetCount; i++)
                b.Append("<Override PartName=\"/xl/worksheets/sheet").Append(i).Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            b.Append("</Types>");
            return b.ToString();
        }

        static string RootRelationships()
        {
            return XmlHeader +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>";
        }

        static string WorkbookXml(List<ReportSheet> sheets)
        {
            StringBuilder b = new StringBuilder(XmlHeader);
            b.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            b.Append("<bookViews><workbookView/></bookViews><sheets>");
            for (int i = 0; i < sheets.Count; i++)
                b.Append("<sheet name=\"").Append(Escape(sheets[i].Name)).Append("\" sheetId=\"").Append(i + 1).Append("\" r:id=\"rId").Append(i + 2).Append("\"/>");
            b.Append("</sheets><calcPr calcId=\"191029\"/></workbook>");
            return b.ToString();
        }

        static string WorkbookRelationships(int sheetCount)
        {
            StringBuilder b = new StringBuilder(XmlHeader);
            b.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            b.Append("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
            for (int i = 1; i <= sheetCount; i++)
                b.Append("<Relationship Id=\"rId").Append(i + 1).Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet").Append(i).Append(".xml\"/>");
            b.Append("</Relationships>");
            return b.ToString();
        }

        static string StylesXml()
        {
            return XmlHeader +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<numFmts count=\"2\"><numFmt numFmtId=\"164\" formatCode=\"0.000\"/><numFmt numFmtId=\"165\" formatCode=\"yyyy-mm-dd hh:mm:ss\"/></numFmts>" +
                "<fonts count=\"3\">" +
                "<font><sz val=\"10\"/><name val=\"宋体\"/></font>" +
                "<font><b/><sz val=\"12\"/><name val=\"宋体\"/></font>" +
                "<font><b/><sz val=\"10\"/><name val=\"宋体\"/></font>" +
                "</fonts>" +
                "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                "<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border>" +
                "<border><left style=\"thin\"><color auto=\"1\"/></left><right style=\"thin\"><color auto=\"1\"/></right><top style=\"thin\"><color auto=\"1\"/></top><bottom style=\"thin\"><color auto=\"1\"/></bottom><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"8\">" +
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>" +
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>" +
                "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyAlignment=\"1\" applyBorder=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>" +
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyAlignment=\"1\" applyBorder=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>" +
                "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyAlignment=\"1\" applyBorder=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>" +
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
                "<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyAlignment=\"1\" applyBorder=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>" +
                "</cellXfs>" +
                "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>" +
                "</styleSheet>";
        }

        static string Escape(string value)
        {
            if (String.IsNullOrEmpty(value)) return "";
            return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;").Replace("'", "&apos;");
        }

        class ReportSheet
        {
            public string Name;
            public string Xml;
            public ReportSheet(string name, string xml) { Name = name; Xml = xml; }
        }

        class SheetBuilder
        {
            readonly int maxCols;
            readonly StringBuilder rows = new StringBuilder();
            readonly List<string> merges = new List<string>();
            readonly List<int> rowBreaks = new List<int>();
            int maxRow;
            public double[] Widths;

            public SheetBuilder(int columns) { maxCols = columns; }

            public void BeginRow(int row, double height)
            {
                maxRow = Math.Max(maxRow, row);
                rows.Append("<row r=\"").Append(row).Append("\" ht=\"").Append(height.ToString("0.##", CultureInfo.InvariantCulture)).Append("\" customHeight=\"1\">");
            }

            public void EndRow() { rows.Append("</row>"); }

            public void Text(int row, int col, string value, int style)
            {
                rows.Append("<c r=\"").Append(CellRef(row, col)).Append("\" s=\"").Append(style).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">")
                    .Append(Escape(value)).Append("</t></is></c>");
            }

            public void Number(int row, int col, double value, int style)
            {
                rows.Append("<c r=\"").Append(CellRef(row, col)).Append("\" s=\"").Append(style).Append("\"><v>")
                    .Append(value.ToString("0.###############", CultureInfo.InvariantCulture)).Append("</v></c>");
            }

            public void Formula(int row, int col, string formula, double cachedValue, int style)
            {
                rows.Append("<c r=\"").Append(CellRef(row, col)).Append("\" s=\"").Append(style).Append("\"><f>")
                    .Append(Escape(formula)).Append("</f><v>")
                    .Append(cachedValue.ToString("0.###############", CultureInfo.InvariantCulture)).Append("</v></c>");
            }

            public void Blank(int row, int col, int style)
            {
                rows.Append("<c r=\"").Append(CellRef(row, col)).Append("\" s=\"").Append(style).Append("\"/>");
            }

            public void Merge(int row1, int col1, int row2, int col2)
            {
                merges.Add(CellRef(row1, col1) + ":" + CellRef(row2, col2));
            }

            public void AddRowPageBreak(int afterRow)
            {
                if (afterRow > 0 && !rowBreaks.Contains(afterRow)) rowBreaks.Add(afterRow);
            }

            public string Build(bool freezeTopTwoRows)
            {
                StringBuilder b = new StringBuilder(XmlHeader);
                b.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
                b.Append("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>");
                b.Append("<dimension ref=\"A1:").Append(CellRef(Math.Max(1, maxRow), maxCols)).Append("\"/>");
                b.Append("<sheetViews><sheetView workbookViewId=\"0\" showGridLines=\"0\">");
                if (freezeTopTwoRows) b.Append("<pane ySplit=\"2\" topLeftCell=\"A3\" activePane=\"bottomLeft\" state=\"frozen\"/>");
                b.Append("</sheetView></sheetViews><sheetFormatPr defaultRowHeight=\"18\"/>");
                if (Widths != null)
                {
                    b.Append("<cols>");
                    for (int i = 0; i < Widths.Length; i++)
                        b.Append("<col min=\"").Append(i + 1).Append("\" max=\"").Append(i + 1).Append("\" width=\"")
                            .Append(Widths[i].ToString("0.##", CultureInfo.InvariantCulture)).Append("\" customWidth=\"1\"/>");
                    b.Append("</cols>");
                }
                b.Append("<sheetData>").Append(rows).Append("</sheetData>");
                if (merges.Count > 0)
                {
                    b.Append("<mergeCells count=\"").Append(merges.Count).Append("\">");
                    foreach (string merge in merges) b.Append("<mergeCell ref=\"").Append(merge).Append("\"/>");
                    b.Append("</mergeCells>");
                }
                b.Append("<printOptions horizontalCentered=\"1\"/>");
                b.Append("<pageMargins left=\"0.25\" right=\"0.25\" top=\"0.4\" bottom=\"0.4\" header=\"0.2\" footer=\"0.2\"/>");
                b.Append("<pageSetup paperSize=\"9\" orientation=\"portrait\" fitToWidth=\"1\" fitToHeight=\"0\"/>");
                if (rowBreaks.Count > 0)
                {
                    b.Append("<rowBreaks count=\"").Append(rowBreaks.Count).Append("\" manualBreakCount=\"").Append(rowBreaks.Count).Append("\">");
                    foreach (int breakRow in rowBreaks)
                        b.Append("<brk id=\"").Append(breakRow).Append("\" min=\"0\" max=\"16383\" man=\"1\"/>");
                    b.Append("</rowBreaks>");
                }
                b.Append("</worksheet>");
                return b.ToString();
            }

            static string CellRef(int row, int col)
            {
                StringBuilder name = new StringBuilder();
                int value = col;
                while (value > 0)
                {
                    value--;
                    name.Insert(0, (char)('A' + value % 26));
                    value /= 26;
                }
                return name.ToString() + row;
            }
        }
    }

}
