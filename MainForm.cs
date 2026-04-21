using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;

namespace ExcelXmlReader
{
    public partial class MainForm : Form
    {
        // ── Controls ─────────────────────────────────────────────────────────
        private MenuStrip       menuStrip       = null!;
        private ToolStrip       toolStrip       = null!;
        private StatusStrip     statusStrip     = null!;
        private ToolStripStatusLabel statusLabel = null!;

        private SplitContainer  splitMain       = null!;
        private ListBox         lstParts        = null!;
        private Panel           panelRight      = null!;
        private Label           lblPartHeader   = null!;
        private TabControl      tabContent      = null!;
        private TabPage         tabFormatted    = null!;
        private TabPage         tabRaw          = null!;
        private RichTextBox     rtbFormatted    = null!;
        private RichTextBox     rtbRaw          = null!;
        private Panel           panelTop        = null!;
        private Label           lblFile         = null!;


        // ── State ─────────────────────────────────────────────────────────────
        private string?                         _currentFile;
        private List<CustomXmlPart>             _parts = new();

        // ─────────────────────────────────────────────────────────────────────
        public MainForm(string? startupFile)
        {
            InitializeComponent();
            if (startupFile != null)
                LoadFile(startupFile);
        }

        // ── Build UI ──────────────────────────────────────────────────────────
        private void InitializeComponent()
        {
            this.Text            = "Excel Custom XML Reader";
            this.Size            = new Size(1100, 720);
            this.MinimumSize     = new Size(700, 500);
            this.StartPosition   = FormStartPosition.CenterScreen;
            this.Font            = new Font("Segoe UI", 9f);
            this.BackColor       = Color.FromArgb(245, 246, 247);

            // ── Menu ─────────────────────────────────────────────────────────
            menuStrip = new MenuStrip { BackColor = Color.FromArgb(37, 37, 38), ForeColor = Color.White, Renderer = new DarkMenuRenderer() };

            var fileMenu = new ToolStripMenuItem("File") { ForeColor = Color.White };
            var miOpen   = new ToolStripMenuItem("Open Excel File…", null, (_, _) => BrowseFile()) { ShortcutKeys = Keys.Control | Keys.O };
            var miClose  = new ToolStripMenuItem("Close", null, (_, _) => CloseFile());
            var miSep    = new ToolStripSeparator();
            var miExit   = new ToolStripMenuItem("Exit", null, (_, _) => Application.Exit()) { ShortcutKeys = Keys.Alt | Keys.F4 };
            fileMenu.DropDownItems.AddRange(new ToolStripItem[] { miOpen, miClose, miSep, miExit });

            var helpMenu = new ToolStripMenuItem("Help") { ForeColor = Color.White };
            var miAbout  = new ToolStripMenuItem("About", null, ShowAbout);
            helpMenu.DropDownItems.Add(miAbout);

            menuStrip.Items.AddRange(new ToolStripItem[] { fileMenu, helpMenu });
            this.MainMenuStrip = menuStrip;

            // ── Toolbar ───────────────────────────────────────────────────────
            toolStrip = new ToolStrip { BackColor = Color.FromArgb(50, 50, 50), GripStyle = ToolStripGripStyle.Hidden, Padding = new Padding(4, 2, 4, 2) };

            var tsBrowse = MakeToolButton("📂  Open File", BrowseFile_Click);
            ToolStripButton btnCopyXml   = MakeToolButton_Return("📋  Copy XML", CopyXml_Click);
            ToolStripButton btnSaveXml = MakeToolButton_Return("💾  Save XML", SaveXml_Click);


            //btnCopyXml.Enabled = false;
            //btnSaveXml.Enabled = false;

            toolStrip.Items.Add(tsBrowse);
            toolStrip.Items.Add(new ToolStripSeparator());
            toolStrip.Items.Add(btnCopyXml);
            toolStrip.Items.Add(btnSaveXml);

            // ── Status bar ────────────────────────────────────────────────────
            statusStrip = new StatusStrip { BackColor = Color.FromArgb(0, 122, 204), SizingGrip = false };
            statusLabel = new ToolStripStatusLabel("Ready — open an Excel workbook to inspect its custom XML parts.")
            {
                ForeColor   = Color.White,
                TextAlign   = ContentAlignment.MiddleLeft,
                Spring      = true,
                Font        = new Font("Segoe UI", 8.5f)
            };
            statusStrip.Items.Add(statusLabel);

            // ── Top panel (file label) ────────────────────────────────────────
            panelTop = new Panel { Dock = DockStyle.Top, Height = 40, BackColor = Color.FromArgb(30, 30, 30), Padding = new Padding(8, 0, 8, 0) };
            lblFile  = new Label  { AutoSize = false, Dock = DockStyle.Fill, ForeColor = Color.Silver, TextAlign = ContentAlignment.MiddleLeft, Text = "No file loaded", Font = new Font("Segoe UI", 9f) };
            Button btnBrowse = new Button
            {
                Text      = "Browse…",
                Width     = 80,
                Dock      = DockStyle.Right,
                BackColor = Color.FromArgb(0, 122, 204),
                ForeColor = Color.White,
            };
            //btnBrowse.FlatAppearance.BorderSize = 0;
            btnBrowse.Click += (_, _) => BrowseFile();
            panelTop.Controls.Add(lblFile);
            panelTop.Controls.Add(btnBrowse);

            // ── Split: left list / right content ─────────────────────────────
            splitMain = new SplitContainer
            {
                Dock             = DockStyle.Fill,
                BackColor        = Color.FromArgb(230, 230, 230)
            };

            // Left: parts list
            var lblParts = new Label { Text = "  Custom XML Parts", Dock = DockStyle.Top, Height = 28, BackColor = Color.FromArgb(37, 37, 38), ForeColor = Color.White, Font = new Font("Segoe UI", 9f, FontStyle.Bold), TextAlign = ContentAlignment.MiddleLeft };
            lstParts = new ListBox
            {
                Dock          = DockStyle.Fill,
                BorderStyle   = BorderStyle.None,
                BackColor     = Color.FromArgb(245, 246, 247),
                Font          = new Font("Consolas", 9f),
                DrawMode      = DrawMode.OwnerDrawFixed,
                ItemHeight    = 22,
                SelectionMode = SelectionMode.One,
            };
            lstParts.DrawItem       += LstParts_DrawItem;
            lstParts.SelectedIndexChanged += LstParts_SelectedIndexChanged;
            splitMain.Panel1.Controls.Add(lstParts);
            splitMain.Panel1.Controls.Add(lblParts);

            // Right: header + tabs
            panelRight   = new Panel { Dock = DockStyle.Fill };
            lblPartHeader = new Label { Dock = DockStyle.Top, Height = 28, BackColor = Color.FromArgb(0, 122, 204), ForeColor = Color.White, Font = new Font("Segoe UI", 9f, FontStyle.Bold), TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(8, 0, 0, 0), Text = "Select a part from the list" };

            tabContent   = new TabControl { Dock = DockStyle.Fill };
            tabFormatted = new TabPage("Formatted XML")  { BackColor = Color.FromArgb(252, 252, 252) };
            tabRaw       = new TabPage("Raw / Compact")  { BackColor = Color.FromArgb(252, 252, 252) };

            rtbFormatted = MakeRtb();
            rtbRaw       = MakeRtb();

            tabFormatted.Controls.Add(rtbFormatted);
            tabRaw.Controls.Add(rtbRaw);
            tabContent.TabPages.Add(tabFormatted);
            tabContent.TabPages.Add(tabRaw);

            panelRight.Controls.Add(tabContent);
            panelRight.Controls.Add(lblPartHeader);
            splitMain.Panel2.Controls.Add(panelRight);

            // ── Assemble ─────────────────────────────────────────────────────
            this.Controls.Add(splitMain);
            this.Controls.Add(panelTop);
            this.Controls.Add(toolStrip);
            this.Controls.Add(menuStrip);
            this.Controls.Add(statusStrip);
        }

        // ── Helper builders ───────────────────────────────────────────────────
        private static RichTextBox MakeRtb() => new RichTextBox
        {
            Dock        = DockStyle.Fill,
            ReadOnly    = true,
            BackColor   = Color.FromArgb(30, 30, 30),
            ForeColor   = Color.FromArgb(220, 220, 170),
            Font        = new Font("Consolas", 10f),
            BorderStyle = BorderStyle.None,
            WordWrap    = false,
            ScrollBars  = RichTextBoxScrollBars.Both
        };

        private static ToolStripButton MakeToolButton(string text, EventHandler handler)
        {
            var b = new ToolStripButton(text) { ForeColor = Color.White, Margin = new Padding(2) };
            b.Click += handler;
            return b;
        }
        private static ToolStripButton MakeToolButton_Return(string text, EventHandler handler)
        {
            var b = new ToolStripButton(text) { ForeColor = Color.White, Margin = new Padding(2) };
            b.Click += handler;
            return b;
        }

        // ── Event handlers ────────────────────────────────────────────────────
        private void BrowseFile_Click(object? s, EventArgs e) => BrowseFile();
        private void CopyXml_Click(object? s, EventArgs e)    => CopyXml();
        private void SaveXml_Click(object? s, EventArgs e)    => SaveXml();

        private void BrowseFile()
        {
            using var dlg = new OpenFileDialog
            {
                Title  = "Open Excel Workbook",
                Filter = "Excel Files (*.xlsx;*.xlsm;*.xlsb;*.xltx;*.xltm)|*.xlsx;*.xlsm;*.xlsb;*.xltx;*.xltm|All Files (*.*)|*.*",
                CheckFileExists = true
            };
            if (dlg.ShowDialog(this) == DialogResult.OK)
                LoadFile(dlg.FileName);
        }

        private void CloseFile()
        {
            _currentFile = null;
            _parts.Clear();
            lstParts.Items.Clear();
            rtbFormatted.Clear();
            rtbRaw.Clear();
            lblFile.Text        = "No file loaded";
            lblPartHeader.Text  = "Select a part from the list";
            //btnCopyXml.Enabled  = false;
            //btnSaveXml.Enabled  = false;
            SetStatus("File closed.");
        }

        private void LstParts_SelectedIndexChanged(object? s, EventArgs e)
        {
            int i = lstParts.SelectedIndex;
            if (i < 0 || i >= _parts.Count) return;
            ShowPart(_parts[i]);
        }

        private void ShowAbout(object? s, EventArgs e)
        {
            MessageBox.Show(
                "Excel Custom XML Reader\n\nReads the customXml parts embedded inside\nExcel Open XML workbooks (.xlsx / .xlsm).\n\nBuilt with .NET 8 WinForms.",
                "About", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // ── Core logic ────────────────────────────────────────────────────────
        private void LoadFile(string path)
        {
            if (!File.Exists(path))
            {
                MessageBox.Show($"File not found:\n{path}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                _parts = ExcelCustomXmlExtractor.Extract(path);
                _currentFile = path;

                lstParts.Items.Clear();
                rtbFormatted.Clear();
                rtbRaw.Clear();
                lblPartHeader.Text = "Select a part from the list";

                if (_parts.Count == 0)
                {
                    lstParts.Items.Add("(no customXml parts found)");
                    SetStatus($"Loaded: {Path.GetFileName(path)} — no custom XML parts found.");
                }
                else
                {
                    foreach (var p in _parts)
                        lstParts.Items.Add(p.DisplayName);

                    lstParts.SelectedIndex = 0;
                    SetStatus($"Loaded: {Path.GetFileName(path)} — {_parts.Count} custom XML part(s) found.");
                }

                lblFile.Text       = path;
                //btnCopyXml.Enabled = _parts.Count > 0;
                //btnSaveXml.Enabled = _parts.Count > 0;
                this.Text          = $"Excel Custom XML Reader — {Path.GetFileName(path)}";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to read file:\n\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                SetStatus("Error loading file.");
            }
        }

        private void ShowPart(CustomXmlPart part)
        {
            lblPartHeader.Text = $"  {part.DisplayName}   [{part.ZipEntry}]";

            // Raw
            rtbRaw.Text = part.RawXml;

            // Formatted with simple colour coding
            RenderColorXml(part.FormattedXml);

            SetStatus($"Showing: {part.DisplayName} ({part.RawXml.Length:N0} bytes)");
        }

        private void RenderColorXml(string xml)
        {
            rtbFormatted.Clear();
            rtbFormatted.SuspendLayout();

            // Simple token-level colouring
            var tokens = XmlColorizer.Tokenize(xml);
            foreach (var (text, color) in tokens)
            {
                rtbFormatted.SelectionStart  = rtbFormatted.TextLength;
                rtbFormatted.SelectionLength = 0;
                rtbFormatted.SelectionColor  = color;
                rtbFormatted.AppendText(text);
            }

            rtbFormatted.SelectionStart = 0;
            rtbFormatted.ResumeLayout();
        }

        private void CopyXml()
        {
            int i = lstParts.SelectedIndex;
            if (i < 0 || i >= _parts.Count) return;
            Clipboard.SetText(_parts[i].FormattedXml);
            SetStatus("XML copied to clipboard.");
        }

        private void SaveXml()
        {
            int i = lstParts.SelectedIndex;
            if (i < 0 || i >= _parts.Count) return;
            var part = _parts[i];

            using var dlg = new SaveFileDialog
            {
                Title            = "Save XML Part",
                Filter           = "XML Files (*.xml)|*.xml|All Files (*.*)|*.*",
                FileName         = part.SuggestedFileName,
                DefaultExt       = "xml"
            };
            if (dlg.ShowDialog(this) == DialogResult.OK)
            {
                File.WriteAllText(dlg.FileName, part.FormattedXml, Encoding.UTF8);
                SetStatus($"Saved: {dlg.FileName}");
            }
        }

        private void SetStatus(string msg) => statusLabel.Text = msg;

        // ── Custom list-box painting ──────────────────────────────────────────
        private void LstParts_DrawItem(object? sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            bool selected = (e.State & DrawItemState.Selected) != 0;
            e.Graphics.FillRectangle(new SolidBrush(selected ? Color.FromArgb(0, 122, 204) : Color.FromArgb(245, 246, 247)), e.Bounds);
            string text = lstParts.Items[e.Index]?.ToString() ?? "";
            e.Graphics.DrawString(text, e.Font ?? this.Font, new SolidBrush(selected ? Color.White : Color.FromArgb(30, 30, 30)), e.Bounds.X + 6, e.Bounds.Y + 3);
        }
    }

    // ── Dark menu renderer ────────────────────────────────────────────────────
    internal class DarkMenuRenderer : ToolStripProfessionalRenderer
    {
        protected override void OnRenderMenuItemBackground(ToolStripItemRenderEventArgs e)
        {
            var color = e.Item.Selected ? Color.FromArgb(0, 122, 204) : Color.FromArgb(37, 37, 38);
            e.Graphics.FillRectangle(new SolidBrush(color), e.Item.ContentRectangle);
        }
    }
}
