using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;

using KeePass.Plugins;
using KeePassLib;
using KeePassLib.Security;

namespace xlsToKdbx
{
    public sealed class xlsToKdbxExt : Plugin
    {
        private const string Ignore = "(ignore)";
        private static readonly string[] Fields = new string[]
        {
            Ignore,
            PwDefs.TitleField, PwDefs.UserNameField, PwDefs.PasswordField,
            PwDefs.UrlField, PwDefs.NotesField,
        };

        private IPluginHost m_host;
        private ToolStripMenuItem m_menu;

        public override bool Initialize(IPluginHost host)
        {
            if (host == null) return false;
            m_host = host;
            m_menu = new ToolStripMenuItem("Import from Excel...");
            m_menu.Click += delegate { Run(); };
            return true;
        }

        public override ToolStripMenuItem GetMenuItem(PluginMenuType t)
        {
            return t == PluginMenuType.Main ? m_menu : null;
        }

        public override void Terminate()
        {
            if (m_menu != null)
            {
                m_menu.Dispose();
                m_menu = null;
            }
        }

        private void Run()
        {
            PwDatabase db = (m_host != null) ? m_host.Database : null;
            if (db == null || !db.IsOpen)
            {
                MessageBox.Show("Open a KeePass database first.");
                return;
            }

            string path;
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Excel files (*.xlsx;*.xlsm)|*.xlsx;*.xlsm";
                ofd.Title = "Select Excel file to import";
                if (ofd.ShowDialog() != DialogResult.OK) return;
                path = ofd.FileName;
            }

            try
            {
                using (Xlsx wb = new Xlsx(path))
                using (ImportForm dlg = new ImportForm(wb))
                {
                    if (dlg.ShowDialog() != DialogResult.OK) return;

                    int added = 0;
                    foreach (Dictionary<string, string> row in dlg.SelectedRows)
                    {
                        PwEntry pe = new PwEntry(true, true);
                        foreach (KeyValuePair<string, string> kv in row)
                        {
                            pe.Strings.Set(kv.Key, new ProtectedString(ProtectFor(db, kv.Key), kv.Value));
                        }
                        db.RootGroup.AddEntry(pe, true);
                        added++;
                    }
                    m_host.MainWindow.UpdateUI(false, null, true, null, true, null, true);
                    MessageBox.Show("Imported " + added + " entr" + (added == 1 ? "y" : "ies") + ".");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Import failed: " + ex.Message);
            }
        }

        private static bool ProtectFor(PwDatabase db, string field)
        {
            var mp = db.MemoryProtection;
            if (field == PwDefs.TitleField) return mp.ProtectTitle;
            if (field == PwDefs.UserNameField) return mp.ProtectUserName;
            if (field == PwDefs.PasswordField) return mp.ProtectPassword;
            if (field == PwDefs.UrlField) return mp.ProtectUrl;
            if (field == PwDefs.NotesField) return mp.ProtectNotes;
            return false;
        }

        private sealed class Xlsx : IDisposable
        {
            private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

            private readonly Package _pkg;
            private readonly List<string> _shared = new List<string>();
            private readonly List<string> _sheetNames = new List<string>();
            private readonly Dictionary<string, Uri> _sheetUriByName = new Dictionary<string, Uri>();

            public List<string> SheetNames { get { return _sheetNames; } }

            public Xlsx(string path)
            {
                _pkg = Package.Open(path, FileMode.Open, FileAccess.Read);
                LoadSharedStrings();
                LoadWorkbook();
            }

            private void LoadSharedStrings()
            {
                Uri uri = new Uri("/xl/sharedStrings.xml", UriKind.Relative);
                if (!_pkg.PartExists(uri)) return;
                using (Stream s = _pkg.GetPart(uri).GetStream())
                {
                    XDocument doc = XDocument.Load(s);
                    if (doc.Root == null) return;
                    foreach (XElement si in doc.Root.Elements(S + "si"))
                    {
                        StringBuilder sb = new StringBuilder();
                        foreach (XElement t in si.Descendants(S + "t")) sb.Append(t.Value);
                        _shared.Add(sb.ToString());
                    }
                }
            }

            private void LoadWorkbook()
            {
                Uri wbUri = new Uri("/xl/workbook.xml", UriKind.Relative);
                if (!_pkg.PartExists(wbUri)) return;
                PackagePart wb = _pkg.GetPart(wbUri);

                Dictionary<string, Uri> targetByRelId = new Dictionary<string, Uri>();
                foreach (PackageRelationship rel in wb.GetRelationships())
                {
                    if (rel.RelationshipType.EndsWith("/worksheet"))
                    {
                        Uri target = PackUriHelper.ResolvePartUri(wb.Uri, rel.TargetUri);
                        targetByRelId[rel.Id] = target;
                    }
                }

                using (Stream s = wb.GetStream())
                {
                    XDocument doc = XDocument.Load(s);
                    if (doc.Root == null) return;
                    XElement sheets = doc.Root.Element(S + "sheets");
                    if (sheets == null) return;
                    foreach (XElement sheet in sheets.Elements(S + "sheet"))
                    {
                        string name = (string)sheet.Attribute("name");
                        string rid = (string)sheet.Attribute(R + "id");
                        Uri uri;
                        if (name != null && rid != null && targetByRelId.TryGetValue(rid, out uri))
                        {
                            _sheetNames.Add(name);
                            _sheetUriByName[name] = uri;
                        }
                    }
                }
            }

            public string[][] ReadSheet(string name)
            {
                Uri uri;
                if (!_sheetUriByName.TryGetValue(name, out uri)) return new string[0][];
                PackagePart part = _pkg.GetPart(uri);

                List<Dictionary<int, string>> rowData = new List<Dictionary<int, string>>();
                int maxCol = 0;

                using (Stream s = part.GetStream())
                {
                    XDocument doc = XDocument.Load(s);
                    if (doc.Root == null) return new string[0][];
                    XElement sheetData = doc.Root.Element(S + "sheetData");
                    if (sheetData == null) return new string[0][];

                    foreach (XElement row in sheetData.Elements(S + "row"))
                    {
                        Dictionary<int, string> r = new Dictionary<int, string>();
                        foreach (XElement c in row.Elements(S + "c"))
                        {
                            int col = ColFromRef((string)c.Attribute("r"));
                            string t = (string)c.Attribute("t");
                            string value = ReadCellValue(c, t);
                            r[col] = value;
                            if (col > maxCol) maxCol = col;
                        }
                        rowData.Add(r);
                    }
                }

                string[][] result = new string[rowData.Count][];
                for (int i = 0; i < rowData.Count; i++)
                {
                    string[] arr = new string[maxCol];
                    for (int c = 1; c <= maxCol; c++)
                    {
                        string val;
                        arr[c - 1] = rowData[i].TryGetValue(c, out val) ? val : "";
                    }
                    result[i] = arr;
                }
                return result;
            }

            private string ReadCellValue(XElement c, string t)
            {
                if (t == "s")
                {
                    XElement v = c.Element(S + "v");
                    int idx;
                    if (v != null && int.TryParse(v.Value, out idx) && idx >= 0 && idx < _shared.Count)
                        return _shared[idx];
                    return "";
                }
                if (t == "inlineStr")
                {
                    XElement isEl = c.Element(S + "is");
                    if (isEl == null) return "";
                    StringBuilder sb = new StringBuilder();
                    foreach (XElement tEl in isEl.Descendants(S + "t")) sb.Append(tEl.Value);
                    return sb.ToString();
                }
                if (t == "str")
                {
                    XElement v = c.Element(S + "v");
                    return v != null ? v.Value : "";
                }
                if (t == "b")
                {
                    XElement v = c.Element(S + "v");
                    return (v != null && v.Value == "1") ? "TRUE" : "FALSE";
                }
                XElement vn = c.Element(S + "v");
                return vn != null ? vn.Value : "";
            }

            private static int ColFromRef(string cellRef)
            {
                if (string.IsNullOrEmpty(cellRef)) return 1;
                int col = 0;
                for (int i = 0; i < cellRef.Length; i++)
                {
                    char ch = cellRef[i];
                    if (ch >= 'A' && ch <= 'Z') col = col * 26 + (ch - 'A' + 1);
                    else if (ch >= 'a' && ch <= 'z') col = col * 26 + (ch - 'a' + 1);
                    else break;
                }
                return col == 0 ? 1 : col;
            }

            public void Dispose()
            {
                _pkg.Close();
            }
        }

        private sealed class ImportForm : Form
        {
            private readonly Xlsx _wb;
            private readonly ComboBox _sheets;
            private readonly CheckBox _header;
            private readonly DataGridView _grid;
            private readonly FlowLayoutPanel _maps;
            private readonly List<Dictionary<string, string>> _selected = new List<Dictionary<string, string>>();

            public List<Dictionary<string, string>> SelectedRows { get { return _selected; } }

            public ImportForm(Xlsx wb)
            {
                _wb = wb;
                Text = "Import from Excel";
                Width = 1000; Height = 650;
                StartPosition = FormStartPosition.CenterParent;

                _sheets = new ComboBox();
                _sheets.Dock = DockStyle.Fill;
                _sheets.DropDownStyle = ComboBoxStyle.DropDownList;

                _header = new CheckBox();
                _header.Text = "First row is header";
                _header.Dock = DockStyle.Fill;
                _header.Checked = true;

                _grid = new DataGridView();
                _grid.Dock = DockStyle.Fill;
                _grid.AllowUserToAddRows = false;
                _grid.AllowUserToDeleteRows = false;

                _maps = new FlowLayoutPanel();
                _maps.Dock = DockStyle.Fill;
                _maps.AutoScroll = true;
                _maps.WrapContents = false;

                Button ok = new Button();
                ok.Text = "Import";
                ok.DialogResult = DialogResult.OK;
                ok.AutoSize = true;
                ok.Click += delegate { Collect(); };

                Button cancel = new Button();
                cancel.Text = "Cancel";
                cancel.DialogResult = DialogResult.Cancel;
                cancel.AutoSize = true;

                AcceptButton = ok;
                CancelButton = cancel;

                FlowLayoutPanel btns = new FlowLayoutPanel();
                btns.Dock = DockStyle.Fill;
                btns.FlowDirection = FlowDirection.RightToLeft;
                btns.Controls.Add(ok);
                btns.Controls.Add(cancel);

                TableLayoutPanel root = new TableLayoutPanel();
                root.Dock = DockStyle.Fill;
                root.ColumnCount = 1;
                root.RowCount = 5;
                root.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
                root.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
                root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
                root.RowStyles.Add(new RowStyle(SizeType.Absolute, 90));
                root.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
                root.Controls.Add(_sheets, 0, 0);
                root.Controls.Add(_header, 0, 1);
                root.Controls.Add(_grid, 0, 2);
                root.Controls.Add(_maps, 0, 3);
                root.Controls.Add(btns, 0, 4);
                Controls.Add(root);

                foreach (string n in _wb.SheetNames) _sheets.Items.Add(n);
                _sheets.SelectedIndexChanged += delegate { LoadSheet(); };
                _header.CheckedChanged += delegate { LoadSheet(); };
                ok.Click += delegate { Collect(); };

                if (_sheets.Items.Count > 0) _sheets.SelectedIndex = 0;
            }

            private void LoadSheet()
            {
                _grid.Columns.Clear();
                _grid.Rows.Clear();
                _maps.Controls.Clear();
                string name = _sheets.SelectedItem as string;
                if (name == null) return;

                string[][] data = _wb.ReadSheet(name);
                if (data.Length == 0) return;

                int cols = data[0].Length;
                bool hasHeader = _header.Checked;

                DataGridViewCheckBoxColumn check = new DataGridViewCheckBoxColumn();
                check.HeaderText = "Import";
                check.Width = 60;
                _grid.Columns.Add(check);

                for (int c = 0; c < cols; c++)
                {
                    string h = hasHeader ? data[0][c] : "";
                    if (string.IsNullOrEmpty(h) || h.Trim().Length == 0) h = "Column " + (c + 1);
                    DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn();
                    col.HeaderText = h;
                    col.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
                    _grid.Columns.Add(col);
                }

                int start = hasHeader ? 1 : 0;
                for (int r = start; r < data.Length; r++)
                {
                    object[] cells = new object[cols + 1];
                    cells[0] = true;
                    for (int c = 0; c < cols; c++) cells[c + 1] = c < data[r].Length ? data[r][c] : "";
                    _grid.Rows.Add(cells);
                }

                for (int c = 1; c <= cols; c++)
                {
                    string header = _grid.Columns[c].HeaderText;
                    Label lbl = new Label();
                    lbl.Text = header;
                    lbl.AutoSize = true;

                    ComboBox cb = new ComboBox();
                    cb.DropDownStyle = ComboBoxStyle.DropDownList;
                    cb.Width = 140;
                    cb.Tag = c;
                    cb.Items.AddRange(Fields);
                    cb.SelectedIndex = GuessField(header);

                    FlowLayoutPanel p = new FlowLayoutPanel();
                    p.FlowDirection = FlowDirection.TopDown;
                    p.AutoSize = true;
                    p.Margin = new Padding(4);
                    p.Controls.Add(lbl);
                    p.Controls.Add(cb);
                    _maps.Controls.Add(p);
                }
            }

            private static int GuessField(string h)
            {
                h = (h == null ? "" : h.ToLowerInvariant());
                if (h.Contains("title") || h.Contains("name") || h.Contains("site")) return 1;
                if (h.Contains("user") || h.Contains("login") || h.Contains("email")) return 2;
                if (h.Contains("pass")) return 3;
                if (h.Contains("url") || h.Contains("link") || h.Contains("http")) return 4;
                if (h.Contains("note") || h.Contains("comment") || h.Contains("desc")) return 5;
                return 0;
            }

            private void Collect()
            {
                Dictionary<int, string> mapping = new Dictionary<int, string>();
                foreach (Control p in _maps.Controls)
                {
                    ComboBox cb = (ComboBox)p.Controls[1];
                    string field = (string)cb.SelectedItem;
                    if (field != Ignore) mapping[(int)cb.Tag] = field;
                }
                if (mapping.Count == 0)
                {
                    MessageBox.Show("Map at least one column to a KeePass field.");
                    DialogResult = DialogResult.None;
                    return;
                }

                _selected.Clear();
                foreach (DataGridViewRow gr in _grid.Rows)
                {
                    if (!Convert.ToBoolean(gr.Cells[0].Value)) continue;
                    Dictionary<string, string> entry = new Dictionary<string, string>();
                    foreach (KeyValuePair<int, string> m in mapping)
                    {
                        object v = gr.Cells[m.Key].Value;
                        entry[m.Value] = v == null ? "" : v.ToString();
                    }
                    _selected.Add(entry);
                }

                if (_selected.Count == 0)
                {
                    MessageBox.Show("Tick at least one row to import.");
                    DialogResult = DialogResult.None;
                }
            }
        }
    }
}
