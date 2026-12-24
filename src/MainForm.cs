using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Excel a PDF")]
[assembly: AssemblyVersion("1.0.0.0")]

namespace ExcelAPdf
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            MainForm form = new MainForm();
            form.AddFiles(args);   // permite soltar archivos sobre el .exe
            Application.Run(form);
        }
    }

    public sealed class MainForm : Form
    {
        readonly ListView list = new ListView();
        readonly Button addButton = MakeButton("Añadir archivos…");
        readonly Button removeButton = MakeButton("Quitar");
        readonly Button clearButton = MakeButton("Vaciar lista");
        readonly RadioButton sameFolder = new RadioButton();
        readonly RadioButton otherFolder = new RadioButton();
        readonly TextBox folderBox = new TextBox();
        readonly Button browseButton = MakeButton("Examinar…");
        readonly CheckBox fitWidth = new CheckBox();
        readonly CheckBox highRes = new CheckBox();
        readonly ProgressBar progress = new ProgressBar();
        readonly Label status = new Label();
        readonly Button convertButton = MakeButton("Convertir a PDF");

        bool running;
        bool closeWhenDone;
        volatile bool cancelRequested;

        sealed class Job
        {
            public ListViewItem Item;
            public string Source;
            public string Folder;
        }

        public MainForm()
        {
            SuspendLayout();
            Text = "Excel a PDF";
            using (Stream icon = Assembly.GetExecutingAssembly().GetManifestResourceStream("app.ico"))
                Icon = new Icon(icon);
            Font = new Font("Segoe UI", 9f);
            AutoScaleDimensions = new SizeF(96f, 96f);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(720, 460);
            MinimumSize = new Size(600, 400);
            StartPosition = FormStartPosition.CenterScreen;
            AllowDrop = true;

            list.Dock = DockStyle.Fill;
            list.View = View.Details;
            list.FullRowSelect = true;
            list.HideSelection = false;
            list.ShowItemToolTips = true;
            list.Columns.Add("Archivo", 210);
            list.Columns.Add("Carpeta", 250);
            list.Columns.Add("Estado", 210);

            sameFolder.Text = "Guardar junto al original";
            sameFolder.AutoSize = true;
            sameFolder.Checked = true;
            otherFolder.Text = "Guardar en:";
            otherFolder.AutoSize = true;
            otherFolder.Anchor = AnchorStyles.Left;
            folderBox.ReadOnly = true;
            folderBox.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            browseButton.Anchor = AnchorStyles.Left;
            fitWidth.Text = "Ajustar cada hoja al ancho de una página";
            fitWidth.AutoSize = true;
            highRes.Text = "Alta resolución: imágenes sin pérdida de calidad (los enlaces no serán pulsables)";
            highRes.AutoSize = true;
            highRes.Checked = true;

            status.AutoSize = false;
            status.AutoEllipsis = true;
            status.Dock = DockStyle.Fill;
            status.TextAlign = ContentAlignment.MiddleLeft;
            progress.Dock = DockStyle.Fill;
            progress.Height = 8;
            convertButton.Font = new Font(Font, FontStyle.Bold);
            convertButton.Padding = new Padding(12, 4, 12, 4);

            FlowLayoutPanel tools = new FlowLayoutPanel();
            tools.AutoSize = true;
            tools.Dock = DockStyle.Fill;
            tools.Margin = Padding.Empty;
            tools.Controls.AddRange(new Control[] { addButton, removeButton, clearButton });

            TableLayoutPanel output = NewTable(3);
            output.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            output.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            output.Controls.Add(sameFolder, 0, 0);
            output.SetColumnSpan(sameFolder, 3);
            output.Controls.Add(otherFolder, 0, 1);
            output.Controls.Add(folderBox, 1, 1);
            output.Controls.Add(browseButton, 2, 1);
            output.Controls.Add(fitWidth, 0, 2);
            output.SetColumnSpan(fitWidth, 3);
            output.Controls.Add(highRes, 0, 3);
            output.SetColumnSpan(highRes, 3);

            TableLayoutPanel bottom = NewTable(2);
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bottom.Controls.Add(status, 0, 0);
            bottom.Controls.Add(convertButton, 1, 0);

            TableLayoutPanel root = NewTable(1);
            root.AutoSize = false;
            root.Padding = new Padding(10);
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.Controls.Add(tools, 0, 0);
            root.Controls.Add(list, 0, 1);
            root.Controls.Add(output, 0, 2);
            root.Controls.Add(progress, 0, 3);
            root.Controls.Add(bottom, 0, 4);
            Controls.Add(root);

            addButton.Click += delegate { PickFiles(); };
            removeButton.Click += delegate { RemoveSelected(); };
            clearButton.Click += delegate { list.Items.Clear(); RefreshUi(); };
            browseButton.Click += delegate { PickFolder(); };
            otherFolder.Click += delegate { if (folderBox.Text == "") PickFolder(); };
            convertButton.Click += delegate { if (running) RequestCancel(); else StartConversion(); };
            list.SelectedIndexChanged += delegate { RefreshUi(); };
            list.DoubleClick += delegate { OpenSelectedPdf(); };
            list.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Delete && !running) RemoveSelected();
            };
            DragEnter += delegate(object s, DragEventArgs e)
            {
                if (!running && e.Data.GetDataPresent(DataFormats.FileDrop))
                    e.Effect = DragDropEffects.Copy;
            };
            DragDrop += delegate(object s, DragEventArgs e)
            {
                AddFiles((string[])e.Data.GetData(DataFormats.FileDrop));
            };
            FormClosing += OnClosingForm;

            ResumeLayout(true);
            RefreshUi();
            status.Text = "Añade archivos .xls o .xlsx, o arrástralos a esta ventana.";
        }

        static Button MakeButton(string text)
        {
            Button b = new Button();
            b.Text = text;
            b.AutoSize = true;
            b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            b.Padding = new Padding(6, 2, 6, 2);
            return b;
        }

        static TableLayoutPanel NewTable(int columns)
        {
            TableLayoutPanel t = new TableLayoutPanel();
            t.ColumnCount = columns;
            t.AutoSize = true;
            t.Dock = DockStyle.Fill;
            t.Margin = Padding.Empty;
            return t;
        }

        static bool IsExcelFile(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return (ext == ".xls" || ext == ".xlsx")
                && !Path.GetFileName(path).StartsWith("~$")   // bloqueos temporales de Excel
                && File.Exists(path);
        }

        public void AddFiles(IEnumerable<string> paths)
        {
            int added = 0, ignored = 0;
            foreach (string p in paths)
            {
                string path = Path.GetFullPath(p);
                bool repeated = list.Items.Cast<ListViewItem>().Any(
                    i => string.Equals((string)i.Tag, path, StringComparison.OrdinalIgnoreCase));
                if (repeated || !IsExcelFile(path)) { ignored++; continue; }

                ListViewItem item = new ListViewItem(new[]
                    { Path.GetFileName(path), Path.GetDirectoryName(path), "Pendiente" });
                item.Tag = path;
                list.Items.Add(item);
                added++;
            }
            RefreshUi();
            if (added + ignored > 0)
                status.Text = "Añadidos: " + added + "." +
                    (ignored > 0 ? " Ignorados (repetidos o no son .xls/.xlsx): " + ignored + "." : "");
        }

        void PickFiles()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Filter = "Libros de Excel (*.xls;*.xlsx)|*.xls;*.xlsx";
                d.Multiselect = true;
                if (d.ShowDialog(this) == DialogResult.OK) AddFiles(d.FileNames);
            }
        }

        void PickFolder()
        {
            using (FolderBrowserDialog d = new FolderBrowserDialog())
            {
                d.Description = "Carpeta donde guardar los PDF";
                d.SelectedPath = folderBox.Text;
                if (d.ShowDialog(this) == DialogResult.OK)
                {
                    folderBox.Text = d.SelectedPath;
                    otherFolder.Checked = true;
                }
                else if (folderBox.Text == "")
                {
                    sameFolder.Checked = true;
                }
            }
        }

        void RemoveSelected()
        {
            foreach (ListViewItem i in list.SelectedItems.Cast<ListViewItem>().ToList())
                list.Items.Remove(i);
            RefreshUi();
        }

        void OpenSelectedPdf()
        {
            if (list.SelectedItems.Count == 0) return;
            string pdf = list.SelectedItems[0].SubItems[2].Tag as string;
            if (pdf == null || !File.Exists(pdf)) return;
            try { Process.Start(pdf); }
            catch (Exception ex) { status.Text = "No se pudo abrir el PDF: " + ex.Message; }
        }

        void RefreshUi()
        {
            addButton.Enabled = !running;
            removeButton.Enabled = !running && list.SelectedItems.Count > 0;
            clearButton.Enabled = !running && list.Items.Count > 0;
            sameFolder.Enabled = otherFolder.Enabled = browseButton.Enabled = !running;
            folderBox.Enabled = fitWidth.Enabled = highRes.Enabled = !running;
            convertButton.Text = running ? "Cancelar" : "Convertir a PDF";
            convertButton.Enabled = running ? !cancelRequested : list.Items.Count > 0;
        }

        void StartConversion()
        {
            List<Job> jobs = new List<Job>();
            foreach (ListViewItem item in list.Items)
            {
                string source = (string)item.Tag;
                Job job = new Job();
                job.Item = item;
                job.Source = source;
                job.Folder = otherFolder.Checked ? folderBox.Text : Path.GetDirectoryName(source);
                jobs.Add(job);
                SetState(item, "Pendiente", null, SystemColors.WindowText);
            }

            bool fit = fitWidth.Checked;
            bool high = highRes.Checked;
            running = true;
            cancelRequested = false;
            progress.Maximum = jobs.Count;
            progress.Value = 0;
            status.Text = "Iniciando Excel…";
            RefreshUi();

            Thread worker = new Thread(delegate() { Work(jobs, fit, high); });
            worker.SetApartmentState(ApartmentState.STA);   // lo exige Excel
            worker.IsBackground = true;
            worker.Start();
        }

        void Work(List<Job> jobs, bool fit, bool high)
        {
            int ok = 0, failed = 0;
            string fatal = null;
            try
            {
                using (Converter converter = new Converter())
                {
                    foreach (Job job in jobs)
                    {
                        if (cancelRequested) break;
                        Job j = job;
                        Ui(delegate
                        {
                            SetState(j.Item, "Convirtiendo…", null, SystemColors.WindowText);
                            j.Item.EnsureVisible();
                            if (!cancelRequested)
                                status.Text = "Convirtiendo " + Path.GetFileName(j.Source) + "…";
                        });
                        try
                        {
                            string pdf = converter.Convert(j.Source, j.Folder, fit, high);
                            ok++;
                            int left = converter.JpegImagesLeft;
                            string note = left > 0 ? " (" + left + " imágenes en JPEG)" : "";
                            Ui(delegate { SetState(j.Item, "✓ " + Path.GetFileName(pdf) + note, pdf, Color.DarkGreen); });
                        }
                        catch (Exception ex)
                        {
                            failed++;
                            string message = ex.Message.Trim();
                            Ui(delegate { SetState(j.Item, "Error: " + message, null, Color.Firebrick); });
                        }
                        Ui(delegate { progress.Value++; });
                    }
                }
            }
            catch (Exception ex)
            {
                fatal = ex.Message.Trim();
            }
            Ui(delegate { Finish(ok, failed, fatal); });
        }

        void Ui(MethodInvoker action)
        {
            Invoke(action);
        }

        static void SetState(ListViewItem item, string text, string pdf, Color color)
        {
            item.SubItems[2].Text = text;
            item.SubItems[2].Tag = pdf;
            item.ForeColor = color;
            item.ToolTipText = pdf ?? text;
        }

        void Finish(int ok, int failed, string fatal)
        {
            running = false;
            RefreshUi();
            if (closeWhenDone) { Close(); return; }

            if (fatal != null)
            {
                status.Text = "No se pudo completar la conversión.";
                MessageBox.Show(this, fatal, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            status.Text = (cancelRequested ? "Cancelado. " : "Terminado. ") + "Convertidos: " + ok +
                (failed > 0 ? ". Con error: " + failed : "") +
                (ok > 0 ? ". Doble clic en un archivo para abrir su PDF." : ".");
        }

        void RequestCancel()
        {
            cancelRequested = true;
            status.Text = "Cancelando cuando termine el archivo actual…";
            RefreshUi();
        }

        void OnClosingForm(object sender, FormClosingEventArgs e)
        {
            if (!running) return;
            // Esperar a que acabe el archivo actual para cerrar Excel limpiamente.
            e.Cancel = true;
            closeWhenDone = true;
            RequestCancel();
        }
    }
}
