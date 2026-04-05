using System;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;

namespace Plantillador
{
    public partial class Form1 : Form
    {
        private readonly BackgroundWorker _worker = new BackgroundWorker();

        // Colores actuales (se reflejan en los botones)
        private Color _clrH1      = Color.FromArgb(31, 73, 125);
        private Color _clrH2      = Color.FromArgb(68, 114, 196);
        private Color _clrH3      = Color.FromArgb(31, 73, 125);
        private Color _clrH4      = Color.Black;
        private Color _clrCuerpo  = Color.Black;
        private Color _clrNumPag  = Color.Black;
        private Color _clrDropCap = Color.FromArgb(31, 73, 125);
        private Color _clrLinea   = Color.Black;

        public Form1()
        {
            InitializeComponent();
            ConfigurarWorker();
            CargarDefaults();
            // Cargar fuentes en Load: garantiza que el handle del form ya existe,
            // evitando que this.Invoke falle si Task.Run termina antes de Show().
            this.Load += Form1_Load;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            CargarFuentesAsync();
        }

        // ═══════════════════════════════════════════════════════════════════════
        // INICIALIZACIÓN
        // ═══════════════════════════════════════════════════════════════════════
        private void ConfigurarWorker()
        {
            _worker.WorkerReportsProgress      = true;
            _worker.WorkerSupportsCancellation = false;
            _worker.DoWork             += Worker_DoWork;
            _worker.ProgressChanged    += Worker_ProgressChanged;
            _worker.RunWorkerCompleted += Worker_RunWorkerCompleted;
        }

        private void CargarDefaults()
        {
            // Fuentes de marcador (se reemplazarán con las del sistema)
            string[] fuentesIniciales = { "Times New Roman", "Georgia", "Calibri", "Arial" };
            foreach (ComboBox cmb in new[] { cmbH1Font, cmbH2Font, cmbH3Font, cmbH4Font,
                                              cmbBodyFont, cmbPageNumFont, cmbDropCapFont })
            {
                cmb.Items.AddRange(fuentesIniciales);
                cmb.SelectedIndex = 0;
            }

            // Tamaños de papel
            cmbPaperSize.Items.Add(new PaperItem("A4  (21 × 29.7 cm)",          WdPaperSize.wdPaperA4));
            cmbPaperSize.Items.Add(new PaperItem("Carta  (21.6 × 27.9 cm)",      WdPaperSize.wdPaperLetter));
            cmbPaperSize.Items.Add(new PaperItem("Legal  (21.6 × 35.6 cm)",      WdPaperSize.wdPaperLegal));
            cmbPaperSize.Items.Add(new PaperItem("A5  (14.8 × 21 cm)",           WdPaperSize.wdPaperA5));
            cmbPaperSize.Items.Add(new PaperItem("B5  (17.6 × 25 cm)",           WdPaperSize.wdPaperB5));
            cmbPaperSize.Items.Add(new PaperItem("Ejecutivo  (18.4 × 26.7 cm)",  WdPaperSize.wdPaperExecutive));
            cmbPaperSize.Items.Add(new PaperItem("Personalizado…",               null));
            cmbPaperSize.SelectedIndex = 0;

            // Interlineado del párrafo
            cmbLineSpacing.Items.Add("Sencillo");
            cmbLineSpacing.Items.Add("Doble");
            cmbLineSpacing.Items.Add("Múltiple");
            cmbLineSpacing.SelectedIndex = 2; // Múltiple por defecto
            nudLineSpacingAt.Enabled = true;

            // Posición letra capital
            cmbDropCapPos.Items.Add("En texto (estándar)");
            cmbDropCapPos.Items.Add("En margen");
            cmbDropCapPos.SelectedIndex = 0;

            // Reflejar colores en botones
            BtnColor(btnH1Color,  _clrH1);
            BtnColor(btnH2Color,  _clrH2);
            BtnColor(btnH3Color,  _clrH3);
            BtnColor(btnH4Color,  _clrH4);
            BtnColor(btnBodyColor, _clrCuerpo);
            BtnColor(btnPageNumColor, _clrNumPag);
            BtnColor(btnDropCapColor, _clrDropCap);
            BtnColor(btnLineColor,    _clrLinea);

            // Ruta de salida
            txtOutputPath.Text = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "PlantillaLibro.docx");

            // Estado inicial de controles dependientes
            TogglePapelPersonalizado(false);
            ToggleDropCapCtrls(false);
            ToggleSublineCtrls(false);
            ActualizarVisibilidadH(2);
        }

        // ── Carga asíncrona de fuentes instaladas ─────────────────────────────
        private void CargarFuentesAsync()
        {
            System.Threading.Tasks.Task.Run(() =>
            {
                string[] nombres;
                using (var ifc = new InstalledFontCollection())
                    nombres = ifc.Families.Select(f => f.Name).OrderBy(n => n).ToArray();

                // Actualizar comboboxes en el hilo de UI
                this.Invoke((Action)(() =>
                {
                    string[] destinos = { "Times New Roman", "Times New Roman", "Times New Roman",
                                          "Times New Roman", "Times New Roman", "Times New Roman", "Times New Roman" };
                    ComboBox[] combos = { cmbH1Font, cmbH2Font, cmbH3Font, cmbH4Font,
                                          cmbBodyFont, cmbPageNumFont, cmbDropCapFont };

                    for (int i = 0; i < combos.Length; i++)
                    {
                        combos[i].Items.Clear();
                        combos[i].Items.AddRange(nombres);
                        int idx = combos[i].FindStringExact(destinos[i]);
                        combos[i].SelectedIndex = idx >= 0 ? idx : 0;
                    }
                    lblStatus.Text = $"✓ {nombres.Length} fuentes del sistema cargadas.";
                }));
            });
        }

        // ═══════════════════════════════════════════════════════════════════════
        // EVENTOS: BOTONES DE COLOR
        // ═══════════════════════════════════════════════════════════════════════
        private void btnH1Color_Click(object s, EventArgs e)        => PickColor(ref _clrH1, btnH1Color,       "Color del Título H1");
        private void btnH2Color_Click(object s, EventArgs e)        => PickColor(ref _clrH2, btnH2Color,       "Color del Subtítulo H2");
        private void btnH3Color_Click(object s, EventArgs e)        => PickColor(ref _clrH3, btnH3Color,       "Color del Título H3");
        private void btnH4Color_Click(object s, EventArgs e)        => PickColor(ref _clrH4, btnH4Color,       "Color del Título H4");
        private void btnBodyColor_Click(object s, EventArgs e)      => PickColor(ref _clrCuerpo,  btnBodyColor,     "Color del Párrafo Normal");
        private void btnPageNumColor_Click(object s, EventArgs e)   => PickColor(ref _clrNumPag,  btnPageNumColor,  "Color de la Numeración");
        private void btnDropCapColor_Click(object s, EventArgs e)   => PickColor(ref _clrDropCap, btnDropCapColor,  "Color de la Letra Capital");
        private void btnLineColor_Click(object s, EventArgs e)      => PickColor(ref _clrLinea,   btnLineColor,     "Color de la Línea");

        private void PickColor(ref Color variable, Button btn, string titulo)
        {
            using (var dlg = new ColorDialog { Color = variable, FullOpen = true, AnyColor = true })
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                { variable = dlg.Color; BtnColor(btn, variable); }
            }
        }

        private static void BtnColor(Button btn, Color c)
        {
            btn.BackColor = c;
            btn.ForeColor = (c.R * 0.299 + c.G * 0.587 + c.B * 0.114) > 128 ? Color.Black : Color.White;
        }

        // ═══════════════════════════════════════════════════════════════════════
        // EVENTOS: PAPEL PERSONALIZADO
        // ═══════════════════════════════════════════════════════════════════════
        private void cmbPaperSize_SelectedIndexChanged(object s, EventArgs e)
        {
            bool esPersonalizado = (cmbPaperSize.SelectedItem is PaperItem pi && pi.Valor == null);
            TogglePapelPersonalizado(esPersonalizado);
        }

        private void TogglePapelPersonalizado(bool visible)
        {
            pnlCustomPaper.Visible = visible;
        }

        // ═══════════════════════════════════════════════════════════════════════
        // EVENTOS: CONTROLES CONDICIONALES
        // ═══════════════════════════════════════════════════════════════════════
        private void chkDropCap_CheckedChanged(object s, EventArgs e)     => ToggleDropCapCtrls(chkDropCap.Checked);
        private void chkSubtitleLine_CheckedChanged(object s, EventArgs e) => ToggleSublineCtrls(chkSubtitleLine.Checked);
        private void nudHeadingLevels_ValueChanged(object s, EventArgs e)  => ActualizarVisibilidadH((int)nudHeadingLevels.Value);
        private void cmbLineSpacing_SelectedIndexChanged(object s, EventArgs e)
        {
            // "En" solo aplica a Múltiple (índice 2)
            bool esMultiple = cmbLineSpacing.SelectedIndex == 2;
            lblLineSpacingAt.Enabled = nudLineSpacingAt.Enabled = esMultiple;
        }

        private WdLineSpacing GetLineSpacingRule()
        {
            switch (cmbLineSpacing.SelectedIndex)
            {
                case 0: return WdLineSpacing.wdLineSpaceSingle;
                case 1: return WdLineSpacing.wdLineSpaceDouble;
                default: return WdLineSpacing.wdLineSpaceMultiple;
            }
        }

        private void ToggleDropCapCtrls(bool on)
        {
            lblDCFont.Enabled = cmbDropCapFont.Enabled =
            lblDCColor.Enabled = btnDropCapColor.Enabled =
            lblDCPos.Enabled = cmbDropCapPos.Enabled = on;
        }

        private void ToggleSublineCtrls(bool on)
        {
            lblLineWeight.Enabled = nudLineWeight.Enabled =
            lblLineColor.Enabled  = btnLineColor.Enabled = on;
        }

        private void ActualizarVisibilidadH(int niveles)
        {
            grpH3.Visible = niveles >= 3;
            grpH4.Visible = niveles >= 4;

            // Mostrar selector de niveles del índice solo cuando hay más de 2 niveles
            bool mostrarToc = niveles >= 3;
            lblTocLevels.Visible = nudTocLevels.Visible = mostrarToc;
            if (mostrarToc)
            {
                nudTocLevels.Maximum = niveles;
                if (nudTocLevels.Value > nudTocLevels.Maximum)
                    nudTocLevels.Value = nudTocLevels.Maximum;
                if (nudTocLevels.Value < 2)
                    nudTocLevels.Value = 2;
            }
        }

        // ═══════════════════════════════════════════════════════════════════════
        // EXAMINAR RUTA
        // ═══════════════════════════════════════════════════════════════════════
        private void btnBrowse_Click(object s, EventArgs e)
        {
            using (var dlg = new SaveFileDialog
            {
                Title = "Guardar plantilla",
                Filter = "Documento Word (*.docx)|*.docx",
                DefaultExt = "docx",
                FileName = Path.GetFileName(txtOutputPath.Text),
                InitialDirectory = Path.GetDirectoryName(txtOutputPath.Text)
            })
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    txtOutputPath.Text = dlg.FileName;
            }
        }

        // ═══════════════════════════════════════════════════════════════════════
        // GENERAR DOCUMENTO
        // ═══════════════════════════════════════════════════════════════════════
        private void btnGenerate_Click(object s, EventArgs e)
        {
            if (!Validar()) return;

            btnGenerate.Enabled = btnBrowse.Enabled = false;
            progressBar1.Style  = ProgressBarStyle.Marquee;
            lblStatus.Text      = "Iniciando...";
            lblStatus.ForeColor = SystemColors.ControlText;

            _worker.RunWorkerAsync(new WorkerArgs
            {
                Config     = ConstruirConfig(),
                RutaSalida = txtOutputPath.Text
            });
        }

        private bool Validar()
        {
            string ruta = txtOutputPath.Text.Trim();
            if (string.IsNullOrEmpty(ruta))
            { MsgW("Especifique una ruta de guardado."); return false; }

            string dir = Path.GetDirectoryName(ruta);
            if (!Directory.Exists(dir))
            { MsgW($"El directorio '{dir}' no existe."); return false; }

            if ((int)nudHiddenPages.Value >= (int)nudRomanPages.Value)
            {
                MsgW("Las páginas ocultas deben ser menos que el total de páginas con numeración romana.");
                tabControl1.SelectedIndex = 4;
                return false;
            }
            return true;
        }

        private BookTemplateConfig ConstruirConfig()
        {
            var pi = cmbPaperSize.SelectedItem as PaperItem;
            return new BookTemplateConfig
            {
                // Página
                UseCustomPaperSize   = (pi?.Valor == null),
                PaperSize            = pi?.Valor ?? WdPaperSize.wdPaperA4,
                CustomPaperWidthCm   = (float)nudCustomWidth.Value,
                CustomPaperHeightCm  = (float)nudCustomHeight.Value,
                MarginTopCm          = (float)nudMarginTop.Value,
                MarginBottomCm       = (float)nudMarginBottom.Value,
                MarginLeftCm         = (float)nudMarginLeft.Value,
                MarginRightCm        = (float)nudMarginRight.Value,

                // H1
                ChapterTitleFont  = cmbH1Font.Text,
                ChapterTitleSize  = (float)nudH1Size.Value,
                ChapterTitleColor = _clrH1,

                // H2
                SubtitleFont     = cmbH2Font.Text,
                SubtitleSize     = (float)nudH2Size.Value,
                SubtitleColor    = _clrH2,
                H2LeftIndentCm   = (float)nudH2Indent.Value,

                // H3
                H3Font           = cmbH3Font.Text,
                H3Size           = (float)nudH3Size.Value,
                H3Color          = _clrH3,
                H3LeftIndentCm   = (float)nudH3Indent.Value,

                // H4
                H4Font           = cmbH4Font.Text,
                H4Size           = (float)nudH4Size.Value,
                H4Color          = _clrH4,
                H4LeftIndentCm   = (float)nudH4Indent.Value,

                // Cuerpo
                BodyFont  = cmbBodyFont.Text,
                BodySize  = (float)nudBodySize.Value,
                BodyColor = _clrCuerpo,

                // Numeración
                PageNumFont  = cmbPageNumFont.Text,
                PageNumSize  = (float)nudPageNumSize.Value,
                PageNumColor = _clrNumPag,

                // Encabezado/Pie
                PageNumInHeader             = rbHeader.Checked,
                IncludeChapterTitleInHeader = chkIncludeChapter.Checked,
                IncludeSubtitleInHeader     = chkIncludeSubtitle.Checked,

                // Drop Cap
                UseDropCap      = chkDropCap.Checked,
                DropCapFont     = cmbDropCapFont.Text,
                DropCapColor    = _clrDropCap,
                DropCapInMargin = cmbDropCapPos.SelectedIndex == 1,

                // Línea subtítulo
                SubtitleHasLine      = chkSubtitleLine.Checked,
                SubtitleLineWeightPt = (float)nudLineWeight.Value,
                SubtitleLineColor    = _clrLinea,

                // Párrafo
                ParagraphMarginLeftCm      = (float)nudParaLeft.Value,
                ParagraphMarginRightCm     = (float)nudParaRight.Value,
                ParagraphSpaceBefore       = (float)nudParaBefore.Value,
                ParagraphSpaceAfter        = (float)nudParaAfter.Value,
                ParagraphFirstLineIndentCm = (float)nudParaIndent.Value,
                ParagraphLineSpacingRule   = GetLineSpacingRule(),
                ParagraphLineSpacingAt     = (float)nudLineSpacingAt.Value,

                // Capítulos
                ChapterTitleOnSingleLine = chkChapterSingleLine.Checked,
                ChapterHasIntroPage      = chkChapterIntroPage.Checked,

                // Niveles
                HeadingLevels = (int)nudHeadingLevels.Value,
                TocLevels     = nudTocLevels.Visible ? (int)nudTocLevels.Value : 2,

                // Estructura
                TotalContentPages           = (int)nudTotalPages.Value,
                RomanNumeralPages           = (int)nudRomanPages.Value,
                HiddenNumberPages           = (int)nudHiddenPages.Value,
                NumberOfChapters            = (int)nudChapters.Value,
                GenerateLoremIpsum          = chkLoremIpsum.Checked,
                GenerateTableOfContents     = chkTOC.Checked,
                TocIncludesPreliminaryPages = chkTocFromBeginning.Checked,
            };
        }

        // ═══════════════════════════════════════════════════════════════════════
        // BACKGROUND WORKER
        // ═══════════════════════════════════════════════════════════════════════
        private void Worker_DoWork(object s, DoWorkEventArgs e)
        {
            var args = (WorkerArgs)e.Argument;
            var prog = new Progress<string>(msg => _worker.ReportProgress(0, msg));
            new WordTemplateGenerator(args.Config).Generar(args.RutaSalida, prog);
        }

        private void Worker_ProgressChanged(object s, ProgressChangedEventArgs e)
        {
            lblStatus.Text = e.UserState?.ToString() ?? "";
        }

        private void Worker_RunWorkerCompleted(object s, RunWorkerCompletedEventArgs e)
        {
            progressBar1.Style  = ProgressBarStyle.Blocks;
            progressBar1.Value  = 100;
            btnGenerate.Enabled = btnBrowse.Enabled = true;

            if (e.Error != null)
            {
                lblStatus.Text      = "Error al generar.";
                lblStatus.ForeColor = Color.Red;
                MessageBox.Show(e.Error.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                lblStatus.Text      = "✓ Plantilla generada correctamente.";
                lblStatus.ForeColor = Color.DarkGreen;
                if (MessageBox.Show($"Plantilla generada en:\n{txtOutputPath.Text}\n\n¿Abrir ahora?",
                    "Éxito", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    System.Diagnostics.Process.Start(txtOutputPath.Text);
            }
        }

        // ── Helpers ───────────────────────────────────────────────────────────
        private void MsgW(string msg) =>
            MessageBox.Show(msg, "Advertencia", MessageBoxButtons.OK, MessageBoxIcon.Warning);

        // ── Clases internas ───────────────────────────────────────────────────
        private class PaperItem
        {
            public string       Nombre { get; }
            public WdPaperSize? Valor  { get; }
            public PaperItem(string n, WdPaperSize? v) { Nombre = n; Valor = v; }
            public override string ToString() => Nombre;
        }

        private class WorkerArgs
        {
            public BookTemplateConfig Config     { get; set; }
            public string             RutaSalida { get; set; }
        }
    }
}
