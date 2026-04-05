namespace Plantillador
{
    partial class Form1
    {
        private System.ComponentModel.IContainer components = null;
        protected override void Dispose(bool disposing)
        { if (disposing && components != null) components.Dispose(); base.Dispose(disposing); }

        #region Windows Form Designer generated code
        private void InitializeComponent()
        {
            // ── Controles principales ─────────────────────────────────────────
            tabControl1   = new System.Windows.Forms.TabControl();
            tabPagina     = new System.Windows.Forms.TabPage();
            tabTipografia = new System.Windows.Forms.TabPage();
            tabEncabezado = new System.Windows.Forms.TabPage();
            tabEstilos    = new System.Windows.Forms.TabPage();
            tabEstructura = new System.Windows.Forms.TabPage();
            pnlBottom     = new System.Windows.Forms.Panel();

            // ── Tab 1 ─────────────────────────────────────────────────────────
            grpPapel         = new System.Windows.Forms.GroupBox();
            lblPaperSize     = new System.Windows.Forms.Label();
            cmbPaperSize     = new System.Windows.Forms.ComboBox();
            pnlCustomPaper   = new System.Windows.Forms.Panel();
            lblCustomWidth   = new System.Windows.Forms.Label();
            nudCustomWidth   = new System.Windows.Forms.NumericUpDown();
            lblCustomHeight  = new System.Windows.Forms.Label();
            nudCustomHeight  = new System.Windows.Forms.NumericUpDown();
            grpMargenes      = new System.Windows.Forms.GroupBox();
            lblMarginTop     = new System.Windows.Forms.Label();   nudMarginTop    = new System.Windows.Forms.NumericUpDown();
            lblMarginBottom  = new System.Windows.Forms.Label();   nudMarginBottom = new System.Windows.Forms.NumericUpDown();
            lblMarginLeft    = new System.Windows.Forms.Label();   nudMarginLeft   = new System.Windows.Forms.NumericUpDown();
            lblMarginRight   = new System.Windows.Forms.Label();   nudMarginRight  = new System.Windows.Forms.NumericUpDown();

            // ── Tab 2 ─────────────────────────────────────────────────────────
            grpH1         = new System.Windows.Forms.GroupBox();
            lblH1Font     = new System.Windows.Forms.Label(); cmbH1Font = new System.Windows.Forms.ComboBox();
            lblH1Size     = new System.Windows.Forms.Label(); nudH1Size = new System.Windows.Forms.NumericUpDown();
            lblH1Color    = new System.Windows.Forms.Label(); btnH1Color = new System.Windows.Forms.Button();

            grpH2         = new System.Windows.Forms.GroupBox();
            lblH2Font     = new System.Windows.Forms.Label(); cmbH2Font = new System.Windows.Forms.ComboBox();
            lblH2Size     = new System.Windows.Forms.Label(); nudH2Size = new System.Windows.Forms.NumericUpDown();
            lblH2Color    = new System.Windows.Forms.Label(); btnH2Color = new System.Windows.Forms.Button();
            lblH2Indent   = new System.Windows.Forms.Label(); nudH2Indent = new System.Windows.Forms.NumericUpDown();

            grpH3         = new System.Windows.Forms.GroupBox();
            lblH3Font     = new System.Windows.Forms.Label(); cmbH3Font = new System.Windows.Forms.ComboBox();
            lblH3Size     = new System.Windows.Forms.Label(); nudH3Size = new System.Windows.Forms.NumericUpDown();
            lblH3Color    = new System.Windows.Forms.Label(); btnH3Color = new System.Windows.Forms.Button();
            lblH3Indent   = new System.Windows.Forms.Label(); nudH3Indent = new System.Windows.Forms.NumericUpDown();

            grpH4         = new System.Windows.Forms.GroupBox();
            lblH4Font     = new System.Windows.Forms.Label(); cmbH4Font = new System.Windows.Forms.ComboBox();
            lblH4Size     = new System.Windows.Forms.Label(); nudH4Size = new System.Windows.Forms.NumericUpDown();
            lblH4Color    = new System.Windows.Forms.Label(); btnH4Color = new System.Windows.Forms.Button();
            lblH4Indent   = new System.Windows.Forms.Label(); nudH4Indent = new System.Windows.Forms.NumericUpDown();

            grpBody       = new System.Windows.Forms.GroupBox();
            lblBodyFont   = new System.Windows.Forms.Label(); cmbBodyFont = new System.Windows.Forms.ComboBox();
            lblBodySize   = new System.Windows.Forms.Label(); nudBodySize = new System.Windows.Forms.NumericUpDown();
            lblBodyColor  = new System.Windows.Forms.Label(); btnBodyColor = new System.Windows.Forms.Button();

            grpPageNum    = new System.Windows.Forms.GroupBox();
            lblPageNumFont= new System.Windows.Forms.Label(); cmbPageNumFont = new System.Windows.Forms.ComboBox();
            lblPageNumSize= new System.Windows.Forms.Label(); nudPageNumSize = new System.Windows.Forms.NumericUpDown();
            lblPageNumColor= new System.Windows.Forms.Label(); btnPageNumColor = new System.Windows.Forms.Button();

            // ── Tab 3 ─────────────────────────────────────────────────────────
            grpNumPos       = new System.Windows.Forms.GroupBox();
            rbFooter        = new System.Windows.Forms.RadioButton();
            rbHeader        = new System.Windows.Forms.RadioButton();
            grpHdrContent   = new System.Windows.Forms.GroupBox();
            chkIncludeChapter  = new System.Windows.Forms.CheckBox();
            chkIncludeSubtitle = new System.Windows.Forms.CheckBox();

            // ── Tab 4 ─────────────────────────────────────────────────────────
            grpDropCap      = new System.Windows.Forms.GroupBox();
            chkDropCap      = new System.Windows.Forms.CheckBox();
            lblDCFont       = new System.Windows.Forms.Label(); cmbDropCapFont = new System.Windows.Forms.ComboBox();
            lblDCColor      = new System.Windows.Forms.Label(); btnDropCapColor = new System.Windows.Forms.Button();
            lblDCPos        = new System.Windows.Forms.Label(); cmbDropCapPos  = new System.Windows.Forms.ComboBox();

            grpSubLine      = new System.Windows.Forms.GroupBox();
            chkSubtitleLine = new System.Windows.Forms.CheckBox();
            lblLineWeight   = new System.Windows.Forms.Label(); nudLineWeight = new System.Windows.Forms.NumericUpDown();
            lblLineColor    = new System.Windows.Forms.Label(); btnLineColor  = new System.Windows.Forms.Button();

            grpParrafo       = new System.Windows.Forms.GroupBox();
            lblParaLeft      = new System.Windows.Forms.Label(); nudParaLeft      = new System.Windows.Forms.NumericUpDown();
            lblParaRight     = new System.Windows.Forms.Label(); nudParaRight     = new System.Windows.Forms.NumericUpDown();
            lblParaBefore    = new System.Windows.Forms.Label(); nudParaBefore    = new System.Windows.Forms.NumericUpDown();
            lblParaAfter     = new System.Windows.Forms.Label(); nudParaAfter     = new System.Windows.Forms.NumericUpDown();
            lblParaIndent    = new System.Windows.Forms.Label(); nudParaIndent    = new System.Windows.Forms.NumericUpDown();
            lblLineSpacing   = new System.Windows.Forms.Label(); cmbLineSpacing   = new System.Windows.Forms.ComboBox();
            lblLineSpacingAt = new System.Windows.Forms.Label(); nudLineSpacingAt = new System.Windows.Forms.NumericUpDown();

            // ── Tab 5 ─────────────────────────────────────────────────────────
            grpPaginacion   = new System.Windows.Forms.GroupBox();
            lblTotalPages   = new System.Windows.Forms.Label(); nudTotalPages  = new System.Windows.Forms.NumericUpDown();
            lblRomanPages   = new System.Windows.Forms.Label(); nudRomanPages  = new System.Windows.Forms.NumericUpDown();
            lblHiddenPages  = new System.Windows.Forms.Label(); nudHiddenPages = new System.Windows.Forms.NumericUpDown();
            grpCapBox       = new System.Windows.Forms.GroupBox();
            lblChapters     = new System.Windows.Forms.Label(); nudChapters    = new System.Windows.Forms.NumericUpDown();
            grpCapOpts      = new System.Windows.Forms.GroupBox();
            chkChapterSingleLine = new System.Windows.Forms.CheckBox();
            chkChapterIntroPage  = new System.Windows.Forms.CheckBox();
            grpContent      = new System.Windows.Forms.GroupBox();
            chkLoremIpsum   = new System.Windows.Forms.CheckBox();
            chkTOC          = new System.Windows.Forms.CheckBox();
            chkTocFromBeginning = new System.Windows.Forms.CheckBox();
            grpHeadings     = new System.Windows.Forms.GroupBox();
            lblHeadingLevels= new System.Windows.Forms.Label(); nudHeadingLevels = new System.Windows.Forms.NumericUpDown();
            lblTocLevels    = new System.Windows.Forms.Label(); nudTocLevels     = new System.Windows.Forms.NumericUpDown();

            // ── Panel inferior ────────────────────────────────────────────────
            lblRuta     = new System.Windows.Forms.Label();
            txtOutputPath = new System.Windows.Forms.TextBox();
            btnBrowse   = new System.Windows.Forms.Button();
            btnGenerate = new System.Windows.Forms.Button();
            progressBar1 = new System.Windows.Forms.ProgressBar();
            lblStatus   = new System.Windows.Forms.Label();

            SuspendLayout();

            // ═══════════════════ FORM ════════════════════════════════════════
            Text         = "Plantillador de Libros — Generador de Plantillas Word";
            Size         = new System.Drawing.Size(1020, 780);
            MinimumSize  = new System.Drawing.Size(1020, 780);
            StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            Font         = new System.Drawing.Font("Segoe UI", 9f);

            // ═══════════════════ PANEL INFERIOR ═════════════════════════════
            pnlBottom.Dock      = System.Windows.Forms.DockStyle.Bottom;
            pnlBottom.Height    = 88;
            pnlBottom.BackColor = System.Drawing.SystemColors.ControlLight;

            Set(lblRuta,        "Guardar en:",  10, 17, 72, System.Drawing.ContentAlignment.MiddleRight);
            txtOutputPath.Location = P(86, 15); txtOutputPath.Size = S(560, 22);
            Set(btnBrowse,      "Examinar...",         654, 14, 95, 26);
            btnBrowse.Click += btnBrowse_Click;

            btnGenerate.Text      = "▶  Generar Plantilla";
            btnGenerate.Location  = P(758, 14); btnGenerate.Size = S(220, 26);
            btnGenerate.BackColor = System.Drawing.Color.FromArgb(31, 73, 125);
            btnGenerate.ForeColor = System.Drawing.Color.White;
            btnGenerate.Font      = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Bold);
            btnGenerate.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            btnGenerate.Click    += btnGenerate_Click;

            progressBar1.Location = P(86, 50); progressBar1.Size = S(440, 18);
            progressBar1.Minimum  = 0; progressBar1.Maximum = 100;
            Set(lblStatus, "", 534, 50, 450);

            pnlBottom.Controls.AddRange(new System.Windows.Forms.Control[] {
                lblRuta, txtOutputPath, btnBrowse, btnGenerate, progressBar1, lblStatus });

            // ═══════════════════ TABCONTROL ══════════════════════════════════
            tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            tabControl1.TabPages.AddRange(new System.Windows.Forms.TabPage[] {
                tabPagina, tabTipografia, tabEncabezado, tabEstilos, tabEstructura });
            tabPagina.Text     = "  Página  ";
            tabTipografia.Text = "  Tipografía  ";
            tabEncabezado.Text = "  Encabezado/Pie  ";
            tabEstilos.Text    = "  Estilos Avanzados  ";
            tabEstructura.Text = "  Estructura  ";
            foreach (System.Windows.Forms.TabPage tp in tabControl1.TabPages)
                tp.Padding = new System.Windows.Forms.Padding(10, 8, 10, 8);

            // ═══════════════════ TAB 1: PÁGINA ═══════════════════════════════
            grpPapel.Text = "Tamaño de Papel"; grpPapel.Location = P(10, 10); grpPapel.Size = S(500, 62);
            Set(lblPaperSize, "Tamaño:", 8, 26, 62, System.Drawing.ContentAlignment.MiddleRight);
            cmbPaperSize.Location = P(74, 24); cmbPaperSize.Size = S(410, 22);
            cmbPaperSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            cmbPaperSize.SelectedIndexChanged += cmbPaperSize_SelectedIndexChanged;
            grpPapel.Controls.AddRange(new System.Windows.Forms.Control[] { lblPaperSize, cmbPaperSize });

            // Panel papel personalizado
            pnlCustomPaper.Location = P(10, 80); pnlCustomPaper.Size = S(500, 40);
            pnlCustomPaper.Visible  = false;
            Set(lblCustomWidth,  "Ancho (cm):", 0, 10, 80, System.Drawing.ContentAlignment.MiddleRight);
            Nud(nudCustomWidth,  5m, 100m, 21m, 1); nudCustomWidth.Location  = P(84, 8);  nudCustomWidth.Size  = S(70, 22);
            Set(lblCustomHeight, "Alto (cm):",  190, 10, 76, System.Drawing.ContentAlignment.MiddleRight);
            Nud(nudCustomHeight, 5m, 100m, 29.7m, 1); nudCustomHeight.Location = P(270, 8); nudCustomHeight.Size = S(70, 22);
            pnlCustomPaper.Controls.AddRange(new System.Windows.Forms.Control[] {
                lblCustomWidth, nudCustomWidth, lblCustomHeight, nudCustomHeight });

            grpMargenes.Text = "Márgenes (centímetros)"; grpMargenes.Location = P(10, 128); grpMargenes.Size = S(500, 110);
            Nud(nudMarginTop,    0.1m, 10m, 2.5m, 1); Nud(nudMarginBottom, 0.1m, 10m, 2.5m, 1);
            Nud(nudMarginLeft,   0.1m, 10m, 3.0m, 1); Nud(nudMarginRight,  0.1m, 10m, 2.0m, 1);
            LblNud(grpMargenes, lblMarginTop,    "Superior:",   8,  28, 72,  nudMarginTop,    84);
            LblNud(grpMargenes, lblMarginBottom, "Inferior:",  250,  28, 68, nudMarginBottom, 322);
            LblNud(grpMargenes, lblMarginLeft,   "Izquierdo:",  4,  65, 76,  nudMarginLeft,   84);
            LblNud(grpMargenes, lblMarginRight,  "Derecho:",   250,  65, 68,  nudMarginRight,  322);

            tabPagina.Controls.AddRange(new System.Windows.Forms.Control[] { grpPapel, pnlCustomPaper, grpMargenes });

            // ═══════════════════ TAB 2: TIPOGRAFÍA ═══════════════════════════
            GrpTipo(grpH1,      "H1 — Título de Capítulo",  10,  10, lblH1Font,   cmbH1Font,   lblH1Color,   btnH1Color,   22m, System.Drawing.Color.FromArgb(31, 73, 125));
            GrpTipo(grpH2,      "H2 — Subtítulo",           10,  84, lblH2Font,   cmbH2Font,   lblH2Color,   btnH2Color,   16m, System.Drawing.Color.FromArgb(68, 114, 196));
            GrpTipo(grpH3,      "H3 — Título nivel 3",      10, 188, lblH3Font,   cmbH3Font,   lblH3Color,   btnH3Color,   14m, System.Drawing.Color.FromArgb(31, 73, 125));
            GrpTipo(grpH4,      "H4 — Título nivel 4",      10, 292, lblH4Font,   cmbH4Font,   lblH4Color,   btnH4Color,   12m, System.Drawing.Color.Black);
            GrpTipo(grpBody,    "Párrafo Normal",            10, 396, lblBodyFont, cmbBodyFont, lblBodyColor, btnBodyColor, 12m, System.Drawing.Color.Black);
            GrpTipo(grpPageNum, "Numeración de Páginas",     10, 470, lblPageNumFont, cmbPageNumFont, lblPageNumColor, btnPageNumColor, 10m, System.Drawing.Color.Black);

            // Fila de sangría izquierda en los grupos H2, H3, H4 (misma fila que font/color)
            foreach (var t in new (System.Windows.Forms.GroupBox grp,
                                   System.Windows.Forms.Label lbl,
                                   System.Windows.Forms.NumericUpDown nud)[]
            {
                (grpH2, lblH2Indent, nudH2Indent),
                (grpH3, lblH3Indent, nudH3Indent),
                (grpH4, lblH4Indent, nudH4Indent),
            })
            {
                t.grp.Size = S(970, 68); // tamaño ya fijado por GrpTipo, se confirma
                Set(t.lbl, "Sangría izq. (cm):", 644, 28, 124, System.Drawing.ContentAlignment.MiddleRight);
                Nud(t.nud, 0m, 20m, 0m, 2);
                t.nud.Location = P(772, 26); t.nud.Size = S(72, 22);
                t.grp.Controls.AddRange(new System.Windows.Forms.Control[] { t.lbl, t.nud });
            }

            nudH1Size.ValueChanged += (s, e) => { };
            nudH2Size.ValueChanged += (s, e) => { };

            btnH1Color.Click  += btnH1Color_Click;
            btnH2Color.Click  += btnH2Color_Click;
            btnH3Color.Click  += btnH3Color_Click;
            btnH4Color.Click  += btnH4Color_Click;
            btnBodyColor.Click    += btnBodyColor_Click;
            btnPageNumColor.Click += btnPageNumColor_Click;

            tabTipografia.Controls.AddRange(new System.Windows.Forms.Control[] {
                grpH1, grpH2, grpH3, grpH4, grpBody, grpPageNum });

            // ═══════════════════ TAB 3: ENCABEZADO/PIE ═══════════════════════
            grpNumPos.Text = "Posición del Número de Página"; grpNumPos.Location = P(10, 10); grpNumPos.Size = S(460, 98);
            rbFooter.Text  = "En el Pie de Página  (recomendado para libros)";
            rbFooter.Location = P(14, 26); rbFooter.Size = S(420, 22); rbFooter.Checked = true;
            rbHeader.Text  = "En el Encabezado";
            rbHeader.Location = P(14, 60); rbHeader.Size = S(420, 22);
            grpNumPos.Controls.AddRange(new System.Windows.Forms.Control[] { rbFooter, rbHeader });

            grpHdrContent.Text = "Contenido del Encabezado"; grpHdrContent.Location = P(10, 118); grpHdrContent.Size = S(560, 108);
            chkIncludeChapter.Text = "Incluir Título del Capítulo en el encabezado  (campo STYLEREF dinámico)";
            chkIncludeChapter.Location = P(14, 28); chkIncludeChapter.Size = S(520, 22); chkIncludeChapter.Checked = true;
            chkIncludeSubtitle.Text = "Incluir Subtítulo (H2) en el encabezado";
            chkIncludeSubtitle.Location = P(14, 64); chkIncludeSubtitle.Size = S(520, 22);
            grpHdrContent.Controls.AddRange(new System.Windows.Forms.Control[] { chkIncludeChapter, chkIncludeSubtitle });

            tabEncabezado.Controls.AddRange(new System.Windows.Forms.Control[] { grpNumPos, grpHdrContent });

            // ═══════════════════ TAB 4: ESTILOS AVANZADOS ════════════════════
            // Letra capital
            grpDropCap.Text = "Letra Capital (Drop Cap)"; grpDropCap.Location = P(10, 10); grpDropCap.Size = S(950, 148);
            chkDropCap.Text = "Activar letra capital en el primer párrafo de cada capítulo";
            chkDropCap.Location = P(14, 24); chkDropCap.Size = S(500, 22);
            chkDropCap.CheckedChanged += chkDropCap_CheckedChanged;

            Set(lblDCFont,  "Fuente:",    10, 62, 58, System.Drawing.ContentAlignment.MiddleRight);
            cmbDropCapFont.Location = P(72, 60); cmbDropCapFont.Size = S(210, 22);
            cmbDropCapFont.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            Set(lblDCColor, "Color:",    292, 62, 46, System.Drawing.ContentAlignment.MiddleRight);
            Btn(btnDropCapColor, "Elegir...", 342, 58, System.Drawing.Color.FromArgb(31,73,125));
            btnDropCapColor.Click += btnDropCapColor_Click;
            Set(lblDCPos,   "Posición:", 10, 106, 58, System.Drawing.ContentAlignment.MiddleRight);
            cmbDropCapPos.Location = P(72, 104); cmbDropCapPos.Size = S(210, 22);
            cmbDropCapPos.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            grpDropCap.Controls.AddRange(new System.Windows.Forms.Control[] {
                chkDropCap, lblDCFont, cmbDropCapFont, lblDCColor, btnDropCapColor, lblDCPos, cmbDropCapPos });

            // Línea de subtítulo
            grpSubLine.Text = "Línea Decorativa Debajo del Subtítulo";
            grpSubLine.Location = P(10, 168); grpSubLine.Size = S(950, 108);
            chkSubtitleLine.Text = "Activar línea decorativa debajo de cada subtítulo";
            chkSubtitleLine.Location = P(14, 24); chkSubtitleLine.Size = S(400, 22);
            chkSubtitleLine.CheckedChanged += chkSubtitleLine_CheckedChanged;
            Set(lblLineWeight, "Grosor (pt):", 10, 64, 82, System.Drawing.ContentAlignment.MiddleRight);
            Nud(nudLineWeight, 0.25m, 6m, 1m, 2); nudLineWeight.Increment = 0.25m;
            nudLineWeight.Location = P(96, 62); nudLineWeight.Size = S(72, 22);
            Set(lblLineColor, "Color:", 182, 64, 46, System.Drawing.ContentAlignment.MiddleRight);
            Btn(btnLineColor, "Elegir...", 232, 60, System.Drawing.Color.Black);
            btnLineColor.Click += btnLineColor_Click;
            grpSubLine.Controls.AddRange(new System.Windows.Forms.Control[] {
                chkSubtitleLine, lblLineWeight, nudLineWeight, lblLineColor, btnLineColor });

            // Párrafo
            grpParrafo.Text = "Configuración del Párrafo Normal";
            grpParrafo.Location = P(10, 286); grpParrafo.Size = S(950, 155);
            Nud(nudParaLeft,   0m, 20m, 0m, 2); Nud(nudParaRight,  0m, 20m, 0m, 2);
            Nud(nudParaBefore, 0m, 72m, 0m, 1); Nud(nudParaAfter,  0m, 72m, 0m, 1);
            Nud(nudParaIndent, 0m, 10m, 1.25m, 2);
            LblNud(grpParrafo, lblParaLeft,   "Margen izq. (cm):",  8, 30, 130, nudParaLeft,   142);
            LblNud(grpParrafo, lblParaRight,  "Margen der. (cm):", 250, 30, 130, nudParaRight,  384);
            LblNud(grpParrafo, lblParaBefore, "Espacio antes (pt):", 8, 68, 130, nudParaBefore, 142);
            LblNud(grpParrafo, lblParaAfter,  "Espacio después (pt):",250, 68, 130, nudParaAfter, 384);
            LblNud(grpParrafo, lblParaIndent, "Sangría 1ª línea (cm, 0=ninguna):", 500, 30, 210, nudParaIndent, 714);

            // Fila de interlineado
            Set(lblLineSpacing, "Interlineado:", 8, 110, 92, System.Drawing.ContentAlignment.MiddleRight);
            cmbLineSpacing.Location = P(104, 108); cmbLineSpacing.Size = S(120, 22);
            cmbLineSpacing.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            cmbLineSpacing.SelectedIndexChanged += cmbLineSpacing_SelectedIndexChanged;
            Set(lblLineSpacingAt, "En:", 234, 110, 30, System.Drawing.ContentAlignment.MiddleRight);
            Nud(nudLineSpacingAt, 0.5m, 10m, 1.15m, 2); nudLineSpacingAt.Increment = 0.05m;
            nudLineSpacingAt.Location = P(268, 108); nudLineSpacingAt.Size = S(72, 22);
            var lblInterHint = Hint("Para Múltiple: número de líneas (ej: 1.15 = 115%). Para Sencillo/Doble: el campo \"En\" se ignora.");
            lblInterHint.Location = P(350, 110); lblInterHint.Size = S(590, 16);
            grpParrafo.Controls.AddRange(new System.Windows.Forms.Control[] {
                lblLineSpacing, cmbLineSpacing, lblLineSpacingAt, nudLineSpacingAt, lblInterHint });

            tabEstilos.Controls.AddRange(new System.Windows.Forms.Control[] { grpDropCap, grpSubLine, grpParrafo });

            // ═══════════════════ TAB 5: ESTRUCTURA ═══════════════════════════
            // Paginación
            grpPaginacion.Text = "Numeración Híbrida de Páginas";
            grpPaginacion.Location = P(10, 10); grpPaginacion.Size = S(490, 160);
            Nud(nudTotalPages,  10, 9999, 100, 0);
            Nud(nudRomanPages,   2,  999,   8, 0);
            Nud(nudHiddenPages,  1,   50,   3, 0);
            LblNud(grpPaginacion, lblTotalPages,  "Total páginas de contenido:",     8, 28,  310, nudTotalPages,  322);
            LblNud(grpPaginacion, lblRomanPages,  "Páginas con números romanos:",    8, 66,  310, nudRomanPages,  322);
            LblNud(grpPaginacion, lblHiddenPages, "Páginas sin numeración visible:", 8, 104, 310, nudHiddenPages, 322);
            var lblHint = Hint("Ej: ocultas=3 → i,ii,iii ocultos · 4-8 → iv…viii · 9+ → 1,2,3…");
            lblHint.Location = P(8, 132); lblHint.Size = S(474, 16);
            grpPaginacion.Controls.Add(lblHint);

            // Capítulos
            grpCapBox.Text = "Capítulos"; grpCapBox.Location = P(10, 180); grpCapBox.Size = S(490, 68);
            Nud(nudChapters, 1, 100, 5, 0);
            LblNud(grpCapBox, lblChapters, "Número de capítulos:", 8, 26, 220, nudChapters, 232);

            // Opciones de capítulos
            grpCapOpts.Text = "Formato de Capítulo"; grpCapOpts.Location = P(10, 258); grpCapOpts.Size = S(490, 100);
            chkChapterSingleLine.Text = "Capítulo N y Título en una sola línea  (H1: \"Capítulo 1: Título\")";
            chkChapterSingleLine.Location = P(14, 26); chkChapterSingleLine.Size = S(460, 22);
            chkChapterIntroPage.Text = "Añadir página de introducción al inicio de cada capítulo";
            chkChapterIntroPage.Location = P(14, 60); chkChapterIntroPage.Size = S(460, 22);
            grpCapOpts.Controls.AddRange(new System.Windows.Forms.Control[] { chkChapterSingleLine, chkChapterIntroPage });

            // Contenido
            grpContent.Text = "Contenido"; grpContent.Location = P(516, 10); grpContent.Size = S(460, 175);
            chkLoremIpsum.Text = "Generar texto Lorem Ipsum de relleno";
            chkLoremIpsum.Location = P(14, 26); chkLoremIpsum.Size = S(430, 22); chkLoremIpsum.Checked = true;
            chkTOC.Text = "Generar Índice (Tabla de Contenido) automático";
            chkTOC.Location = P(14, 58); chkTOC.Size = S(430, 22); chkTOC.Checked = true;
            chkTocFromBeginning.Text = "El índice incluye páginas preliminares (prefacio, etc.)";
            chkTocFromBeginning.Location = P(14, 92); chkTocFromBeginning.Size = S(430, 22);
            // Selector de niveles en el índice (visible solo cuando HeadingLevels >= 3)
            Set(lblTocLevels, "Niveles visibles en índice:", 14, 128, 180);
            lblTocLevels.Visible = false;
            Nud(nudTocLevels, 1, 4, 2, 0);
            nudTocLevels.Location = P(198, 126); nudTocLevels.Size = S(68, 22);
            nudTocLevels.Visible  = false;
            grpContent.Controls.AddRange(new System.Windows.Forms.Control[] {
                chkLoremIpsum, chkTOC, chkTocFromBeginning, lblTocLevels, nudTocLevels });

            // Niveles de títulos
            grpHeadings.Text = "Niveles de Títulos a Generar";
            grpHeadings.Location = P(516, 193); grpHeadings.Size = S(460, 72);
            Nud(nudHeadingLevels, 2, 4, 2, 0);
            nudHeadingLevels.ValueChanged += nudHeadingLevels_ValueChanged;
            LblNud(grpHeadings, lblHeadingLevels,
                "Niveles (2=H1+H2 · 3=+H3 · 4=+H4):", 10, 28, 270, nudHeadingLevels, 284);
            var lblNivHint = Hint("Los niveles H3 y H4 se configuran en la pestaña Tipografía.");
            lblNivHint.Location = P(10, 52); lblNivHint.Size = S(435, 14);
            grpHeadings.Controls.Add(lblNivHint);

            tabEstructura.Controls.AddRange(new System.Windows.Forms.Control[] {
                grpPaginacion, grpCapBox, grpCapOpts, grpContent, grpHeadings });

            // ═══════════════════ AGREGAR AL FORM ═════════════════════════════
            Controls.Add(tabControl1);
            Controls.Add(pnlBottom);

            ResumeLayout(false);
        }

        // ── Helpers de construcción de controles ──────────────────────────────

        private static System.Drawing.Point P(int x, int y) => new System.Drawing.Point(x, y);
        private static System.Drawing.Size  S(int w, int h) => new System.Drawing.Size(w, h);

        private static void Set(System.Windows.Forms.Label lbl, string txt, int x, int y, int w,
            System.Drawing.ContentAlignment align = System.Drawing.ContentAlignment.MiddleLeft)
        { lbl.Text = txt; lbl.Location = P(x, y); lbl.Size = S(w, 22); lbl.TextAlign = align; }

        private static void Set(System.Windows.Forms.Button btn, string txt, int x, int y, int w, int h)
        { btn.Text = txt; btn.Location = P(x, y); btn.Size = S(w, h); }

        private static void Nud(System.Windows.Forms.NumericUpDown nud,
            decimal min, decimal max, decimal val, int dec)
        { nud.Minimum = min; nud.Maximum = max; nud.Value = val; nud.DecimalPlaces = dec; }

        private static void LblNud(System.Windows.Forms.GroupBox grp,
            System.Windows.Forms.Label lbl, string txt, int lx, int ly, int lw,
            System.Windows.Forms.NumericUpDown nud, int nx)
        {
            lbl.Text = txt; lbl.Location = P(lx, ly + 2); lbl.Size = S(lw, 20);
            lbl.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            nud.Location = P(nx, ly); nud.Size = S(72, 22);
            grp.Controls.AddRange(new System.Windows.Forms.Control[] { lbl, nud });
        }

        private void Btn(System.Windows.Forms.Button btn, string txt, int x, int y,
            System.Drawing.Color bg)
        {
            btn.Text = txt; btn.Location = P(x, y); btn.Size = S(90, 28);
            btn.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            btn.BackColor = bg;
            btn.ForeColor = (bg.R * 0.299 + bg.G * 0.587 + bg.B * 0.114) > 128
                            ? System.Drawing.Color.Black : System.Drawing.Color.White;
        }

        private void GrpTipo(System.Windows.Forms.GroupBox grp, string titulo, int x, int y,
            System.Windows.Forms.Label lblF, System.Windows.Forms.ComboBox cmb,
            System.Windows.Forms.Label lblC, System.Windows.Forms.Button btn,
            decimal tamDef, System.Drawing.Color colorDef)
        {
            // Obtener los NUD correspondientes según el grupo
            System.Windows.Forms.NumericUpDown nud;
            System.Windows.Forms.Label lblS;
            if      (grp == grpH1)      { nud = nudH1Size;       lblS = lblH1Size; }
            else if (grp == grpH2)      { nud = nudH2Size;       lblS = lblH2Size; }
            else if (grp == grpH3)      { nud = nudH3Size;       lblS = lblH3Size; }
            else if (grp == grpH4)      { nud = nudH4Size;       lblS = lblH4Size; }
            else if (grp == grpBody)    { nud = nudBodySize;     lblS = lblBodySize; }
            else                        { nud = nudPageNumSize;  lblS = lblPageNumSize; }

            grp.Text = titulo; grp.Location = P(x, y); grp.Size = S(970, 68);
            Set(lblF, "Fuente:", 8, 28, 54, System.Drawing.ContentAlignment.MiddleRight);
            cmb.Location = P(66, 26); cmb.Size = S(240, 22);
            cmb.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            Set(lblS, "Tamaño (pt):", 316, 28, 90, System.Drawing.ContentAlignment.MiddleRight);
            Nud(nud, 6m, 96m, tamDef, 1); nud.Location = P(410, 26); nud.Size = S(68, 22);
            Set(lblC, "Color:", 490, 28, 46, System.Drawing.ContentAlignment.MiddleRight);
            Btn(btn, "Elegir...", 540, 24, colorDef);
            grp.Controls.AddRange(new System.Windows.Forms.Control[] { lblF, cmb, lblS, nud, lblC, btn });
        }

        private static System.Windows.Forms.Label Hint(string txt)
        {
            return new System.Windows.Forms.Label
            {
                Text      = txt,
                ForeColor = System.Drawing.SystemColors.GrayText,
                Font      = new System.Drawing.Font("Segoe UI", 7.5f, System.Drawing.FontStyle.Italic),
                AutoSize  = false
            };
        }

        #endregion

        // ── Declaraciones ─────────────────────────────────────────────────────
        private System.Windows.Forms.TabControl   tabControl1;
        private System.Windows.Forms.TabPage      tabPagina, tabTipografia, tabEncabezado, tabEstilos, tabEstructura;
        private System.Windows.Forms.Panel        pnlBottom;

        // Tab 1
        private System.Windows.Forms.GroupBox      grpPapel, grpMargenes;
        private System.Windows.Forms.Label         lblPaperSize;
        private System.Windows.Forms.ComboBox      cmbPaperSize;
        private System.Windows.Forms.Panel         pnlCustomPaper;
        private System.Windows.Forms.Label         lblCustomWidth, lblCustomHeight;
        private System.Windows.Forms.NumericUpDown nudCustomWidth, nudCustomHeight;
        private System.Windows.Forms.Label         lblMarginTop, lblMarginBottom, lblMarginLeft, lblMarginRight;
        private System.Windows.Forms.NumericUpDown nudMarginTop, nudMarginBottom, nudMarginLeft, nudMarginRight;

        // Tab 2
        private System.Windows.Forms.GroupBox      grpH1, grpH2, grpH3, grpH4, grpBody, grpPageNum;
        private System.Windows.Forms.Label         lblH1Font, lblH1Size, lblH1Color;
        private System.Windows.Forms.Label         lblH2Font, lblH2Size, lblH2Color;
        private System.Windows.Forms.Label         lblH3Font, lblH3Size, lblH3Color;
        private System.Windows.Forms.Label         lblH4Font, lblH4Size, lblH4Color;
        private System.Windows.Forms.Label         lblBodyFont, lblBodySize, lblBodyColor;
        private System.Windows.Forms.Label         lblPageNumFont, lblPageNumSize, lblPageNumColor;
        private System.Windows.Forms.ComboBox      cmbH1Font, cmbH2Font, cmbH3Font, cmbH4Font, cmbBodyFont, cmbPageNumFont;
        private System.Windows.Forms.NumericUpDown nudH1Size, nudH2Size, nudH3Size, nudH4Size, nudBodySize, nudPageNumSize;
        private System.Windows.Forms.Button        btnH1Color, btnH2Color, btnH3Color, btnH4Color, btnBodyColor, btnPageNumColor;
        private System.Windows.Forms.Label         lblH2Indent, lblH3Indent, lblH4Indent;
        private System.Windows.Forms.NumericUpDown nudH2Indent, nudH3Indent, nudH4Indent;

        // Tab 3
        private System.Windows.Forms.GroupBox    grpNumPos, grpHdrContent;
        private System.Windows.Forms.RadioButton rbFooter, rbHeader;
        private System.Windows.Forms.CheckBox    chkIncludeChapter, chkIncludeSubtitle;

        // Tab 4
        private System.Windows.Forms.GroupBox      grpDropCap, grpSubLine, grpParrafo;
        private System.Windows.Forms.CheckBox      chkDropCap, chkSubtitleLine;
        private System.Windows.Forms.Label         lblDCFont, lblDCColor, lblDCPos;
        private System.Windows.Forms.ComboBox      cmbDropCapFont, cmbDropCapPos;
        private System.Windows.Forms.Button        btnDropCapColor;
        private System.Windows.Forms.Label         lblLineWeight, lblLineColor;
        private System.Windows.Forms.NumericUpDown nudLineWeight;
        private System.Windows.Forms.Button        btnLineColor;
        private System.Windows.Forms.Label         lblParaLeft, lblParaRight, lblParaBefore, lblParaAfter, lblParaIndent;
        private System.Windows.Forms.NumericUpDown nudParaLeft, nudParaRight, nudParaBefore, nudParaAfter, nudParaIndent;
        private System.Windows.Forms.Label         lblLineSpacing, lblLineSpacingAt;
        private System.Windows.Forms.ComboBox      cmbLineSpacing;
        private System.Windows.Forms.NumericUpDown nudLineSpacingAt;

        // Tab 5
        private System.Windows.Forms.GroupBox      grpPaginacion, grpCapBox, grpCapOpts, grpContent, grpHeadings;
        private System.Windows.Forms.Label         lblTotalPages, lblRomanPages, lblHiddenPages, lblChapters;
        private System.Windows.Forms.NumericUpDown nudTotalPages, nudRomanPages, nudHiddenPages, nudChapters;
        private System.Windows.Forms.CheckBox      chkChapterSingleLine, chkChapterIntroPage;
        private System.Windows.Forms.CheckBox      chkLoremIpsum, chkTOC, chkTocFromBeginning;
        private System.Windows.Forms.Label         lblHeadingLevels;
        private System.Windows.Forms.NumericUpDown nudHeadingLevels;
        private System.Windows.Forms.Label         lblTocLevels;
        private System.Windows.Forms.NumericUpDown nudTocLevels;

        // Panel inferior
        private System.Windows.Forms.Label       lblRuta, lblStatus;
        private System.Windows.Forms.TextBox     txtOutputPath;
        private System.Windows.Forms.Button      btnBrowse, btnGenerate;
        private System.Windows.Forms.ProgressBar progressBar1;
    }
}
