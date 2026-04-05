using System;
using System.Drawing;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;

namespace Plantillador
{
    /// <summary>
    /// Encapsula toda la lógica de creación del documento Word.
    /// Separa la interacción COM de la interfaz gráfica.
    /// </summary>
    public class WordTemplateGenerator
    {
        // ── Nombres de estilos personalizados ─────────────────────────────────
        private const string ESTILO_H1        = "LibroH1";
        private const string ESTILO_H1_PREL   = "LibroH1Preliminar"; // sin nivel de esquema
        private const string ESTILO_H2        = "LibroH2";
        private const string ESTILO_H3        = "LibroH3";
        private const string ESTILO_H4        = "LibroH4";
        private const string ESTILO_CUERPO    = "LibroCuerpo";
        private const string ESTILO_CENTRADO  = "LibroCentrado";

        // ── Texto Lorem Ipsum ─────────────────────────────────────────────────
        private static readonly string[] LOREM =
        {
            "Lorem ipsum dolor sit amet, consectetur adipiscing elit. Sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.",
            "Duis aute irure dolor in reprehenderit in voluptate velit esse cillum dolore eu fugiat nulla pariatur. Excepteur sint occaecat cupidatat non proident, sunt in culpa qui officia deserunt mollit anim id est laborum.",
            "Sed ut perspiciatis unde omnis iste natus error sit voluptatem accusantium doloremque laudantium, totam rem aperiam eaque ipsa quae ab illo inventore veritatis et quasi architecto beatae vitae dicta sunt explicabo.",
            "Nemo enim ipsam voluptatem quia voluptas sit aspernatur aut odit aut fugit, sed quia consequuntur magni dolores eos qui ratione voluptatem sequi nesciunt. Neque porro quisquam est qui dolorem ipsum quia dolor sit amet.",
            "At vero eos et accusamus et iusto odio dignissimos ducimus qui blanditiis praesentium voluptatum deleniti atque corrupti quos dolores et quas molestias excepturi sint occaecati cupiditate non provident.",
            "Nam libero tempore cum soluta nobis est eligendi optio cumque nihil impedit quo minus id quod maxime placeat facere possimus, omnis voluptas assumenda est, omnis dolor repellendus.",
            "Temporibus autem quibusdam et aut officiis debitis aut rerum necessitatibus saepe eveniet ut et voluptates repudiandae sint et molestiae non recusandae. Itaque earum rerum hic tenetur a sapiente delectus.",
            "Quis autem vel eum iure reprehenderit qui in ea voluptate velit esse quam nihil molestiae consequatur, vel illum qui dolorem eum fugiat quo voluptas nulla pariatur? Ut enim ad minima veniam.",
        };

        // ── Campos privados ───────────────────────────────────────────────────
        private readonly BookTemplateConfig _cfg;
        private Application _app;
        private Document    _doc;

        public WordTemplateGenerator(BookTemplateConfig config)
        {
            _cfg = config ?? throw new ArgumentNullException(nameof(config));
        }

        // ═══════════════════════════════════════════════════════════════════════
        // MÉTODO PÚBLICO
        // ═══════════════════════════════════════════════════════════════════════
        public void Generar(string rutaSalida, IProgress<string> progreso = null)
        {
            try
            {
                Rep(progreso, "Iniciando Microsoft Word...");
                IniciarWord();

                Rep(progreso, "Configurando página y márgenes...");
                ConfigurarPagina();

                Rep(progreso, "Creando estilos personalizados...");
                CrearEstilos();

                Rep(progreso, "Generando contenido del documento...");
                GenerarContenido(progreso);

                Rep(progreso, "Configurando encabezados y pies de página...");
                ConfigurarEncabezadosPies();

                if (_cfg.GenerateTableOfContents)
                {
                    Rep(progreso, "Actualizando tabla de contenido...");
                    ActualizarTOC();
                }

                Rep(progreso, "Guardando documento...");
                _doc.SaveAs2(rutaSalida, WdSaveFormat.wdFormatDocumentDefault);
                Rep(progreso, "✓ Documento generado correctamente.");
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    $"Error con Microsoft Word (0x{ex.ErrorCode:X8}).\n" +
                    "Verifique que Microsoft Word esté instalado.\n\n" + ex.Message, ex);
            }
            finally { LiberarRecursos(); }
        }

        // ═══════════════════════════════════════════════════════════════════════
        // INICIALIZACIÓN Y PÁGINA
        // ═══════════════════════════════════════════════════════════════════════
        private void IniciarWord()
        {
            _app = new Application { Visible = false, ScreenUpdating = false,
                                     DisplayAlerts = WdAlertLevel.wdAlertsNone };
            _doc = _app.Documents.Add();
        }

        private void ConfigurarPagina()
        {
            PageSetup ps = _doc.Sections[1].PageSetup;
            try
            {
                if (_cfg.UseCustomPaperSize)
                {
                    ps.PaperSize  = WdPaperSize.wdPaperCustom;
                    ps.PageWidth  = CmPts(_cfg.CustomPaperWidthCm);
                    ps.PageHeight = CmPts(_cfg.CustomPaperHeightCm);
                }
                else
                {
                    ps.PaperSize = _cfg.PaperSize;
                }
                ps.TopMargin    = CmPts(_cfg.MarginTopCm);
                ps.BottomMargin = CmPts(_cfg.MarginBottomCm);
                ps.LeftMargin   = CmPts(_cfg.MarginLeftCm);
                ps.RightMargin  = CmPts(_cfg.MarginRightCm);
            }
            finally { Lib(ps); }
        }

        // ═══════════════════════════════════════════════════════════════════════
        // ESTILOS PERSONALIZADOS
        // ═══════════════════════════════════════════════════════════════════════
        private void CrearEstilos()
        {
            CrearH1(ESTILO_H1,     WdOutlineLevel.wdOutlineLevel1);     // capítulos → en TOC
            CrearH1(ESTILO_H1_PREL, WdOutlineLevel.wdOutlineLevelBodyText); // prel. → fuera del TOC
            CrearH2();
            if (_cfg.HeadingLevels >= 3) CrearHn(ESTILO_H3, WdBuiltinStyle.wdStyleHeading3,
                WdOutlineLevel.wdOutlineLevel3, _cfg.H3Font, _cfg.H3Size, _cfg.H3Color, _cfg.H3LeftIndentCm);
            if (_cfg.HeadingLevels >= 4) CrearHn(ESTILO_H4, WdBuiltinStyle.wdStyleHeading4,
                WdOutlineLevel.wdOutlineLevel4, _cfg.H4Font, _cfg.H4Size, _cfg.H4Color, _cfg.H4LeftIndentCm);
            CrearCuerpo();
            CrearCentrado();
        }

        private void CrearH1(string nombre, WdOutlineLevel nivel)
        {
            Style s = GetOrCreate(nombre, WdStyleType.wdStyleTypeParagraph, WdBuiltinStyle.wdStyleHeading1);
            try
            {
                SetFont(s.Font, _cfg.ChapterTitleFont, _cfg.ChapterTitleSize, _cfg.ChapterTitleColor, bold: true);
                ParagraphFormat pf = s.ParagraphFormat;
                try
                {
                    pf.OutlineLevel    = nivel;
                    pf.SpaceBefore     = 24f;
                    pf.SpaceAfter      = 12f;
                    pf.KeepWithNext    = -1;
                    pf.PageBreakBefore = -1;
                }
                finally { Lib(pf); }
            }
            finally { Lib(s); }
        }

        private void CrearH2()
        {
            Style s = GetOrCreate(ESTILO_H2, WdStyleType.wdStyleTypeParagraph, WdBuiltinStyle.wdStyleHeading2);
            try
            {
                SetFont(s.Font, _cfg.SubtitleFont, _cfg.SubtitleSize, _cfg.SubtitleColor, bold: true, italic: false);
                ParagraphFormat pf = s.ParagraphFormat;
                try
                {
                    pf.OutlineLevel = WdOutlineLevel.wdOutlineLevel2;
                    pf.SpaceBefore  = 14f;
                    pf.SpaceAfter   = 6f;
                    pf.KeepWithNext = -1;
                    pf.LeftIndent   = CmPts(_cfg.H2LeftIndentCm);

                    if (_cfg.SubtitleHasLine)
                    {
                        Borders borders = pf.Borders;
                        try
                        {
                            Border b = borders[WdBorderType.wdBorderBottom];
                            try
                            {
                                b.LineStyle = WdLineStyle.wdLineStyleSingle;
                                b.LineWidth = PtLineWidth(_cfg.SubtitleLineWeightPt);
                                b.Color     = RgbWd(_cfg.SubtitleLineColor);
                            }
                            finally { Lib(b); }
                            borders.DistanceFromBottom = 4;
                        }
                        finally { Lib(borders); }
                    }
                }
                finally { Lib(pf); }
            }
            finally { Lib(s); }
        }

        private void CrearHn(string nombre, WdBuiltinStyle baseStyle,
            WdOutlineLevel nivel, string fuente, float tamaño, Color color,
            float sangriaIzqCm = 0f)
        {
            Style s = GetOrCreate(nombre, WdStyleType.wdStyleTypeParagraph, baseStyle);
            try
            {
                SetFont(s.Font, fuente, tamaño, color, bold: true, italic: false);
                ParagraphFormat pf = s.ParagraphFormat;
                try
                {
                    pf.OutlineLevel = nivel;
                    pf.SpaceBefore  = 10f;
                    pf.SpaceAfter   = 4f;
                    pf.KeepWithNext = -1;
                    pf.LeftIndent   = CmPts(sangriaIzqCm);
                }
                finally { Lib(pf); }
            }
            finally { Lib(s); }
        }

        private void CrearCuerpo()
        {
            Style s = GetOrCreate(ESTILO_CUERPO, WdStyleType.wdStyleTypeParagraph, WdBuiltinStyle.wdStyleNormal);
            try
            {
                SetFont(s.Font, _cfg.BodyFont, _cfg.BodySize, _cfg.BodyColor, bold: false);
                ParagraphFormat pf = s.ParagraphFormat;
                try
                {
                    pf.Alignment       = WdParagraphAlignment.wdAlignParagraphJustify;
                    pf.FirstLineIndent = _cfg.ParagraphFirstLineIndentCm > 0 ? CmPts(_cfg.ParagraphFirstLineIndentCm) : 0f;
                    pf.LeftIndent      = CmPts(_cfg.ParagraphMarginLeftCm);
                    pf.RightIndent     = CmPts(_cfg.ParagraphMarginRightCm);
                    pf.SpaceBefore     = _cfg.ParagraphSpaceBefore;
                    pf.SpaceAfter      = _cfg.ParagraphSpaceAfter;
                    pf.LineSpacingRule = _cfg.ParagraphLineSpacingRule;
                    if (_cfg.ParagraphLineSpacingRule == WdLineSpacing.wdLineSpaceMultiple)
                        pf.LineSpacing = _cfg.ParagraphLineSpacingAt * 12f; // líneas → puntos (12 pt = 1 línea)
                    pf.OutlineLevel    = WdOutlineLevel.wdOutlineLevelBodyText;
                }
                finally { Lib(pf); }
            }
            finally { Lib(s); }
        }

        private void CrearCentrado()
        {
            Style s = GetOrCreate(ESTILO_CENTRADO, WdStyleType.wdStyleTypeParagraph, WdBuiltinStyle.wdStyleNormal);
            try
            {
                SetFont(s.Font, _cfg.BodyFont, _cfg.BodySize, _cfg.BodyColor, bold: false);
                ParagraphFormat pf = s.ParagraphFormat;
                try { pf.Alignment = WdParagraphAlignment.wdAlignParagraphCenter; }
                finally { Lib(pf); }
            }
            finally { Lib(s); }
        }

        // ── Helpers de estilo ─────────────────────────────────────────────────
        private Style GetOrCreate(string nombre, WdStyleType tipo, WdBuiltinStyle baseStyle)
        {
            Style s;
            try { s = _doc.Styles[nombre]; }
            catch (COMException)
            {
                s = _doc.Styles.Add(nombre, tipo);
                Style sBase = _doc.Styles[baseStyle];
                try { object bs = sBase; s.set_BaseStyle(ref bs); }
                finally { Lib(sBase); }
            }
            return s;
        }

        private void SetFont(Microsoft.Office.Interop.Word.Font f,
            string nombre, float tamaño, Color color, bool bold, bool italic = false)
        {
            try
            {
                f.Name   = nombre;
                f.Size   = tamaño;
                f.Color  = RgbWd(color);
                f.Bold   = bold   ? -1 : 0;
                f.Italic = italic ? -1 : 0;
            }
            finally { Lib(f); }
        }

        // ═══════════════════════════════════════════════════════════════════════
        // GENERACIÓN DE CONTENIDO
        // ═══════════════════════════════════════════════════════════════════════
        private void GenerarContenido(IProgress<string> progreso)
        {
            Selection sel = _app.Selection;
            try
            {
                sel.HomeKey(WdUnits.wdStory);

                // SECCIÓN 1: portada, derechos, dedicatoria (sin números)
                GenerarSeccion1(sel);

                // SECCIÓN 2: páginas romanas (prefacio, índice)
                sel.InsertBreak(WdBreakType.wdSectionBreakNextPage);
                Rep(progreso, "Generando páginas preliminares (romanos)...");
                GenerarSeccion2(sel);

                // SECCIÓN 3+: capítulos (arábigos)
                sel.InsertBreak(WdBreakType.wdSectionBreakNextPage);
                for (int i = 1; i <= _cfg.NumberOfChapters; i++)
                {
                    Rep(progreso, $"Generando Capítulo {i} de {_cfg.NumberOfChapters}...");
                    GenerarCapitulo(sel, i);
                    if (i < _cfg.NumberOfChapters)
                        sel.InsertBreak(WdBreakType.wdSectionBreakNextPage);
                }
            }
            finally { Lib(sel); }
        }

        // ── Sección 1: portada, derechos, dedicatoria ─────────────────────────
        private void GenerarSeccion1(Selection sel)
        {
            // Página de título
            Estilo(sel, ESTILO_CENTRADO);
            for (int i = 0; i < 7; i++) sel.TypeParagraph();
            Estilo(sel, ESTILO_H1_PREL);
            sel.TypeText("TÍTULO DEL LIBRO");
            sel.TypeParagraph();
            Estilo(sel, ESTILO_H2);
            sel.TypeText("Subtítulo descriptivo del libro");
            sel.TypeParagraph();
            Estilo(sel, ESTILO_CENTRADO);
            for (int i = 0; i < 8; i++) sel.TypeParagraph();
            sel.TypeText("Nombre del Autor");
            sel.TypeParagraph();
            sel.TypeText("Editorial · " + DateTime.Now.Year);
            sel.TypeParagraph();

            // Página de derechos
            sel.InsertBreak(WdBreakType.wdPageBreak);
            Estilo(sel, ESTILO_CUERPO);
            sel.TypeText("© " + DateTime.Now.Year + " Nombre del Autor. Todos los derechos reservados.");
            sel.TypeParagraph(); sel.TypeParagraph();
            sel.TypeText("Ninguna parte de esta publicación puede ser reproducida, distribuida o transmitida " +
                "de ninguna forma sin el permiso previo por escrito del editor.");
            sel.TypeParagraph(); sel.TypeParagraph();
            sel.TypeText("Primera edición: [Mes], " + DateTime.Now.Year);
            sel.TypeParagraph();
            sel.TypeText("ISBN: 978-0-000-00000-0");
            sel.TypeParagraph();

            // Página de dedicatoria
            sel.InsertBreak(WdBreakType.wdPageBreak);
            Estilo(sel, ESTILO_CENTRADO);
            for (int i = 0; i < 10; i++) sel.TypeParagraph();
            sel.TypeText("A [Nombre],"); sel.TypeParagraph();
            sel.TypeText("por [razón de la dedicatoria]."); sel.TypeParagraph();

            // Páginas adicionales si HiddenNumberPages > 3
            for (int p = 3; p < _cfg.HiddenNumberPages; p++)
            {
                sel.InsertBreak(WdBreakType.wdPageBreak);
                Estilo(sel, ESTILO_CUERPO); sel.TypeParagraph();
            }
        }

        // ── Sección 2: TOC + Prefacio ─────────────────────────────────────────
        private void GenerarSeccion2(Selection sel)
        {
            // Estilo del título para la sección 2
            // Si TocIncludesPreliminaryPages = true → usa H1 (aparece en el índice)
            // Si false → usa H1_PREL (no aparece en el índice)
            string estiloTitPrel = _cfg.TocIncludesPreliminaryPages ? ESTILO_H1 : ESTILO_H1_PREL;

            if (_cfg.GenerateTableOfContents)
            {
                Estilo(sel, estiloTitPrel);
                sel.TypeText("Índice de Contenido");
                sel.TypeParagraph();
                Estilo(sel, ESTILO_CUERPO);

                Range tocRng = sel.Range;
                try
                {
                    tocRng.Collapse(WdCollapseDirection.wdCollapseStart);
                    _doc.TablesOfContents.Add(
                        Range: tocRng, UseHeadingStyles: true,
                        UpperHeadingLevel: 1, LowerHeadingLevel: _cfg.TocLevels,
                        UseHyperlinks: true, HidePageNumbersInWeb: false,
                        UseOutlineLevels: true);
                }
                finally { Lib(tocRng); }

                sel.EndKey(WdUnits.wdStory);
                sel.TypeParagraph();
                sel.InsertBreak(WdBreakType.wdPageBreak);
            }

            // Prefacio
            Estilo(sel, estiloTitPrel);
            sel.TypeText("Prefacio");
            sel.TypeParagraph();
            LoremParrafos(sel, 4);

            // Relleno para completar páginas romanas
            int relleno = Math.Max(0, (_cfg.RomanNumeralPages - _cfg.HiddenNumberPages) - 2);
            for (int p = 0; p < relleno; p++)
            {
                sel.InsertBreak(WdBreakType.wdPageBreak);
                Estilo(sel, ESTILO_H2);
                sel.TypeText($"Sección {p + 1}"); sel.TypeParagraph();
                LoremParrafos(sel, 3);
            }
        }

        // ── Capítulo ──────────────────────────────────────────────────────────
        private void GenerarCapitulo(Selection sel, int numero)
        {
            int    subsCount      = _cfg.HeadingLevels >= 3 ? 3 : 3;
            string chapterTitle   = $"Título descriptivo del capítulo {numero}";
            string[] subtitulos   = new string[subsCount];
            for (int i = 0; i < subsCount; i++)
                subtitulos[i] = $"{numero}.{i + 1} Subtítulo de sección";

            // Página de introducción del capítulo (opcional)
            if (_cfg.ChapterHasIntroPage)
            {
                GenerarPaginaIntroCapitulo(sel, numero, chapterTitle, subtitulos);
                sel.InsertBreak(WdBreakType.wdPageBreak);
            }

            // Título del capítulo
            Estilo(sel, ESTILO_H1);
            if (_cfg.ChapterTitleOnSingleLine)
            {
                sel.TypeText($"Capítulo {numero}: {chapterTitle}");
            }
            else
            {
                sel.TypeText($"Capítulo {numero}");
                sel.TypeParagraph();
                Estilo(sel, ESTILO_H2);
                sel.TypeText(chapterTitle);
            }
            sel.TypeParagraph();

            // Primer párrafo + letra capital
            Estilo(sel, ESTILO_CUERPO);
            sel.TypeText(_cfg.GenerateLoremIpsum ? LOREM[0] : "[Primer párrafo del capítulo.]");
            sel.TypeParagraph();
            if (_cfg.UseDropCap) AplicarLetraCapital();

            // Subsecciones
            for (int sub = 1; sub <= subsCount; sub++)
            {
                LoremParrafos(sel, 2);

                Estilo(sel, ESTILO_H2);
                sel.TypeText(subtitulos[sub - 1]);
                sel.TypeParagraph();

                if (_cfg.HeadingLevels >= 3)
                {
                    LoremParrafos(sel, 2);
                    Estilo(sel, ESTILO_H3);
                    sel.TypeText($"{numero}.{sub}.1 Subsección de tercer nivel");
                    sel.TypeParagraph();

                    if (_cfg.HeadingLevels >= 4)
                    {
                        LoremParrafos(sel, 1);
                        Estilo(sel, ESTILO_H4);
                        sel.TypeText($"{numero}.{sub}.1.1 Subsección de cuarto nivel");
                        sel.TypeParagraph();
                    }
                }
                LoremParrafos(sel, 3);
            }
            LoremParrafos(sel, 2);
        }

        // ── Página de introducción del capítulo ───────────────────────────────
        private void GenerarPaginaIntroCapitulo(Selection sel, int numero,
            string titulo, string[] subtitulos)
        {
            // Calcular dimensiones de contenido de la página
            float pageW   = _cfg.UseCustomPaperSize ? CmPts(_cfg.CustomPaperWidthCm)  : PaperW(_cfg.PaperSize);
            float pageH   = _cfg.UseCustomPaperSize ? CmPts(_cfg.CustomPaperHeightCm) : PaperH(_cfg.PaperSize);
            float contW   = pageW - CmPts(_cfg.MarginLeftCm) - CmPts(_cfg.MarginRightCm);
            float contH   = pageH - CmPts(_cfg.MarginTopCm)  - CmPts(_cfg.MarginBottomCm);
            float colIzqW = contW * 0.42f;
            float colDerW = contW * 0.58f;

            Range rngTbl = sel.Range;
            rngTbl.Collapse(WdCollapseDirection.wdCollapseEnd);

            Table tbl = _doc.Tables.Add(rngTbl, 1, 2,
                WdDefaultTableBehavior.wdWord9TableBehavior,
                WdAutoFitBehavior.wdAutoFitFixed);
            Lib(rngTbl);

            try
            {
                tbl.Borders.Enable = 0;

                // Altura de la fila = contenido de página
                Row fila = tbl.Rows[1];
                try { fila.HeightRule = WdRowHeightRule.wdRowHeightExactly; fila.Height = contH; }
                finally { Lib(fila); }

                // Anchos de columna
                Column col1 = tbl.Columns[1];
                try { col1.SetWidth(colIzqW, WdRulerStyle.wdAdjustNone); }
                finally { Lib(col1); }
                Column col2 = tbl.Columns[2];
                try { col2.SetWidth(colDerW, WdRulerStyle.wdAdjustNone); }
                finally { Lib(col2); }

                // Celda izquierda: título y lista de subtítulos
                Cell cIzq = tbl.Cell(1, 1);
                try
                {
                    cIzq.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                    Range r = cIzq.Range;
                    try
                    {
                        r.Collapse(WdCollapseDirection.wdCollapseStart);

                        // Número de capítulo (H1_PREL → sin nivel de esquema, no aparece en TOC)
                        r.Text = $"Capítulo {numero}";
                        AplicarEstiloParrafo(r, 1, ESTILO_H1_PREL);

                        // Título descriptivo (también H1_PREL para evitar entradas duplicadas en el índice)
                        r = cIzq.Range; r.Collapse(WdCollapseDirection.wdCollapseEnd);
                        r.InsertParagraphAfter(); r.Collapse(WdCollapseDirection.wdCollapseEnd);
                        r.Text = titulo;
                        AplicarEstiloParrafo(r, 1, ESTILO_H1_PREL);

                        // Separador
                        r = cIzq.Range; r.Collapse(WdCollapseDirection.wdCollapseEnd);
                        r.InsertParagraphAfter(); r.Collapse(WdCollapseDirection.wdCollapseEnd);
                        r.Text = "Contenido de este capítulo:";
                        AplicarEstiloParrafo(r, 1, ESTILO_CUERPO);
                        Microsoft.Office.Interop.Word.Font fSep = r.Font;
                        try { fSep.Bold = -1; } finally { Lib(fSep); }

                        // Subtítulos de segundo nivel con viñeta (ESTILO_CUERPO → sin nivel de esquema)
                        foreach (var sub in subtitulos)
                        {
                            r = cIzq.Range; r.Collapse(WdCollapseDirection.wdCollapseEnd);
                            r.InsertParagraphAfter(); r.Collapse(WdCollapseDirection.wdCollapseEnd);
                            r.Text = "▸  " + sub;
                            AplicarEstiloParrafo(r, 1, ESTILO_CUERPO);
                        }
                    }
                    finally { Lib(r); }
                }
                finally { Lib(cIzq); }

                // Celda derecha: fondo oscuro como placeholder de imagen
                Cell cDer = tbl.Cell(1, 2);
                try
                {
                    cDer.Shading.BackgroundPatternColor = (WdColor)RgbInt(Color.FromArgb(44, 62, 80));
                    Range r = cDer.Range;
                    try
                    {
                        r.Text = "\n\n\n\n\n[ IMAGEN ]";

                        // Forzar estilo de cuerpo en TODOS los párrafos de la celda para
                        // que ninguno tenga nivel de esquema y evitar entradas en el índice.
                        object stImg = ESTILO_CUERPO;
                        r.set_Style(ref stImg);

                        // Centrar el último párrafo (el que tiene el texto)
                        Paragraphs parasImg = r.Paragraphs;
                        try
                        {
                            Paragraph lastP = parasImg[parasImg.Count];
                            try { lastP.Alignment = WdParagraphAlignment.wdAlignParagraphCenter; }
                            finally { Lib(lastP); }
                        }
                        finally { Lib(parasImg); }

                        Microsoft.Office.Interop.Word.Font fImg = r.Font;
                        try { fImg.Color = (WdColor)RgbInt(Color.White); fImg.Size = 14f; fImg.Bold = -1; }
                        finally { Lib(fImg); }
                    }
                    finally { Lib(r); }
                }
                finally { Lib(cDer); }
            }
            finally { Lib(tbl); }

            // Mover cursor al final para continuar
            sel.EndKey(WdUnits.wdStory);
        }

        // ── Helpers de contenido ─────────────────────────────────────────────
        /// <summary>Aplica un estilo al párrafo N de un Range liberando el COM object.</summary>
        private static void AplicarEstiloParrafo(Range r, int idx, string estilo)
        {
            Paragraph para = r.Paragraphs[idx];
            try { object st = estilo; para.set_Style(ref st); }
            finally { Lib(para); }
        }

        // ── Lorem ipsum ───────────────────────────────────────────────────────
        private void LoremParrafos(Selection sel, int cantidad)
        {
            Estilo(sel, ESTILO_CUERPO);
            for (int i = 0; i < cantidad; i++)
            {
                sel.TypeText(_cfg.GenerateLoremIpsum
                    ? LOREM[i % LOREM.Length]
                    : $"[Párrafo {i + 1}. Reemplace con el texto del libro.]");
                sel.TypeParagraph();
            }
        }

        private static void Estilo(Selection sel, string nombre)
        {
            object st = nombre;
            sel.set_Style(ref st);
        }

        // ── Letra capital ─────────────────────────────────────────────────────
        private void AplicarLetraCapital()
        {
            // Buscar el último párrafo no vacío del documento
            Paragraph para = null;
            int n = _doc.Paragraphs.Count;
            for (int i = n; i >= 1; i--)
            {
                Paragraph p = _doc.Paragraphs[i];
                if (p.Range.Text.Trim('\r', '\n', ' ').Length > 0) { para = p; break; }
                Lib(p);
            }
            if (para == null) return;
            try
            {
                DropCap dc = para.DropCap;
                try
                {
                    dc.Position    = _cfg.DropCapInMargin ? WdDropPosition.wdDropMargin : WdDropPosition.wdDropNormal;
                    dc.LinesToDrop = 3;
                    dc.FontName    = _cfg.DropCapFont;
                    dc.DistanceFromText = CmPts(0.2f);
                }
                finally { Lib(dc); }

                Range rc = para.Range;
                try
                {
                    rc.SetRange(rc.Start, rc.Start + 1);
                    Microsoft.Office.Interop.Word.Font fc = rc.Font;
                    try { fc.Color = RgbWd(_cfg.DropCapColor); }
                    finally { Lib(fc); }
                }
                finally { Lib(rc); }
            }
            finally { Lib(para); }
        }

        // ═══════════════════════════════════════════════════════════════════════
        // ENCABEZADOS Y PIES DE PÁGINA
        // ═══════════════════════════════════════════════════════════════════════
        private void ConfigurarEncabezadosPies()
        {
            int total = _doc.Sections.Count;
            for (int i = 1; i <= total; i++)
            {
                Section sec = _doc.Sections[i];
                try
                {
                    // Activar páginas pares/impares distintas
                    PageSetup ps = sec.PageSetup;
                    try { ps.OddAndEvenPagesHeaderFooter = -1; }
                    finally { Lib(ps); }

                    if (i == 1)
                        SeccionSinNumeros(sec);
                    else if (i == 2)
                        SeccionConNumeros(sec, romano: true);
                    else
                        SeccionConNumeros(sec, romano: false);
                }
                finally { Lib(sec); }
            }
        }

        // ── Sección 1: establece metadatos romanos sin mostrar número ─────────
        private void SeccionSinNumeros(Section sec)
        {
            // Configurar el estilo de numeración (romano, inicio 1) en los pies
            // aunque NO se muestre ningún número. Esto es necesario para que
            // la sección 2 pueda "continuar" correctamente con romanos.
            foreach (WdHeaderFooterIndex idx in new[]
            {
                WdHeaderFooterIndex.wdHeaderFooterPrimary,
                WdHeaderFooterIndex.wdHeaderFooterEvenPages
            })
            {
                HeaderFooter ftr = sec.Footers[idx];
                try
                {
                    ftr.LinkToPrevious = false;
                    PageNumbers pn = ftr.PageNumbers;
                    try
                    {
                        pn.NumberStyle = WdPageNumberStyle.wdPageNumberStyleLowercaseRoman;
                        if (idx == WdHeaderFooterIndex.wdHeaderFooterPrimary)
                        {
                            pn.RestartNumberingAtSection = true;
                            pn.StartingNumber = 1;
                        }
                        // NO llamamos pn.Add() → sin número visible
                    }
                    finally { Lib(pn); }
                    ftr.Range.Text = "";
                }
                finally { Lib(ftr); }

                // Limpiar encabezado
                HeaderFooter hdr = sec.Headers[idx];
                try { hdr.LinkToPrevious = false; hdr.Range.Text = ""; }
                finally { Lib(hdr); }
            }
        }

        // ── Secciones con números (2 = romano, 3+ = arábigo) ──────────────────
        private void SeccionConNumeros(Section sec, bool romano)
        {
            WdPageNumberStyle numStyle = romano
                ? WdPageNumberStyle.wdPageNumberStyleLowercaseRoman
                : WdPageNumberStyle.wdPageNumberStyleArabic;
            bool restart  = !romano;          // la sección 3+ reinicia en 1
            int  startNum = romano ? _cfg.HiddenNumberPages + 1 : 1;

            ConfigurarParHF(sec, WdHeaderFooterIndex.wdHeaderFooterPrimary,
                numStyle, restart, startNum, esImpar: true);
            ConfigurarParHF(sec, WdHeaderFooterIndex.wdHeaderFooterEvenPages,
                numStyle, restart, startNum, esImpar: false);
        }

        /// <summary>
        /// Configura el par (encabezado + pie) de un índice (impar o par) para una sección.
        /// • El número de página va en el H/F definido por PageNumInHeader.
        /// • El título del capítulo siempre va en el encabezado (si está habilitado).
        /// </summary>
        private void ConfigurarParHF(Section sec, WdHeaderFooterIndex indice,
            WdPageNumberStyle numStyle, bool restart, int startNum, bool esImpar)
        {
            WdPageNumberAlignment alinNum = esImpar
                ? WdPageNumberAlignment.wdAlignPageNumberRight
                : WdPageNumberAlignment.wdAlignPageNumberLeft;

            if (_cfg.PageNumInHeader)
            {
                // ── Número en el encabezado ──────────────────────────────────
                HeaderFooter hdr = sec.Headers[indice];
                try
                {
                    hdr.LinkToPrevious = false;
                    hdr.Range.Text = "";

                    bool hayTit = _cfg.IncludeChapterTitleInHeader;
                    if (hayTit)
                    {
                        float aw = AnchoUtil(sec);
                        TabStops tabs = hdr.Range.Paragraphs[1].TabStops;
                        try { tabs.Add(aw, WdTabAlignment.wdAlignTabRight, WdTabLeader.wdTabLeaderSpaces); }
                        finally { Lib(tabs); }

                        if (esImpar)
                        {
                            // Impar: STYLEREF → TAB → número
                            Range r = hdr.Range;
                            try
                            {
                                r.Collapse(WdCollapseDirection.wdCollapseStart);
                                InsertStyleRef(r, ESTILO_H1);
                                r = hdr.Range; r.Collapse(WdCollapseDirection.wdCollapseEnd);
                                r.InsertAfter("\t"); r.Collapse(WdCollapseDirection.wdCollapseEnd);
                            }
                            finally { Lib(r); }
                        }
                        // Par: primero se añade el número, luego TAB + STYLEREF (ver abajo)
                    }

                    // Añadir campo {PAGE}
                    AgregarNumeroPagina(hdr, numStyle, restart, startNum, alinNum);

                    if (hayTit && !esImpar)
                    {
                        // Par: TAB + STYLEREF después del número
                        Range r = hdr.Range; r.Collapse(WdCollapseDirection.wdCollapseEnd);
                        try
                        {
                            r.InsertAfter("\t"); r.Collapse(WdCollapseDirection.wdCollapseEnd);
                            InsertStyleRef(r, ESTILO_H1);
                        }
                        finally { Lib(r); }
                    }

                    FormatearFuenteHF(hdr);
                }
                finally { Lib(hdr); }

                // Limpiar pie
                HeaderFooter ftr = sec.Footers[indice];
                try { ftr.LinkToPrevious = false; ftr.Range.Text = ""; }
                finally { Lib(ftr); }
            }
            else
            {
                // ── Número en el pie ─────────────────────────────────────────
                HeaderFooter ftr = sec.Footers[indice];
                try
                {
                    ftr.LinkToPrevious = false;
                    ftr.Range.Text = "";
                    AgregarNumeroPagina(ftr, numStyle, restart, startNum, alinNum);
                    FormatearFuenteHF(ftr);
                }
                finally { Lib(ftr); }

                // Encabezado con título del capítulo
                HeaderFooter hdr = sec.Headers[indice];
                try
                {
                    hdr.LinkToPrevious = false;
                    hdr.Range.Text = "";

                    if (_cfg.IncludeChapterTitleInHeader)
                    {
                        float aw = AnchoUtil(sec);
                        TabStops tabs = hdr.Range.Paragraphs[1].TabStops;
                        try { tabs.Add(aw, WdTabAlignment.wdAlignTabRight, WdTabLeader.wdTabLeaderSpaces); }
                        finally { Lib(tabs); }

                        Range r = hdr.Range;
                        try
                        {
                            r.Collapse(WdCollapseDirection.wdCollapseStart);
                            if (esImpar)
                            {
                                // Impar: STYLEREF a la izquierda
                                InsertStyleRef(r, ESTILO_H1);
                                if (_cfg.IncludeSubtitleInHeader)
                                {
                                    r = hdr.Range; r.Collapse(WdCollapseDirection.wdCollapseEnd);
                                    r.InsertAfter(" — "); r.Collapse(WdCollapseDirection.wdCollapseEnd);
                                    InsertStyleRef(r, ESTILO_H2);
                                }
                            }
                            else
                            {
                                // Par: STYLEREF a la derecha (TAB + STYLEREF)
                                r.InsertAfter("\t"); r.Collapse(WdCollapseDirection.wdCollapseEnd);
                                InsertStyleRef(r, ESTILO_H1);
                            }
                        }
                        finally { Lib(r); }

                        FormatearFuenteHF(hdr);
                    }
                }
                finally { Lib(hdr); }
            }
        }

        // ── Helpers de encabezado/pie ─────────────────────────────────────────
        private void AgregarNumeroPagina(HeaderFooter hf,
            WdPageNumberStyle numStyle, bool restart, int startNum,
            WdPageNumberAlignment alineacion)
        {
            PageNumbers pn = hf.PageNumbers;
            try
            {
                pn.NumberStyle = numStyle;
                pn.RestartNumberingAtSection = restart;
                if (restart) pn.StartingNumber = startNum;
                pn.Add(alineacion, false);
            }
            finally { Lib(pn); }
        }

        private void FormatearFuenteHF(HeaderFooter hf)
        {
            Microsoft.Office.Interop.Word.Font fn = hf.Range.Font;
            try { fn.Name = _cfg.PageNumFont; fn.Size = _cfg.PageNumSize; fn.Color = RgbWd(_cfg.PageNumColor); }
            finally { Lib(fn); }
        }

        private void InsertStyleRef(Range rng, string estilo)
        {
            try { rng.Fields.Add(rng, WdFieldType.wdFieldStyleRef, $"\"{estilo}\"", false); }
            catch { /* ignorar si el estilo no existe en esa sección */ }
        }

        private float AnchoUtil(Section sec)
        {
            PageSetup ps = sec.PageSetup;
            try { return ps.PageWidth - ps.LeftMargin - ps.RightMargin; }
            finally { Lib(ps); }
        }

        private static void LimpiarHF(HeaderFooter hf)
        {
            try { hf.LinkToPrevious = false; hf.Range.Text = ""; }
            finally { Lib(hf); }
        }

        // ── Actualizar TOC ────────────────────────────────────────────────────
        private void ActualizarTOC()
        {
            if (_doc.TablesOfContents.Count > 0)
            {
                TableOfContents toc = _doc.TablesOfContents[1];
                try { toc.Update(); } finally { Lib(toc); }
            }
        }

        // ═══════════════════════════════════════════════════════════════════════
        // LIBERACIÓN DE RECURSOS COM
        // ═══════════════════════════════════════════════════════════════════════
        private void LiberarRecursos()
        {
            try { if (_doc != null) { _doc.Close(WdSaveOptions.wdDoNotSaveChanges); Lib(_doc); _doc = null; } } catch { }
            try { if (_app != null) { _app.Quit(WdSaveOptions.wdDoNotSaveChanges); Lib(_app); _app = null; } } catch { }
            GC.Collect(); GC.WaitForPendingFinalizers();
            GC.Collect(); GC.WaitForPendingFinalizers();
        }

        // ═══════════════════════════════════════════════════════════════════════
        // UTILIDADES
        // ═══════════════════════════════════════════════════════════════════════
        private static float CmPts(float cm) => cm * 28.3465f;

        // Convierte Color de System.Drawing a WdColor (Word usa R|G<<8|B<<16)
        private static WdColor RgbWd(Color c) => (WdColor)RgbInt(c);
        private static int     RgbInt(Color c) => c.R | (c.G << 8) | (c.B << 16);

        private static WdLineWidth PtLineWidth(float pt)
        {
            if (pt <= 0.5f)  return WdLineWidth.wdLineWidth050pt;
            if (pt <= 0.75f) return WdLineWidth.wdLineWidth075pt;
            if (pt <= 1.0f)  return WdLineWidth.wdLineWidth100pt;
            if (pt <= 1.5f)  return WdLineWidth.wdLineWidth150pt;
            if (pt <= 2.25f) return WdLineWidth.wdLineWidth225pt;
            if (pt <= 3.0f)  return WdLineWidth.wdLineWidth300pt;
            if (pt <= 4.5f)  return WdLineWidth.wdLineWidth450pt;
            return WdLineWidth.wdLineWidth600pt;
        }

        private static float PaperW(WdPaperSize p)
        {
            switch (p)
            {
                case WdPaperSize.wdPaperA5:        return CmPts(14.8f);
                case WdPaperSize.wdPaperB5:        return CmPts(17.6f);
                case WdPaperSize.wdPaperExecutive: return CmPts(18.41f);
                default: return CmPts(21.0f); // A4, Carta, Legal
            }
        }

        private static float PaperH(WdPaperSize p)
        {
            switch (p)
            {
                case WdPaperSize.wdPaperA4:        return CmPts(29.7f);
                case WdPaperSize.wdPaperLetter:    return CmPts(27.94f);
                case WdPaperSize.wdPaperLegal:     return CmPts(35.56f);
                case WdPaperSize.wdPaperA5:        return CmPts(21.0f);
                case WdPaperSize.wdPaperB5:        return CmPts(25.0f);
                case WdPaperSize.wdPaperExecutive: return CmPts(26.67f);
                default: return CmPts(29.7f);
            }
        }

        private static void Lib(object o)
        {
            if (o != null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o);
        }

        private static void Rep(IProgress<string> p, string m) => p?.Report(m);
    }
}
