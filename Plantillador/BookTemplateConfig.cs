using System.Drawing;
using Microsoft.Office.Interop.Word;

namespace Plantillador
{
    /// <summary>
    /// Contiene todos los parámetros de configuración para la plantilla del libro.
    /// </summary>
    public class BookTemplateConfig
    {
        // ── PÁGINA ─────────────────────────────────────────────────────────────
        public bool        UseCustomPaperSize    { get; set; } = false;
        public WdPaperSize PaperSize             { get; set; } = WdPaperSize.wdPaperA4;
        public float       CustomPaperWidthCm    { get; set; } = 21.0f;
        public float       CustomPaperHeightCm   { get; set; } = 29.7f;
        public float       MarginTopCm           { get; set; } = 2.5f;
        public float       MarginBottomCm        { get; set; } = 2.5f;
        public float       MarginLeftCm          { get; set; } = 3.0f;
        public float       MarginRightCm         { get; set; } = 2.0f;

        // ── TIPOGRAFÍA: TÍTULO DE CAPÍTULO (H1) ────────────────────────────────
        public string ChapterTitleFont  { get; set; } = "Times New Roman";
        public float  ChapterTitleSize  { get; set; } = 22f;
        public Color  ChapterTitleColor { get; set; } = Color.FromArgb(31, 73, 125);

        // ── TIPOGRAFÍA: SUBTÍTULO (H2) ─────────────────────────────────────────
        public string SubtitleFont        { get; set; } = "Times New Roman";
        public float  SubtitleSize        { get; set; } = 16f;
        public Color  SubtitleColor       { get; set; } = Color.FromArgb(68, 114, 196);
        public float  H2LeftIndentCm      { get; set; } = 0f;

        // ── TIPOGRAFÍA: H3 ─────────────────────────────────────────────────────
        public string H3Font              { get; set; } = "Times New Roman";
        public float  H3Size              { get; set; } = 14f;
        public Color  H3Color             { get; set; } = Color.FromArgb(31, 73, 125);
        public float  H3LeftIndentCm      { get; set; } = 0f;

        // ── TIPOGRAFÍA: H4 ─────────────────────────────────────────────────────
        public string H4Font              { get; set; } = "Times New Roman";
        public float  H4Size              { get; set; } = 12f;
        public Color  H4Color             { get; set; } = Color.Black;
        public float  H4LeftIndentCm      { get; set; } = 0f;

        // ── TIPOGRAFÍA: PÁRRAFO NORMAL ─────────────────────────────────────────
        public string BodyFont  { get; set; } = "Times New Roman";
        public float  BodySize  { get; set; } = 12f;
        public Color  BodyColor { get; set; } = Color.Black;

        // ── TIPOGRAFÍA: NUMERACIÓN DE PÁGINAS ──────────────────────────────────
        public string PageNumFont  { get; set; } = "Times New Roman";
        public float  PageNumSize  { get; set; } = 10f;
        public Color  PageNumColor { get; set; } = Color.Black;

        // ── ENCABEZADO / PIE ───────────────────────────────────────────────────
        /// <summary>true = número en encabezado; false = número en pie de página.</summary>
        public bool PageNumInHeader             { get; set; } = false;
        public bool IncludeChapterTitleInHeader { get; set; } = true;
        public bool IncludeSubtitleInHeader     { get; set; } = false;

        // ── LETRA CAPITAL ──────────────────────────────────────────────────────
        public bool   UseDropCap      { get; set; } = false;
        public string DropCapFont     { get; set; } = "Times New Roman";
        public Color  DropCapColor    { get; set; } = Color.FromArgb(31, 73, 125);
        /// <summary>true = en margen; false = en texto.</summary>
        public bool   DropCapInMargin { get; set; } = false;

        // ── LÍNEA DEBAJO DEL SUBTÍTULO ─────────────────────────────────────────
        public bool  SubtitleHasLine      { get; set; } = false;
        public float SubtitleLineWeightPt { get; set; } = 1.0f;
        public Color SubtitleLineColor    { get; set; } = Color.Black;

        // ── PÁRRAFO ────────────────────────────────────────────────────────────
        public float ParagraphMarginLeftCm      { get; set; } = 0f;
        public float ParagraphMarginRightCm     { get; set; } = 0f;
        public float ParagraphSpaceBefore       { get; set; } = 0f;
        public float ParagraphSpaceAfter        { get; set; } = 0f;
        /// <summary>Sangría primera línea en cm. 0 = sin sangría especial.</summary>
        public float ParagraphFirstLineIndentCm { get; set; } = 1.25f;
        /// <summary>Regla de interlineado: Single, 1pt5, Double, Multiple.</summary>
        public WdLineSpacing ParagraphLineSpacingRule { get; set; } = WdLineSpacing.wdLineSpaceMultiple;
        /// <summary>
        /// Para Múltiple: número de líneas (ej: 1.15).
        /// Para Exacto/Mínimo: puntos tipográficos.
        /// Ignorado para Sencillo, 1.5 y Doble.
        /// </summary>
        public float ParagraphLineSpacingAt { get; set; } = 1.15f;

        // ── CAPÍTULOS ──────────────────────────────────────────────────────────
        /// <summary>Pone "Capítulo N: Título" en una sola línea (H1).</summary>
        public bool ChapterTitleOnSingleLine { get; set; } = false;
        /// <summary>Inserta una página de introducción al inicio de cada capítulo.</summary>
        public bool ChapterHasIntroPage      { get; set; } = false;

        // ── NIVELES DE TÍTULOS ─────────────────────────────────────────────────
        /// <summary>Número de niveles de título generados (2 = H1+H2, 3 = +H3, 4 = +H4).</summary>
        public int HeadingLevels { get; set; } = 2;

        /// <summary>
        /// Número de niveles mostrados en la Tabla de Contenido.
        /// Puede ser menor que HeadingLevels (ej: generar H1-H3 pero el índice solo muestra H1-H2).
        /// </summary>
        public int TocLevels { get; set; } = 2;

        // ── ESTRUCTURA ─────────────────────────────────────────────────────────
        public int  TotalContentPages  { get; set; } = 100;
        public int  RomanNumeralPages  { get; set; } = 8;
        public int  HiddenNumberPages  { get; set; } = 3;
        public int  NumberOfChapters   { get; set; } = 5;
        public bool GenerateLoremIpsum { get; set; } = true;
        public bool GenerateTableOfContents { get; set; } = true;
        /// <summary>
        /// false = el índice solo incluye capítulos (H1 con nivel de esquema);
        /// true  = el índice incluye también páginas preliminares.
        /// </summary>
        public bool TocIncludesPreliminaryPages { get; set; } = false;
    }
}
