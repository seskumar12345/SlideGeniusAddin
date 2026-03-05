namespace SlideGeniusAddin.Models;

/// <summary>
/// Full analysis result returned to the Office task pane.
/// </summary>
public class AnalysisResult
{
    public string Topic           { get; set; } = string.Empty;
    public string Description     { get; set; } = string.Empty;
    public List<string> Keywords  { get; set; } = [];
    public string DetectedCategory{ get; set; } = string.Empty;
    public int    TotalSlides     { get; set; }
    public List<TemplateSuggestion> Templates { get; set; } = [];
}

/// <summary>
/// A single template recommendation with full visual design metadata.
/// </summary>
public class TemplateSuggestion
{
    public string Name         { get; set; } = string.Empty;
    public string Category     { get; set; } = string.Empty;
    public string Emoji        { get; set; } = string.Empty;
    public int    MatchScore   { get; set; }
    public string Badge        { get; set; } = string.Empty;
    public string Reason       { get; set; } = string.Empty;
    public List<string> Tags   { get; set; } = [];
    public string SearchQuery  { get; set; } = string.Empty;

    // ── Visual thumbnail design data ──────────────────────────────
    /// <summary>CSS background value for the slide (color, gradient, etc.)</summary>
    public string ThumbBg      { get; set; } = "#1a2035";
    /// <summary>Primary accent colour (hex)</summary>
    public string AccentColor  { get; set; } = "#4f7cff";
    /// <summary>Secondary accent colour (hex)</summary>
    public string Accent2Color { get; set; } = "#ffffff";
    /// <summary>Layout style key: title-bar | sidebar | split | hero | grid | dark-full | minimal | academic</summary>
    public string LayoutType   { get; set; } = "title-bar";
    /// <summary>Whether slide uses a dark background theme</summary>
    public bool   IsDark       { get; set; } = true;
    /// <summary>Decorative shape style: none | circle | diagonal | dots | lines</summary>
    public string ShapeStyle   { get; set; } = "none";
}

/// <summary>
/// Slide content enriched by the analysis service.
/// </summary>
public class EnrichedSlide
{
    public int    Index    { get; set; }
    public string Title   { get; set; } = string.Empty;
    public string Body    { get; set; } = string.Empty;
    public string FullText => $"{Title} {Body}".ToLowerInvariant();
}
