namespace SlideGeniusAddin.Models;

/// <summary>
/// Sent from the Office task pane: array of slides with text content.
/// </summary>
public class SlideAnalysisRequest
{
    public List<SlideContent> Slides { get; set; } = [];
}

public class SlideContent
{
    public int Index     { get; set; }
    public string Title  { get; set; } = string.Empty;
    public string Body   { get; set; } = string.Empty;
}
