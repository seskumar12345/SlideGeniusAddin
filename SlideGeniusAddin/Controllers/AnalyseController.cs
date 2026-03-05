using Microsoft.AspNetCore.Mvc;
using SlideGeniusAddin.Models;
using SlideGeniusAddin.Services;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using System.Text;

namespace SlideGeniusAddin.Controllers;

[ApiController]
[Route("api/[controller]")]
public class AnalyseController : ControllerBase
{
    private readonly ISlideAnalysisService    _analysisService;
    private readonly ITemplateMatchingService _templateService;
    private readonly ILogger<AnalyseController> _logger;

    public AnalyseController(
        ISlideAnalysisService    analysisService,
        ITemplateMatchingService templateService,
        ILogger<AnalyseController> logger)
    {
        _analysisService  = analysisService;
        _templateService  = templateService;
        _logger           = logger;
    }

    // ── POST /api/analyse/slides ─────────────────────────────────
    /// <summary>
    /// Accepts slide content from Office.js task pane and returns template suggestions.
    /// </summary>
    [HttpPost("slides")]
    [ProducesResponseType(typeof(AnalysisResult), StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status400BadRequest)]
    public IActionResult AnalyseSlides([FromBody] SlideAnalysisRequest request)
    {
        if (request?.Slides == null || request.Slides.Count == 0)
            return BadRequest(new { error = "No slides provided." });

        _logger.LogInformation("Analysing {Count} slides from task pane", request.Slides.Count);

        var (category, keywords, topic, description) =
            _analysisService.Analyse(request.Slides);

        var templates = _templateService.GetSuggestions(category, keywords, request.Slides.Count);

        return Ok(new AnalysisResult
        {
            Topic            = topic,
            Description      = description,
            Keywords         = keywords,
            DetectedCategory = category,
            TotalSlides      = request.Slides.Count,
            Templates        = templates,
        });
    }

    // ── POST /api/analyse/upload ─────────────────────────────────
    /// <summary>
    /// Accepts a raw .pptx file upload, extracts text via OpenXML, and returns template suggestions.
    /// </summary>
    [HttpPost("upload")]
    [RequestSizeLimit(50_000_000)] // 50 MB
    [ProducesResponseType(typeof(AnalysisResult), StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status400BadRequest)]
    public async Task<IActionResult> UploadPptx(IFormFile file)
    {
        if (file == null || file.Length == 0)
            return BadRequest(new { error = "No file uploaded." });

        var ext = Path.GetExtension(file.FileName).ToLowerInvariant();
        if (ext != ".pptx" && ext != ".ppt")
            return BadRequest(new { error = "Only .pptx files are supported." });

        _logger.LogInformation("Processing uploaded file: {Name} ({Size} bytes)", file.FileName, file.Length);

        var slides = new List<SlideContent>();

        try
        {
            using var stream = new MemoryStream();
            await file.CopyToAsync(stream);
            stream.Position = 0;

            using var pptDoc = PresentationDocument.Open(stream, false);
            var pressPart = pptDoc.PresentationPart
                ?? throw new InvalidOperationException("No presentation part found.");

            var slideIds = pressPart.Presentation.SlideIdList?
                               .OfType<SlideId>().ToList() ?? [];

            for (int i = 0; i < slideIds.Count; i++)
            {
                var slideId   = slideIds[i];
                var rId       = slideId.RelationshipId?.Value ?? string.Empty;
                if (string.IsNullOrEmpty(rId)) continue;

                var slidePart = (SlidePart)pressPart.GetPartById(rId);
                var texts     = ExtractTexts(slidePart);

                slides.Add(new SlideContent
                {
                    Index = i + 1,
                    Title = texts.FirstOrDefault() ?? $"Slide {i + 1}",
                    Body  = string.Join(" · ", texts.Skip(1)),
                });
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to parse PPTX");
            return BadRequest(new { error = $"Could not parse PPTX: {ex.Message}" });
        }

        if (slides.Count == 0)
            return BadRequest(new { error = "No readable slides found in file." });

        var (category, keywords, topic, description) = _analysisService.Analyse(slides);
        var templates = _templateService.GetSuggestions(category, keywords, slides.Count);

        return Ok(new AnalysisResult
        {
            Topic            = topic,
            Description      = description,
            Keywords         = keywords,
            DetectedCategory = category,
            TotalSlides      = slides.Count,
            Templates        = templates,
        });
    }

    // ── GET /api/analyse/health ──────────────────────────────────
    [HttpGet("health")]
    public IActionResult Health() => Ok(new { status = "ok", version = "1.0.0" });

    // ── Helper: extract all text from a slide part ───────────────
    private static List<string> ExtractTexts(SlidePart slidePart)
    {
        var results = new List<string>();

        var shapes = slidePart.Slide.Descendants<DocumentFormat.OpenXml.Drawing.Paragraph>();
        foreach (var para in shapes)
        {
            var sb = new StringBuilder();
            foreach (var run in para.Descendants<DocumentFormat.OpenXml.Drawing.Run>())
                sb.Append(run.Text?.Text ?? "");
            var text = sb.ToString().Trim();
            if (!string.IsNullOrWhiteSpace(text))
                results.Add(text);
        }

        return results;
    }
}
