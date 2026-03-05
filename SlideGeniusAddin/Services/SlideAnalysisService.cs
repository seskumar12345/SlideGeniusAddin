using SlideGeniusAddin.Models;
using System.Text.RegularExpressions;

namespace SlideGeniusAddin.Services;

public interface ISlideAnalysisService
{
    (string Category, List<string> Keywords, string Topic, string Description) Analyse(List<SlideContent> slides);
}

/// <summary>
/// Extracts keywords and detects presentation category from raw slide text.
/// Entirely rule-based — no external API needed.
/// </summary>
public class SlideAnalysisService : ISlideAnalysisService
{
    // Stop words to ignore
    private static readonly HashSet<string> _stopWords = new(StringComparer.OrdinalIgnoreCase)
    {
        "the","a","an","is","are","was","were","be","been","being","have","has","had",
        "do","does","did","will","would","could","should","may","might","must","shall",
        "and","or","but","nor","for","yet","so","at","by","in","of","on","to","up",
        "as","it","its","this","that","these","those","we","our","you","your","they",
        "their","with","from","into","about","than","then","when","where","how","what",
        "which","who","not","all","each","more","most","such","over","under","also",
        "both","few","more","other","some","such","no","only","same","so","very",
    };

    // Category keyword map
    private static readonly Dictionary<string, string[]> _categoryMap = new()
    {
        ["Finance"]    = ["revenue","profit","ebitda","budget","cash","fiscal","financial","quarter","cost","expense","investment","roi","margin"],
        ["Sales"]      = ["sales","pipeline","crm","quota","lead","deal","conversion","funnel","prospect","close","account"],
        ["Marketing"]  = ["marketing","campaign","brand","advertising","seo","social","content","channel","audience","engagement","impressions"],
        ["Product"]    = ["product","feature","roadmap","mvp","launch","release","sprint","backlog","ux","ui","app","software","version"],
        ["Strategy"]   = ["strategy","strategic","vision","mission","okr","initiative","objective","goal","horizon","competitive"],
        ["Project"]    = ["project","milestone","timeline","gantt","deliverable","workstream","phase","dependency","risk","scrum","agile"],
        ["Technology"] = ["api","architecture","cloud","aws","azure","microservice","devops","infrastructure","database","backend","frontend","kubernetes"],
        ["Startup"]    = ["startup","founder","investor","funding","seed","venture","pitch","traction","disrupt","saas","b2b","b2c"],
        ["Education"]  = ["training","workshop","course","learning","module","quiz","onboarding","certification","lesson","curriculum"],
        ["Academic"]   = ["research","hypothesis","methodology","findings","abstract","conclusion","study","citation","journal","data"],
        ["HR"]         = ["hr","hiring","recruitment","employee","culture","diversity","onboarding","benefits","team","engagement","talent"],
        ["Healthcare"] = ["patient","clinical","medical","health","hospital","pharma","treatment","drug","trial","wellness","care"],
        ["Creative"]   = ["design","brand","portfolio","agency","creative","identity","artwork","illustration","photography","visual"],
        ["Corporate"]  = ["corporate","annual","report","board","governance","stakeholder","executive","compliance","audit","shareholder"],
    };

    public (string Category, List<string> Keywords, string Topic, string Description) Analyse(List<SlideContent> slides)
    {
        // Combine all text
        var allText = string.Join(" ", slides.Select(s => $"{s.Title} {s.Body}"));

        // Extract meaningful words
        var words = Tokenise(allText);

        // Detect category via scoring
        var category = DetectCategory(words);

        // Extract top keywords (non-stop-words, freq >= 1)
        var keywords = words
            .Where(w => w.Length > 3 && !_stopWords.Contains(w))
            .GroupBy(w => w, StringComparer.OrdinalIgnoreCase)
            .OrderByDescending(g => g.Count())
            .Take(10)
            .Select(g => g.Key.ToLower())
            .ToList();

        // Guess topic from first slide title
        var topic = slides.FirstOrDefault()?.Title ?? "Presentation";

        // Build description
        var description = BuildDescription(slides, category, keywords);

        return (category, keywords, topic, description);
    }

    private static List<string> Tokenise(string text)
    {
        return Regex.Matches(text.ToLower(), @"\b[a-zA-Z][a-zA-Z0-9\-]{2,}\b")
                    .Select(m => m.Value)
                    .ToList();
    }

    private static string DetectCategory(List<string> words)
    {
        var freq = words.GroupBy(w => w).ToDictionary(g => g.Key, g => g.Count());

        var scores = _categoryMap.ToDictionary(
            kv => kv.Key,
            kv => kv.Value.Sum(k => freq.GetValueOrDefault(k, 0)));

        var best = scores.OrderByDescending(kv => kv.Value).First();
        return best.Value > 0 ? best.Key : "Corporate";
    }

    private static string BuildDescription(List<SlideContent> slides, string category, List<string> keywords)
    {
        var slideWord = slides.Count == 1 ? "slide" : "slides";
        var kwSample  = keywords.Take(4).Select(k =>
            char.ToUpper(k[0]) + k[1..]).ToList();

        var keywordPhrase = kwSample.Count > 0
            ? $" Key topics include {string.Join(", ", kwSample)}."
            : string.Empty;

        return $"A {category.ToLower()} presentation with {slides.Count} {slideWord}.{keywordPhrase}";
    }
}
