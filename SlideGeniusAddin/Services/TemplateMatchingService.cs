using SlideGeniusAddin.Models;

namespace SlideGeniusAddin.Services;

public interface ITemplateMatchingService
{
    List<TemplateSuggestion> GetSuggestions(string category, List<string> keywords, int slideCount);
}

/// <summary>
/// Pure rule-based template matcher — no AI required.
/// Each template carries full visual design metadata for rendering CSS thumbnails.
/// </summary>
public class TemplateMatchingService : ITemplateMatchingService
{
    private static readonly List<TemplateDefinition> _library = new()
    {
        // ── Corporate ───────────────────────────────────────────────────────
        new(Name:"Corporate Blue", Category:"Corporate", Emoji:"🏢",
            Keywords:["business","corporate","company","annual","report","executive","strategy","stakeholder","governance","board"],
            Reason:"A polished deep-blue corporate deck with clean grids and bold section dividers. Ideal for executive briefings and annual reports.",
            Tags:["Professional","Executive","Formal"],
            SearchQuery:"PowerPoint corporate blue business template",
            ThumbBg:"linear-gradient(160deg,#0d2a4e 0%,#1a4a7a 100%)",
            Accent:"#2e86de", Accent2:"#ffffff", Layout:"sidebar", Dark:true, Shape:"lines"),

        new(Name:"Executive Summary", Category:"Corporate", Emoji:"📊",
            Keywords:["summary","overview","highlights","kpi","dashboard","scorecard","performance","ceo","board","executive"],
            Reason:"Grid-based executive summary layout with large data callouts and subtle branded colour bands.",
            Tags:["Executive","KPI","Summary"],
            SearchQuery:"PowerPoint executive summary dashboard template",
            ThumbBg:"linear-gradient(135deg,#1a1a2e 0%,#16213e 100%)",
            Accent:"#e94560", Accent2:"#0f3460", Layout:"grid", Dark:true, Shape:"circle"),

        // ── Business / Pitch ────────────────────────────────────────────────
        new(Name:"Business Pitch Pro", Category:"Business", Emoji:"💼",
            Keywords:["pitch","startup","investor","funding","venture","seed","series","valuation","product","market","traction"],
            Reason:"Minimal white with bold typography, designed for investor storytelling. Includes timeline, metrics, and team slides.",
            Tags:["Pitch Deck","Startup","Investor"],
            SearchQuery:"PowerPoint business pitch deck investor template",
            ThumbBg:"#ffffff",
            Accent:"#2563eb", Accent2:"#1e293b", Layout:"hero", Dark:false, Shape:"diagonal"),

        // ── Finance / Data ──────────────────────────────────────────────────
        new(Name:"Financial Analytics", Category:"Finance", Emoji:"💹",
            Keywords:["revenue","profit","ebitda","margin","forecast","budget","finance","financial","cash","quarterly","q1","q2","q3","q4","fiscal"],
            Reason:"Dark chart-first layout with accent colour highlights for numbers. Optimised for financial data storytelling.",
            Tags:["Finance","Charts","Data"],
            SearchQuery:"PowerPoint financial analytics charts template",
            ThumbBg:"linear-gradient(160deg,#071a2e 0%,#0d2137 100%)",
            Accent:"#00d2ff", Accent2:"#00ff88", Layout:"dark-full", Dark:true, Shape:"lines"),

        new(Name:"Data Report Pro", Category:"Data", Emoji:"📈",
            Keywords:["data","analytics","metrics","statistics","dashboard","chart","graph","trend","insight","bi","tableau"],
            Reason:"Clean white canvas with vibrant chart elements. Perfect for BI dashboards and data-driven storytelling.",
            Tags:["Data","Analytics","BI"],
            SearchQuery:"PowerPoint data analytics report template",
            ThumbBg:"#f8fafc",
            Accent:"#6366f1", Accent2:"#22d3ee", Layout:"split", Dark:false, Shape:"dots"),

        new(Name:"Sales Performance", Category:"Sales", Emoji:"🎯",
            Keywords:["sales","quota","pipeline","crm","lead","conversion","revenue","target","close","deal","funnel"],
            Reason:"High-energy sales deck with bold accent colours, large metric tiles, and pipeline diagrams.",
            Tags:["Sales","CRM","Pipeline"],
            SearchQuery:"PowerPoint sales performance dashboard template",
            ThumbBg:"linear-gradient(135deg,#1a0533 0%,#2d1b69 100%)",
            Accent:"#f59e0b", Accent2:"#ec4899", Layout:"grid", Dark:true, Shape:"circle"),

        // ── Strategy / Planning ─────────────────────────────────────────────
        new(Name:"Strategic Roadmap", Category:"Strategy", Emoji:"🗺️",
            Keywords:["roadmap","strategy","strategic","initiative","milestone","okr","objective","quarter","horizon","vision"],
            Reason:"Timeline-centric layout with Gantt-style roadmap slides. Supports multi-phase project views.",
            Tags:["Strategy","Roadmap","OKR"],
            SearchQuery:"PowerPoint strategic roadmap planning template",
            ThumbBg:"linear-gradient(160deg,#0f2027 0%,#203a43 50%,#2c5364 100%)",
            Accent:"#43e97b", Accent2:"#38f9d7", Layout:"title-bar", Dark:true, Shape:"lines"),

        new(Name:"Project Plan", Category:"Project", Emoji:"📋",
            Keywords:["project","plan","timeline","gantt","milestone","deliverable","sprint","agile","scrum","phase","workstream"],
            Reason:"Project management focused with Gantt, RACI, and risk register slide layouts.",
            Tags:["Project","Gantt","Agile"],
            SearchQuery:"PowerPoint project plan gantt template",
            ThumbBg:"#f0f4ff",
            Accent:"#3b82f6", Accent2:"#8b5cf6", Layout:"split", Dark:false, Shape:"diagonal"),

        new(Name:"SWOT Analysis", Category:"Strategy", Emoji:"⚖️",
            Keywords:["swot","strength","weakness","opportunity","threat","competitor","analysis","market","landscape","benchmark"],
            Reason:"Four-quadrant strategic analysis layout with competitive comparison tables.",
            Tags:["SWOT","Strategy","Analysis"],
            SearchQuery:"PowerPoint SWOT analysis strategic template",
            ThumbBg:"#1a1a2e",
            Accent:"#e94560", Accent2:"#533483", Layout:"grid", Dark:true, Shape:"none"),

        // ── Marketing / Creative ────────────────────────────────────────────
        new(Name:"Marketing Campaign", Category:"Marketing", Emoji:"📣",
            Keywords:["marketing","campaign","brand","advertising","audience","channel","content","social","media","engagement","ctr","roas"],
            Reason:"Vibrant, campaign-driven layout with large imagery placeholders and colour-blocked sections.",
            Tags:["Marketing","Brand","Campaign"],
            SearchQuery:"PowerPoint marketing campaign brand template",
            ThumbBg:"linear-gradient(135deg,#667eea 0%,#764ba2 100%)",
            Accent:"#ffd700", Accent2:"#ff6b6b", Layout:"hero", Dark:true, Shape:"circle"),

        new(Name:"Product Launch", Category:"Product", Emoji:"🚀",
            Keywords:["product","launch","feature","release","mvp","roadmap","demo","ux","ui","design","app","software"],
            Reason:"Modern product showcase deck with full-bleed screenshot slots and feature highlight cards.",
            Tags:["Product","Launch","UX"],
            SearchQuery:"PowerPoint product launch showcase template",
            ThumbBg:"linear-gradient(160deg,#0a0a0a 0%,#1a1a2e 100%)",
            Accent:"#00f5a0", Accent2:"#00d9f5", Layout:"dark-full", Dark:true, Shape:"diagonal"),

        new(Name:"Creative Portfolio", Category:"Creative", Emoji:"🎨",
            Keywords:["portfolio","design","creative","agency","branding","identity","artwork","photography","illustration"],
            Reason:"Asymmetric grid layout with large visual areas. Perfect for showcasing creative work.",
            Tags:["Creative","Portfolio","Agency"],
            SearchQuery:"PowerPoint creative portfolio agency template",
            ThumbBg:"#111111",
            Accent:"#ff6b35", Accent2:"#ffd700", Layout:"sidebar", Dark:true, Shape:"dots"),

        // ── Education / Training ────────────────────────────────────────────
        new(Name:"Training & Learning", Category:"Education", Emoji:"📚",
            Keywords:["training","workshop","course","lesson","learning","skill","module","quiz","certification","onboarding"],
            Reason:"Clean, friendly layout with section headers, knowledge-check boxes, and progress indicators.",
            Tags:["Training","Education","Workshop"],
            SearchQuery:"PowerPoint training education course template",
            ThumbBg:"#e8f4fd",
            Accent:"#0ea5e9", Accent2:"#10b981", Layout:"title-bar", Dark:false, Shape:"dots"),

        new(Name:"Academic Research", Category:"Academic", Emoji:"🎓",
            Keywords:["research","study","hypothesis","methodology","findings","conclusion","citation","abstract","journal","paper"],
            Reason:"Structured academic format with abstract, methodology, results, and conclusion sections.",
            Tags:["Research","Academic","Study"],
            SearchQuery:"PowerPoint academic research presentation template",
            ThumbBg:"#fafafa",
            Accent:"#7c3aed", Accent2:"#2563eb", Layout:"academic", Dark:false, Shape:"lines"),

        // ── HR / People ─────────────────────────────────────────────────────
        new(Name:"People & HR", Category:"HR", Emoji:"👥",
            Keywords:["hr","human resources","hiring","recruitment","onboarding","employee","culture","engagement","diversity","benefits","team"],
            Reason:"Warm, people-centric layout with profile cards, org-chart slides, and culture highlights.",
            Tags:["HR","People","Culture"],
            SearchQuery:"PowerPoint HR people team culture template",
            ThumbBg:"linear-gradient(135deg,#ffecd2 0%,#fcb69f 100%)",
            Accent:"#e05c2a", Accent2:"#f7971e", Layout:"split", Dark:false, Shape:"circle"),

        // ── Technology / Engineering ────────────────────────────────────────
        new(Name:"Tech Architecture", Category:"Technology", Emoji:"⚙️",
            Keywords:["architecture","api","microservice","cloud","aws","azure","gcp","infrastructure","devops","ci","cd","system","database","backend"],
            Reason:"Dark-mode technical deck with code-snippet areas, architecture diagrams, and flow-chart layouts.",
            Tags:["Tech","Architecture","Cloud"],
            SearchQuery:"PowerPoint tech architecture engineering dark template",
            ThumbBg:"#0d1117",
            Accent:"#58a6ff", Accent2:"#3fb950", Layout:"dark-full", Dark:true, Shape:"dots"),

        new(Name:"Startup Pitch", Category:"Startup", Emoji:"⚡",
            Keywords:["startup","disrupt","innovation","mvp","pivot","growth","hack","saas","b2b","b2c","founder","angel","traction","metrics"],
            Reason:"Bold, high-contrast startup pitch deck. Problem → Solution → Market → Team → Ask flow.",
            Tags:["Startup","Pitch","Innovation"],
            SearchQuery:"PowerPoint startup pitch deck YC format template",
            ThumbBg:"#000000",
            Accent:"#ff3cac", Accent2:"#784ba0", Layout:"hero", Dark:true, Shape:"diagonal"),

        // ── Healthcare ──────────────────────────────────────────────────────
        new(Name:"Healthcare & Medical", Category:"Healthcare", Emoji:"🏥",
            Keywords:["health","medical","clinical","patient","hospital","pharma","drug","trial","care","wellness","treatment"],
            Reason:"Clean white medical layout with professional sans-serif type and calming blue/teal accents.",
            Tags:["Healthcare","Medical","Clinical"],
            SearchQuery:"PowerPoint healthcare medical clinical template",
            ThumbBg:"#f0fdf4",
            Accent:"#059669", Accent2:"#0284c7", Layout:"title-bar", Dark:false, Shape:"lines"),

        // ── Minimal / General ───────────────────────────────────────────────
        new(Name:"Minimalist Clean", Category:"Minimal", Emoji:"◻️",
            Keywords:["minimal","clean","simple","elegant","modern","whitespace","light","airy","professional"],
            Reason:"Ultra-clean layout with maximum whitespace. Lets your content breathe — suitable for any topic.",
            Tags:["Minimal","Clean","Modern"],
            SearchQuery:"PowerPoint minimalist clean professional template",
            ThumbBg:"#ffffff",
            Accent:"#374151", Accent2:"#9ca3af", Layout:"minimal", Dark:false, Shape:"none"),

        new(Name:"Dark Elegant", Category:"Minimal", Emoji:"🌑",
            Keywords:["dark","night","elegant","luxury","premium","high-end","refined","sophisticated"],
            Reason:"Sophisticated dark background with gold or white accent details. Exudes premium quality.",
            Tags:["Dark","Elegant","Premium"],
            SearchQuery:"PowerPoint dark elegant luxury premium template",
            ThumbBg:"#080808",
            Accent:"#d4af37", Accent2:"#ffffff", Layout:"sidebar", Dark:true, Shape:"lines"),
    };

    // ── Public method ────────────────────────────────────────────────────────
    public List<TemplateSuggestion> GetSuggestions(string category, List<string> keywords, int slideCount)
    {
        var lower = keywords.Select(k => k.ToLowerInvariant()).ToHashSet();

        var scored = _library
            .Select(t =>
            {
                int score = 0;
                if (t.Category.Equals(category, StringComparison.OrdinalIgnoreCase)) score += 30;
                int hits = t.Keywords.Count(k => lower.Contains(k));
                score += hits * 8;
                foreach (var kw in lower)
                    foreach (var tk in t.Keywords)
                        if (tk.Contains(kw) || kw.Contains(tk)) score += 2;
                score = Math.Min(score + 45, 95);
                return (Template: t, Score: score);
            })
            .OrderByDescending(x => x.Score)
            .Take(3)
            .ToList();

        return scored.Select((x, i) => new TemplateSuggestion
        {
            Name         = x.Template.Name,
            Category     = x.Template.Category,
            Emoji        = x.Template.Emoji,
            MatchScore   = x.Score,
            Badge        = i == 0 ? "Best Match" : i == 1 ? "Alternative" : "Creative Pick",
            Reason       = x.Template.Reason,
            Tags         = x.Template.Tags,
            SearchQuery  = x.Template.SearchQuery,
            ThumbBg      = x.Template.ThumbBg,
            AccentColor  = x.Template.Accent,
            Accent2Color = x.Template.Accent2,
            LayoutType   = x.Template.Layout,
            IsDark       = x.Template.Dark,
            ShapeStyle   = x.Template.Shape,
        }).ToList();
    }
}

internal record TemplateDefinition(
    string Name, string Category, string Emoji,
    string[] Keywords, string Reason, List<string> Tags, string SearchQuery,
    string ThumbBg, string Accent, string Accent2,
    string Layout, bool Dark, string Shape);
