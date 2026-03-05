# SlideGenius Template Advisor — .NET 8 Office Add-in

A fully self-contained **ASP.NET Core 8** + **Office.js** PowerPoint add-in that reads slide content and suggests matching templates.  
**No AI API key required** — uses a built-in rule-based keyword matching engine.

---

## Solution Structure

```
SlideGeniusAddin.sln
│
├── SlideGeniusAddin/                     ← ASP.NET Core 8 Web App
│   ├── Controllers/
│   │   └── AnalyseController.cs          ← POST /api/analyse/slides  (Office.js)
│   │                                        POST /api/analyse/upload  (PPTX file)
│   │                                        GET  /api/analyse/health
│   ├── Models/
│   │   ├── SlideAnalysisRequest.cs        ← Request DTOs
│   │   └── AnalysisResult.cs             ← Response DTOs
│   ├── Services/
│   │   ├── SlideAnalysisService.cs        ← Keyword extractor + category detector
│   │   └── TemplateMatchingService.cs     ← 20-template rule-based matching engine
│   ├── wwwroot/
│   │   ├── taskpane.html                  ← Full task pane UI (dark, Office.js)
│   │   └── commands.html                  ← Ribbon command handler
│   ├── Properties/
│   │   └── launchSettings.json            ← VS HTTPS dev profile (port 3000)
│   ├── Program.cs
│   ├── appsettings.json
│   └── SlideGeniusAddin.csproj
│
└── SlideGeniusAddin.Manifest/
    └── manifest.xml                       ← Office Add-in sideload manifest
```

---

## Quick Start — Visual Studio 2022

### Prerequisites
- Visual Studio 2022 (any edition)
- .NET 8 SDK
- Microsoft 365 subscription (PowerPoint Desktop or Web)

### Step 1 — Open & Run
1. Open **`SlideGeniusAddin.sln`** in Visual Studio 2022
2. Ensure **`SlideGeniusAddin`** is the startup project
3. Press **F5** (or Ctrl+F5) — Visual Studio will:
   - Restore NuGet packages automatically
   - Start the Kestrel HTTPS server on **`https://localhost:3000`**
   - Open `taskpane.html` in your browser

### Step 2 — Trust the Dev Certificate
On first run, .NET generates a dev certificate. If the browser shows a cert warning:

```bash
# Run once in Developer PowerShell / Terminal:
dotnet dev-certs https --trust
```

Then restart the app.

### Step 3 — Sideload into PowerPoint

**Option A — PowerPoint Desktop (Windows)**
1. Open PowerPoint with any presentation
2. Go to **Insert → Get Add-ins → My Add-ins**
3. Click **Upload My Add-in**
4. Browse to `SlideGeniusAddin.Manifest\manifest.xml`
5. The **"Template Advisor"** button appears in the **Home** tab ribbon

**Option B — PowerPoint Desktop (Mac)**
1. Copy `manifest.xml` to:
   `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/`
2. Restart PowerPoint → ribbon button appears

**Option C — PowerPoint Online**
1. Open any presentation at office.com
2. **Insert → Add-ins → Upload My Add-in** → upload `manifest.xml`

---

## How It Works

### Architecture
```
PowerPoint Ribbon
      │  (click)
      ▼
Task Pane (taskpane.html)
      │  Office.js reads all slide shapes & text
      │
      ├── POST /api/analyse/slides  ──► SlideAnalysisService
      │   (live slides via Office.js)       + TemplateMatchingService
      │                                           │
      └── POST /api/analyse/upload ──► OpenXML parses .pptx
          (file drag & drop)                + same analysis pipeline
                                                  │
                                                  ▼
                                     AnalysisResult JSON
                                     ├── Topic / Description
                                     ├── DetectedCategory
                                     ├── Top Keywords
                                     └── 3 Template Suggestions
                                         (name, score, reason, tags)
```

### Template Matching Engine
`TemplateMatchingService.cs` contains a library of **20 built-in templates** across categories:

| Category      | Templates |
|---------------|-----------|
| Finance       | Financial Analytics, Data Report Pro, Sales Performance |
| Corporate     | Corporate Blue, Executive Summary |
| Strategy      | Strategic Roadmap, Project Plan, SWOT Analysis |
| Marketing     | Marketing Campaign, Product Launch, Creative Portfolio |
| Technology    | Tech Architecture, Startup Pitch |
| Education     | Training & Learning, Academic Research |
| HR            | People & HR |
| Healthcare    | Healthcare & Medical |
| Minimal       | Minimalist Clean, Dark Elegant |

The scoring algorithm:
1. **+30 pts** if template category exactly matches detected category
2. **+8 pts** per exact keyword hit in template's keyword list
3. **+2 pts** per partial keyword match (substring)
4. Clamped to max **95%**

### Category Detection
`SlideAnalysisService.cs` tokenises all slide text and scores against 14 category keyword maps (Finance, Sales, Marketing, Product, Strategy, Project, Technology, Startup, Education, Academic, HR, Healthcare, Creative, Corporate).

---

## API Reference

### `POST /api/analyse/slides`
Accepts slide content from Office.js.

**Request body:**
```json
{
  "slides": [
    { "index": 1, "title": "Q3 Revenue", "body": "Revenue $4.2M growth 18%" },
    { "index": 2, "title": "Sales by Region", "body": "APAC 31% EMEA 27%" }
  ]
}
```

**Response:**
```json
{
  "topic": "Q3 Revenue",
  "description": "A finance presentation with 2 slides. Key topics include Revenue, Sales, Growth, Region.",
  "keywords": ["revenue", "sales", "growth", "region", "apac"],
  "detectedCategory": "Finance",
  "totalSlides": 2,
  "templates": [
    {
      "name": "Financial Analytics",
      "category": "Finance",
      "emoji": "💹",
      "matchScore": 91,
      "badge": "Best Match",
      "reason": "Dark chart-first layout with accent colour highlights for numbers...",
      "tags": ["Finance", "Charts", "Data"],
      "searchQuery": "PowerPoint financial analytics charts template",
      "previewColor": "#0d2137"
    }
  ]
}
```

### `POST /api/analyse/upload`
Accepts a multipart PPTX file.

```
Content-Type: multipart/form-data
file: <your-file.pptx>
```

Returns same `AnalysisResult` JSON.

### `GET /api/analyse/health`
Returns `{ "status": "ok", "version": "1.0.0" }`.

### Swagger UI
Available at `https://localhost:3000/swagger` when running in Development mode.

---

## Adding More Templates

In `Services/TemplateMatchingService.cs`, add entries to `_library`:

```csharp
new("My Template", "Finance", "💰",
    ["budget","cost","spend","allocation"],
    "Description of when to use this template.",
    ["Finance","Budget","Planning"],
    "#1a2030",
    "PowerPoint budget planning finance template"),
```

---

## Adding More Categories

In `Services/SlideAnalysisService.cs`, add to `_categoryMap`:

```csharp
["Legal"] = ["contract","compliance","regulation","law","policy","clause","litigation"],
```

---

## Extending to a Real File Server

To let users actually download templates, replace the `searchTpl()` function in `taskpane.html` with a call to your own template file server, and add a `TemplatesController.cs` that serves `.potx` files from a directory.

---

## Troubleshooting

| Issue | Fix |
|-------|-----|
| `ERR_CERT_AUTHORITY_INVALID` in browser | Run `dotnet dev-certs https --trust` |
| Add-in not appearing in ribbon | Verify `manifest.xml` points to `https://localhost:3000` |
| `Could not parse PPTX` | Ensure file is `.pptx` (not `.ppt`) — use Save As if needed |
| CORS error in console | Make sure the app is running on port 3000 |

---

## Requirements

- Visual Studio 2022 (v17.8+)
- .NET 8 SDK
- Microsoft 365 (PowerPoint 2016+ or Office Online)
- NuGet: `DocumentFormat.OpenXml 3.x`, `Swashbuckle.AspNetCore 6.x`
