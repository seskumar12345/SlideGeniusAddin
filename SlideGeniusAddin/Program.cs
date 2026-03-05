using SlideGeniusAddin.Services;

var builder = WebApplication.CreateBuilder(args);

// ── Services ────────────────────────────────────────────────────────────
builder.Services.AddControllers();
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen(c =>
    c.SwaggerDoc("v1", new() { Title = "SlideGenius API", Version = "v1" }));

builder.Services.AddSingleton<ITemplateMatchingService, TemplateMatchingService>();
builder.Services.AddSingleton<ISlideAnalysisService, SlideAnalysisService>();

// CORS – Office.js in the task pane must be able to call the API
builder.Services.AddCors(options =>
    options.AddPolicy("OfficeCors", p =>
        p.AllowAnyOrigin().AllowAnyMethod().AllowAnyHeader()));

var app = builder.Build();

// ── Pipeline ─────────────────────────────────────────────────────────────
if (app.Environment.IsDevelopment())
{
    app.UseSwagger();
    app.UseSwaggerUI(c => c.SwaggerEndpoint("/swagger/v1/swagger.json", "SlideGenius v1"));
}

app.UseHttpsRedirection();

// Serve wwwroot static files (taskpane.html, index.html, etc.)
app.UseDefaultFiles();   // serves index.html for "/"
app.UseStaticFiles();

app.UseCors("OfficeCors");
app.UseRouting();
app.UseAuthorization();
app.MapControllers();

app.Run();
