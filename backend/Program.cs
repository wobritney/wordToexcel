using WordToExcel.Services;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddControllers();
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();

builder.Services.AddScoped<IWordParserService, WordParserService>();
builder.Services.AddScoped<IExcelExportService, ExcelExportService>();

var app = builder.Build();

if (app.Environment.IsDevelopment())
{
    app.UseSwagger();
    app.UseSwaggerUI();
}

app.UseCors(options => options.AllowAnyOrigin().AllowAnyMethod().AllowAnyHeader());

app.UseDefaultFiles(new DefaultFilesOptions
{
    DefaultFileNames = new List<string> { "index.html" }
});
app.UseStaticFiles(new StaticFileOptions
{
    ServeUnknownFileTypes = true,
    DefaultContentType = "text/html; charset=utf-8",
    OnPrepareResponse = ctx =>
    {
        var path = ctx.File.Name;
        if (path.EndsWith(".html") || path.EndsWith(".htm"))
        {
            ctx.Context.Response.Headers.ContentType = "text/html; charset=utf-8";
        }
        else if (path.EndsWith(".js"))
        {
            ctx.Context.Response.Headers.ContentType = "application/javascript; charset=utf-8";
        }
        else if (path.EndsWith(".css"))
        {
            ctx.Context.Response.Headers.ContentType = "text/css; charset=utf-8";
        }
    }
});

app.UseAuthorization();

app.MapControllers();

app.MapFallbackToFile("index.html");

app.Run();