// This file sets up the minimal ASP.NET Core web application.

var builder = WebApplication.CreateBuilder(args);

// 1. Add services to the container.
// This tells the application to use the Razor Pages service.
builder.Services.AddRazorPages();

var app = builder.Build();

// 2. Configure the HTTP request pipeline.

// Redirects HTTP requests to HTTPS for security.
app.UseHttpsRedirection();

// Enables serving static files (like CSS, JS, images) if you add a 'wwwroot' folder.
app.UseStaticFiles();

// Sets up routing for the application.
app.UseRouting();

// Enables Razor Pages to be served.
app.MapRazorPages();

// 3. Run the application.
app.Run();