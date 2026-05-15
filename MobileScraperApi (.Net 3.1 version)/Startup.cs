using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using MobileScraperApi.Data;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace MobileScraperApi
{
    public class Startup
    {
        public Startup(IConfiguration configuration)
        {
            Configuration = configuration;
        }

        public static string dbPinpackConnectionString
        {
            get;
            private set;
        }
        public static string dbCelloConnectionString
        {
            get;
            private set;
        }
        public static string imagesDstFolderPath
        {
            get;
            private set;
        }
        public static string imagesSrcFolderPath
        {
            get;
            private set;
        }
        public static string tempStoragePath
        {
            get;
            private set;
        }

        
            
        public IConfiguration Configuration { get; }

        // This method gets called by the runtime. Use this method to add services to the container.
        public void ConfigureServices(IServiceCollection services)
        {
            dbCelloConnectionString = Configuration.GetConnectionString("dbCelloConnection");
            dbPinpackConnectionString = Configuration.GetConnectionString("DefaultConnection");
            imagesDstFolderPath = Configuration.GetSection("AppSettings").GetSection("imagesDstFolderPath").Value;
            imagesSrcFolderPath = Configuration.GetSection("AppSettings").GetSection("imagesSrcFolderPath").Value;
            tempStoragePath = Configuration.GetSection("AppSettings").GetSection("tempStoragePath").Value;
            services.AddControllers();
            services.AddScoped<MobileRepository>(); // register repo

            services.AddCors(options =>
            {
                options.AddPolicy("AllowLocalDev", builder =>
                {
                    // For dev: allow everything (easiest). Restrict for production.
                    builder.AllowAnyOrigin()
                           .AllowAnyMethod()
                           .AllowAnyHeader();
                    // production: use builder.WithOrigins("chrome-extension://<id>", "https://yourdomain.com")
                });
            });
            services.AddControllers()
    .AddJsonOptions(o => o.JsonSerializerOptions.PropertyNameCaseInsensitive = true)
    .ConfigureApiBehaviorOptions(options =>
    {
        options.InvalidModelStateResponseFactory = context =>
        {
            var errors = context.ModelState
                .Where(e => e.Value.Errors.Count > 0)
                .Select(e => new { Field = e.Key, Error = e.Value.Errors.First().ErrorMessage });
            return new BadRequestObjectResult(errors);
        };
    });

        }
        // This method gets called by the runtime. Use this method to configure the HTTP request pipeline.
        public void Configure(IApplicationBuilder app, IWebHostEnvironment env)
        {
            if (env.IsDevelopment()) app.UseDeveloperExceptionPage();

            app.UseRouting();

            app.UseCors("AllowLocalDev");

            app.UseEndpoints(endpoints =>
            {
                endpoints.MapControllers();
            });
        }
    }
}
