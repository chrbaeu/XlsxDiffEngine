using CliFx;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using OfficeOpenXml;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using XlsxDiffTool.Common;

namespace XlsxDiffTool;

internal static class Program
{
    public static long AppStartupTimestamp { get; private set; }

    [STAThread]
    public static int Main(string[] args)
    {
        AppStartupTimestamp = Stopwatch.GetTimestamp();
        return RunApp(args);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static int RunApp(string[] args)
    {
        ExcelPackage.License.SetNonCommercialPersonal("Christian Baeumlisberger");
        if (args.Length > 0)
        {
            ConsoleHelper.InitConsole();
            return new CommandLineApplicationBuilder()
                .AddCommandsFromThisAssembly()
                .UseTypeInstantiator(commands =>
                {
                    ServiceCollection services = new();
                    services.AddSingleton<IConfiguration>(new ConfigurationBuilder()
                        .AddJsonFile("appsettings.json", optional: true)
                        .Build());
                    services.AddAllServices();
                    foreach (var command in commands)
                    {
                        services.AddTransient(command.Type);
                    }
                    return services.BuildServiceProvider();
                })
                .Build()
                .RunAsync()
                .AsTask()
                .GetAwaiter()
                .GetResult();
        }
        else
        {
            var app = new App();
            app.InitializeComponent();
            app.Run();
            return 0;
        }
    }
}
