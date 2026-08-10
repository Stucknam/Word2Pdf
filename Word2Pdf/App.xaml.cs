using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using System.Windows;
using Word2Pdf.Infrastructure;
using Word2Pdf.Interfaces;
using Word2Pdf.Services;
using Word2Pdf.ViewModels;

namespace Word2Pdf
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {
        public static IHost AppHost { get; private set; } = null!;

        public App()
        {
            AppHost = Host.CreateDefaultBuilder()
                .ConfigureServices(services =>
                {
                    services.AddSingleton<ILanguageService, LanguageService>();
                    services.AddSingleton<IConverterService, ConverterService>();
                    services.AddSingleton<IComWrapper, WordComWrapper>();
                    services.AddTransient<MainViewModel>();
                    services.AddTransient<MainWindow>();

                }).Build();
        }

        protected override async void OnStartup(StartupEventArgs e)
        {
            await AppHost.StartAsync();
            var mainWindow = AppHost.Services.GetRequiredService<MainWindow>();
            mainWindow.Show();
            base.OnStartup(e);
            if (!WordChecker.IsAvailable)
            {
                MessageBox.Show("Microsoft Word не найден. Конвертация невозможна.");
                Shutdown();
            }
        }

        protected override async void OnExit(ExitEventArgs e)
        {
            await AppHost.StopAsync();
            AppHost.Dispose();

            base.OnExit(e);
        }

    }

}
