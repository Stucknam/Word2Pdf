using Microsoft.Extensions.DependencyInjection;
using System.Windows;
using Word2Pdf.ViewModels;

namespace Word2Pdf.Services
{
    public class LanguageService : ILanguageService
    {
        public void ChangeLanguage()
        {

            var culture = System.Globalization.CultureInfo.CurrentCulture.Name == "ru-RU" 
                ? System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("en-US")
                : System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("ru-RU");

            System.Globalization.CultureInfo.CurrentCulture = culture;
            System.Globalization.CultureInfo.CurrentUICulture = culture;
            
            var oldWindow = Application.Current.MainWindow;

            var newWindow = App.AppHost.Services.GetRequiredService<MainWindow>();
            Application.Current.MainWindow = newWindow;

            oldWindow.Close();
            newWindow.Show();

        }
    }
}
