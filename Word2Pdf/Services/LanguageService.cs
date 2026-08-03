using Microsoft.Extensions.DependencyInjection;
using System.Windows;
using Word2Pdf.ViewModels;

namespace Word2Pdf.Services
{
    public class LanguageService : ILanguageService
    {
        public void ChangeLanguage()
        {
            if (System.Globalization.CultureInfo.CurrentCulture.Name == "ru-RU")
            {
                System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("en-US");
                System.Globalization.CultureInfo.CurrentUICulture = new System.Globalization.CultureInfo("en-US");
            }
            else
            {
                System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("ru-RU");
                System.Globalization.CultureInfo.CurrentUICulture = new System.Globalization.CultureInfo("ru-RU");
            }

            
            var oldWindow = Application.Current.MainWindow;
            Application.Current.Resources.MergedDictionaries.Clear();

            var newWindow = App.AppHost.Services.GetRequiredService<MainWindow>();
            Application.Current.MainWindow = newWindow;

            newWindow.Show();
            oldWindow.Content = null;
            oldWindow.Close();
            GC.Collect();
        }
    }
}
