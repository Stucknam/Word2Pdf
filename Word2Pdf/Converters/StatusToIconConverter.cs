using System.Globalization;
using System.Windows.Data;
using System.Windows.Media.Imaging;
using Word2Pdf.Models;

namespace Word2Pdf.Converters
{
    public class StatusToIconConverter : IValueConverter
    {
        public object? Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            return value switch
            {
                ConvertingStatus.NotStarted => null,
                ConvertingStatus.InProgress => new BitmapImage(new Uri("pack://application:,,,/Resources/Icons/loading.png")),
                ConvertingStatus.Completed => new BitmapImage(new Uri("pack://application:,,,/Resources/Icons/done.png")),
                ConvertingStatus.Failed => new BitmapImage(new Uri("pack://application:,,,/Resources/Icons/error.png")),
                _ => null
            };
        }


        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }

}
