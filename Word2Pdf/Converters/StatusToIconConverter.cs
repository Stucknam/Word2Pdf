using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Windows.Data;
using Word2Pdf.Models;

namespace Word2Pdf.Converters
{
    public class StatusToIconConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            return value switch
            {
                ConvertingStatus.NotStarted => null,
                ConvertingStatus.InProgress => "/Resources/Icons/loading.png",
                ConvertingStatus.Completed => "/Resources/Icons/done.png",
                ConvertingStatus.Failed => "/Resources/Icons/error.png",
                _ => null
            };
        } 

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }

}
