using System;
using System.Collections.Generic;
using System.Text;
using Word2Pdf.Models;

namespace Word2Pdf.Services
{
    public interface IConverterService
    {
        event Action<int>? ProgressChanged;
        Task ConvertAsync(IEnumerable<FileItem> files, CancellationToken token);
    }
}
