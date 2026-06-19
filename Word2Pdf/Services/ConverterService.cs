using System.Diagnostics;
using System.IO;
using Word2Pdf.Models;

namespace Word2Pdf.Services
{
    public class ConverterService : IConverterService
    {
        public event Action<int>? ProgressChanged;
        public async Task ConvertAsync(IEnumerable<FileItem> files, CancellationToken token)
        {
            var list = files.ToList();
            int total = list.Count;
            int processed = 0;
            foreach (var file in list)
            {
                if (token.IsCancellationRequested)
                    break;

                if (!File.Exists(file.FilePath))
                {
                    file.Status = ConvertingStatus.Failed;
                    continue;
                }

                file.Status = ConvertingStatus.InProgress;

                try
                {
                    await Task.Run(() => WordComWrapper.Convert(file.FilePath, file.OutputPath));
                    file.Status = ConvertingStatus.Completed;
                }
                catch (Exception ex)
                {
                    file.Status = ConvertingStatus.Failed;
                    Debug.WriteLine(ex.Message);
                }
                finally
                {
                    processed++;
                    int percent = (int)((double)processed / total * 100);
                    ProgressChanged?.Invoke(percent);
                }
            }
        }
    }
}
