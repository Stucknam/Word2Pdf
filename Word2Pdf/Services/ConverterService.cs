using System.Diagnostics;
using System.IO;
using Word2Pdf.Interfaces;
using Word2Pdf.Models;

namespace Word2Pdf.Services
{
    public class ConverterService : IConverterService
    {
        public event Action<int>? ProgressChanged;
        private readonly IComWrapper _comWrapper;

        public ConverterService(IComWrapper comWrapper)
        {
            _comWrapper = comWrapper;
        }
        public async Task ConvertAsync(IEnumerable<FileItem> files, CancellationToken token)
        {
            if (token.IsCancellationRequested)
                return;
            var list = files.ToList();
            int total = list.Count(f => f.Status != ConvertingStatus.Completed);
            int processed = 0;

            foreach (var file in list)
            {
                try
                {
                    token.ThrowIfCancellationRequested();

                    if (file.Status == ConvertingStatus.Completed)
                        continue;

                    if (!File.Exists(file.FilePath))
                    {
                        file.Status = ConvertingStatus.Failed;
                        continue;
                    }


                    file.Status = ConvertingStatus.InProgress;

                    token.ThrowIfCancellationRequested();
                    await Task.Run(() => _comWrapper.Convert(file.FilePath, file.OutputPath, token));
                    file.Status = ConvertingStatus.Completed;
                }
                catch (OperationCanceledException)
                {
                    file.Status = ConvertingStatus.Failed;
                    break;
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
