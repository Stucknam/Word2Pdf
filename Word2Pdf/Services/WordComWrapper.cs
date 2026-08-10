using System;
using System.Collections.Generic;
using System.Text;
using Word2Pdf.Infrastructure;
using Word2Pdf.Interfaces;


namespace Word2Pdf.Services
{
    public class WordComWrapper: IComWrapper

    {
        public void Convert(string input, string output, CancellationToken token)
        {
            if(!WordChecker.IsAvailable)
                throw new InvalidOperationException("Microsoft Word не установлен.");

            if (token.IsCancellationRequested)
                return;
            var word = new Microsoft.Office.Interop.Word.Application();
            try
            {
                token.ThrowIfCancellationRequested();

                var doc = word.Documents.Open(input);

                token.ThrowIfCancellationRequested();

                doc.ExportAsFixedFormat(output,
                    Microsoft.Office.Interop.Word.WdExportFormat.wdExportFormatPDF);
                doc.Close();
            }
            finally
            {
                word.Quit();
            }
        }
    }
}
