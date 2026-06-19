using System;
using System.Collections.Generic;
using System.Text;


namespace Word2Pdf.Services
{
    public static class WordComWrapper
    {
        public static void Convert(string input, string output)
        {
            var word = new Microsoft.Office.Interop.Word.Application();
            try
            {
                var doc = word.Documents.Open(input);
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
