using System;
using System.Collections.Generic;
using System.Text;
using Word2Pdf.Interfaces;

namespace Word2Pdf.Services.Test
{
    internal class FakeComWrapper : IComWrapper
    {
        public void Convert(string input, string output, CancellationToken token)
        {
            if (token.IsCancellationRequested)
            {
                return;
            }
            Thread.Sleep(5000);
        }
    }
}
