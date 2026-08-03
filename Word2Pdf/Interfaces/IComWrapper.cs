using System;
using System.Collections.Generic;
using System.Text;

namespace Word2Pdf.Interfaces
{
    public interface IComWrapper
    {
        public void Convert(string input, string output, CancellationToken token);
    }
}
