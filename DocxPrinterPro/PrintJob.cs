using System;
using System.Collections.Generic;
using System.Text;

namespace DocxPrinterPro
{
    public class PrintJob
    {
        public string FilePath { get; set; } = string.Empty;
        public int Copies { get; set; } = 1;

        // Putem adăuga și o proprietate pentru a vedea doar numele fișierului în log
        public string FileName => System.IO.Path.GetFileName(FilePath);
    }
}