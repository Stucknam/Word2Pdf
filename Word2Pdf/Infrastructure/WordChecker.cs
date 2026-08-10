using Microsoft.Win32;
using System.IO;

namespace Word2Pdf.Infrastructure
{
    public static class WordChecker
    {
        private static readonly bool _isAvailable = CheckAvailability();
        public static bool IsAvailable => _isAvailable;
        private static bool CheckAvailability()
        {
            return IsWordInstalledViaCom() || IsWordExePresent();
        }
        private static bool IsWordInstalledViaCom()
        {
            // 1. Классический ProgID
            if (Type.GetTypeFromProgID("Word.Application") != null)
                return true;

            // 2. Версионные ProgID
            string[] versions = { "16", "15", "14", "12", "8" };

            foreach (var v in versions)
            {
                if (Type.GetTypeFromProgID($"Word.Application.{v}") != null)
                    return true;
            }

            return false;
        }


        private static bool IsWordExePresent()
        {
            // Проверка Word в реестре
            var key = Registry.LocalMachine.OpenSubKey(
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE");

            if (key == null)
                return false;

            var path = key.GetValue("") as string;
            return File.Exists(path);
        }

    }
}

