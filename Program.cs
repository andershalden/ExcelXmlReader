using System;
using System.Windows.Forms;

namespace ExcelXmlReader
{
    internal static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            ApplicationConfiguration.Initialize();

            // Check if a filename was passed as a command-line argument
            string? startupFile = args.Length > 0 ? args[0] : null;

            Application.Run(new MainForm(startupFile));
        }
    }
}
