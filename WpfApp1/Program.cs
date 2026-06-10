using System;
using System.Windows;

namespace WpfApp1
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application application = new Application();
            application.Run(new MainWindow());
        }
    }
}
