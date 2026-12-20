namespace Folira.Desktop;

internal static class Program
{
    [STAThread]
    static int Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        // Hidden check switches for build and CI; they print to a redirected stdout and exit.
        if (args.FirstOrDefault() == "--self-test") return DesktopSelfTest.Run(args[1..]);
        using var window = new MainWindow(new EngineCommands());
        if (args.FirstOrDefault() == "--smoke-test") return DesktopSelfTest.Smoke(window, args[1..]);

        Application.Run(window);
        return 0;
    }
}
