namespace Folira.Desktop;

internal static class Program
{
    [STAThread]
    static int Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        using var window = new MainWindow(new EngineCommands());
        if (args.SequenceEqual(["--smoke-test"]))
        {
            _ = window.Handle;
            window.CreateControl();
            return window.IsHandleCreated ? 0 : 1;
        }

        Application.Run(window);
        return 0;
    }
}
