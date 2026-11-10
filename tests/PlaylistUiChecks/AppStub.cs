namespace HaloToolbox;

// Keep saved-path scenarios isolated from the user's actual registry settings.
// Do not start the actual application's network services in UI checks.
internal static class App
{
    public static string DefaultMccPath => @"C:\Program Files (x86)\Steam\steamapps\common\Halo The Master Chief Collection";
    public static string SavedMccPath { get; set; } = DefaultMccPath;
    public static string LoadMccInstallationPath() => SavedMccPath;
}
