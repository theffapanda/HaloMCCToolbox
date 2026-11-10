# Playlist checks

Run from the repository root with the .NET 8 SDK and runtime. The UI checks also require Windows and the .NET Desktop runtime. When using a newer compatible runtime, set `DOTNET_ROLL_FORWARD=Major`.

```powershell
dotnet run --project tests/PlaylistSettingsChecks
```

This runs synthetic fixtures and malformed-input checks without MCC. Fixtures cover weapon selectors, default/random/none values, preset loadouts, explicit zero traits, optional trait fields, unit conversion, and score alignment for Reach, Halo 4, and Halo 2 Anniversary.

To include read-only checks against an MCC installation:

```powershell
dotnet run --project tests/PlaylistSettingsChecks -- "C:\path\to\Halo The Master Chief Collection"
dotnet run --project tests/PlaylistNameChecks -- "C:\path\to\Halo The Master Chief Collection"
dotnet run --project tests/PlaylistUiChecks -- "C:\path\to\Halo The Master Chief Collection"
```

Installation checks use the shipped hopper database and named stock variants. Assertions about playlist composition may need updating when MCC changes its data. No game files are changed or bundled with the tests. The UI harness uses isolated settings, starts no application network services, checks bindings, selection, filtering and scrolling, and renders dark, light and narrow layouts to its ignored build-output directory.
