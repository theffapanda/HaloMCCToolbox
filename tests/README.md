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

# Theater backup checks

```powershell
dotnet run --project tests/TheaterBackupChecks
```

On Windows, this verifies autosave archiving before Movie exists, incomplete/slow writes, writer locks, same-size edits, Movie promotion and restart deduplication, late-created folders, temp-to-film renames, retry/repair after a blocked backup, and background monitoring without a Theater UI. Synthetic files are created in an isolated build-output directory and removed afterward. With a newer runtime, set `DOTNET_ROLL_FORWARD=Major`.

Optionally validate completion markers in local MCC films without modifying or copying them:

```powershell
dotnet run --project tests/TheaterBackupChecks -- "$env:USERPROFILE\AppData\LocalLow\MCC\Temporary"
```

# Theater K/D/A checks

```powershell
dotnet run --project tests/TheaterStatsChecks
```

Verifies that Halo 3 K/D/A is decoded straight from the film (a synthetic film built bit by bit: statborg updates frozen at the final scoreboard, player actions and other queue items skipped, corrupt films rejected rather than guessed, gamertags missing from the roster marked not-in-film). It also decodes a synthetic Halo 4 film to check that Reach / Halo 4 / H2A kill, death and assist incidents are counted for the player who saved the film, that resent incidents are ignored and that a film without its map table is left for the fallbacks. It also verifies how other films are matched to real match stats without touching MCC, the toolbox settings, or Halo Waypoint: carnage-report timing (start = write time − seconds played) and Halo 3 game filtering, back-to-back Waypoint matches with `datePlayed` read as either match start or match end, game-title filtering, the 3-minute tolerance, expired-token handling, and that saved stats survive a restart without another fetch. With a newer runtime, set `DOTNET_ROLL_FORWARD=Major`.

# Player profile checks

```powershell
dotnet run --project tests/PlayerProfileChecks
```

Uses simulated Halo Waypoint replies, with no network access or real authorization. Verifies that lookups only send GET requests to Waypoint, missing ranks are not shown as rank 1, and altered stat names are flagged only when they return a different rank above 1. With a newer runtime, set `DOTNET_ROLL_FORWARD=Major`.

Updates (finding, downloading, installing and undoing one, with a pretend GitHub): `dotnet run --project tests/UpdaterChecks`

Multi Queue (with a pretend Xbox and MCC): `dotnet run --project tests/DualQueueChecks`
