# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A Windows desktop app (WPF, .NET 9) that turns the personal training plan in `Plan_Entrenamiento_Calistenia.md` into an interactive tracker: a guided workout player with timers, a body-weight log and a daily nutrition log both backed by the same Excel file, and a monthly history calendar. It's a single-window, single-user app — no backend, no database beyond the local `.xlsx`.

## Commands

Run all commands from the project root (where `CalisteniaApp.csproj` lives).

```bash
dotnet build                                 # compile, check for errors
dotnet run                                   # build + launch the app for manual testing
```

There are no automated tests in this project — verification is done by running the app and exercising the UI manually (start a workout, register a weight, check the calendar).

### Producing a standalone .exe

```bash
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
```

Output lands in `bin/Release/net9.0-windows/win-x64/publish/CalisteniaApp.exe`. `IncludeNativeLibrariesForSelfExtract` is set in the `.csproj`, so this produces one self-contained `.exe` with no companion DLLs and no .NET runtime dependency on the target machine — safe to copy anywhere (e.g. the Desktop).

Before republishing, make sure no running instance still has the old `.exe` locked (`taskkill //F //IM CalisteniaApp.exe`), or the publish step fails with a file-in-use error.

## Architecture

Everything lives in two files: `MainWindow.xaml` (UI layout) and `MainWindow.xaml.cs` (all logic, ~2000 lines, organized with `#region` blocks). There is no MVVM, no separate view models, no DI — event handlers in the code-behind directly manipulate UI elements by name (`x:Name`) and mutate a handful of instance fields. Keep new work consistent with this style rather than introducing a different architecture for just one feature.

The `TabControl` (`MainTabs`) drives navigation; its `TabItem` headers are hidden and instead the sidebar `RadioButton`s (`NavBtn_Checked` in `#region Navigation`) switch `MainTabs.SelectedIndex`. Tabs, in order:
0. **Inicio** — dashboard: today's suggested routine, stats cards, current-week calendar strip (`PopulateWeeklyCalendar`).
1. **Entrenamiento** — the workout player (`#region Workout Session Player`): a `DispatcherTimer`-driven state machine (`_isResting`, `_isRoundRest`, `_currentExerciseIndex`, `_currentRound`) that steps through exercises and rest periods, updating a circular progress ring and a per-exercise guide image.
2. **Control de Peso** — weight log form + a hand-drawn `Canvas` line chart (`DrawWeightChart`, no charting library) + Excel-backed history list.
3. **Nutrición** — daily nutrition log (calories, protein, carbs, fat, note) following the exact same pattern as Control de Peso: its own hand-drawn `Canvas` chart (`DrawNutritionChart`, calories only) and its own Excel-backed history list. No food database, no per-meal breakdown, no calculated targets — just one manual daily-totals entry, by design.
4. **Historial** — monthly calendar view (`#region Monthly History Calendar`) built by hand each render (`PopulateMonthlyCalendar` clears and repopulates a `UniformGrid`), plus a manual "mark today done" button for workouts done outside the guided player.

### Routine data flow

`Plan_Entrenamiento_Calistenia.md` is parsed at startup by `LoadRoutineFromMarkdown` (`#region Routine Markdown Parser`) using regex against the specific heading/list conventions of that file (`## Calistenia`, `## Running`, `## Flexibilidad`, `### Fase N`, numbered `**Name**` list items). It fills three lists: `_calisteniaExercises`, `_runningExercises`, `_flexibilidadExercises`. If the file is missing or parsing throws, `LoadFallbackRoutine` provides a hardcoded equivalent — **if you edit the markdown's structure, update the regexes and the fallback data together, or the two will drift.**

Which routine runs on which day is hardcoded in two places that must stay in sync: `SetupDashboard` (dashboard suggestion) and `BtnStartWorkout_Click` (actually loads the routine when starting).

### Excel persistence

`ClosedXML` reads/writes `Registro_Peso.xlsx` directly next to the `.exe` (`#region Excel Database Integration`) — no ORM, no schema migration. Three worksheets: `HistorialPeso` (date, weight, note), `HistorialEntrenamiento` (date, routine type), and `HistorialNutricion` (date, calories, protein, carbs, fat, note), each created on first write if absent. Every save re-reads the whole file (`LoadHistoryFromExcel`) rather than tracking state incrementally — if you add a new persisted field, follow that same read-everything-on-save pattern (see `SaveWeightToExcel`/`SaveNutritionToExcel` for the template: ensure worksheet, append row, `SaveAs`, then reload + redraw). The workbook file must not be open in Excel when the app writes, or the save throws (surfaced to the user via `MessageBox`).

Streak (`CalculateStreak`) and the weekly/monthly calendars all derive their "did I work out that day" signal from distinct dates in `WorkoutHistoryList`, not from a separate flag — a day counts as done purely because *some* row in `HistorialEntrenamiento` has that date.

### Exercise guide images

`images/*.jpg` and `logo.jpg`/`logo.ico` are embedded into the assembly as `<Resource>` items in the `.csproj` (not `<Content>` — plain `Content` files broke when publishing as a single-file `.exe`, since the loose-file pack URI doesn't resolve at runtime). They're loaded via `pack://application:,,,/images/<file>.jpg`. `GetGuideImageFile` in `MainWindow.xaml.cs` maps an exercise name to an image filename by keyword matching (`Contains` on lowercased name) — only the five Fase 2 "Circuito Principal" exercises have images; warm-up, cooldown, running, and flexibility exercises intentionally show no guide image (the `Border` collapses). Adding a new guide image means dropping the `.jpg` in `images/`, adding it to the `.csproj` `<Resource>` glob (already a wildcard, `images\*.jpg`, so no edit needed there), and adding a keyword branch in `GetGuideImageFile`.

### Window chrome

Custom borderless window (`WindowStyle="None"`, `AllowsTransparency="True"`) with a hand-built title bar and dark/neon glassmorphism styling defined in `App.xaml` (`PrimaryBtn`, `ModernBtn` styles) and inline in `MainWindow.xaml`. Dragging/minimize/close are wired manually (`TitleBar_MouseLeftButtonDown`, `BtnMinimize_Click`, `BtnClose_Click`).
