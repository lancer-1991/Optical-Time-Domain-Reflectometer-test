# OTDR Simulator

[Simplified Chinese](README.md) · [English](README.en.md) · [Contributing](CONTRIBUTING.md) · [Changelog](CHANGELOG.md)

A Windows Forms teaching tool for optical time-domain reflectometry. It imports Excel jobs and produces synthetic SOR traces, PDF illustrations and Excel summaries. A PDF curve may differ from its SOR trace. Simulated reports cannot serve as field measurements or acceptance records.

## Official Windows download

Download the ZIP from [GitHub Releases](https://github.com/lancer-1991/Optical-Time-Domain-Reflectometer-test/releases/latest), extract it, and run the EXE. Email the device code shown on first launch to [zhenglan876@gmail.com](mailto:zhenglan876@gmail.com). Paste the reply code into the activation window. Activation works offline and is tied to the current Windows installation.

The project remains open source under the MIT license. The default source build described below runs without activation. Maintainers can build the activation-enabled edition with /p:RequireActivation=true.

## Compare two simulations

Import the [training workbook](examples/training.xlsx) into a fresh directory. Both jobs use fibers 1–2. DEMO-01 covers 2 km without a splice. DEMO-02 covers 5 km with splices at 1.5 and 3.5 km. Compare splice events with the end of the fiber. All data is fictional.

See [test instructions](CONTRIBUTING.md).

## Build and run

Use Windows with the .NET Framework 4.8 Developer Pack. Run in Visual Studio Developer PowerShell.

```powershell
msbuild OtdrSimulator.csproj /t:Rebuild /p:Configuration=Release
.\bin\Release\OtdrSimulator.exe
```

No NuGet restore is required. Desktop Excel is needed only for converting the combined spreadsheet report to PDF.

## Prepare a batch

Copy the [blank workbook](templates/batch-import.xlsx) and keep row 1 unchanged. Each following row defines one job. Columns A–D contain an optional folder, unique file name and two endpoints. E–G specify length in kilometres, splice count and optional positions separated by commas. Enter zero for a link without splices. H–J contain the first and last fiber indices (1–288) and a fictional operator. K–P store year, month, day, hour, minute and second.

Choose 导入表格 (Import), select a fresh output directory and pick the desired formats. Keep file names and fiber ranges distinct to avoid overwriting results. Label all shared outputs as simulations.

[MIT license](LICENSE)
