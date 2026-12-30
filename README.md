# SKM Importer

Desktop application for converting field-survey Excel workbooks into SKM Power*Tools `.rpt` import reports.

## Easiest: Download the app

Once a Windows release is published, download `SKM-Importer.exe` from [the latest release](https://github.com/eligearheard/SKM-Importer/releases/latest) and double-click it. Python and the IDE are not required.

Windows may display a SmartScreen warning because the app is not code-signed.

The app checks for updates when it opens and every 5 minutes by default. Change the **Auto-check every** value and select **Save** to use a different interval (1 to 1,440 minutes); the setting persists across launches. You can also use **Check for updates** at any time. When an update is available, choose **Yes** to download and install it; the app closes briefly and reopens with the new version. Users with an already-downloaded older executable must download this update-enabled release once; later releases can be installed from within the app.

Updater diagnostics are written to `%LOCALAPPDATA%\SKM Importer\update.log`; the previous log is retained as `update.previous.log` when the current log exceeds 1 MB.

## Build a Windows download

For maintainers, the easiest way to publish a download is from GitHub: open **Actions → Windows release → Run workflow**, enter a version such as `v0.1.0`, and start the workflow. GitHub stamps that version into the Windows app, builds it, and publishes the release; no local Python setup is needed.

To build locally instead, run `build_windows.bat` on Windows with Python 3.11 or newer. It creates a standalone `dist\SKM-Importer.exe`. Pushing a version tag also publishes a release automatically:

```powershell
git tag v0.1.0
git push origin v0.1.0
```

## Run from source

Run `setup.bat` once, then `run.bat`. This creates a local virtual environment and installs the dependencies.

The app reads `.xlsx` and `.xlsm` field-survey workbooks and generates an SKM `.rpt` using its built-in section and field schema; no reference report is needed. It maps feeder/cable, bus, bus duct, utility, two-winding transformer, synchronous generator, main breaker/fuse, and three-terminal auto-transfer switch data. Generator ID, voltage, kVA, power factor, and type are mapped from the `GENERATOR` sheet; the generator's bus uses the exact GEN endpoint label from `FIELD CABLEOCP`. Generator settings absent from the workbook are left blank and logged for field-engineer verification. Feeder connections follow each row's declared source and load endpoints. Rows with no cable data and no protective device connect their endpoints directly on a shared bus; cable records are generated when cable data is provided. When a main protective device needs an incoming cable record but none is surveyed, a topology-only feeder is generated with a 0.1 ft placeholder length and a warning; verify its cable data before study. A non-main protective device on a feeder from a `UTILITY` endpoint is placed upstream of the cable. A `CB MAIN` or `FUSE MAIN` load type places the protective device upstream of the panel declared in the source fields; a blank load type with a populated load name is not treated as a main device. Transformer links follow feeder direction (incoming to primary, outgoing from secondary) and use the selected terminal's rated voltage. ATS-E, ATS-N, and ATS-L endpoints are linked into one switch record; emergency endpoint names use `ATS-<name> (E)`, normal/load endpoint names use `ATS <name> (N/L)`, and the switch uses the base `ATS <name>` name. Incomplete ATS groups are skipped with a warning. A populated load with a missing or incomplete source is skipped and logged as a question for the field engineer. Cable records link to the IEEE 141 - Red Book / NEC Table 310-16 library, with conductor size, duct material, installation, and voltage rating mapped for SKM; unsupported cable sizes are reported as warnings. The `# of COND.` survey column maps to SKM `QtyPerPhase` (parallel sets per phase); missing or invalid quantities are left blank with a warning, and `#/Conductors` is not inferred from that column. Overcurrent protective-device manufacturer, model, frame, interrupting rating, and sensor/plug survey values are placed in the standard SKM protective-device display fields. The survey model is used for both `Type` and `Frame/Model`, and the sensor/plug rating is used for `Frame/Rating`, `Sensor/Trip`, and `Plug`; the protective-device library name, TCC reference, native Description, and SKM Settings remain blank. Treat these survey values as unverified placeholders and manually verify/link the device before relying on it in a study. Other values not present in the workbook are left blank, and skipped or incomplete data is reported as validation warnings. Each run also writes a detailed `.log` beside the report, including workbook scan progress, row mappings, generated records, warnings, and exceptions. The log for a given report is replaced on the next run. Review the generated report and warnings before importing it into SKM.

Selecting **Use infinite-bus utility** adds an SKM infinite-bus Utility for each service. If no service transformer is already surveyed, the importer calculates one from the service OCP sensor/plug amp rating and voltage using the assumed-transformer calculator's standard kVA sizes and impedance tiers. Missing or ambiguous ratings stop generation with an error. When no separate primary voltage is present, the assumed transformer uses the service voltage on both sides. The generated RPT uses Delta/Wye-Grounded connections and the Distribution Typical X/R value documented in the SKM modeling SOP; verify these assumptions and the report in SKM before using it for a study.

Generator records are emitted only when voltage, kVA, and power factor are present and valid. Workbook FLA and RPM values are not mapped to SKM generator fields.

## Run tests

```powershell
.venv\Scripts\python.exe -m unittest discover -s tests
```
