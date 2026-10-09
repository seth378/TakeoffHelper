# Takeoff Helper

Takeoff Helper checks PostgreSQL for the Materials Master data at startup and
uses it when available. If no complete Materials Master schema is found, it
prompts you to choose a workbook to load. You can also choose **Master > Load
Material Master from Workbook...** to load or refresh it explicitly. Running
`import_materials_master.py` without a workbook opens the application; provide a
workbook path only when running that script as a command-line importer.

The job workbook must contain the BlueBeam Takeoff, SuppProcess, and SuppUses
sheets, along with the Regions and SpecMaterial tables.

Measurement values are keyed by the Measurement column in the Materials
Master. Processes and SuppProcesses use those values for Measured and Buyout
Metric; Uses and SuppUses use them for Metric.

Uses material references are keyed through the Materials Master’s
**Material and Process Keys** table, which records whether each name belongs
to Materials or Processes. Job schemas extend this lookup with their
SuppProcesses, allowing SuppUses to reference materials and either process
list. Names must be unique across these sources so a reference resolves
unambiguously.

When an import contains values that do not match available referenced keys,
Takeoff Helper lists all detected issues and asks you to choose a replacement
key for each one from a drop-down before retrying the import.

Job imports create read-only Material List, Time Calculator, and Costs List
tabs inside the selected job. The Material List contains calculated takeoff
quantities grouped by process and material, with a region filter and grand
total. Time Calculator summarizes area and hours by region and process. Both
use an expandable, pivot-style layout. The Costs List contains the Buildertrend
labor, supervision, and material estimate. Editing a source job row
recalculates these tabs. Right-clicking any row in Material List or Time
Calculator and choosing Investigate displays the contributing uncompressed
calculation rows.

The BlueBeam Takeoff tab includes a **Load Bluebeam CSV...** button. Choose a
Bluebeam-exported CSV from the file dialog to replace that job's existing
takeoff rows; the calculated tabs are refreshed after the import succeeds.
The **SpecMaterial** tab lets you add, edit, and remove material specification
mappings. Its Material field is a foreign key to Master Materials and is
selected from a family-filterable dropdown. Material selectors in Uses and
SuppUses also provide a family filter; process choices remain available there.
Changes to SpecMaterial refresh the calculated Material List.

Choose **+ New Job...** in the Job selector to save and open a blank job
workbook. Its BlueBeam Takeoff, SuppProcess, and SuppUses sheets start empty;
Regions and SpecMaterial are included with headers and no rows.

Use **Job > Import Job Spreadsheet** to import a job workbook, or select a saved
job and choose **Job > Export Job Spreadsheet** to export its takeoff, processes,
uses, Regions, and SpecMaterial data. The export keeps the required sheet names
and Excel table names so the workbook can be imported again.

## Building the Windows executable

From this directory, run `build_exe.bat`. It runs PyInstaller through the
project's `uv` environment so runtime dependencies such as `openpyxl` are
available during analysis. The executable is written to
`dist/TakeoffHelper_0_5.exe`.
Avoid running a globally installed `pyinstaller` command; it may use a different
Python environment and omit application dependencies.