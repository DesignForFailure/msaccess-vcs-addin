# Standalone Export/Import Modules

Two plain VBA modules that give you the core of the MSAccess VCS add-in without
installing it:

| Module | Purpose |
|---|---|
| `modVCSExport.bas` | Exports the current database to text source files in the add-in's format (export format 5.0.0). |
| `modVCSImport.bas` | Builds a new database from those files, or imports them into an existing database. |

Neither module needs extra VBA references. Everything is late bound, so they work in
any `.accdb`/`.mdb` with the default references, in 32-bit or 64-bit Access.

## Before you use it

- **Only import source you trust.** A source folder is code: importing it loads VBA
  modules, form and report code, macros and queries into the database. A full
  `BuildFromSource` applies the `AutoExec` macro and startup properties at the very end
  of the build, so they do not run during the build but will run when you next open the
  new database. `MergeFromSource` imports an `AutoExec` macro into your current
  database too, and it runs the next time that database opens. The importer also reads
  a `.env` file in the source folder to fill in `env:` connection references. Review a
  folder from someone else before importing it, and try it on a copy first.
- The modules were written without access to Microsoft Access in the environment where
  they were prepared. The claims below about late binding, 32-bit and 64-bit Access and
  import compatibility in both directions come from reading the code, not from a
  compile or round-trip run. Treat them as unverified until you have run **Debug >
  Compile** and a test export and import of your own database.
- This fork has no releases. The add-in installer (`.accda`) is not provided here.
- There is no automated test for these modules. They use `On Error Resume Next`
  in many places, so a failed step may be reported only in the log under `logs\`; read
  it after every run.

## Installing

1. Open the database in Access and press **Alt+F11** to open the VBA editor.
2. Choose **File > Import File...** and import `modVCSExport.bas` and/or
   `modVCSImport.bas`. Both modules can live in the same database.
3. Choose **Debug > Compile** to confirm that everything compiles.

The modules never export themselves, and the importer never replaces them while
they are running.

## Exporting

Run these in the Immediate window (**Ctrl+G**):

```vba
ExportSource                              ' -> <database file>.src\  (e.g. MyApp.accdb.src\)
ExportSource "C:\Work\MyApp.src"          ' export to a specific folder
ExportSource , "*"                        ' also save the data of every local table
ExportSource , "tblStates;tblColors"      ' also save the data of these tables
ExportObject acForm, "frmMain"            ' export one object (form, report, macro, module, query, table)
```

Tables selected for data export are remembered in `vcs-options.json` under
`TablesToExportData`, exactly like the add-in. They are saved as tab-delimited
`tables\*.txt` files. Set a table's `"Format"` to `"XML Format"` to use XML instead.

Each export also writes a log file to `<export folder>\logs\`.

## Importing / building

```vba
BuildFromSource "C:\Work\MyApp.accdb.src"
```
This creates a brand-new database next to the source folder, using the original
file name, in a separate Access window. It works like the add-in's
**Build From Source**.

- An existing file with that name is first renamed to `MyApp_VCSBackup.accdb`.
- Pass a second argument to choose the output file:
  `BuildFromSource "C:\Work\MyApp.accdb.src", "C:\Work\MyApp_new.accdb"`.
- Run it from any other database, such as a small "tools" database that holds
  `modVCSImport`.

```vba
MergeFromSource "C:\Work\MyApp.accdb.src"
```
This imports every source file into the **current** database.

- Forms, reports, queries, macros and modules are replaced.
- Existing local tables and their data are kept.
- New tables are created and filled with any exported data.
- `MergeFromSource , True` also replaces existing tables. Their data is lost unless
  the source contains data for them.
- Objects that exist in the database but not in the source are left alone.

```vba
ImportObject "C:\Work\MyApp.accdb.src\forms\frmMain.form"
```
This imports a single object into the current database. You can pass any of the
object's files (`.form`, `.cls`, `.json`, `.sql`, `.bas`, `tbldefs\*.xml`, ...).

- You are asked to confirm before a table that contains records is replaced.

After building or importing, open the VBA editor and run **Debug > Compile**.
Build and merge logs are written to `<source folder>\logs\`.

Start `MergeFromSource` and `ImportObject` from the Immediate window, not from a form
button or from another module that the import might replace. Both functions replace
VBA modules in the database that is running the code. Modules are imported last, and
missing references are added at the very end, to keep this safe. `BuildFromSource`
works in a separate copy of Access, so this does not apply to it.

## Typical workflow for editing with an AI assistant or a text editor

1. Run `ExportSource` in your database.
2. Edit the files in the `.src` folder (or have them edited), for example
   `forms\frmMain.form` / `forms\frmMain.cls`, `queries\qryX.sql`, or
   `modules\modY.bas`.
3. Bring the changes back into Access:
   - with `BuildFromSource` for a fresh database, or
   - with `ImportObject` / `MergeFromSource` for the database you are working in.

## File format

The folder layout and file formats match the add-in. Folders are `modules`,
`forms`, `reports`, `macros`, `queries`, `tbldefs`, `tables`, `relations`,
`tdmacros`, `themes`, `images`, `imexspecs` and `savedspecs`. Root-level files are
`vcs-options.json`, `project.json`, `vbe-project.json`, `vbe-references.json`,
`dbs-properties.json`, `proj-properties.json` and `documents.json`.

The details also match:
- UTF-8 with a BOM, and CRLF line endings
- `%`-encoded file names
- `'@Folder("A.B")` subfolders for modules, forms and reports
- form/report code split into a `.cls` file
- printer settings, descriptions and the hidden flag in companion `.json` files
- the same sanitizing rules

`Version Control.accda.src/AGENTS.md` in this repository describes the format in
detail. Copy it into your export folder if an AI assistant will be editing the files.

Differences from the add-in. All of these stay import-compatible in both directions:

- **Queries:** SQL is written as Access stores it, not reformatted. The query `.json`
  has no `DesignLayout`. On import, queries are created through DAO from the `.sql`
  file, so a query opens in SQL view until you save it again in Design View.
- **Conditional formatting:** it stays inline in the `.form`/`.report` file, which is
  the add-in's `DecodeConditionalFormatting = false` setting. The importer cannot
  rebuild conditional formatting that the add-in decoded into JSON.
- **Connection strings:** they are kept in the source files
  (`UseEnvForConnections = Never`). The export removes the `UID=` and `PWD=` parts
  from the `Connect` value of linked tables and pass-through queries only, and only
  when a non-empty `PWD=` is present. Other credential spellings (for example
  `Password=`, `User ID=`, `Jet OLEDB:Database Password=`, or a token) are written
  unchanged. The parser also misses a key with a space before the `=` (`PWD =x`) or a
  leading tab, and splits a brace-quoted value at `;` (`PWD={a;b}` keeps the part
  after the semicolon). **No other exported file is cleaned of passwords, paths, user
  names or machine names**; see [Check the exported files before you
  commit](#check-the-exported-files-before-you-commit). `env:` references from
  add-in exports are resolved from a `.env` file in the source folder.
- **Not supported:** command bars (`menus`), navigation pane groups, VBE UserForms
  (`vbeforms`), ADP projects and external schema exports.
- **Non-ANSI characters in VBA:** characters that the system code page cannot
  represent are replaced when modules are imported. This is the same VBA editor
  limitation the add-in has, but here the log warns about it.

## Check the exported files before you commit

The add-in does not clean these files. Open the ones your database produces and look
for connection strings, passwords, file paths, user names and machine names before
you commit, or review every exported file. The table lists what the export code in
`modVCSExport.bas` writes and whether it sanitises it. "Not sanitised" means the
procedure writes the value as Access returns it.

| Exported file | What it can carry | Sanitised? |
|---|---|---|
| `tbldefs\*.json` (linked tables) | `Connect`: connection string, `DATABASE=` path | Partly. `ExportLinkedTable` calls `SanitizeConnect` (`UID=`/`PWD=` only, see above). `GetRelativeConnect` rewrites a `DATABASE=` path to `rel:` only when it lies under the database's folder; any other path stays absolute. |
| `queries\*.json` (pass-through queries) | `Connect` | Partly. `ExportQuery` calls `SanitizeConnect`. |
| `queries\*.sql` | The query SQL, which can hold a connect string, for example `IN '' [ODBC;...;PWD=...]` | No. `ExportQuery` writes `qdf.SQL` unchanged. |
| `forms\*` and `reports\*` (`.form`, `.report`, `.cls`, `.json`) | `RecordSource` and `RowSource` SQL (same `IN '' [ODBC;...]` clause), other properties that hold a path or SQL, and VBA in the `.cls` | No. `ExportFormOrReport` runs `SanitizeObject`, which only removes layout noise, colours and print blocks, and `SanitizeVBA` for code, which only trims trailing blanks. Neither looks at connection strings. When a form or report has non-default print settings, the companion `.json` holds the printer `DriverName`, `DeviceName` and `Port` (written by `BuildPrintSettings`; the port can be a network path). |
| `macros\*.macro` | The macro text as Access saves it, including action arguments such as file names, paths or connection strings | No. `ExportMacro` uses the same `SanitizeObject`. |
| `modules\*.bas`, `modules\*.cls` | Connection strings or paths written in code | No. `ExportModule` calls `SanitizeVBA` (trailing blanks only). |
| `dbs-properties.json` | Every DAO database property except `Connection`, `Last VCS Export` and `Last VCS Version`, including user-defined ones. `AppIcon` and `Name` go through `GetRelativePath` only | No. `ExportDbProperties` does not filter values. |
| `proj-properties.json` | `CurrentProject.Properties` except `Connection`, `Last VCS Export`, `Last VCS Version`, `VCS Build Path` and `VCS Source Path`. `AppIcon` goes through `GetRelativePath` | No. `ExportProjectProperties`. |
| `documents.json` | Database document properties (summary and user-defined), except a list of standard DAO names that includes `UserName` and `Owner` | No. `ExportDocuments`. |
| `vbe-references.json` | `FullPath` of project references | Only made relative when under the database's folder (`GetRelativePath`); other paths stay absolute. `ExportVbeReferences`. |
| `vbe-project.json` | File name (without folder), help file name, conditional-compilation arguments | The folder is dropped (`m_FSO.GetFileName`); the other values are written unchanged. `ExportVbeProject`. |
| `savedspecs\*.json` and `imexspecs\*.json` | Saved import/export specifications (`objSpec.XML`) and `MSysIMEXSpecs`/`MSysIMEXColumns` rows; saved specs can name files and folders | No. `ExportSavedSpecs`, `ExportImexSpecs`. |
| `tbldefs\*.xml`, `tbldefs\*.sql`, `tdmacros\*.xml` | Table properties and data macro text | `SanitizeXML` (called by `ExportTableDef` and `ExportTableDataMacro`) removes only noise (`NameMap`, `GUID`, `PublishToWeb`, the `generated` attribute). Other content is written unchanged. |
| `tables\*.txt`, `tables\*.xml` (table data) | Whatever the rows contain | No. `ExportTableDataTxt` writes the data as stored; `ExportTableDataXml` only passes it through `SanitizeXML` (noise removal). Only tables you list for data export are written. |
| `logs\*.log` | The export log. `ExportSource` writes the line `Export folder: ` followed by the full export folder path, which by default is the database's full path plus `.src` and so usually includes the Windows user name. `ExportObject` writes `Exporting <object> to ` followed by the same path. | Not sanitised, and no `.gitignore` entry. `FinishExport` writes `logs\<operation>_<date>_<time>.log` under the export folder; `modVCSExport.bas` never creates or edits a `.gitignore` (the comment there that the logs folder "is ignored by git" holds only for the add-in, which writes a default `.gitignore`). Review the logs folder, or add it to your own `.gitignore`, before you commit. |

I did not run any of this (no Microsoft Access here). The statements come from reading
the export code. Treat a clean-looking export as unverified: search it for `PWD`,
`Password`, `UID`, `User ID`, `\\` (UNC paths), drive letters and your own user and
machine names.

## Credits

This fork's changes were written by DesignForFailure and Claude (Anthropic) as co-authors.
